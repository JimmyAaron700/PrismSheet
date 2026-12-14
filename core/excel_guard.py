# -*- coding: utf-8 -*-
"""core.excel_guard —— Excel 公式拦截/求值、非法输入清洗与结构智能探测。

职责：
1. 识别密码加密的 OLE/Office 文档，避免被误判为普通损坏文件；
2. 扫描工作表中的公式与错误单元格（``#DIV/0!``、``#REF!``、``#N/A`` 等）：
   * 优先读取 Excel 保存的缓存值；
   * 对未缓存公式调用 :mod:`core.formula_engine` 在本地安全求值；
   * 遇到公式错误、循环引用、外部引用或无法求值的公式时按策略阻止或告警；
3. 清洗表格内的非法输入（XML 1.0 非法控制字符、``inf``、超长文本 > 32767）；
4. 智能探测表头行（跳过大标题合并行与前置空行）与实时统计拆分列分组预览。
"""

from __future__ import annotations

import os
import re
import zipfile
import xml.etree.ElementTree as ET
from contextlib import closing
from dataclasses import dataclass, field
from threading import Lock
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string, get_column_letter

from .common import (
    EMPTY_KEY_LABEL,
    ExcelFileError,
    Reporter,
    _open_xls,
    _resolve_sheet,
    is_xls_file,
    normalize_header,
    normalize_key,
    read_dataframe,
    xlsx_input,
)
from .formula_engine import EXCEL_ERROR_CODES, ExcelErrorValue, evaluate_workbook_formulas
from .sheet_scan import _local, _sheet_part, scan_structure

FORMULA_EVALUATE_OR_BLOCK = "evaluate_or_block"
FORMULA_EVALUATE_OR_WARN = "evaluate_or_warn"
FORMULA_BLOCK_ALL = "block_all"
FORMULA_POLICIES = (
    FORMULA_EVALUATE_OR_BLOCK,
    FORMULA_EVALUATE_OR_WARN,
    FORMULA_BLOCK_ALL,
)

EXCEL_CELL_MAX_CHARS = 32767
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_COORD_RE = re.compile(r"^([A-Za-z]+)([0-9]+)$")

_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_ENCRYPTED_MARKERS = (
    "EncryptedPackage".encode("utf-16-le"),
    "EncryptionInfo".encode("utf-16-le"),
)

XLRD_ERROR_MAP = {
    0x00: "#NULL!",
    0x07: "#DIV/0!",
    0x0F: "#VALUE!",
    0x17: "#REF!",
    0x1D: "#NAME?",
    0x24: "#NUM!",
    0x2A: "#N/A",
}


class ExcelFormulaError(ExcelFileError):
    """公式策略阻止或工作表存在公式错误单元格。"""


@dataclass
class SheetAuditReport:
    """单个工作表的公式与错误单元格审查结果。"""

    formula_count: int = 0
    cached_formula_count: int = 0
    evaluated_formula_count: int = 0
    unresolved_formulas: List[Tuple[str, str, str]] = field(default_factory=list)
    error_cells: List[Tuple[str, str]] = field(default_factory=list)
    overrides: Dict[Tuple[int, int], Any] = field(default_factory=dict)
    warnings: List[str] = field(default_factory=list)


@dataclass
class SplitColumnPreview:
    """拆分依据列的轻量分组预览信息。"""

    total_rows: int = 0
    group_count: int = 0
    top_groups: List[Tuple[str, int]] = field(default_factory=list)
    empty_count: int = 0
    formula_warning: str = ""


# --------------------------------------------------------------------------
# 加密识别 & 非法单元格值清洗
# --------------------------------------------------------------------------
def is_encrypted_ole(path) -> bool:
    """检测 OLE 容器是否为密码加密的 Office 文档（含加密 .xlsx）。"""
    try:
        with open(str(path), "rb") as fh:
            head = fh.read(8)
            if not head.startswith(_OLE_MAGIC):
                return False
            fh.seek(0)
            sample = fh.read(2 * 1024 * 1024)
    except OSError:
        return False
    return any(marker in sample for marker in _ENCRYPTED_MARKERS)


def sanitize_cell_value(value: Any) -> Tuple[Any, Optional[str]]:
    """清洗单个单元格的非法写入值，避免破坏输出工作簿。

    * ``float('inf')`` / ``float('-inf')`` → ``None``；
    * XML 1.0 非法控制字符（``0x00~0x08``, ``0x0B``, ``0x0C``, ``0x0E~0x1F``）剔除；
    * 超过 32767 字符的文本安全截断。
    """
    if isinstance(value, float):
        if value != value:  # NaN 原样保留
            return value, None
        if abs(value) == float("inf"):
            return None, "无限大数值(inf)已清为空值"
        return value, None

    if isinstance(value, str):
        reasons: List[str] = []
        cleaned = _ILLEGAL_XML_RE.sub("", value)
        if cleaned != value:
            reasons.append("非法控制字符已清理")
        if len(cleaned) > EXCEL_CELL_MAX_CHARS:
            cleaned = cleaned[:EXCEL_CELL_MAX_CHARS]
            reasons.append(f"超长文本已截断至 {EXCEL_CELL_MAX_CHARS} 字符")
        return cleaned, ("、".join(reasons) if reasons else None)

    return value, None


# --------------------------------------------------------------------------
# 工作表 XML 快速公式/错误扫描（仅 .xlsx/.xlsm）
# --------------------------------------------------------------------------
@dataclass
class _XmlScan:
    formula_count: int = 0
    cached_count: int = 0
    uncached_rcs: List[Tuple[int, int]] = field(default_factory=list)
    formula_coords: List[str] = field(default_factory=list)
    error_cells: List[Tuple[str, str]] = field(default_factory=list)


def _scan_xlsx_formulas(path, sheet_name: Optional[str], sheet_index: int = 0) -> Tuple[str, _XmlScan]:
    scan = _XmlScan()
    with xlsx_input(path) as source, zipfile.ZipFile(source) as archive:
        # 解析真实 sheet 名称
        wb_xml = ET.fromstring(archive.read("xl/workbook.xml"))
        sheets = [el for el in wb_xml.iter() if _local(el.tag) == "sheet"]
        names = [{_local(k): v for k, v in el.attrib.items()}.get("name", "") for el in sheets]
        actual = _resolve_sheet(names, sheet_name if sheet_name not in (None, "") else sheet_index)
        part = _sheet_part(archive, actual, sheet_index)

        with archive.open(part) as stream:
            row_num = 0
            sheet_data = None
            processed = 0
            for event, elem in ET.iterparse(stream, events=("start", "end")):
                tag = _local(elem.tag)
                if event == "start":
                    if tag == "sheetData":
                        sheet_data = elem
                    continue

                if tag == "row":
                    declared = elem.get("r")
                    row_num = int(declared) if declared else row_num + 1
                    col_fallback = 0
                    for cell in elem:
                        if _local(cell.tag) != "c":
                            continue
                        col_fallback += 1
                        cell_type = cell.get("t", "")
                        has_formula = False
                        has_v = False
                        v_text = None
                        for child in cell:
                            ctag = _local(child.tag)
                            if ctag == "f":
                                has_formula = True
                            elif ctag == "v":
                                has_v = True
                                v_text = child.text

                        if not has_formula and cell_type != "e":
                            continue
                        coord = cell.get("r")
                        if coord:
                            m = _COORD_RE.match(coord)
                            if m:
                                r = int(m.group(2))
                                c = column_index_from_string(m.group(1).upper())
                            else:
                                r, c = row_num, col_fallback
                        else:
                            r, c = row_num, col_fallback
                            coord = f"{get_column_letter(c)}{r}"

                        if cell_type == "e":
                            err_code = v_text.strip() if v_text and v_text.strip() else "#VALUE!"
                            scan.error_cells.append((coord, err_code))

                        if has_formula:
                            scan.formula_count += 1
                            if len(scan.formula_coords) < 10:
                                scan.formula_coords.append(coord)
                            # cell_type=="str" 且 <v/> 表示公式结果合法为空字符串
                            if has_v and (v_text is not None or cell_type == "str"):
                                scan.cached_count += 1
                            else:
                                scan.uncached_rcs.append((r, c))

                    elem.clear()
                    processed += 1
                    if sheet_data is not None and processed % 512 == 0:
                        sheet_data.clear()
                elif tag == "sheetData":
                    elem.clear()

    return actual, scan


def _format_audit_failure(
    path,
    sheet_name: str,
    report: SheetAuditReport,
    policy: str,
) -> str:
    fname = os.path.basename(str(path))
    parts: List[str] = []
    if report.error_cells:
        sample = "、".join(f"{c}({code})" for c, code in report.error_cells[:6])
        more = f" 等共 {len(report.error_cells)} 处" if len(report.error_cells) > 6 else ""
        parts.append(f"错误单元格：{sample}{more}")
    if report.unresolved_formulas:
        sample = "、".join(f"{c}({reason})" for c, _f, reason in report.unresolved_formulas[:4])
        more = f" 等共 {len(report.unresolved_formulas)} 处" if len(report.unresolved_formulas) > 4 else ""
        parts.append(f"无法读取或求值的公式：{sample}{more}")

    detail = "；".join(parts)
    if policy == FORMULA_EVALUATE_OR_BLOCK:
        return (
            f"{fname} 工作表「{sheet_name}」存在异常公式或错误值，已阻止继续：{detail}。"
            "请先在 Excel/WPS 中打开并保存以刷新计算结果，或修复错误单元格（也可将公式校验策略切换为「仅警告继续」）。"
        )
    return f"{fname} 工作表「{sheet_name}」存在异常公式或错误值：{detail}"


def inspect_and_resolve_sheet(
    path,
    sheet_name=None,
    policy: str = FORMULA_EVALUATE_OR_BLOCK,
    reporter: Optional[Reporter] = None,
) -> SheetAuditReport:
    """审查工作表中的公式与错误单元格，并按策略求解缓存缺失的公式或阻止执行。"""
    if policy not in FORMULA_POLICIES:
        policy = FORMULA_EVALUATE_OR_BLOCK
    report = SheetAuditReport()
    fname = os.path.basename(str(path))

    if is_encrypted_ole(path):
        raise ExcelFileError(f"{fname} 已加密或受密码保护，请先在 Excel/WPS 中解除密码后再处理")

    # 1) 旧版 .xls：检查 XL_CELL_ERROR 错误码
    if is_xls_file(path):
        import xlrd

        book = _open_xls(path)
        try:
            names = book.sheet_names()
            actual = _resolve_sheet(names, sheet_name)
            sheet = book.sheet_by_name(actual)
            for r in range(sheet.nrows):
                row_types = sheet.row_types(r)
                if xlrd.XL_CELL_ERROR not in row_types:
                    continue
                for c, ctype in enumerate(row_types):
                    if ctype == xlrd.XL_CELL_ERROR:
                        code = XLRD_ERROR_MAP.get(sheet.cell_value(r, c), "#ERR!")
                        report.error_cells.append((f"{get_column_letter(c + 1)}{r + 1}", code))
        finally:
            book.release_resources()

        if report.error_cells:
            msg = _format_audit_failure(path, actual, report, policy)
            if policy in (FORMULA_EVALUATE_OR_BLOCK, FORMULA_BLOCK_ALL):
                raise ExcelFormulaError(msg)
            report.warnings.append(msg)
            if reporter:
                reporter.warn(msg)
        return report

    # 2) .xlsx / .xlsm：流式 XML 快速扫描
    sheet_arg = None if isinstance(sheet_name, int) else sheet_name
    sheet_idx = sheet_name if isinstance(sheet_name, int) else 0
    try:
        actual_sheet, scan = _scan_xlsx_formulas(path, sheet_arg, sheet_idx)
    except zipfile.BadZipFile:
        # 交由后续通用读取器抛出一致的中文损坏提示
        return report
    except ExcelFileError:
        raise
    except Exception:  # noqa: BLE001
        return report

    report.formula_count = scan.formula_count
    report.cached_formula_count = scan.cached_count
    report.error_cells.extend(scan.error_cells)

    if scan.formula_count == 0 and not scan.error_cells:
        return report

    if policy == FORMULA_BLOCK_ALL and scan.formula_count > 0:
        sample = "、".join(scan.formula_coords[:6])
        more = f" 等共 {scan.formula_count} 处" if scan.formula_count > 6 else f"（共 {scan.formula_count} 处）"
        raise ExcelFormulaError(
            f"{fname} 工作表「{actual_sheet}」包含公式单元格（{sample}{more}），当前公式策略为「禁止含公式文件」，已阻止执行。"
        )

    # 3) 对缺少缓存值的公式进行本地安全求值
    if scan.uncached_rcs:
        wb_f = None
        wb_v = None
        try:
            with xlsx_input(path) as src_f:
                wb_f = openpyxl.load_workbook(src_f, data_only=False)
            with xlsx_input(path) as src_v:
                wb_v = openpyxl.load_workbook(src_v, data_only=True)
            resolved, unresolved = evaluate_workbook_formulas(
                wb_f, wb_v, actual_sheet, scan.uncached_rcs
            )
            for (r, c), val in resolved.items():
                coord = f"{get_column_letter(c)}{r}"
                if isinstance(val, ExcelErrorValue):
                    report.error_cells.append((coord, val.code))
                else:
                    report.overrides[(r, c)] = val
                    report.evaluated_formula_count += 1
            report.unresolved_formulas.extend(unresolved)
        finally:
            if wb_f is not None:
                wb_f.close()
            if wb_v is not None:
                wb_v.close()

    if report.evaluated_formula_count > 0 and reporter is not None:
        reporter.info(
            f"{fname} [{actual_sheet}]：已本地计算 {report.evaluated_formula_count} 个未缓存公式的实际值"
        )

    if report.error_cells or report.unresolved_formulas:
        msg = _format_audit_failure(path, actual_sheet, report, policy)
        if policy == FORMULA_EVALUATE_OR_BLOCK:
            raise ExcelFormulaError(msg)
        report.warnings.append(msg)
        if reporter is not None:
            reporter.warn(msg)

    return report


# --------------------------------------------------------------------------
# 智能表头行探测 & 拆分依据列预览
# --------------------------------------------------------------------------
def detect_header_row(
    path,
    sheet_name=None,
    max_scan_rows: int = 20,
) -> Tuple[int, List[str]]:
    """自动识别最佳表头行号（1 起始）及规范化后的列名列表。

    规则：跳过整行空行与跨多列的大标题合并行，优先选择文本占比较高、
    非空列多、列名不重复且紧邻其下存在数据行的行。
    """
    if is_encrypted_ole(path):
        raise ExcelFileError(
            f"{os.path.basename(str(path))} 已加密或受密码保护，请先在 Excel/WPS 中解除密码后再处理"
        )

    rows: List[List[Any]] = []
    wide_title_rows: set = set()

    if is_xls_file(path):
        book = _open_xls(path)
        try:
            actual = _resolve_sheet(book.sheet_names(), sheet_name)
            sheet = book.sheet_by_name(actual)
            limit = min(sheet.nrows, max_scan_rows)
            for r in range(limit):
                rows.append(list(sheet.row_values(r)))
        finally:
            book.release_resources()
        try:
            struct = scan_structure(path, actual)
            for r1, _r2, c1, c2 in struct.merged:
                if c2 - c1 >= 2 and r1 <= max_scan_rows:
                    wide_title_rows.add(r1)
        except Exception:  # noqa: BLE001
            pass
    else:
        with xlsx_input(path) as source, closing(
            openpyxl.load_workbook(source, read_only=True, data_only=True)
        ) as wb:
            actual = _resolve_sheet(list(wb.sheetnames), sheet_name)
            ws = wb[actual]
            reset = getattr(ws, "reset_dimensions", None)
            if callable(reset):
                reset()
            for r_idx, row in enumerate(
                ws.iter_rows(min_row=1, max_row=max_scan_rows, values_only=True), start=1
            ):
                rows.append(list(row))
        try:
            struct = scan_structure(path, actual)
            for r1, _r2, c1, c2 in struct.merged:
                if c2 - c1 >= 2 and r1 <= max_scan_rows:
                    wide_title_rows.add(r1)
        except Exception:  # noqa: BLE001
            pass

    if not rows:
        return 1, []

    nonempty_counts = [
        sum(1 for v in row if v is not None and str(v).strip() != "") for row in rows
    ]
    max_nonempty = max(nonempty_counts, default=0)
    if max_nonempty == 0:
        return 1, []

    best_row = 1
    best_score = -1e9

    for idx, row in enumerate(rows):
        row_num = idx + 1
        vals = [v for v in row if v is not None and str(v).strip() != ""]
        cnt = len(vals)
        if cnt == 0:
            continue

        # 单格长句子或跨多列合并的标题行给予强惩罚
        score = cnt * 3.0
        if row_num in wide_title_rows and cnt <= 2:
            score -= 12.0
        if cnt == 1 and max_nonempty >= 2:
            score -= 8.0

        str_cnt = sum(1 for v in vals if isinstance(v, str))
        score += (str_cnt / cnt) * 4.0

        texts = [str(v).strip() for v in vals]
        unique_ratio = len(set(texts)) / len(texts)
        score += unique_ratio * 2.5

        # 若下一行非空且包含与本行不完全相同的数据，增加表头可信度
        if idx + 1 < len(rows) and nonempty_counts[idx + 1] > 0:
            score += 2.0
            next_vals = [v for v in rows[idx + 1] if v is not None and str(v).strip() != ""]
            if any(not isinstance(v, str) for v in next_vals):
                score += 1.5

        # 靠前出现且达到较宽列数的行优先
        if cnt >= max(2, int(max_nonempty * 0.7)):
            score += 2.0 - idx * 0.15

        if score > best_score:
            best_score = score
            best_row = row_num

    raw_best = rows[best_row - 1]
    # 裁掉末尾多余空列
    while raw_best and (raw_best[-1] is None or str(raw_best[-1]).strip() == ""):
        raw_best.pop()
    return best_row, normalize_header(raw_best)


def inherit_vertical_merges(
    path: str,
    sheet_name: str,
    header_row: int,
    df: pd.DataFrame,
    column: str,
    reporter: Reporter,
    empty_label: str = EMPTY_KEY_LABEL,
    cache: Optional[SplitCache] = None,
) -> Tuple[pd.DataFrame, int]:
    """极速引擎：拆分列存在空值时，让纵向合并单元格覆盖的行继承左上角的值。

    pandas 会把合并区域里"非左上角"的单元格读成空值，这些行若不处理会被错误地
    归入「未分类」。这里用 :mod:`core.sheet_scan` 做一次轻量结构扫描：

    * 只有拆分列**确实存在空值**时才扫描（否则合并不可能影响分组）；
    * DataFrame 行与工作表行必须能严格对齐（行数一致），对不上就保持原样并告警，
      **绝不靠猜测改写数据**。
    """
    keys = df[column].map(lambda v: normalize_key(v, empty_label))
    blank_mask = keys == empty_label
    if not bool(blank_mask.any()):
        return df, 0

    col_pos = df.columns.get_loc(column)
    if not isinstance(col_pos, (int,)):  # 列名重复等异常情况
        return df, 0

    try:
        structure = (cache.structure_for(path, sheet_name, df)
                     if cache is not None else scan_structure(path, sheet_name))
    except Exception:  # noqa: BLE001 — 结构扫描只是增强手段，失败时退回"空值归入未分类"
        reporter.warn("无法读取合并单元格信息，拆分列中的空值将归入「未分类」")
        return df, 0

    vertical = structure.vertical_merges_in(col_pos + 1)
    if not vertical:
        return df, 0

    # pandas 会保留表头之后、首条非空数据之前的整行空值，因此行号必须始终
    # 从 header_row + 1 对齐，而不能从首个非空行对齐。后者遇到前置空行时
    # 会误判为无法对齐，导致整批纵向合并键都不再继承。
    first = header_row + 1
    last = structure.last_nonblank_row
    if last < first or last - first + 1 != len(df):
        reporter.warn(
            "检测到拆分列存在纵向合并单元格，但无法与数据行安全对齐；相关空值仍归入「未分类」"
        )
        return df, 0

    result = df.copy(deep=False)
    result[column] = df[column].copy()
    filled = 0
    for top, bottom, _min_col, _max_col in vertical:
        if top <= header_row:
            continue  # 合并区域起始于标题/表头，不属于数据区
        top_idx = top - first
        if top_idx < 0 or top_idx >= len(df) or blank_mask.iloc[top_idx]:
            continue  # 左上角本身为空，或不在数据区
        for row in range(top + 1, bottom + 1):
            idx = row - first
            if 0 <= idx < len(df) and bool(blank_mask.iloc[idx]):
                result.iat[idx, col_pos] = df.iat[top_idx, col_pos]
                blank_mask.iloc[idx] = False
                filled += 1

    if filled:
        reporter.info(f"拆分列存在纵向合并单元格：已为 {filled} 行继承合并区域的值")
    return result, filled


class SplitCache:
    """拆分页独享一张只读快照。按 DataFrame 深度估算限制驻留量。"""

    def __init__(self):
        self.lock = Lock()
        self.entry = None
        self.structure = None

    def structure_for(self, path, sheet, df):
        with self.lock:
            if self.entry is None or self.entry[2] is not df:
                return scan_structure(path, sheet)
            if self.structure is None:
                structure = scan_structure(path, sheet)
                # 行对齐只需要最后一个非空行，不长期持有完整行号列表。
                structure.nonblank_rows = structure.nonblank_rows[-1:]
                self.structure = structure
            return self.structure


def _split_key(path, sheet, header):
    stat = os.stat(path)
    return (os.path.abspath(path), sheet, header, stat.st_dev, stat.st_ino,
            stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns)


def read_split_frame(path, sheet, header, policy, reporter, cache):
    def load():
        report = inspect_and_resolve_sheet(path, sheet, policy=policy, reporter=reporter)
        reporter.check_cancel()
        df = read_dataframe(path, sheet, header, overrides=report.overrides)
        return report, df

    if cache is None:
        return load()
    with cache.lock:
        reporter.check_cancel()
        key = _split_key(path, sheet, header)
        if cache.entry is not None and cache.entry[0] == key:
            _, report, df = cache.entry
            # 预览使用告警策略。禁止含公式时不能复用较宽松的校验结果。
            if policy != FORMULA_BLOCK_ALL or not report.formula_count:
                reporter.info("已复用拆分预览数据")
                return report, df
        cache.entry = None
        cache.structure = None
        report, df = load()
        if key != _split_key(path, sheet, header):
            raise ExcelFileError("读取期间源文件发生变化，请重新选择文件")
        if not report.warnings and df.memory_usage(deep=True).sum() <= 64 * 1024**2:
            # 只缓存无异常的结果，释放大批量的公式坐标映射。
            report.overrides.clear()
            cache.entry = (key, report, df)
        return report, df


def inspect_split_column(
    path: str,
    sheet_name: str,
    header_row: int,
    split_column: str,
    empty_label: str = EMPTY_KEY_LABEL,
    formula_policy: str = FORMULA_EVALUATE_OR_BLOCK,
    cache: Optional[SplitCache] = None,
) -> SplitColumnPreview:
    """轻量预览拆分列的分组分布与潜在公式告警（不写磁盘）。"""
    preview = SplitColumnPreview()
    report, df = read_split_frame(
        path, sheet_name, header_row, FORMULA_EVALUATE_OR_WARN, Reporter(), cache
    )
    if formula_policy == FORMULA_BLOCK_ALL and report.formula_count:
        preview.formula_warning = f"检测到 {report.formula_count} 个公式单元格（当前策略将阻止执行）"
    elif report.warnings:
        preview.formula_warning = report.warnings[0]
    elif report.evaluated_formula_count > 0:
        preview.formula_warning = f"已自动求值 {report.evaluated_formula_count} 个未缓存公式"

    preview.total_rows = int(len(df))
    if df.empty or split_column not in df.columns:
        return preview

    df, _ = inherit_vertical_merges(
        path, sheet_name, header_row, df, split_column, Reporter(), empty_label, cache
    )
    keys = df[split_column].map(lambda v: normalize_key(v, empty_label))
    counts: Dict[str, int] = {}
    for k in keys:
        counts[k] = counts.get(k, 0) + 1

    preview.group_count = len(counts)
    preview.empty_count = counts.get(empty_label, 0)
    ordered = sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
    preview.top_groups = ordered[:8]
    return preview

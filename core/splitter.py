# -*- coding: utf-8 -*-
"""core.splitter —— 模块二：按列拆分。

拆分口径：
* 依据列的唯一值分组，空值统一归入 ``未分类``，**绝不丢行**；
* 依据列若是**纵向合并单元格**（中文台账常见写法），合并区域覆盖的行继承左上角的值，
  不会被误判成空值——极速引擎通过轻量 XML 结构扫描实现，保真引擎直接读 ``merged_cells``；
* 模式 A：每个分组一个独立 ``.xlsx``（文件名取列值，非法字符替换为 ``_``）；
* 模式 B：所有分组写入同一工作簿的不同 Sheet（Sheet 名同样清洗与去重）；
* 保真模式下，每个子表都完整保留原表 ``1..header_row`` 的标题区与表头格式，
  数据行按原始行号逐行拷贝（值 + 样式 + 行高 + 合并区域）；
  被分组切断的纵向合并区域会用左上角的值补齐，保证信息不丢。
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

import pandas as pd
from openpyxl import Workbook

from .common import (
    EMPTY_KEY_LABEL,
    FILENAME_MAX,
    ExcelFileError,
    PrismSheetError,
    Reporter,
    atomic_output,
    ensure_dir,
    format_sheet_name,
    io_guard,
    is_xls_file,
    load_workbook,
    normalize_header,
    normalize_key,
    read_dataframe,
    read_sheet_names,
    resolve_output_path,
    sanitize_filename,
    save_workbook,
    write_dataframe_to_excel,
)
from .excel_guard import FORMULA_EVALUATE_OR_BLOCK, inspect_and_resolve_sheet
from .merger import XLS_STYLE_HINT
from .sheet_scan import scan_structure
from .style_utils import (
    copy_column_widths,
    copy_merged_ranges,
    copy_merged_ranges_mapped,
    copy_rows,
    copy_rows_by_index,
    copy_sheet_view,
    fill_broken_merges,
    last_non_empty_row,
)

MODE_FILES = "files"
MODE_SHEETS = "sheets"

# Windows 传统 MAX_PATH 为 260（含结尾空字符）。给自动追加的“ (n)”等后缀
# 预留 16 字符，避免初始文件名刚好合法、防重名后又越界。
_WINDOWS_PATH_LIMIT = 259
_UNIQUE_SUFFIX_RESERVE = 16


def _group_filename(key: str, output_dir: str) -> str:
    """生成分组文件名，并同时约束单段名称与 Windows 完整路径长度。"""
    extension = ".xlsx"
    max_length = FILENAME_MAX
    if os.name == "nt":
        directory_length = len(os.path.abspath(output_dir))
        available = (
            _WINDOWS_PATH_LIMIT
            - _UNIQUE_SUFFIX_RESERVE
            - directory_length
            - len(os.sep)
            - len(extension)
        )
        if available < 1:
            raise PrismSheetError(f"输出目录路径过长，无法安全生成分组文件：{output_dir}")
        max_length = min(max_length, available)
    return sanitize_filename(key, max_length=max_length) + extension


# --------------------------------------------------------------------------
# 参数与结果
# --------------------------------------------------------------------------
@dataclass
class SplitOptions:
    source_path: str
    sheet_name: str = ""
    header_row: int = 1
    split_column: str = ""
    mode: str = MODE_FILES
    keep_style: bool = False
    output_dir: str = ""      # 模式 A 输出目录
    output_path: str = ""     # 模式 B 输出工作簿
    empty_label: str = EMPTY_KEY_LABEL
    allow_overwrite: bool = False
    formula_policy: str = FORMULA_EVALUATE_OR_BLOCK


@dataclass
class SplitResult:
    outputs: List[str] = field(default_factory=list)
    groups: int = 0
    rows_total: int = 0
    rows_by_group: Dict[str, int] = field(default_factory=dict)
    mode: str = MODE_FILES
    degraded: bool = False
    #: 因纵向合并单元格而继承键值的行数
    inherited_rows: int = 0
    warnings: List[str] = field(default_factory=list)

    def describe(self) -> str:
        mode = "独立文件" if self.mode == MODE_FILES else "多 Sheet 工作簿"
        parts = [f"拆分完成（{mode}）", f"共 {self.groups} 组", f"数据行 {self.rows_total} 行"]
        if self.inherited_rows:
            parts.append(f"其中 {self.inherited_rows} 行继承自合并单元格")
        if self.degraded:
            parts.append("已降级为纯数据模式")
        return "，".join(parts)


# --------------------------------------------------------------------------
# 对外入口
# --------------------------------------------------------------------------
def split_file(options: SplitOptions, reporter: Optional[Reporter] = None) -> SplitResult:
    """执行拆分，返回 :class:`SplitResult`。"""
    reporter = reporter or Reporter()

    source = str(options.source_path or "").strip()
    if not source or not os.path.isfile(source):
        raise ExcelFileError(f"源文件不存在：{source or '(未选择)'}")
    if options.header_row < 1:
        raise PrismSheetError("表头行号必须大于等于 1")
    if not options.split_column:
        raise PrismSheetError("请选择拆分依据列")
    if options.mode not in (MODE_FILES, MODE_SHEETS):
        raise PrismSheetError(f"未知的拆分模式：{options.mode}")

    if options.mode == MODE_FILES:
        if not options.output_dir:
            raise PrismSheetError("请指定输出目录")
        ensure_dir(options.output_dir)
    else:
        if not options.output_path:
            raise PrismSheetError("请指定输出工作簿路径")
        ensure_dir(os.path.dirname(options.output_path) or ".")

    keep_style = bool(options.keep_style)
    degraded = False
    if keep_style and is_xls_file(source):
        reporter.warn(XLS_STYLE_HINT)
        keep_style = False
        degraded = True

    sheet_names = read_sheet_names(source)
    if not sheet_names:
        raise ExcelFileError("工作簿中没有任何工作表")
    sheet_name = options.sheet_name if options.sheet_name in sheet_names else sheet_names[0]

    reporter.info(
        "拆分依据：{} / Sheet「{}」/ 列「{}」/ 表头行 {} / 引擎：{}".format(
            os.path.basename(source),
            sheet_name,
            options.split_column,
            options.header_row,
            "openpyxl 保真" if keep_style else "pandas 极速",
        )
    )

    result = (
        _split_fidelity(options, source, sheet_name, reporter)
        if keep_style
        else _split_fast(options, source, sheet_name, reporter)
    )
    result.mode = options.mode
    result.degraded = degraded
    reporter.success(f"共输出 {len(result.outputs)} 个文件/Sheet")
    return result


def _resolve_split_target(
    path: str,
    protected: List[str],
    allow_overwrite: bool,
    reporter: Reporter,
    key: str,
    written: Sequence[str] = (),
) -> str:
    """拆分输出路径安全化：不覆盖源文件、不覆盖已有文件，并给出准确的原因提示。

    ``written`` 为本次任务已经写出的文件，用来区分"与本次输出撞名"和"磁盘上原本就有"。
    """
    filename = os.path.basename(path)
    # 即使允许覆盖任务前的旧文件，也不能让本次后写出的分组覆盖先写出的分组。
    target = resolve_output_path(
        path,
        protected=[*protected, *written],
        allow_overwrite=allow_overwrite,
    )
    if os.path.basename(target) != filename:
        wanted = os.path.normcase(os.path.abspath(path))
        if any(os.path.normcase(os.path.abspath(p)) == wanted for p in written):
            reporter.warn(f"列值「{key}」清洗后与本次已输出的文件重名，已输出为 {os.path.basename(target)}")
        else:
            reporter.warn(f"目标文件「{filename}」已存在，为避免覆盖已输出为 {os.path.basename(target)}")
    return target


# --------------------------------------------------------------------------
# 极速引擎（pandas）
# --------------------------------------------------------------------------
def _inherit_vertical_merges_fast(
    path: str,
    sheet_name: str,
    header_row: int,
    df: pd.DataFrame,
    column: str,
    reporter: Reporter,
    empty_label: str = EMPTY_KEY_LABEL,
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
        structure = scan_structure(path, sheet_name)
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

    result = df.copy()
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


def _group_frames(df: pd.DataFrame, column: str, empty_label: str):
    """按列值分组，返回 ``[(键, 子表)]``，键按字典序排列。"""
    if column not in df.columns:
        raise PrismSheetError(
            f"未找到拆分依据列「{column}」，可选列：{'、'.join(map(str, df.columns))}"
        )
    keys = df[column].map(lambda v: normalize_key(v, empty_label))
    grouped = []
    for key, sub in df.groupby(keys, sort=True):
        grouped.append((key, sub.reset_index(drop=True)))
    return grouped


def _ensure_column(df: pd.DataFrame, column: str) -> None:
    """拆分依据列必须存在——在任何依赖该列的处理之前先给出友好的中文提示。"""
    if column not in df.columns:
        raise PrismSheetError(
            f"未找到拆分依据列「{column}」，可选列：{'、'.join(map(str, df.columns))}"
        )


def _split_fast(
    options: SplitOptions, source: str, sheet_name: str, reporter: Reporter
) -> SplitResult:
    audit = inspect_and_resolve_sheet(
        source, sheet_name, policy=options.formula_policy, reporter=reporter
    )
    df = read_dataframe(
        source, sheet_name, options.header_row, overrides=audit.overrides
    )
    reporter.info(f"读取完成：{len(df)} 行 × {len(df.columns)} 列")

    _ensure_column(df, options.split_column)
    df, inherited = _inherit_vertical_merges_fast(
        source, sheet_name, options.header_row, df, options.split_column, reporter, options.empty_label
    )

    groups = _group_frames(df, options.split_column, options.empty_label)
    total = len(groups)
    if total == 0:
        raise PrismSheetError("没有可拆分的数据行")

    result = SplitResult(inherited_rows=inherited)
    protected = [source]

    if options.mode == MODE_FILES:
        for index, (key, sub) in enumerate(groups, start=1):
            reporter.check_cancel()
            filename = _group_filename(key, options.output_dir)
            target = _resolve_split_target(
                os.path.join(options.output_dir, filename),
                protected,
                options.allow_overwrite,
                reporter,
                key,
                written=result.outputs,
            )

            # 原子写出：单个文件失败时不会留下半截文件
            with atomic_output(target) as tmp:
                with io_guard(target):
                    write_dataframe_to_excel(
                        sub,
                        tmp,
                        sheet_name=format_sheet_name(key),
                        reporter=reporter,
                    )

            result.outputs.append(target)
            result.rows_by_group[key] = int(len(sub))
            reporter.info(f"[{index}/{total}] {os.path.basename(target)} ← {len(sub)} 行")
            reporter.step(index, total)
    else:
        output = str(options.output_path)
        if not output.lower().endswith(".xlsx"):
            output += ".xlsx"
        output = resolve_output_path(
            output,
            protected=protected,
            allow_overwrite=options.allow_overwrite,
        )

        used_names: List[str] = []
        # 原子写出：中途失败/取消时不留下"缺 Sheet 的半成品"
        with atomic_output(output) as tmp:
            with io_guard(output):
                with pd.ExcelWriter(tmp, engine="openpyxl") as writer:
                    try:
                        for index, (key, sub) in enumerate(groups, start=1):
                            reporter.check_cancel()
                            sheet = format_sheet_name(key, used_names)
                            used_names.append(sheet)
                            write_dataframe_to_excel(
                                sub, writer, sheet_name=sheet, reporter=reporter
                            )
                            result.rows_by_group[key] = int(len(sub))
                            reporter.info(f"[{index}/{total}] Sheet「{sheet}」← {len(sub)} 行")
                            reporter.step(index, total)
                    except BaseException:
                        if not writer.book.sheetnames:
                            writer.book.create_sheet("Sheet")
                        raise

        result.outputs.append(output)

    result.groups = total
    result.rows_total = sum(result.rows_by_group.values())
    return result


# --------------------------------------------------------------------------
# 保真引擎（openpyxl）
# --------------------------------------------------------------------------
def _inherit_vertical_merge_keys(
    ws, key_of_row: Dict[int, str], col: int, header_row: int, empty_label: str
) -> int:
    """保真引擎：拆分列的纵向合并区域覆盖的行，继承左上角单元格的键。"""
    inherited = 0
    for rng in list(ws.merged_cells.ranges):
        if not (rng.min_col <= col <= rng.max_col) or rng.min_row >= rng.max_row:
            continue
        if rng.min_row <= header_row:
            continue  # 合并区域起始于标题/表头，不属于数据区
        top_key = key_of_row.get(rng.min_row, empty_label)
        if top_key == empty_label:
            continue  # 左上角本身为空，整块仍归入「未分类」
        for row in range(rng.min_row + 1, rng.max_row + 1):
            if key_of_row.get(row) == empty_label:
                key_of_row[row] = top_key
                inherited += 1
    return inherited


def _split_fidelity(
    options: SplitOptions, source: str, sheet_name: str, reporter: Reporter
) -> SplitResult:
    header_row = options.header_row
    audit = inspect_and_resolve_sheet(
        source, sheet_name, policy=options.formula_policy, reporter=reporter
    )
    overrides = audit.overrides
    sanitized_counter = [0]

    src_wb = load_workbook(source)
    batch_wb = None
    try:
        src_ws = src_wb[sheet_name]

        max_col = src_ws.max_column or 0
        for (r, c) in overrides:
            if r == header_row and c > max_col:
                max_col = c
        raw_header = [
            overrides[(header_row, c)]
            if (header_row, c) in overrides
            else src_ws.cell(row=header_row, column=c).value
            for c in range(1, max_col + 1)
        ]
        headers = normalize_header(raw_header)
        if options.split_column not in headers:
            raise PrismSheetError(
                f"未找到拆分依据列「{options.split_column}」，可选列：{'、'.join(headers)}"
            )
        split_col_index = headers.index(options.split_column) + 1

        last_row = last_non_empty_row(src_ws, header_row + 1, overrides=overrides)
        if last_row < header_row + 1:
            raise PrismSheetError("没有可拆分的数据行")

        # 分组：保留原始行号，便于逐行保真拷贝
        row_keys: Dict[int, str] = {}
        for row in range(header_row + 1, last_row + 1):
            raw_val = (
                overrides[(row, split_col_index)]
                if (row, split_col_index) in overrides
                else src_ws.cell(row=row, column=split_col_index).value
            )
            row_keys[row] = normalize_key(raw_val, options.empty_label)
        inherited = _inherit_vertical_merge_keys(
            src_ws, row_keys, split_col_index, header_row, options.empty_label
        )
        if inherited:
            reporter.info(f"拆分列存在纵向合并单元格：已为 {inherited} 行继承合并区域的值")

        groups: Dict[str, List[int]] = {}
        for row in range(header_row + 1, last_row + 1):
            groups.setdefault(row_keys[row], []).append(row)

        sorted_items = sorted(groups.items(), key=lambda kv: kv[0])
        total = len(sorted_items)
        reporter.info(f"读取完成：数据区 {header_row + 1}~{last_row} 行，共 {total} 组")

        result = SplitResult(inherited_rows=inherited)
        protected = [source]
        used_sheet_names: List[str] = []

        if options.mode == MODE_FILES:
            for index, (key, rows) in enumerate(sorted_items, start=1):
                reporter.check_cancel()
                filename = _group_filename(key, options.output_dir)
                target = _resolve_split_target(
                    os.path.join(options.output_dir, filename),
                    protected,
                    options.allow_overwrite,
                    reporter,
                    key,
                    written=result.outputs,
                )

                dst_wb = Workbook()
                try:
                    dst_ws = dst_wb.active
                    dst_ws.title = format_sheet_name(key)
                    _build_child_sheet(
                        src_ws,
                        dst_ws,
                        rows,
                        header_row,
                        overrides=overrides,
                        sanitized_counter=sanitized_counter,
                    )
                    save_workbook(dst_wb, target)
                finally:
                    dst_wb.close()

                result.outputs.append(target)
                result.rows_by_group[key] = len(rows)
                reporter.info(f"[{index}/{total}] {os.path.basename(target)} ← {len(rows)} 行")
                reporter.step(index, total)
        else:
            output = str(options.output_path)
            if not output.lower().endswith(".xlsx"):
                output += ".xlsx"
            output = resolve_output_path(
                output,
                protected=protected,
                allow_overwrite=options.allow_overwrite,
            )

            batch_wb = Workbook()
            batch_wb.remove(batch_wb.active)

            for index, (key, rows) in enumerate(sorted_items, start=1):
                reporter.check_cancel()
                sheet = format_sheet_name(key, used_sheet_names)
                used_sheet_names.append(sheet)
                dst_ws = batch_wb.create_sheet(title=sheet)
                _build_child_sheet(
                    src_ws,
                    dst_ws,
                    rows,
                    header_row,
                    overrides=overrides,
                    sanitized_counter=sanitized_counter,
                )

                result.rows_by_group[key] = len(rows)
                reporter.info(f"[{index}/{total}] Sheet「{sheet}」← {len(rows)} 行")
                reporter.step(index, total)

            save_workbook(batch_wb, output)
            result.outputs.append(output)

        if sanitized_counter[0]:
            reporter.warn(f"已自动清理 {sanitized_counter[0]} 处表格非法控制字符、超长文本或无限大数值")

        result.groups = total
        result.rows_total = sum(result.rows_by_group.values())
        if result.rows_total != last_row - header_row:
            result.warnings.append(
                f"行数校验异常：源数据行 {last_row - header_row}，输出 {result.rows_total}"
            )
            reporter.warn(result.warnings[-1])
        return result
    finally:
        if batch_wb is not None:
            batch_wb.close()
        src_wb.close()


def _build_child_sheet(
    src_ws,
    dst_ws,
    rows: List[int],
    header_row: int,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
    sanitized_counter: Optional[List[int]] = None,
) -> None:
    """构建一个拆分子表：标题区 + 表头 + 指定数据行，全部保真。"""
    # 1) 标题区与表头（1..header_row）原样拷贝
    copy_rows(
        src_ws,
        dst_ws,
        1,
        header_row,
        1,
        overrides=overrides,
        sanitized_counter=sanitized_counter,
    )
    copy_merged_ranges(src_ws, dst_ws, 1, header_row, 1)
    copy_column_widths(src_ws, dst_ws)
    copy_sheet_view(src_ws, dst_ws)

    # 2) 数据行：按原始行号逐行拷贝，保持样式、行高与合并区域
    row_map = copy_rows_by_index(
        src_ws,
        dst_ws,
        rows,
        header_row + 1,
        overrides=overrides,
        sanitized_counter=sanitized_counter,
    )
    copy_merged_ranges_mapped(src_ws, dst_ws, row_map)
    # 3) 被分组切断的纵向合并区域：用左上角的值补齐，避免子表里出现"看起来是空"的格子
    fill_broken_merges(src_ws, dst_ws, row_map, header_row, overrides=overrides)

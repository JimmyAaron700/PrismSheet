# -*- coding: utf-8 -*-
"""core.splitter —— 模块二：按列或工作表拆分。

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
from contextlib import closing
from copy import copy
from dataclasses import dataclass, field, replace
from tempfile import TemporaryDirectory
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
import pandas as pd
import xlrd
from openpyxl import Workbook

from .common import (
    EMPTY_KEY_LABEL,
    FILENAME_MAX,
    ExcelFileError,
    PrismSheetError,
    Reporter,
    _open_xls,
    xlsx_input,
    atomic_output,
    ensure_dir,
    format_sheet_name,
    io_guard,
    is_xls_file,
    load_workbook,
    normalize_header,
    normalize_key,
    read_sheet_names,
    resolve_output_path,
    sanitize_filename,
    save_workbook,
    stream_frames,
    stream_workbook,
)
from .excel_guard import (
    FORMULA_EVALUATE_OR_BLOCK, SplitCache, inherit_vertical_merges,
    inspect_and_resolve_sheet, read_split_frame, sanitize_cell_value,
)
from .merger import XLS_STYLE_HINT
from .style_utils import (
    copy_cell_style,
    copy_row_height,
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
MODE_WORKSHEETS = "worksheets"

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
    cache: Optional[SplitCache] = None
    selected_sheets: Optional[Sequence[str]] = None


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
        if self.mode == MODE_WORKSHEETS:
            return f"拆分完成，已导出 {self.groups} 张工作表" + ("（旧版 .xls 仅保留数据）" if self.degraded else "")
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
    by_sheet = options.mode == MODE_WORKSHEETS
    if not by_sheet and options.header_row < 1:
        raise PrismSheetError("表头行号必须大于等于 1")
    if not by_sheet and not options.split_column:
        raise PrismSheetError("请选择拆分依据列")
    if options.mode not in (MODE_FILES, MODE_SHEETS, MODE_WORKSHEETS):
        raise PrismSheetError(f"未知的拆分模式：{options.mode}")

    if options.mode == MODE_FILES or by_sheet:
        if not options.output_dir:
            raise PrismSheetError("请指定输出目录")
        ensure_dir(options.output_dir)
    else:
        if not options.output_path:
            raise PrismSheetError("请指定输出工作簿路径")
        ensure_dir(os.path.dirname(options.output_path) or ".")

    if by_sheet:
        engine = _split_worksheets
        sheet_name = ""
        degraded = is_xls_file(source)
        if degraded:
            reporter.warn(XLS_STYLE_HINT)
    else:
        keep_style = bool(options.keep_style)
        degraded = False
        if keep_style and is_xls_file(source):
            reporter.warn(XLS_STYLE_HINT)
            keep_style = False
            degraded = True

        sheet_names = read_sheet_names(source)
        if not sheet_names:
            raise ExcelFileError("工作簿中没有任何工作表")
        if options.sheet_name and options.sheet_name not in sheet_names:
            raise ExcelFileError(f"未找到工作表「{options.sheet_name}」，请重新选择")
        sheet_name = options.sheet_name or sheet_names[0]

        reporter.info(
            "拆分依据：{} / Sheet「{}」/ 列「{}」/ 表头行 {} / 引擎：{}".format(
                os.path.basename(source),
                sheet_name,
                options.split_column,
                options.header_row,
                "openpyxl 保真" if keep_style else "pandas 极速",
            )
        )

        engine = _split_fidelity if keep_style else _split_fast
    if options.mode == MODE_FILES or by_sheet:
        # 先在同卷临时目录生成全部分组，取消或写入失败不会留下前几组结果。
        with io_guard(options.output_dir), TemporaryDirectory(
            dir=options.output_dir, prefix=".prism_"
        ) as stage:
            result = engine(replace(options, output_dir=stage), source, sheet_name, reporter)
            reporter.check_cancel()
            staged, result.outputs = result.outputs, []
            try:
                for key, tmp in zip(result.rows_by_group, staged, strict=True):
                    path = os.path.join(options.output_dir, _group_filename(key, options.output_dir))
                    target = _resolve_split_target(
                        path, [source], options.allow_overwrite, reporter, key, result.outputs
                    )
                    if options.allow_overwrite:
                        os.replace(tmp, target)
                    else:
                        os.rename(tmp, target)
                    result.outputs.append(target)
            except Exception:
                reporter.error(f"发布拆分结果失败，已有 {len(result.outputs)} 个文件写入 {options.output_dir}")
                raise
    else:
        result = engine(options, source, sheet_name, reporter)
    result.mode = options.mode
    result.degraded = degraded
    reporter.success(f"共输出 {len(result.outputs)} 个文件/Sheet")
    return result


@dataclass(frozen=True)
class SheetChoice:
    name: str
    hidden: bool
    empty: bool

    @property
    def recommended(self) -> bool:
        return not self.hidden and not self.empty


def scan_worksheets(path: str, reporter: Reporter) -> List[SheetChoice]:
    """只在整表模式探测空表。保留公式，避免无缓存公式被判为空白。"""
    choices = []
    with io_guard(path):
        if is_xls_file(path):
            with _open_xls(path) as book:
                for name in book.sheet_names():
                    reporter.check_cancel()
                    sheet = book.sheet_by_name(name)
                    empty = not any(str(v).strip() for i in range(sheet.nrows)
                                    for v in sheet.row_values(i))
                    choices.append(SheetChoice(name, bool(sheet.visibility), empty))
                    book.unload_sheet(name)
        else:
            with xlsx_input(path) as src, closing(openpyxl.load_workbook(
                src, read_only=True, data_only=False, keep_links=False
            )) as book:
                for ws in book.worksheets:
                    reporter.check_cancel()
                    ws.reset_dimensions()
                    empty = True
                    for row in ws.values:
                        if any(v is not None and str(v).strip() for v in row):
                            empty = False
                            break
                    choices.append(SheetChoice(ws.title, ws.sheet_state != "visible", empty))
    return choices


def _copy_xls_sheet(sheet, dst, datemode, reporter):
    rows = 0
    for r in range(sheet.nrows):
        if r % 256 == 0:
            reporter.check_cancel()
        populated = False
        for c, cell in enumerate(sheet.row(r)):
            if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                continue
            value = cell.value
            if cell.ctype == xlrd.XL_CELL_DATE:
                value = xlrd.xldate_as_datetime(value, datemode)
            elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                value = bool(value)
            elif cell.ctype == xlrd.XL_CELL_ERROR:
                value = xlrd.error_text_from_code.get(value, "#VALUE!")
            out = dst.cell(r + 1, c + 1, value)
            if cell.ctype == xlrd.XL_CELL_TEXT:
                out.data_type = "s"
            populated = True
        rows += populated
    return rows


def _copy_worksheet(src, dst, overrides, reporter):
    copy_sheet_view(src, dst)
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    copy_column_widths(src, dst)
    for row in src.row_dimensions:
        copy_row_height(src, dst, row, row)
    rows = set()
    styles = {}
    # 遍历已实例化单元格，避免远端样式把稀疏表扩展成巨大的矩形。
    for index, (pos, cell) in enumerate(src._cells.items()):
        if index % 2048 == 0:
            reporter.check_cancel()
        out = dst.cell(*pos)
        value, _ = sanitize_cell_value(overrides.get(pos, cell.value))
        out.value = value
        if isinstance(value, str) and cell.data_type != "e":
            out.data_type = "s"
        # 跨工作簿首次逐项注册样式，之后只复用目标簿内部的样式索引。
        if cell.has_style:
            key = cell.style_id
            if key not in styles:
                copy_cell_style(cell, out)
                styles[key] = copy(out._style)
            else:
                out._style = copy(styles[key])
        if out.value is not None:
            rows.add(pos[0])
    copy_merged_ranges(src, dst, 1, src.max_row, 1)
    return len(rows)


def _split_worksheets(options, source, _sheet_name, reporter):
    names = options.selected_sheets
    if names is None:
        names = [s.name for s in scan_worksheets(source, reporter) if s.recommended]
    if not names:
        raise PrismSheetError("请至少勾选一张工作表")
    if isinstance(names, str) or len(set(names)) != len(names):
        raise PrismSheetError("工作表列表无效或包含重复名称")
    result = SplitResult(groups=len(names))
    legacy = is_xls_file(source)
    reporter.check_cancel()
    with io_guard(source), (_open_xls(source) if legacy else closing(load_workbook(source))) as book:
        available = book.sheet_names() if legacy else [ws.title for ws in book.worksheets]
        for name in names:
            if name not in available:
                raise ExcelFileError(f"未找到工作表「{name}」，请重新读取")
        for index, name in enumerate(names, 1):
            reporter.check_cancel()
            audit = inspect_and_resolve_sheet(source, name, policy=options.formula_policy, reporter=reporter)
            result.warnings.extend(audit.warnings)
            target = os.path.join(options.output_dir, f"{index}.xlsx")
            with closing(Workbook()) as out:
                dst = out.active
                dst.title = name
                if legacy:
                    rows = _copy_xls_sheet(book.sheet_by_name(name), dst, book.datemode, reporter)
                    book.unload_sheet(name)
                else:
                    out.loaded_theme = book.loaded_theme
                    rows = _copy_worksheet(book[name], dst, audit.overrides, reporter)
                reporter.check_cancel()
                save_workbook(out, target)
            result.outputs.append(target)
            result.rows_by_group[name] = rows
            result.rows_total += rows
            reporter.info(f"[{index}/{len(names)}] 工作表「{name}」已生成")
            reporter.step(index, len(names))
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
        protected=[*protected, *written] if allow_overwrite else protected,
        allow_overwrite=allow_overwrite,
    )
    if os.path.basename(target) != filename:
        wanted = os.path.normcase(os.path.abspath(path))
        if any(os.path.normcase(os.path.abspath(p)) == wanted for p in written):
            reporter.warn(f"「{key}」清洗后与本次已输出的文件重名，已输出为 {os.path.basename(target)}")
        else:
            reporter.warn(f"目标文件「{filename}」已存在，为避免覆盖已输出为 {os.path.basename(target)}")
    return target


# --------------------------------------------------------------------------
# 极速引擎（pandas）
# --------------------------------------------------------------------------
def _group_frames(df: pd.DataFrame, column: str, empty_label: str):
    """按需取出每个分组，避免一次创建所有子表副本。"""
    keys = df[column].map(lambda v: normalize_key(v, empty_label))
    return df.groupby(keys, sort=True)


def _ensure_column(df: pd.DataFrame, column: str) -> None:
    """拆分依据列必须存在——在任何依赖该列的处理之前先给出友好的中文提示。"""
    if column not in df.columns:
        raise PrismSheetError(
            f"未找到拆分依据列「{column}」，可选列：{'、'.join(map(str, df.columns))}"
        )


def _split_fast(
    options: SplitOptions, source: str, sheet_name: str, reporter: Reporter
) -> SplitResult:
    _, df = read_split_frame(
        source, sheet_name, options.header_row, options.formula_policy, reporter, options.cache
    )
    reporter.check_cancel()
    reporter.info(f"读取完成：{len(df)} 行 × {len(df.columns)} 列")

    _ensure_column(df, options.split_column)
    df, inherited = inherit_vertical_merges(
        source, sheet_name, options.header_row, df, options.split_column, reporter,
        options.empty_label, options.cache
    )

    groups = _group_frames(df, options.split_column, options.empty_label)
    total = groups.ngroups
    if total == 0:
        raise PrismSheetError("没有可拆分的数据行")

    result = SplitResult(inherited_rows=inherited)
    protected = [source]

    if options.mode == MODE_FILES:
        for index, (key, sub) in enumerate(groups, start=1):
            reporter.check_cancel()
            target = os.path.join(options.output_dir, f"{index}.xlsx")

            # 原子写出：单个文件失败时不会留下半截文件
            with atomic_output(target) as tmp:
                with io_guard(target), stream_workbook(tmp, reporter) as wb:
                    stream_frames(wb, format_sheet_name(key), list(sub.columns), [sub], reporter)

            result.outputs.append(target)
            result.rows_by_group[key] = int(len(sub))
            reporter.info(f"[{index}/{total}] {key} ← {len(sub)} 行")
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
                with stream_workbook(tmp, reporter) as wb:
                    for index, (key, sub) in enumerate(groups, start=1):
                        reporter.check_cancel()
                        sheet = format_sheet_name(key, used_names)
                        used_names.append(sheet)
                        stream_frames(wb, sheet, list(sub.columns), [sub], reporter)
                        result.rows_by_group[key] = int(len(sub))
                        reporter.info(f"[{index}/{total}] Sheet「{sheet}」← {len(sub)} 行")
                        reporter.step(index, total)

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
                target = os.path.join(options.output_dir, f"{index}.xlsx")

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
                reporter.info(f"[{index}/{total}] {key} ← {len(rows)} 行")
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

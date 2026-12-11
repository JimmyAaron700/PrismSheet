# -*- coding: utf-8 -*-
"""core.merger —— 模块一：多表合并。

两种模式 × 两套引擎：

============  ====================================  ==========================
模式          极速引擎（pandas）                    保真引擎（openpyxl）
============  ====================================  ==========================
A 单 Sheet    ``read_excel`` + ``concat``           逐单元格拷贝值与样式
B 多 Sheet    逐表 ``to_excel`` 到同一工作簿        整表原样拷贝到新 Sheet
============  ====================================  ==========================

保真模式下模式 A 的口径（按需求约定）：
* 仅保留**首表**的标题区与表头行（``1..header_row``）以及列宽；
* 后续表从 ``header_row + 1`` 开始追加数据行；
* 列对齐按**表头名**映射，映射不到时给出警告并按列位置兜底。
"""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from .common import (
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
    read_dataframe,
    read_sheet_names,
    resolve_output_path,
    save_workbook,
    write_dataframe_to_excel,
)
from .excel_guard import (
    FORMULA_EVALUATE_OR_BLOCK,
    ExcelFormulaError,
    inspect_and_resolve_sheet,
)
from .style_utils import (
    copy_cell_style,
    copy_column_widths,
    copy_merged_ranges,
    copy_rows,
    copy_sheet_view,
    last_non_empty_row,
)

MODE_SINGLE_SHEET = "single_sheet"
MODE_MULTI_SHEET = "multi_sheet"

#: 输入含 .xls 时保真模式的降级提示（与需求文案保持一致）
XLS_STYLE_HINT = ".xls 暂不支持原样式保留，将自动降级为纯数据模式或请先另存为 .xlsx"


# --------------------------------------------------------------------------
# 参数与结果
# --------------------------------------------------------------------------
@dataclass
class MergeOptions:
    files: List[str]
    output_path: str
    mode: str = MODE_SINGLE_SHEET
    header_row: int = 1
    keep_style: bool = False
    add_source_column: bool = False
    source_column_name: str = "来源文件名"
    sheet_index: int = 0
    output_sheet_name: str = "合并结果"
    allow_overwrite: bool = False
    formula_policy: str = FORMULA_EVALUATE_OR_BLOCK
    merge_all_sheets: bool = False


@dataclass
class MergeResult:
    output_path: str
    files_processed: int = 0
    sheets_written: int = 0
    rows_written: int = 0
    mode: str = MODE_SINGLE_SHEET
    degraded: bool = False
    warnings: List[str] = field(default_factory=list)

    def describe(self) -> str:
        mode = "单 Sheet 纵向合并" if self.mode == MODE_SINGLE_SHEET else "多 Sheet 工作簿"
        parts = [
            f"{mode}完成",
            f"处理文件 {self.files_processed} 个",
            f"写入 Sheet {self.sheets_written} 个",
            f"数据行 {self.rows_written} 行",
        ]
        if self.degraded:
            parts.append("已降级为纯数据模式")
        return "，".join(parts)


# --------------------------------------------------------------------------
# 对外入口
# --------------------------------------------------------------------------
def should_degrade_style(files) -> bool:
    """输入中只要含 ``.xls``，保真模式就必须降级为纯数据模式。"""
    return any(is_xls_file(f) for f in files or [])


def merge_files(options: MergeOptions, reporter: Optional[Reporter] = None) -> MergeResult:
    """执行合并，返回 :class:`MergeResult`。所有异常均为 PrismSheetError 子类。"""
    reporter = reporter or Reporter()

    files = [str(f) for f in (options.files or [])]
    if not files:
        raise PrismSheetError("请先添加需要合并的 Excel 文件")
    for f in files:
        if not os.path.isfile(f):
            raise ExcelFileError(f"文件不存在：{f}")
    if options.header_row < 1:
        raise PrismSheetError("表头行号必须大于等于 1")
    if options.mode not in (MODE_SINGLE_SHEET, MODE_MULTI_SHEET):
        raise PrismSheetError(f"未知的合并模式：{options.mode}")

    output = str(options.output_path).strip()
    if not output:
        raise PrismSheetError("请指定输出文件路径")
    if not output.lower().endswith(".xlsx"):
        output += ".xlsx"
    ensure_dir(os.path.dirname(output) or ".")

    keep_style = bool(options.keep_style)
    degraded = False
    if keep_style and should_degrade_style(files):
        reporter.warn(XLS_STYLE_HINT)
        keep_style = False
        degraded = True

    resolved = resolve_output_path(output, protected=files, allow_overwrite=options.allow_overwrite)
    if resolved != output:
        reporter.warn(f"输出文件已存在或与源文件冲突，已自动改名为：{os.path.basename(resolved)}")

    reporter.info(
        "合并模式：{}；引擎：{}；表头行：{}".format(
            "A 纵向合并到同一 Sheet" if options.mode == MODE_SINGLE_SHEET else "B 合并到同一工作簿的不同 Sheet",
            "openpyxl 保真" if keep_style else "pandas 极速",
            options.header_row,
        )
    )

    if options.mode == MODE_SINGLE_SHEET:
        result = (
            _merge_single_fidelity(options, files, resolved, reporter)
            if keep_style
            else _merge_single_fast(options, files, resolved, reporter)
        )
    else:
        result = (
            _merge_multi_fidelity(options, files, resolved, reporter)
            if keep_style
            else _merge_multi_fast(options, files, resolved, reporter)
        )

    result.degraded = degraded
    result.mode = options.mode
    reporter.success(f"已输出：{result.output_path}")
    return result


# --------------------------------------------------------------------------
# 极速引擎（pandas）
# --------------------------------------------------------------------------
def _read_frames(options: MergeOptions, files: List[str], reporter: Reporter):
    """逐文件（或逐工作表）读取 DataFrame，并按需追加"来源文件名"列。"""
    frames: List[pd.DataFrame] = []
    read_errors: List[ExcelFileError] = []
    files_processed = 0
    total = len(files)
    for index, path in enumerate(files, start=1):
        reporter.check_cancel()
        reporter.info(f"读取 [{index}/{total}] {os.path.basename(path)}")
        try:
            if options.merge_all_sheets:
                targets = read_sheet_names(path)
                if not targets:
                    raise ExcelFileError(f"{os.path.basename(path)}：工作簿中没有任何工作表")
            else:
                targets = [options.sheet_index]
        except ExcelFormulaError:
            raise
        except ExcelFileError as exc:
            if is_xls_file(path):
                raise
            read_errors.append(exc)
            reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
            reporter.step(index, total)
            continue

        file_had_data = False
        for target_sheet in targets:
            try:
                audit = inspect_and_resolve_sheet(
                    path,
                    target_sheet,
                    policy=options.formula_policy,
                    reporter=reporter,
                )
                df = read_dataframe(
                    path,
                    target_sheet,
                    options.header_row,
                    overrides=audit.overrides,
                )
            except ExcelFormulaError:
                raise
            except ExcelFileError as exc:
                if is_xls_file(path):
                    raise
                read_errors.append(exc)
                reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
                continue
            if df.empty or len(df.columns) == 0:
                sheet_tag = f"[{target_sheet}]" if options.merge_all_sheets else ""
                reporter.warn(f"{os.path.basename(path)}{sheet_tag}：完全空白或没有数据行，已跳过")
                continue
            if options.add_source_column:
                if options.source_column_name in df.columns:
                    raise PrismSheetError(
                        f"来源列名称「{options.source_column_name}」与 "
                        f"{os.path.basename(path)} 的现有列重名，请换一个名称；为避免覆盖原始数据，已停止合并"
                    )
                source_val = (
                    f"{Path(path).stem} - {target_sheet}"
                    if options.merge_all_sheets and len(targets) > 1
                    else Path(path).stem
                )
                df[options.source_column_name] = source_val
            frames.append(df)
            file_had_data = True
            reporter.info(f"    → {len(df)} 行 × {len(df.columns)} 列")

        if file_had_data:
            files_processed += 1
        reporter.step(index, total)
    if not frames and read_errors:
        raise read_errors[0]
    return frames, files_processed


def _merge_single_fast(
    options: MergeOptions, files: List[str], output: str, reporter: Reporter
) -> MergeResult:
    frames, files_processed = _read_frames(options, files, reporter)
    if not frames:
        raise ExcelFileError("没有可合并的有效数据行")
    reporter.info("正在纵向拼接…")
    merged = pd.concat(frames, ignore_index=True, sort=False)

    # 原子写出：失败/取消时不会在目标位置留下半截文件
    with atomic_output(output) as tmp:
        with io_guard(output):
            write_dataframe_to_excel(
                merged,
                tmp,
                sheet_name=format_sheet_name(options.output_sheet_name),
                reporter=reporter,
            )

    return MergeResult(
        output_path=output,
        files_processed=files_processed,
        sheets_written=1,
        rows_written=int(len(merged)),
    )


def _merge_multi_fast(
    options: MergeOptions, files: List[str], output: str, reporter: Reporter
) -> MergeResult:
    total = len(files)
    used_names: List[str] = []
    read_errors: List[ExcelFileError] = []
    files_processed = 0
    rows = 0

    # 原子写出：循环中途失败或被取消时，临时文件会被清理，不留下"缺 Sheet 的半成品"
    with atomic_output(output) as tmp:
        with io_guard(output):
            with pd.ExcelWriter(tmp, engine="openpyxl") as writer:
                for index, path in enumerate(files, start=1):
                    reporter.check_cancel()
                    reporter.info(f"读取 [{index}/{total}] {os.path.basename(path)}")
                    try:
                        if options.merge_all_sheets:
                            targets = read_sheet_names(path)
                            if not targets:
                                raise ExcelFileError(f"{os.path.basename(path)}：工作簿中没有任何工作表")
                        else:
                            targets = [options.sheet_index]
                    except ExcelFormulaError:
                        if not writer.book.sheetnames:
                            writer.book.create_sheet("Sheet")
                        raise
                    except ExcelFileError as exc:
                        if is_xls_file(path):
                            if not writer.book.sheetnames:
                                writer.book.create_sheet("Sheet")
                            raise
                        read_errors.append(exc)
                        reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
                        reporter.step(index, total)
                        continue

                    file_had_sheet = False
                    for target_sheet in targets:
                        try:
                            audit = inspect_and_resolve_sheet(
                                path,
                                target_sheet,
                                policy=options.formula_policy,
                                reporter=reporter,
                            )
                            df = read_dataframe(
                                path,
                                target_sheet,
                                options.header_row,
                                overrides=audit.overrides,
                            )
                        except ExcelFormulaError:
                            if not writer.book.sheetnames:
                                writer.book.create_sheet("Sheet")
                            raise
                        except ExcelFileError as exc:
                            if is_xls_file(path):
                                if not writer.book.sheetnames:
                                    writer.book.create_sheet("Sheet")
                                raise
                            read_errors.append(exc)
                            reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
                            continue
                        if df.empty or len(df.columns) == 0:
                            keep_header_only = len(files) == 1 and len(targets) == 1 and len(df.columns) > 0
                            if not keep_header_only:
                                reporter.warn(f"{os.path.basename(path)}：完全空白或没有数据行，已跳过")
                                continue
                        raw_sheet_label = (
                            f"{Path(path).stem} - {target_sheet}"
                            if options.merge_all_sheets and len(targets) > 1
                            else Path(path).stem
                        )
                        sheet_name = format_sheet_name(raw_sheet_label, used_names)
                        used_names.append(sheet_name)
                        write_dataframe_to_excel(df, writer, sheet_name=sheet_name, reporter=reporter)
                        rows += len(df)
                        file_had_sheet = True
                        reporter.info(f"    → Sheet「{sheet_name}」{len(df)} 行")
                    if file_had_sheet:
                        files_processed += 1
                    reporter.step(index, total)
                if not used_names:
                    # 让 ExcelWriter 能正常关闭；随后抛出真正的读取错误，atomic_output
                    # 会删除这个仅用于避免二次异常的临时占位工作簿。
                    writer.book.create_sheet("Sheet")
            if not used_names:
                if read_errors:
                    raise read_errors[0]
                raise ExcelFileError("没有可合并的有效数据行")

    return MergeResult(
        output_path=output,
        files_processed=files_processed,
        sheets_written=len(used_names),
        rows_written=int(rows),
    )


# --------------------------------------------------------------------------
# 保真引擎（openpyxl）
# --------------------------------------------------------------------------
def _pick_sheet(wb, sheet_index: int, path: str, reporter: Reporter):
    names = wb.sheetnames
    if not names:
        raise ExcelFileError(f"{os.path.basename(path)}：工作簿中没有任何工作表")
    if not 0 <= sheet_index < len(names):
        raise ExcelFileError(
            f"{os.path.basename(path)}：工作表序号 {sheet_index + 1} 超出范围（共 {len(names)} 个）"
        )
    picked = names[sheet_index]
    if len(names) > 1:
        skipped = "、".join(n for n in names if n != picked)
        reporter.info(
            f"    {os.path.basename(path)} 含 {len(names)} 个 Sheet，已取「{picked}」，忽略：{skipped}"
        )
    return wb[picked]


def _iter_target_sheets(wb, options: MergeOptions, path: str, reporter: Reporter):
    names = wb.sheetnames
    if not names:
        raise ExcelFileError(f"{os.path.basename(path)}：工作簿中没有任何工作表")
    if options.merge_all_sheets:
        return [(name, wb[name]) for name in names]
    ws = _pick_sheet(wb, options.sheet_index, path, reporter)
    return [(ws.title, ws)]


def _raw_header_values(ws, header_row: int, overrides: Optional[Dict[Tuple[int, int], Any]]) -> List[Any]:
    max_col = ws.max_column or 0
    if overrides:
        for (r, c) in overrides:
            if r == header_row and c > max_col:
                max_col = c
    raw = []
    for c in range(1, max_col + 1):
        if overrides and (header_row, c) in overrides:
            raw.append(overrides[(header_row, c)])
        else:
            raw.append(ws.cell(row=header_row, column=c).value)
    return raw


def _build_col_map(
    ws,
    header_row: int,
    target_index: Dict[str, int],
    target_count: int,
    path: str,
    reporter: Reporter,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
) -> Dict[int, int]:
    """按表头名把源列映射到首表列；完全对不上时退回按位置对齐。"""
    raw = _raw_header_values(ws, header_row, overrides)
    names = normalize_header(raw)

    col_map: Dict[int, int] = {}
    unknown: List[str] = []
    for idx, name in enumerate(names, start=1):
        dst = target_index.get(name)
        if dst is None:
            unknown.append(name)
        else:
            col_map[idx] = dst

    base = os.path.basename(path)
    if not col_map:
        reporter.warn(f"{base}：表头与首表完全对不上，已按列位置对齐")
        col_map = {idx: idx for idx in range(1, min(len(names), target_count) + 1)}
        return col_map

    if unknown:
        shown = "、".join(unknown[:8]) + ("…" if len(unknown) > 8 else "")
        reporter.warn(f"{base}：以下列不在首表结构中，已忽略 → {shown}")

    present = set(names)
    absent = [n for n in target_index if n not in present]
    if absent:
        shown = "、".join(absent[:8]) + ("…" if len(absent) > 8 else "")
        reporter.warn(f"{base}：首表中的以下列在该文件中缺失，将留空 → {shown}")

    return col_map


def _write_source_header(dst_ws, header_row: int, col: int, title: str, first_ws) -> None:
    """写入"来源文件名"表头，并沿用左侧相邻表头单元格的样式。"""
    cell = dst_ws.cell(row=header_row, column=col, value=title)
    ref = first_ws.cell(row=header_row, column=max(1, col - 1))
    copy_cell_style(ref, cell)


def _write_source_values(
    dst_ws,
    dst_start: int,
    count: int,
    col: int,
    value: str,
    src_ws,
    src_start: int,
    col_map: Dict[int, int],
) -> None:
    """写入"来源文件名"数据列，样式取该行首个有效列，但强制文本格式。"""
    ref_col = min(col_map) if col_map else 1
    for offset in range(count):
        cell = dst_ws.cell(row=dst_start + offset, column=col, value=value)
        ref = src_ws.cell(row=src_start + offset, column=ref_col)
        copy_cell_style(ref, cell)
        cell.number_format = "General"


def _merge_single_fidelity(
    options: MergeOptions, files: List[str], output: str, reporter: Reporter
) -> MergeResult:
    header_row = options.header_row
    warnings: List[str] = []
    read_errors: List[ExcelFileError] = []
    dst_wb = None
    total_rows = 0
    files_processed = 0
    sanitized_counter = [0]
    total = len(files)

    try:
        # 首个"有数据且可读"的文件才确定目标结构；空白或损坏的前置文件不会拖垮整批。
        for index, path in enumerate(files, start=1):
            reporter.check_cancel()
            reporter.info(f"读取 [{index}/{total}] {os.path.basename(path)}")
            wb = None
            try:
                wb = load_workbook(path)
                targets = _iter_target_sheets(wb, options, path, reporter)
            except ExcelFormulaError:
                if wb is not None:
                    wb.close()
                raise
            except ExcelFileError as exc:
                if wb is not None:
                    wb.close()
                read_errors.append(exc)
                reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
                reporter.step(index, total)
                continue

            file_had_data = False
            try:
                for sheet_title, ws in targets:
                    audit = inspect_and_resolve_sheet(
                        path,
                        sheet_title,
                        policy=options.formula_policy,
                        reporter=reporter,
                    )
                    overrides = audit.overrides
                    last_row = last_non_empty_row(ws, header_row + 1, overrides=overrides)
                    if last_row < header_row + 1:
                        sheet_tag = f"[{sheet_title}]" if options.merge_all_sheets else ""
                        reporter.warn(f"{os.path.basename(path)}{sheet_tag}：完全空白或没有数据行，已跳过")
                        continue

                    if dst_wb is None:
                        first_ws = ws
                        dst_wb = Workbook()
                        dst_ws = dst_wb.active
                        dst_ws.title = format_sheet_name(options.output_sheet_name)

                        # 目标列结构以首个有效表表头为准。
                        raw_header = _raw_header_values(first_ws, header_row, overrides)
                        target_headers = normalize_header(raw_header)
                        target_index = {name: idx + 1 for idx, name in enumerate(target_headers)}
                        target_count = len(target_headers)
                        if options.add_source_column and options.source_column_name in target_index:
                            raise PrismSheetError(
                                f"来源列名称「{options.source_column_name}」与 "
                                f"{os.path.basename(path)} 的现有列重名，请换一个名称；"
                                "为避免生成重复表头，已停止合并"
                            )

                        copy_rows(
                            first_ws,
                            dst_ws,
                            1,
                            header_row,
                            1,
                            overrides=overrides,
                            sanitized_counter=sanitized_counter,
                        )
                        copy_column_widths(first_ws, dst_ws)
                        copy_merged_ranges(first_ws, dst_ws, 1, header_row, 1)
                        copy_sheet_view(first_ws, dst_ws)

                        source_col = target_count + 1 if options.add_source_column else None
                        if source_col:
                            _write_source_header(
                                dst_ws, header_row, source_col, options.source_column_name, first_ws
                            )
                            dst_ws.column_dimensions[get_column_letter(source_col)].width = 28
                        dest_row = header_row + 1

                    col_map = _build_col_map(
                        ws, header_row, target_index, target_count, path, reporter, overrides=overrides
                    )
                    copied = copy_rows(
                        ws,
                        dst_ws,
                        header_row + 1,
                        last_row,
                        dest_row,
                        col_map,
                        overrides=overrides,
                        sanitized_counter=sanitized_counter,
                    )
                    copy_merged_ranges(ws, dst_ws, header_row + 1, last_row, dest_row, col_map)

                    if source_col:
                        src_label = (
                            f"{Path(path).stem} - {sheet_title}"
                            if options.merge_all_sheets and len(targets) > 1
                            else Path(path).stem
                        )
                        _write_source_values(
                            dst_ws, dest_row, copied, source_col, src_label, ws, header_row + 1, col_map
                        )

                    dest_row += copied
                    total_rows += copied
                    file_had_data = True
                    reporter.info(f"    → 追加 {copied} 行")
                if file_had_data:
                    files_processed += 1
                reporter.step(index, total)
            finally:
                wb.close()

        if dst_wb is None:
            if read_errors:
                raise read_errors[0]
            raise ExcelFileError("没有可合并的有效数据行")
        if sanitized_counter[0]:
            reporter.warn(f"已自动清理 {sanitized_counter[0]} 处表格非法控制字符、超长文本或无限大数值")
        save_workbook(dst_wb, output)
    finally:
        if dst_wb is not None:
            dst_wb.close()

    return MergeResult(
        output_path=output,
        files_processed=files_processed,
        sheets_written=1,
        rows_written=total_rows,
        warnings=warnings,
    )


def _merge_multi_fidelity(
    options: MergeOptions, files: List[str], output: str, reporter: Reporter
) -> MergeResult:
    if options.header_row != 1:
        reporter.info("模式 B 保真模式会整表原样复制，表头行号设置不生效")

    dst_wb = Workbook()
    try:
        dst_wb.remove(dst_wb.active)

        used_names: List[str] = []
        read_errors: List[ExcelFileError] = []
        files_processed = 0
        total_rows = 0
        sanitized_counter = [0]
        total = len(files)

        for index, path in enumerate(files, start=1):
            reporter.check_cancel()
            reporter.info(f"读取 [{index}/{total}] {os.path.basename(path)}")

            src_wb = None
            try:
                src_wb = load_workbook(path)
                targets = _iter_target_sheets(src_wb, options, path, reporter)
            except ExcelFormulaError:
                if src_wb is not None:
                    src_wb.close()
                raise
            except ExcelFileError as exc:
                if src_wb is not None:
                    src_wb.close()
                read_errors.append(exc)
                reporter.error(f"{os.path.basename(path)} 读取失败，已跳过：{exc}")
                reporter.step(index, total)
                continue

            file_had_sheet = False
            try:
                for sheet_title, src_ws in targets:
                    audit = inspect_and_resolve_sheet(
                        path,
                        sheet_title,
                        policy=options.formula_policy,
                        reporter=reporter,
                    )
                    overrides = audit.overrides
                    last_row = last_non_empty_row(src_ws, 1, overrides=overrides)
                    if last_row <= options.header_row:
                        keep_header_only = (
                            len(files) == 1 and len(targets) == 1 and last_row == options.header_row
                        )
                        if not keep_header_only:
                            reporter.warn(f"{os.path.basename(path)}：完全空白或没有数据行，已跳过")
                            continue

                    raw_sheet_label = (
                        f"{Path(path).stem} - {sheet_title}"
                        if options.merge_all_sheets and len(targets) > 1
                        else Path(path).stem
                    )
                    sheet_name = format_sheet_name(raw_sheet_label, used_names)
                    used_names.append(sheet_name)
                    dst_ws = dst_wb.create_sheet(title=sheet_name)

                    copy_rows(
                        src_ws,
                        dst_ws,
                        1,
                        last_row,
                        1,
                        overrides=overrides,
                        sanitized_counter=sanitized_counter,
                    )
                    copy_merged_ranges(src_ws, dst_ws, 1, last_row, 1)
                    copy_column_widths(src_ws, dst_ws)
                    copy_sheet_view(src_ws, dst_ws)

                    # 整表复制时标题区也原样保留，统计"数据行"时按用户设置的表头行号扣除
                    rows = last_row - options.header_row
                    total_rows += rows
                    file_had_sheet = True
                    reporter.info(f"    → Sheet「{sheet_name}」{rows} 行")
                if file_had_sheet:
                    files_processed += 1
                reporter.step(index, total)
            finally:
                src_wb.close()

        if not used_names:
            if read_errors:
                raise read_errors[0]
            raise ExcelFileError("没有可合并的有效数据行")

        if sanitized_counter[0]:
            reporter.warn(f"已自动清理 {sanitized_counter[0]} 处表格非法控制字符、超长文本或无限大数值")
        save_workbook(dst_wb, output)
    finally:
        dst_wb.close()

    return MergeResult(
        output_path=output,
        files_processed=files_processed,
        sheets_written=len(used_names),
        rows_written=total_rows,
    )

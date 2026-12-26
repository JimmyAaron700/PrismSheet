"""按同名字段对比两张表，保留 Excel 源行号和原始值类型。"""
from __future__ import annotations

import os
from contextlib import closing
from dataclasses import dataclass
from typing import Any

import openpyxl
import xlrd
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .common import (
    PrismSheetError, Reporter, _open_xls, atomic_output, ensure_dir, io_guard,
    is_xls_file, read_header_row, resolve_output_path, stream_workbook, xlsx_input,
)
from .excel_guard import inspect_and_resolve_sheet, sanitize_cell_value


@dataclass(frozen=True)
class TableSource:
    path: str
    sheet: str
    header: int = 1
    expected_columns: tuple[str, ...] | None = None


@dataclass(frozen=True)
class CompareOptions:
    old: TableSource
    new: TableSource
    keys: tuple[str, ...]
    output_dir: str
    fields: tuple[str, ...] | None = None


@dataclass
class CompareResult:
    path: str
    added: int = 0
    removed: int = 0
    changed: int = 0
    cells: int = 0
    unchanged: int = 0
    duplicates: int = 0
    empty: int = 0

    def describe(self):
        return (f"新增 {self.added} 行，删除 {self.removed} 行，变更 {self.changed} 行"
                f"（{self.cells} 处），未变 {self.unchanged} 行。"
                f"重复键涉及 {self.duplicates} 行，空键 {self.empty} 行。")


def _blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def _typed(value):
    # Excel 数字 1 与 1.0 相等，布尔值 True 和文本“1”必须分别处理。
    kind = float if type(value) in (int, float) else type(value)
    return kind, value


def headers(source: TableSource) -> tuple[str, ...]:
    raw = read_header_row(source.path, source.sheet, source.header)
    while raw and _blank(raw[-1]):
        raw.pop()
    if not raw or any(_blank(value) for value in raw):
        raise PrismSheetError(f"「{source.sheet}」第 {source.header} 行表头为空或含空列名，请检查表头行")
    names = tuple(str(value).strip() for value in raw)
    if len(names) != len(set(names)):
        raise PrismSheetError(f"「{source.sheet}」有重复列名，请先调整表头，避免误配")
    return names


def _xls_value(cell, datemode):
    if cell.ctype in (xlrd.XL_CELL_BLANK, xlrd.XL_CELL_EMPTY):
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        return xlrd.xldate_as_datetime(cell.value, datemode)
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    return cell.value


def _values(source):
    if is_xls_file(source.path):
        with _open_xls(source.path) as book:
            sheet = book.sheet_by_name(source.sheet)
            for r in range(source.header, sheet.nrows):
                yield tuple(_xls_value(c, book.datemode) for c in sheet.row(r))
    else:
        with xlsx_input(source.path) as src, closing(openpyxl.load_workbook(
            src, read_only=True, data_only=True, keep_links=False
        )) as book:
            sheet = book[source.sheet]
            sheet.reset_dimensions()
            yield from sheet.iter_rows(min_row=source.header + 1, values_only=True)


@dataclass
class _Table:
    columns: tuple[str, ...]
    rows: list[tuple[int, tuple, tuple | None]]
    index: dict[tuple, tuple]
    repeated: set[tuple]


def _read(source, keys, reporter):
    reporter.check_cancel()
    reporter.info(f"读取 {os.path.basename(source.path)} · {source.sheet}")
    names = headers(source)
    if source.expected_columns is not None and names != source.expected_columns:
        raise PrismSheetError(f"「{source.sheet}」表头已变化，请重新选择文件")
    missing = [name for name in keys if name not in names]
    if missing:
        raise PrismSheetError(f"「{source.sheet}」缺少关键字段：{'、'.join(missing)}")
    positions = [names.index(name) for name in keys]
    audit = inspect_and_resolve_sheet(source.path, source.sheet, reporter=reporter)
    fixes = {}
    for (row, col), value in audit.overrides.items():
        fixes.setdefault(row, {})[col - 1] = value
    table = _Table(names, [], {}, set())
    width = len(names)
    with io_guard(source.path), closing(_values(source)) as rows:
        for number, values in enumerate(rows, source.header + 1):
            if number % 512 == 0:
                reporter.check_cancel()
            changes = fixes.get(number)
            if changes:
                cells = list(values)
                cells.extend([None] * (max(changes) + 1 - len(cells)))
                for col, value in changes.items():
                    cells[col] = value
                values = tuple(cells)
            if any(v is not None for v in values[width:]):
                raise PrismSheetError(f"「{source.sheet}」第 {number} 行数据超出表头范围，请补齐列名")
            if all(v is None or v == "" for v in values):
                continue
            values = values[:width] + (None,) * (width - len(values))
            key = None
            if not any(_blank(values[i]) for i in positions):
                key = tuple(_typed(values[i]) for i in positions)
                if key in table.index:
                    table.repeated.add(key)
                else:
                    table.index[key] = (number, values)
            table.rows.append((number, values, key))
    return table


class _ReportSheet:
    def __init__(self, book, title, columns):
        if len(columns) > 16384:
            raise PrismSheetError(f"「{title}」超过 Excel 列数上限")
        self.ws = book.create_sheet(title)
        self.ws.freeze_panes = "A2"
        self.count = 0
        self.end = get_column_letter(len(columns))
        for n, name in enumerate(columns, 1):
            self.ws.column_dimensions[get_column_letter(n)].width = (
                52 if title == "概览" and n == 2 else max(17, min(36, len(name) * 2 + 4))
            )
        self.append(columns)

    def append(self, values):
        if self.count >= 1048576:
            raise PrismSheetError(f"「{self.ws.title}」超过 Excel 行数上限，请缩小比对范围")
        cells = []
        for value in values:
            value, _ = sanitize_cell_value(value)
            cell = WriteOnlyCell(self.ws, value=value)
            if isinstance(value, str):
                cell.data_type = "s"
            if not self.count:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="265D79")
            cells.append(cell)
        self.ws.append(cells)
        self.count += 1

    def finish(self):
        self.ws.auto_filter.ref = f"A1:{self.end}{self.count}"


def _write(book, options, old, new, fields, result, reporter):
    columns = tuple(dict.fromkeys(old.columns + new.columns))
    summary = _ReportSheet(book, "概览", ("项目", "内容"))
    added = _ReportSheet(book, "新增", ("新表行号", *new.columns))
    removed = _ReportSheet(book, "删除", ("原表行号", *old.columns))
    changed = _ReportSheet(book, "变更", (*options.keys, "原表行号", "新表行号", "字段", "原值", "新值"))
    duplicates = _ReportSheet(book, "重复键", ("来源", "源行号", *columns))
    empty = _ReportSheet(book, "空键", ("来源", "源行号", *columns))
    blocked = old.repeated | new.repeated
    old_pos = {name: i for i, name in enumerate(old.columns)}
    new_pos = {name: i for i, name in enumerate(new.columns)}
    pairs = [(name, old_pos[name], new_pos[name]) for name in fields]
    key_cols = [old_pos[k] for k in options.keys]
    for label, table, other in (("原表", old, new), ("新表", new, old)):
        positions = old_pos if table is old else new_pos
        for i, (number, row, key) in enumerate(table.rows):
            if i % 256 == 0:
                reporter.check_cancel()
            if key is None or key in blocked:
                target = empty if key is None else duplicates
                target.append([label, number, *(row[positions[c]] if c in positions else None for c in columns)])
            elif key not in other.index:
                (removed if table is old else added).append((number, *row))
            elif table is old:
                new_number, right = new.index[key]
                before = changed.count
                for name, a, b in pairs:
                    if _typed(row[a]) != _typed(right[b]):
                        changed.append([*(row[k] for k in key_cols), number, new_number, name, row[a], right[b]])
                if before == changed.count:
                    result.unchanged += 1
                else:
                    result.changed += 1
    result.added = added.count - 1
    result.removed = removed.count - 1
    result.cells = changed.count - 1
    result.duplicates = duplicates.count - 1
    result.empty = empty.count - 1
    for label, source, table, other in (("原表", options.old, old, new), ("新表", options.new, new, old)):
        summary.append((label, f"{os.path.basename(source.path)} / {source.sheet} / 表头第 {source.header} 行"))
        summary.append((label + "数据行", len(table.rows)))
        other_names = set(other.columns)
        for col in table.columns:
            if col not in other_names:
                summary.append(("仅" + label + "有的列", col))
    for label, names in (("关键字段", options.keys), ("比对字段", fields)):
        summary.append((label, "、".join(names) or "无，仅比对记录增删"))
    for label, value in (("新增行", result.added), ("删除行", result.removed),
                         ("变更行", result.changed), ("变更单元格", result.cells),
                         ("未变行", result.unchanged), ("重复键涉及行", result.duplicates),
                         ("空键行", result.empty)):
        summary.append((label, value))
    summary.append(("异常处理", "任一侧重复的键，两侧相关行均排除。任一关键字段为空的行不参与匹配。"))
    for sheet in (summary, added, removed, changed, duplicates, empty):
        sheet.finish()


def _snapshot(path):
    with io_guard(path):
        stat = os.stat(path)
        return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


def compare_tables(options: CompareOptions, reporter: Reporter | None = None) -> CompareResult:
    reporter = reporter or Reporter()
    if isinstance(options.keys, str) or not options.keys or len(set(options.keys)) != len(options.keys):
        raise PrismSheetError("请至少选择一个关键字段，且不能重复")
    if not options.output_dir:
        raise PrismSheetError("请选择输出目录")
    paths = (options.old.path, options.new.path)
    snapshots = [_snapshot(path) for path in paths]
    old = _read(options.old, options.keys, reporter)
    reporter.step(1, 4)
    new = _read(options.new, options.keys, reporter)
    reporter.step(2, 4)
    if snapshots != [_snapshot(path) for path in paths]:
        raise PrismSheetError("读取期间源文件已变化，请重新选择文件后比对")
    candidates = set(new.columns).difference(options.keys)
    common = [c for c in old.columns if c in candidates]
    fields = common if options.fields is None else options.fields
    if isinstance(fields, str) or len(set(fields)) != len(fields) or not set(fields).issubset(common):
        raise PrismSheetError("比对字段无效或表头已变化，请重新选择")
    reporter.check_cancel()
    directory = ensure_dir(options.output_dir)
    path = resolve_output_path(os.path.join(directory, "两表比对.xlsx"), [options.old.path, options.new.path])
    result = CompareResult(path)
    with io_guard(path), atomic_output(path) as tmp, stream_workbook(tmp, reporter) as book:
        _write(book, options, old, new, fields, result, reporter)
        reporter.step(3, 4)
    reporter.step(4, 4)
    reporter.success(result.describe())
    return result

"""按文件扫描、按表识别、按同名字段批量调整。输入始终只读。"""
from __future__ import annotations

from bisect import bisect_left
from collections import Counter
from contextlib import closing
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from .clean_rules import Profile, Settings, blank, convert, effective_type
from .common import (
    ExcelFileError, Reporter, _open_xls, ensure_dir, io_guard, is_xls_file, load_workbook,
    resolve_output_path, sanitize_filename, save_workbook, utf16_length, xls_cell_value,
)
from .excel_guard import sanitize_cell_value


@dataclass
class SheetPlan:
    title: str
    header: int
    fields: dict[int, tuple[str, int]]
    profiles: dict[int, Profile]
    rows: list[int]
    cols: list[int]
    protected: bool


@dataclass
class FilePlan:
    path: str
    stamp: tuple
    names: tuple[str, ...]
    sheets: list[SheetPlan]


@dataclass
class Result:
    paths: list[str] = field(default_factory=list)
    changed: int = 0
    numbers: int = 0
    dates: int = 0
    rows: int = 0
    cols: int = 0
    invalid: int = 0
    skipped: int = 0

    def describe(self):
        return (f"已输出 {len(self.paths)} 个文件，修改 {self.changed} 格\n"
                f"转为数字 {self.numbers} 格，转为日期 {self.dates} 格\n"
                f"删除 {self.rows} 行、{self.cols} 列"
                + (f"\n保留无法转换的值 {self.invalid} 格，详见日志" if self.invalid else "")
                + (f"\n{self.skipped} 张表因引用或布局保护未删行列" if self.skipped else ""))


def _stamp(path):
    stat = Path(path).stat()
    return stat.st_size, stat.st_mtime_ns, stat.st_ino


def _assign(cell, value):
    cell.value = value
    if isinstance(value, str):
        cell.data_type = "s"  # 去除前导空白后也不能将文本变成公式或错误码。


def _load(path, reporter):
    if not is_xls_file(path):
        book = load_workbook(path, data_only=False)
        book.template = False
        return book
    # BIFF 只复制数据、日期类型、合并区域、列宽和可见性。xlrd 只能提供公式缓存。
    book = Workbook()
    book.remove(book.active)
    with _open_xls(path, formatting_info=True) as source:
        for sheet in source.sheets():
            ws = book.create_sheet(sheet.name)
            ws.sheet_state = ("visible", "hidden", "veryHidden")[sheet.visibility]
            for i, info in sheet.colinfo_map.items():
                if i < sheet.ncols:
                    dim = ws.column_dimensions[get_column_letter(i + 1)]
                    dim.width = max(10, info.width / 256)
                    dim.hidden = bool(info.hidden)
            for r in range(sheet.nrows):
                if r % 256 == 0:
                    reporter.check_cancel()
                for c, raw in enumerate(sheet.row(r)):
                    value = xls_cell_value(raw, source.datemode)
                    if raw.ctype == 5:
                        raise ExcelFileError(f"{sheet.name}!{get_column_letter(c+1)}{r+1} 含错误值 {value}")
                    if value is not None and value != "":
                        if isinstance(value, str):
                            value, warning = sanitize_cell_value(value)
                            if warning:
                                reporter.warn(f"{sheet.name}!{get_column_letter(c+1)}{r+1} {warning}")
                        _assign(ws.cell(r+1, c+1), value)
            for r1, r2, c1, c2 in sheet.merged_cells:
                ws.merge_cells(start_row=r1+1, end_row=r2, start_column=c1+1, end_column=c2)
    return book


def _linked(book):
    # openpyxl 不会在移位时改写公式、图形、筛选、表区域和跨表引用。
    return bool(book.defined_names or book.chartsheets or any(
        ws.tables or ws.auto_filter.ref or ws.conditional_formatting or ws.data_validations.count
        or ws._charts or ws._images or ws.defined_names or ws.print_area or ws.print_title_rows
        or ws.print_title_cols or ws._pivots
        or any(c.data_type == "f" or c.hyperlink for c in ws._cells.values())
        for ws in book.worksheets))


def _auto_header(ws):
    """在已加载的工作表上选靠前的完整行。下一行的类型不参与评分。"""
    counts = Counter(r for (r, _), cell in ws._cells.items() if r <= 20 and not blank(cell.value))
    if not counts:
        return 1
    width = max(counts.values())
    titles = {area.min_row for area in ws.merged_cells.ranges if area.max_col > area.min_col}
    for r in sorted(counts):
        if counts[r] >= max(min(2, width), width * 0.8) and (r not in titles or counts[r] > 1):
            return r
    return min(counts)


def _profile(ws, header, linked, reporter):
    filled_rows, filled_cols, headers, profiles = set(), set(), {}, {}
    last, width = 0, 0
    for i, ((r, c), cell) in enumerate(ws._cells.items()):
        if i % 1024 == 0:
            reporter.check_cancel()
        value = cell.value
        if value is None and not cell.comment and not cell.hyperlink:
            continue
        last, width = max(last, r), max(width, c)
        if not blank(value) or cell.comment or cell.hyperlink:
            filled_rows.add(r)
            filled_cols.add(c)
        if r == header and not blank(value):
            headers[c] = str(value).strip()
    if not filled_rows:
        return None
    if not headers:
        raise ExcelFileError(f"「{ws.title}」第 {header} 行没有表头，请调整表头行")
    for area in ws.merged_cells.ranges:
        filled_rows.update(range(area.min_row, area.max_row + 1))
        filled_cols.update(range(area.min_col, area.max_col + 1))
    counts = Counter(headers.values())
    fields = {}
    for c in range(1, width + 1):
        if c not in filled_cols:
            continue
        name = headers.get(c, "")
        # 重复表头或无名称时附加原列号，避免同一张表的两列共用规则。
        fields[c] = (name, c if not name or counts[name] > 1 else 0)
        profiles[c] = Profile(name)
    for i, ((r, c), cell) in enumerate(ws._cells.items()):
        if i % 1024 == 0:
            reporter.check_cancel()
        if r > header and c in profiles and cell.data_type not in ("f", "e"):
            profiles[c].add(cell.value)
    rows = [r for r in range(header + 1, last + 1) if r not in filled_rows]
    cols = [c for c in range(1, width + 1) if c not in filled_cols]
    if ws.freeze_panes:
        pane = ws[ws.freeze_panes]
        linked |= bool((rows and rows[0] < pane.row) or (cols and cols[0] < pane.column))
    return SheetPlan(ws.title, header, fields, profiles, rows, cols, linked)


def scan_files(files, sheet=0, header=0, reporter=None):
    """sheet=0 取第一张，None 取全部，字符串按名称。header=0 逐表自动识别。"""
    reporter = reporter or Reporter()
    plans = []
    for path in files:
        reporter.check_cancel()
        with io_guard(path):
            stamp = _stamp(path)
            with closing(_load(path, reporter)) as book:
                names = tuple(ws.title for ws in book.worksheets)
                targets = names if sheet is None else names[:1] if sheet == 0 else (sheet,)
                linked = _linked(book)
                sheets = []
                for name in targets:
                    reporter.check_cancel()
                    if name not in names:
                        raise ExcelFileError(f"{Path(path).name} 找不到工作表「{name}」")
                    ws = book[name]
                    row = header or _auto_header(ws)
                    plan = _profile(ws, row, linked, reporter)
                    if plan:
                        sheets.append(plan)
                if not sheets:
                    raise ExcelFileError(f"{Path(path).name} 所选工作表没有数据，请重新选择")
            plans.append(FilePlan(str(path), stamp, names, sheets))
    return plans


def _compact(ws, rows, cols):
    """一次搬移现有单元格，避免逐行删除反复分配整块空白区域。"""
    def shift(n, removed):
        return n - bisect_left(removed, n)

    removed_r, removed_c = set(rows), set(cols)
    ranges = list(ws.merged_cells.ranges)
    ws.merged_cells.ranges.clear()
    cells = {}
    for (r, c), cell in ws._cells.items():
        if r not in removed_r and c not in removed_c:
            cell.row, cell.column = shift(r, rows), shift(c, cols)
            cells[cell.row, cell.column] = cell
    ws._cells = cells
    ws._current_row = max((r for r, _ in cells), default=0)
    for area in ranges:
        area.shift(col_shift=shift(area.min_col, cols)-area.min_col,
                   row_shift=shift(area.min_row, rows)-area.min_row)
        ws.merged_cells.add(area)
    if rows:
        dims = list(ws.row_dimensions.items())
        ws.row_dimensions.clear()
        for r, dim in dims:
            if r not in removed_r:
                dim.index = shift(r, rows)
                ws.row_dimensions[dim.index] = dim
    if cols:
        dims = list(ws.column_dimensions.items())
        ws.column_dimensions.clear()
        for letter, dim in dims:
            start = dim.min or column_index_from_string(letter)
            kept = [i for i in range(start, (dim.max or start)+1) if i not in removed_c]
            if kept:
                dim.min, dim.max = shift(kept[0], cols), shift(kept[-1], cols)
                dim.index = get_column_letter(dim.min)
                ws.column_dimensions[dim.index] = dim


def _apply(ws, plan, settings, overrides, result, reporter):
    rules = {}
    for col, key in plan.fields.items():
        rule = overrides.get(key, settings.default)
        rules[col] = rule, effective_type(plan.profiles[col], rule, settings)
    invalid = []
    for i, ((r, c), cell) in enumerate(ws._cells.items()):
        if i % 1024 == 0:
            reporter.check_cancel()
        if r <= plan.header or c not in rules or cell.value is None or cell.data_type in ("f", "e"):
            continue
        rule, kind = rules[c]
        old = cell.value
        value, fmt, failed = convert(old, rule, kind, settings)
        if failed:
            invalid.append(cell.coordinate)
            continue
        if value != old or (fmt and fmt != cell.number_format):
            result.changed += 1
            if value != old:
                result.numbers += int(kind == "number" and bool(fmt))
                result.dates += int(kind == "date" and bool(fmt))
                _assign(cell, value)
            if fmt:
                cell.number_format = fmt
    if invalid:
        result.invalid += len(invalid)
        reporter.warn(f"「{ws.title}」{len(invalid)} 格无法安全转换，保留原值。原位置（前 20 处）"
                      + "、".join(invalid[:20]))
    rows = plan.rows if settings.rows else []
    cols = plan.cols if settings.columns else []
    if rows or cols:
        if plan.protected:
            reporter.warn(f"「{ws.title}」工作簿含公式或依赖坐标的布局，为避免引用错位未删行列")
            result.skipped += 1
        else:
            _compact(ws, rows, cols)
            result.rows += len(rows)
            result.cols += len(cols)


def clean_files(plans, settings=Settings(), overrides=None, directory="", reporter=None):
    reporter = reporter or Reporter()
    result = Result()
    for index, plan in enumerate(plans, 1):
        reporter.check_cancel()
        path = Path(plan.path)
        reporter.info(f"整理 [{index}/{len(plans)}] {path.name}")
        with io_guard(path):
            if _stamp(path) != plan.stamp:
                raise ExcelFileError(f"{path.name} 已变化，请重新识别")
            with closing(_load(path, reporter)) as book:
                for sheet in plan.sheets:
                    _apply(book[sheet.title], sheet, settings, overrides or {}, result, reporter)
                if _stamp(path) != plan.stamp:
                    raise ExcelFileError(f"{path.name} 已变化，请重新识别")
                folder = Path(ensure_dir(directory or path.parent))
                limit = 246 - utf16_length(str(folder.resolve()))
                if limit < 1:
                    raise ExcelFileError("输出路径过长，请选择较短的目录")
                name = sanitize_filename(path.stem, max_length=min(200, limit))
                target = resolve_output_path(folder / f"{name}_已整理.xlsx")
                save_workbook(book, target, reporter=reporter, allow_overwrite=False)
                result.paths.append(target)
                reporter.success(f"已保存 {target}")
        reporter.step(index, len(plans))
    return result

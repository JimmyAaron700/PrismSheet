# -*- coding: utf-8 -*-
"""core.style_utils —— openpyxl 样式保真拷贝工具。

保真模式的核心诉求：**单元格值 + 样式 + 行列尺寸 + 合并区域** 一起搬走。
样式对象（font / fill / border / alignment / protection）必须用标准库
``copy.copy()`` 做深拷贝，否则 openpyxl 会因共享同一个 StyleProxy 而串样式。

本模块只处理"怎么搬"，不关心"搬哪些行"，行选择逻辑由 merger / splitter 决定。
"""

from __future__ import annotations

import copy
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string, get_column_letter

#: 需要深拷贝的样式属性（number_format 是字符串，copy 后等价于原值）
STYLE_ATTRS = ("font", "fill", "border", "alignment", "protection")


# --------------------------------------------------------------------------
# 单元格级
# --------------------------------------------------------------------------
def copy_cell_style(src, dst) -> None:
    """把 ``src`` 单元格的样式深拷贝到 ``dst``。

    逐项 ``copy.copy()``，避免两个单元格共享同一个样式代理对象。
    """
    if not getattr(src, "has_style", False):
        return
    dst.font = copy.copy(src.font)
    dst.fill = copy.copy(src.fill)
    dst.border = copy.copy(src.border)
    dst.alignment = copy.copy(src.alignment)
    dst.protection = copy.copy(src.protection)
    dst.number_format = copy.copy(src.number_format)


def copy_cell(
    src,
    dst,
    value_override: Any = None,
    has_override: bool = False,
    sanitized_counter: Optional[List[int]] = None,
) -> bool:
    """拷贝值 + 样式，并清洗非法控制字符与超长文本、防止文本被误判为公式。"""
    if isinstance(src, MergedCell) or isinstance(dst, MergedCell):
        return False

    from .excel_guard import sanitize_cell_value

    raw = value_override if has_override else src.value
    cleaned, reason = sanitize_cell_value(raw)
    if reason is not None and sanitized_counter is not None:
        sanitized_counter[0] += 1

    dst.value = cleaned
    if isinstance(cleaned, str) and (has_override or src.data_type != "e"):
        dst.data_type = "s"
    copy_cell_style(src, dst)
    return True


# --------------------------------------------------------------------------
# 行级
# --------------------------------------------------------------------------
def copy_row_height(src_ws, dst_ws, src_row: int, dst_row: int) -> None:
    """同步行高与隐藏状态。"""
    dim = src_ws.row_dimensions.get(src_row)
    if dim is None:
        return
    if dim.height is not None:
        dst_ws.row_dimensions[dst_row].height = dim.height
    if dim.hidden:
        dst_ws.row_dimensions[dst_row].hidden = True


def content_width(ws, overrides=None) -> int:
    """按有效值和合并区域确定宽度，避免最右侧残留格式撑满 16384 列。"""
    width = max((c for (_, c), cell in ws._cells.items() if cell.value is not None), default=0)
    if overrides:
        width = max(width, max(c for _, c in overrides))
    return max(width, max((rng.max_col for rng in ws.merged_cells.ranges), default=0))


def raw_header_values(ws, header_row: int, overrides: Optional[Dict[Tuple[int, int], Any]]) -> List[Any]:
    max_col = content_width(ws, overrides)
    raw = []
    for c in range(1, max_col + 1):
        if overrides and (header_row, c) in overrides:
            raw.append(overrides[(header_row, c)])
        else:
            raw.append(ws.cell(row=header_row, column=c).value)
    return raw


def copy_row(
    src_ws,
    dst_ws,
    src_row: int,
    dst_row: int,
    col_map: Optional[Dict[int, int]] = None,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
    sanitized_counter: Optional[List[int]] = None,
) -> int:
    """拷贝单行，返回实际写入的单元格数。

    ``col_map`` 为 ``{源列号: 目标列号}``；``None`` 表示按原列号一一对应。
    """
    if col_map is None:
        col_map = {c: c for c in range(1, (src_ws.max_column or 0) + 1)}

    written = 0
    for src_col, dst_col in col_map.items():
        key = (src_row, src_col)
        has_ovr = bool(overrides and key in overrides)
        src_cell = src_ws._cells.get(key)
        if src_cell is None:
            if not has_ovr:
                continue
            src_cell = src_ws.cell(row=src_row, column=src_col)
        dst_cell = dst_ws.cell(row=dst_row, column=dst_col)
        ovr_val = overrides[key] if has_ovr else None
        if copy_cell(src_cell, dst_cell, ovr_val, has_ovr, sanitized_counter):
            written += 1

    copy_row_height(src_ws, dst_ws, src_row, dst_row)
    return written


def copy_rows(
    src_ws,
    dst_ws,
    src_start: int,
    src_end: int,
    dst_start: int,
    col_map: Optional[Dict[int, int]] = None,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
    sanitized_counter: Optional[List[int]] = None,
) -> int:
    """拷贝连续行区间 ``[src_start, src_end]`` 到 ``dst_start`` 起的位置。

    返回拷贝的行数；``src_end < src_start`` 时返回 0（空数据区）。
    """
    if src_end < src_start:
        return 0
    if col_map is None:
        col_map = {c: c for c in range(1, content_width(src_ws, overrides) + 1)}
    rows = 0
    for offset, src_row in enumerate(range(src_start, src_end + 1)):
        copy_row(
            src_ws,
            dst_ws,
            src_row,
            dst_start + offset,
            col_map,
            overrides=overrides,
            sanitized_counter=sanitized_counter,
        )
        rows += 1
    return rows


def copy_rows_by_index(
    src_ws,
    dst_ws,
    src_rows: Sequence[int],
    dst_start: int,
    col_map: Optional[Dict[int, int]] = None,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
    sanitized_counter: Optional[List[int]] = None,
) -> Dict[int, int]:
    """拷贝**不连续**的源行列表（拆分场景），返回 ``{源行号: 目标行号}``。"""
    if col_map is None:
        col_map = {c: c for c in range(1, content_width(src_ws, overrides) + 1)}
    row_map: Dict[int, int] = {}
    for offset, src_row in enumerate(src_rows):
        dst_row = dst_start + offset
        copy_row(
            src_ws,
            dst_ws,
            src_row,
            dst_row,
            col_map,
            overrides=overrides,
            sanitized_counter=sanitized_counter,
        )
        row_map[src_row] = dst_row
    return row_map


# --------------------------------------------------------------------------
# 列宽 / 合并区域 / 视图
# --------------------------------------------------------------------------
def copy_column_widths(src_ws, dst_ws, col_map: Optional[Dict[int, int]] = None) -> None:
    """同步列宽与列隐藏状态（支持 ``A:C`` 这种区间型列定义）。"""
    for key, dim in list(src_ws.column_dimensions.items()):
        if dim.width is None and not dim.hidden:
            continue
        try:
            start = dim.min or column_index_from_string(key)
            end = dim.max or start
        except (ValueError, TypeError):
            continue

        for col in range(start, end + 1):
            dst_col = col_map.get(col, col) if col_map else col
            target = dst_ws.column_dimensions[get_column_letter(dst_col)]
            if dim.width is not None:
                target.width = dim.width
            if dim.hidden:
                target.hidden = True


def copy_merged_ranges(
    src_ws,
    dst_ws,
    src_start: int,
    src_end: int,
    dst_start: int,
    col_map: Optional[Dict[int, int]] = None,
) -> int:
    """拷贝完全落在 ``[src_start, src_end]`` 行区间内的合并区域。

    跨出区间的合并区域会被跳过（例如只取数据行时，跨越表头的合并块）。
    """
    if src_end < src_start:
        return 0
    offset = dst_start - src_start
    return _copy_merges(
        src_ws,
        dst_ws,
        lambda rng: rng.min_row >= src_start and rng.max_row <= src_end,
        lambda rng: (rng.min_row + offset, rng.max_row + offset),
        col_map,
    )


def copy_merged_ranges_mapped(
    src_ws,
    dst_ws,
    row_map: Dict[int, int],
    col_map: Optional[Dict[int, int]] = None,
) -> int:
    """按 ``{源行号: 目标行号}`` 映射拷贝合并区域（拆分出的子表使用）。

    只处理"所有行都在映射内、且映射后仍然连续"的合并区域。
    """
    if not row_map:
        return 0

    def row_ok(rng) -> bool:
        return all(r in row_map for r in range(rng.min_row, rng.max_row + 1))

    def row_dst(rng):
        dest = [row_map[r] for r in range(rng.min_row, rng.max_row + 1)]
        if dest != list(range(min(dest), max(dest) + 1)):
            return None  # 映射后不连续，放弃该合并区域
        return min(dest), max(dest)

    return _copy_merges(src_ws, dst_ws, row_ok, row_dst, col_map)


def _copy_merges(src_ws, dst_ws, row_filter, row_project, col_map) -> int:
    count = 0
    for rng in list(src_ws.merged_cells.ranges):
        if not row_filter(rng):
            continue

        projected = row_project(rng)
        if projected is None:
            continue
        dst_min_row, dst_max_row = projected

        if col_map is None:
            dst_min_col, dst_max_col = rng.min_col, rng.max_col
        else:
            mapped = [col_map.get(c) for c in range(rng.min_col, rng.max_col + 1)]
            if any(m is None for m in mapped):
                continue
            # 映射后的目标列必须仍然连续，否则合并范围会把中间"别人的列"一起吞掉
            if mapped != list(range(mapped[0], mapped[0] + len(mapped))):
                continue
            dst_min_col, dst_max_col = mapped[0], mapped[-1]

        if dst_min_row == dst_max_row and dst_min_col == dst_max_col:
            continue  # 单个单元格无需合并

        try:
            dst_ws.merge_cells(
                start_row=dst_min_row,
                start_column=dst_min_col,
                end_row=dst_max_row,
                end_column=dst_max_col,
            )
            count += 1
        except ValueError:
            continue
    return count


def copy_sheet_view(src_ws, dst_ws) -> None:
    """同步冻结窗格、标签颜色、网格线与默认行列尺寸等轻量视图属性。"""
    try:
        if src_ws.freeze_panes:
            dst_ws.freeze_panes = src_ws.freeze_panes
    except (AttributeError, ValueError):
        pass
    try:
        if src_ws.sheet_properties.tabColor is not None:
            dst_ws.sheet_properties.tabColor = src_ws.sheet_properties.tabColor
    except (AttributeError, ValueError):
        pass
    try:
        dst_ws.sheet_view.showGridLines = src_ws.sheet_view.showGridLines
    except (AttributeError, ValueError):
        pass
    try:
        for attr in ("baseColWidth", "defaultColWidth", "defaultRowHeight"):
            value = getattr(src_ws.sheet_format, attr, None)
            if value is not None:
                setattr(dst_ws.sheet_format, attr, value)
    except (AttributeError, ValueError):
        pass


def fill_broken_merges(
    src_ws,
    dst_ws,
    row_map: Dict[int, int],
    header_row: int,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
) -> int:
    """拆分后，把"被分组切断"的纵向合并区域用左上角的值补齐。

    一个纵向合并区域（例如「客户」列把两行合成一个格子）如果跨越了不同分组，
    就无法在子表里原样重建；此时子表中属于该区域、却不是左上角的那几行
    会变成空白。这里把左上角的值写入这些单元格，保证**信息不丢**。

    完整落在同一分组内的合并区域不受影响（它们已被原样重建）。
    """
    if not row_map:
        return 0
    from .excel_guard import sanitize_cell_value

    filled = 0
    for rng in list(src_ws.merged_cells.ranges):
        if rng.min_row >= rng.max_row:
            continue  # 纯横向合并：只占一行，不会被按行拆分切断
        if rng.min_row <= header_row:
            continue  # 跨越标题区与数据区的合并，保持原样不动
        span = range(rng.min_row, rng.max_row + 1)
        if all(r in row_map for r in span):
            continue  # 整块都在本分组内，已重建合并
        if not any(r in row_map for r in span):
            continue

        source = src_ws.cell(row=rng.min_row, column=rng.min_col)
        if isinstance(source, MergedCell):
            continue
        raw = overrides[(rng.min_row, rng.min_col)] if overrides and (rng.min_row, rng.min_col) in overrides else source.value
        if raw in (None, ""):
            continue
        value, _ = sanitize_cell_value(raw)
        if value in (None, ""):
            continue
        for src_row in span:
            dst_row = row_map.get(src_row)
            if dst_row is None or src_row == rng.min_row:
                continue
            cell = dst_ws.cell(row=dst_row, column=rng.min_col)
            if isinstance(cell, MergedCell) or cell.value not in (None, ""):
                continue
            cell.value = value
            if isinstance(value, str) and source.data_type != "e":
                cell.data_type = "s"
            copy_cell_style(source, cell)
            filled += 1
    return filled


# --------------------------------------------------------------------------
# 数据区边界探测
# --------------------------------------------------------------------------
def last_non_empty_row(
    ws,
    start_row: int = 1,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
) -> int:
    """返回 ``start_row`` 起最后一行"有内容"的行号（没有则返回 ``start_row - 1``）。

    openpyxl 的 ``max_row`` 常被历史格式撑大（曾经设置过样式的空行也算），
    直接用它会把大片空行写进结果文件，因此需要回溯。

    实现上优先遍历工作簿里**真实存在**的单元格（``ws._cells``），
    而不是从 ``max_row`` 逐格向下取值——后者会为不存在的单元格创建对象，
    遇到被撑大到几十万行的表会又慢又占内存。
    """
    last = start_row - 1
    if overrides:
        for (row, _col), val in overrides.items():
            if row >= start_row and row > last and val is not None and str(val).strip() != "":
                last = row

    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        for key, cell in cells.items():
            if not isinstance(key, tuple) or len(key) != 2:
                return max(last, _last_non_empty_row_slow(ws, start_row))  # 键格式不符预期，走公开 API
            row = key[0]
            if row < start_row or row <= last:
                continue
            if isinstance(cell, MergedCell):
                continue
            value = cell.value
            if value is not None and str(value).strip() != "":
                last = row
        return last

    return max(last, _last_non_empty_row_slow(ws, start_row))


def _last_non_empty_row_slow(ws, start_row: int) -> int:
    """公开 API 的回退实现：从 ``max_row`` 自底向上逐格检查。"""
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0
    for row in range(max_row, start_row - 1, -1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell, MergedCell):
                continue
            value = cell.value
            if value is not None and str(value).strip() != "":
                return row
    return start_row - 1

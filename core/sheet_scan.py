# -*- coding: utf-8 -*-
"""core.sheet_scan —— 不构建单元格对象的"工作表结构"扫描。

极速引擎（pandas）读不到合并单元格信息，而中文台账里"分组列纵向合并"
非常常见（例如「区域」列把同一个区的多行合并成一个格子）。
若不处理，这些行在拆分时会因为读到空值而被错误归入 ``未分类``。

本模块只解析 worksheet XML 中的两类结构信息，开销远小于完整加载：

* ``merged``：合并区域列表 ``(min_row, max_row, min_col, max_col)``；
* ``nonblank_rows``：所有"含任意值"的行号（升序），用于与 DataFrame 行对齐。

``.xls``（BIFF）则通过 xlrd 读取同类信息。保真引擎持有完整的 openpyxl
工作簿，不需要本模块——它直接遍历 ``ws.merged_cells.ranges``。
"""

from __future__ import annotations

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import List, Optional, Tuple

from openpyxl.utils import column_index_from_string

Range = Tuple[int, int, int, int]  # (min_row, max_row, min_col, max_col)

_REF_RE = re.compile(r"^([A-Za-z]+)([0-9]+):([A-Za-z]+)([0-9]+)$")
#: 每处理多少行就清空一次 sheetData 下已处理的空壳元素，控制内存占用
_CLEAR_EVERY = 512


@dataclass
class SheetStructure:
    """工作表的结构信息（行列均为 1 起始，闭区间）。"""

    merged: List[Range] = field(default_factory=list)
    nonblank_rows: List[int] = field(default_factory=list)

    def vertical_merges_in(self, col: int) -> List[Range]:
        """返回覆盖第 ``col`` 列、且跨多行的合并区域。"""
        return [r for r in self.merged if r[2] <= col <= r[3] and r[1] > r[0]]

    @property
    def last_nonblank_row(self) -> int:
        return self.nonblank_rows[-1] if self.nonblank_rows else 0

    @property
    def first_nonblank_row(self) -> int:
        return self.nonblank_rows[0] if self.nonblank_rows else 0


def _local(tag: str) -> str:
    """去掉命名空间前缀，兼容 transitional / strict 两套 OOXML 命名空间。"""
    return tag.rsplit("}", 1)[-1]


def _sheet_part(zf: zipfile.ZipFile, sheet_name: Optional[str], sheet_index: int) -> str:
    """在 ``xl/workbook.xml`` 及其 rels 中找到目标工作表对应的 XML 部件路径。"""
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    sheets = [el for el in workbook.iter() if _local(el.tag) == "sheet"]

    rid = None
    for position, element in enumerate(sheets):
        attrs = {_local(key): value for key, value in element.attrib.items()}
        if sheet_name is not None and attrs.get("name") == sheet_name:
            rid = attrs.get("id")
            break
        if sheet_name is None and position == sheet_index:
            rid = attrs.get("id")
            break
    if rid is None and 0 <= sheet_index < len(sheets):
        rid = {_local(k): v for k, v in sheets[sheet_index].attrib.items()}.get("id")
    if rid is None:
        raise ValueError("工作簿中找不到目标工作表")

    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    for element in rels.iter():
        if _local(element.tag) == "Relationship" and element.attrib.get("Id") == rid:
            target = element.attrib.get("Target", "")
            if target.startswith("/"):
                return target.lstrip("/")
            return posixpath.normpath(posixpath.join("xl", target))
    raise ValueError("工作簿关系文件中找不到目标工作表")


def _row_has_value(row_element) -> bool:
    """行内是否存在带 ``<v>``（值）或 ``<is>``（内联字符串）的单元格。

    只带样式的空单元格（``<c r="A5" s="3"/>``）不算有值，与 pandas 的空行判断一致。
    """
    for cell in row_element:
        if _local(cell.tag) != "c":
            continue
        for child in cell:
            if _local(child.tag) in ("v", "is"):
                return True
    return False


def _parse_sheet_xml(stream) -> SheetStructure:
    structure = SheetStructure()
    sheet_data = None
    row_number = 0
    processed = 0

    for event, elem in ET.iterparse(stream, events=("start", "end")):
        tag = _local(elem.tag)
        if event == "start":
            if tag == "sheetData":
                sheet_data = elem
            continue

        if tag == "row":
            declared = elem.get("r")
            row_number = int(declared) if declared else row_number + 1
            if _row_has_value(elem):
                structure.nonblank_rows.append(row_number)
            elem.clear()
            processed += 1
            if sheet_data is not None and processed % _CLEAR_EVERY == 0:
                sheet_data.clear()
        elif tag == "mergeCell":
            match = _REF_RE.match(elem.get("ref", ""))
            if match:
                col_a, row_a, col_b, row_b = match.groups()
                structure.merged.append(
                    (
                        int(row_a),
                        int(row_b),
                        column_index_from_string(col_a.upper()),
                        column_index_from_string(col_b.upper()),
                    )
                )
            elem.clear()
        elif tag == "sheetData":
            elem.clear()

    return structure


def scan_sheet_structure(
    path,
    sheet_name: Optional[str] = None,
    sheet_index: int = 0,
) -> SheetStructure:
    """扫描 ``.xlsx/.xlsm`` 工作表结构（流式解析，不加载样式与共享字符串）。"""
    with zipfile.ZipFile(str(path)) as archive:
        part = _sheet_part(archive, sheet_name, sheet_index)
        with archive.open(part) as stream:
            return _parse_sheet_xml(stream)


def scan_xls_structure(path, sheet_name: Optional[str] = None) -> SheetStructure:
    """扫描旧版 ``.xls`` 工作表结构（基于 xlrd）。"""
    import xlrd

    # xlrd 只有开启 formatting_info 才会解析 MERGEDCELLS 记录；否则 merged_cells
    # 永远为空，极速拆分会把合并区域覆盖的行错误归入「未分类」。
    book = xlrd.open_workbook(str(path), on_demand=True, formatting_info=True)
    try:
        names = book.sheet_names()
        if sheet_name in (None, "") or sheet_name not in names:
            sheet_name = names[0]
        sheet = book.sheet_by_name(sheet_name)
        merged = [
            (row_lo + 1, row_hi, col_lo + 1, col_hi)
            for (row_lo, row_hi, col_lo, col_hi) in sheet.merged_cells
        ]
        blank_types = (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK)
        nonblank = [
            row + 1
            for row in range(sheet.nrows)
            if any(kind not in blank_types for kind in sheet.row_types(row))
        ]
        return SheetStructure(merged=merged, nonblank_rows=nonblank)
    finally:
        book.release_resources()


def scan_structure(path, sheet_name: Optional[str] = None, sheet_index: int = 0) -> SheetStructure:
    """按文件真实格式自动选择扫描器。"""
    from .common import is_xls_file

    if is_xls_file(path):
        return scan_xls_structure(path, sheet_name)
    return scan_sheet_structure(path, sheet_name, sheet_index)

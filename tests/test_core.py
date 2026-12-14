# -*- coding: utf-8 -*-
"""PrismSheet core 层自动化测试（自包含，无需 pytest）。

运行方式（务必使用项目自带的 .venv）::

    .venv\\Scripts\\python.exe tests\\test_core.py

测试会**自动生成**带样式的模拟工作簿，覆盖真实台账里最常见的"坑"：

* 第 1 行大标题（跨列合并单元格）、第 2 行才是表头；
* 表头底色 + 边框、金额/日期数字格式、列宽、行高、冻结窗格；
* 整行空值、单格空值；
* 分组值含 Windows 非法字符 ``/`` 与 ``*``、日期型与数值型分组值；
* 拆分列**纵向合并单元格**、被分组切断的其它列合并单元格。

验证范围：

* 多表合并：模式 A / 模式 B × 极速（纯数据）/ 保真（样式）；
* 按列拆分：模式 A / 模式 B × 极速 / 保真；
* 批量重命名：预览、正则、序号、冲突拦截、互换/链式/大小写改名、失败回滚；
* 拖拽文件收集、路径与命名清洗、扩展名错位、文件占用提示、原子写出。

所有临时文件都创建在独立文件夹里（默认位于系统临时目录，可用环境变量
``PRISMSHEET_TEST_TMP`` 指定其它位置），用例结束后**自动清理**。
函数按 ``test_*`` 命名，也可以直接用 pytest 运行（每个函数自建临时目录）。
"""

from __future__ import annotations

import datetime as dt
import os
import shutil
import sys
import tempfile
import time
import traceback
from unittest import mock

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl  # noqa: E402
import pandas as pd  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

from core.common import (  # noqa: E402
    EMPTY_KEY_LABEL,
    FILENAME_MAX,
    LOCKED_HINT,
    NO_WRITE_HINT,
    TEMP_PREFIX,
    ExcelFileError,
    FileLockedError,
    PrismSheetError,
    Reporter,
    TaskCancelled,
    collect_files,
    effective_kind,
    ensure_dir,
    format_sheet_name,
    io_guard,
    is_xls_file,
    load_workbook,
    normalize_header,
    normalize_key,
    read_dataframe,
    read_header_row,
    read_sheet_names,
    sanitize_filename,
)
from core.merger import (  # noqa: E402
    MODE_MULTI_SHEET,
    MODE_SINGLE_SHEET,
    MergeOptions,
    merge_files,
    should_degrade_style,
)
from core.renamer import (  # noqa: E402
    STATUS_CONFLICT,
    STATUS_ERROR,
    STATUS_OK,
    STATUS_UNCHANGED,
    RenamePlanItem,
    RenameRules,
    build_plan,
    execute_plan,
)
from core.sheet_scan import scan_sheet_structure  # noqa: E402
from core.splitter import MODE_FILES, MODE_SHEETS, SplitOptions, split_file  # noqa: E402
from core.style_utils import copy_cell_style, last_non_empty_row  # noqa: E402

RED = "C8102E"
HEADERS = ["单号", "区域", "客户", "金额", "日期", "数量"]
WIDTHS = [12, 18, 16, 14, 14, 8]
THIN = Side(style="thin", color="111111")

ROWS_A = [
    ["S-001", "浦东新区", "甲公司", 12000.5, dt.date(2026, 3, 1), 2],
    ["S-002", "静安/黄浦", "乙公司", 8800, dt.date(2026, 3, 2), None],
    ["S-003", None, "丙公司", 4300.75, dt.date(2026, 3, 3), 1],
    [None] * len(HEADERS),                       # 整行空值
    ["S-004", "浦东*新区", "丁公司", 15600, None, 4],
]
ROWS_B = [
    ["S-101", "浦东新区", "戊公司", 9900, dt.date(2026, 4, 1), 7],
    ["S-102", "徐汇区", "己公司", 2100, dt.date(2026, 4, 2), None],
    ["S-103", None, "庚公司", 30500, dt.date(2026, 4, 3), 3],
]

#: 拆分「全部 台账.xlsx」时的预期分组（键 → 行数）
EXPECTED_GROUPS = {"浦东新区": 2, "徐汇区": 1, EMPTY_KEY_LABEL: 3, "静安/黄浦": 1, "浦东*新区": 1}
#: 对应的输出文件名（非法字符已替换）
EXPECTED_FILE_NAMES = sorted(["浦东新区.xlsx", "徐汇区.xlsx", "未分类.xlsx", "静安_黄浦.xlsx", "浦东_新区.xlsx"])
#: 模式 B 的 Sheet 顺序 = 分组键的字典序（键「浦东*新区」排在「浦东新区」之前，名称中的 * 已替换）
EXPECTED_SHEET_NAMES = ["徐汇区", "未分类", "浦东_新区", "浦东新区", "静安_黄浦"]

PASSED = 0


# --------------------------------------------------------------------------
# 迷你测试框架
# --------------------------------------------------------------------------
def check(condition: bool, label: str) -> None:
    global PASSED
    if not condition:
        raise AssertionError(label)
    PASSED += 1
    print(f"  [PASS] {label}")


def raises(exc_type, label: str, fn, *args, **kwargs):
    """断言 ``fn`` 抛出 ``exc_type``（或其子类），并返回该异常对象。"""
    try:
        fn(*args, **kwargs)
    except exc_type as exc:
        check(True, f"{label}（提示：{str(exc)[:70]}）")
        return exc
    except Exception as exc:  # noqa: BLE001
        raise AssertionError(f"{label} —— 抛出了错误类型 {type(exc).__name__}: {exc}")
    raise AssertionError(f"{label} —— 没有抛出任何异常")


def make_reporter():
    """构造一个把日志收集到列表里的 Reporter。"""
    logs = []

    def log(message, level="info"):
        logs.append((level, str(message)))

    return Reporter(log=log, progress=lambda current, total: None), logs


def has_log(logs, fragment: str, level: str = None) -> bool:
    return any(fragment in message and (level is None or lvl == level) for lvl, message in logs)


def join(*parts) -> str:
    return os.path.join(*parts)


# --------------------------------------------------------------------------
# 模拟数据：带样式的台账（第 1 行大标题合并、第 2 行表头）
# --------------------------------------------------------------------------
def make_styled_book(
    path: str,
    title: str,
    rows,
    *,
    headers=HEADERS,
    sheet: str = "台账",
    extra_sheets=(),
    data_merges=(),
    freeze: str = "A3",
) -> str:
    """生成一个带完整样式的模拟工作簿。"""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    last_col = len(headers)

    # 第 1 行：跨列合并的大标题
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    title_cell = ws.cell(row=1, column=1, value=title)
    title_cell.font = Font(name="微软雅黑", size=14, bold=True)
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.fill = PatternFill("solid", fgColor="F2F2F2")
    title_cell.border = Border(bottom=Side(style="medium", color="111111"))
    ws.row_dimensions[1].height = 30

    # 第 2 行：表头（红底白字、居中、细边框）
    for col, name in enumerate(headers, start=1):
        cell = ws.cell(row=2, column=col, value=name)
        cell.font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=RED)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    ws.row_dimensions[2].height = 22

    # 数据行：细边框 + 金额/日期数字格式
    for offset, record in enumerate(rows, start=3):
        for col, value in enumerate(record, start=1):
            cell = ws.cell(row=offset, column=col, value=value)
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
            name = headers[col - 1]
            if name == "金额":
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")
            elif name == "日期":
                cell.number_format = "yyyy-mm-dd"
                cell.alignment = Alignment(horizontal="center")
            elif name == "数量":
                cell.number_format = "0"

    for rng in data_merges:
        ws.merge_cells(rng)

    for col, width in enumerate(WIDTHS[:last_col], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.freeze_panes = freeze

    for name in extra_sheets:
        wb.create_sheet(name)["A1"] = "备注页，不应被处理"

    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    wb.close()
    return path


def build_fixture(root: str) -> dict:
    """生成全部模拟文件，返回路径字典。"""
    os.makedirs(join(root, "含 空格 目录"), exist_ok=True)
    return {
        "a": make_styled_book(
            join(root, "台账 A.xlsx"), "2026 年第一批结算台账", ROWS_A, extra_sheets=("备注",)
        ),
        "b": make_styled_book(join(root, "台账 B.xlsx"), "2026 年第二批结算台账", ROWS_B),
        "combined": make_styled_book(
            join(root, "全部 台账.xlsx"), "2026 年全部结算台账", ROWS_A + ROWS_B,
            sheet="销售明细", data_merges=("C8:D8",),
        ),
        "reorder": make_styled_book(
            join(root, "列顺序不同.xlsx"), "列顺序与首表不同的台账",
            [
                ["戊公司", "浦东新区", "S-101", 9900, 7, "加急"],
                ["庚公司", None, "S-103", 30500, 3, "普通"],
            ],
            headers=["客户", "区域", "单号", "金额", "数量", "备注"],
        ),
        "same_name": make_styled_book(
            join(root, "子目录", "台账 A.xlsx"), "子目录里的同名台账", ROWS_B
        ),
    }


def open_book(path: str):
    return openpyxl.load_workbook(path)


def merged_ranges(ws) -> set:
    return {str(r) for r in ws.merged_cells.ranges}


def leftovers(folder: str) -> list:
    if not os.path.isdir(folder):
        return []
    return [n for n in os.listdir(folder) if n.startswith(TEMP_PREFIX)]


def make_files(folder: str, *names: str) -> list:
    """创建若干以自身文件名为内容的占位文件，返回路径列表。"""
    os.makedirs(folder, exist_ok=True)
    made = []
    for name in names:
        path = join(folder, name)
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(name)
        made.append(path)
    return made


def names_in(folder: str) -> list:
    return sorted(os.listdir(folder))


def content(path: str) -> str:
    with open(path, encoding="utf-8") as fh:
        return fh.read()


# ==========================================================================
# 1. 命名 / 表头 / 键值规范化
# ==========================================================================
def test_naming_and_headers(tmp: str) -> None:
    print("\n=== 命名清洗与表头规范化 ===")
    check(sanitize_filename('a/b:c*d?e"f<g>h|i') == "a_b_c_d_e_f_g_h_i", '非法字符 \\ / : * ? " < > | 全部替换为 _')
    check(sanitize_filename("静安/黄浦") == "静安_黄浦", "含 / 的分组值可作文件名")
    check(sanitize_filename("浦东*新区") == "浦东_新区", "含 * 的分组值可作文件名")
    check(sanitize_filename(" 末尾点.\t ") == "末尾点", "去掉首尾空格、结尾的点与制表符")
    check(sanitize_filename("") == "未命名", "空名兜底")
    check(sanitize_filename("///") == "___", "全是非法字符时替换为合法字符")
    check(sanitize_filename("CON") == "_CON", "Windows 保留名加前缀")
    check(sanitize_filename("a\x01b\x1fc") == "a_b_c", "控制字符被替换")
    check(len(sanitize_filename("长" * 400)) <= FILENAME_MAX, "超长文件名被截断")

    check(format_sheet_name("a" * 40) == "a" * 31, "Sheet 名截断到 31 字符")
    check(format_sheet_name("报表[2026]") == "报表_2026_", "Sheet 名非法字符清洗")
    check(format_sheet_name("台账", ["台账"]) == "台账_2", "Sheet 重名自动加后缀")
    check(format_sheet_name("TAI", ["tai"]) == "TAI_2", "Sheet 重名判断不区分大小写")

    check(normalize_header([None, " 名称 ", "名称"]) == ["列1", "名称", "名称_2"], "表头空值补名 + 重名加序号")
    check(normalize_header(["名称_2", "名称", "名称"]) == ["名称_2", "名称", "名称_3"], "重名序号不会与已有列名撞车")

    check(normalize_key(None) == EMPTY_KEY_LABEL, "空值归入未分类")
    check(normalize_key("  ") == EMPTY_KEY_LABEL, "空白字符串归入未分类")
    check(normalize_key(float("nan")) == EMPTY_KEY_LABEL, "NaN 归入未分类")
    check(normalize_key(1200) == "1200", "整数键转字符串")
    check(normalize_key(1200.0) == "1200", "整数值的浮点按整数处理（与保真引擎一致）")
    check(normalize_key(1200.5) == "1200.5", "小数键保留小数")
    check(normalize_key(dt.datetime(2026, 3, 15)) == "2026-03-15", "日期键格式化为文件名安全的文本")
    check(normalize_key(pd.Timestamp("2026-03-15 08:30:00")) == "2026-03-15 08-30-00", "时间键中的冒号被替换")


# ==========================================================================
# 2. 拖拽 / 文件收集边界
# ==========================================================================
def test_collect_files(tmp: str) -> None:
    print("\n=== 文件收集（文件夹 / 混合类型 / 重复 / 中文空格路径）===")
    paths = build_fixture(tmp)
    junk = join(tmp, "说明.txt")
    with open(junk, "w", encoding="utf-8") as fh:
        fh.write("not excel")
    for name in ("~$台账 A.xlsx", TEMP_PREFIX + "deadbeef.xlsx"):
        with open(join(tmp, name), "w") as fh:
            fh.write("temp")

    files = collect_files([tmp], recursive=True, excel_only=True)
    check(len(files) == 5, f"递归扫描只收 Excel：5 个（实际 {len(files)}）")
    check(all("~$" not in f and TEMP_PREFIX not in f for f in files), "跳过 ~$ 锁文件与程序临时文件")
    check(any("子目录" in f for f in files), "递归进入子文件夹")
    check(all(os.path.exists(f) for f in files) and any(" " in f for f in files), "中文与空格路径原样保留")

    dup = collect_files([paths["a"], paths["a"], paths["a"].upper(), tmp], recursive=True)
    check(len(dup) == 5, "同一文件重复拖入（含大小写不同的写法）自动去重")

    mixed = collect_files([junk, paths["b"], join(tmp, "不存在的路径")], excel_only=True)
    check([os.path.normcase(os.path.abspath(p)) for p in mixed] == [os.path.normcase(os.path.abspath(paths["b"]))],
          f"混合类型只保留 Excel，不存在的路径被忽略（实际 {mixed}）")

    everything = collect_files([tmp], recursive=True, excel_only=False)
    check(len(everything) == 6, f"取消 Excel 筛选后收 6 个文件（锁文件与临时文件始终跳过，实际 {len(everything)}）")

    flat = collect_files([join(tmp, "子目录"), join(tmp, "不存在")], recursive=False)
    check([os.path.basename(p) for p in flat] == ["台账 A.xlsx"], "非递归模式只扫描一层")


# ==========================================================================
# 3. 扩展名与真实格式不一致（WPS 常见）/ .xls 降级
# ==========================================================================
def test_format_sniffing(tmp: str) -> None:
    print("\n=== 扩展名错位与 .xls 降级 ===")
    paths = build_fixture(tmp)
    zipped_xls = join(tmp, "其实是xlsx的.xls")
    shutil.copy(paths["a"], zipped_xls)

    check(is_xls_file(zipped_xls) is False, "xlsx 内容但扩展名是 .xls → 按真实内容识别为 xlsx")
    check(effective_kind(zipped_xls) == "xlsx", "effective_kind 以文件头为准")
    df = read_dataframe(zipped_xls, None, 2)
    check(len(df) == 5 and "单号" in df.columns, "扩展名错位的文件也能正常读取（不再报 XLRDError）")
    check(should_degrade_style([paths["a"], zipped_xls]) is False, "内容是 xlsx → 保真模式无需降级")

    fake_xls = join(tmp, "旧版.xls")
    with open(fake_xls, "wb") as fh:
        fh.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
    check(is_xls_file(fake_xls) is True, "OLE 文件头 → 识别为 .xls")
    check(should_degrade_style([paths["a"], fake_xls]) is True, "含 .xls → 保真模式必须降级")
    exc = raises(ExcelFileError, ".xls 不支持保真模式时给出中文提示", load_workbook, fake_xls)
    check(".xls" in str(exc), "提示说明了原因（.xls 暂不支持保真）")
    raises(ExcelFileError, "损坏的 .xls 给出中文提示而非崩溃", read_sheet_names, fake_xls)

    reporter, logs = make_reporter()
    raises(ExcelFileError, "混入损坏 .xls 时任务以业务异常结束", merge_files,
           MergeOptions(files=[paths["a"], fake_xls], output_path=join(tmp, "out", "x.xlsx"),
                        keep_style=True, header_row=2), reporter)
    check(has_log(logs, ".xls 暂不支持原样式保留", "warn"), "降级前输出中文提示日志")

    # 保真拆分遇到 .xls：降级为纯数据模式并提示
    reporter, logs = make_reporter()
    raises(ExcelFileError, "拆分损坏的 .xls 以业务异常结束", split_file,
           SplitOptions(source_path=fake_xls, header_row=1, split_column="x", mode=MODE_FILES,
                        output_dir=join(tmp, "out2"), keep_style=True), reporter)
    check(has_log(logs, ".xls 暂不支持原样式保留", "warn"), "拆分同样先提示再降级")


# ==========================================================================
# 4. 合并 · 极速引擎
# ==========================================================================
def test_merge_fast_single(tmp: str) -> None:
    print("\n=== 合并 · 极速引擎 · 模式 A（单 Sheet 纵向合并）===")
    paths = build_fixture(tmp)
    out = join(tmp, "out", "fast_single.xlsx")
    reporter, logs = make_reporter()

    result = merge_files(
        MergeOptions(files=[paths["a"], paths["b"]], output_path=out, mode=MODE_SINGLE_SHEET,
                     header_row=2, keep_style=False, add_source_column=True),
        reporter,
    )
    check(result.rows_written == 8, f"纵向合并 8 行（含 1 个整行空值，实际 {result.rows_written}）")
    df = pd.read_excel(result.output_path)
    check(list(df.columns) == HEADERS + ["来源文件名"], f"列顺序与首表一致：{list(df.columns)}")
    check(df["单号"].tolist()[:3] == ["S-001", "S-002", "S-003"] and pd.isna(df["单号"][3])
          and df["单号"][4] == "S-004", "空值行被保留，不丢行")
    check(df["来源文件名"].tolist()[:5] == ["台账 A"] * 5 and df["来源文件名"].tolist()[5:] == ["台账 B"] * 3,
          "来源文件名按文件正确填充")
    wb = open_book(result.output_path)
    try:
        cells = [wb.active.cell(row=r, column=6).value for r in range(2, 10)]
        check(all(v is None or isinstance(v, int) for v in cells) and cells[:2] == [2, None],
              f"含空值的整数列在结果文件里仍是整数（不会被写成 2.0）：{cells}")
    finally:
        wb.close()
    check(result.degraded is False and result.mode == MODE_SINGLE_SHEET, "结果元数据正确")
    check(has_log(logs, "pandas 极速"), "日志标明使用的引擎")


def test_merge_fast_multi(tmp: str) -> None:
    print("\n=== 合并 · 极速引擎 · 模式 B（多 Sheet 工作簿）===")
    paths = build_fixture(tmp)
    out = join(tmp, "out", "fast_multi.xlsx")

    result = merge_files(
        MergeOptions(files=[paths["a"], paths["same_name"], paths["b"]], output_path=out,
                     mode=MODE_MULTI_SHEET, header_row=2),
    )
    wb = open_book(result.output_path)
    try:
        check(wb.sheetnames == ["台账 A", "台账 A_2", "台账 B"], f"Sheet 以原文件名命名并去重：{wb.sheetnames}")
        check(wb["台账 A"]["A2"].value == "S-001", "表头写在第 1 行，大标题行被丢弃")
        check(pd.isna(pd.read_excel(result.output_path, sheet_name="台账 A")["单号"][3]),
              "空值行在 Sheet 中保留为空行")
        check(result.sheets_written == 3 and result.rows_written == 11, "统计 3 个 Sheet、11 行")
    finally:
        wb.close()

    result = merge_files(
        MergeOptions(files=[paths["a"]], output_path=join(tmp, "out", "fast_sheet2.xlsx"),
                     mode=MODE_MULTI_SHEET, header_row=1, sheet_index=1),
    )
    wb = open_book(result.output_path)
    try:
        check(wb.sheetnames == ["台账 A"] and wb.active["A1"].value == "备注页，不应被处理",
              "sheet_index=2 时读取第 2 个工作表")
    finally:
        wb.close()

    raises(ExcelFileError, "工作表序号超出范围时提示", merge_files,
           MergeOptions(files=[paths["a"]], output_path=join(tmp, "out", "x.xlsx"), mode=MODE_MULTI_SHEET,
                        sheet_index=5))


def test_merge_column_alignment(tmp: str) -> None:
    print("\n=== 合并 · 列顺序不同 / 多列 / 缺列 ===")
    paths = build_fixture(tmp)
    out_dir = join(tmp, "out")

    result = merge_files(
        MergeOptions(files=[paths["a"], paths["reorder"]], output_path=join(out_dir, "align_fast.xlsx"),
                     mode=MODE_SINGLE_SHEET, header_row=2),
    )
    df = pd.read_excel(result.output_path)
    check(len(df) == 7 and df["单号"].tolist()[5:] == ["S-101", "S-103"], "极速：按列名对齐，不按列位置")
    check(df["客户"].tolist()[5] == "戊公司" and pd.isna(df["日期"][5]), "极速：缺失的「日期」列留空")
    check("备注" in df.columns, "极速：多出的「备注」列按并集保留")

    reporter, logs = make_reporter()
    result = merge_files(
        MergeOptions(files=[paths["a"], paths["reorder"]], output_path=join(out_dir, "align_style.xlsx"),
                     mode=MODE_SINGLE_SHEET, header_row=2, keep_style=True),
        reporter,
    )
    wb = open_book(result.output_path)
    try:
        ws = wb.active
        check(ws["A8"].value == "S-101" and ws["C8"].value == "戊公司" and ws["F8"].value == 7,
              "保真：列顺序不同也能按表头名映射到正确位置")
        check(ws["E8"].value is None, "保真：缺失的列留空")
        check(ws.max_column == 7 and ws["G2"].value == "备注", "保真：多出的列按并集追加")
    finally:
        wb.close()
    check(has_log(logs, "不在首表结构中", "warn"), "多出的列给出警告")
    check(has_log(logs, "缺失", "warn"), "缺失的列给出警告")


def test_merge_output_safety(tmp: str) -> None:
    print("\n=== 合并 · 输出安全（不覆盖源文件 / 不覆盖已有文件 / 原子写出）===")
    paths = build_fixture(tmp)
    out_dir = join(tmp, "out")

    same = merge_files(MergeOptions(files=[paths["a"], paths["b"]], output_path=paths["a"], header_row=2))
    check(os.path.normcase(same.output_path) != os.path.normcase(paths["a"]), "输出路径指向源文件时自动改名")
    wb = open_book(paths["a"])
    try:
        check(wb["台账"]["A1"].value.startswith("2026 年第一批"), "源文件内容未被改动")
    finally:
        wb.close()

    first = merge_files(MergeOptions(files=[paths["a"]], output_path=join(out_dir, "dup.xlsx"), header_row=2))
    second = merge_files(MergeOptions(files=[paths["a"]], output_path=join(out_dir, "dup.xlsx"), header_row=2))
    check(first.output_path.endswith("dup.xlsx") and second.output_path.endswith("dup (1).xlsx"),
          "已存在的输出文件不被覆盖，自动追加 (1)")
    check(not leftovers(out_dir), "输出目录没有残留临时文件")

    with mock.patch("openpyxl.workbook.workbook.Workbook.save", side_effect=OSError("disk full")):
        raises(PrismSheetError, "写出失败时任务以业务异常结束", merge_files,
               MergeOptions(files=[paths["a"]], output_path=join(out_dir, "broken.xlsx"), header_row=2))
    check(not os.path.exists(join(out_dir, "broken.xlsx")) and not leftovers(out_dir),
          "写出失败：没有半截文件，也没有残留临时文件")

    with mock.patch("openpyxl.workbook.workbook.Workbook.save", side_effect=OSError("disk full")):
        raises(PrismSheetError, "保真模式写出失败同样被兜住", merge_files,
               MergeOptions(files=[paths["a"]], output_path=join(out_dir, "broken_style.xlsx"),
                            header_row=2, keep_style=True))
    check(not os.path.exists(join(out_dir, "broken_style.xlsx")) and not leftovers(out_dir),
          "保真模式失败后没有半截文件")

    # 模式 B 中途取消：不应留下"缺 Sheet 的半成品"
    reporter, _logs = make_reporter()
    calls = {"n": 0}

    def cancel_after_two():
        calls["n"] += 1
        return calls["n"] >= 2

    reporter.is_cancelled = cancel_after_two
    raises(TaskCancelled, "模式 B 中途被取消", merge_files,
           MergeOptions(files=[paths["a"], paths["b"]], output_path=join(out_dir, "cancelled.xlsx"),
                        mode=MODE_MULTI_SHEET, header_row=2), reporter)
    check(not os.path.exists(join(out_dir, "cancelled.xlsx")) and not leftovers(out_dir),
          "取消后没有残缺的输出文件")


def test_merge_locked_output(tmp: str) -> None:
    print("\n=== 合并 · 输出文件被占用 ===")
    paths = build_fixture(tmp)
    out_dir = join(tmp, "out")
    target = join(out_dir, "被占用.xlsx")
    make_files(out_dir, "被占用.xlsx")

    with mock.patch("os.replace", side_effect=PermissionError(13, "in use", target)):
        exc = raises(FileLockedError, "输出文件被占用时给出中文提示", merge_files,
                     MergeOptions(files=[paths["a"]], output_path=target, header_row=2, allow_overwrite=True))
    check(LOCKED_HINT in str(exc), f"提示包含「{LOCKED_HINT}」")
    check(not leftovers(out_dir), "占用失败后清理了临时文件")
    check(content(target) == "被占用.xlsx", "被占用的原文件内容未被破坏")


# ==========================================================================
# 5. 合并 · 保真引擎
# ==========================================================================
def test_merge_fidelity_single(tmp: str) -> None:
    print("\n=== 合并 · 保真引擎 · 模式 A（样式 / 标题区 / 合并单元格）===")
    paths = build_fixture(tmp)
    out = join(tmp, "out", "style_single.xlsx")
    reporter, logs = make_reporter()

    result = merge_files(
        MergeOptions(files=[paths["a"], paths["b"]], output_path=out, mode=MODE_SINGLE_SHEET,
                     header_row=2, keep_style=True, add_source_column=True, source_column_name="来源"),
        reporter,
    )
    wb = open_book(result.output_path)
    try:
        ws = wb.active
        check(result.rows_written == 8 and ws.max_row == 10, f"标题 + 表头 + 8 行 = 10 行（实际 {ws.max_row}）")
        check(ws["A1"].value.startswith("2026 年第一批"), "保留首表大标题")
        check("A1:F1" in merged_ranges(ws), f"大标题的合并区域 A1:F1 被保留（实际 {merged_ranges(ws)}）")
        check(ws["A2"].value == "单号" and ws["F2"].value == "数量", "表头行完整保留在第 2 行")
        check(ws["A2"].fill.fgColor.rgb.endswith(RED), "表头底色保留")
        check(ws["A2"].font.bold is True and ws["A2"].font.color.rgb.endswith("FFFFFF"), "表头粗体白字保留")
        check(ws["A2"].border.left.style == "thin" and ws["A2"].border.bottom.style == "thin", "表头边框保留")
        check(ws["A1"].alignment.horizontal == "center", "大标题居中保留")
        check(ws.row_dimensions[1].height == 30 and ws.row_dimensions[2].height == 22, "行高保留")
        check(abs(ws.column_dimensions["B"].width - 18) < 0.01, "列宽同步")
        check(ws.freeze_panes == "A3", "冻结窗格保留")
        check(ws["A3"].value == "S-001" and ws["A3"].border.left.style == "thin", "数据从第 3 行开始且边框保留")
        check(ws["A6"].value is None and ws["A7"].value == "S-004", "整行空值行按原样保留在数据区")
        check(ws["A8"].value == "S-101", "第二个表的数据紧接其后（表头行号=2 时不错位）")
        check(ws["D3"].number_format == "#,##0.00" and ws["E3"].number_format == "yyyy-mm-dd", "数字格式保留")
        check(isinstance(ws["E3"].value, dt.datetime) and ws["E3"].value.date() == dt.date(2026, 3, 1), "日期仍是日期")
        check(ws["G2"].value == "来源" and ws["G8"].value == "台账 B", "来源列写入正确的表头与取值")
        check(ws["G3"].number_format == "General", "来源列强制文本格式")
        check(not has_log(logs, "完全对不上", "warn"), "表头一致的文件不应告警")
    finally:
        wb.close()

    # 样式深拷贝：修改结果文件的样式不得影响源文件
    wb = open_book(out)
    try:
        wb.active["A2"].font = Font(bold=False)
        wb.save(join(tmp, "out", "mutated.xlsx"))
    finally:
        wb.close()
    src_wb = open_book(paths["a"])
    try:
        check(src_wb["台账"]["A2"].font.bold is True, "样式为深拷贝：结果文件的修改不会污染源文件")
    finally:
        src_wb.close()


def test_merge_fidelity_multi(tmp: str) -> None:
    print("\n=== 合并 · 保真引擎 · 模式 B（多 Sheet 工作簿）===")
    paths = build_fixture(tmp)
    out = join(tmp, "out", "style_multi.xlsx")
    reporter, logs = make_reporter()

    result = merge_files(
        MergeOptions(files=[paths["a"], paths["b"], paths["same_name"]], output_path=out,
                     mode=MODE_MULTI_SHEET, header_row=2, keep_style=True),
        reporter,
    )
    wb = open_book(result.output_path)
    try:
        check(wb.sheetnames == ["台账 A", "台账 B", "台账 A_2"], f"Sheet 命名与去重：{wb.sheetnames}")
        b_ws = wb["台账 B"]
        check(b_ws["A1"].value.startswith("2026 年第二批"), "各 Sheet 保留各自的大标题")
        check("A1:F1" in merged_ranges(b_ws), "各 Sheet 的大标题合并区域保留")
        check(b_ws["D3"].number_format == "#,##0.00", "各 Sheet 数字格式保留")
        check(b_ws["A2"].fill.fgColor.rgb.endswith(RED), "各 Sheet 表头样式保留")
        check(abs(b_ws.column_dimensions["C"].width - 16) < 0.01, "各 Sheet 列宽保留")
        check(result.rows_written == 11, "行数统计扣除标题行后正确（5 + 3 + 3）")
    finally:
        wb.close()
    check(has_log(logs, "已取「台账」", "info"), "多 Sheet 输入文件提示所取的工作表名正确")


# ==========================================================================
# 6. 拆分（极速 + 保真）
# ==========================================================================
def split_options(source: str, mode: str, out: str, keep_style: bool) -> SplitOptions:
    return SplitOptions(
        source_path=source, sheet_name="销售明细", header_row=2, split_column="区域",
        mode=mode, keep_style=keep_style,
        output_dir=out if mode == MODE_FILES else "",
        output_path=out if mode == MODE_SHEETS else "",
    )


def expect_split_groups(result, label: str) -> None:
    check(result.groups == 5, f"{label}：5 个分组（实际 {result.groups}）")
    check(result.rows_total == 8, f"{label}：8 行全部保留，不丢行（实际 {result.rows_total}）")
    check(result.rows_by_group == EXPECTED_GROUPS, f"{label}：分组统计正确 {result.rows_by_group}")


def test_split_fast_files(tmp: str) -> None:
    print("\n=== 拆分 · 极速引擎 · 模式 A（独立文件）===")
    paths = build_fixture(tmp)
    out = join(tmp, "split_fast")

    result = split_file(split_options(paths["combined"], MODE_FILES, out, False))
    expect_split_groups(result, "极速 A")
    check(sorted(os.path.basename(p) for p in result.outputs) == EXPECTED_FILE_NAMES,
          f"文件名清洗：/ 与 * 替换为 _（实际 {[os.path.basename(p) for p in result.outputs]}）")
    df = pd.read_excel(join(out, "未分类.xlsx"))
    check(len(df) == 3 and df["单号"][0] == "S-003" and pd.isna(df["单号"][1]) and df["单号"][2] == "S-103",
          "空值行归入「未分类」且整行空值不丢")
    check(list(df.columns) == HEADERS, "子表表头与原表一致（不含大标题行）")
    check(os.path.exists(paths["combined"]) and not leftovers(out), "源文件仍在，输出目录无临时文件")


def test_split_fast_sheets(tmp: str) -> None:
    print("\n=== 拆分 · 极速引擎 · 模式 B（多 Sheet 工作簿）===")
    paths = build_fixture(tmp)
    out = join(tmp, "split_fast_sheets.xlsx")

    result = split_file(split_options(paths["combined"], MODE_SHEETS, out, False))
    expect_split_groups(result, "极速 B")
    wb = open_book(result.outputs[0])
    try:
        check(wb.sheetnames == EXPECTED_SHEET_NAMES, f"Sheet 清洗与排序：{wb.sheetnames}")
        check(pd.isna(pd.read_excel(result.outputs[0], sheet_name="未分类")["单号"][1]),
              "未分类 Sheet 中整行空值保留为空行")
    finally:
        wb.close()


def test_split_fidelity_files(tmp: str) -> None:
    print("\n=== 拆分 · 保真引擎 · 模式 A（独立文件）===")
    paths = build_fixture(tmp)
    out = join(tmp, "split_style")

    result = split_file(split_options(paths["combined"], MODE_FILES, out, True))
    expect_split_groups(result, "保真 A")

    wb = open_book(join(out, "浦东新区.xlsx"))
    try:
        ws = wb.active
        check(ws["A1"].value.startswith("2026 年全部"), "子表保留大标题")
        check("A1:F1" in merged_ranges(ws), "子表保留大标题的合并区域")
        check(ws["A2"].value == "单号" and ws["A2"].fill.fgColor.rgb.endswith(RED), "子表保留表头与底色")
        check(ws["A3"].value == "S-001" and ws["A4"].value == "S-101", "数据行按分组正确筛选")
        check("C4:D4" in merged_ranges(ws), f"数据区的合并单元格随行迁移且不错位（{merged_ranges(ws)}）")
        check(ws["C4"].value == "戊公司" and ws["D4"].value is None, "合并区域左上角保留原值")
        check(ws["D3"].number_format == "#,##0.00", "数据行数字格式保留")
        check(abs(ws.column_dimensions["B"].width - 18) < 0.01 and ws.freeze_panes == "A3", "列宽与冻结窗格保留")
    finally:
        wb.close()

    wb = open_book(join(out, "静安_黄浦.xlsx"))
    try:
        check(wb.active["A3"].value == "S-002" and wb.active.max_row == 3, "含 / 的分组值正常输出为独立文件")
    finally:
        wb.close()
    wb = open_book(join(out, "浦东_新区.xlsx"))
    try:
        check(wb.active["A3"].value == "S-004", "含 * 的分组值正常输出为独立文件")
    finally:
        wb.close()


def test_split_fidelity_sheets(tmp: str) -> None:
    print("\n=== 拆分 · 保真引擎 · 模式 B（多 Sheet 工作簿）===")
    paths = build_fixture(tmp)
    out = join(tmp, "split_style_sheets.xlsx")

    result = split_file(split_options(paths["combined"], MODE_SHEETS, out, True))
    expect_split_groups(result, "保真 B")
    wb = open_book(result.outputs[0])
    try:
        check(wb.sheetnames == EXPECTED_SHEET_NAMES, f"Sheet 顺序与清洗：{wb.sheetnames}")
        check("A1:F1" in merged_ranges(wb["浦东新区"]), "每个 Sheet 都带大标题合并区域")
        check(wb["徐汇区"]["A2"].fill.fgColor.rgb.endswith(RED), "每个 Sheet 的表头样式保留")
        check(wb["浦东新区"]["A4"].value == "S-101", "Sheet 内数据行正确")
    finally:
        wb.close()


def test_split_vertical_merge_and_typed_keys(tmp: str) -> None:
    print("\n=== 拆分 · 纵向合并单元格 / 日期与数值分组值 ===")
    # 1) 拆分列本身是纵向合并的（中文台账最常见的写法）
    vertical = make_styled_book(join(tmp, "纵向合并.xlsx"), "区域列纵向合并", [], headers=["单号", "区域", "金额"])
    wb = open_book(vertical)
    try:
        ws = wb.active
        ws["A3"], ws["B3"], ws["C3"] = "S-1", "浦东", 1
        ws["A4"], ws["C4"] = "S-2", 2                      # B4 与 B3 合并 → 同属「浦东」
        ws["A5"], ws["B5"], ws["C5"] = "S-3", "徐汇", 3
        ws["A6"], ws["C6"] = "S-4", 4                      # B6 与 B5 合并 → 同属「徐汇」
        ws["A7"], ws["C7"] = "S-5", 5                      # B7 真正为空 → 未分类
        ws.merge_cells("B3:B4")
        ws.merge_cells("B5:B6")
        wb.save(vertical)
    finally:
        wb.close()

    for keep_style in (False, True):
        mode_name = "保真" if keep_style else "极速"
        out = join(tmp, f"v_{int(keep_style)}")
        result = split_file(
            SplitOptions(source_path=vertical, sheet_name="台账", header_row=2, split_column="区域",
                         mode=MODE_FILES, keep_style=keep_style, output_dir=out),
        )
        check(result.rows_by_group == {"浦东": 2, "徐汇": 2, EMPTY_KEY_LABEL: 1},
              f"{mode_name}：纵向合并的分组值被正确继承 {result.rows_by_group}")
        check(result.inherited_rows == 2, f"{mode_name}：记录了继承合并值的行数（B4、B6 两行）")
        # 保真模式输出的子表第 1 行是大标题，表头在第 2 行
        df = pd.read_excel(join(out, "浦东.xlsx"), header=1 if keep_style else 0)
        check(df["单号"].tolist() == ["S-1", "S-2"], f"{mode_name}：「浦东」文件包含被合并覆盖的两行")
        if keep_style:
            # 保真：完整落在同一分组里的合并区域被原样重建（B4 是合并单元格，读出来为空）
            wb = open_book(join(out, "浦东.xlsx"))
            try:
                merged = merged_ranges(wb.active)
            finally:
                wb.close()
            check("B3:B4" in merged and "A1:C1" in merged,
                  f"保真：同一分组内的纵向合并区域与大标题合并被原样重建（{merged}）")
        else:
            check(df["区域"].tolist() == ["浦东", "浦东"], "极速：子表中合并区域内的值已补齐")

    # 2) 其它列的纵向合并被分组切断 → 用左上角的值补齐
    cut = make_styled_book(join(tmp, "合并被切断.xlsx"), "客户列合并被分组切断", [], headers=["单号", "区域", "客户"])
    wb = open_book(cut)
    try:
        ws = wb.active
        ws["A3"], ws["B3"], ws["C3"] = "S-1", "浦东", "甲公司"
        ws["A4"], ws["B4"] = "S-2", "徐汇"                 # C4 与 C3 合并（跨分组）
        ws.merge_cells("C3:C4")
        wb.save(cut)
    finally:
        wb.close()
    split_file(SplitOptions(source_path=cut, sheet_name="台账", header_row=2, split_column="区域",
                            mode=MODE_FILES, keep_style=True, output_dir=join(tmp, "cut")))
    wb = open_book(join(tmp, "cut", "徐汇.xlsx"))
    try:
        cut_ws = wb.active
        check(cut_ws["A3"].value == "S-2" and cut_ws["C3"].value == "甲公司", "被分组切断的合并单元格：子表中补齐为左上角的值")
        check(merged_ranges(cut_ws) == {"A1:C1"}, f"切断后的合并不再重建（{merged_ranges(cut_ws)}）")
    finally:
        wb.close()

    # 3) 日期型 / 数值型分组值
    typed = make_styled_book(join(tmp, "日期数值分组.xlsx"), "日期与数值分组值", [], headers=["名称", "分组"])
    wb = open_book(typed)
    try:
        ws = wb.active
        ws["A3"], ws["B3"] = "甲", dt.datetime(2026, 3, 15)
        ws["B3"].number_format = "yyyy-mm-dd"
        ws["A4"], ws["B4"] = "乙", 1200
        ws["A5"], ws["B5"] = "丙", 1200.5
        ws["A6"], ws["B6"] = "丁", None
        wb.save(typed)
    finally:
        wb.close()
    for keep_style in (False, True):
        result = split_file(
            SplitOptions(source_path=typed, sheet_name="台账", header_row=2, split_column="分组",
                         mode=MODE_FILES, keep_style=keep_style, output_dir=join(tmp, f"t_{int(keep_style)}")),
        )
        names = sorted(os.path.basename(p) for p in result.outputs)
        check(names == ["1200.5.xlsx", "1200.xlsx", "2026-03-15.xlsx", "未分类.xlsx"],
              f"{'保真' if keep_style else '极速'}：日期/数值分组值生成安全的文件名 {names}")


def test_split_safety(tmp: str) -> None:
    print("\n=== 拆分 · 安全性与边界 ===")
    paths = build_fixture(tmp)
    out_dir = join(tmp, "split_safety")

    # 清洗后撞名：a/b 与 a_b 都变成 a_b
    book = make_styled_book(join(tmp, "撞名.xlsx"), "清洗后撞名", [], headers=["序号", "分组"])
    wb = open_book(book)
    try:
        ws = wb.active
        ws["A3"], ws["B3"] = 1, "a/b"
        ws["A4"], ws["B4"] = 2, "a_b"
        wb.save(book)
    finally:
        wb.close()
    reporter, logs = make_reporter()
    result = split_file(SplitOptions(source_path=book, sheet_name="台账", header_row=2, split_column="分组",
                                     mode=MODE_FILES, output_dir=out_dir), reporter)
    names = sorted(os.path.basename(p) for p in result.outputs)
    check(names == ["a_b (1).xlsx", "a_b.xlsx"], f"清洗后撞名的分组自动改名，互不覆盖：{names}")
    check(has_log(logs, "重名", "warn"), "撞名时给出警告")

    # 输出目录已有同名文件
    with open(join(out_dir, "浦东新区.xlsx"), "w") as fh:
        fh.write("old")
    reporter, logs = make_reporter()
    result = split_file(split_options(paths["combined"], MODE_FILES, out_dir, False), reporter)
    moved = [p for p in result.outputs if "浦东新区" in os.path.basename(p)][0]
    check(os.path.basename(moved) == "浦东新区 (1).xlsx", "目录里已有同名文件时自动追加 (1)，不覆盖")
    check(has_log(logs, "已存在", "warn"), "提示文件已存在")

    # 参数边界
    bad = split_options(paths["combined"], MODE_FILES, join(tmp, "s2"), False)
    bad.header_row = 99
    raises(PrismSheetError, "表头行号超出范围时给出中文提示", split_file, bad)
    bad = split_options(paths["combined"], MODE_FILES, join(tmp, "s3"), False)
    bad.split_column = "不存在的列"
    raises(PrismSheetError, "拆分依据列不存在时给出中文提示", split_file, bad)
    bad = split_options(paths["combined"], MODE_FILES, join(tmp, "s4"), True)
    bad.split_column = "不存在的列"
    raises(PrismSheetError, "保真模式下同样提示", split_file, bad)
    raises(PrismSheetError, "未指定输出目录时提示", split_file,
           SplitOptions(source_path=paths["combined"], header_row=2, split_column="区域", mode=MODE_FILES))
    raises(PrismSheetError, "未选择拆分依据列时提示", split_file,
           SplitOptions(source_path=paths["combined"], header_row=2, mode=MODE_FILES, output_dir=join(tmp, "s6")))
    raises(ExcelFileError, "源文件不存在时提示", split_file,
           SplitOptions(source_path=join(tmp, "没有这个文件.xlsx"), header_row=1, split_column="x",
                        mode=MODE_FILES, output_dir=join(tmp, "s7")))

    # 输出被占用
    with mock.patch("os.replace", side_effect=PermissionError(13, "locked", "x")):
        raises(FileLockedError, "输出被占用时给出中文提示", split_file,
               split_options(paths["combined"], MODE_FILES, join(tmp, "s5"), False))
    check(not leftovers(join(tmp, "s5")), "占用失败后清理临时文件")


def test_structure_scan_and_perf(tmp: str) -> None:
    print("\n=== 工作表结构扫描 / 数据区回溯性能 ===")
    paths = build_fixture(tmp)

    structure = scan_sheet_structure(paths["combined"], "销售明细")
    check(sorted(structure.merged) == [(1, 1, 1, 6), (8, 8, 3, 4)], f"扫描出合并区域：{structure.merged}")
    check(structure.nonblank_rows[0] == 1 and structure.last_nonblank_row == 10, "扫描出非空行范围")
    check(6 not in structure.nonblank_rows, "整行空值不计入非空行")
    check(structure.vertical_merges_in(2) == [], "横向合并不算纵向合并")

    inflated = join(tmp, "被撑大的表.xlsx")
    wb = Workbook()
    ws = wb.active
    for row in range(1, 42):
        ws.cell(row=row, column=1, value=row)
    for col in range(1, 6):
        ws.cell(row=6000, column=col).font = Font(bold=True)   # 历史格式把 max_row 撑到 6000
    wb.save(inflated)
    wb.close()
    wb = open_book(inflated)
    try:
        before = len(wb.active._cells)
        check(last_non_empty_row(wb.active, 2) == 41, "max_row 被撑大时仍能找到真正的最后一行")
        check(len(wb.active._cells) <= before + 5, "回溯过程不会为空行批量创建单元格对象")
    finally:
        wb.close()


def test_read_helpers(tmp: str) -> None:
    print("\n=== 读取辅助函数 ===")
    paths = build_fixture(tmp)
    check(read_sheet_names(paths["a"]) == ["台账", "备注"], "读取 Sheet 名列表")
    check(read_header_row(paths["a"], "台账", 2) == HEADERS, "读取第 2 行表头")
    check(read_header_row(paths["a"], "台账", 6)[0] is None, "读取空值行返回空值")
    raises(ExcelFileError, "Sheet 名不存在时提示", read_header_row, paths["a"], "不存在的Sheet", 2)
    raises(PrismSheetError, "表头行号必须 ≥ 1（read_header_row）", read_header_row, paths["a"], None, 0)
    raises(PrismSheetError, "表头行号必须 ≥ 1（read_dataframe）", read_dataframe, paths["a"], None, 0)


# ==========================================================================
# 7. 批量重命名
# ==========================================================================
def test_rename_rules(tmp: str) -> None:
    print("\n=== 重命名 · 规则叠加（前缀 / 后缀 / 替换 / 正则 / 序号）===")
    work = join(tmp, "rules")
    files = make_files(work, "报告A.xlsx", "报告B.xlsx", "报告C.xls")

    plan = build_plan(files, RenameRules(prefix="2026_", suffix="_已核对", find_text="报告", replace_text="结算"))
    check([it.new_name for it in plan] == ["2026_结算A_已核对.xlsx", "2026_结算B_已核对.xlsx", "2026_结算C_已核对.xls"],
          "前缀 + 后缀 + 替换可叠加，且各自保留原扩展名")
    check(all(it.status == STATUS_OK for it in plan), "无冲突时状态为可执行")
    check(names_in(work) == sorted(["报告A.xlsx", "报告B.xlsx", "报告C.xls"]), "生成预览不改动磁盘")

    plan = build_plan(files[:2], RenameRules(add_sequence=True, seq_start=1, seq_digits=3))
    check([it.new_name for it in plan] == ["001_报告A.xlsx", "002_报告B.xlsx"], "序号补零并递增（在前）")
    plan = build_plan(files[:2], RenameRules(add_sequence=True, seq_start=10, seq_digits=2, seq_position="suffix"))
    check([it.new_name for it in plan] == ["报告A_10.xlsx", "报告B_11.xlsx"], "序号可放在后面并自定义起始值")

    plan = build_plan(files[:2], RenameRules(find_text=r"报告([A-Z])", replace_text=r"结算-\1", use_regex=True))
    check([it.new_name for it in plan] == ["结算-A.xlsx", "结算-B.xlsx"], "正则捕获组替换")

    check(build_plan(files[:1], RenameRules(find_text="报告", replace_text="报告"))[0].status == STATUS_UNCHANGED,
          "新旧名称相同 → 无变化")
    item = build_plan(files[:1], RenameRules(find_text="报告A", replace_text=""))[0]
    check(item.status == STATUS_ERROR and "为空" in item.message, "新名称为空 → 规则错误")
    item = build_plan(files[:1], RenameRules(prefix="a/b:"))[0]
    check(item.status == STATUS_ERROR and "非法字符" in item.message, "新名称含非法字符 → 规则错误")
    item = build_plan(files[:1], RenameRules(find_text="报告A", replace_text="CON"))[0]
    check(item.status == STATUS_ERROR and "保留名" in item.message, "新名称命中 Windows 保留名 → 规则错误")

    result = execute_plan(build_plan(files[:2], RenameRules(prefix="新_")))
    check(result.renamed == 2 and result.skipped == 0, "执行重命名：成功 2 个")
    check(names_in(work) == sorted(["新_报告A.xlsx", "新_报告B.xlsx", "报告C.xls"]), "磁盘文件名已更新")
    check(content(join(work, "新_报告A.xlsx")) == "报告A.xlsx", "文件内容未被改动")


def test_rename_regex_errors(tmp: str) -> None:
    print("\n=== 重命名 · 正则错误不会闪退 ===")
    files = make_files(join(tmp, "regex"), "报告A.xlsx")

    for rules, label in (
        (RenameRules(find_text="[", use_regex=True), "未闭合的字符集 ["),
        (RenameRules(find_text="(", use_regex=True), "未闭合的分组 ("),
        (RenameRules(find_text="报告", replace_text="\\1", use_regex=True), "引用不存在的分组 \\1"),
        (RenameRules(find_text="报告", replace_text="\\g<名字>", use_regex=True), "引用不存在的组名 \\g<名字>"),
    ):
        exc = raises(PrismSheetError, f"正则错误被捕获并翻译为中文：{label}", build_plan, files, rules)
        check("正则" in str(exc), "错误信息说明是正则问题")
    raises(PrismSheetError, "序号位数越界被拦截", build_plan, files, RenameRules(add_sequence=True, seq_digits=11))
    raises(PrismSheetError, "序号起始值为负被拦截", build_plan, files, RenameRules(add_sequence=True, seq_start=-1))
    check(names_in(join(tmp, "regex")) == ["报告A.xlsx"], "正则出错时磁盘文件不受影响")


def test_rename_conflicts(tmp: str) -> None:
    print("\n=== 重命名 · 冲突检测与拦截 ===")
    # 1) 规则导致两个文件同名
    work = join(tmp, "c1")
    files = make_files(work, "报告A.xlsx", "报告B.xlsx")
    plan = build_plan(files, RenameRules(find_text="报告.", replace_text="同名", use_regex=True))
    check(all(it.status == STATUS_CONFLICT for it in plan), "同规则撞名 → 全部标记冲突")
    raises(PrismSheetError, "存在冲突时拒绝执行", execute_plan, plan)
    check(names_in(work) == sorted(["报告A.xlsx", "报告B.xlsx"]), "冲突时源文件未被改动")

    # 2) 仅大小写不同的撞名（Windows 文件系统不区分大小写）
    work = join(tmp, "c2")
    files = make_files(work, "a1.xlsx", "A2.xlsx")
    plan = build_plan(files, RenameRules(find_text=r"^([aA])\d$", replace_text=r"\1", use_regex=True))
    check([it.new_name for it in plan] == ["a.xlsx", "A.xlsx"], "目标名仅大小写不同")
    check(all(it.status == STATUS_CONFLICT for it in plan) and "重名" in plan[0].message,
          "仅大小写不同的两个目标名 → 判定为冲突")
    raises(PrismSheetError, "大小写冲突时拒绝执行", execute_plan, plan)
    check(names_in(work) == sorted(["a1.xlsx", "A2.xlsx"]), "大小写冲突时文件未被改动")

    # 3) 目标名已被磁盘上不在列表中的文件占用
    work = join(tmp, "c3")
    files = make_files(work, "源.xlsx", "目标.xlsx")
    plan = build_plan(files[:1], RenameRules(find_text="源", replace_text="目标"))
    check(plan[0].status == STATUS_CONFLICT and "已存在" in plan[0].message, "撞上磁盘已有文件 → 冲突")
    raises(PrismSheetError, "覆盖风险被阻止", execute_plan, plan)
    check(content(join(work, "目标.xlsx")) == "目标.xlsx", "已有文件未被覆盖")

    # 4) 目标名被列表中"不会改名"的文件占用
    work = join(tmp, "c4")
    files = make_files(work, "报告A.xlsx", "报告B.xlsx")
    plan = build_plan(files, RenameRules(find_text="报告A", replace_text="报告B"))
    check(plan[0].status == STATUS_CONFLICT and "不会改名" in plan[0].message, "撞上不参与改名的文件 → 冲突")
    check(plan[1].status == STATUS_UNCHANGED, "被占用的那个文件本身是「无变化」")

    # 5) 源文件在预览前已不存在
    raises(PrismSheetError, "源文件不存在时提示", build_plan, [join(work, "不存在.xlsx")], RenameRules(prefix="x"))

    # 6) 不同文件夹里的同名文件互不冲突（递归拖入文件夹时非常常见）
    work = join(tmp, "c5")
    first = make_files(join(work, "一月"), "报表.xlsx")[0]
    second = make_files(join(work, "二月"), "报表.xlsx")[0]
    plan = build_plan([first, second], RenameRules(prefix="2026_"))
    check(all(it.status == STATUS_OK for it in plan), "不同目录的同名文件加同一前缀 → 不应误报冲突")
    check(execute_plan(plan).renamed == 2, "两个同名文件都被成功改名")
    check(os.path.exists(join(work, "一月", "2026_报表.xlsx")) and os.path.exists(join(work, "二月", "2026_报表.xlsx")),
          "各自在自己的文件夹里完成了改名")


def test_rename_execute(tmp: str) -> None:
    print("\n=== 重命名 · 执行（互换 / 链式 / 仅大小写 / 回滚）===")
    # 1) 互换：ab.xlsx ↔ ba.xlsx（用真实规则触发，验证"占用者自己也会改名"不被误判）
    work = join(tmp, "swap")
    p1, p2 = make_files(work, "ab.xlsx", "ba.xlsx")
    plan = build_plan([p1, p2], RenameRules(find_text=r"^(.)(.)$", replace_text=r"\2\1", use_regex=True))
    check(all(it.status == STATUS_OK for it in plan), "互换改名不被误判为冲突")
    check(execute_plan(plan).renamed == 2, "A↔B 互换成功")
    check(content(p1) == "ba.xlsx" and content(p2) == "ab.xlsx", "互换后两个文件的内容没有互相覆盖")

    # 2) 链式：1.xlsx → 2.xlsx、2.xlsx → 3.xlsx（题目要求核对的场景）
    work = join(tmp, "chain")
    p1, p2 = make_files(work, "1.xlsx", "2.xlsx")
    chain = [
        RenamePlanItem(path=p1, old_name="1.xlsx", new_name="2.xlsx", status=STATUS_OK),
        RenamePlanItem(path=p2, old_name="2.xlsx", new_name="3.xlsx", status=STATUS_OK),
    ]
    check(execute_plan(chain).renamed == 2, "链式 1→2、2→3 执行成功")
    check(content(join(work, "2.xlsx")) == "1.xlsx", "链式：原 1.xlsx 的内容现在位于 2.xlsx")
    check(content(join(work, "3.xlsx")) == "2.xlsx", "链式：原 2.xlsx 的内容现在位于 3.xlsx")
    check(names_in(work) == ["2.xlsx", "3.xlsx"], "链式执行后没有临时文件残留")

    # 3) 三文件循环改名（abc → cab → bca → abc）：每个目标名都是另一个文件的原名
    work = join(tmp, "cycle")
    files = make_files(work, "abc.xlsx", "bca.xlsx", "cab.xlsx")
    plan = build_plan(files, RenameRules(find_text=r"^(.)(.)(.)$", replace_text=r"\3\1\2", use_regex=True))
    check(all(it.status == STATUS_OK for it in plan), "三文件循环改名不被误判为冲突")
    execute_plan(plan)
    check(content(join(work, "cab.xlsx")) == "abc.xlsx", "循环改名：abc → cab")
    check(content(join(work, "bca.xlsx")) == "cab.xlsx", "循环改名：cab → bca")
    check(content(join(work, "abc.xlsx")) == "bca.xlsx", "循环改名：bca → abc")

    # 4) 仅大小写变化：a.xlsx → A.xlsx
    work = join(tmp, "case")
    p = make_files(work, "a.xlsx")[0]
    plan = build_plan([p], RenameRules(find_text="a", replace_text="A"))
    check(plan[0].status == STATUS_OK and "大小写" in plan[0].message, "仅大小写变化被允许")
    execute_plan(plan)
    check(names_in(work) == ["A.xlsx"], "大小写改名成功")

    # 5) 中途失败 → 整体回滚（模拟第 2 个文件被 WPS 占用）
    work = join(tmp, "rollback")
    p1, p2, p3 = make_files(work, "甲.xlsx", "乙.xlsx", "丙.xlsx")
    plan = build_plan([p1, p2, p3], RenameRules(prefix="新_"))
    real_rename = os.rename
    calls = {"n": 0}

    def flaky_rename(src, dst, *args, **kwargs):
        calls["n"] += 1
        if calls["n"] == 2:
            raise PermissionError(32, "另一个程序正在使用此文件", src)
        return real_rename(src, dst, *args, **kwargs)

    with mock.patch("core.renamer.os.rename", side_effect=flaky_rename):
        exc = raises(FileLockedError, "文件被占用时给出中文提示", execute_plan, plan)
    check(LOCKED_HINT in str(exc), f"提示包含「{LOCKED_HINT}」")
    check(names_in(work) == sorted(["甲.xlsx", "乙.xlsx", "丙.xlsx"]), "失败后已整体回滚，原文件名全部恢复")
    check(content(p1) == "甲.xlsx", "回滚后文件内容完好")

    # 6) 预览到执行之间目标名被其它程序创建 → 执行前复核并拒绝
    work = join(tmp, "late")
    src = make_files(work, "源.xlsx")[0]
    plan = build_plan([src], RenameRules(find_text="源", replace_text="目标"))
    check(plan[0].status == STATUS_OK, "预览时目标不存在，可执行")
    late = make_files(work, "目标.xlsx")[0]
    raises(PrismSheetError, "执行前复核发现目标已存在 → 拒绝执行", execute_plan, plan)
    check(content(src) == "源.xlsx" and content(late) == "目标.xlsx", "拒绝执行时源文件与目标文件都未被改动")

    # 7) 全部为"无变化"时无需执行
    plan = build_plan([src], RenameRules())
    result = execute_plan(plan)
    check(result.renamed == 0 and result.skipped == 1, "没有需要改名的文件时安全返回")


def test_io_guard_messages(tmp: str) -> None:
    print("\n=== 异常翻译：文件占用 / 不存在 / 目录无权限 ===")
    missing = join(tmp, "不存在.xlsx")
    try:
        with io_guard(missing):
            raise FileNotFoundError(2, "no such file", missing)
    except ExcelFileError as exc:
        check("文件不存在" in str(exc), "FileNotFoundError → 文件不存在")
    else:
        raise AssertionError("未抛出 ExcelFileError")

    target = join(tmp, "被占用.xlsx")
    with open(target, "w") as fh:
        fh.write("x")
    try:
        with io_guard(target):
            raise PermissionError(13, "locked", target)
    except FileLockedError as exc:
        check(LOCKED_HINT in str(exc), "目标已存在时的 PermissionError → 提示被 Excel/WPS 占用")
    else:
        raise AssertionError("未抛出 FileLockedError")

    try:
        with io_guard(join(tmp, "新建 目录", "结果.xlsx")):
            raise PermissionError(13, "denied")
    except FileLockedError as exc:
        check(NO_WRITE_HINT in str(exc), "目标不存在时的 PermissionError → 提示目录无写入权限")
    else:
        raise AssertionError("未抛出 FileLockedError")

    try:
        with io_guard(None):
            raise ValueError("boom")
    except PrismSheetError as exc:
        check("ValueError: boom" in str(exc), "其它异常带类型名包装")
    else:
        raise AssertionError("未抛出 PrismSheetError")

    raises(PrismSheetError, "空目录名被拒绝", ensure_dir, "")
    ensure_dir(join(tmp, "新建 目录"))
    check(os.path.isdir(join(tmp, "新建 目录")), "ensure_dir 能创建多级目录")

    blocked = join(tmp, "blocked")
    make_files(blocked, "是文件")
    raises(PrismSheetError, "路径被文件占用时无法创建目录", ensure_dir, join(blocked, "是文件", "sub"))


def test_style_copy_independence(tmp: str) -> None:
    print("\n=== 样式深拷贝独立性（StyleProxy 安全）===")
    src_wb = Workbook()
    dst_wb = Workbook()
    src, dst = src_wb.active["A1"], dst_wb.active["A1"]
    src.font = Font(bold=True, color="FF0000")
    src.fill = PatternFill("solid", fgColor="00FF00")
    src.border = Border(left=THIN)
    src.alignment = Alignment(horizontal="center")
    src.number_format = "#,##0.00"
    copy_cell_style(src, dst)
    check(dst.font.bold is True and dst.fill.fgColor.rgb.endswith("00FF00"), "font / fill 被拷贝")
    check(dst.border.left.style == "thin" and dst.alignment.horizontal == "center", "border / alignment 被拷贝")
    check(dst.number_format == "#,##0.00", "number_format 被拷贝")
    src.font = Font(bold=False)
    check(dst.font.bold is True, "源样式变化不影响已拷贝的样式（深拷贝，无 StyleProxy 报错）")
    src_wb.close()
    dst_wb.close()


# ==========================================================================
# 8. 第三轮回归：临时文件过滤、输出防重名、异常时释放工作簿
# ==========================================================================
def test_office_temp_file_filtering(tmp: str) -> None:
    print("\n=== 文件收集 · Office/WPS 临时锁文件 ===")
    normal = make_files(tmp, "正常.xlsx", "普通.txt")
    locks = make_files(tmp, "~$正常.xlsx", ".~正常.xlsx", "~WRL1234.tmp")

    scanned = collect_files([tmp], excel_only=True)
    check([os.path.basename(p) for p in scanned] == ["正常.xlsx"],
          "目录扫描忽略 ~$、.~ 锁文件和 ~WRL 临时文件")
    direct = collect_files([*locks, normal[0]], excel_only=True)
    check([os.path.basename(p) for p in direct] == ["正常.xlsx"],
          "直接拖入临时锁文件同样忽略")

    scanned_all = collect_files([tmp], excel_only=False)
    check(sorted(os.path.basename(p) for p in scanned_all) == sorted(["正常.xlsx", "普通.txt"]),
          "关闭 Excel 扩展名过滤后仍忽略 ~WRL*.tmp")
    check(collect_files(locks, excel_only=False) == [],
          "直接拖入锁文件在非 Excel 收集模式下也为空")


def test_split_output_uniqueness_regression(tmp: str) -> None:
    print("\n=== 拆分 · 输出自动防重名回归 ===")
    paths = build_fixture(tmp)
    for keep_style in (False, True):
        out_dir = join(tmp, f"mode_b_{int(keep_style)}")
        existing = make_files(out_dir, "result.xlsx")[0]
        options = split_options(
            paths["combined"], MODE_SHEETS, join(out_dir, "result"), keep_style
        )
        result = split_file(options)
        check(os.path.basename(result.outputs[0]) == "result (1).xlsx",
              f"{'保真' if keep_style else '极速'}模式 B 在补 .xlsx 后防重名")
        check(content(existing) == "result.xlsx", "已有 result.xlsx 的内容未被覆盖")

    # 允许覆盖任务前的旧文件，也不能让同次任务中清洗后同名的分组互相覆盖。
    book = make_styled_book(join(tmp, "允许覆盖撞名.xlsx"), "允许覆盖撞名", [], headers=["序号", "分组"])
    wb = open_book(book)
    try:
        wb.active["A3"], wb.active["B3"] = 1, "a/b"
        wb.active["A4"], wb.active["B4"] = 2, "a_b"
        wb.save(book)
    finally:
        wb.close()
    result = split_file(SplitOptions(
        source_path=book, sheet_name="台账", header_row=2, split_column="分组",
        mode=MODE_FILES, output_dir=join(tmp, "allow_overwrite"), allow_overwrite=True,
    ))
    check(sorted(os.path.basename(p) for p in result.outputs) == ["a_b (1).xlsx", "a_b.xlsx"],
          "allow_overwrite=True 时，同次任务内的分组仍自动防重名")


def test_destination_workbook_closed_on_failure(tmp: str) -> None:
    print("\n=== 保真写出 · 异常/取消时关闭新建工作簿 ===")
    paths = build_fixture(tmp)
    real_close = Workbook.close

    def exercise(module_name, operation):
        created, closed = [], []

        def tracked_close(wb):
            closed.append(wb)
            return real_close(wb)

        def create_workbook():
            wb = Workbook()
            created.append(wb)
            return wb

        with mock.patch.object(Workbook, "close", tracked_close), \
                mock.patch(f"core.{module_name}.Workbook", side_effect=create_workbook):
            operation()
        check(bool(created) and all(wb in closed for wb in created),
              f"{module_name}：异常路径关闭了所有新建目标工作簿")

    reporter = Reporter(is_cancelled=lambda: True)
    exercise("merger", lambda: raises(
        TaskCancelled, "合并模式 B 取消", merge_files,
        MergeOptions(files=[paths["a"]], output_path=join(tmp, "merge_cancel.xlsx"),
                     mode=MODE_MULTI_SHEET, header_row=2, keep_style=True), reporter,
    ))

    with mock.patch("core.merger.save_workbook", side_effect=PrismSheetError("模拟保存失败")):
        exercise("merger", lambda: raises(
            PrismSheetError, "合并模式 A 保存失败", merge_files,
            MergeOptions(files=[paths["a"]], output_path=join(tmp, "merge_save.xlsx"),
                         mode=MODE_SINGLE_SHEET, header_row=2, keep_style=True),
        ))

    with mock.patch("core.splitter.save_workbook", side_effect=PrismSheetError("模拟保存失败")):
        exercise("splitter", lambda: raises(
            PrismSheetError, "拆分独立文件保存失败", split_file,
            split_options(paths["combined"], MODE_FILES, join(tmp, "split_save"), True),
        ))

    exercise("splitter", lambda: raises(
        TaskCancelled, "拆分模式 B 取消", split_file,
        split_options(paths["combined"], MODE_SHEETS, join(tmp, "split_cancel.xlsx"), True),
        Reporter(is_cancelled=lambda: True),
    ))


# ==========================================================================
# 运行入口
# ==========================================================================
def temp_base_dir():
    """临时文件的存放位置。

    默认使用系统临时目录；也可以用环境变量 ``PRISMSHEET_TEST_TMP`` 指定到别处
    （例如受限环境下希望把测试产物放在项目目录内时）。
    """
    base = os.path.normpath(os.environ.get("PRISMSHEET_TEST_TMP", "").strip())
    if not base or base == ".":
        return None
    os.makedirs(base, exist_ok=True)
    return base


def remove_tree(path: str, attempts: int = 6, delay: float = 0.25) -> bool:
    """删除测试用的临时目录。

    Windows 上新建的文件可能被杀毒软件 / 搜索索引器短暂占用，标准库
    ``TemporaryDirectory`` 遇到这种情况会**静默跳过**并留下垃圾目录。
    这里改为显式重试，并在最终失败时如实返回 ``False``。
    """
    for attempt in range(attempts):
        shutil.rmtree(path, ignore_errors=True)
        if not os.path.exists(path):
            return True
        time.sleep(delay * (attempt + 1))
    return not os.path.exists(path)


def main() -> int:
    print("PrismSheet core 层自动化测试")
    print(f"Python {sys.version.split()[0]} · openpyxl {openpyxl.__version__} · pandas {pd.__version__}")
    tests = [(name, fn) for name, fn in globals().items() if name.startswith("test_") and callable(fn)]
    failed = []
    uncleaned = []
    for name, fn in tests:
        print(f"\n>>> 用例 {name}")
        tmp = tempfile.mkdtemp(prefix="prismsheet_test_", dir=temp_base_dir())
        try:
            fn(tmp)
        except Exception:  # noqa: BLE001
            print(f"  [FAIL] {name}\n{traceback.format_exc()}")
            failed.append(name)
        finally:
            if not remove_tree(tmp):
                uncleaned.append(tmp)

    print("\n" + "=" * 64)
    print(f"合计：{len(tests)} 个用例，{PASSED} 项断言通过，{len(failed)} 个用例失败")
    if uncleaned:
        print(f"注意：有 {len(uncleaned)} 个临时目录未能自动清理（被其它程序占用），可手动删除：")
        for path in uncleaned:
            print(f"  - {path}")
    else:
        print("临时测试文件已自动清理。")
    if failed:
        print("失败用例：" + "、".join(failed))
        return 1
    print("全部通过。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

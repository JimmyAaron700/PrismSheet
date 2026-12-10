# -*- coding: utf-8 -*-
"""core 包 —— 纯业务逻辑层。

设计约束：
* 本包**不依赖 PySide6**，只依赖 pandas / openpyxl / xlrd 与标准库，
  因此可以在无 GUI 环境下直接 import 做单元测试，或被命令行脚本复用；
* 所有对外抛出的异常都继承 :class:`PrismSheetError`，便于 UI 层统一兜底；
* 读写 Excel 的入口统一经过 :func:`io_guard`，把 ``PermissionError``
  翻译成"文件被 Excel/WPS 占用"的用户可读提示。
"""

from .common import (
    EMPTY_KEY_LABEL,
    EXCEL_EXTS,
    LOCKED_HINT,
    NO_WRITE_HINT,
    TEMP_PREFIX,
    ExcelFileError,
    FileLockedError,
    PrismSheetError,
    Reporter,
    TaskCancelled,
    atomic_output,
    collect_files,
    effective_kind,
    ensure_dir,
    format_sheet_name,
    has_illegal_filename_chars,
    io_guard,
    is_excel_file,
    is_reserved_filename,
    is_xls_file,
    load_workbook,
    make_unique_path,
    normalize_header,
    normalize_key,
    read_dataframe,
    read_header_row,
    read_sheet_names,
    resolve_output_path,
    sanitize_filename,
    save_workbook,
    downcast_integral_floats,
)
from .merger import (
    MODE_MULTI_SHEET,
    MODE_SINGLE_SHEET,
    MergeOptions,
    MergeResult,
    merge_files,
    should_degrade_style,
)
from .sheet_scan import SheetStructure, scan_sheet_structure, scan_structure
from .splitter import (
    MODE_FILES,
    MODE_SHEETS,
    SplitOptions,
    SplitResult,
    split_file,
)
from .renamer import (
    STATUS_CONFLICT,
    STATUS_ERROR,
    STATUS_OK,
    STATUS_UNCHANGED,
    RenamePlanItem,
    RenameResult,
    RenameRules,
    apply_rules,
    build_plan,
    execute_plan,
)
from . import style_utils

__all__ = [
    # common
    "EMPTY_KEY_LABEL",
    "EXCEL_EXTS",
    "LOCKED_HINT",
    "NO_WRITE_HINT",
    "TEMP_PREFIX",
    "ExcelFileError",
    "FileLockedError",
    "PrismSheetError",
    "Reporter",
    "TaskCancelled",
    "atomic_output",
    "collect_files",
    "effective_kind",
    "ensure_dir",
    "format_sheet_name",
    "has_illegal_filename_chars",
    "io_guard",
    "is_excel_file",
    "is_reserved_filename",
    "is_xls_file",
    "load_workbook",
    "make_unique_path",
    "normalize_header",
    "normalize_key",
    "read_dataframe",
    "read_header_row",
    "read_sheet_names",
    "resolve_output_path",
    "sanitize_filename",
    "save_workbook",
    "downcast_integral_floats",
    # merger
    "MODE_MULTI_SHEET",
    "MODE_SINGLE_SHEET",
    "MergeOptions",
    "MergeResult",
    "merge_files",
    "should_degrade_style",
    # sheet_scan
    "SheetStructure",
    "scan_sheet_structure",
    "scan_structure",
    # splitter
    "MODE_FILES",
    "MODE_SHEETS",
    "SplitOptions",
    "SplitResult",
    "split_file",
    # renamer
    "STATUS_CONFLICT",
    "STATUS_ERROR",
    "STATUS_OK",
    "STATUS_UNCHANGED",
    "RenamePlanItem",
    "RenameResult",
    "RenameRules",
    "apply_rules",
    "build_plan",
    "execute_plan",
    "style_utils",
]

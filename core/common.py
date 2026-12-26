# -*- coding: utf-8 -*-
"""core.common —— 路径处理、文件收集、异常体系与 Excel 读取兼容层。

本模块是 core 层的地基：
* 异常体系：``PrismSheetError`` 为基类，UI 层只需捕获它即可兜底；
* 文件收集：拖拽进来的路径可能是文件也可能是文件夹，统一在这里展开去重；
* 命名规范：Windows 非法文件名字符、Sheet 名 31 字符上限与重名冲突；
* 读取兼容层：按**文件真实格式**（魔数）区分 openpyxl / xlrd，对上层屏蔽差异；
* 输出安全：``atomic_output`` 先写临时文件再原子替换，失败/取消不留半成品。
"""

from __future__ import annotations

import contextlib
import datetime as _dt
import functools
import math
import os
import re
import uuid
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

import openpyxl
import pandas as pd

# --------------------------------------------------------------------------
# 常量
# --------------------------------------------------------------------------
XLSX_EXTS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
XLS_EXTS = {".xls"}
EXCEL_EXTS = XLSX_EXTS | XLS_EXTS

#: Windows 文件名非法字符 ``\\ / : * ? " < > |``
ILLEGAL_FILENAME_CHARS = '\\/:*?"<>|'
_ILLEGAL_FILENAME_RE = re.compile(r'[\\/:*?"<>|]')
#: 控制字符（0x00~0x1F 与 0x7F）同样不能出现在 Windows 文件名中
_CONTROL_CHARS_RE = re.compile(r"[\x00-\x1f\x7f]")
#: Excel 工作表名非法字符 ``[ ] : * ? / \\``
_ILLEGAL_SHEET_RE = re.compile(r"[\[\]:*?/\\]")

_ZIP_MAGIC = b"PK\x03\x04"            # .xlsx / .xlsm 本质是 zip
_OLE_MAGIC = b"\xd0\xcf\x11\xe0"      # .xls（BIFF8）本质是 OLE 复合文档

_WINDOWS_RESERVED_NAMES = {
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "CONIN$", "CONOUT$",
    "COM¹", "COM²", "COM³", "LPT¹", "LPT²", "LPT³",
    "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
    "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
}

SHEET_NAME_MAX = 31
FILENAME_MAX = 200
EMPTY_KEY_LABEL = "未分类"
LOCKED_HINT = "文件正被 Excel/WPS 占用，请关闭后重试"
NO_WRITE_HINT = "无法写入目标位置（目录不存在或没有写入权限）"

#: 原子写出时使用的临时文件前缀（以 ``.`` 开头，文件收集时会自动忽略）
TEMP_PREFIX = ".prismsheet_out_"


# --------------------------------------------------------------------------
# 异常体系
# --------------------------------------------------------------------------
class PrismSheetError(Exception):
    """PrismSheet 业务异常基类。UI 层捕获它即可兜底所有可预期错误。"""


class ExcelFileError(PrismSheetError):
    """Excel 文件无法读取 / 格式不受支持 / 结构不符合预期。"""


class FileLockedError(PrismSheetError):
    """文件被 Excel/WPS 占用（底层为 ``PermissionError``）。"""


class TaskCancelled(PrismSheetError):
    """用户主动取消任务。继承业务基类，确保不会被 io_guard 误吞。"""


def _permission_message(path, exc: Optional[BaseException] = None) -> str:
    """把 ``PermissionError`` 翻译成"贴合场景"的中文提示。

    * 目标本身存在 → 多半是被 Excel/WPS 占用（独占打开）；
    * 目标不存在 → 多半是目录不存在或没有写入权限（只读目录、系统目录等）。
    """
    target = str(path) if path else (getattr(exc, "filename", None) or "")
    if not target:
        return LOCKED_HINT
    if os.path.exists(target):
        return f"{LOCKED_HINT}：{target}"
    return f"{NO_WRITE_HINT}：{target}"


@contextlib.contextmanager
def io_guard(path: Optional[str] = None):
    """把底层 IO 异常翻译成用户可读的业务异常。

    用法::

        with io_guard(path):
            df = pd.read_excel(path, ...)

    ``TaskCancelled`` / ``PrismSheetError`` 原样抛出，其余异常统一包装。
    """
    try:
        yield
    except PrismSheetError:
        raise
    except PermissionError as exc:  # 文件被 Excel/WPS 独占，或目录无写权限
        raise FileLockedError(_permission_message(path, exc)) from exc
    except FileNotFoundError as exc:
        raise ExcelFileError(f"文件不存在：{path or exc}") from exc
    except IsADirectoryError as exc:
        raise ExcelFileError(f"路径是一个文件夹而不是文件：{path or exc}") from exc
    except Exception as exc:
        detail = f"{type(exc).__name__}: {exc}"
        if path:
            raise ExcelFileError(f"处理 {os.path.basename(str(path))} 失败（{detail}）") from exc
        raise PrismSheetError(detail) from exc


def publish_output(tmp, target, allow_overwrite: bool) -> None:
    """提交时仍检查重名，避免检查路径至保存期间新建的文件被覆盖。"""
    try:
        if allow_overwrite:
            os.replace(tmp, target)
        elif os.name == "nt":
            os.rename(tmp, target)  # Windows 目标已存在时原子失败
        else:
            os.link(tmp, target)
            os.unlink(tmp)
    except FileExistsError as exc:
        raise PrismSheetError(f"写入期间目标文件已存在，已停止以免覆盖：{target}") from exc


@contextlib.contextmanager
def atomic_output(target, *, allow_overwrite=True):
    """原子写出：先写同目录临时文件，成功后再按覆盖策略提交。

    * 任务失败 / 被取消 / 磁盘写满时，目标位置**不会留下半截文件**；
    * 目标被占用导致替换失败时，翻译为 :class:`FileLockedError`。
    """
    target = str(target)
    parent = os.path.dirname(target) or "."
    tmp = os.path.join(parent, f"{TEMP_PREFIX}{uuid.uuid4().hex}{os.path.splitext(target)[1]}")
    try:
        yield tmp
        with io_guard(target):
            publish_output(tmp, target, allow_overwrite)
    except BaseException:
        with contextlib.suppress(OSError):
            os.remove(tmp)
        raise


# --------------------------------------------------------------------------
# 进度 / 日志 / 取消 回调
# --------------------------------------------------------------------------
@dataclass
class Reporter:
    """业务层向线程层汇报进度的通道。

    core 层永远只调用这里的回调，**绝不直接触碰 Qt 控件**；
    workers 层负责把这些回调转成 Qt Signal。
    """

    log: Callable[[str, str], None] = lambda message, level="info": None
    progress: Callable[[int, int], None] = lambda current, total: None
    is_cancelled: Callable[[], bool] = lambda: False

    def info(self, message: str) -> None:
        self.log(message, "info")

    def warn(self, message: str) -> None:
        self.log(message, "warn")

    def error(self, message: str) -> None:
        self.log(message, "error")

    def success(self, message: str) -> None:
        self.log(message, "success")

    def step(self, current: int, total: int) -> None:
        self.progress(current, total)

    def check_cancel(self) -> None:
        """若用户已请求取消，则抛出 :class:`TaskCancelled` 中断业务循环。"""
        if self.is_cancelled():
            raise TaskCancelled("任务已取消")


# --------------------------------------------------------------------------
# 路径与文件收集
# --------------------------------------------------------------------------
def _norm(path) -> str:
    """Windows 下用于比较路径是否同一文件（大小写不敏感）。"""
    return os.path.normcase(os.path.abspath(str(path)))


def is_excel_file(path) -> bool:
    """按扩展名判断是否为 Excel 文件（仅用于文件收集阶段的粗筛）。"""
    return Path(str(path)).suffix.lower() in EXCEL_EXTS


def _is_temporary_file(path) -> bool:
    """判断是否为隐藏文件、Office/WPS 锁文件或程序写出的临时文件。"""
    name = Path(str(path)).name
    lowered = name.lower()
    return (
        name.startswith("~$")
        or name.startswith(".")  # 包含 WPS 的 .~*.xlsx，以及 PrismSheet 临时文件
        or name.startswith(TEMP_PREFIX)
        or (lowered.startswith("~wrl") and lowered.endswith(".tmp"))
    )


def _read_magic(path) -> bytes:
    with open(path, "rb") as fh:
        return fh.read(8)


@functools.lru_cache(maxsize=1024)
def _sniff_cached(abs_path: str, mtime: float, size: int) -> str:
    """读取文件头判断容器格式：``zip`` / ``ole`` / ``unknown``（按路径+mtime 缓存）。"""
    try:
        head = _read_magic(abs_path)
    except OSError:
        return "unknown"
    if head.startswith(_OLE_MAGIC):
        return "ole"
    if head.startswith(_ZIP_MAGIC):
        return "zip"
    return "unknown"


def sniff_container(path) -> str:
    """返回文件真实容器格式：``zip``（xlsx 家族）/ ``ole``（xls）/ ``unknown``。"""
    try:
        stat = os.stat(str(path))
    except OSError:
        return "unknown"
    return _sniff_cached(os.path.abspath(str(path)), stat.st_mtime, stat.st_size)


def effective_kind(path) -> str:
    """判断文件"实际是"哪种 Excel：``xlsx`` / ``xls`` / ``other``。

    以文件头魔数为准，纠正**扩展名与内容不一致**的情况——
    WPS/网页导出经常把 xlsx 内容存成 ``.xls``（或反过来），
    这类文件若只看扩展名会直接报 ``BadZipFile`` / ``XLRDError``。
    魔数无法识别时退回按扩展名判断。
    """
    ext = Path(str(path)).suffix.lower()
    if ext not in EXCEL_EXTS:
        return "other"
    container = sniff_container(path)
    if container == "zip":
        return "xlsx"
    if container == "ole":
        return "xls"
    return "xls" if ext in XLS_EXTS else "xlsx"


def is_xls_file(path) -> bool:
    """文件是否为旧版 BIFF 格式（按真实内容判断，见 :func:`effective_kind`）。"""
    return effective_kind(path) == "xls"


def ensure_dir(path) -> str:
    """确保目录存在并返回该目录路径（权限问题翻译成中文提示）。"""
    target = str(path)
    if not target:
        raise PrismSheetError("输出目录不能为空")
    try:
        os.makedirs(target, exist_ok=True)
    except PermissionError as exc:
        raise PrismSheetError(f"无法创建输出目录（没有写入权限）：{target}") from exc
    except OSError as exc:
        raise PrismSheetError(f"无法创建输出目录：{target}（{exc.strerror or exc}）") from exc
    return target


def _iter_folder(folder: Path, recursive: bool) -> List[Path]:
    """展开文件夹；单个子项无权限/路径过长时跳过该项，不中断整体扫描。"""
    iterator = folder.rglob("*") if recursive else folder.glob("*")
    found: List[Path] = []
    with contextlib.suppress(PermissionError, OSError):
        for entry in iterator:
            try:
                if entry.is_file():
                    found.append(entry)
            except (PermissionError, OSError):
                continue
    found.sort()
    return found


def collect_files(
    paths: Iterable[str],
    *,
    recursive: bool = True,
    excel_only: bool = True,
) -> List[str]:
    """把"文件 + 文件夹"混合路径展开成去重后的文件列表。

    * 拖入文件夹时递归扫描（``recursive=True``），只保留 Excel 文件；
    * 跳过 Office/WPS 临时锁文件（``~$``、``.~``、``~WRL*.tmp``）、隐藏文件与程序临时文件；
    * 以规范化后的绝对路径做大小写不敏感去重，保持首次出现顺序；
    * 中文 / 空格路径、混合文件类型、重复拖入均能正确处理。
    """
    exts = EXCEL_EXTS if excel_only else None
    result: List[str] = []
    seen = set()

    for raw in paths or []:
        if not raw:
            continue
        p = Path(str(raw))
        try:
            if p.is_dir():
                candidates = _iter_folder(p, recursive)
            elif p.is_file():
                candidates = [p]
            else:
                continue  # 路径不存在（拖入后又被删除等）
        except (PermissionError, OSError):
            continue

        for f in candidates:
            if _is_temporary_file(f):
                continue
            if exts is not None and f.suffix.lower() not in exts:
                continue
            key = _norm(f)
            if key in seen:
                continue
            seen.add(key)
            result.append(str(f))

    return result


def utf16_length(text: str) -> int:
    """Windows 路径长度按 UTF-16 代码单元计算，部分字符占两个位置。"""
    return len(text.encode("utf-16-le", errors="surrogatepass")) // 2


def _truncate_utf16(text: str, limit: int) -> str:
    return text.encode("utf-16-le")[:2 * limit].decode("utf-16-le", errors="ignore")


def sanitize_filename(
    name: str,
    replacement: str = "_",
    fallback: str = "未命名",
    max_length: int = FILENAME_MAX,
) -> str:
    """把任意文本清洗成合法的 Windows 文件名（不含扩展名）。

    * ``\\\\ / : * ? " < > |`` 与控制字符全部替换为 ``replacement``；
    * 去掉换行/制表符，去掉结尾的空格与点（Windows 不允许）；
    * 命中 CON/PRN/AUX/NUL/COM1-9/LPT1-9 等保留名时加下划线前缀；
    * 超长时截断主干，保留扩展名；``max_length`` 可按完整输出路径进一步收紧。
    """
    limit = max(1, int(max_length))
    text = str(name)
    cleaned = _ILLEGAL_FILENAME_RE.sub(replacement, text)
    # 先把换行/制表符归一为空格，再处理其余控制字符，避免制表符变成结尾的下划线
    cleaned = cleaned.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    cleaned = _CONTROL_CHARS_RE.sub(replacement, cleaned)
    cleaned = cleaned.strip().rstrip(". ")

    cleaned = cleaned or fallback
    stem, ext = os.path.splitext(cleaned)
    if utf16_length(cleaned) > limit:
        keep = limit - utf16_length(ext)
        short = _truncate_utf16(stem, keep) if keep > 0 else ""
        cleaned = short + ext if short else _truncate_utf16(cleaned, limit)
    cleaned = cleaned.rstrip(". ") or "_"
    # 截断也可能产生保留名。设备名的判定只取第一个点之前的部分。
    if is_reserved_filename(cleaned):
        cleaned = _truncate_utf16("_" + cleaned, limit).rstrip(". ")
    return cleaned


def format_sheet_name(name: str, used: Optional[Iterable[str]] = None, fallback: str = "Sheet") -> str:
    """生成合法的 Excel 工作表名：清洗非法字符 + 截断 31 字符 + 处理重名。

    ``used`` 传入已占用的名称集合（大小写不敏感比较），重名时自动追加 ``_2``、``_3``。
    """
    used_lower = {str(u).lower() for u in (used or [])}

    cleaned = _ILLEGAL_SHEET_RE.sub("_", str(name))
    cleaned = _CONTROL_CHARS_RE.sub(" ", cleaned)
    cleaned = cleaned.replace("\r", " ").replace("\n", " ").replace("\t", " ")
    cleaned = cleaned.strip().strip("'")
    if not cleaned:
        cleaned = fallback

    base = _truncate_utf16(cleaned, SHEET_NAME_MAX).rstrip("' ") or "Sheet"
    if base.lower() not in used_lower:
        return base

    index = 2
    while True:
        suffix = f"_{index}"
        candidate = _truncate_utf16(base, SHEET_NAME_MAX - len(suffix)) + suffix
        if candidate.lower() not in used_lower:
            return candidate
        index += 1


def is_reserved_filename(stem: str) -> bool:
    """判断主干名是否命中 Windows 保留设备名（CON/PRN/AUX/NUL/COM1-9/LPT1-9）。"""
    return str(stem).partition(".")[0].rstrip(" ").upper() in _WINDOWS_RESERVED_NAMES


def has_illegal_filename_chars(name: str) -> bool:
    """判断文件名是否包含 ``\\\\ / : * ? " < > |`` 或控制字符。"""
    return bool(_ILLEGAL_FILENAME_RE.search(str(name)) or _CONTROL_CHARS_RE.search(str(name)))


def make_unique_path(path) -> str:
    """若路径已存在，则在主干后追加 `` (1)``、`` (2)``… 直到不冲突。"""
    p = Path(str(path))
    if not p.exists():
        return str(p)
    stem, suffix, parent = p.stem, p.suffix, p.parent
    index = 1
    while True:
        candidate = parent / f"{stem} ({index}){suffix}"
        if not candidate.exists():
            return str(candidate)
        index += 1


def resolve_output_path(
    path,
    protected: Optional[Iterable[str]] = None,
    allow_overwrite: bool = False,
) -> str:
    """输出路径安全化：**绝不覆盖源文件，也绝不静默覆盖已有文件**。

    * 目标已存在且 ``allow_overwrite=False`` → 自动追加 `` (n)``；
    * 目标命中 ``protected``（通常是源文件列表）→ 同样追加后缀。
    """
    target = str(path)
    protected_keys = {_norm(p) for p in (protected or [])}

    if not allow_overwrite and os.path.exists(target):
        target = make_unique_path(target)
    if _norm(target) in protected_keys:
        target = make_unique_path(target)
    return target


# --------------------------------------------------------------------------
# 表头 / 键值规范化（双引擎共用，保证 pandas 与 openpyxl 结果一致）
# --------------------------------------------------------------------------
def normalize_header(values: Sequence, prefix: str = "列") -> List[str]:
    """把表头行原始值规范成**全局唯一**的列名。

    * ``None`` / 空白 → ``列N``（N 为 1 起始的列序号）；
    * 重名 → 追加 ``_2``、``_3``…，并保证不会与表里已有的其它列名撞车
      （例如 ``["名称_2", "名称", "名称"]`` 会得到 ``名称_3`` 而不是第二个 ``名称_2``）；
    * 去除首尾空格，非字符串值转字符串。
    """
    names: List[str] = []
    used = set()
    counter: Dict[str, int] = {}
    for idx, value in enumerate(values):
        text = "" if value is None else str(value).strip()
        if text == "":
            text = f"{prefix}{idx + 1}"

        candidate = text
        serial = counter.get(text, 1)
        while candidate in used:
            serial += 1
            candidate = f"{text}_{serial}"
        counter[text] = serial
        used.add(candidate)
        names.append(candidate)
    return names


def normalize_key(value, empty_label: str = EMPTY_KEY_LABEL) -> str:
    """把拆分依据列的单元格值规范成键：空值统一归入 ``未分类``，不丢数据。

    * 日期 / 时间类型格式化为可读且**文件名安全**的文本；
    * 整数值的浮点数（``1200.0``）按 ``1200`` 处理，与保真引擎读到的整数保持一致。
    """
    if value is None:
        return empty_label
    if isinstance(value, float):
        if math.isnan(value) or math.isinf(value):
            return empty_label
    if isinstance(value, str):
        text = value.strip()
        return text if text else empty_label
    try:
        if pd.isna(value):
            return empty_label
    except (TypeError, ValueError):
        pass

    if isinstance(value, _dt.datetime):
        if value.hour == value.minute == value.second == 0 and value.microsecond == 0:
            return value.strftime("%Y-%m-%d")
        return value.strftime("%Y-%m-%d %H-%M-%S")
    if isinstance(value, _dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, _dt.time):
        return value.strftime("%H-%M-%S")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    text = str(value).strip()
    return text if text else empty_label


def downcast_integral_floats(df: pd.DataFrame) -> pd.DataFrame:
    """把"因存在空值而被 pandas 提升为 float64 的整数列"还原为可空整数。

    例如 ``[1001, 1002, NaN]`` 会被读成 ``[1001.0, 1002.0, NaN]``，
    写回 Excel 会变成 ``1001.0``。这里统一降级为 ``Int64``，空值仍写空白。
    """
    _INT64_MIN = -(2**63)
    _INT64_MAX = 2**63 - 1
    for col in df.columns:
        series = df[col]
        valid = series.dropna()
        if len(valid) == 0:
            continue
        # dtype=object 会保留文本编号的原始字符串；只有整列确定都是有限整数且未溢出
        # Int64 范围时才允许还原可空整数，绝不能把 "001234" 再次推断成数字。
        all_numeric = all(
            isinstance(value, (int, float))
            and not isinstance(value, bool)
            and math.isfinite(float(value))
            for value in valid
        )
        if series.dtype == "float64" or (series.dtype == "object" and all_numeric):
            if not all_numeric:
                continue
            try:
                if (valid % 1 == 0).all() and all(
                    _INT64_MIN <= float(value) <= _INT64_MAX for value in valid
                ):
                    df[col] = series.astype("Int64")
            except (TypeError, ValueError, OverflowError):
                continue
    return df


# --------------------------------------------------------------------------
# Excel 读取兼容层
# --------------------------------------------------------------------------
def _resolve_sheet(names: Sequence[str], sheet_name) -> str:
    if not names:
        raise ExcelFileError("工作簿中没有任何工作表")
    if sheet_name is None or sheet_name == "":
        return names[0]
    if isinstance(sheet_name, int):
        if 0 <= sheet_name < len(names):
            return names[sheet_name]
        raise ExcelFileError(f"工作表序号超出范围：{sheet_name + 1}（共 {len(names)} 个）")
    if str(sheet_name) in names:
        return str(sheet_name)
    raise ExcelFileError(f"工作表不存在：{sheet_name}（可选：{'、'.join(names)}）")


def _check_not_encrypted(path) -> None:
    from .excel_guard import is_encrypted_ole

    if is_encrypted_ole(path):
        raise ExcelFileError(
            f"{os.path.basename(str(path))} 已加密或受密码保护，请先在 Excel/WPS 中解除密码后再处理"
        )


def _open_xls(path, *, formatting_info=False):
    """用 xlrd 打开旧版 ``.xls``；格式不符或加密时给出中文原因。"""
    import xlrd

    _check_not_encrypted(path)
    try:
        return xlrd.open_workbook(str(path), on_demand=True, formatting_info=formatting_info)
    except Exception as exc:  # xlrd 抛出的异常类型不固定，统一翻译
        if "encrypted" in str(exc).lower():
            raise ExcelFileError(
                f"{os.path.basename(str(path))} 已加密或受密码保护，请先在 Excel/WPS 中解除密码后再处理"
            ) from exc
        raise ExcelFileError(
            f"{os.path.basename(str(path))} 不是有效的 .xls 文件，"
            f"请用 Excel/WPS 重新另存后再试（{type(exc).__name__}: {exc}）"
        ) from exc


@contextlib.contextmanager
def xlsx_input(path):
    """把工作簿交给 openpyxl / pandas 时的"输入源"。

    这两个库都会**按扩展名**拒绝 ``.xls``；而 WPS 等软件常把 xlsx 内容存成 ``.xls``。
    对这类"扩展名与内容不一致"的文件，改用已打开的二进制文件对象，
    绕过扩展名检查、按真实内容解析。
    """
    if effective_kind(path) == "xlsx" and Path(str(path)).suffix.lower() in XLS_EXTS:
        with open(path, "rb") as handle:
            yield handle
    else:
        yield str(path)


def read_sheet_names(path) -> List[str]:
    """只列出带单元格的工作表，图表页不能作为数据表。"""
    with io_guard(path):
        _check_not_encrypted(path)
        if is_xls_file(path):
            with _open_xls(path) as book:
                return list(book.sheet_names())
        with xlsx_input(path) as source, closing(openpyxl.load_workbook(
            source, read_only=True, data_only=True, keep_links=False
        )) as wb:
            return [ws.title for ws in wb.worksheets]


def xls_cell_value(cell, datemode):
    import xlrd

    if cell.ctype in (xlrd.XL_CELL_BLANK, xlrd.XL_CELL_EMPTY):
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        date = xlrd.xldate_as_datetime(cell.value, datemode)
        return date.time() if 0 <= cell.value < 1 else date
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "#VALUE!")
    if cell.ctype == xlrd.XL_CELL_NUMBER and cell.value.is_integer():
        return int(cell.value)
    return cell.value


def iter_table_rows(path, sheet_name, first, last=None, *, formulas=False):
    """按实际行号逐行读取，保留中间空行、布尔、数字、日期和文本的类型。"""
    with io_guard(path):
        if is_xls_file(path):
            with _open_xls(path) as book:
                sheet = book.sheet_by_name(_resolve_sheet(book.sheet_names(), sheet_name))
                for r in range(first - 1, min(last or sheet.nrows, sheet.nrows)):
                    yield tuple(xls_cell_value(c, book.datemode) for c in sheet.row(r))
        else:
            with xlsx_input(path) as source, closing(openpyxl.load_workbook(
                source, read_only=True, data_only=not formulas, keep_links=False
            )) as wb:
                actual = _resolve_sheet([ws.title for ws in wb.worksheets], sheet_name)
                ws = wb[actual]
                ws.reset_dimensions()
                yield from ws.iter_rows(min_row=first, max_row=last, values_only=not formulas)


def read_preview_rows(path, sheet_name, first, last, overrides=None):
    """表头扫描遇到公式时采用缓存或本地结果，与正式执行的列名一致。"""
    if first < 1:
        raise PrismSheetError("表头行号必须大于等于 1")
    _check_not_encrypted(path)
    if overrides is None and not is_xls_file(path):
        cells = list(iter_table_rows(path, sheet_name, first, last, formulas=True))
        if not any(c.data_type == "f" for row in cells for c in row):
            return [[c.value for c in row] for row in cells]
        from .excel_guard import FORMULA_EVALUATE_OR_WARN, inspect_and_resolve_sheet

        overrides = inspect_and_resolve_sheet(
            path, sheet_name, policy=FORMULA_EVALUATE_OR_WARN
        ).overrides
    rows = [list(row) for row in iter_table_rows(path, sheet_name, first, last)]
    for (r, c), value in (overrides or {}).items():
        if first <= r <= last and c >= 1:
            while len(rows) <= r - first:
                rows.append([])
            row = rows[r - first]
            row.extend([None] * (c - len(row)))
            row[c - 1] = value
    return rows


def read_header_row(
    path,
    sheet_name=None,
    header_row: int = 1,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
) -> List:
    rows = read_preview_rows(path, sheet_name, header_row, header_row, overrides)
    return rows[0] if rows else []


def read_dataframe(
    path,
    sheet_name=None,
    header_row: int = 1,
    nrows: Optional[int] = None,
    overrides: Optional[Dict[Tuple[int, int], Any]] = None,
) -> pd.DataFrame:
    """从原始单元格构造 DataFrame，避免解析器将 True/1、False/0 合并。"""
    if header_row < 1:
        raise PrismSheetError("表头行号必须大于等于 1")
    if nrows is not None and nrows < 0:
        raise PrismSheetError("读取行数不能为负数")
    with io_guard(path):
        _check_not_encrypted(path)
        last = header_row + nrows if nrows is not None else None
        fixes = {}
        for (r, c), value in (overrides or {}).items():
            if r >= header_row and c >= 1 and (last is None or r <= last):
                fixes.setdefault(r, {})[c - 1] = value

        rows = []
        width = 0
        for r, values in enumerate(iter_table_rows(path, sheet_name, header_row, last), header_row):
            row = list(values)
            for col, value in fixes.get(r, {}).items():
                row.extend([None] * (col + 1 - len(row)))
                row[col] = value
            while row and row[-1] in (None, ""):
                row.pop()
            width = max(width, len(row))
            if row or r == header_row:
                # 跳过末尾大段仅有格式的空行，遇到实际值时再补齐内部空行。
                rows.extend([()] * (r - header_row - len(rows)))
                rows.append(row)
        if not rows and header_row > 1:
            raise ExcelFileError(f"表头行号 {header_row} 超出了工作表的数据范围，请调小表头行号")
        header = rows.pop(0) if rows else []
        header.extend([None] * (width - len(header)))
        df = pd.DataFrame(rows, dtype=object).reindex(columns=range(width))
        df.columns = normalize_header(header)
        return downcast_integral_floats(df)


@contextlib.contextmanager
def stream_workbook(path, reporter: Reporter):
    """写入调用方的临时目标，异常时也清理 openpyxl 的内部 XML 文件。"""
    wb = openpyxl.Workbook(write_only=True)
    try:
        yield wb
        reporter.check_cancel()
        wb.save(path)
        reporter.check_cancel()
    finally:
        for ws in wb.worksheets:
            if not ws.closed:
                with contextlib.suppress(Exception):
                    ws.close()
            # openpyxl 3.1 的 Workbook.close 不清理中断时的逐表临时文件。
            writer = getattr(ws, "_writer", None)
            if writer is not None and os.path.isfile(writer.out):
                with contextlib.suppress(OSError, ValueError):
                    writer.cleanup()
        wb.close()


def stream_frames(wb, sheet_name, columns, frames, reporter: Reporter):
    """沿统一表头逐行写出，避免 concat、整表复制及驻留所有输出单元格。"""
    from .excel_guard import sanitize_cell_value
    from openpyxl.cell import WriteOnlyCell

    if len(columns) > 16384:
        raise PrismSheetError("输出列数超过 Excel 上限 16384")
    ws = wb.create_sheet(sheet_name)
    cleaned = 0

    def convert(value):
        nonlocal cleaned
        if isinstance(value, (str, float)):
            value, reason = sanitize_cell_value(value)
            if reason:
                cleaned += 1
        if isinstance(value, str):
            if value.startswith(("=", "#")):
                cell = WriteOnlyCell(ws, value=value)
                cell.data_type = "s"
                return cell
            return value
        return None if pd.isna(value) else value

    ws.append([convert(name) for name in columns])
    count = 0
    for df in frames:
        positions = df.columns.get_indexer(columns)
        aligned = list(df.columns) == columns
        for row in df.itertuples(index=False, name=None):
            if count % 512 == 0:
                reporter.check_cancel()
            count += 1
            if count >= 1048576:
                raise PrismSheetError("含表头的输出行数超过 Excel 上限 1048576")
            values = [convert(v) for v in row]
            ws.append(values if aligned else [values[i] if i >= 0 else None for i in positions])
    ws.close()
    if cleaned:
        reporter.warn(f"已自动清理 {cleaned} 处表格非法控制字符、超长文本或无限大数值")
    return count


def _protect_formula_like_strings(ws) -> None:
    """将工作表中以 ``=`` 开头的字符串强制标记为文本，防止被当作公式执行。"""
    if ws is None:
        return
    cells = getattr(ws, "_cells", None)
    if isinstance(cells, dict):
        for cell in cells.values():
            if isinstance(cell.value, str) and cell.value.startswith(("=", "#")):
                cell.data_type = "s"
        return
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith(("=", "#")):
                cell.data_type = "s"


def write_dataframe_to_excel(
    df: pd.DataFrame,
    target_or_writer,
    sheet_name: str,
    reporter: Optional[Reporter] = None,
) -> None:
    """极速模式写出：清洗非法控制字符/超长文本，并保护 ``=`` 开头的纯文本。"""
    from .excel_guard import sanitize_cell_value

    cleaned = df.copy()
    sanitized_count = 0
    for col in cleaned.columns:
        series = cleaned[col]
        if series.dtype == "object":
            new_vals = []
            changed = False
            for val in series:
                cval, reason = sanitize_cell_value(val)
                if reason is not None:
                    sanitized_count += 1
                    changed = True
                new_vals.append(cval)
            if changed:
                cleaned[col] = new_vals

    if sanitized_count and reporter is not None:
        reporter.warn(f"已自动清理 {sanitized_count} 处表格非法控制字符、超长文本或无限大数值")

    if isinstance(target_or_writer, pd.ExcelWriter):
        cleaned.to_excel(target_or_writer, sheet_name=sheet_name, index=False)
        _protect_formula_like_strings(target_or_writer.sheets.get(sheet_name))
        return

    with pd.ExcelWriter(target_or_writer, engine="openpyxl") as writer:
        try:
            cleaned.to_excel(writer, sheet_name=sheet_name, index=False)
            _protect_formula_like_strings(writer.sheets.get(sheet_name))
        except BaseException:
            if not writer.book.sheetnames:
                writer.book.create_sheet("Sheet")
            raise


def load_workbook(path, data_only: bool = True):
    """保真引擎读取：返回 openpyxl Workbook（保留全部样式对象）。

    ``data_only=True`` 表示读取公式的缓存计算结果而非公式本身，
    这样合并/拆分后的文件不会残留跨文件失效的公式引用。
    """
    _check_not_encrypted(path)
    if is_xls_file(path):
        raise ExcelFileError(
            f"{os.path.basename(str(path))}：.xls 暂不支持原样式保留，请先另存为 .xlsx"
        )
    with io_guard(path):
        try:
            with xlsx_input(path) as source:
                return openpyxl.load_workbook(source, data_only=data_only)
        except openpyxl.utils.exceptions.InvalidFileException as exc:
            raise ExcelFileError(f"{os.path.basename(str(path))} 无法打开：{exc}") from exc


def save_workbook(wb, path, *, reporter=None, allow_overwrite=True) -> str:
    """保存 openpyxl 工作簿（原子写出），``PermissionError`` 翻译为占用提示。"""
    target = str(path)
    with atomic_output(target, allow_overwrite=allow_overwrite) as tmp:
        with io_guard(target):
            if reporter:
                reporter.check_cancel()
            wb.save(tmp)
            if reporter:
                reporter.check_cancel()
    return target

# -*- coding: utf-8 -*-
"""core.renamer —— 模块三：批量重命名。

安全设计（对应需求的"强制要求"）：
* :func:`build_plan` 只做**纯计算**，产出"原名 → 新名 → 状态"计划，只读取文件状态；
* 重名冲突（组内撞名、撞上磁盘上不在计划内的文件、撞上不会被改名的文件）
  一律标记 ``conflict``，UI 层据此标红并**阻止执行**，严禁静默覆盖；
* :func:`execute_plan` 采用**两阶段重命名**（先全部改成临时名，再改成目标名），
  因此 ``A→B、B→A`` 这类互换也不会互相覆盖；发生异常时尝试整体回滚，无法安全恢复时报告文件位置。
"""

from __future__ import annotations

import os
import re
import uuid
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

from .common import (
    LOCKED_HINT,
    FileLockedError,
    PrismSheetError,
    Reporter,
    has_illegal_filename_chars,
    is_reserved_filename,
    utf16_length,
)

STATUS_OK = "ok"
STATUS_UNCHANGED = "unchanged"
STATUS_CONFLICT = "conflict"
STATUS_ERROR = "error"

STATUS_TEXT = {
    STATUS_OK: "可执行",
    STATUS_UNCHANGED: "无变化",
    STATUS_CONFLICT: "重名冲突",
    STATUS_ERROR: "规则错误",
}


# --------------------------------------------------------------------------
# 规则与计划
# --------------------------------------------------------------------------
@dataclass
class RenameRules:
    """可组合叠加的重命名规则。

    叠加顺序（从内到外）：
    1. 查找替换（可正则）作用于**主干名**；
    2. 加前缀 / 后缀；
    3. 加递增序号（序号在最外层，因此 ``001_`` 会排在用户前缀之前）。
    """

    prefix: str = ""
    suffix: str = ""
    find_text: str = ""
    replace_text: str = ""
    use_regex: bool = False
    add_sequence: bool = False
    seq_start: int = 1
    seq_digits: int = 3
    seq_position: str = "prefix"   # "prefix" | "suffix"
    seq_separator: str = "_"
    case_mode: str = "keep"        # "keep" | "lower" | "upper"

    def validate(self) -> None:
        if self.case_mode not in ("keep", "lower", "upper"):
            raise PrismSheetError(f"未知的大小写转换模式：{self.case_mode}")
        if self.use_regex and self.find_text:
            # 先编译，再做一次"试替换"：像 \1（并不存在第 1 组）、\g<名字>（无此组名）
            # 这类**替换串**错误只有在真正替换时才会暴露，必须在这里一并拦截
            try:
                re.compile(self.find_text).sub(self.replace_text, "试替换")
            except re.error as exc:
                raise PrismSheetError(f"正则表达式无效：{exc}") from exc
            except Exception as exc:  # noqa: BLE001 — IndexError / RecursionError 等
                raise PrismSheetError(
                    f"正则替换内容无效：{type(exc).__name__}: {exc}"
                ) from exc
        if self.seq_digits < 1 or self.seq_digits > 10:
            raise PrismSheetError("序号补零位数需在 1~10 之间")
        if self.seq_start < 0:
            raise PrismSheetError("序号起始值不能为负数")


def _identity(path: str) -> Tuple[int, int, int, int]:
    stat = os.stat(path, follow_symlinks=False)
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


@dataclass
class RenamePlanItem:
    path: str
    old_name: str
    new_name: str
    status: str = STATUS_OK
    message: str = ""
    identity: Optional[Tuple[int, int, int, int]] = None

    @property
    def directory(self) -> str:
        return os.path.dirname(self.path)

    @property
    def target_path(self) -> str:
        return os.path.join(self.directory, self.new_name)

    @property
    def executable(self) -> bool:
        return self.status == STATUS_OK


@dataclass
class RenameResult:
    renamed: int = 0
    skipped: int = 0
    failed: List[Tuple[str, str]] = field(default_factory=list)
    outputs: List[str] = field(default_factory=list)

    def describe(self) -> str:
        parts = [f"重命名完成：成功 {self.renamed} 个"]
        if self.skipped:
            parts.append(f"跳过 {self.skipped} 个")
        if self.failed:
            parts.append(f"失败 {len(self.failed)} 个")
        return "，".join(parts)


# --------------------------------------------------------------------------
# 规则应用
# --------------------------------------------------------------------------
def apply_rules(stem: str, rules: RenameRules, index: int) -> str:
    """把规则应用到文件主干名（不含扩展名），返回新主干名。"""
    name = stem

    if rules.find_text:
        if rules.use_regex:
            try:
                name = re.sub(rules.find_text, rules.replace_text, name)
            except Exception as exc:  # noqa: BLE001 — re.error / IndexError 等
                raise PrismSheetError(
                    f"正则表达式或替换内容无效：{type(exc).__name__}: {exc}"
                ) from exc
        else:
            name = name.replace(rules.find_text, rules.replace_text)

    if rules.case_mode == "lower":
        name = name.lower()
    elif rules.case_mode == "upper":
        name = name.upper()

    name = f"{rules.prefix}{name}{rules.suffix}"

    if rules.add_sequence:
        number = rules.seq_start + index
        token = f"{number:0{max(1, rules.seq_digits)}d}"
        if rules.seq_position == "suffix":
            name = f"{name}{rules.seq_separator}{token}"
        else:
            name = f"{token}{rules.seq_separator}{name}"

    return name


# --------------------------------------------------------------------------
# 生成预览计划
# --------------------------------------------------------------------------
def _path_key(path: str) -> str:
    """路径的比较键：绝对路径 + 大小写不敏感（与 Windows 文件系统一致）。"""
    return os.path.normcase(os.path.abspath(path))


def _detect_conflicts(items: List[RenamePlanItem]) -> None:
    """在已生成的新旧名称基础上标记冲突项（原地修改 ``status`` / ``message``）。

    判定规则：

    1. **计划内部撞名**：多个文件的目标路径完全相同 → 全部冲突。
       特例：其中一个文件本来就叫这个名字且自身"无变化"，则它保持无变化，
       其它文件标记为"被不会改名的文件占用"。
       比较使用**完整路径**，因此不同文件夹里的同名文件互不冲突。
    2. **撞上磁盘上已存在的文件**：

       * 不在本次列表中 → 冲突（执行会覆盖别人的文件）；
       * 就是自己（仅大小写变化）→ 允许，两阶段重命名可安全处理；
       * 占用者自身也会被改名（互换 / 链式 / 循环）→ 允许，两阶段重命名可安全处理。
    """
    by_target: Dict[str, List[RenamePlanItem]] = {}
    for item in items:
        by_target.setdefault(_path_key(item.target_path), []).append(item)

    for group in by_target.values():
        if len(group) < 2:
            continue
        unchanged = [it for it in group if it.status == STATUS_UNCHANGED]
        movers = [it for it in group if it.status not in (STATUS_UNCHANGED, STATUS_ERROR)]
        if len(unchanged) == 1 and movers:
            for item in movers:
                item.status = STATUS_CONFLICT
                item.message = "目标文件名已被列表中不会改名的文件占用"
            continue
        for item in group:
            if item.status == STATUS_ERROR:
                continue
            item.status = STATUS_CONFLICT
            item.message = f"与本次列表中另外 {len(group) - 1} 个文件重名"

    # ---- 冲突检测 2：撞上磁盘上已存在的文件 ----------------------------
    owner_by_path = {_path_key(it.path): it for it in items}
    for item in items:
        if item.status != STATUS_OK:
            continue
        if not os.path.exists(item.target_path):
            continue

        owner = owner_by_path.get(_path_key(item.target_path))
        if owner is None:
            item.status = STATUS_CONFLICT
            item.message = "目标文件名已存在（不在本次列表中），会覆盖已有文件"
        elif owner is item:
            # 仅大小写变化的改名：Windows 允许，但仍走两阶段重命名
            item.message = "仅大小写变化"
        elif owner.new_name == owner.old_name:
            item.status = STATUS_CONFLICT
            item.message = "目标文件名已被列表中不会改名的文件占用"
        # 其余情况：占用者本身会被改走，两阶段重命名可安全处理


def build_plan(
    files: List[str],
    rules: RenameRules,
    reporter: Optional[Reporter] = None,
) -> List[RenamePlanItem]:
    """生成重命名计划并检测冲突。**只读磁盘，不做任何改名。**"""
    reporter = reporter or Reporter()
    rules.validate()

    items: List[RenamePlanItem] = []

    for index, raw in enumerate(files):
        path = str(raw)
        if not os.path.isfile(path):
            raise PrismSheetError(f"文件不存在：{path}")

        old_name = os.path.basename(path)
        stem, ext = os.path.splitext(old_name)
        new_stem = apply_rules(stem, rules, index)
        new_name = f"{new_stem}{ext}"

        item = RenamePlanItem(path=path, old_name=old_name, new_name=new_name, identity=_identity(path))

        if not new_stem.strip():
            item.status = STATUS_ERROR
            item.message = "新文件名为空，请检查前缀/替换规则"
        elif has_illegal_filename_chars(new_name):
            item.status = STATUS_ERROR
            item.message = '新文件名包含非法字符（\\ / : * ? " < > | 或控制字符）'
        elif new_name.endswith((" ", ".")):
            # Windows 会静默忽略文件名结尾的空格和点。若不拦截，无扩展名文件
            # 可能出现“预览可执行、执行报成功、实际名称没变”的假成功。
            item.status = STATUS_ERROR
            item.message = "新文件名不能以空格或点结尾"
        elif is_reserved_filename(new_stem):
            item.status = STATUS_ERROR
            item.message = f"「{new_stem}」是 Windows 保留名"
        elif utf16_length(new_name) > 255:
            item.status = STATUS_ERROR
            item.message = "新文件名超过 255 字符"
        elif os.name == "nt" and utf16_length(os.path.abspath(item.target_path)) > 259:
            item.status = STATUS_ERROR
            item.message = "目标完整路径超过 Windows 259 字符上限"
        elif new_name == old_name:
            item.status = STATUS_UNCHANGED
            item.message = "新旧文件名一致，无需处理"

        items.append(item)

    _detect_conflicts(items)

    ok = sum(1 for it in items if it.status == STATUS_OK)
    conflict = sum(1 for it in items if it.status == STATUS_CONFLICT)
    unchanged = sum(1 for it in items if it.status == STATUS_UNCHANGED)
    error = sum(1 for it in items if it.status == STATUS_ERROR)
    reporter.info(
        f"预览生成完毕：共 {len(items)} 个文件，可执行 {ok}，无变化 {unchanged}，冲突 {conflict}，错误 {error}"
    )
    if conflict:
        reporter.warn("存在重名冲突项，已阻止执行，请调整规则或移除冲突文件")
    return items


def build_undo_plan(executed_items: List[RenamePlanItem]) -> List[RenamePlanItem]:
    """根据上次成功执行的重命名项构造安全撤销计划（同样经过冲突校验）。"""
    undo_items: List[RenamePlanItem] = []
    for item in executed_items:
        if item.status != STATUS_OK:
            continue
        current_path = item.target_path
        if not os.path.isfile(current_path):
            raise PrismSheetError(f"无法撤销，文件已不存在或被移动：{current_path}")
        if item.identity is None or item.identity != _identity(current_path):
            raise PrismSheetError(f"无法撤销，文件已被替换或修改：{current_path}")
        undo_items.append(
            RenamePlanItem(
                path=current_path,
                old_name=item.new_name,
                new_name=item.old_name,
                status=STATUS_OK,
                message="撤销上次重命名",
                identity=item.identity,
            )
        )
    _detect_conflicts(undo_items)
    return undo_items


# --------------------------------------------------------------------------
# 执行
# --------------------------------------------------------------------------
def execute_plan(
    items: List[RenamePlanItem],
    reporter: Optional[Reporter] = None,
) -> RenameResult:
    """执行计划。任何冲突项存在时**直接拒绝执行**。"""
    reporter = reporter or Reporter()

    conflicts = [it for it in items if it.status == STATUS_CONFLICT]
    if conflicts:
        names = "、".join(it.new_name for it in conflicts[:5])
        more = "…" if len(conflicts) > 5 else ""
        raise PrismSheetError(f"存在 {len(conflicts)} 个重名冲突，已阻止执行：{names}{more}")

    targets = [it for it in items if it.status == STATUS_OK]
    result = RenameResult(skipped=len(items) - len(targets))
    if not targets:
        reporter.warn("没有需要执行的重命名项")
        return result
    errors = [it for it in items if it.status == STATUS_ERROR]
    if errors:
        raise PrismSheetError(f"存在 {len(errors)} 个规则错误，已阻止执行：{errors[0].message}")

    # 执行前再校验一次磁盘状态（预览到执行之间文件可能被其它程序创建/改名）
    source_keys = {os.path.normcase(os.path.abspath(it.path)) for it in targets}
    if len(source_keys) != len(targets):
        raise PrismSheetError("源文件重复，已阻止执行")
    seen: Dict[str, str] = {}
    for item in targets:
        key = os.path.normcase(os.path.abspath(item.target_path))
        if key in seen:
            raise PrismSheetError(f"目标文件名重复，已阻止执行：{item.new_name}")
        seen[key] = item.path
        if os.path.exists(item.target_path) and key not in source_keys:
            # 目标已存在，且不是"本次会被改走"的源文件 → 一旦执行就会覆盖，必须提前拒绝
            raise PrismSheetError(
                f"目标文件「{item.new_name}」已存在（不在本次列表中），为避免覆盖已阻止执行，请重新生成预览"
            )

    # 记录每个文件的"当前路径"，用于失败回滚
    records: List[Dict[str, str]] = []
    total = len(targets)

    try:
        # 阶段 1：全部改成唯一临时名，彻底消除互换/链式改名的相互覆盖
        for index, item in enumerate(targets, start=1):
            reporter.check_cancel()
            if not os.path.isfile(item.path):
                raise PrismSheetError(f"源文件已不存在：{item.path}")
            identity = _identity(item.path)
            if item.identity is not None and item.identity != identity:
                raise PrismSheetError(f"文件已被替换或修改，请重新预览：{item.path}")
            item.identity = identity
            temp = os.path.join(item.directory, f".prismsheet_tmp_{uuid.uuid4().hex}")
            os.rename(item.path, temp)
            records.append({"item": item, "orig": item.path, "temp": temp, "cur": temp})
            reporter.info(f"[{index}/{total}] 暂存 {item.old_name}")
            reporter.step(index, total * 2)

        # 阶段 2：临时名 → 目标名
        for index, rec in enumerate(records, start=1):
            reporter.check_cancel()
            item = rec["item"]
            final = item.target_path
            if _identity(rec["cur"]) != item.identity:
                raise PrismSheetError(f"暂存文件已被替换或修改：{rec['cur']}")
            if os.path.exists(final):
                raise PrismSheetError(f"目标文件已存在，已中止并回滚：{final}")
            os.rename(rec["cur"], final)
            rec["cur"] = final
            result.renamed += 1
            result.outputs.append(final)
            reporter.info(f"[{index}/{len(records)}] {item.old_name} → {item.new_name}")
            reporter.step(total + index, total * 2)

    except PermissionError as exc:
        _rollback(records, reporter)
        raise FileLockedError(f"{LOCKED_HINT}：{exc.filename or ''}") from exc
    except Exception as exc:
        _rollback(records, reporter)
        if isinstance(exc, PrismSheetError):
            raise
        raise PrismSheetError(f"重命名失败并已回滚：{type(exc).__name__}: {exc}") from exc

    return result


def _rollback(records: List[Dict[str, str]], reporter: Reporter) -> None:
    """两阶段回滚：先把落到最终名的文件退回临时名，再把临时名还原为原名。"""
    if not records:
        return

    reporter.warn("发生异常，正在回滚已改名的文件…")

    def matches(rec):
        try:
            return _identity(rec["cur"]) == rec["item"].identity
        except OSError:
            return False

    for rec in reversed(records):
        cur, temp = rec["cur"], rec["temp"]
        if cur != temp and matches(rec) and not os.path.lexists(temp):
            try:
                os.rename(cur, temp)
                rec["cur"] = temp
            except OSError:
                pass

    failures = []
    for rec in reversed(records):
        cur, orig = rec["cur"], rec["orig"]
        if matches(rec) and not os.path.lexists(orig):
            try:
                os.rename(cur, orig)
                continue
            except OSError:
                pass
        detail = f"原路径：{orig}，最后记录位置：{cur}"
        reporter.error(f"回滚失败，请手动检查。{detail}")
        failures.append(detail)
    if failures:
        raise PrismSheetError(f"有 {len(failures)} 个文件未能安全还原，请检查日志。{failures[0]}")

# -*- coding: utf-8 -*-
"""core.formula_engine —— 纯 Python 安全 Excel 公式求值器。

仅用于读取“脚本/ERP 导出但未经 Excel 打开保存（缺少 ``<v>`` 缓存）”的公式实际值。
全程使用词法分析 + 递归下降 AST 求值，**绝不使用 ``eval`` / ``exec``**，
并内置递归深度、步数上限、循环引用检测与外部工作簿拦截。
"""

from __future__ import annotations

import datetime as _dt
import math
from decimal import Decimal, ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, localcontext
import re
from dataclasses import dataclass
from typing import Any, Callable, Dict, Iterable, List, Optional, Set, Tuple

from openpyxl.utils import column_index_from_string

MAX_DEPTH = 64
MAX_STEPS = 25000

EXCEL_ERROR_CODES = (
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#SPILL!",
    "#CALC!",
    "#GETTING_DATA",
)


class FormulaEvalError(Exception):
    """公式无法在本地安全求值（语法错误、不支持函数、外部引用、循环引用等）。"""


@dataclass(frozen=True)
class ExcelErrorValue:
    """表示单元格计算产生的 Excel 错误码（如 ``#DIV/0!``）。"""

    code: str

    def __str__(self) -> str:
        return self.code


@dataclass(frozen=True)
class CellRef:
    sheet: Optional[str]
    row: int
    col: int


@dataclass(frozen=True)
class RangeRef:
    sheet: Optional[str]
    min_row: int
    max_row: int
    min_col: int
    max_col: int


@dataclass(frozen=True)
class _Token:
    kind: str
    value: Any


_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$")
_NUM_RE = re.compile(r"^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?")
_IDENT_RE = re.compile(r"^[A-Za-z_\u4e00-\u9fff][A-Za-z0-9_.\u4e00-\u9fff]*")


def _parse_cell_coord(text: str) -> Optional[Tuple[int, int]]:
    m = _CELL_RE.match(text)
    if not m:
        return None
    col_str, row_str = m.groups()
    try:
        col = column_index_from_string(col_str.upper())
        row = int(row_str)
    except ValueError:
        return None
    if col < 1 or col > 16384 or row < 1 or row > 1048576:
        return None
    return row, col


def _tokenize(formula: str) -> List[_Token]:
    s = formula.strip()
    if s.startswith("="):
        s = s[1:].strip()
    if not s:
        raise FormulaEvalError("公式内容为空")

    tokens: List[_Token] = []
    i = 0
    n = len(s)

    while i < n:
        ch = s[i]
        if ch.isspace():
            i += 1
            continue

        # 字符串字面量 "..."，支持 "" 转义
        if ch == '"':
            i += 1
            buf: List[str] = []
            closed = False
            while i < n:
                if s[i] == '"':
                    if i + 1 < n and s[i + 1] == '"':
                        buf.append('"')
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                buf.append(s[i])
                i += 1
            if not closed:
                raise FormulaEvalError("公式中字符串缺少闭合引号")
            tokens.append(_Token("STRING", "".join(buf)))
            continue

        # 外部工作簿引用 [Book.xlsx]Sheet1!A1 或结构化引用
        if ch == "[":
            raise FormulaEvalError("包含外部工作簿或结构化引用，无法本地求值")

        # 错误字面量 #DIV/0! / #N/A 等
        if ch == "#":
            matched_err = None
            upper_rest = s[i:].upper()
            for code in EXCEL_ERROR_CODES:
                if upper_rest.startswith(code):
                    matched_err = code
                    break
            if matched_err is None:
                raise FormulaEvalError(f"无法识别的错误字面量：{s[i:i+12]}")
            tokens.append(_Token("ERROR", ExcelErrorValue(matched_err)))
            i += len(matched_err)
            continue

        # 带单引号的工作表名 'Sheet Name'!A1
        if ch == "'":
            i += 1
            buf = []
            closed = False
            while i < n:
                if s[i] == "'":
                    if i + 1 < n and s[i + 1] == "'":
                        buf.append("'")
                        i += 2
                        continue
                    closed = True
                    i += 1
                    break
                buf.append(s[i])
                i += 1
            if not closed or i >= n or s[i] != "!":
                raise FormulaEvalError("工作表引用语法错误")
            sheet_name = "".join(buf)
            if "[" in sheet_name or "]" in sheet_name:
                raise FormulaEvalError("包含外部工作簿引用，无法本地求值")
            i += 1  # skip '!'
            tokens.append(_Token("SHEET", sheet_name))
            continue

        # 比较运算符
        if s[i : i + 2] in ("<>", "<=", ">="):
            tokens.append(_Token("OP", s[i : i + 2]))
            i += 2
            continue
        if ch in ("=", "<", ">", "+", "-", "*", "/", "^", "&", "%", "(", ")", ",", ":", "!"):
            kind = ch if ch in ("(", ")", ",", ":", "!") else "OP"
            tokens.append(_Token(kind, ch))
            i += 1
            continue

        # 数字
        num_m = _NUM_RE.match(s[i:])
        if num_m and (ch.isdigit() or ch == "."):
            raw = num_m.group(0)
            val = float(raw) if ("." in raw or "e" in raw.lower()) else int(raw)
            tokens.append(_Token("NUMBER", val))
            i += len(raw)
            continue

        # 单元格引用 $A$1 或标识符/函数名
        if ch == "$" or ch.isalpha() or ch == "_" or ("\u4e00" <= ch <= "\u9fff"):
            # 先尝试带 $ 的单元格引用
            j = i
            while j < n and (s[j].isalnum() or s[j] in ("$", "_", ".") or ("\u4e00" <= s[j] <= "\u9fff")):
                j += 1
            word = s[i:j]
            i = j
            if i < n and s[i] == "!":
                if "[" in word or "]" in word:
                    raise FormulaEvalError("包含外部工作簿引用，无法本地求值")
                tokens.append(_Token("SHEET", word))
                i += 1
                continue
            upper = word.upper()
            if upper == "TRUE" and not (i < n and s[i] == "("):
                tokens.append(_Token("BOOL", True))
            elif upper == "FALSE" and not (i < n and s[i] == "("):
                tokens.append(_Token("BOOL", False))
            else:
                tokens.append(_Token("IDENT", word))
            continue

        raise FormulaEvalError(f"包含不支持的公式字符：{ch!r}")

    return tokens


# --------------------------------------------------------------------------
# AST 节点
# --------------------------------------------------------------------------
@dataclass(frozen=True)
class _Literal:
    value: Any


@dataclass(frozen=True)
class _UnaryOp:
    op: str
    operand: Any


@dataclass(frozen=True)
class _BinaryOp:
    op: str
    left: Any
    right: Any


@dataclass(frozen=True)
class _FuncCall:
    name: str
    args: Tuple[Any, ...]


@dataclass(frozen=True)
class _RefNode:
    ref: Any  # CellRef | RangeRef


class _Parser:
    def __init__(self, tokens: List[_Token]) -> None:
        self.tokens = tokens
        self.pos = 0

    def _peek(self, offset: int = 0) -> Optional[_Token]:
        idx = self.pos + offset
        return self.tokens[idx] if 0 <= idx < len(self.tokens) else None

    def _consume(self, kind: Optional[str] = None) -> _Token:
        tok = self._peek()
        if tok is None:
            raise FormulaEvalError("公式不完整")
        if kind is not None and tok.kind != kind:
            raise FormulaEvalError(f"公式语法错误：期望 {kind}，实际 {tok.value!r}")
        self.pos += 1
        return tok

    def parse(self) -> Any:
        node = self._parse_cmp()
        if self._peek() is not None:
            raise FormulaEvalError(f"公式存在多余内容：{self._peek().value!r}")
        return node

    def _parse_cmp(self) -> Any:
        node = self._parse_concat()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value in ("=", "<>", "<", "<=", ">", ">="):
            self.pos += 1
            right = self._parse_concat()
            node = _BinaryOp(tok.value, node, right)
        return node

    def _parse_concat(self) -> Any:
        node = self._parse_add()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value == "&":
            self.pos += 1
            right = self._parse_add()
            node = _BinaryOp("&", node, right)
        return node

    def _parse_add(self) -> Any:
        node = self._parse_mul()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value in ("+", "-"):
            self.pos += 1
            right = self._parse_mul()
            node = _BinaryOp(tok.value, node, right)
        return node

    def _parse_mul(self) -> Any:
        node = self._parse_pow()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value in ("*", "/"):
            self.pos += 1
            right = self._parse_pow()
            node = _BinaryOp(tok.value, node, right)
        return node

    def _parse_pow(self) -> Any:
        node = self._parse_unary()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value == "^":
            self.pos += 1
            right = self._parse_unary()
            node = _BinaryOp("^", node, right)
        return node

    def _parse_unary(self) -> Any:
        tok = self._peek()
        if tok is not None and tok.kind == "OP" and tok.value in ("+", "-"):
            self.pos += 1
            return _UnaryOp(tok.value, self._parse_unary())
        return self._parse_postfix()

    def _parse_postfix(self) -> Any:
        node = self._parse_primary()
        while (tok := self._peek()) is not None and tok.kind == "OP" and tok.value == "%":
            self.pos += 1
            node = _UnaryOp("%", node)
        return node

    def _parse_primary(self) -> Any:
        tok = self._peek()
        if tok is None:
            raise FormulaEvalError("公式意外结束")

        if tok.kind in ("NUMBER", "STRING", "BOOL", "ERROR"):
            self.pos += 1
            return _Literal(tok.value)

        if tok.kind == "(":
            self.pos += 1
            inner = self._parse_cmp()
            self._consume(")")
            return inner

        sheet_name: Optional[str] = None
        if tok.kind == "SHEET":
            sheet_name = tok.value
            self.pos += 1
            tok = self._peek()
            if tok is None or tok.kind != "IDENT":
                raise FormulaEvalError("工作表名后缺少单元格引用")

        if tok.kind == "IDENT":
            ident = tok.value
            self.pos += 1
            # 函数调用
            if sheet_name is None and self._peek() is not None and self._peek().kind == "(":
                self.pos += 1
                args: List[Any] = []
                if self._peek() is not None and self._peek().kind != ")":
                    while True:
                        if self._peek() is not None and self._peek().kind == ",":
                            args.append(_Literal(None))
                        else:
                            args.append(self._parse_cmp())
                        nxt = self._peek()
                        if nxt is not None and nxt.kind == ",":
                            self.pos += 1
                            if self._peek() is not None and self._peek().kind == ")":
                                args.append(_Literal(None))
                                break
                            continue
                        break
                self._consume(")")
                return _FuncCall(ident, tuple(args))

            # 单元格或区域引用
            coord = _parse_cell_coord(ident)
            if coord is None:
                raise FormulaEvalError(f"无法识别的名称或引用：{ident}")
            if self._peek() is not None and self._peek().kind == ":":
                self.pos += 1
                end_tok = self._peek()
                if end_tok is not None and end_tok.kind == "SHEET":
                    self.pos += 1
                    end_tok = self._peek()
                if end_tok is None or end_tok.kind != "IDENT":
                    raise FormulaEvalError("区域引用缺少结束单元格")
                self.pos += 1
                end_coord = _parse_cell_coord(end_tok.value)
                if end_coord is None:
                    raise FormulaEvalError(f"无效的区域结束单元格：{end_tok.value}")
                r1, c1 = coord
                r2, c2 = end_coord
                return _RefNode(
                    RangeRef(
                        sheet=sheet_name,
                        min_row=min(r1, r2),
                        max_row=max(r1, r2),
                        min_col=min(c1, c2),
                        max_col=max(c1, c2),
                    )
                )
            return _RefNode(CellRef(sheet=sheet_name, row=coord[0], col=coord[1]))

        raise FormulaEvalError(f"意外的公式符号：{tok.value!r}")


# --------------------------------------------------------------------------
# 数值 / 比较 / 条件辅助
# --------------------------------------------------------------------------
def _is_err(val: Any) -> bool:
    return isinstance(val, ExcelErrorValue)


def _to_number(val: Any) -> float:
    if _is_err(val):
        raise _CellErrorSignal(val)
    if val is None or val == "":
        return 0.0
    if isinstance(val, bool):
        return 1.0 if val else 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, _dt.datetime):
        delta = val - _dt.datetime(1899, 12, 30)
        return delta.days + delta.seconds / 86400.0
    if isinstance(val, _dt.date):
        return float((val - _dt.date(1899, 12, 30)).days)
    if isinstance(val, str):
        text = val.strip().replace(",", "")
        if not text:
            return 0.0
        if text.endswith("%"):
            return float(text[:-1]) / 100.0
        return float(text)
    raise ValueError("not a number")


def _to_text(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    if isinstance(val, _dt.datetime):
        return val.strftime("%Y-%m-%d") if (val.hour == val.minute == val.second == 0) else val.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(val, _dt.date):
        return val.strftime("%Y-%m-%d")
    return str(val)


def _to_bool(val: Any) -> bool:
    if _is_err(val):
        raise _CellErrorSignal(val)
    if isinstance(val, bool):
        return val
    if val is None or val == "":
        return False
    if isinstance(val, (int, float)):
        return val != 0
    if isinstance(val, str):
        u = val.strip().upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
    raise ValueError("not a bool")


def _clean_number(num: float) -> Any:
    if math.isnan(num) or math.isinf(num):
        return ExcelErrorValue("#NUM!")
    if abs(num) < 1e308 and float(num).is_integer():
        return int(num)
    return num


def _compare_values(a: Any, b: Any) -> int:
    if a is None:
        a = "" if isinstance(b, str) else 0
    if b is None:
        b = "" if isinstance(a, str) else 0
    if isinstance(a, bool) or isinstance(b, bool):
        if isinstance(a, bool) and isinstance(b, bool):
            return int(a) - int(b)
        return 1 if isinstance(a, bool) else -1
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, (int, float)) and not isinstance(b, bool):
        return -1 if a < b else (1 if a > b else 0)
    if isinstance(a, (_dt.date, _dt.datetime)) and isinstance(b, (_dt.date, _dt.datetime)):
        na, nb = _to_number(a), _to_number(b)
        return -1 if na < nb else (1 if na > nb else 0)
    sa = _to_text(a).casefold()
    sb = _to_text(b).casefold()
    if isinstance(a, (int, float)) and not isinstance(a, bool) and isinstance(b, str):
        return -1  # Excel 约定：数值 < 文本
    if isinstance(a, str) and isinstance(b, (int, float)) and not isinstance(b, bool):
        return 1
    return -1 if sa < sb else (1 if sa > sb else 0)


def _wildcard_to_regex(pattern: str) -> re.Pattern:
    parts: List[str] = ["^"]
    i = 0
    while i < len(pattern):
        ch = pattern[i]
        if ch == "~" and i + 1 < len(pattern):
            parts.append(re.escape(pattern[i + 1]))
            i += 2
        elif ch == "*":
            parts.append(".*")
            i += 1
        elif ch == "?":
            parts.append(".")
            i += 1
        else:
            parts.append(re.escape(ch))
            i += 1
    parts.append("$")
    return re.compile("".join(parts), re.IGNORECASE | re.DOTALL)


def _matches_criteria(value: Any, criteria: Any) -> bool:
    if _is_err(criteria):
        raise _CellErrorSignal(criteria)
    if criteria is None:
        return value is None or value == ""
    if isinstance(criteria, (int, float, bool)):
        if value is None or value == "":
            return False
        if isinstance(criteria, bool):
            return isinstance(value, bool) and value == criteria
        if isinstance(value, bool):
            return False
        try:
            return _to_number(value) == float(criteria)
        except (ValueError, TypeError, _CellErrorSignal):
            return False
    text = str(criteria)
    for op in ("<>", "<=", ">=", "=", "<", ">"):
        if text.startswith(op):
            rhs_raw = text[len(op) :]
            if rhs_raw == "" and op in ("=", "<>"):
                blank = value is None or value == ""
                return blank if op == "=" else not blank
            if op in ("=", "<>") and any(c in rhs_raw for c in "*?~"):
                match = isinstance(value, str) and bool(_wildcard_to_regex(rhs_raw).match(value))
                return match if op == "=" else not match
            try:
                rhs: Any = float(rhs_raw)
            except ValueError:
                rhs = rhs_raw
            else:
                if op in ("=", "<>"):
                    match = _matches_criteria(value, rhs)
                    return match if op == "=" else not match
                if isinstance(value, (str, bool)) or _is_err(value):
                    return False
                if isinstance(value, _dt.date):
                    value = _to_number(value)
            if value is None and op in ("<", "<=", ">", ">="):
                return False
            cmp_res = _compare_values(value, rhs)
            return {
                "=": cmp_res == 0,
                "<>": cmp_res != 0,
                "<": cmp_res < 0,
                "<=": cmp_res <= 0,
                ">": cmp_res > 0,
                ">=": cmp_res >= 0,
            }[op]
    if any(c in text for c in ("*", "?", "~")):
        return isinstance(value, str) and bool(_wildcard_to_regex(text).match(value))
    if value is None:
        return text == ""
    try:
        number = float(text)
    except ValueError:
        pass
    else:
        return _matches_criteria(value, number)
    return _compare_values(value, text) == 0


class _CellErrorSignal(Exception):
    def __init__(self, err: ExcelErrorValue) -> None:
        super().__init__(err.code)
        self.err = err


# --------------------------------------------------------------------------
# 求值器
# --------------------------------------------------------------------------
class WorkbookEvaluator:
    def __init__(self, wb_formulas, wb_values) -> None:
        self.wb_formulas = wb_formulas
        self.wb_values = wb_values
        self.sheet_names = {name.lower(): name for name in wb_formulas.sheetnames}
        self.cache: Dict[Tuple[str, int, int], Any] = {}
        self.visiting: Set[Tuple[str, int, int]] = set()
        self.steps = 0

    def _tick(self) -> None:
        self.steps += 1
        if self.steps > MAX_STEPS:
            raise FormulaEvalError("公式计算步数超过安全上限")

    def evaluate_cell(self, sheet_name: str, row: int, col: int, depth: int = 0) -> Any:
        sheet_name = self.sheet_names.get(sheet_name.lower(), sheet_name)
        if depth > MAX_DEPTH:
            raise FormulaEvalError("公式嵌套深度超过安全上限")
        key = (sheet_name, row, col)
        if key in self.cache:
            return self.cache[key]
        if key in self.visiting:
            raise FormulaEvalError(f"检测到循环引用（{sheet_name}!R{row}C{col}）")

        if sheet_name not in self.wb_formulas.sheetnames:
            return ExcelErrorValue("#REF!")

        f_ws = self.wb_formulas[sheet_name]
        v_ws = self.wb_values[sheet_name] if self.wb_values is not None and sheet_name in self.wb_values.sheetnames else None

        f_cell = f_ws._cells.get((row, col))
        if f_cell is None:
            return None
        raw_formula = f_cell.value
        data_type = getattr(f_cell, "data_type", None)

        # 如果是错误单元格或错误字符串
        if data_type == "e" and isinstance(raw_formula, str):
            err = ExcelErrorValue(raw_formula)
            self.cache[key] = err
            return err

        # 检查是否真的是公式
        formula_text: Optional[str] = None
        if data_type == "f" or (isinstance(raw_formula, str) and raw_formula.startswith("=") and data_type != "s"):
            if isinstance(raw_formula, str):
                formula_text = raw_formula
            else:
                # openpyxl ArrayFormula 等
                text_attr = getattr(raw_formula, "text", None)
                if isinstance(text_attr, str) and text_attr.startswith("="):
                    formula_text = text_attr
                else:
                    raise FormulaEvalError("不支持数组公式或数据表公式")

        if formula_text is None:
            val = raw_formula
            if isinstance(val, str) and val in EXCEL_ERROR_CODES and data_type == "e":
                val = ExcelErrorValue(val)
            self.cache[key] = val
            return val

        # 优先使用已存在的缓存值
        if v_ws is not None:
            cached = v_ws.cell(row=row, column=col).value
            if cached is not None:
                if isinstance(cached, str) and cached in EXCEL_ERROR_CODES and getattr(v_ws.cell(row=row, column=col), "data_type", None) == "e":
                    cached = ExcelErrorValue(cached)
                self.cache[key] = cached
                return cached

        self.visiting.add(key)
        try:
            tokens = _tokenize(formula_text)
            ast = _Parser(tokens).parse()
            result = self._eval_node(ast, sheet_name, depth + 1)
            # 直接引用空单元格、IF 省略返回值时，公式单元格的结果为数字 0。
            if result is None:
                result = 0
            self.cache[key] = result
            return result
        finally:
            self.visiting.discard(key)

    def _expand_range(self, rng: RangeRef, current_sheet: str, depth: int) -> Tuple[int, int, List[List[Any]]]:
        target_sheet = self.sheet_names.get((rng.sheet or current_sheet).lower())
        if target_sheet is None:
            raise _CellErrorSignal(ExcelErrorValue("#REF!"))
        # 显式引用的空白行列也参与 COUNTBLANK、INDEX 和条件区域对齐。
        max_r, max_c = rng.max_row, rng.max_col
        if (max_r - rng.min_row + 1) * (max_c - rng.min_col + 1) > 20000:
            raise FormulaEvalError("公式引用区域过大，超过本地求值限制")
        grid: List[List[Any]] = []
        for r in range(rng.min_row, max_r + 1):
            row_vals: List[Any] = []
            for c in range(rng.min_col, max_c + 1):
                self._tick()
                row_vals.append(self.evaluate_cell(target_sheet, r, c, depth + 1))
            grid.append(row_vals)
        return max_r - rng.min_row + 1, max_c - rng.min_col + 1, grid

    def _iter_arg_values(self, node: Any, current_sheet: str, depth: int) -> List[Any]:
        if isinstance(node, _RefNode) and isinstance(node.ref, RangeRef):
            _, _, grid = self._expand_range(node.ref, current_sheet, depth)
            return [v for row in grid for v in row]
        return [self._eval_node(node, current_sheet, depth)]

    def _eval_node(self, node: Any, current_sheet: str, depth: int) -> Any:
        self._tick()
        if depth > MAX_DEPTH:
            raise FormulaEvalError("公式嵌套深度超过安全上限")

        if isinstance(node, _Literal):
            return node.value

        if isinstance(node, _RefNode):
            ref = node.ref
            if isinstance(ref, CellRef):
                return self.evaluate_cell(ref.sheet or current_sheet, ref.row, ref.col, depth + 1)
            raise FormulaEvalError("区域引用不能直接作为标量使用")

        if isinstance(node, _UnaryOp):
            val = self._eval_node(node.operand, current_sheet, depth + 1)
            if _is_err(val):
                return val
            try:
                num = _to_number(val)
            except (ValueError, TypeError, _CellErrorSignal) as exc:
                return exc.err if isinstance(exc, _CellErrorSignal) else ExcelErrorValue("#VALUE!")
            if node.op == "+":
                return _clean_number(num)
            if node.op == "-":
                return _clean_number(-num)
            if node.op == "%":
                return _clean_number(num / 100.0)

        if isinstance(node, _BinaryOp):
            left = self._eval_node(node.left, current_sheet, depth + 1)
            if _is_err(left):
                return left
            right = self._eval_node(node.right, current_sheet, depth + 1)
            if _is_err(right):
                return right

            op = node.op
            if op == "&":
                return _to_text(left) + _to_text(right)
            if op in ("=", "<>", "<", "<=", ">", ">="):
                cmp_res = _compare_values(left, right)
                return {
                    "=": cmp_res == 0,
                    "<>": cmp_res != 0,
                    "<": cmp_res < 0,
                    "<=": cmp_res <= 0,
                    ">": cmp_res > 0,
                    ">=": cmp_res >= 0,
                }[op]
            try:
                a = _to_number(left)
                b = _to_number(right)
            except _CellErrorSignal as exc:
                return exc.err
            except (ValueError, TypeError):
                return ExcelErrorValue("#VALUE!")

            if op == "+":
                return _clean_number(a + b)
            if op == "-":
                return _clean_number(a - b)
            if op == "*":
                return _clean_number(a * b)
            if op == "/":
                if b == 0:
                    return ExcelErrorValue("#DIV/0!")
                return _clean_number(a / b)
            if op == "^":
                try:
                    return _clean_number(math.pow(a, b))
                except (ValueError, OverflowError):
                    return ExcelErrorValue("#NUM!")

        if isinstance(node, _FuncCall):
            return self._eval_func(node.name, node.args, current_sheet, depth + 1)

        raise FormulaEvalError("未知的公式 AST 节点")

    def _eval_func(self, raw_name: str, args: Tuple[Any, ...], current_sheet: str, depth: int) -> Any:
        name = raw_name.upper()
        if name.startswith("_XLFN."):
            name = name[6:]
        if name in ("TRUE", "FALSE") and not args:
            return name == "TRUE"

        # 惰性/条件类函数优先处理
        if name == "IF":
            if len(args) < 2 or len(args) > 3:
                raise FormulaEvalError("IF 参数个数错误")
            cond = self._eval_node(args[0], current_sheet, depth)
            if _is_err(cond):
                return cond
            try:
                truth = _to_bool(cond)
            except (ValueError, _CellErrorSignal):
                return ExcelErrorValue("#VALUE!")
            if truth:
                return self._eval_node(args[1], current_sheet, depth)
            return self._eval_node(args[2], current_sheet, depth) if len(args) == 3 else False

        if name == "IFS":
            if len(args) < 2 or len(args) % 2 != 0:
                raise FormulaEvalError("IFS 参数个数错误")
            for idx in range(0, len(args), 2):
                cond = self._eval_node(args[idx], current_sheet, depth)
                if _is_err(cond):
                    return cond
                try:
                    if _to_bool(cond):
                        return self._eval_node(args[idx + 1], current_sheet, depth)
                except (ValueError, _CellErrorSignal):
                    return ExcelErrorValue("#VALUE!")
            return ExcelErrorValue("#N/A")

        if name == "IFERROR":
            if len(args) != 2:
                raise FormulaEvalError("IFERROR 需要 2 个参数")
            # IFERROR 只能处理 Excel 错误值，不能掩盖循环引用或求值器能力限制。
            val = self._eval_node(args[0], current_sheet, depth)
            if _is_err(val):
                return self._eval_node(args[1], current_sheet, depth)
            return val

        if name == "IFNA":
            if len(args) != 2:
                raise FormulaEvalError("IFNA 需要 2 个参数")
            val = self._eval_node(args[0], current_sheet, depth)
            if isinstance(val, ExcelErrorValue) and val.code == "#N/A":
                return self._eval_node(args[1], current_sheet, depth)
            return val

        if name == "CHOOSE":
            if len(args) < 2:
                raise FormulaEvalError("CHOOSE 参数不足")
            idx_val = self._eval_node(args[0], current_sheet, depth)
            if _is_err(idx_val):
                return idx_val
            try:
                idx = int(_to_number(idx_val))
            except (ValueError, _CellErrorSignal):
                return ExcelErrorValue("#VALUE!")
            if not 1 <= idx < len(args):
                return ExcelErrorValue("#VALUE!")
            return self._eval_node(args[idx], current_sheet, depth)

        fn = _FUNCTIONS.get(name)
        if fn is None:
            raise FormulaEvalError(f"不支持的函数：{raw_name}")
        try:
            return fn(self, args, current_sheet, depth)
        except _CellErrorSignal as sig:
            return sig.err


# --------------------------------------------------------------------------
# 函数表实现
# --------------------------------------------------------------------------
def _collect_numbers(ev: WorkbookEvaluator, args, sheet: str, depth: int, *, counting=False) -> List[float]:
    nums: List[float] = []
    for arg in args:
        if isinstance(arg, _RefNode):
            for v in ev._iter_arg_values(arg, sheet, depth):
                if _is_err(v) and not counting:
                    raise _CellErrorSignal(v)
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append(float(v))
                elif isinstance(v, (_dt.date, _dt.datetime)):
                    nums.append(_to_number(v))
        else:
            v = ev._eval_node(arg, sheet, depth)
            if counting and _is_err(v):
                continue
            if _is_err(v):
                raise _CellErrorSignal(v)
            if v is None or v == "":
                continue
            try:
                nums.append(_to_number(v))
            except ValueError:
                if not counting:
                    raise _CellErrorSignal(ExcelErrorValue("#VALUE!"))
    return nums


def _fn_sum(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    return _clean_number(sum(_collect_numbers(ev, args, sheet, depth)))


def _fn_average(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    nums = _collect_numbers(ev, args, sheet, depth)
    if not nums:
        return ExcelErrorValue("#DIV/0!")
    return _clean_number(sum(nums) / len(nums))


def _fn_min(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    nums = _collect_numbers(ev, args, sheet, depth)
    return _clean_number(min(nums)) if nums else 0


def _fn_max(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    nums = _collect_numbers(ev, args, sheet, depth)
    return _clean_number(max(nums)) if nums else 0


def _fn_product(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    nums = _collect_numbers(ev, args, sheet, depth)
    if not nums:
        return 0
    prod = 1.0
    for n in nums:
        prod *= n
    return _clean_number(prod)


def _fn_count(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    return len(_collect_numbers(ev, args, sheet, depth, counting=True))


def _fn_counta(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    total = 0
    for arg in args:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if v is not None:
                total += 1
    return total


def _fn_countblank(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    total = 0
    for arg in args:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if v is None or v == "":
                total += 1
    return total


def _fn_countif(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    if len(args) != 2:
        raise FormulaEvalError("COUNTIF 需要 2 个参数")
    vals = ev._iter_arg_values(args[0], sheet, depth)
    crit = ev._eval_node(args[1], sheet, depth)
    return sum(1 for v in vals if _matches_criteria(v, crit))


def _reference_range(node):
    if not isinstance(node, _RefNode):
        raise FormulaEvalError("条件统计需要单元格或区域引用")
    ref = node.ref
    if isinstance(ref, CellRef):
        return RangeRef(ref.sheet, ref.row, ref.row, ref.col, ref.col)
    return ref


def _conditional_numbers(ev, args, sheet, depth):
    if len(args) not in (2, 3):
        raise FormulaEvalError("条件统计参数个数错误")
    area = _reference_range(args[0])
    crit_vals = ev._iter_arg_values(args[0], sheet, depth)
    crit = _eval_scalar(ev, args[1], sheet, depth)
    values = crit_vals
    if len(args) == 3:
        # SUMIF/AVERAGEIF 从第三个参数的左上角按条件区域的形状取数。
        start = _reference_range(args[2])
        aligned = RangeRef(start.sheet, start.min_row, start.min_row + area.max_row - area.min_row,
                           start.min_col, start.min_col + area.max_col - area.min_col)
        if aligned.max_row > 1048576 or aligned.max_col > 16384:
            raise _CellErrorSignal(ExcelErrorValue("#REF!"))
        values = ev._iter_arg_values(_RefNode(aligned), sheet, depth)
    for cv, value in zip(crit_vals, values, strict=True):
        if _matches_criteria(cv, crit):
            if _is_err(value):
                raise _CellErrorSignal(value)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                yield float(value)


def _fn_sumif(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    return _clean_number(sum(_conditional_numbers(ev, args, sheet, depth)))


def _fn_averageif(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    picked = list(_conditional_numbers(ev, args, sheet, depth))
    if not picked:
        return ExcelErrorValue("#DIV/0!")
    return _clean_number(sum(picked) / len(picked))


def _fn_sumifs(ev: WorkbookEvaluator, args, sheet: str, depth: int):
    if len(args) < 3 or len(args) % 2 == 0:
        raise FormulaEvalError("SUMIFS 参数个数错误")
    area = _reference_range(args[0])
    sum_vals = ev._iter_arg_values(args[0], sheet, depth)
    pairs = []
    for idx in range(1, len(args), 2):
        ref = _reference_range(args[idx])
        if (area.max_row - area.min_row != ref.max_row - ref.min_row or
                area.max_col - area.min_col != ref.max_col - ref.min_col):
            return ExcelErrorValue("#VALUE!")
        pairs.append((ev._iter_arg_values(args[idx], sheet, depth),
                      _eval_scalar(ev, args[idx + 1], sheet, depth)))
    total = 0.0
    for row_idx, sv in enumerate(sum_vals):
        if all(_matches_criteria(cvals[row_idx], crit) for cvals, crit in pairs):
            if _is_err(sv):
                return sv
            if isinstance(sv, (int, float)) and not isinstance(sv, bool):
                total += float(sv)
    return _clean_number(total)


def _eval_scalar(ev: WorkbookEvaluator, node, sheet: str, depth: int) -> Any:
    val = ev._eval_node(node, sheet, depth)
    if _is_err(val):
        raise _CellErrorSignal(val)
    return val


def _round_decimal(ev, args, sheet, depth, mode):
    if len(args) != 2:
        raise FormulaEvalError("ROUND 需要 2 个参数")
    num = _to_number(_eval_scalar(ev, args[0], sheet, depth))
    digits = int(_to_number(_eval_scalar(ev, args[1], sheet, depth)))
    # 用十进制表示处理正负中点，避免二进制乘法误差和 Python 偶数舍入。
    value = Decimal(str(num))
    if digits >= -value.as_tuple().exponent:
        return _clean_number(num)
    if not value or (-digits > value.adjusted() + 1 and mode != ROUND_UP):
        return 0
    if -digits > 308:
        return ExcelErrorValue("#NUM!")
    with localcontext() as ctx:
        ctx.prec = max(28, len(value.as_tuple().digits) + 1)
        val = float(value.quantize(Decimal(1).scaleb(-digits), rounding=mode))
    return _clean_number(val)


def _fn_round(ev, args, sheet, depth):
    return _round_decimal(ev, args, sheet, depth, ROUND_HALF_UP)


def _fn_roundup(ev, args, sheet, depth):
    return _round_decimal(ev, args, sheet, depth, ROUND_UP)


def _fn_rounddown(ev, args, sheet, depth):
    return _round_decimal(ev, args, sheet, depth, ROUND_DOWN)


def _fn_int(ev, args, sheet, depth):
    num = _to_number(_eval_scalar(ev, args[0], sheet, depth))
    return int(math.floor(num))


def _fn_abs(ev, args, sheet, depth):
    return _clean_number(abs(_to_number(_eval_scalar(ev, args[0], sheet, depth))))


def _fn_mod(ev, args, sheet, depth):
    a = _to_number(_eval_scalar(ev, args[0], sheet, depth))
    b = _to_number(_eval_scalar(ev, args[1], sheet, depth))
    if b == 0:
        return ExcelErrorValue("#DIV/0!")
    return _clean_number(a % b)


def _fn_power(ev, args, sheet, depth):
    a = _to_number(_eval_scalar(ev, args[0], sheet, depth))
    b = _to_number(_eval_scalar(ev, args[1], sheet, depth))
    try:
        return _clean_number(math.pow(a, b))
    except (ValueError, OverflowError):
        return ExcelErrorValue("#NUM!")


def _fn_sqrt(ev, args, sheet, depth):
    a = _to_number(_eval_scalar(ev, args[0], sheet, depth))
    if a < 0:
        return ExcelErrorValue("#NUM!")
    return _clean_number(math.sqrt(a))


def _fn_and(ev, args, sheet, depth):
    for arg in args:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if _is_err(v):
                raise _CellErrorSignal(v)
            if v is None or v == "":
                continue
            try:
                if not _to_bool(v):
                    return False
            except ValueError:
                continue
    return True


def _fn_or(ev, args, sheet, depth):
    for arg in args:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if _is_err(v):
                raise _CellErrorSignal(v)
            if v is None or v == "":
                continue
            try:
                if _to_bool(v):
                    return True
            except ValueError:
                continue
    return False


def _fn_not(ev, args, sheet, depth):
    return not _to_bool(_eval_scalar(ev, args[0], sheet, depth))


def _fn_isblank(ev, args, sheet, depth):
    v = ev._eval_node(args[0], sheet, depth)
    return v is None


def _fn_isnumber(ev, args, sheet, depth):
    v = ev._eval_node(args[0], sheet, depth)
    return isinstance(v, (int, float, _dt.date, _dt.datetime)) and not isinstance(v, bool)


def _fn_istext(ev, args, sheet, depth):
    v = ev._eval_node(args[0], sheet, depth)
    return isinstance(v, str)


def _fn_iserror(ev, args, sheet, depth):
    v = ev._eval_node(args[0], sheet, depth)
    return _is_err(v)


def _fn_isna(ev, args, sheet, depth):
    v = ev._eval_node(args[0], sheet, depth)
    return isinstance(v, ExcelErrorValue) and v.code == "#N/A"


def _fn_concat(ev, args, sheet, depth):
    parts = []
    for arg in args:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if _is_err(v):
                raise _CellErrorSignal(v)
            parts.append(_to_text(v))
    return "".join(parts)


def _fn_textjoin(ev, args, sheet, depth):
    if len(args) < 3:
        raise FormulaEvalError("TEXTJOIN 参数不足")
    delim = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    ignore_empty = _to_bool(_eval_scalar(ev, args[1], sheet, depth))
    items = []
    for arg in args[2:]:
        for v in ev._iter_arg_values(arg, sheet, depth):
            if _is_err(v):
                raise _CellErrorSignal(v)
            text = _to_text(v)
            if ignore_empty and text == "":
                continue
            items.append(text)
    return delim.join(items)


def _fn_left(ev, args, sheet, depth):
    text = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    count = int(_to_number(_eval_scalar(ev, args[1], sheet, depth))) if len(args) > 1 else 1
    return ExcelErrorValue("#VALUE!") if count < 0 else text[:count]


def _fn_right(ev, args, sheet, depth):
    text = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    count = int(_to_number(_eval_scalar(ev, args[1], sheet, depth))) if len(args) > 1 else 1
    if count < 0:
        return ExcelErrorValue("#VALUE!")
    return text[-count:] if count else ""


def _fn_mid(ev, args, sheet, depth):
    text = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    start = int(_to_number(_eval_scalar(ev, args[1], sheet, depth)))
    count = int(_to_number(_eval_scalar(ev, args[2], sheet, depth)))
    if start < 1 or count < 0:
        return ExcelErrorValue("#VALUE!")
    return text[start - 1 : start - 1 + count]


def _fn_len(ev, args, sheet, depth):
    return len(_to_text(_eval_scalar(ev, args[0], sheet, depth)))


def _fn_trim(ev, args, sheet, depth):
    return " ".join(_to_text(_eval_scalar(ev, args[0], sheet, depth)).split())


def _fn_upper(ev, args, sheet, depth):
    return _to_text(_eval_scalar(ev, args[0], sheet, depth)).upper()


def _fn_lower(ev, args, sheet, depth):
    return _to_text(_eval_scalar(ev, args[0], sheet, depth)).lower()


def _fn_proper(ev, args, sheet, depth):
    return _to_text(_eval_scalar(ev, args[0], sheet, depth)).title()


def _fn_substitute(ev, args, sheet, depth):
    text = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    old = _to_text(_eval_scalar(ev, args[1], sheet, depth))
    new = _to_text(_eval_scalar(ev, args[2], sheet, depth))
    if not old:
        return text
    if len(args) >= 4:
        inst = int(_to_number(_eval_scalar(ev, args[3], sheet, depth)))
        if inst < 1:
            return ExcelErrorValue("#VALUE!")
        idx = -1
        start = 0
        for _ in range(inst):
            idx = text.find(old, start)
            if idx == -1:
                return text
            start = idx + len(old)
        return text[:idx] + new + text[idx + len(old) :]
    return text.replace(old, new)


def _fn_replace(ev, args, sheet, depth):
    text = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    start = int(_to_number(_eval_scalar(ev, args[1], sheet, depth)))
    count = int(_to_number(_eval_scalar(ev, args[2], sheet, depth)))
    new = _to_text(_eval_scalar(ev, args[3], sheet, depth))
    if start < 1 or count < 0:
        return ExcelErrorValue("#VALUE!")
    return text[: start - 1] + new + text[start - 1 + count :]


def _fn_find(ev, args, sheet, depth):
    needle = _to_text(_eval_scalar(ev, args[0], sheet, depth))
    hay = _to_text(_eval_scalar(ev, args[1], sheet, depth))
    start = int(_to_number(_eval_scalar(ev, args[2], sheet, depth))) if len(args) > 2 else 1
    if start < 1:
        return ExcelErrorValue("#VALUE!")
    pos = hay.find(needle, start - 1)
    return pos + 1 if pos != -1 else ExcelErrorValue("#VALUE!")


def _fn_search(ev, args, sheet, depth):
    needle = _to_text(_eval_scalar(ev, args[0], sheet, depth)).casefold()
    hay = _to_text(_eval_scalar(ev, args[1], sheet, depth)).casefold()
    start = int(_to_number(_eval_scalar(ev, args[2], sheet, depth))) if len(args) > 2 else 1
    if start < 1:
        return ExcelErrorValue("#VALUE!")
    pos = hay.find(needle, start - 1)
    return pos + 1 if pos != -1 else ExcelErrorValue("#VALUE!")


def _fn_value(ev, args, sheet, depth):
    v = _eval_scalar(ev, args[0], sheet, depth)
    try:
        return _clean_number(_to_number(v))
    except ValueError:
        return ExcelErrorValue("#VALUE!")


def _fn_text(ev, args, sheet, depth):
    val = _eval_scalar(ev, args[0], sheet, depth)
    fmt = _to_text(_eval_scalar(ev, args[1], sheet, depth)).strip()
    if isinstance(val, (_dt.date, _dt.datetime)):
        py_fmt = fmt.replace("yyyy", "%Y").replace("yy", "%y").replace("mm", "%m").replace("dd", "%d")
        return val.strftime(py_fmt)
    try:
        num = _to_number(val)
    except ValueError:
        return _to_text(val)
    match = re.fullmatch(r"(#,##)?(0+)(?:[.](0+))?(%?)", fmt)
    if match:
        grouping, zeros, frac, percent = match.groups()
        places = len(frac or "")
        value = Decimal(str(num)) * (100 if percent else 1)
        with localcontext() as ctx:
            ctx.prec = max(28, value.adjusted() + places + 2)
            rounded = value.quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
        whole, dot, fraction = format(abs(rounded), "f").partition(".")
        whole = whole.zfill(len(zeros))
        if grouping:
            whole = f"{int(whole):,}"
        return ("-" if rounded < 0 else "") + whole + dot + fraction + percent
    return _to_text(val)


def _fn_vlookup(ev, args, sheet, depth):
    if len(args) not in (3, 4):
        raise FormulaEvalError("VLOOKUP 参数个数错误")
    key = _eval_scalar(ev, args[0], sheet, depth)
    table_arg = args[1]
    if not (isinstance(table_arg, _RefNode) and isinstance(table_arg.ref, RangeRef)):
        raise FormulaEvalError("VLOOKUP 第二个参数必须为区域引用")
    col_idx = int(_to_number(_eval_scalar(ev, args[2], sheet, depth)))
    approx = _to_bool(_eval_scalar(ev, args[3], sheet, depth)) if len(args) == 4 else True
    rows, cols, grid = ev._expand_range(table_arg.ref, sheet, depth)
    if col_idx < 1:
        return ExcelErrorValue("#VALUE!")
    if col_idx > cols:
        return ExcelErrorValue("#REF!")
    if not approx:
        for row in grid:
            if _compare_values(row[0], key) == 0:
                return row[col_idx - 1]
        return ExcelErrorValue("#N/A")
    best_row = None
    for row in grid:
        if row[0] is None:
            continue
        cmp_res = _compare_values(row[0], key)
        if cmp_res <= 0:
            best_row = row
        else:
            break
    return best_row[col_idx - 1] if best_row is not None else ExcelErrorValue("#N/A")


def _fn_hlookup(ev, args, sheet, depth):
    if len(args) not in (3, 4):
        raise FormulaEvalError("HLOOKUP 参数个数错误")
    key = _eval_scalar(ev, args[0], sheet, depth)
    table_arg = args[1]
    if not (isinstance(table_arg, _RefNode) and isinstance(table_arg.ref, RangeRef)):
        raise FormulaEvalError("HLOOKUP 第二个参数必须为区域引用")
    row_idx = int(_to_number(_eval_scalar(ev, args[2], sheet, depth)))
    approx = _to_bool(_eval_scalar(ev, args[3], sheet, depth)) if len(args) == 4 else True
    rows, cols, grid = ev._expand_range(table_arg.ref, sheet, depth)
    if row_idx < 1:
        return ExcelErrorValue("#VALUE!")
    if row_idx > rows:
        return ExcelErrorValue("#REF!")
    if not approx:
        for c in range(cols):
            if _compare_values(grid[0][c], key) == 0:
                return grid[row_idx - 1][c]
        return ExcelErrorValue("#N/A")
    best_c = None
    for c in range(cols):
        if grid[0][c] is None:
            continue
        if _compare_values(grid[0][c], key) <= 0:
            best_c = c
        else:
            break
    return grid[row_idx - 1][best_c] if best_c is not None else ExcelErrorValue("#N/A")


def _fn_index(ev, args, sheet, depth):
    if len(args) not in (2, 3):
        raise FormulaEvalError("INDEX 参数个数错误")
    arr_arg = args[0]
    if not (isinstance(arr_arg, _RefNode) and isinstance(arr_arg.ref, RangeRef)):
        raise FormulaEvalError("INDEX 第一个参数必须为区域引用")
    row_num = int(_to_number(_eval_scalar(ev, args[1], sheet, depth)))
    col_num = int(_to_number(_eval_scalar(ev, args[2], sheet, depth))) if len(args) == 3 else 1
    rows, cols, grid = ev._expand_range(arr_arg.ref, sheet, depth)
    if rows == 1 and len(args) == 2:
        col_num = row_num
        row_num = 1
    if not (1 <= row_num <= rows and 1 <= col_num <= cols):
        return ExcelErrorValue("#REF!")
    return grid[row_num - 1][col_num - 1]


def _fn_match(ev, args, sheet, depth):
    if len(args) not in (2, 3):
        raise FormulaEvalError("MATCH 参数个数错误")
    key = _eval_scalar(ev, args[0], sheet, depth)
    vals = ev._iter_arg_values(args[1], sheet, depth)
    match_type = int(_to_number(_eval_scalar(ev, args[2], sheet, depth))) if len(args) == 3 else 1
    if match_type == 0:
        for idx, v in enumerate(vals, start=1):
            if isinstance(key, str) and any(ch in key for ch in ("*", "?", "~")):
                if v is not None and _wildcard_to_regex(key).match(_to_text(v)):
                    return idx
            elif _compare_values(v, key) == 0:
                return idx
        return ExcelErrorValue("#N/A")
    best = None
    for idx, v in enumerate(vals, start=1):
        if v is None:
            continue
        cmp_res = _compare_values(v, key)
        if match_type > 0 and cmp_res <= 0:
            best = idx
        elif match_type < 0 and cmp_res >= 0:
            best = idx
    return best if best is not None else ExcelErrorValue("#N/A")


def _fn_date(ev, args, sheet, depth):
    y = int(_to_number(_eval_scalar(ev, args[0], sheet, depth)))
    m = int(_to_number(_eval_scalar(ev, args[1], sheet, depth)))
    d = int(_to_number(_eval_scalar(ev, args[2], sheet, depth)))
    if y < 1900:
        y += 1900
    try:
        base = _dt.datetime(y, 1, 1)
        # 月/日溢出按 Excel 语义顺延
        month_total = (m - 1)
        year_add, month_rem = divmod(month_total, 12)
        target_first = _dt.datetime(y + year_add, month_rem + 1, 1)
        return target_first + _dt.timedelta(days=d - 1)
    except ValueError:
        return ExcelErrorValue("#NUM!")


def _as_date(val: Any) -> _dt.datetime:
    if isinstance(val, _dt.datetime):
        return val
    if isinstance(val, _dt.date):
        return _dt.datetime(val.year, val.month, val.day)
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(val))
    if isinstance(val, str):
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return _dt.datetime.strptime(val.strip(), fmt)
            except ValueError:
                continue
    raise _CellErrorSignal(ExcelErrorValue("#VALUE!"))


def _fn_year(ev, args, sheet, depth):
    return _as_date(_eval_scalar(ev, args[0], sheet, depth)).year


def _fn_month(ev, args, sheet, depth):
    return _as_date(_eval_scalar(ev, args[0], sheet, depth)).month


def _fn_day(ev, args, sheet, depth):
    return _as_date(_eval_scalar(ev, args[0], sheet, depth)).day


def _fn_today(ev, args, sheet, depth):
    today = _dt.date.today()
    return _dt.datetime(today.year, today.month, today.day)


def _fn_now(ev, args, sheet, depth):
    return _dt.datetime.now().replace(microsecond=0)


def _fn_datedif(ev, args, sheet, depth):
    if len(args) != 3:
        raise FormulaEvalError("DATEDIF 需要 3 个参数")
    d1 = _as_date(_eval_scalar(ev, args[0], sheet, depth))
    d2 = _as_date(_eval_scalar(ev, args[1], sheet, depth))
    if d1 > d2:
        return ExcelErrorValue("#NUM!")
    unit = _to_text(_eval_scalar(ev, args[2], sheet, depth)).upper()
    if unit == "D":
        return (d2 - d1).days
    if unit == "M":
        months = (d2.year - d1.year) * 12 + (d2.month - d1.month)
        if d2.day < d1.day:
            months -= 1
        return months
    if unit == "Y":
        years = d2.year - d1.year
        if (d2.month, d2.day) < (d1.month, d1.day):
            years -= 1
        return years
    return ExcelErrorValue("#NUM!")


_FUNCTIONS: Dict[str, Callable] = {
    "SUM": _fn_sum,
    "AVERAGE": _fn_average,
    "MIN": _fn_min,
    "MAX": _fn_max,
    "PRODUCT": _fn_product,
    "COUNT": _fn_count,
    "COUNTA": _fn_counta,
    "COUNTBLANK": _fn_countblank,
    "COUNTIF": _fn_countif,
    "SUMIF": _fn_sumif,
    "AVERAGEIF": _fn_averageif,
    "SUMIFS": _fn_sumifs,
    "ROUND": _fn_round,
    "ROUNDUP": _fn_roundup,
    "ROUNDDOWN": _fn_rounddown,
    "INT": _fn_int,
    "ABS": _fn_abs,
    "MOD": _fn_mod,
    "POWER": _fn_power,
    "SQRT": _fn_sqrt,
    "AND": _fn_and,
    "OR": _fn_or,
    "NOT": _fn_not,
    "ISBLANK": _fn_isblank,
    "ISNUMBER": _fn_isnumber,
    "ISTEXT": _fn_istext,
    "ISERROR": _fn_iserror,
    "ISNA": _fn_isna,
    "CONCAT": _fn_concat,
    "CONCATENATE": _fn_concat,
    "TEXTJOIN": _fn_textjoin,
    "LEFT": _fn_left,
    "RIGHT": _fn_right,
    "MID": _fn_mid,
    "LEN": _fn_len,
    "TRIM": _fn_trim,
    "UPPER": _fn_upper,
    "LOWER": _fn_lower,
    "PROPER": _fn_proper,
    "SUBSTITUTE": _fn_substitute,
    "REPLACE": _fn_replace,
    "FIND": _fn_find,
    "SEARCH": _fn_search,
    "VALUE": _fn_value,
    "TEXT": _fn_text,
    "VLOOKUP": _fn_vlookup,
    "HLOOKUP": _fn_hlookup,
    "INDEX": _fn_index,
    "MATCH": _fn_match,
    "DATE": _fn_date,
    "YEAR": _fn_year,
    "MONTH": _fn_month,
    "DAY": _fn_day,
    "TODAY": _fn_today,
    "NOW": _fn_now,
    "DATEDIF": _fn_datedif,
}


def evaluate_workbook_formulas(
    wb_formulas,
    wb_values,
    sheet_name: str,
    target_coords: Iterable[Tuple[int, int]],
) -> Tuple[Dict[Tuple[int, int], Any], List[Tuple[str, str, str]]]:
    """对目标 Sheet 中指定的公式单元格求值。

    :return: ``(resolved_by_rc, unresolved_items)``，其中 ``unresolved_items`` 元素为
        ``(coord_str, formula_str, reason)``。
    """
    from openpyxl.utils import get_column_letter

    evaluator = WorkbookEvaluator(wb_formulas, wb_values)
    resolved: Dict[Tuple[int, int], Any] = {}
    unresolved: List[Tuple[str, str, str]] = []
    f_ws = wb_formulas[sheet_name]

    for row, col in target_coords:
        coord = f"{get_column_letter(col)}{row}"
        raw = f_ws.cell(row=row, column=col).value
        formula_str = raw if isinstance(raw, str) else str(getattr(raw, "text", raw) or "")
        try:
            evaluator.steps = 0  # 每条公式独立限额，互相引用时仍共用本次预算
            value = evaluator.evaluate_cell(sheet_name, row, col)
            resolved[(row, col)] = value
        except FormulaEvalError as exc:
            unresolved.append((coord, formula_str, str(exc)))
        except Exception as exc:  # noqa: BLE001
            unresolved.append((coord, formula_str, f"{type(exc).__name__}: {exc}"))

    return resolved, unresolved

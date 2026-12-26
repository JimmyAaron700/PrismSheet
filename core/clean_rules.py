"""数据整理的列级规则。所有识别和转换均与界面无关。"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
import re

SPACES = {"trim": "删除首尾空格", "all": "删除全部空格", "fold": "合并连续空格", "keep": "保留空格"}
LINES = {"keep": "保留换行", "remove": "删除换行", "space": "换行转空格"}
TYPES = {"auto": "自动识别", "keep": "不转换", "number": "转为数字", "date": "统一日期"}
DATES = ("yyyy-mm-dd", "yyyy/m/d", "yyyy/mm/dd", "yyyy年m月d日", "yyyy.mm.dd", "yyyy-mm-dd hh:mm:ss")
NUMBERS = {"#,##0.00": "千分位 · 两位小数", "0.00": "两位小数", "0": "整数", "General": "常规"}
_SPACE = re.compile(r"[^\S\r\n\t]+")
_TRIM = " \u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u202f\u205f\u3000"
_BREAK = re.compile(r"\r\n?|\n")
_INVISIBLE = re.compile("[\t\u200b\ufeff]")
_NUM = re.compile(r"([+-]?)(?:[¥￥])?([0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(\.[0-9]+)?")
_DATE = re.compile(
    r"([0-9]{4})(?:([-./])([0-9]{1,2})\2([0-9]{1,2})|年([0-9]{1,2})月([0-9]{1,2})日|([0-9]{2})([0-9]{2}))"
    r"(?:[ T]([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?)?"
)
_ID = re.compile(r"编号|编码|代码|证件|身份证|账号|帐号|卡号|单号|序号|电话|手机|邮编|工号|号码|名称|地址|备注|型号|姓名|条码|(?:^|[_ ])(?:id|code|phone|zip|name)$", re.I)
_SUM = re.compile(r"金额|单价|总价|预算|发包价|审定价|收入|支出|费用|余额|数量|容量|面积|合计|成本|税额|款项|价格|amount|price|cost", re.I)
_DAY = re.compile(r"日期|时间|年月日|date|time|日$", re.I)


@dataclass(frozen=True)
class Rule:
    space: str = "trim"
    line: str = "keep"
    invisible: bool = True
    kind: str = "auto"


@dataclass(frozen=True)
class Settings:
    default: Rule = Rule()
    rows: bool = True
    columns: bool = False
    number_format: str = "#,##0.00"
    date_format: str = "yyyy-mm-dd"
    numbers: bool = True
    dates: bool = True


def clean_text(text: str, rule: Rule) -> str:
    if rule.invisible:
        text = _INVISIBLE.sub("", text)
    if rule.space == "all":
        text = _SPACE.sub("", text)
    elif rule.space == "fold":
        text = _SPACE.sub(" ", text)
    elif rule.space == "trim":
        text = text.strip(_TRIM)
    if rule.line != "keep":
        text = _BREAK.sub(" " if rule.line == "space" else "", text)
    return text


def blank(value):
    return value is None or (isinstance(value, str) and not _INVISIBLE.sub("", value).strip())


def parse_number(text):
    text = text.strip()
    negative = (text.startswith("(") and text.endswith(")")) or (
        text.startswith("（") and text.endswith("）"))
    if negative:
        text = text[1:-1].strip()
    match = _NUM.fullmatch(text)
    if not match:
        return None
    sign, whole, fraction = match.groups()
    digits = whole.replace(",", "")
    # 即使手选数字列也不丢前导零或 Excel 不能准确表示的有效位。
    if (negative and sign) or (len(digits) > 1 and digits.startswith("0")):
        return None
    significant = (digits + (fraction or "")[1:]).strip("0")
    if len(digits) > 15 or len(significant) > 15:
        return None
    value = Decimal(("-" if negative else sign) + digits + (fraction or ""))
    if value.adjusted() < -307:
        return None
    return int(value) if value == value.to_integral_value() else float(value)


def parse_date(text):
    text = text.strip()
    m = _DATE.fullmatch(text)
    if not m or int(m[1]) < 1900:
        return None
    try:
        return datetime(int(m[1]), int(m[3] or m[5] or m[7]), int(m[4] or m[6] or m[8]),
                        int(m[9] or 0), int(m[10] or 0), int(m[11] or 0))
    except ValueError:
        return None


@dataclass
class Profile:
    name: str
    count: int = 0
    dates: int = 0
    numbers: int = 0
    has_amount: bool = False
    sample: object = None
    whitespace: int = 0
    breaks: int = 0
    sample_rank: int = -1

    def add(self, v):
        if isinstance(v, str):
            if _BREAK.search(v):
                self.breaks += 1
            if _INVISIBLE.search(v) or _SPACE.search(v):
                self.whitespace += 1
        if blank(v):
            return
        self.count += 1
        rank = 0
        if isinstance(v, str):
            rank = 1 + int(bool(_SPACE.search(v))) + 2 * int(clean_text(v, Rule()) != v) + 4 * int(bool(_BREAK.search(v)))
        if rank > self.sample_rank:
            self.sample, self.sample_rank = v, rank
        if isinstance(v, date):
            self.dates += 1
        elif type(v) in (int, float):
            if _DAY.search(self.name) and parse_date(str(v)):
                self.dates += 1
            else:
                self.numbers += 1
        elif isinstance(v, str):
            text = clean_text(v, Rule()).strip()
            if parse_date(text) and (not text.isdigit() or _DAY.search(self.name)):
                self.dates += 1
            elif parse_number(text) is not None:
                self.numbers += 1
                self.has_amount |= any(c in text for c in ",.￥¥")

    def recommend(self):
        if not self.count or _ID.search(self.name):
            return "keep"
        if _DAY.search(self.name) or self.dates == self.count:
            return "date"
        if _SUM.search(self.name) or (self.numbers == self.count and self.has_amount):
            return "number"
        return "keep"


def effective_type(profile, rule, settings):
    kind = profile.recommend() if rule.kind == "auto" else rule.kind
    if (kind == "number" and not settings.numbers) or (kind == "date" and not settings.dates):
        return "keep"
    return kind


def convert(value, rule, kind, settings):
    """返回新值、Excel 数字格式、是否无法确认。异常值不做部分清理。"""
    text = clean_text(value, rule) if isinstance(value, str) else value
    if kind == "keep" or blank(text):
        return text, None, False
    if kind == "number":
        number = text if type(text) in (float, int) else None
        if isinstance(text, str):
            number = parse_number(text)
        if number is not None:
            return number, settings.number_format, False
    elif kind == "date":
        # 删除全部空格时，日期与时分秒之间的分隔空格仍有含义。
        day = value if isinstance(value, date) else parse_date(str(value)) or parse_date(str(text))
        if day is not None:
            fmt = settings.date_format
            if isinstance(day, datetime) and day.time() != datetime.min.time() and "hh" not in fmt:
                fmt += " hh:mm:ss"
            return day, fmt, False
    return value, None, True

# -*- coding: utf-8 -*-
"""Excelの表示形式に従った、数値と日時の文字列化。

仕様書参照: spec_appendix.md §C.8

対応していない表示形式では None を返し、呼び出し側が値をそのまま出力する。
"""

import datetime
import re
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from functools import lru_cache
from typing import Any, List, NamedTuple, Optional, Tuple

from openpyxl.utils.datetime import WINDOWS_EPOCH, from_excel


class DisplayText(NamedTuple):
    text: str
    is_exact: bool  # 丸めなどで元の値の一部が失われていないか


class _Token(NamedTuple):
    kind: str  # literal / digit / date / elapsed / point / comma / percent / exponent / slash / text / general
    text: str


class _Section(NamedTuple):
    tokens: Tuple[_Token, ...]
    condition: Optional[Tuple[str, Decimal]]
    is_japanese: bool
    has_first_year: bool  # 1年を「元年」と書くか
    is_supported: bool


# 日本語環境のExcelが、定義を書かずに番号だけで使う日付の形式
_WAREKI_SHORT, _WAREKI_LONG = '[$-411]ge"."m"."d', '[$-411]ggge"年"m"月"d"日"'
_MONTH_DAY, _YEAR_MONTH = 'm"月"d"日"', 'yyyy"年"m"月"'
JAPANESE_BUILTIN_FORMATS = {
    27: _WAREKI_SHORT, 28: _WAREKI_LONG, 29: _WAREKI_LONG, 30: "m/d/yy", 31: 'yyyy"年"m"月"d"日"',
    32: 'h"時"mm"分"', 33: 'h"時"mm"分"ss"秒"', 34: _YEAR_MONTH, 35: _MONTH_DAY, 36: _WAREKI_SHORT,
    50: _WAREKI_SHORT, 51: _WAREKI_LONG, 52: _YEAR_MONTH, 53: _MONTH_DAY, 54: _WAREKI_LONG,
    55: _YEAR_MONTH, 56: _MONTH_DAY, 57: _WAREKI_SHORT, 58: _WAREKI_LONG,
}
# 環境の設定で表示が変わる形式。日本語環境での表示に置き換える
_JAPANESE_DISPLAY = {
    "mm-dd-yy": "yyyy/m/d", "m/d/yy h:mm": "yyyy/m/d h:mm",
    # 桁区切りの形式。負の数は、かっこではなく - を付けて表示する
    "#,##0_);(#,##0)": "#,##0;-#,##0", "#,##0_);[Red](#,##0)": "#,##0;[Red]-#,##0",
    "#,##0.00_);(#,##0.00)": "#,##0.00;-#,##0.00", "#,##0.00_);[Red](#,##0.00)": "#,##0.00;[Red]-#,##0.00",
    '"$"#,##0_);("$"#,##0)': '"¥"#,##0;"¥"-#,##0', '"$"#,##0_);[Red]("$"#,##0)': '"¥"#,##0;[Red]"¥"-#,##0',
    '"$"#,##0.00_);("$"#,##0.00)': '"¥"#,##0.00;"¥"-#,##0.00',
    '"$"#,##0.00_);[Red]("$"#,##0.00)': '"¥"#,##0.00;[Red]"¥"-#,##0.00',
    r'_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)': '#,##0;-#,##0;"-";@',
    r'_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)': '#,##0.00;-#,##0.00;"-"??;@',
}
_SYSTEM_LONG_DATE, _SYSTEM_TIME = 'yyyy"年"m"月"d"日"', "h:mm:ss"

_ERAS = [
    (datetime.datetime(2019, 5, 1), "令和", "R"), (datetime.datetime(1989, 1, 8), "平成", "H"),
    (datetime.datetime(1926, 12, 25), "昭和", "S"), (datetime.datetime(1912, 7, 30), "大正", "T"),
    (datetime.datetime(1868, 1, 25), "明治", "M"),
]
_WEEKDAYS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
_MONTHS = ("January", "February", "March", "April", "May", "June", "July", "August", "September",
           "October", "November", "December")
_COLORS = re.compile(r"(black|blue|cyan|green|magenta|red|white|yellow|color ?\d+|黒|青|水|緑|紫|赤|白|黄|色 ?\d+)", re.I)
_CONDITION = re.compile(r"(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)")
_MAX_SERIAL = 2958466  # 9999年12月31日の翌日
_ZERO_DAY = datetime.datetime(1899, 12, 30)


@lru_cache(maxsize=1024)
def _parse(code: str) -> Tuple[_Section, ...]:
    return tuple(_parse_section(part) for part in _split_sections(code))


def _split_sections(code: str) -> List[str]:
    parts: List[List[str]] = [[]]
    for piece in re.findall(r'"[^"]*"?|\\.|[_*].|\[[^\]]*\]|.', code, re.S):
        if piece == ";":
            parts.append([])
        else:
            parts[-1].append(piece)
    return ["".join(part) for part in parts]


def _parse_section(code: str) -> _Section:
    tokens: List[_Token] = []
    condition, japanese, first_year, supported = None, False, False, True
    position = 0

    def add(kind, text):
        tokens.append(_Token(kind, text))

    while position < len(code):
        rest = code[position:]
        char = rest[0]
        length = 1
        if char == '"':
            end = rest.find('"', 1)
            length = len(rest) if end < 0 else end + 1
            add("literal", rest[1:end if end > 0 else None])
        elif char == "\\":
            add("literal", rest[1:2])
            length = 2
        elif char in "_*":
            length = 2  # 幅の調整と繰り返し。文字としては意味を持たない
        elif char == "[":
            end = rest.find("]")
            length = len(rest) if end < 0 else end + 1
            inner = rest[1:length - 1]
            found = _CONDITION.fullmatch(inner)
            if found:
                condition = (found[1], Decimal(found[2]))
            elif inner.startswith("$"):
                symbol, _, locale = inner[1:].partition("-")
                japanese = japanese or locale.lower().startswith(("411", "ja")) or locale.lower().endswith("0411")
                first_year = first_year or "gannen" in locale
                if locale.upper() in ("F800", "F400"):
                    system = _SYSTEM_LONG_DATE if locale.upper() == "F800" else _SYSTEM_TIME
                    return _parse_section(system)
                add("literal", symbol)
            elif re.fullmatch(r"h+|m+|s+", inner, re.I):
                add("elapsed", inner.lower())
            elif not _COLORS.fullmatch(inner):
                supported = False  # [DBNum1] (漢数字) など
        elif re.match(r"general|g/標準", rest, re.I):
            length = 7 if char in "Gg" and rest[1:2] != "/" else 4
            add("general", "")
        elif re.match(r"am/pm", rest, re.I):
            length = 5
            add("date", "am/pm")
        elif re.match(r"a/p", rest, re.I):
            length = 3
            add("date", "a/p")
        elif re.match(r"e[+-]", rest, re.I):
            length = 2
            add("exponent", rest[1])
        elif char in "ymdhsegaYMDHSEGA":
            length = len(re.match(re.escape(char) + "+", rest, re.I)[0])
            add("date", rest[:length].lower())
        elif char in "aA" and not re.match("aaa", rest, re.I):
            add("literal", char)
        elif char in "bBnN":
            supported = False
            length = 1
        elif char in "0#?":
            add("digit", char)
        elif char in ".,%/@":
            add({".": "point", ",": "comma", "%": "percent", "/": "slash", "@": "text"}[char], char)
        else:
            add("literal", char)
        position += length
    return _Section(tuple(tokens), condition, japanese, first_year, supported)


def _matches(value: Decimal, condition: Tuple[str, Decimal]) -> bool:
    operator, limit = condition
    return {"<": value < limit, ">": value > limit, "=": value == limit, "<=": value <= limit,
            ">=": value >= limit, "<>": value != limit}[operator]


def _choose(sections: Tuple[_Section, ...], value: Decimal) -> Tuple[Optional[_Section], bool]:
    """値に使う区分と、負の符号を付けるか。"""
    sections = sections[:3]
    if any(s.condition for s in sections):
        for section in sections:
            if section.condition is None or _matches(value, section.condition):
                only_negative = section.condition is not None and section.condition[0] in ("<", "<=") \
                    and section.condition[1] <= 0
                return section, value < 0 and not only_negative
        return None, False
    if len(sections) == 1:
        return sections[0], value < 0
    if value < 0:
        return sections[1], False
    if value == 0 and len(sections) > 2:
        return sections[2], False
    return sections[0], False


def display_text(value: Any, code: str, epoch=WINDOWS_EPOCH, japanese: bool = True) -> Optional[DisplayText]:
    """値を表示形式に従って文字列にする。

    Args:
        value: 数値、文字列、日時 (datetime / date / time / timedelta)
        code: 表示形式 (例: ``#,##0.00``)
        japanese: 環境の設定に従う日付を、日本語環境での表示にするか

    Returns:
        文字列。表示形式が標準の場合、対応していない場合、何も表示されない場合は None
    """
    code = "mm:ss.0" if code == "mmss.0" else code  # 番号47。openpyxl の定義には : が抜けている
    if japanese:
        code = _JAPANESE_DISPLAY.get(code, code)
    if not code or code.lower() == "general" or isinstance(value, bool):
        return None
    sections = _parse(code)
    try:
        if isinstance(value, str):
            result = _format_text(value, sections)
        elif isinstance(value, (int, float)):
            if value != value or value in (float("inf"), float("-inf")):
                return None
            number = Decimal(value) if isinstance(value, int) else Decimal(format(value, ".15g"))
            section, minus = _choose(sections, number)
            if section is None or not section.is_supported:
                return None
            if any(t.kind in ("date", "elapsed") for t in section.tokens):
                is_elapsed = any(t.kind == "elapsed" for t in section.tokens)
                if value < 0:
                    return None  # Excelは #### と表示する
                if not is_elapsed and epoch == WINDOWS_EPOCH and value < 61 and (
                        value >= 60 or any(re.match("aaa|ddd", t.text, re.I) for t in section.tokens)):
                    # Excelは1900年2月29日があるものとして数える。その日と、それより前の曜日は表せない
                    return None
                result = _format_date(from_excel(value, epoch, timedelta=is_elapsed), section)
            else:
                result = _format_number(number, section, minus)
        else:
            if not sections[0].is_supported:
                return None
            result = _format_date(value, sections[0])
    except (ValueError, OverflowError, InvalidOperation, TypeError):
        return None
    # 何も表示しない形式 (;;; など) で、値が黙って消えないようにする
    return result if result is not None and result.text.strip() else None


def serial_to_date(value: Any, code: str, epoch=WINDOWS_EPOCH) -> Optional[Any]:
    """openpyxlが日付と判定しない形式 (日本語環境の番号だけの形式、曜日など) の数値を、日時にする。

    日付の形式でない場合と、Excelが日付として表示できない数値の場合は None を返す。
    条件で形式を切り替える場合は、値に使われる形式で判断する。
    """
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not 0 <= value < _MAX_SERIAL:
        return None
    section, _ = _choose(_parse(code), Decimal(value))
    kinds = {t.kind for t in section.tokens} if section is not None else set()
    if "date" not in kinds or kinds & {"digit", "general"}:
        return None
    try:
        return from_excel(value, epoch)
    except OverflowError:  # 1904年から数えるブックで、9999年を超える
        return None


def _format_text(value: str, sections: Tuple[_Section, ...]) -> Optional[DisplayText]:
    section = sections[3] if len(sections) > 3 else sections[-1]
    if not section.is_supported or not any(t.kind == "text" for t in section.tokens):
        return None
    return DisplayText("".join(value if t.kind == "text" else t.text for t in section.tokens), True)


# ----------------------------------------------------------------------
# 数値
# ----------------------------------------------------------------------

def _format_number(value: Decimal, section: _Section, minus: bool) -> Optional[DisplayText]:
    tokens = list(section.tokens)
    kinds = [t.kind for t in tokens]
    if "text" in kinds or ("slash" in kinds and "digit" in kinds):
        return None  # 分数の形式には対応しない
    number = abs(value)
    if "general" in kinds:
        text = format(number, "f")
        return DisplayText(("-" if minus else "") + "".join(text if t.kind == "general" else t.text for t in tokens), True)
    if "digit" not in kinds:
        return DisplayText(("-" if minus else "") + "".join(t.text for t in tokens), False)
    if "exponent" in kinds:
        return _format_scientific(number, tokens, minus)

    number *= Decimal(100) ** kinds.count("percent")
    point = kinds.index("point") if "point" in kinds else len(tokens)
    digits = [i for i, k in enumerate(kinds) if k == "digit"]
    whole = [i for i in digits if i < point]
    fraction = [i for i in digits if i > point]
    commas = [i for i, k in enumerate(kinds) if k == "comma"]
    grouped = bool(whole) and any(whole[0] < i < whole[-1] for i in commas)
    # 小数点の直前か、最後の桁より後ろのカンマは、千で割る指定
    scale = sum(1 for i in commas if i > digits[-1] or (whole and whole[-1] < i < point))
    number = number / (Decimal(1000) ** scale)

    rounded = number.quantize(Decimal(1).scaleb(-len(fraction)), rounding=ROUND_HALF_UP)
    text = format(rounded, "f")
    whole_text, _, fraction_text = text.partition(".")
    whole_text = whole_text.lstrip("0")
    output = [t.text if t.kind not in ("digit", "comma", "point") else "" for t in tokens]
    if point < len(tokens):
        output[point] = "."

    # 小数部: 右端の # と ? は、0なら書かない
    visible = len(fraction)
    while visible and tokens[fraction[visible - 1]].text != "0" and fraction_text[visible - 1] == "0":
        visible -= 1
    for index, position in enumerate(fraction[:visible]):
        output[position] = fraction_text[index]

    # 整数部: 右の位から順に入れ、余った上の位は左端の桁にまとめる
    remaining, count = whole_text, 0

    def with_comma(digit):
        nonlocal count
        count += 1
        return digit + ("," if grouped and count > 1 and count % 3 == 1 else "")

    for index, position in reversed(list(enumerate(whole))):
        if remaining:
            digit, remaining = remaining[-1], remaining[:-1]
        elif tokens[position].text == "0":
            digit = "0"
        else:
            continue
        output[position] = with_comma(digit)
        if index == 0:
            while remaining:
                digit, remaining = remaining[-1], remaining[:-1]
                output[position] = with_comma(digit) + output[position]
    if remaining:  # ".00" のように整数部の桁がない形式
        output[point] = remaining + output[point]
    sign = "-" if minus else ""  # Excelは、四捨五入で0になった負の数にも符号を付ける (-0.00)
    return DisplayText(sign + "".join(output), rounded == number)


def _format_scientific(number: Decimal, tokens: List[_Token], minus: bool) -> Optional[DisplayText]:
    kinds = [t.kind for t in tokens]
    at = kinds.index("exponent")
    point = kinds.index("point") if "point" in kinds[:at] else at
    if kinds[:point].count("digit") != 1 or any(k not in ("digit", "point", "exponent") for k in kinds):
        return None
    places = kinds[point:at].count("digit")
    width = kinds[at:].count("digit")
    exponent = number.adjusted() if number else 0
    mantissa = number.scaleb(-exponent).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    if mantissa >= 10:
        exponent += 1
        mantissa = (mantissa / 10).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP)
    sign = "-" if exponent < 0 else ("+" if tokens[at].text == "+" else "")
    text = f"{mantissa:f}E{sign}{abs(exponent):0{width}d}"
    return DisplayText(("-" if minus and number else "") + text, mantissa.scaleb(exponent) == number)


# ----------------------------------------------------------------------
# 日時
# ----------------------------------------------------------------------

def _format_date(value: Any, section: _Section) -> Optional[DisplayText]:
    if isinstance(value, datetime.timedelta):
        moment, elapsed = _ZERO_DAY + value, value
    elif isinstance(value, datetime.datetime):
        moment, elapsed = value, value - _ZERO_DAY
    elif isinstance(value, datetime.date):
        moment = datetime.datetime.combine(value, datetime.time())
        elapsed = moment - _ZERO_DAY
    elif isinstance(value, datetime.time):
        moment = datetime.datetime.combine(_ZERO_DAY, value)
        elapsed = moment - _ZERO_DAY
    else:
        return None
    tokens = list(section.tokens)
    parts = [t.text if t.kind in ("date", "elapsed") else "" for t in tokens]
    if not any(parts):
        return None
    date_parts = [(i, p) for i, p in enumerate(parts) if p]
    minutes = set()
    for index, (position, part) in enumerate(date_parts):
        if part[0] == "m" and (len(part) <= 2 or tokens[position].kind == "elapsed"):
            previous = date_parts[index - 1][1][0] if index else ""
            following = date_parts[index + 1][1][0] if index + 1 < len(date_parts) else ""
            if previous == "h" or following == "s" or tokens[position].kind == "elapsed":
                minutes.add(position)
    # 秒の小数 (ss.000)
    subseconds = {}
    for i, token in enumerate(tokens):
        if token.kind == "point" and i and parts[i - 1].startswith("s"):
            length = 0
            while i + 1 + length < len(tokens) and tokens[i + 1 + length].kind == "digit":
                subseconds[i + 1 + length] = length
                length += 1
    # 時刻を表示する場合は、秒の小数を四捨五入する。日付だけの場合は、日付が変わらないように省く
    has_clock = bool(minutes) or any(p[0] in "hs" for p in parts if p)
    has_seconds = any(p.startswith("s") for p in parts)
    unit = 10 ** (6 - min(len(subseconds), 6))
    rounded = (moment.microsecond + unit // 2) // unit * unit if has_clock else moment.microsecond
    keeps_fraction = rounded == moment.microsecond and (has_seconds or not rounded)
    shift = datetime.timedelta(microseconds=rounded - moment.microsecond)
    moment, elapsed = moment + shift, elapsed + shift
    half_day = any(p in ("am/pm", "a/p") for p in parts)
    has_era_name = any(p.startswith("g") for p in parts)
    era = next(((start, name, letter) for start, name, letter in _ERAS if moment >= start), None)
    seconds = int(elapsed.total_seconds())
    year, month, day, weekday = moment.year, moment.month, moment.day, moment.weekday()
    if isinstance(value, datetime.time):
        year, month, day, weekday = 1900, 1, 0, 5  # 日付のない時刻と0は、1900年1月0日と表示される
        era = _ERAS[-1]

    def render(position: int, part: str) -> str:
        size, kind = len(part), part[0]
        if tokens[position].kind == "elapsed":
            return f"{seconds // {'h': 3600, 'm': 60, 's': 1}[kind]:0{size}d}"
        if part in ("am/pm", "a/p"):
            names = part.upper().split("/")
            return names[moment.hour >= 12]
        if kind == "y":
            return f"{year % 100:02d}" if size <= 2 else f"{year:04d}"
        if kind == "e":
            if era is None or not (has_era_name or section.is_japanese):
                return str(year)
            era_year = year - era[0].year + 1
            return "元" if era_year == 1 and section.has_first_year else f"{era_year:0{min(size, 2)}d}"
        if kind == "g":
            return "" if era is None else (era[2] if size == 1 else era[1][:1] if size == 2 else era[1])
        if position in minutes:
            return f"{moment.minute:0{min(size, 2)}d}"
        if kind == "m":
            name = _MONTHS[month - 1]
            return {1: str(month), 2: f"{month:02d}", 3: name[:3], 5: name[:1]}.get(size, name)
        if kind == "d":
            name = _WEEKDAYS[weekday]
            return {1: str(day), 2: f"{day:02d}", 3: name[:3]}.get(size, name)
        if kind == "a":
            name = "月火水木金土日"[weekday]
            return name if size <= 3 else name + "曜日"
        if kind == "h":
            hour = (moment.hour % 12 or 12) if half_day else moment.hour
            return f"{hour:0{min(size, 2)}d}"
        return f"{moment.second:0{min(size, 2)}d}"

    output = []
    for i, token in enumerate(tokens):
        if parts[i]:
            output.append(render(i, parts[i]))
        elif i in subseconds:
            output.append(f"{moment.microsecond:06d}"[subseconds[i]:subseconds[i] + 1] if subseconds[i] < 6 else "0")
        elif token.kind == "text":
            continue
        else:
            output.append(token.text)
    letters = {tokens[i].text[0] for i, p in enumerate(parts) if p}
    keeps_date = (moment.date() == _ZERO_DAY.date() or isinstance(value, datetime.timedelta)
                  or ({"d"} <= letters and letters & {"y", "e"} and any(p.startswith("m") and i not in minutes for i, p in enumerate(parts))
                      and any(p.startswith("d") and len(p) <= 2 for p in parts)))
    keeps_time = ((not moment.hour or "h" in letters) and (not moment.minute or bool(minutes))
                  and (not moment.second or "s" in letters))
    return DisplayText("".join(output), bool(keeps_date and keeps_time and keeps_fraction))

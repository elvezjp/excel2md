# -*- coding: utf-8 -*-
"""Excel の表示形式 (number format) に沿った数値・時刻の文字列化。

仕様書参照: §5.1.1 表示形式の反映

対応していない表示形式 (数値に対する日付トークンなど) では None を返し、
呼び出し側が元の値を出力する。値を欠落させないことを優先する。
"""

import datetime as _dt
import re
from decimal import ROUND_HALF_UP, Decimal, localcontext
from fractions import Fraction
from functools import lru_cache
from typing import List, NamedTuple, Optional, Tuple

_CONDITION_RE = re.compile(r"^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$")
_ELAPSED_RE = re.compile(r"^(h+|m+|s+)$", re.IGNORECASE)
_EXPONENT_RE = re.compile(r"[eE][+-]")


class _Section(NamedTuple):
    # (種別, 文字列)。種別は lit / digit / dot / comma / pct / exp / at / general / other
    tokens: Tuple[Tuple[str, str], ...]
    condition: Optional[Tuple[str, Decimal]]


@lru_cache(maxsize=1024)
def _parse(fmt: str) -> Tuple[_Section, ...]:
    """表示形式をセクションごとのトークン列に分解する。"""
    sections: List[_Section] = []
    tokens: List[Tuple[str, str]] = []
    condition = None
    i = 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == ";":
            sections.append(_Section(tuple(tokens), condition))
            tokens, condition = [], None
            i += 1
        elif ch == '"':
            end = fmt.find('"', i + 1)
            end = len(fmt) if end < 0 else end
            tokens.append(("lit", fmt[i + 1:end]))
            i = end + 1
        elif ch == "\\":
            tokens.append(("lit", fmt[i + 1:i + 2]))
            i += 2
        elif ch in "_*":  # 幅あわせ・繰り返し。次の1文字ごと無視する
            i += 2
        elif ch == "[":
            end = fmt.find("]", i)
            end = len(fmt) if end < 0 else end
            body = fmt[i + 1:end]
            matched = _CONDITION_RE.match(body)
            if matched:
                condition = (matched.group(1), Decimal(matched.group(2)))
            elif body.startswith("$"):  # [$¥-411] 形式の通貨記号
                tokens.append(("lit", body[1:].split("-", 1)[0]))
            elif _ELAPSED_RE.match(body):
                tokens.append(("other", body))
            i = end + 1
        elif fmt[i:i + 7].lower() == "general":
            tokens.append(("general", ""))
            i += 7
        elif _EXPONENT_RE.match(fmt, i):
            tokens.append(("exp", fmt[i:i + 2]))
            i += 2
        else:
            if ch in "0#?":
                kind = "digit"
            elif ch == "@":
                kind = "at"
            elif ch == ".":
                kind = "dot"
            elif ch == ",":
                kind = "comma"
            elif ch == "%":
                kind = "pct"
            elif ch.isascii() and ch.isalpha():
                kind = "other"
            else:
                kind = "lit"
            tokens.append((kind, ch))
            i += 1
    sections.append(_Section(tuple(tokens), condition))
    return tuple(sections)


def format_general(value) -> str:
    """「標準」書式の数値。浮動小数点の誤差 (0.30000000000000004 等) は出さない。"""
    if isinstance(value, float) and abs(value) < 1e15:
        return format(value, ".15g")
    return str(value)


def _matches(value: Decimal, condition: Tuple[str, Decimal]) -> bool:
    op, bound = condition
    return {
        "<": value < bound, "<=": value <= bound, ">": value > bound,
        ">=": value >= bound, "=": value == bound, "<>": value != bound,
    }[op]


def _select_section(value: Decimal, sections: Tuple[_Section, ...]) -> Tuple[Optional[_Section], bool]:
    """適用するセクションと、マイナス記号を補うかどうかを返す。"""
    negative = value < 0
    # 4番目は文字列用。@ だけの書式は数値にもそのまま使う
    numeric = sections[:3]
    if any(s.condition for s in numeric):
        for section in numeric:
            if section.condition is None:
                return section, negative
            if _matches(value, section.condition):
                op, bound = section.condition
                only_negative = op in ("<", "<=") and bound <= 0
                return section, negative and not only_negative
        return None, negative
    if len(numeric) >= 2 and negative:
        return numeric[1], False
    if len(numeric) == 3 and value == 0:
        return numeric[2], False
    return numeric[0], negative


def format_number(value, fmt: str) -> Optional[str]:
    """数値を表示形式どおりの文字列にする。対応できない書式では None を返す。"""
    if fmt == "General":
        return format_general(value)
    number = Decimal(repr(value))
    if not number.is_finite():
        return None

    section, minus = _select_section(number, _parse(fmt))
    if section is None:
        return None
    tokens = section.tokens
    kinds = [kind for kind, _ in tokens]
    if "other" in kinds:
        return _format_date_part(number, tokens)
    if "general" in kinds or "at" in kinds:
        body = format_general(abs(value))
        text = "".join(body if k in ("general", "at") else t for k, t in tokens)
        return ("-" if minus else "") + text
    if "digit" not in kinds:
        # 固定文字列だけの書式。空表示 (";;;" など) で値を失わないよう、ゼロ以外は元の値に戻す
        text = "".join(t for _, t in tokens)
        if not text.strip() and number != 0:
            return None
        return ("-" if minus and text.strip() else "") + text
    if any(k == "lit" and t == "/" for k, t in tokens):
        fraction = _render_fraction(abs(number), tokens)
        return None if fraction is None else ("-" if minus else "") + fraction

    digits = _render_digits(abs(number), tokens)
    if digits is None:
        return None
    return ("-" if minus else "") + digits


def _format_date_part(number: Decimal, tokens) -> Optional[str]:
    """openpyxl が日付とみなさない、曜日だけ (aaa) と和暦の年だけ (ggge) の書式。年は西暦で返す。"""
    text = "".join(text for kind, text in tokens if kind == "other").lower()
    if not 1 <= number < 2958466 or not re.fullmatch(r"aaaa?|g*e+", text):
        return None
    date = _dt.date(1899, 12, 30) + _dt.timedelta(days=int(number))
    if text.startswith("a"):
        shown = "月火水木金土日"[date.weekday()] + ("曜日" if text == "aaaa" else "")
    else:
        shown = str(date.year)
    result, done = "", False
    for kind, part in tokens:
        if kind == "lit":
            result += part
        elif kind == "other" and not done:
            result, done = result + shown, True
    return result


def _render_fraction(number: Decimal, tokens) -> Optional[str]:
    """「# ?/?」のような分数。ほかの文字を含む書式には対応しない。"""
    match = re.fullmatch(r"(?:([#0?,]+) +)?([#0?]+) */ *(?:([#0?]+)|(\d+)) *", "".join(text for _, text in tokens))
    if not match:
        return None
    whole_digits, _, digits, fixed = match.groups()
    exact = Fraction(number)
    if fixed and int(fixed):
        denominator = int(fixed)
        numerator = int(exact * denominator + Fraction(1, 2))
    else:
        nearest = exact.limit_denominator(10 ** min(len(digits or "#"), 5) - 1)
        numerator, denominator = nearest.numerator, nearest.denominator
    if whole_digits is None:
        return f"{numerator}/{denominator}"
    whole, numerator = divmod(numerator, denominator)
    if not numerator:
        return str(whole)
    return f"{whole} {numerator}/{denominator}" if whole else f"{numerator}/{denominator}"


def _render_digits(number: Decimal, tokens) -> Optional[str]:
    digit_at = [i for i, (kind, _) in enumerate(tokens) if kind == "digit"]
    exp_at = next((i for i, (kind, _) in enumerate(tokens) if kind == "exp"), None)
    mantissa_end = exp_at if exp_at is not None else len(tokens)
    dot_at = next(
        (i for i, (kind, _) in enumerate(tokens[:mantissa_end]) if kind == "dot"), mantissa_end
    )
    int_at = [i for i in digit_at if i < dot_at]
    frac_at = [i for i in digit_at if dot_at < i < mantissa_end]
    decimals = len(frac_at)

    exponent = ""
    if exp_at is not None:
        exp_digits = [i for i in digit_at if i > exp_at]
        if len(int_at) != 1 or not exp_digits:
            return None
        power = number.adjusted() if number else 0
        scaled = _quantize(number.scaleb(-power), decimals)
        if scaled >= 10:
            power += 1
            scaled = _quantize(number.scaleb(-power), decimals)
        number = scaled
        sign = "-" if power < 0 else ("+" if tokens[exp_at][1].endswith("+") else "")
        exponent = "E" + sign + str(abs(power)).zfill(len(exp_digits))
        tokens = [t for i, t in enumerate(tokens) if i not in exp_digits]
        tokens[exp_at] = ("lit", exponent)
    else:
        number *= Decimal(100) ** sum(1 for kind, _ in tokens if kind == "pct")

    # 桁の間のカンマは桁区切り、最後の桁の直後のカンマは千単位の切り捨て表示
    commas = [i for i, (kind, _) in enumerate(tokens) if kind == "comma"]
    grouping = bool(int_at) and any(int_at[0] < i < int_at[-1] for i in commas)
    last_digit = int_at[-1] if int_at else -1
    scaling = 0
    for start in {last_digit, frac_at[-1] if frac_at else last_digit}:
        i = start + 1
        while start >= 0 and i < len(tokens) and tokens[i][0] == "comma":
            scaling += 1
            i += 1
    number = _quantize(number.scaleb(-3 * scaling), decimals)

    int_digits, _, frac_digits = f"{number:f}".partition(".")
    int_digits = int_digits.lstrip("0")

    # 整数部は右から1桁ずつ割り当て、左端の桁指定に残り全部を入れる
    int_text = {}
    remaining = int_digits
    placed = 0
    for i in reversed(int_at):
        if i == int_at[0]:
            chunk = remaining or ("0" if tokens[i][1] == "0" else "")
        else:
            chunk = remaining[-1:] or ("0" if tokens[i][1] == "0" else "")
            remaining = remaining[:-1]
        out = ""
        for digit in reversed(chunk):
            if grouping and placed and placed % 3 == 0:
                out = "," + out
            out = digit + out
            placed += 1
        int_text[i] = out

    frac_text = {}
    for n, i in enumerate(frac_at):
        rest_is_zero = not frac_digits[n:].strip("0")
        # 後続に 0 指定があれば、その桁までは必ず表示する
        required = any(tokens[j][1] == "0" for j in frac_at[n:])
        frac_text[i] = "" if rest_is_zero and not required else frac_digits[n]

    parts: List[str] = []
    for i, (kind, text) in enumerate(tokens):
        if kind == "digit":
            parts.append(int_text.get(i, frac_text.get(i, "")))
        elif kind == "dot":
            if i != dot_at or any(frac_text.values()) or not frac_at:
                parts.append(".")
        elif kind != "comma":
            parts.append(text)
    if not int_at and dot_at < len(tokens) and int_digits:
        parts.insert(0, int_digits)
    return "".join(parts)


def _quantize(number: Decimal, decimals: int) -> Decimal:
    with localcontext() as ctx:
        ctx.prec = 400  # Excel の数値範囲 (1E+308) を丸めずに扱える桁数
        return number.quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)


def format_text(value: str, fmt: str) -> str:
    """文字列に @ を含む書式 (例: ``@"様"``) を適用する。"""
    if "@" not in fmt or fmt == "@":
        return value
    section = _parse(fmt)[-1]
    if not any(kind == "at" for kind, _ in section.tokens):
        return value
    return "".join(value if kind == "at" else text for kind, text in section.tokens)


def _time_tokens(fmt: str) -> str:
    """書式のうち、引用符などを除いた日付・時刻トークンだけを小文字で返す。"""
    first = _parse(fmt)[0]
    return "".join(text for kind, text in first.tokens if kind == "other").lower()


def has_time(fmt: str) -> bool:
    """時刻 (時または秒) を表示する書式かどうか。"""
    tokens = _time_tokens(fmt)
    return "h" in tokens or "s" in tokens


def format_weekday(value, fmt: str) -> str:
    """曜日を表示する書式なら、日付の後に続ける「（水）」のような文字列を返す。"""
    parts = "".join(text if kind == "other" else " " for kind, text in _parse(fmt)[0].tokens).lower()
    match = re.search(r"aaaa?|dddd?", parts)
    if not match:
        return ""
    if match.group().startswith("d"):
        name = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")[value.weekday()]
    else:
        name = "月火水木金土日"[value.weekday()] + "曜日"
    return f"（{name if len(match.group()) == 4 else name[:3 if match.group() == 'ddd' else 1]}）"


def format_month(value, fmt: str) -> str:
    """年と月だけを表示する書式の月初の日付なら、その年月。それ以外は空文字列。"""
    if value.day != 1:
        return ""  # 表示されていない日の値を落とさない
    tokens = _time_tokens(fmt)
    if not re.search(r"[ye]", tokens) or "m" not in tokens or re.search(r"[dhsa]", tokens):
        return ""
    if any("年" in text for kind, text in _parse(fmt)[0].tokens if kind == "lit"):
        return f"{value.year}年{value.month}月"
    return f"{value.year:04d}-{value.month:02d}"


def round_to_second(value):
    """Excel の日時に含まれる1秒未満の誤差を丸める。"""
    if value.microsecond >= 500000:
        value += _dt.timedelta(seconds=1)
    return value.replace(microsecond=0)


def format_clock(value, fmt: str) -> str:
    """time / datetime の時刻部分を HH:MM または HH:MM:SS にする。"""
    if isinstance(value, _dt.time):
        value = _dt.datetime.combine(_dt.date(2000, 1, 1), value)
    value = round_to_second(value)
    return value.strftime("%H:%M:%S" if "s" in _time_tokens(fmt) else "%H:%M")


def format_elapsed(value: _dt.timedelta, fmt: str) -> str:
    """経過時間 ([h]:mm など) を合計時間で表す。"""
    seconds = int(abs(value).total_seconds() + 0.5)
    sign = "-" if value < _dt.timedelta(0) else ""
    lowered = fmt.lower()
    with_seconds = "s" in _time_tokens(fmt)
    if "[s" in lowered:
        return f"{sign}{seconds}"
    minutes, second = divmod(seconds, 60)
    if "[m" in lowered:
        text = f"{minutes:02d}"
    else:
        hours, minute = divmod(minutes, 60)
        text = f"{hours}:{minute:02d}"
    return sign + text + (f":{second:02d}" if with_seconds else "")

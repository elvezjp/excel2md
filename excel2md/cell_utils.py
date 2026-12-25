# -*- coding: utf-8 -*-
"""Cell and text utilities.

仕様書参照: §5 セル・テーブル処理規則
"""

import datetime as _dt
import re
import unicodedata

from .number_format import (
    format_clock,
    format_elapsed,
    format_general,
    format_month,
    format_number,
    format_text,
    format_weekday,
    has_time,
    round_to_second,
)

# 文の途中でも Markdown や HTML として解釈される文字。"_" は単語の内側では強調にならず、
# "&" は文字参照の形をしている場合だけ解釈される
MD_ESCAPE_RE = re.compile(r"[\\|*~`\[\]<]|(?<![^\W_])_|_(?![^\W_])|&(?=#?\w+;)")

NUMERIC_PATTERN = re.compile(
    r"""
^\s*
(\()?                                   # optional opening parenthesis
(?P<sign>[+-])?                         # optional sign
(?P<currency>[¥$€£₩])?                  # optional currency
(?P<int>\d{1,3}(?:[,，]\d{3})*|\d+)     # integer part
(?:[\.．](?P<frac>\d+))?                # optional fractional part
(?:[eE](?P<exp>[+-]?\d+))?              # optional exponent
(\))?                                   # optional closing parenthesis
\s*(?P<pct>%)?
\s*$
""",
    re.VERBOSE,
)

WHITESPACE_CHARS = {
    "\t", "\u0020", "\u00A0", "\u1680", "\u180E", "\u2000", "\u2001",
    "\u2002", "\u2003", "\u2004", "\u2005", "\u2006", "\u2007",
    "\u2008", "\u2009", "\u200A", "\u202F", "\u205F", "\u3000",
}

CONTROL_REMOVE_RANGES = [
    (0x0000, 0x0008),
    (0x000B, 0x000C),
    (0x000E, 0x001F),
    (0x007F, 0x007F),
    (0x0080, 0x009F),
    (0x00AD, 0x00AD),
    (0x200B, 0x200D),
    (0x2060, 0x2060),
    (0x2066, 0x2069),
]


_CONTROL_RE = re.compile("[" + "".join(f"{chr(lo)}-{chr(hi)}" for lo, hi in CONTROL_REMOVE_RANGES) + "]")


def remove_control_chars(text: str) -> str:
    return _CONTROL_RE.sub("", text)


def is_whitespace_only(s: str) -> bool:
    return all((c in WHITESPACE_CHARS) for c in s) and len(s) > 0


def md_escape(s: str, level: str = "safe") -> str:
    if not s:
        return s
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    if level == "safe":
        s = MD_ESCAPE_RE.sub(lambda m: "\\" + m.group(0), s)
    elif level == "aggressive":
        s = re.sub(r".", lambda m: "\\" + m.group(0), s)
    else:
        s = s.replace("|", r"\|")
    # <br> 自体をエスケープしないよう、改行は最後に変換する
    return s.replace("\n", "<br>")


def md_link_target(target: str) -> str:
    """Markdown リンクの (...) とテーブルを壊す文字だけを URL エンコードする。"""
    for ch, encoded in ((" ", "%20"), ("(", "%28"), (")", "%29"), ("<", "%3C"), (">", "%3E"), ("|", "%7C")):
        target = target.replace(ch, encoded)
    return target


def excel_is_date(cell) -> bool:
    try:
        return cell.is_date
    except Exception:
        return False


def format_value(cell, opts) -> str:
    """Display value with basic formatting."""
    v = cell.value
    if v is None:
        return ""
    # Dates
    if opts.get("detect_dates", True) and excel_is_date(cell):
        if isinstance(v, (_dt.datetime, _dt.date)):
            fmt = opts.get("date_format_override") or opts.get("date_default_format", "YYYY-MM-DD")
            # Simple tokens: map to strftime
            fmt_map = {
                "YYYY": "%Y", "MM": "%m", "DD": "%d",
                "HH": "%H", "mm": "%M", "ss": "%S",
            }
            pyfmt = fmt
            for k, f in fmt_map.items():
                pyfmt = pyfmt.replace(k, f)
            # セルが時刻を表示しているのに日付だけの書式で出すと時刻が失われるため補う
            append_time = (
                isinstance(v, _dt.datetime)
                and not opts.get("date_format_override")
                and not any(token in fmt for token in ("HH", "mm", "ss"))
                and has_time(_number_format(cell))
            )
            month = "" if opts.get("date_format_override") or fmt != "YYYY-MM-DD" else format_month(v, _number_format(cell))
            if month:
                return month
            if append_time:
                # 日付をまたぐ丸めに備え、日付と時刻の両方に丸めた値を使う
                v = round_to_second(v)
            text = v.strftime(pyfmt)
            if not opts.get("date_format_override"):
                text += format_weekday(v, _number_format(cell))
            if append_time:
                text += " " + format_clock(v, _number_format(cell))
            return text
    if not opts.get("prefer_excel_display", True):
        return str(v)
    number_format = _number_format(cell)
    if isinstance(v, str):
        return format_text(v, number_format)
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int, float)):
        text = format_number(v, number_format)
        return format_general(v) if text is None else text
    if isinstance(v, _dt.time):
        return format_clock(v, number_format)
    if isinstance(v, _dt.timedelta):
        return format_elapsed(v, number_format)
    return str(v)


def _number_format(cell) -> str:
    fmt = getattr(cell, "number_format", None)
    return fmt if isinstance(fmt, str) and fmt else "General"


def cell_display_value(cell, opts) -> str:
    text = format_value(cell, opts)
    if isinstance(text, str):
        text = unicodedata.normalize("NFC", text)
        text = remove_control_chars(text)
        if opts["strip_whitespace"]:
            text = text.strip()
    return "" if text is None else str(text)


def numeric_like(s: str) -> bool:
    m = NUMERIC_PATTERN.match(s)
    if not m:
        return False
    open_paren = m.group(1)
    groups = m.groups()
    close_paren = groups[-2] if len(groups) >= 2 else None
    if open_paren and not close_paren:
        return False
    if close_paren and not open_paren:
        return False
    return True


def normalize_numeric_text(s: str, opts) -> str:
    """Apply percent/currency/thousand settings to a numeric-like string for output control."""
    if not numeric_like(s):
        return s
    raw = s
    # Currency strip (start or surrounded by spaces)
    if opts.get("currency_symbol", "keep") == "strip":
        raw = re.sub(r"^\s*[¥$€£₩]\s*", "", raw)
    # Remove grouping if requested (only digits separators)
    if opts.get("numeric_thousand_sep", "keep") == "remove":
        raw = raw.replace(",", "").replace("，", "")
    # Percent handling
    if opts.get("percent_format", "keep") == "numeric":
        has_pct = raw.strip().endswith("%")
        raw = raw.replace("%", "")
        if has_pct and opts.get("percent_divide_100"):
            try:
                raw_num = float(raw)
                raw = str(raw_num / 100.0)
            except Exception:
                pass
    return raw


def hyperlink_info(cell):
    try:
        hl = cell.hyperlink
    except Exception:
        return None
    if not hl:
        return None
    target = getattr(hl, "target", None)
    location = getattr(hl, "location", None)
    display = getattr(hl, "display", None)
    return {"target": target, "location": location, "display": display}


def is_valid_url(target: str) -> bool:
    return bool(re.match(r"^(https?://|mailto:|file://|/|\.{1,2}/)", target or ""))

# -*- coding: utf-8 -*-
"""Cell and text utilities.

仕様書参照: §5 セル・テーブル処理規則
"""

import datetime
import html
import re
import unicodedata
from decimal import Decimal
from typing import Any, Dict, Optional

from openpyxl.utils.datetime import WINDOWS_EPOCH
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula

from .number_format import JAPANESE_BUILTIN_FORMATS, DisplayText, display_text, serial_to_date

MD_RESERVED_SAFE = r"\\|\||\*|_|~|#|>|\[|\]|\(|\)|\{|\}|\+|\-|\.|!|`"
MD_ESCAPE_RE = re.compile(MD_RESERVED_SAFE)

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


_CONTROL_REMOVE_RE = re.compile("[" + "".join(f"{chr(lo)}-{chr(hi)}" for lo, hi in CONTROL_REMOVE_RANGES) + "]")


def remove_control_chars(text: str) -> str:
    return _CONTROL_REMOVE_RE.sub("", text)


def is_whitespace_only(s: str) -> bool:
    return all((c in WHITESPACE_CHARS) for c in s) and len(s) > 0


def md_escape(s: str, level: str = "safe") -> str:
    if not s:
        return s
    s = s.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "<br>")
    s = s.replace("|", r"\|")
    if level == "safe":
        s = MD_ESCAPE_RE.sub(lambda m: "\\" + m.group(0), s)
    elif level == "aggressive":
        s = re.sub(r".", lambda m: "\\" + m.group(0), s)
    return s


def no_fill(cell, readonly_fill_policy: str = "assume_no_fill") -> bool:
    """Check if cell has no fill or white fill (white fill is treated as no fill)."""
    fill = getattr(cell, "fill", None)
    if fill is None:
        # Style may be unavailable in read_only. Use policy.
        return True if readonly_fill_policy == "assume_no_fill" else False
    patternType = getattr(fill, "patternType", None)
    if patternType in (None, "none"):
        return True
    if patternType == "solid":
        try:
            fg = fill.fgColor
            bg = fill.bgColor

            # Check foreground color
            fg_rgb = None
            try:
                fg_rgb = getattr(fg, "rgb", None)
                # Check if fg_rgb is actually a valid RGB value (not an error message)
                if fg_rgb and isinstance(fg_rgb, str) and len(fg_rgb) >= 6:
                    fg_rgb_str = fg_rgb[-6:].upper()
                    if fg_rgb_str == "FFFFFF":
                        # White foreground - check if background is also white or no fill
                        bg_rgb = getattr(bg, "rgb", None)
                        if bg_rgb and isinstance(bg_rgb, str) and len(bg_rgb) >= 6:
                            try:
                                bg_rgb_str = bg_rgb[-6:].upper()
                                if bg_rgb_str == "FFFFFF":
                                    return True
                            except Exception:
                                pass
                        # Check indexed background
                        try:
                            bg_type = getattr(bg, 'type', None)
                            if bg_type == 'indexed' and hasattr(bg, 'indexed'):
                                bg_indexed = bg.indexed
                                if bg_indexed == 64:
                                    return True
                        except Exception:
                            pass
                        # If foreground is white but background is not, it's still considered white
                        return True
                    else:
                        # Any other foreground color means the cell has fill (not empty)
                        return False
            except Exception:
                pass

            # Check indexed foreground colors
            fg_indexed = None
            try:
                fg_type = getattr(fg, 'type', None)
                if fg_type == 'indexed' and hasattr(fg, 'indexed'):
                    fg_indexed = fg.indexed
            except Exception:
                pass

            if fg_indexed == 64:
                # White foreground - check background
                try:
                    bg_type = getattr(bg, 'type', None)
                    if bg_type == 'indexed' and hasattr(bg, 'indexed'):
                        bg_indexed = bg.indexed
                        if bg_indexed == 64 or bg_indexed is None:
                            return True
                    else:
                        return True
                except Exception:
                    return True

            # Check background color (if foreground is theme, not set, or white)
            bg_rgb = getattr(bg, "rgb", None)
            if bg_rgb:
                try:
                    bg_rgb_str = str(bg_rgb)[-6:].upper() if len(str(bg_rgb)) >= 6 else str(bg_rgb).upper()
                    if bg_rgb_str == "FFFFFF":
                        return True
                except Exception:
                    pass

            # Check indexed background colors
            try:
                bg_type = getattr(bg, 'type', None)
                if bg_type == 'indexed' and hasattr(bg, 'indexed'):
                    bg_indexed = bg.indexed
                    if bg_indexed == 64:
                        return True
                    elif bg_indexed is not None:
                        return False
            except Exception:
                pass

        except Exception:
            return False
    return False


def excel_is_date(cell) -> bool:
    try:
        return cell.is_date
    except Exception:
        return False


def format_date(value, opts) -> str:
    """Format a date or datetime with the configured date format."""
    pyfmt = opts.get("date_format_override") or opts.get("date_default_format", "YYYY-MM-DD")
    # Simple tokens: map to strftime
    fmt_map = {
        "YYYY": "%Y", "MM": "%m", "DD": "%d",
        "HH": "%H", "mm": "%M", "ss": "%S",
    }
    for k, f in fmt_map.items():
        pyfmt = pyfmt.replace(k, f)
    return value.strftime(pyfmt)


def normalize_text(text: str, opts) -> str:
    """Normalize Unicode, control characters and surrounding whitespace."""
    text = remove_control_chars(unicodedata.normalize("NFC", text))
    return text.strip() if opts.get("strip_whitespace", True) else text


def format_as_excel(value: Any, number_format: str, opts: Dict[str, Any], epoch=WINDOWS_EPOCH) -> Optional[DisplayText]:
    """Text of the value as Excel displays it. None means the value is written as usual."""
    if isinstance(value, bool):
        return DisplayText(str(value).upper(), True)
    if opts.get("date_format_override") and (
            isinstance(value, (datetime.datetime, datetime.date))
            or serial_to_date(value, number_format, epoch) is not None):
        # The format given by the user takes precedence. This includes the dates openpyxl
        # leaves as numbers (Japanese built-in formats, weekdays), which are written as dates
        return None
    japanese = str(opts.get("locale", "ja-JP")).lower().startswith("ja")
    shown = display_text(value, number_format, epoch, japanese)
    if shown is None and isinstance(value, datetime.datetime) and value.time() != datetime.time():
        # Unsupported format: never drop the time of day
        date = format_date(datetime.datetime.combine(value, datetime.time()), opts)
        if format_date(value, opts) == date:
            return DisplayText(f"{date} {value:%H:%M:%S}", True)
    if shown is None and isinstance(value, float) and "e-" in str(value):
        # Excel writes small numbers without an exponent when they fit in 11 characters
        text = format(Decimal(str(value)), "f")
        if len(text.lstrip("-")) <= 11:
            return DisplayText(text, True)
    return shown


def number_format_of(cell) -> str:
    """Number format code, including the Japanese built-in dates that openpyxl reports as General."""
    code = cell.number_format
    if code == "General":
        style = cell.style_array if hasattr(cell, "style_array") else cell._style  # read_only のセルは前者
        code = JAPANESE_BUILTIN_FORMATS.get(style.numFmtId, code)
    return code


def data_table_formula(attributes: Dict[str, Any]) -> str:
    """データテーブル (What-If分析) の数式。Excelが表示する形にする。"""
    first, second = attributes.get("r1") or "", attributes.get("r2") or ""
    if attributes.get("dt2D") in ("1", "true"):
        return f"=TABLE({first},{second})"
    return f"=TABLE({first},)" if attributes.get("dtr") in ("1", "true") else f"=TABLE(,{first})"


def formula_text(value: Any) -> str:
    """数式のセルの値を文字にする。"""
    if isinstance(value, ArrayFormula):
        return value.text or ""
    if isinstance(value, DataTableFormula):
        return data_table_formula(vars(value))
    return str(value)


def format_value(cell, opts) -> str:
    """Display value with basic formatting."""
    v = cell.value
    if v is None:
        return ""
    if cell.data_type == "f":
        return formula_text(v)
    if cell.data_type == "e" and v == "#VALUE!":
        restored = _number_replaced_while_loading(cell)
        if restored is not None:
            return str(restored)
    if opts.get("excel_number_format", False) and cell.data_type != "e":
        shown = format_as_excel(v, number_format_of(cell), opts, cell.parent.parent.epoch)
        if shown is not None:
            return shown.text
    # Dates
    if opts.get("detect_dates", True) and cell.data_type == "n":
        date = serial_to_date(v, number_format_of(cell), cell.parent.parent.epoch)
        if date is not None:
            return format_date(date, opts) if isinstance(date, datetime.datetime) else str(date)
    if opts.get("detect_dates", True) and excel_is_date(cell):
        if isinstance(v, (datetime.datetime, datetime.date)):
            return format_date(v, opts)
    # Strings
    if isinstance(v, str):
        return v
    # Numbers & others
    s = str(v)
    return s


def _number_replaced_while_loading(cell):
    """--read-only で、openpyxl が #VALUE! に置き換えた、日付の形式の大きな数値。なければ None。

    読み取り専用のセルは書き換えられないため、workbook_loader._restore_replaced_values() の代わりに、
    値を使うときに原本から読む。
    """
    workbook = cell.parent.parent
    source = getattr(workbook, "_excel2md_source", None)
    if source is None:
        return None
    from .original_cells import OriginalWorkbook
    cache = workbook.__dict__.setdefault("_excel2md_original_values", {})
    title = cell.parent.title
    if title not in cache:
        try:
            with OriginalWorkbook(source) as original:
                cache[title] = original.sheet(title).values
        except Exception:
            cache[title] = {}
    value = cache[title].get((cell.row, cell.column))
    if value is None or value.kind != "date" or value.is_iso:
        return None
    number = float(value.text)
    return int(number) if number.is_integer() else number


def cell_display_value(cell, opts) -> str:
    text = format_value(cell, opts)
    if isinstance(text, str):
        text = normalize_text(text, opts)
    return "" if text is None else str(text)


def shorten_text(text: str, limit: int = 40) -> str:
    """1行にまとめ、長い文字を省いて引用用にする。"""
    text = " ".join(str(text).split())
    return text if len(text) <= limit else text[:limit] + "…"


def cell_is_empty(cell, opts) -> bool:
    text = cell_display_value(cell, opts)
    if text == "" or is_whitespace_only(text):
        if no_fill(cell, opts.get("readonly_fill_policy", "assume_no_fill")):
            return True
    return False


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
    # Excelは https://example.com/p#sec2 を # の前後に分けて保存する
    url = f"{target}#{location}" if target and location else target
    return {"target": target, "location": location, "display": display, "url": url}


def is_valid_url(target: str) -> bool:
    return bool(re.match(r"^(https?://|mailto:|file://|/|\.{1,2}/)", target or ""))

def is_unsafe_link(link: str) -> bool:
    """開くとスクリプトなどが動くリンク先か (仕様書参照: spec_appendix.md §B.4)。

    `java&#115;cript:` や `java\\script:` のように、Markdownやブラウザーが読み替える書き方も
    見つける。`https://a)[x](javascript:…)` のように、リンクの記法を途中に含むものも対象とする。
    """
    text = re.sub(r"[\x00-\x20\x7f-\xa0\\]", "", html.unescape(link or ""))
    return bool(re.search(r"(?:^|\]\(|\]:|<)<?(?:javascript|vbscript|data):", text, re.I))


def has_border(cell):
    """Check if cell has any border lines.

    For table format detection, we consider a cell to have borders only if it has
    borders on multiple sides (not just one side), as single-side borders are often
    used for visual separation rather than table structure.
    """
    try:
        border = cell.border
        borders = [
            border.left.style is not None and border.left.style != 'none',
            border.right.style is not None and border.right.style != 'none',
            border.top.style is not None and border.top.style != 'none',
            border.bottom.style is not None and border.bottom.style != 'none'
        ]
        # Consider it a border only if 2 or more sides have borders
        return sum(borders) >= 2
    except:
        return False

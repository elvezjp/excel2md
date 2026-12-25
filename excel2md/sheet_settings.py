# -*- coding: utf-8 -*-
"""シートの設定にある内容 (入力規則、条件付き書式、ヘッダーとフッターなど) の出力。

仕様書参照: §7.5 入力規則とヘッダー・フッター
"""

import re
import xml.etree.ElementTree as ET
from datetime import time
from html import unescape
from typing import Callable, Dict, Iterable, List, Optional, Set, Tuple

from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import from_excel
from openpyxl.worksheet.cell_range import MultiCellRange

from .cell_utils import cell_display_value, md_escape
from .colors import color_name, color_rgb, theme_colors
from .drawing_index import WorkbookDrawingIndex
from .drawing_shapes import Attachment
from .output import warn
from .table_detection import collect_hidden
from .workbook_loader import a1_from_rc, print_area_of, referenced_values, visible_areas

Area = Tuple[int, int, int, int]

# 1つの入力規則に挙げる、選択肢とセル範囲の最大件数
_MAX_CHOICES = 50
_MAX_RANGES = 10

_VALIDATIONS = re.compile(rb"<((?:\w+:)?dataValidations)[\s>].*?</\1>", re.DOTALL)
_PREFIXES = {
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "xm": "http://schemas.microsoft.com/office/excel/2006/main",
    "xr": "http://schemas.microsoft.com/office/spreadsheetml/2014/revision",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
}
_TYPES = {"whole": "整数", "decimal": "数値", "date": "日付", "time": "時刻", "textLength": "文字数"}
_OPERATORS = {
    "between": "{0} から {1} まで", "notBetween": "{0} から {1} までを除く", "equal": "{0}", "notEqual": "{0} 以外",
    "greaterThan": "{0} より大きい", "lessThan": "{0} より小さい", "greaterThanOrEqual": "{0} 以上", "lessThanOrEqual": "{0} 以下",
}


def _settings_xml(index: WorkbookDrawingIndex, sheet: str) -> bytes:
    """シートの XML のうち、セルより後の部分。"""
    data = index.sheet_xml(sheet)
    return data[max(data.rfind(b"sheetData>"), data.rfind(b"sheetData/>"), 0):]


# ----------------------------------------------------------------------
# 入力規則
# ----------------------------------------------------------------------

def _child(element, name: str) -> str:
    return next(("".join(c.itertext()).strip() for c in element if c.tag.rsplit("}", 1)[-1] == name), "")


def _parse_validations(data: bytes) -> Iterable[ET.Element]:
    for match in _VALIDATIONS.finditer(data):
        declared = set(re.findall(rb"xmlns:(\w+)=", match.group()))
        used = set(re.findall(rb"[<\s/](\w+):\w+", match.group())) - {b"xmlns", b"xml"} - declared
        namespaces = "".join(f' xmlns:{p}="{_PREFIXES.get(p, p)}"' for p in (name.decode() for name in sorted(used)))
        root = ET.fromstring(b"<r" + namespaces.encode() + b">" + match.group() + b"</r>")
        yield from (item for item in root.iter() if item.tag.rsplit("}", 1)[-1] == "dataValidation")


def _choices(workbook, sheet: str, formula: str, opts) -> str:
    if len(formula) > 1 and formula[0] == formula[-1] == '"':
        values = formula[1:-1].replace('""', '"').split(",")
    else:
        values = referenced_values(workbook, formula, opts, sheet)
    values = [value.strip() for value in values if value.strip()]
    if not values:
        return f"={formula} の値から選択" if formula else ""
    rest = f" ほか{len(values) - _MAX_CHOICES}件" if len(values) > _MAX_CHOICES else ""
    return " / ".join(values[:_MAX_CHOICES]) + rest


def _limit(value: str, kind: str) -> str:
    """入力規則の上限・下限。日付と時刻は、シリアル値で記録されている。"""
    if kind not in ("date", "time") or not value:
        return value
    try:
        moment = from_excel(float(value))
    except (ValueError, OverflowError):
        return f"={value}"
    if isinstance(moment, time):
        return moment.strftime("%H:%M")
    return moment.strftime("%Y-%m-%d %H:%M" if moment.time() != time() else "%Y-%m-%d")


def _rule(workbook, sheet: str, item, opts) -> str:
    kind, first, second = item.get("type", "none"), _child(item, "formula1").lstrip("="), _child(item, "formula2").lstrip("=")
    text = ""
    if kind == "list":
        text = _choices(workbook, sheet, first, opts)
    elif kind == "custom" and first:
        text = f"={first} を満たす値"
    elif kind in _TYPES and first:
        text = f"{_TYPES[kind]} {_OPERATORS.get(item.get('operator', 'between'), '{0}').format(_limit(first, kind), _limit(second, kind))}"
    # 入力するときに表示される説明
    prompt = [" ".join(re.sub(r"_x000[dDaA]_", " ", item.get(name, "")).split()) for name in ("promptTitle", "prompt")]
    note = ": ".join(part for part in prompt if part)
    return f"{text}（{note}）" if text and note else text or note


def _ranges_and_rules(rules: Dict[str, List[str]]) -> str:
    """規則 → セル範囲 を一覧にする。"""
    lines = []
    for rule, ranges in rules.items():
        ranges = list(dict.fromkeys(ranges))
        more = " ほか" if len(ranges) > _MAX_RANGES else ""
        lines.append(f"- {', '.join(ranges[:_MAX_RANGES])}{more}: {md_escape(rule)}")
    return "\n".join(lines)


def _validations(workbook, sheet: str, data: bytes, areas: List[Area], opts) -> Optional[Attachment]:
    rules: Dict[str, List[str]] = {}
    for item in _parse_validations(data):
        # 同じ規則でも、セルの編集を重ねるうちに複数の範囲に分かれていることが多い
        cells = MultiCellRange(item.get("sqref") or _child(item, "sqref"))
        inside = [
            r for r in cells.ranges
            if any(r.min_row <= a[2] and a[0] <= r.max_row and r.min_col <= a[3] and a[1] <= r.max_col for a in areas)
        ]
        rule = _rule(workbook, sheet, item, opts) if inside else ""
        if rule:
            rules.setdefault(rule, []).extend(
                r.coord for r in sorted(inside, key=lambda r: (r.min_row, r.min_col))
            )
    return Attachment("入力規則", _ranges_and_rules(rules)) if rules else None


# ----------------------------------------------------------------------
# ヘッダーとフッター
# ----------------------------------------------------------------------

_FIELDS = {
    "P": "［ページ番号］", "N": "［総ページ数］", "D": "［日付］", "T": "［時刻］",
    "Z": "［フォルダー］", "F": "［ファイル名］", "A": "［シート名］",
}
_CODE = re.compile(r'&(?:"[^"]*"|K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|\d+|.)', re.DOTALL)
_PAGE_ONLY = re.compile(r"［[^］]*］|\b(?:page|of|p)\b|ページ|頁|[\W_]", re.IGNORECASE)


def _header_text(value: str) -> str:
    """書式の指定を除き、左・中央・右の文字を並べる。ページ番号や日付だけの部分は除く。"""
    parts = {"L": "", "C": "", "R": ""}
    section, position = "C", 0
    for match in [*_CODE.finditer(value), None]:
        parts[section] += value[position:match.start() if match else len(value)]
        if match is None:
            break
        position = match.end()
        code = match.group()[1:]
        if code in parts:
            section = code
        else:
            parts[section] += "&" if code == "&" else _FIELDS.get(code, "")
    texts = [" ".join(text.split()) for text in parts.values()]
    return " / ".join(md_escape(text) for text in texts if _PAGE_ONLY.sub("", text))


def _header_footer(data: bytes) -> Optional[Attachment]:
    match = re.search(rb"<(?:\w+:)?headerFooter\b([^>]*)>(.*?)</(?:\w+:)?headerFooter>", data, re.DOTALL)
    if not match:
        return None
    settings = match.group(1)
    kinds = [("odd", "")]
    if re.search(rb'differentFirst="(?:1|true)"', settings):
        kinds.append(("first", "先頭ページの"))
    if re.search(rb'differentOddEven="(?:1|true)"', settings):
        kinds.append(("even", "偶数ページの"))
    lines = []
    for kind, prefix in kinds:
        for name, label in (("Header", "ヘッダー"), ("Footer", "フッター")):
            pattern = rf"<(?:\w+:)?{kind}{name}\b[^>]*>(.*?)</".encode()
            found = re.search(pattern, match.group(2), re.DOTALL)
            text = _header_text(unescape(found.group(1).decode("utf-8", "replace"))) if found else ""
            if text:
                lines.append(f"- {prefix}{label}: {text}")
    return Attachment("ヘッダー・フッター", "\n".join(lines)) if lines else None


def _runs(numbers: Iterable[int]) -> List[Tuple[int, int]]:
    """連続する番号をまとめる。"""
    runs: List[Tuple[int, int]] = []
    for number in sorted(numbers):
        if runs and number == runs[-1][1] + 1:
            runs[-1] = runs[-1][0], number
        else:
            runs.append((number, number))
    return runs


def hidden_note(ws, areas: Iterable[Area], opts) -> str:
    """出力した内容のうち、Excel で非表示になっているものの説明。なければ空文字列。"""
    if opts["hidden_policy"] == "exclude":
        return ""
    notes = [] if ws.sheet_state == "visible" else ["このシート"]
    rows, cols = collect_hidden(ws)
    first_in_row: Dict[int, str] = {}
    first_in_col: Dict[int, str] = {}
    if rows or cols:
        areas = list(areas)
        for (row, col), cell in sorted((getattr(ws, "_cells", None) or {}).items()):
            if (row not in rows and col not in cols) or cell.value is None:
                continue
            if any(a[0] <= row <= a[2] and a[1] <= col <= a[3] for a in areas):
                text = " ".join(cell_display_value(cell, opts).split())
                if text:
                    first_in_row.setdefault(row, text)
                    first_in_col.setdefault(col, text)

    def add(found: Dict[int, str], hidden: Set[int], name: Callable[[int], str], unit: str) -> None:
        runs = _runs(number for number in found if number in hidden)
        for first, last in runs[:_MAX_RANGES]:
            label = found[first][:20]
            notes.append(f"{name(first)}{unit}「{md_escape(label)}」" if first == last else f"{name(first)}〜{name(last)}{unit}")
        if len(runs) > _MAX_RANGES:
            notes.append(f"ほか{len(runs) - _MAX_RANGES}か所の{unit[0]}")

    add(first_in_col, cols, get_column_letter, "列")
    add(first_in_row, rows, str, "行目")
    return f"※ Excelでは非表示: {'、'.join(notes)}" if notes else ""


def outside_note(ws, index: WorkbookDrawingIndex) -> str:
    """印刷範囲の外にあるために出力しないセルと画像の位置。なければ空文字列。

    見せないために範囲から外していることもあるため、内容は書かない。
    """
    if not print_area_of(ws):
        return ""
    areas = visible_areas(ws)

    def outside(position: Tuple[int, int]) -> bool:
        return not any(a[0] <= position[0] <= a[2] and a[1] <= position[1] <= a[3] for a in areas)

    cells = getattr(ws, "_cells", None) or {}
    found = [a1_from_rc(*position) for position in sorted(p for p, cell in cells.items() if cell.value is not None) if outside(position)]
    found += [f"{a1_from_rc(*p.cell)}の画像" for p in index.drawing(ws.title).of("picture") if p.cell and outside(p.cell)]
    more = f" ほか{len(found) - _MAX_RANGES}件" if len(found) > _MAX_RANGES else ""
    return f"※ 印刷範囲の外にあるため出力していないセル: {'、'.join(found[:_MAX_RANGES])}{more}" if found else ""


# ----------------------------------------------------------------------
# 条件付き書式
# ----------------------------------------------------------------------

def _format_name(style, theme: List[str]) -> str:
    """条件付き書式の見た目。色と取り消し線だけを対象にする。"""
    fill, font = getattr(style, "fill", None), getattr(style, "font", None)
    names = []
    background = color_name(color_rgb(getattr(fill, "bgColor", None), theme))
    if background:
        names.append(f"背景が{background}")
    foreground = color_name(color_rgb(getattr(font, "color", None), theme), font=True)
    if foreground:
        names.append(f"文字が{foreground}")
    if getattr(font, "strike", None):
        names.append("取り消し線")
    return "、".join(names)


def _condition(rule) -> str:
    formulas = [*(rule.formula or []), "", ""]
    if rule.type == "cellIs":
        return "値が " + _OPERATORS.get(rule.operator or "", "={0} の条件").format(*formulas)
    if rule.type == "expression":
        return f"={formulas[0]} を満たす"
    if rule.type in ("containsText", "notContainsText", "beginsWith", "endsWith") and rule.text:
        return f"「{rule.text}」" + {
            "containsText": "を含む", "notContainsText": "を含まない", "beginsWith": "で始まる", "endsWith": "で終わる",
        }[rule.type]
    return {"duplicateValues": "値が重複", "uniqueValues": "値が重複しない"}.get(rule.type, "")


def _conditional_formats(ws, theme: List[str], areas: List[Area]) -> Optional[Attachment]:
    lines: Dict[str, List[str]] = {}
    for group in getattr(ws, "conditional_formatting", None) or []:
        inside = [
            r.coord for r in group.sqref.ranges
            if any(r.min_row <= a[2] and a[0] <= r.max_row and r.min_col <= a[3] and a[1] <= r.max_col for a in areas)
        ]
        for rule in group.rules if inside else []:
            condition, name = _condition(rule), _format_name(rule.dxf, theme)
            if condition and name:
                lines.setdefault(f"{condition} → {name}", []).extend(inside)
    return Attachment("条件付き書式", _ranges_and_rules(lines)) if lines else None


def describe_settings(
    workbook, sheet: str, index: WorkbookDrawingIndex, opts,
) -> List[Attachment]:
    """入力規則、条件付き書式、ヘッダー・フッターを Markdown にする。"""
    data = _settings_xml(index, sheet)
    parts = []
    try:
        parts.append(_validations(workbook, sheet, data, visible_areas(workbook[sheet]), opts))  # 値のない入力欄も含む
    except (ET.ParseError, ValueError, TypeError) as e:
        warn(f"Failed to read data validations of sheet '{sheet}': {e}")
    parts.append(_conditional_formats(workbook[sheet], theme_colors(workbook), visible_areas(workbook[sheet])))
    parts.append(_header_footer(data))
    return [part for part in parts if part]

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""CSV Markdownと原本のExcelの照合。

- 変換時: append_verification_metadata() が、書き出したファイルを読み直して照合し、結果を末尾に書く
- 単独: ``excel2md-verify`` コマンド、または verify_csv_markdown()

仕様書参照: spec.md §3.2.1、spec_appendix.md §C.7
"""

import argparse
import csv as csv_module
import datetime
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

from openpyxl.styles.numbers import is_timedelta_format
from openpyxl.utils import range_boundaries
from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, from_ISO8601, from_excel

from .cell_utils import format_as_excel, format_date, normalize_numeric_text, normalize_text, shorten_text
from .config import ConversionConfig
from .formula_list import LABEL as FORMULA_LABEL, formula_lines
from .front_matter import (file_hash, recorded_hash, recorded_sheets, set_verified, sheets_section,
                           split_front_matter)
from .original_cells import OriginalSheet, OriginalValue, OriginalWorkbook
from .output import warn
from .strikethrough import LABEL as STRIKETHROUGH_LABEL, strikethrough_note, struck_parts
from .workbook_loader import a1_from_rc, bounding_area, get_print_areas, load_workbook_safe, print_area_ranges
from .workbook_source import workbook_path

Area = Tuple[int, int, int, int]

_SECTION = "\n\n---\n\n## 検証用メタデータ\n\n"
_SETTINGS_LABEL = "- **既定と異なる設定**: "
_SOURCE_CHANGED = "照合したExcelは、変換したときのファイルと異なる（ハッシュ値が、先頭のYAMLと違う）"
_MAX_LISTED = 20

# 出力される値に影響し、照合に必要な設定
_SETTINGS = (
    "no_print_area_mode", "merge_policy", "hyperlink_mode", "strip_whitespace",
    "date_format_override", "date_default_format", "numeric_thousand_sep", "percent_format",
    "currency_symbol", "percent_divide_100", "max_sheet_count", "mermaid_enabled",
    "mermaid_detect_mode", "csv_apply_merge_policy", "csv_normalize_values", "image_extraction",
    "excel_number_format", "locale", "hidden_policy", "value_mode",
    "read_only",  # 使用範囲の求め方が変わる
)

# 省かれる情報の種類と、その説明
_NO_TIME = "日時の時刻を省いたセル{}個: {}（`--excel-number-format` を付けると、Excelの表示どおりに出力する）"
_ROUNDED = "Excelの表示に合わせ、桁や時刻などの一部を省いたセル{}個: {}"


# ----------------------------------------------------------------------
# CSV Markdownの読み取り
# ----------------------------------------------------------------------

def parse_csv_markdown(csv_md_path: str) -> Dict[str, Any]:
    """CSV Markdownのファイルを読む。戻り値は parse_csv_markdown_text() と同じ。"""
    return parse_csv_markdown_text(Path(csv_md_path).read_text(encoding="utf-8"))


def parse_csv_markdown_text(content: str) -> Dict[str, Any]:
    """CSV Markdownから、シートごとのCSVの行と、記録された設定を読む。

    Returns:
        {"sheets": {シート名: [[セルの文字, ...], ...]}, "single": 1シート形式か, "settings": {...},
         "strikethrough": {シート名: 取り消し線の注記}, "formulas": {シート名: 数式の一覧の行},
         "front_matter": 先頭のYAML (なければ空)}
        1シート形式でCSVが見つからない場合、そのシートの行は None
    """
    front_matter, body = split_front_matter(content)
    lines = body.split("\n")
    title = lines[0][2:]
    single = not title.startswith("CSV出力: ")  # シート名に「:」は使えない
    heading = title if single else None
    sheets: Dict[str, Optional[List[List[str]]]] = {title: None} if single else {}
    settings: Dict[str, Any] = {}
    strikethrough: Dict[str, str] = {}
    formulas: Dict[str, List[str]] = {}
    fence, block = None, []
    for line in lines[1:]:
        if fence is not None:
            if line == "```":
                if fence == "```csv" and heading is not None:
                    sheets[heading] = list(csv_module.reader(block))
                elif fence == "```text" and len(formulas.get(heading, ())) == 1:
                    formulas[heading] += block
                fence = None
            else:
                block.append(line)
        elif line.startswith("```"):
            fence, block = line, []
        elif line.startswith("## ") and not single:
            heading = line[3:]
        elif line.startswith(STRIKETHROUGH_LABEL) and sheets.get(heading) is not None:  # 概要の説明文は除く
            strikethrough[heading] = line[len(STRIKETHROUGH_LABEL):]
        elif line.startswith(FORMULA_LABEL) and sheets.get(heading) is not None:
            formulas[heading] = [line[len(FORMULA_LABEL):]]
        elif line.startswith(_SETTINGS_LABEL):
            try:
                settings = json.loads(line[len(_SETTINGS_LABEL):].strip("`"))
            except ValueError:
                warn("Failed to read the settings recorded in the CSV markdown file")
    return {"sheets": sheets, "single": single, "settings": settings, "strikethrough": strikethrough,
            "formulas": formulas, "front_matter": front_matter}


# ----------------------------------------------------------------------
# 照合
# ----------------------------------------------------------------------

def _stored_value(value: OriginalValue, date1904: bool) -> Any:
    """保存されている文字を、数値や日時にしたもの。"""
    if value.kind == "number":
        return float(value.text) if re.search(r"[.eE]", value.text) else int(value.text)
    if value.kind == "date":
        date = from_ISO8601(value.text) if value.is_iso else from_excel(
            float(value.text), MAC_EPOCH if date1904 else WINDOWS_EPOCH,
            timedelta=is_timedelta_format(value.number_format))
        return datetime.datetime.combine(date, datetime.time()) if type(date) is datetime.date else date
    return value.text.replace("x005F_", "") if value.kind == "string" else value.text


def _expected_text(value: OriginalValue, opts: Dict[str, Any], date1904: bool) -> Tuple[str, Optional[str]]:
    """設定に従って変換したときの文字と、省かれる情報の種類 (なければ None)。"""
    try:
        stored = _stored_value(value, date1904)
    except (ValueError, OverflowError):
        # 日付にできない数値。変換と同じく、整数なら整数の書き方にする (workbook_loader._restore_replaced_values)
        try:
            number = float(value.text)
        except ValueError:
            return value.text, None
        return (str(int(number)) if number.is_integer() else value.text), None
    omitted = None
    shown = None
    if opts["excel_number_format"] and value.kind in ("number", "date", "string", "boolean"):
        shown = format_as_excel(stored == "True" if value.kind == "boolean" else stored, value.number_format, opts, MAC_EPOCH if date1904 else WINDOWS_EPOCH)
    if shown is not None:
        text = shown.text
        omitted = None if shown.is_exact else _ROUNDED
    elif isinstance(stored, datetime.datetime):
        text = format_date(stored, opts)
        midnight = datetime.datetime.combine(stored, datetime.time())
        if stored != midnight and text == format_date(midnight, opts):
            omitted = _NO_TIME
    elif value.kind == "date":
        text = str(stored)
    else:
        text = stored if value.kind == "string" else value.text
    text = normalize_text(text, opts)
    if opts["csv_normalize_values"]:
        text = normalize_numeric_text(text, opts)
    return re.sub("\r\n|\r|\n", " ", text), omitted


# 制御文字を表す `_x000D_` の形の書き方。`_x005F_` は、文字の `_` を表す
_ESCAPED_CHARACTER = re.compile(r"_x(?!005[Ff])[0-9A-Fa-f]{4}_")


def _same(value: OriginalValue, expected: str, actual: str) -> bool:
    if actual == expected:
        return True
    if value.kind != "number" or expected != value.text:
        return False
    # 許容誤差は設けない。同じ数値なら、書き方が違っても float にすると等しくなる。
    # 全角の数字などは float() が受け付けるため、先に除く
    if not actual.isascii():
        return False
    try:
        return float(actual) == float(value.text)
    except ValueError:
        return False


def _is_linked(value: Optional[OriginalValue], expected: str, actual: str, link: str) -> bool:
    """`文字 (リンク先)` または `[文字](リンク先)` の形で、文字とリンク先が原本と同じか。"""
    link = re.sub("\r\n|\r|\n", " ", link)
    for start, end in (("", f" ({link})"), ("[", f"]({link.lstrip('→')})")):
        if actual.startswith(start) and actual.endswith(end) and len(actual) >= len(start) + len(end):
            text = actual[len(start):-len(end)]
            if text == expected or (value is not None and _same(value, expected, text)):
                return True
    return not expected and actual == f"({link})"


def _image_texts(actual: str) -> Optional[str]:
    """画像リンクの代替文字。画像リンクでなければ None。"""
    # リンク先の空白は半角だけを除く。全角スペースなどは、ファイル名やシート名にそのまま入る
    match = re.match(r"!\[(.*?)\]\([^()\x00-\x20]+\)(?= !\[|$)", actual)
    return match[1] if match else None


def compare_sheet(original: OriginalSheet, rows: Optional[List[List[str]]], area: Area,
                  opts: Dict[str, Any], date1904: bool = False, strikethrough: str = "",
                  formulas: Sequence[str] = ()) -> Dict[str, Any]:
    """1つのシートのCSVを、原本のセルの値と照合する。

    Args:
        rows: CSVの行。出力にシートが無ければ None
        area: 出力するはずのセル範囲。1から始まる (最小行, 最小列, 最大行, 最大列)
        strikethrough: CSVの後に書かれた、取り消し線の注記
        formulas: CSVの後に書かれた、数式の一覧の行
    """
    top, left, bottom, right = area
    excel_size = (bottom - top + 1, right - left + 1)
    csv_size = (len(rows), max((len(r) for r in rows), default=0)) if rows is not None else (0, 0)
    errors: List[str] = []
    notes: List[str] = []
    checked = 0
    omissions: Dict[str, List[Tuple[int, int]]] = {}

    values = original.values
    if opts["value_mode"] == "formula":
        values = {cell: OriginalValue("string", v.formula, pieces=[(v.formula, True)] if v.pieces else [])
                  if v.formula else v for cell, v in values.items()}
    inside = {cell: v for cell, v in values.items()
              if top <= cell[0] <= bottom and left <= cell[1] <= right}
    if rows is None:
        errors.append("シートが出力されていない")
    elif csv_size != excel_size or any(len(r) != excel_size[1] for r in rows):
        errors.append(f"原本は{excel_size[0]}行{excel_size[1]}列、CSVは{csv_size[0]}行{csv_size[1]}列")
    if original.print_area is None:
        outside = [cell for cell, v in original.values.items() if cell not in inside and v.text.strip()]
        if outside:
            errors.append(f"出力範囲に入っていない値がある: {_list(outside)}")

    hidden = _hidden_cells(original, area)
    is_excluded = opts["hidden_policy"] == "exclude"
    hidden_values: List[Tuple[int, int]] = []
    image_links: List[str] = []
    struck: Dict[Tuple[int, int], List[str]] = {}
    spread = opts["csv_apply_merge_policy"] and opts["merge_policy"] != "top_left_only"
    for r, row in enumerate(rows or []):
        for c, actual in enumerate(row):
            cell = (top + r, left + c)
            value = inside.get(cell)
            link = original.links.get(cell)
            corner = original.merged.get(cell)
            if corner is not None and corner != cell:
                # 結合範囲の左上以外。左上が出力範囲の外なら空のまま
                value = inside.get(corner) if spread else None
                if not link and spread and corner[0] >= top and corner[1] >= left:
                    link = original.links.get(corner)
            if cell in hidden:
                if value is not None and value.text.strip() and corner in (None, cell):
                    hidden_values.append(cell)
                if is_excluded:
                    value, link = None, None
            expected, omitted = "", None
            if value is not None and value.kind != "missing":
                expected, omitted = _expected_text(value, opts, date1904)
            checked += bool(expected)
            if omitted:
                omissions.setdefault(omitted, []).append(cell)
            if value is not None and expected.strip():
                parts = struck_parts(value.pieces, opts)
                if parts is not None:
                    struck[cell] = parts

            where = a1_from_rc(*cell)
            if value is not None and value.kind == "missing":
                errors.append(f"{where}: 数式の計算結果が原本に保存されていないため、値を出力できない")
                continue
            if cell in original.images and opts["image_extraction"]:
                if link and opts["hyperlink_mode"] != "text_only" and corner in (None, cell):
                    image_links.append(f"{where}（{link}）")
                # 代替文字は、結合の値の繰り返しも、数値の書き方の設定も適用しない
                own = value if corner in (None, cell) and value is not None and value.kind != "missing" else None
                expected = _expected_text(own, {**opts, "csv_normalize_values": False}, date1904)[0].strip() if own else ""
                alt = _image_texts(actual)
                if alt is None:
                    errors.append(f"{where}: 画像のリンクがない")
                elif expected and not _same(own, expected, alt):
                    errors.append(f"{where}: 原本「{shorten_text(expected)}」、CSV「{shorten_text(actual)}」")
                continue
            if link and opts["hyperlink_mode"] != "text_only":
                if _is_linked(value, expected, actual, link):
                    continue
                if _same(value, expected, actual) if value is not None else not actual:
                    if actual or corner in (None, cell):
                        errors.append(f"{where}: リンク先が出力されていない「{shorten_text(actual)}」")
                    continue
            if value is None:
                if actual:
                    errors.append(f"{where}: 原本は空、CSV「{shorten_text(actual)}」")
            elif not _same(value, expected, actual):
                shown = f"CSV「{shorten_text(actual)}」" if actual else "CSVは空"
                errors.append(f"{where}: 原本「{shorten_text(expected)}」、{shown}")

    expected_note = strikethrough_note(struck, area)
    if rows is not None and strikethrough != expected_note:
        errors.append(f"取り消し線の注記が違う: 原本「{shorten_text(expected_note, 200)}」、"
                      f"CSV「{shorten_text(strikethrough, 200)}」")

    expected_formulas = {} if opts["value_mode"] != "both" else {
        cell: v.formula for cell, v in inside.items()
        if v.formula and not (is_excluded and cell in hidden) and original.merged.get(cell, cell) == cell}
    if rows is not None:
        errors += _formula_errors(formula_lines(expected_formulas, area), list(formulas))

    notes += [text.format(len(cells), _list(cells)) for text, cells in omissions.items()]
    if hidden_values:
        notes.append(f"非表示の行と列にある値{len(hidden_values)}個: {_list(hidden_values)}" if is_excluded else
                     f"行と列が非表示に設定されていること（値{len(hidden_values)}個は出力している）: {_list(hidden_values)}")
    if original.is_hidden:
        notes.append("シートが非表示に設定されていること（値は出力している）")
    escaped = [cell for cell, v in sorted(inside.items())
               if v.kind == "string" and _ESCAPED_CHARACTER.search(v.text) and not (is_excluded and cell in hidden)]
    if escaped:
        notes.append(f"改行などを表す `_x000D_` の形の文字をそのまま出力しているセル{len(escaped)}個"
                     f"（Excelの画面には表示されない）: {_list(escaped)}")
    raised = [f"{a1_from_rc(*cell)}の" + "".join(f"「{shorten_text(text)}」（{kind}）" for text, kind in v.raised)
              for cell, v in sorted(inside.items()) if v.raised and not (is_excluded and cell in hidden)]
    if raised:
        rest = len(raised) - _MAX_LISTED
        notes.append(f"上付きと下付きの書式{len(raised)}個（値は普通の文字で出力している）: {'、'.join(raised[:_MAX_LISTED])}"
                     + (f" ほか{rest}個" if rest > 0 else ""))
    if original.headers:
        notes.append(f"印刷するヘッダーとフッター: {'、'.join(f'「{shorten_text(text, 100)}」' for text in original.headers)}")
    if original.shape_count and not (opts["mermaid_enabled"] and opts["mermaid_detect_mode"] == "shapes"):
        notes.append(f"図形と線{original.shape_count}個（`--mermaid-enabled` を付けると出力する）")
    if original.chart_count:
        notes.append(f"グラフなど{original.chart_count}個")
    if original.comment_count:
        notes.append(f"コメント{original.comment_count}個")
    if image_links:
        notes.append(f"画像のあるセルのリンク先{len(image_links)}個: {'、'.join(image_links)}")
    if original.unplaced_image_count:
        notes.append(f"置き場所がセルで決まっていない画像{original.unplaced_image_count}個")
    if original.images and not opts["image_extraction"]:
        notes.append(f"画像のあるセル{len(original.images)}個: {_list(sorted(original.images))}")
    ranges = print_area_ranges(original.print_area) if original.print_area else []
    if ranges is None:
        notes.append(f"印刷領域の設定 `{original.print_area}` を読めないため、範囲が原本と異なる場合がある")
    elif ranges and not any(_overlaps(range_boundaries(text), area) for text in ranges):
        notes.append(f"印刷領域 `{original.print_area}` にセルがないため、シートの使用範囲を出力していること")

    def size(numbers):
        return {"name": original.name, "rows": numbers[0], "cols": numbers[1]}
    return {
        "name": original.name,
        "status": "FAILED" if errors else "OK",
        "excel": {**size(excel_size), "range": f"{a1_from_rc(top, left)}:{a1_from_rc(bottom, right)}"},
        "csv": size(csv_size),
        "checked_values": checked,
        "errors": errors,
        "notes": notes,
    }


def _overlaps(boundaries: Area, area: Area) -> bool:
    """boundaries は (最小列, 最小行, 最大列, 最大行)、area は (最小行, 最小列, 最大行, 最大列)。"""
    return boundaries[0] <= area[3] and boundaries[2] >= area[1] and boundaries[1] <= area[2] and boundaries[3] >= area[0]


def _formula_errors(expected: List[str], actual: List[str]) -> List[str]:
    if expected == actual:
        return []
    listed = [dict(line.partition(": ")[::2] for line in lines[1:]) for lines in (expected, actual)]
    errors = []
    for address in {**listed[0], **listed[1]}:
        if listed[0].get(address) != listed[1].get(address):
            original, output = (f"「{shorten_text(lines[address])}」" if address in lines else "なし" for lines in listed)
            errors.append(f"{address}の数式が違う: 原本{original}、出力{output}")
    return errors or ["数式の一覧の件数、並び、または左上のセルの番地が違う"]


def _hidden_cells(original: OriginalSheet, area: Area) -> Set[Tuple[int, int]]:
    """空にして出力するセル。結合範囲の左上は、範囲がすべて隠れている場合だけ含む。"""
    top, left, bottom, right = area
    hidden = {(r, c) for r in range(top, bottom + 1) for c in range(left, right + 1)
              if r in original.hidden_rows or c in original.hidden_columns}
    merged: Dict[Tuple[int, int], List[Tuple[int, int]]] = {}
    for cell, corner in original.merged.items():
        merged.setdefault(corner, []).append(cell)
    for corner, cells in merged.items():
        if not ({r for r, _ in cells} <= original.hidden_rows or {c for _, c in cells} <= original.hidden_columns):
            hidden.discard(corner)
    return hidden


def _list(cells) -> str:
    cells = list(cells)
    rest = len(cells) - _MAX_LISTED
    return "、".join(a1_from_rc(*c) for c in cells[:_MAX_LISTED]) + (f" ほか{rest}個" if rest > 0 else "")


def _compare(excel_path, content: str, areas: Dict[str, Area], opts: Dict[str, Any]) -> Dict[str, Any]:
    """content は CSV Markdown の内容、areas は、出力するはずのシートの名前と範囲。"""
    output = parse_csv_markdown_text(content)
    parsed = output["sheets"]
    with OriginalWorkbook(excel_path) as workbook:
        sheets = [compare_sheet(workbook.sheet(name), parsed.get(name), area, opts, workbook.date1904,
                                output["strikethrough"].get(name, ""), output["formulas"].get(name, ()))
                  for name, area in areas.items()]
    errors = [f"シート「{s['name']}」 {error}" for s in sheets for error in s["errors"]]
    errors += [f"シート「{name}」 出力の対象ではないシートがCSVにある" for name in parsed if name not in areas]
    front = output["front_matter"]
    if front and recorded_sheets(front) != sheets_section({n: a for n, a in areas.items() if parsed.get(n) is not None}):
        errors.append("先頭のYAMLにあるシートの名前か範囲が違う")
    settings = {name: opts[name] for name in _SETTINGS if opts[name] != _default_opts()[name]}
    return {
        "excel": {"filename": workbook_path(excel_path).name, "sheet_count": len(sheets), "sheets": [s["excel"] for s in sheets]},
        "csv_output": {"sheet_count": sum(rows is not None for rows in parsed.values()),
                       "sheets": [s["csv"] for s in sheets if parsed.get(s["name"]) is not None]},
        "sheets": sheets,
        "settings": settings,
        "source_changed": bool(front) and recorded_hash(front) != file_hash(excel_path),
        "validation": {
            "status": "FAILED" if errors else "OK",
            "errors": errors,
            "notes": [f"シート「{s['name']}」 {note}" for s in sheets for note in s["notes"]],
        },
    }


def _default_opts() -> Dict[str, Any]:
    return ConversionConfig().to_opts_dict()


# ----------------------------------------------------------------------
# 結果の書き込み
# ----------------------------------------------------------------------

def update_metadata_section(csv_md_path: str, result: Dict[str, Any], excel_filename: Optional[str] = None) -> None:
    """照合の結果を、CSV Markdownの末尾の「検証用メタデータ」に書く。既にあれば置き換える。"""
    path = Path(csv_md_path)
    path.write_text(_with_metadata(path.read_text(encoding="utf-8"), result, path.name, excel_filename), encoding="utf-8")


def _with_metadata(content: str, result: Dict[str, Any], output_name: str, excel_filename: Optional[str] = None) -> str:
    """「検証用メタデータ」を加えた (既にあれば置き換えた) CSV Markdownの内容。"""
    start = content.rfind(_SECTION)
    # 同じ名前のシートの見出しと区別するため、直後の項目まで確かめる
    if start >= 0 and content.startswith("- **生成日時**: ", start + len(_SECTION)):
        content = content[:start]
    front, content = split_front_matter(content)

    lines = [
        f"- **生成日時**: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- **元Excelファイル**: {excel_filename or result['excel']['filename']}",
        f"- **CSVマークダウンファイル**: {output_name}",
        "- **CSVモード**: csv_markdown",
        "- **検証方法**: CSVの全セルを、原本のExcelに保存されている値と照合",
    ]
    if result["settings"]:
        lines.append(f"{_SETTINGS_LABEL}`{json.dumps(result['settings'], ensure_ascii=False)}`")
    if result["source_changed"]:
        lines.append(f"- **原本の変更**: {_SOURCE_CHANGED}")
    total_cells = 0
    for sheet in result["sheets"]:
        excel, output = sheet["excel"], sheet["csv"]
        cells = excel["rows"] * excel["cols"]
        total_cells += cells
        lines += [
            "", f"### シート: {sheet['name']}", "",
            f"- **Excel範囲**: {excel['range']}",
            f"- **Excel行数**: {excel['rows']}",
            f"- **Excel列数**: {excel['cols']}",
            f"- **CSV行数**: {output['rows']}",
            f"- **CSV列数**: {output['cols']}",
            f"- **セル総数**: {cells}",
            f"- **照合した値**: {sheet['checked_values']}",
            f"- **ステータス**: {sheet['status']}",
        ]
        lines += [f"- **エラー**: {error}" for error in sheet["errors"][:_MAX_LISTED]]
        rest = len(sheet["errors"]) - _MAX_LISTED
        if rest > 0:
            lines.append(f"- **エラー**: ほか{rest}件（`excel2md-verify` ですべて表示）")
        lines += [f"- **出力していない情報**: {note}" for note in sheet["notes"]]
    lines += [
        "", "### 全体の検証結果", "",
        f"- **総セル数**: {total_cells}",
        f"- **照合した値**: {sum(s['checked_values'] for s in result['sheets'])}",
        f"- **エラー数**: {len(result['validation']['errors'])}",
        f"- **検証ステータス**: {result['validation']['status']}",
    ]
    return set_verified(front, result) + content.rstrip() + _SECTION + "\n".join(lines) + "\n"


def append_verification_metadata(csv_md_path: str, excel_path: str, areas: Dict[str, Area],
                                 opts: Dict[str, Any], excel_filename: Optional[str] = None) -> Dict[str, Any]:
    """変換の直後に、書き出したファイルを原本と照合して結果を書く。

    Args:
        areas: 出力するはずのシートの名前と範囲
        opts: 変換に使った設定
    """
    path = Path(csv_md_path)
    content, result = verify_content(path.read_text(encoding="utf-8"), excel_path, areas, opts, path.name, excel_filename, csv_md_path)
    path.write_text(content, encoding="utf-8")
    return result


def verify_content(content: str, excel_path, areas: Dict[str, Area], opts: Dict[str, Any], output_name: str,
                   excel_filename: Optional[str] = None, shown_path: Optional[str] = None) -> Tuple[str, Dict[str, Any]]:
    """CSV Markdownの内容を原本と照合し、「検証用メタデータ」を加えた内容と、照合の結果を返す。

    Args:
        output_name: 「CSVマークダウンファイル」に書く名前
        shown_path: 警告に書く出力先 (省略時は output_name)
    """
    result = _compare(excel_path, content, areas, {**_default_opts(), **opts})
    errors = result["validation"]["errors"]
    if errors:
        warn(f"CSV markdown does not match the original Excel file ({len(errors)} errors): {shown_path or output_name}")
        for error in errors[:_MAX_LISTED]:
            warn(f"  {error}")
    return _with_metadata(content, result, output_name, excel_filename), result


# ----------------------------------------------------------------------
# 単独での実行
# ----------------------------------------------------------------------

def _expected_areas(excel_path: str, opts: Dict[str, Any]) -> Dict[str, Area]:
    workbook = load_workbook_safe(excel_path, read_only=opts["read_only"])
    areas = {}
    with OriginalWorkbook(excel_path) as original:
        for number, name in enumerate(workbook.sheetnames, start=1):
            if opts["max_sheet_count"] and number > opts["max_sheet_count"]:
                break
            if name not in original.sheet_names:
                continue
            images = original.sheet(name).images if opts["image_extraction"] else ()
            found = get_print_areas(workbook[name], opts["no_print_area_mode"], images)
            if found:
                areas[name] = bounding_area(found)
    workbook.close()
    return areas


def verify_csv_markdown(excel_path: str, csv_markdown_path: str, config: Optional[Dict] = None) -> Dict[str, Any]:
    """CSV Markdownを原本のExcelと照合する。

    Args:
        config: 変換に使った設定 (ConversionConfig と同じ名前)。省略した項目は、
                ファイルに記録された設定、既定値の順に使う

    Returns:
        {"excel": {...}, "csv_output": {...}, "sheets": [...], "settings": {...},
         "source_changed": 変換したときのExcelと違うファイルか (先頭のYAMLがある場合だけ分かる),
         "validation": {"status": "OK" または "FAILED", "errors": [...], "notes": [...]}}
    """
    parsed = parse_csv_markdown(csv_markdown_path)
    settings = {**parsed["settings"], **(config or {})}
    unknown = [name for name in settings if name not in ConversionConfig.__dataclass_fields__]
    if unknown:
        warn(f"Unknown settings are ignored: {', '.join(unknown)}")
    opts = ConversionConfig(**{k: v for k, v in settings.items() if k not in unknown}).to_opts_dict()
    areas = _expected_areas(excel_path, opts)
    if parsed["single"] and Path(csv_markdown_path).name != f"{Path(excel_path).stem}_csv.md":
        # シートごとに分けたファイルでは、そのシートだけを照合する
        areas = {name: area for name, area in areas.items() if name in parsed["sheets"]}
    return _compare(excel_path, Path(csv_markdown_path).read_text(encoding="utf-8"), areas, opts)


def main():
    """CLI entry point for standalone mode."""
    parser = argparse.ArgumentParser(description="Verify CSV markdown file against Excel source")
    parser.add_argument("excel_file", help="Path to source Excel file")
    parser.add_argument("csv_markdown_file", help="Path to CSV markdown file")
    parser.add_argument("--update-metadata", action="store_true",
                        help="Write validation results to metadata section in CSV markdown file")
    parser.add_argument("--verbose", action="store_true", help="Show detailed validation output")
    parser.add_argument("--config", default=None, help="Path to config file (YAML format, optional)")
    args = parser.parse_args()

    for label, path in (("Excel", args.excel_file), ("CSV markdown", args.csv_markdown_file)):
        if not Path(path).exists():
            print(f"Error: {label} file not found: {path}", file=sys.stderr)
            sys.exit(2)

    config = {}
    if args.config:
        try:
            import yaml
        except ImportError:
            print("Warning: PyYAML not installed, config file will be ignored", file=sys.stderr)
        else:
            try:
                config = yaml.safe_load(Path(args.config).read_text(encoding="utf-8")) or {}
            except Exception as e:
                print(f"Error loading config file: {e}", file=sys.stderr)
                sys.exit(2)

    try:
        result = verify_csv_markdown(args.excel_file, args.csv_markdown_file, config)
        validation = result["validation"]
        print(f"Validation status: {validation['status']}")
        for error in validation["errors"]:
            print(f"  {error}")
        if result["source_changed"]:
            print(f"  原本の変更: {_SOURCE_CHANGED}")
        for note in validation["notes"]:
            print(f"  出力していない情報: {note}")
        if args.verbose:
            print(json.dumps(result, ensure_ascii=False, indent=2))
        if args.update_metadata:
            update_metadata_section(args.csv_markdown_file, result)
            print(f"Metadata section updated in: {args.csv_markdown_file}")
    except Exception as e:
        print(f"Error during verification: {e}", file=sys.stderr)
        sys.exit(2)
    sys.exit(0 if validation["status"] == "OK" else 1)


if __name__ == "__main__":
    main()

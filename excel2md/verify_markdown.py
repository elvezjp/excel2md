# -*- coding: utf-8 -*-
"""変換した Markdown に、元のブックの内容が残っているかを検証する (excel2md-verify)。

仕様書参照: §3.3 出力の検証

セルの値と図形の文字をブックから読み直し、出力の同じシートの部分にあるかを調べる。
レイアウトの解析と Markdown の生成は使わないため、そこでの欠落を見つけられる。
"""

import argparse
import json
import re
import sys
from collections import Counter
from dataclasses import fields
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union
from urllib.parse import unquote

from .cell_utils import cell_display_value, normalize_numeric_text
from .cli import build_argparser
from .config import ConversionConfig
from .csv_metadata import replace_metadata_section, size_errors
from .drawing_index import WorkbookDrawingIndex
from .exceptions import ExcelConversionError
from .markdown_text import Document, Section, read_markdown, squeeze, strip_markup
from .runner import fill_values, sheet_areas, visible_sheets, visible_size
from .table_detection import collect_hidden
from .workbook_loader import a1_from_rc, bounding_area, coords_to_excel_range, load_workbook_safe

_BULLET = re.compile(r"^[・･•●○◎◦▪➢\-‐–*＊]\s*")

# 1枚のシートに挙げる、見つからない値の最大件数
_MAX_LISTED = 20

Item = Tuple[str, str]  # 位置, 値


# ----------------------------------------------------------------------
# ブックの内容
# ----------------------------------------------------------------------

def _cell_items(ws, areas, opts) -> List[Item]:
    """出力されるはずのセルの値。結合セルは、一部でも表示されていれば含める。"""
    hidden_rows, hidden_cols = collect_hidden(ws) if opts["hidden_policy"] == "exclude" else (set(), set())
    ends = {(r.min_row, r.min_col): (r.max_row, r.max_col) for r in ws.merged_cells.ranges}
    normalize = opts["csv_normalize_values"] or not opts["csv_markdown_enabled"]
    items = []
    for (row, col), cell in sorted(ws._cells.items()):
        if cell.value is None or not any(a[0] <= row <= a[2] and a[1] <= col <= a[3] for a in areas):
            continue
        bottom, right = ends.get((row, col), (row, col))
        if all(r in hidden_rows for r in range(row, bottom + 1)) or all(c in hidden_cols for c in range(col, right + 1)):
            continue
        text = cell_display_value(cell, opts)
        text = squeeze(normalize_numeric_text(text, opts) if normalize else text)
        if text:
            items.append((a1_from_rc(row, col), text))
    return items


def _read_workbook(path: Path, config: ConversionConfig, is_csv: bool) -> Dict[str, Dict[str, Any]]:
    """シート名 → 出力されるはずの内容。"""
    opts = {**config.to_opts_dict(), "csv_markdown_enabled": is_csv}
    workbook = load_workbook_safe(str(path), max_uncompressed_mb=config.max_uncompressed_mb)
    sheets: Dict[str, Dict[str, Any]] = {}
    try:
        with WorkbookDrawingIndex(str(path)) as index:
            names = visible_sheets(workbook, config)
            names = names[:config.max_sheet_count] if config.max_sheet_count else names
            fill_values(workbook, names, index, config, lambda: str(path))
            for name in names:
                ws = workbook[name]
                shapes = [
                    (f"図形 {a1_from_rc(*shape.cell)}" if shape.cell else "図形", squeeze(shape.text))
                    for shape in index.drawing(name).of("shape") if shape.text.strip()
                ]
                sheet: Dict[str, Any] = {"name": name, "cells": [], "shapes": shapes, "rows": None}
                if hasattr(ws, "iter_rows"):  # グラフシートはセルを持たない
                    areas, _ = sheet_areas(ws, index, config)
                    if areas:
                        area = bounding_area(areas)
                        sheet["rows"], sheet["cols"] = visible_size(ws, area, config)
                        sheet["range"] = coords_to_excel_range(*area)
                        sheet["cells"] = _cell_items(ws, areas, opts)
                    elif is_csv:
                        continue  # CSV Markdown には、印刷領域のないシートを含めない設定
                sheets[name.strip()] = sheet
    finally:
        workbook.close()
    return sheets


# ----------------------------------------------------------------------
# 照合
# ----------------------------------------------------------------------

def _pattern(value: str) -> "re.Pattern[str]":
    """「1」が「10」の一部に一致しないよう、英数字の端では語の区切りを求める。"""
    before = r"(?<![0-9A-Za-z])(?<![0-9][.,])" if re.match(r"[0-9A-Za-z]", value) else ""
    after = r"(?![0-9A-Za-z])(?![.,][0-9])" if re.search(r"[0-9A-Za-z]$", value) else ""
    return re.compile(before + re.escape(value) + after)


def find_missing(items: Sequence[Item], texts: Sequence[str], bullets: int = 0) -> List[Item]:
    """texts に見つからない値。同じ値が複数あれば、その数だけあることを求める。bullets は箇条書きの項目の数。"""
    exact = Counter(texts)
    rest = []
    for place, value in items:
        for candidate in (value, _BULLET.sub("", value), strip_markup(value)):
            if candidate and exact[candidate]:
                exact[candidate] -= 1
                break
        else:
            rest.append((place, value))
    if not rest:
        return []

    # 升目や行の一部になった値 (まとめた見出し、1行に並べた項目など) を、長いものから探す
    remaining = "\n".join(text for text, count in exact.items() for _ in range(count))
    missing = []
    for place, value in sorted(rest, key=lambda item: -len(item[1])):
        for candidate in (value, _BULLET.sub("", value), strip_markup(value)):
            if candidate:
                remaining, found = _pattern(candidate).subn("\n", remaining, count=1)
                if found:
                    break
        else:
            if not _BULLET.sub("", value) and bullets:
                bullets -= 1  # 記号だけのセルは「- 」になる
                continue
            missing.append((place, value))
    if not missing:
        return []

    # 「1.概要」が「1. 概要」になるような、空白の違いを除いて比べる
    unspaced = re.sub(r"[ \n]+", "", remaining)
    result = []
    for place, value in missing:
        text = _BULLET.sub("", value).replace(" ", "")
        if text and not re.fullmatch(r"[0-9A-Za-z.,%]{1,3}", text) and text in unspaced:
            unspaced = unspaced.replace(text, "", 1)
        else:
            result.append((place, value))
    order = {place: n for n, (place, _) in enumerate(items)}
    return sorted(result, key=lambda item: order[item[0]])


def _short(value: str) -> str:
    return value if len(value) <= 40 else value[:40] + "…"


def _sheet_errors(sheet: Dict[str, Any], section: Section, document: Document, directory: Path) -> List[str]:
    errors = []
    if document.is_csv and sheet["rows"] is not None:
        rows = section.csv_rows or []
        errors += size_errors(sheet, {"rows": len(rows), "cols": max((len(row) for row in rows), default=0)})
    if document.is_csv:
        missing = find_missing(sheet["cells"], section.csv_texts) + find_missing(sheet["shapes"], section.texts, section.bullets)
    else:
        missing = find_missing(sheet["cells"] + sheet["shapes"], section.texts, section.bullets)
    if missing:
        listed = ", ".join(f"{place}「{_short(value)}」" for place, value in missing[:_MAX_LISTED])
        errors.append(f"{len(missing)} value(s) not found in the Markdown: {listed}{', ...' if len(missing) > _MAX_LISTED else ''}")
        if section.is_truncated:
            errors.append("A table was cut off by the limit of --max-cells-per-table")
    for path in dict.fromkeys(section.images):
        if not re.match(r"[a-z][a-z0-9+.-]*:|/", path, re.IGNORECASE) and not (directory / unquote(path)).is_file():
            errors.append(f"Image file not found: {unquote(path)}")
    return errors


def verify_markdown(
    excel_path: Union[str, Path], markdown_path: Union[str, Path, Sequence[Union[str, Path]]],
    config: Union[ConversionConfig, Dict[str, Any], None] = None,
) -> Dict[str, Any]:
    """Markdown に、元のブックの内容が残っているかを検証する。

    Args:
        excel_path: 元のブック
        markdown_path: 標準 Markdown か CSV Markdown のファイル。シート分割した出力は、リストで渡すと
            全部のシートがそろっているかも調べる。1つだけなら、そのシートだけを調べる
        config: 変換したときの設定 (ConversionConfig か、その項目の辞書)

    Returns:
        {"excel": {"filename", "sheet_count", "sheets"}, "csv_output": {"sheet_count", "sheets"},
         "validation": {"status": "OK" か "FAILED", "errors": [...], "skipped": [調べていないシート]}}
    """
    if not isinstance(config, ConversionConfig):
        config = ConversionConfig(**(config or {}))
    excel_path = Path(excel_path)
    paths = [Path(p) for p in ([markdown_path] if isinstance(markdown_path, (str, Path)) else markdown_path)]
    contents = [path.read_text(encoding="utf-8") for path in paths]
    unescape = config.markdown_escape_level != "minimal"

    # シート名は、ブックを読むまで分からない。形式の判定には影響しない
    is_csv = any(read_markdown(content, ()).is_csv for content in contents)
    sheets = _read_workbook(excel_path, config, is_csv)
    documents = [read_markdown(content, sheets, unescape) for content in contents]

    errors = []
    outputs: List[Dict[str, Any]] = []
    checked = set()
    for path, document in zip(paths, documents):
        for section in document.sections:
            sheet = sheets.get(section.name)
            if sheet is None:
                if section.texts != ["（シート数上限によりスキップ）"]:
                    errors.append(f"Sheet '{section.name}' exists in the Markdown but not in Excel")
                continue
            checked.add(section.name)
            errors += [f"Sheet '{section.name}': {error}" for error in _sheet_errors(sheet, section, document, path.parent)]
            output: Dict[str, Any] = {"name": section.name}
            if section.csv_rows is not None:
                output["rows"] = len(section.csv_rows)
                output["cols"] = max((len(row) for row in section.csv_rows), default=0)
            outputs.append(output)
    unchecked = [name for name in sheets if name not in checked]
    partial = len(documents) == 1 and documents[0].is_single and bool(checked)
    if not partial:
        errors += [f"Sheet '{name}' exists in Excel but not in the Markdown" for name in unchecked]

    summary = []
    for name, sheet in sheets.items():
        if name in checked or not partial:
            entry = {key: value for key, value in sheet.items() if key not in ("cells", "shapes") and value is not None}
            summary.append({**entry, "values": len(sheet["cells"]) + len(sheet["shapes"])})
    return {
        "excel": {"filename": excel_path.name, "sheet_count": len(summary), "sheets": summary},
        "csv_output": {"sheet_count": len(outputs), "sheets": outputs},
        "validation": {
            "status": "FAILED" if errors else "OK", "errors": errors, "skipped": unchecked if partial else [],
        },
    }


# ----------------------------------------------------------------------
# コマンド
# ----------------------------------------------------------------------

def _load_config(path: str) -> Dict[str, Any]:
    """YAML か JSON の設定ファイル。"""
    text = Path(path).read_text(encoding="utf-8")
    try:
        import yaml
    except ImportError:
        try:
            values = json.loads(text)
        except ValueError:
            raise ValueError("install PyYAML to read a YAML config file, or write it as JSON") from None
    else:
        values = yaml.safe_load(text)
    if values is None:
        return {}
    if not isinstance(values, dict):
        raise ValueError("the config file must contain option names and values")
    unknown = set(values) - {f.name for f in fields(ConversionConfig)}
    if unknown:
        raise ValueError(f"unknown option(s) in the config file: {', '.join(sorted(map(str, unknown)))}")
    return values


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel2md-verify",
        usage="%(prog)s [options] excel_file markdown_file [markdown_file ...] [excel2md options]",
        description="Check that the cell values and the text in shapes of a workbook are in the Markdown made from it.",
        epilog=(
            "Give the excel2md options used for the conversion, such as --hidden-policy exclude, as they are.\n"
            "Exit code: 0 all found, 1 something is missing, 2 the check could not be run."
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter, allow_abbrev=False,
    )
    parser.add_argument("excel_file", help="path to the source workbook")
    parser.add_argument("markdown_file", nargs="+", help="Markdown made by excel2md; give every file of --split-by-sheet to check all sheets")
    parser.add_argument("--update-metadata", action="store_true", help="write the result to the metadata section (CSV Markdown only)")
    parser.add_argument("--verbose", action="store_true", help="show the result as JSON")
    parser.add_argument("--config", help="YAML or JSON file with the options used for the conversion")
    return parser


def _config_from(args: argparse.Namespace, options: List[str], parser: argparse.ArgumentParser) -> ConversionConfig:
    converter = build_argparser()
    converter.error = parser.error  # type: ignore[method-assign]
    given = ConversionConfig.from_args(converter.parse_args([args.excel_file, *options]))
    default = ConversionConfig()
    changed = {f.name: getattr(given, f.name) for f in fields(given) if getattr(given, f.name) != getattr(default, f.name)}
    return ConversionConfig(**{**(_load_config(args.config) if args.config else {}), **changed})


def main(argv: Optional[Sequence[str]] = None) -> None:
    parser = _parser()
    args, options = parser.parse_known_args(argv)
    try:
        result = verify_markdown(args.excel_file, args.markdown_file, _config_from(args, options, parser))
        if args.update_metadata:
            for path in map(Path, args.markdown_file):
                content = path.read_text(encoding="utf-8")
                if not read_markdown(content, ()).is_csv:
                    raise ValueError("--update-metadata is only for CSV Markdown")
                path.write_text(replace_metadata_section(content, result, path.name), encoding="utf-8")
    except (OSError, ValueError, TypeError, ExcelConversionError) as e:
        print(f"[ERROR] {e}", file=sys.stderr)
        sys.exit(2)

    validation = result["validation"]
    if args.verbose:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    print(f"Validation status: {validation['status']}")
    for error in validation["errors"]:
        print(f"- {error}")
    if validation["skipped"]:
        print(f"Not checked (not in this file): {', '.join(validation['skipped'])}")
    sys.exit(1 if validation["errors"] else 0)


if __name__ == "__main__":
    main()

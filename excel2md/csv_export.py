# -*- coding: utf-8 -*-
"""CSV markdown export utilities.

仕様書参照: §3.2.1 CSV Markdown
"""

import re
import csv as csv_module
from io import StringIO
from pathlib import Path

from .cell_utils import cell_display_value, normalize_numeric_text, hyperlink_info
from .output import warn
from .table_detection import collect_hidden
from .verify_csv_markdown import metadata_from_data
from .workbook_loader import a1_from_rc, coords_to_excel_range  # noqa: F401  (公開 API として再公開)
from . import __version__ as VERSION

def format_timestamp():
    """Format current timestamp as YYYY-MM-DD HH:MM:SS.

    Returns:
        Formatted timestamp string
    """
    from datetime import datetime
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")

def _csv_block(rows) -> str:
    """1シート分の行を、RFC 4180 に沿った CSV のコードブロックにする。"""
    output = StringIO()
    csv_module.writer(output, lineterminator="\n").writerows(rows)
    # 値が ``` だけの行は、コードブロックの終わりとみなされないように引用符で囲む
    text = re.sub(r"^([ \t]*`{3,}[ \t]*)$", r'"\1"', output.getvalue(), flags=re.MULTILINE)
    return f"```csv\n{text}```"


def _overview(source_name: str, sheet_count: int, opts) -> str:
    """ファイルの読み方の説明。"""
    single = sheet_count == 1
    metadata = opts.get("csv_include_metadata", True)
    target = "シート" if single else "各シート"
    about = f"このCSVマークダウンファイルは、AIがExcelの内容を理解できるよう、{target}の印刷領域をCSV形式で出力したファイルです。"
    if not single:
        about += "各シートはマークダウン見出しで区切られ、CSVコードブロックで内容が記載されています。"
    if metadata:
        about += "ファイル末尾に検証用メタデータセクションがあり、Excel原本との整合性を確認できます。"
    links = {
        "text_only": "表示テキストのみを出力（リンク先URLは含まない）",
        "inline": "Markdown形式で出力（例: `[表示テキスト](URL)` または `[表示テキスト](シート名+セル番号)`）",
    }.get(opts.get("hyperlink_mode", "inline_plain"), "平文形式で出力（例: `表示テキスト (URL)` または `表示テキスト (→シート名+セル番号)`）")

    parts = ["## 概要"]
    if not single:
        parts += [
            "### ファイル情報",
            f"- 元のExcelファイル名: {source_name}\n- シート数: {sheet_count}\n- 生成日時: {format_timestamp()}",
            "### このファイルについて",
        ]
    parts += [
        about,
        "### CSV生成方法",
        f"- **出力対象範囲**: {target}の印刷領域のみを出力（印刷領域外のセルは含まない）\n"
        "- **印刷領域の統合**: 複数の印刷領域がある場合は外接矩形として統合し、どの領域にも属さないセルは空にする\n"
        "- **テーブル分割なし**: Markdown出力と異なり、空行・空列でテーブル分割せず印刷領域全体を1つのCSVとして出力\n"
        f"- **結合セルの処理**: `{opts.get('merge_policy', 'top_left_only')}` 設定に従って処理\n"
        f"- **数式の扱い**: `{opts.get('value_mode', 'display')}` 設定に従って表示値・数式・両方のいずれかを出力\n"
        f"- **値の正規化**: `{opts.get('csv_normalize_values', True)}` 設定に従って正規化処理を適用",
        "### CSV形式の仕様",
        "- **区切り文字**: `,`\n"
        "- **引用符の使用**: `minimal` 設定に従い、RFC 4180準拠で処理\n"
        "- **セル内改行**: 半角スペースに変換される（1レコード=1行を保証）\n"
        "- **セル内特殊文字**: 区切り文字や引用符は引用符でエスケープされる\n"
        "- **エンコーディング**: `utf-8`\n"
        "- **空セルの表現**: 空文字列として出力（空行・空列も含めて出力される）\n"
        f"- **ハイパーリンク**: {links}",
    ]
    if opts.get("mermaid_enabled") and opts.get("mermaid_detect_mode", "shapes") == "shapes":
        parts += [
            "### Mermaidフローチャートについて",
            "- ExcelのShape（図形）を検出し、Mermaid記法のフローチャートとして出力しています\n"
            "- 各シートのCSVブロックの前に、検出されたShapeがMermaidコードブロックで記載されます\n"
            "- Shape間の接続（コネクタ）も矢印として表現されます",
        ]
    if metadata:
        parts += [
            "### 検証用メタデータについて",
            "- このファイルの末尾に「検証用メタデータ」セクションが付記されています\n"
            "- メタデータには各シートのExcel原本情報（範囲、行数、列数）とCSV出力結果の比較が含まれます\n"
            "- 検証ステータス（OK/FAILED）により、CSVとExcel原本の整合性を確認できます\n"
            "- 詳細情報はファイル末尾の「検証用メタデータ」セクションを参照してください",
        ]
    return "\n\n".join([*parts, "---"])


def render_csv_markdown(csv_data_dict, source_name, file_name, opts) -> str:
    """Render sheets as one CSV markdown document.

    Args:
        csv_data_dict: Dictionary of {sheet_name: data}. data is a list of rows, or a dict
                       with "rows" and optionally "range", "mermaid", "attachments" and
                       "unconverted". "rows" is None for sheets without cells (chart sheets).
        source_name: Name of the original Excel file
        file_name: Name of the document, shown in the metadata section
        opts: Options dictionary
    """
    single = len(csv_data_dict) == 1
    describe = opts.get("csv_include_description", True)
    if single:
        parts = [f"# {next(iter(csv_data_dict))}"]
        if describe:
            parts.append(f"- 仕様バージョン: {VERSION}\n- 元ファイル: {source_name}")
    else:
        parts = [f"# CSV出力: {source_name}"]
    if describe:
        parts.append(_overview(source_name, len(csv_data_dict), opts))

    for sheet_name, data in csv_data_dict.items():
        sheet = data if isinstance(data, dict) else {"rows": data}
        if not single:
            parts.append(f"## {sheet_name}")
        parts += [
            sheet.get("mermaid") or "",
            "" if sheet["rows"] is None else _csv_block(sheet["rows"]),
            sheet.get("attachments") or "",
            sheet.get("unconverted") or "",
        ]
    content = "\n\n".join(part for part in parts if part) + "\n\n"
    if opts.get("csv_include_metadata", True):
        content = content.rstrip() + metadata_from_data(source_name, file_name, csv_data_dict)
    return content


def write_csv_markdown(wb, csv_data_dict, excel_file_basename, opts, output_dir):
    """Write CSV markdown file containing sheets' CSV data.

    Args:
        wb: Workbook object (unused, kept for compatibility)
        csv_data_dict: See render_csv_markdown
        excel_file_basename: Base name for output file (without extension)
        opts: Options dictionary
        output_dir: Output directory path

    Returns:
        Path to created CSV markdown file, or None if there is no data or it cannot be written
    """
    if not csv_data_dict:
        return None
    path = Path(output_dir) / f"{excel_file_basename}_csv.md"
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(
            render_csv_markdown(csv_data_dict, f"{excel_file_basename}.xlsx", path.name, opts), encoding="utf-8"
        )
    except OSError as e:
        warn(f"Failed to write CSV markdown file: {e}")
        return None
    return str(path)


def _image_links(paths, alt_text: str, descriptions, position: str) -> str:
    """画像のリンク。代替テキストには、セルの文字、Excelの代替テキスト、位置の順に使う。"""
    links = []
    for path in [paths] if isinstance(paths, str) else paths:
        alt = alt_text or (descriptions or {}).get(path) or f"Image at {position}"
        for char, encoded in (("%", "%25"), (" ", "%20"), ("(", "%28"), (")", "%29"), ("#", "%23")):
            path = path.replace(char, encoded)
        links.append(f"![{alt}]({path})")
    return " ".join(links)


def _with_link(text: str, link, mode: str) -> str:
    """リンクのあるセルの文字。CSV には脚注を書けないため、脚注の形式は平文にする。"""
    text = text or link.get("display") or ""
    target, location = link.get("target"), link.get("location")
    if not (target or location) or mode == "text_only":
        return text
    if mode == "inline":
        return f"[{text}]({target or location})"
    return f"{text} ({target or '→' + location})"


def extract_print_area_for_csv(ws, area, opts, merged_lookup, cell_to_image=None, included_areas=None, descriptions=None):
    """Extract all cell values from print area for CSV output.

    This function processes cells within the specified print area and extracts their
    values for CSV markdown output. If a cell contains an image (indicated by
    cell_to_image mapping), a Markdown image link is generated instead of the cell value.

    Args:
        ws: Worksheet object
        area: Print area tuple (min_row, min_col, max_row, max_col) (1-based)
        opts: Options dictionary for value formatting
        merged_lookup: Merged cell lookup (only includes cells within print area)
        cell_to_image: Optional dict mapping (row, col) to image paths.
                       If provided, cells with images will output Markdown image links.
        included_areas: Optional list of print areas inside ``area``. With several
                       print areas ``area`` is their bounding rectangle, and cells
                       that belong to none of them are output as empty.

        descriptions: Optional dict mapping image paths to the alternative text
                       set in Excel, used when the cell has no text.

    Rows and columns hidden in Excel are left out when hidden_policy is "exclude".

    Returns:
        List of lists (rows of cell values), where each inner list represents
        a row of cells in the print area.
    """
    min_row, min_col, max_row, max_col = area
    hidden_rows, hidden_cols = (
        collect_hidden(ws) if opts.get("hidden_policy") == "exclude" else (set(), set())
    )
    # 結合セルの左上以外にも値を出すか
    repeat = opts.get("csv_apply_merge_policy", True) and opts.get("merge_policy") != "top_left_only"
    # 値を出力済みの結合セル (左上座標)。左上が非表示の行・列にある場合は、
    # Excel の表示と同じく最初に見えているセルへ値を出す。
    shown_merges = set()

    def value_at(row: int, col: int) -> str:
        if included_areas is not None and not any(
            r0 <= row <= r1 and c0 <= col <= c1 for r0, c0, r1, c1 in included_areas
        ):
            return ""
        top_left = merged_lookup.get((row, col))
        repeated = top_left in shown_merges
        if top_left:
            shown_merges.add(top_left)

        cell = ws.cell(row=row, column=col)
        if cell_to_image and (row, col) in cell_to_image:
            alt_text = " ".join(cell_display_value(cell, opts).split())  # 改行はCSVの1行を崩す
            return _image_links(cell_to_image[row, col], alt_text, descriptions, a1_from_rc(row, col))
        if top_left and (repeat or not repeated):
            cell = ws.cell(row=top_left[0], column=top_left[1])
        text = "" if repeated and not repeat else cell_display_value(cell, opts)
        if opts.get("csv_normalize_values", True):
            text = normalize_numeric_text(text, opts)
        link = hyperlink_info(cell)
        if link:
            text = _with_link(text, link, opts.get("hyperlink_mode", "inline_plain"))
        # 1レコードを1行に収める
        return text.replace("\r\n", " ").replace("\n", " ").replace("\r", " ")

    return [
        [value_at(row, col) for col in range(min_col, max_col + 1) if col not in hidden_cols]
        for row in range(min_row, max_row + 1) if row not in hidden_rows
    ]

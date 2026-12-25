# -*- coding: utf-8 -*-
"""メイン処理オーケストレーション

ブックの変換 (convert_workbook) と、結果の書き出し (write_conversion) を分けて持つ。
変換はファイルを一切作らないため、メモリ上のブックや標準入出力にもそのまま使える。
"""

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple, Union

from . import __version__ as VERSION
from .config import ConversionConfig
from .csv_export import extract_print_area_for_csv, render_csv_markdown
from .drawing_index import WorkbookDrawingIndex
from .exceptions import OutputError
from .formulas import apply_formulas
from .image_extraction import find_image_cells, load_images, sanitize_sheet_name
from .mermaid_generator import _v14_extract_shapes_to_mermaid
from .output import info, warn
from .table_detection import build_merged_lookup, grid_to_tables, union_rects
from .table_extraction import dispatch_table_output, extract_table
from .unconverted import describe_unconverted, format_report
from .workbook_loader import (
    bounding_area, coords_to_excel_range, fit_areas, get_print_areas, load_workbook_safe,
)

Area = Tuple[int, int, int, int]


@dataclass
class Conversion:
    """変換結果。

    documents: ファイル名 → Markdown。シート分割時はシートごとに1件
    files: 相対パス → 内容 (抽出した画像)。パスは Markdown からの相対パス
    """

    documents: Dict[str, str] = field(default_factory=dict)
    files: Dict[str, bytes] = field(default_factory=dict)


def _split_file_label(sheet_name: str) -> str:
    """シート名をシート分割出力のファイル名用にサニタイズする。"""
    return "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in sheet_name)


def _unique_labels(sheet_names, sanitize: Callable[[str], str]) -> Dict[str, str]:
    """シート名 → ファイル名用の名前。置換で同名になったシートには連番を付ける。

    大文字・小文字を区別しないファイルシステムでも上書きが起きないように比較する。
    """
    labels = {name: sanitize(name) for name in sheet_names}
    # 置換が不要だったシートの名前を優先し、既存の出力名を変えない
    ordered = sorted(sheet_names, key=lambda name: labels[name] != name)
    used = set()
    for name in ordered:
        base = label = labels[name]
        n = 2
        while label.casefold() in used:
            label = f"{base}_{n}"
            n += 1
        used.add(label.casefold())
        labels[name] = label
    return labels


class _Footnotes:
    """標準 Markdown の脚注。番号はスコープ (ブックまたはシート) の中で連番にする。"""

    def __init__(self, opts):
        self.enabled = opts["hyperlink_mode"] in ("footnote", "both")
        self.items: List[Tuple[int, str]] = []

    def next_number(self) -> int:
        return len(self.items) + 1

    def lines(self) -> List[str]:
        if not self.enabled or not self.items:
            return []
        return ["\n"] + [f"[^{number}]: {text}" for number, text in self.items]


class _WorkbookConverter:
    """1つのブックを変換する間の状態を持つ。"""

    def __init__(self, workbook, index: WorkbookDrawingIndex, config: ConversionConfig, source_name: str, basename: str):
        self.workbook = workbook
        self.index = index
        self.config = config
        self.opts = config.to_opts_dict()
        self.source_name = source_name
        self.basename = basename
        self.sheets = [
            name for name in workbook.sheetnames
            if config.hidden_policy != "exclude" or workbook[name].sheet_state == "visible"
        ]
        self.file_labels = _unique_labels(self.sheets, _split_file_label)

    @property
    def converted_sheets(self) -> List[str]:
        limit = self.config.max_sheet_count
        return self.sheets[:limit] if limit else self.sheets

    def _document_name(self, sheet: Optional[str] = None) -> str:
        label = f"_{self.file_labels[sheet]}" if sheet is not None else ""
        suffix = "_csv" if self.config.csv_markdown_enabled else ""
        return f"{self.basename}{label}{suffix}.md"

    # ------------------------------------------------------------------
    # シートの準備 (出力形式に共通)
    # ------------------------------------------------------------------

    def _is_chart_sheet(self, ws) -> bool:
        """グラフシートはセルを持たないため変換できない。"""
        if hasattr(ws, "iter_rows"):
            return False
        warn(f"Sheet '{ws.title}' is a chart sheet and cannot be converted; skipping.")
        return True

    def _shapes_mermaid(self, ws) -> Optional[str]:
        if not self.config.mermaid_enabled or self.config.mermaid_detect_mode != "shapes":
            return None
        return _v14_extract_shapes_to_mermaid("", ws, self.opts, drawing_index=self.index)

    def _unconverted(self, ws, shapes_converted: bool, images_converted: bool) -> List[str]:
        """出力に含められない図形・グラフなどを列挙し、警告する (Issue #53)。"""
        drawing = self.index.drawing(ws.title)
        report = describe_unconverted(
            drawing, shapes_converted=shapes_converted, images_converted=images_converted
        )
        if report:
            hint = ""
            if not self.config.mermaid_enabled and drawing.of("shape", "connector"):
                hint = " (use --mermaid-enabled to convert shapes)"
            warn(f"Sheet '{ws.title}' has content that was not converted: {' / '.join(report)}{hint}")
        return report

    def _areas(self, ws, image_cells=()) -> Tuple[List[Area], List[str]]:
        """変換する範囲と、上限を超えて打ち切った場合の報告を返す。"""
        areas = get_print_areas(ws, self.config.no_print_area_mode, image_cells=image_cells)
        areas, truncated = fit_areas(ws, areas, image_cells, self.config.max_cells_per_sheet)
        report = []
        if truncated:
            report.append(f"{bounding_area(areas)[2] + 1}行目以降（セル数の上限を超えたため）")
        return union_rects(areas), report

    def _worksheet(self, name: str):
        ws = self.workbook[name]
        if getattr(getattr(ws, "protection", None), "sheet", False):
            info(f"Sheet '{name}' is protected (read-only); proceeding with read-only extraction.")
        return ws

    # ------------------------------------------------------------------
    # CSV Markdown
    # ------------------------------------------------------------------

    def to_csv_markdown(self) -> Conversion:
        result = Conversion()
        image_labels = _unique_labels(self.sheets, sanitize_sheet_name)
        data = {}
        for name in self.converted_sheets:
            ws = self._worksheet(name)
            if self._is_chart_sheet(ws):
                continue
            try:
                sheet_data = self._csv_sheet(ws, image_labels[name], result.files)
            except Exception as e:
                warn(f"CSV data extraction failed for sheet '{name}': {e}")
                continue
            if sheet_data is not None:
                data[name] = sheet_data
        if not data:
            warn("No CSV data to output")
            return result

        if self.config.split_by_sheet:
            parts = [(self._document_name(name), {name: sheet_data}) for name, sheet_data in data.items()]
        else:
            parts = [(self._document_name(), data)]
        for file_name, sheets in parts:
            result.documents[file_name] = render_csv_markdown(sheets, self.source_name, file_name, self.opts)
        return result

    def _csv_sheet(self, ws, image_label: str, files: Dict[str, bytes]) -> Optional[Dict[str, Any]]:
        mermaid = self._shapes_mermaid(ws)
        unconverted = self._unconverted(ws, mermaid is not None, images_converted=self.config.image_extraction)

        # 使用範囲は値のあるセルだけから決まるため、画像の位置も範囲に含める。
        # 利用者が設定した印刷領域は、画像があっても広げない。
        with_images = self.config.image_extraction
        areas, truncated = self._areas(ws, find_image_cells(ws, self.index) if with_images else ())
        if not areas:
            return None
        cell_to_image = {}
        if with_images:
            cell_to_image, images = load_images(ws, image_label, self.basename, self.index)
            files.update(images)

        # 印刷領域が複数ある場合は外接矩形で1つのCSVにまとめ、どの領域にも
        # 属さないセルは空にする。
        area = bounding_area(areas)
        merged_lookup = {}
        for part in areas:
            merged_lookup.update(build_merged_lookup(ws, part))
        rows = extract_print_area_for_csv(
            ws, area, self.opts, merged_lookup, cell_to_image,
            included_areas=areas if len(areas) > 1 else None,
        )
        if not rows:
            return None
        if self.config.mermaid_enabled and self.config.mermaid_detect_mode in ("column_headers", "heuristic"):
            # テーブル分割をしない CSV Markdown では、表からのフロー検出はできない
            warn(f"mermaid_detect_mode='{self.config.mermaid_detect_mode}' is not supported for CSV markdown output (only 'shapes' is supported). Mermaid output will be skipped for sheet '{ws.title}'.")
        return {
            "rows": rows,
            "range": coords_to_excel_range(*area),
            "area": area,
            "mermaid": mermaid,
            "unconverted": format_report(unconverted + truncated),
        }

    # ------------------------------------------------------------------
    # 標準 Markdown
    # ------------------------------------------------------------------

    def to_plain_markdown(self) -> Conversion:
        split = self.config.split_by_sheet
        converted = set(self.converted_sheets)
        result = Conversion()
        lines = [
            f"# 変換結果: {self.source_name}", "",
            f"- 仕様バージョン: {VERSION}",
            f"- シート数: {len(self.sheets)}",
            f"- シート一覧: {', '.join(self.sheets)}",
            "\n---\n",
        ]
        footnotes = _Footnotes(self.opts)
        for name in self.sheets:
            if split:
                lines = [
                    f"# {name}", "", f"- 仕様バージョン: {VERSION}", f"- 元ファイル: {self.source_name}", "\n---\n",
                ]
            if split or self.config.footnote_scope == "sheet":
                footnotes = _Footnotes(self.opts)
            if name in converted:
                if not split:
                    lines.append(f"## {name}\n")
                lines += self._plain_sheet(self._worksheet(name), footnotes)
            else:
                lines.append(f"## {name}\n（シート数上限によりスキップ）\n\n---\n")
            if split or self.config.footnote_scope == "sheet":
                lines += footnotes.lines()
            if split:
                result.documents[self._document_name(name)] = "\n".join(lines)
        if not split:
            if self.config.footnote_scope != "sheet":
                lines += footnotes.lines()
            result.documents[self._document_name()] = "\n".join(lines)
        return result

    def _plain_sheet(self, ws, footnotes: _Footnotes) -> List[str]:
        if self._is_chart_sheet(ws):
            return ["（グラフシートのため変換対象外）\n\n---\n"]
        lines = []
        mermaid = self._shapes_mermaid(ws)
        if mermaid:
            lines += [mermaid + "\n", "\n---\n"]
        unconverted = self._unconverted(ws, mermaid is not None, images_converted=False)
        areas, truncated = self._areas(ws)
        report = format_report(unconverted + truncated)
        if report:
            lines.append(report + "\n")
        if not areas:
            return lines + ["（テーブルなし）\n\n---\n"]

        table_id = 0
        for area in areas:
            merged_lookup = build_merged_lookup(ws, area)
            tables = grid_to_tables(
                ws, area, hidden_policy=self.config.hidden_policy, opts=self.opts, merged_lookup=merged_lookup
            )
            for table in tables:
                table_id += 1
                lines += self._plain_table(ws, table, table_id, area, merged_lookup, footnotes)
            if tables:
                lines.append("\n---\n")
        return lines

    def _plain_table(self, ws, table, table_id: int, area: Area, merged_lookup, footnotes: _Footnotes) -> List[str]:
        rows, notes, truncated, title = extract_table(
            ws, table, self.opts, footnotes.items, footnotes.next_number(), merged_lookup, print_area=area
        )
        footnotes.items += notes
        lines = [f"### {title}" if title else f"### Table {table_id}"]
        if not rows:
            return lines + ["（テーブルなし）\n"]
        kind, text = dispatch_table_output(ws, table, rows, self.opts, merged_lookup)
        lines.append("\n" if kind == "empty" else text + "\n")
        if truncated and kind == "table":
            lines.append("_※ このテーブルは max_cells_per_table 制限により途中で打ち切られました。_\n")
        return lines


def convert_workbook(
    source: Union[str, Path, bytes], config: ConversionConfig, source_name: str, basename: Optional[str] = None
) -> Conversion:
    """ブックを変換する。ファイルは作らない。

    Args:
        source: xlsx / xlsm のパス、または内容
        config: 変換設定
        source_name: 出力に元のファイル名として書く名前
        basename: 出力のファイル名の元になる名前。省略時は source_name から拡張子を除いたもの
    """
    def open_source():
        return BytesIO(source) if isinstance(source, bytes) else str(source)

    workbook = load_workbook_safe(
        open_source(), read_only=config.read_only, max_uncompressed_mb=config.max_uncompressed_mb
    )
    try:
        with WorkbookDrawingIndex(open_source()) as index:
            converter = _WorkbookConverter(workbook, index, config, source_name, basename or Path(source_name).stem)
            if config.read_only:
                if config.value_mode != "display":
                    warn(f"value_mode='{config.value_mode}' is not supported with read_only; values are output instead.")
            else:
                apply_formulas(workbook, converter.converted_sheets, index, open_source, converter.opts)
            return converter.to_csv_markdown() if config.csv_markdown_enabled else converter.to_plain_markdown()
    finally:
        workbook.close()


def write_conversion(conversion: Conversion, directory: Union[str, Path]) -> List[str]:
    """変換結果を directory 以下へ書き出し、Markdown のパスを返す。"""
    directory = Path(directory)
    try:
        directory.mkdir(parents=True, exist_ok=True)
        for name, data in conversion.files.items():
            path = directory / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(data)
        paths = []
        for name, text in conversion.documents.items():
            path = directory / name
            path.write_text(text, encoding="utf-8")
            info(f"Markdown file created: {path}")
            paths.append(str(path))
        return paths
    except OSError as e:
        raise OutputError(f"Failed to write output: {e}") from e


def convert_and_write(
    source: Union[str, Path, bytes], config: ConversionConfig, source_name: str,
    output_path: Union[str, Path, None], default_dir: Union[str, Path],
) -> Tuple[Conversion, List[str]]:
    """変換して書き出す。

    output_path を指定するとそのファイルへ、省略すると csv_output_dir (CSV Markdown のみ)
    または default_dir へ、元のファイル名に基づく名前で書き出す。
    """
    if output_path is None:
        conversion = convert_workbook(source, config, source_name)
        directory = (config.csv_output_dir if config.csv_markdown_enabled else None) or default_dir
        return conversion, write_conversion(conversion, directory)

    output_path = Path(output_path)
    if not isinstance(source, bytes) and output_path.exists() and output_path.samefile(source):
        raise OutputError(f"Output would overwrite the input file: {output_path}")
    conversion = convert_workbook(source, config, source_name, basename=output_path.stem)
    if not config.split_by_sheet:
        conversion.documents = {output_path.name: text for text in conversion.documents.values()}
    return conversion, write_conversion(conversion, output_path.parent)


def run(input_path: str, output_path: Optional[str], args) -> Optional[str]:
    """ブックを変換してファイルへ書き出す。

    ``args`` には argparse.Namespace または ConversionConfig を渡せる。

    Returns:
        書き出した Markdown のパス。シート分割時は、通知文に続けて1行に1つずつ並べた文字列。
        出力する内容がなければ None。
    """
    config = args if isinstance(args, ConversionConfig) else ConversionConfig.from_args(args)
    source = Path(input_path)
    _, paths = convert_and_write(source, config, source.name, output_path, source.parent)
    return summarize_paths(paths, config)


def summarize_paths(paths: List[str], config: ConversionConfig) -> Optional[str]:
    if not paths:
        return None
    if not config.split_by_sheet:
        return paths[0]
    kind = "CSVマークダウン" if config.csv_markdown_enabled else ""
    return "\n".join([f"シートごとに分割して{kind}出力しました:"] + paths)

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
from .attachments import convert_attachments
from .cell_links import connect_cells
from .cell_marks import ColoredRuns, Runs, apply_hyperlink_formulas, find_runs
from .color_notes import ColorNotes
from .colors import theme_colors
from .config import ConversionConfig
from .csv_export import extract_print_area_for_csv, render_csv_markdown
from .drawing_index import WorkbookDrawingIndex
from .drawing_links import connections, flowchart_shapes
from .drawing_shapes import Attachment, DrawingItem
from .exceptions import OutputError
from .form_controls import apply_controls
from .formulas import apply_formulas
from .image_extraction import find_image_cells, image_descriptions, load_images, sanitize_sheet_name
from .layout import DrawingBlock, analyze
from .mermaid_generator import shapes_to_flowcharts, shapes_to_mermaid
from .output import info, warn
from .plain_markdown import Footnotes, SheetRenderer
from .shapes_text import shapes_to_text
from .sheet_settings import hidden_note, outside_note
from .table_detection import build_merged_lookup, collect_hidden, union_rects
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


def visible_sheets(workbook, config: ConversionConfig) -> List[str]:
    """出力の対象になるシート。シート数の上限は含めない。"""
    return [
        name for name in workbook.sheetnames
        if config.hidden_policy != "exclude" or workbook[name].sheet_state == "visible"
    ]


def sheet_areas(ws, index: WorkbookDrawingIndex, config: ConversionConfig) -> Tuple[List[Area], bool]:
    """変換する範囲と、セル数の上限を超えて打ち切ったかどうか。

    使用範囲は値のあるセルだけから決まるため、画像の位置も範囲に含める。
    利用者が設定した印刷領域は、画像があっても広げない。
    """
    image_cells = find_image_cells(ws, index) if config.image_extraction else []
    areas = get_print_areas(ws, config.no_print_area_mode, image_cells=image_cells)
    return fit_areas(ws, areas, image_cells, config.max_cells_per_sheet)


def visible_size(ws, area: Area, config: ConversionConfig) -> Tuple[int, int]:
    """範囲のうち、出力する行数と列数。"""
    rows, cols = collect_hidden(ws) if config.hidden_policy == "exclude" else (set(), set())
    return (
        sum(row not in rows for row in range(area[0], area[2] + 1)),
        sum(col not in cols for col in range(area[1], area[3] + 1)),
    )


def fill_values(workbook, sheets: List[str], index: WorkbookDrawingIndex, config: ConversionConfig, open_source) -> None:
    """セルの値だけでは分からない内容 (HYPERLINK 関数、数式、フォームの部品) を、セルの値に反映する。"""
    opts = config.to_opts_dict()
    if config.value_mode == "display":
        apply_hyperlink_formulas(workbook, sheets, index)
    apply_formulas(workbook, sheets, index, open_source, opts)
    apply_controls(workbook, sheets, index, opts)


class _WorkbookConverter:
    """1つのブックを変換する間の状態を持つ。"""

    def __init__(self, workbook, index: WorkbookDrawingIndex, config: ConversionConfig, source_name: str, basename: str):
        self.workbook = workbook
        self.index = index
        self.config = config
        self.opts = config.to_opts_dict()
        self.source_name = source_name
        self.basename = basename
        self.struck: Dict[str, Dict[Tuple[int, int], Runs]] = {}
        self.colored: Dict[str, Dict[Tuple[int, int], ColoredRuns]] = {}
        self.sheets = visible_sheets(workbook, config)
        self.file_labels = _unique_labels(self.sheets, _split_file_label)
        self.image_labels = _unique_labels(self.sheets, sanitize_sheet_name)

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
        """グラフだけのシート。セルを持たない。"""
        return not hasattr(ws, "iter_rows")

    def _shapes_mermaid(self, ws) -> Optional[str]:
        if not self.config.mermaid_enabled or self.config.mermaid_detect_mode != "shapes":
            return None
        return shapes_to_mermaid("", ws, self.opts, drawing_index=self.index)

    def _flowcharts(self, ws) -> List[Attachment]:
        """図形から作った Mermaid を、図ごとに返す。"""
        if not self.config.mermaid_enabled or self.config.mermaid_detect_mode != "shapes":
            return []
        try:
            charts = shapes_to_flowcharts(self.index.drawing(ws.title), ws, self.opts)
        except Exception as e:
            warn(f"Shape extraction failed: {e}")
            return []
        return [
            Attachment("", text, min((item.cell for item in shapes if item.cell), default=None)) for shapes, text in charts
        ]

    def _outside_cells(
        self, ws, areas: List[Area], shapes_converted: bool = False, split_shapes: bool = False,
    ) -> Tuple[List[Attachment], List[str]]:
        """図形・グラフなどセルの外にある内容の Markdown と、変換できなかった要素の報告 (Issue #53) を返す。"""
        drawing = self.index.drawing(ws.title)
        parts, converted = convert_attachments(self.workbook, ws.title, self.index, self.opts, areas)
        in_flowchart: List[DrawingItem] = []
        if shapes_converted:
            in_flowchart = flowchart_shapes(drawing)
            for link in connections(drawing):
                in_flowchart += [link.line, *link.labels]
        shapes, written = shapes_to_text(ws, drawing, in_flowchart, split_shapes)
        parts = shapes + parts
        report = describe_unconverted(
            drawing, images_converted=self.config.image_extraction, converted=converted + in_flowchart + written,
        )
        if report:
            warn(f"Sheet '{ws.title}' has content that was not converted: {' / '.join(report)}")
        return parts, report

    def _areas(self, ws) -> Tuple[List[Area], List[str]]:
        """変換する範囲と、上限を超えて打ち切った場合の報告を返す。"""
        areas, truncated = sheet_areas(ws, self.index, self.config)
        report = []
        if truncated:
            report.append(f"{bounding_area(areas)[2] + 1}行目以降（セル数の上限を超えたため）")
        return union_rects(areas), report

    def _notes(self, ws, areas: List[Area]) -> List[str]:
        """シートの設定のうち、内容の読み方に関わるものの注記。"""
        notes = (hidden_note(ws, areas, self.opts), outside_note(ws, self.index))
        return [note for note in notes if note]

    def _worksheet(self, name: str):
        ws = self.workbook[name]
        if getattr(getattr(ws, "protection", None), "sheet", False):
            info(f"Sheet '{name}' is protected (read-only); proceeding with read-only extraction.")
        connect_cells(ws, self.index.drawing(name))
        return ws

    # ------------------------------------------------------------------
    # CSV Markdown
    # ------------------------------------------------------------------

    def to_csv_markdown(self) -> Conversion:
        result = Conversion()
        data = {}
        for name in self.converted_sheets:
            ws = self._worksheet(name)
            try:
                sheet_data = self._csv_sheet(ws, self.image_labels[name], result.files)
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
        if self._is_chart_sheet(ws):
            parts, report = self._outside_cells(ws, [])
            attachments = "\n\n".join(part.as_section() for part in parts)
            return {"rows": None, "attachments": attachments, "unconverted": format_report(report)}
        mermaid = self._shapes_mermaid(ws)

        with_images = self.config.image_extraction
        areas, truncated = self._areas(ws)
        if not areas:
            return None
        parts, unconverted = self._outside_cells(ws, areas, mermaid is not None)
        cell_to_image: Dict[Tuple[int, int], Any] = {}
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
            descriptions=image_descriptions(ws, image_label, self.basename, self.index, files),
        )
        if not rows:
            return None
        if self.config.mermaid_enabled and self.config.mermaid_detect_mode in ("column_headers", "heuristic"):
            # テーブル分割をしない CSV Markdown では、表からのフロー検出はできない
            warn(f"mermaid_detect_mode='{self.config.mermaid_detect_mode}' is not supported for CSV markdown output (only 'shapes' is supported). Mermaid output will be skipped for sheet '{ws.title}'.")
        return {
            "rows": rows,
            "range": coords_to_excel_range(*area),
            "size": visible_size(ws, area, self.config),
            "mermaid": mermaid,
            "attachments": "\n\n".join(
                text for text in (*self._notes(ws, areas), *(part.as_section() for part in parts)) if text
            ),
            "unconverted": format_report(unconverted + truncated),
        }

    # ------------------------------------------------------------------
    # 標準 Markdown
    # ------------------------------------------------------------------

    def to_plain_markdown(self) -> Conversion:
        split = self.config.split_by_sheet
        per_sheet_footnotes = split or self.config.footnote_scope == "sheet"
        converted = set(self.converted_sheets)
        result = Conversion()
        parts = [
            f"# 変換結果: {self.source_name}",
            f"- 仕様バージョン: {VERSION}\n- シート数: {len(self.sheets)}\n- シート一覧: {', '.join(self.sheets)}",
            "---",
        ]
        footnotes = Footnotes()
        empty = True
        for name in self.sheets:
            if per_sheet_footnotes:
                footnotes = Footnotes()
            if split:
                parts = [f"# {name}", f"- 仕様バージョン: {VERSION}\n- 元ファイル: {self.source_name}", "---"]
            else:
                parts.append(f"## {name}")
            if name in converted:
                content = self._plain_sheet(self._worksheet(name), self.image_labels[name], footnotes, result.files)
                empty = empty and not content
                parts += content or ["（内容なし）"]
            else:
                parts.append("（シート数上限によりスキップ）")
            parts.append("---")
            if per_sheet_footnotes:
                parts += footnotes.parts()
            if split:
                result.documents[self._document_name(name)] = "\n\n".join(parts) + "\n"
        if not split:
            if not per_sheet_footnotes:
                parts += footnotes.parts()
            result.documents[self._document_name()] = "\n\n".join(parts) + "\n"
        if empty:
            warn("No content to output")
            return Conversion()
        return result

    def _plain_sheet(self, ws, image_label: str, footnotes: Footnotes, files: Dict[str, bytes]) -> List[str]:
        if self._is_chart_sheet(ws):
            attachments, unconverted = self._outside_cells(ws, [])
            sections = [attachment.as_section() for attachment in attachments]
            return sections + [part for part in [format_report(unconverted)] if part]
        charts = self._flowcharts(ws)
        with_images = self.config.image_extraction
        areas, truncated = self._areas(ws)
        attachments, unconverted = self._outside_cells(ws, areas, bool(charts), split_shapes=True)
        attachments = charts + attachments
        report = format_report(unconverted + truncated)

        images: Dict[Tuple[int, int], Any] = {}
        if with_images and areas:
            images, image_files = load_images(ws, image_label, self.basename, self.index)
            files.update(image_files)
        images = {cell: paths if isinstance(paths, list) else [paths] for cell, paths in images.items()}

        # 図形やグラフは、シートの上での位置に合わせて本文の間に入れる
        rest = attachments
        body: List[str] = []
        renderer = SheetRenderer(
            self.opts, footnotes, self.struck.get(ws.title),
            image_descriptions(ws, image_label, self.basename, self.index, files), ColorNotes(theme_colors(self.workbook), self.colored.get(ws.title)),
        )
        for area in areas:
            inside = [part for part in rest if part.cell and part.cell[0] <= area[2]]
            rest = [part for part in rest if part not in inside]
            drawings = [DrawingBlock(*part.cell, part.as_paragraph()) for part in inside if part.cell]
            body += renderer.render(analyze(ws, area, self.opts, images, drawings))
        positioned = sorted((part for part in rest if part.cell), key=lambda part: part.cell or (0, 0))
        body += [part.as_paragraph() for part in positioned]
        body += [part.as_section() for part in rest if not part.cell]
        body += renderer.closing_notes()
        notes = self._notes(ws, areas) if body else []
        return ([report] if report else []) + notes + body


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
                if not config.csv_markdown_enabled:
                    converter.struck, converter.colored = find_runs(converter.converted_sheets, index, open_source)
                fill_values(workbook, converter.converted_sheets, index, config, open_source)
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

    output_path を指定するとそのファイルへ、省略すると csv_output_dir
    または default_dir へ、元のファイル名に基づく名前で書き出す。
    """
    if output_path is None:
        conversion = convert_workbook(source, config, source_name)
        directory = config.csv_output_dir or default_dir
        return conversion, write_conversion(conversion, directory)

    output_path = Path(output_path)
    if not isinstance(source, bytes) and output_path.exists() and output_path.samefile(source):
        raise OutputError(f"Output would overwrite the input file: {output_path}")
    conversion = convert_workbook(source, config, source_name, basename=output_path.stem)
    if conversion.documents and not config.split_by_sheet:
        (markdown,) = conversion.documents.values()
        conversion.documents = {output_path.name: markdown}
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

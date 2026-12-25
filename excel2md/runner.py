# -*- coding: utf-8 -*-
"""メイン処理オーケストレーション

処理フロー全体の制御、各モジュールの呼び出し順序管理を担当する。
"""

from pathlib import Path
from typing import List, Tuple, Optional

from openpyxl.chartsheet import Chartsheet

from . import __version__ as VERSION
from .config import ConversionConfig
from .exceptions import ExcelConversionError
from .output import warn, info
from .workbook_loader import bounding_area, cell_count, load_workbook_safe, get_print_areas
from .drawing_index import WorkbookDrawingIndex
from .mermaid_generator import _v14_extract_shapes_to_mermaid
from .table_detection import build_merged_lookup, grid_to_tables, union_rects
from .table_extraction import extract_table, dispatch_table_output
from .table_formatting import make_markdown_table
from .image_extraction import extract_images_from_sheet, unique_file_names
from .shape_svg import write_shape_svg
from .strikethrough import StrikethroughReader
from .formula_list import FormulaReader, formula_block, formula_lines
from .csv_export import coords_to_excel_range, write_csv_markdown, extract_print_area_for_csv

def _split_file_name(sheet_name: str) -> str:
    """シートごとの出力ファイル名に使う文字だけを残す。"""
    return "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in sheet_name)


def run(input_path: str, output_path: Optional[str], args):
    """Excel→Markdown変換のメイン処理を実行する。

    ``args`` には argparse.Namespace (CLI 経由) または ConversionConfig
    (ライブラリ呼び出し / ExcelConverter 経由) のいずれも渡せる。両者は
    同じ属性インタフェースを持つが、内部処理は ConversionConfig に
    正規化して扱う (Issue #16 Phase 4)。
    """
    config = args if isinstance(args, ConversionConfig) else ConversionConfig.from_args(args)

    # ワークブック読み込み
    wb = load_workbook_safe(input_path, read_only=config.read_only, data_only=config.value_mode != "formula",
                            max_cells=config.max_total_cells)
    sheets = wb.sheetnames

    split_by_sheet = config.split_by_sheet

    # 違うシートのファイルが同じ名前になり、上書きされることを防ぐ
    split_file_names = unique_file_names(sheets, _split_file_name)
    image_file_names = unique_file_names(sheets)

    # split_by_sheetモード: シートごとにMarkdown行と脚注を管理
    if split_by_sheet:
        sheet_md_dict = {}
        sheet_footnotes_dict = {}
    else:
        md_lines = []
        md_lines.append(f"# 変換結果: {Path(input_path).name}")
        md_lines.append("")
        md_lines.append(f"- 仕様バージョン: {VERSION}")
        md_lines.append(f"- シート数: {len(sheets)}")
        md_lines.append(f"- シート一覧: {', '.join(sheets)}")
        md_lines.append("\n---\n")

    # 脚注管理
    footnotes: List[Tuple[int,str]] = []
    global_footnote_start = 1
    sheet_counter = 0

    # オプション辞書の構築
    # ConversionConfig.to_opts_dict() がかつての inline 辞書と完全に同等の
    # 形を返すため、ここでは委譲するだけで振る舞いは変わらない。
    # test_config.py の test_to_opts_dict_matches_runner_inline_dict_* が
    # この同等性を回帰テストとして担保している。
    opts = config.to_opts_dict()

    # CSV Markdown出力の準備
    csv_output_dir = opts.get("csv_output_dir") or str(Path(input_path).parent)
    csv_basename = Path(input_path).stem
    csv_markdown_data = {}
    chart_sheets: List[str] = []  # グラフだけのため変換しないシート
    oversized_sheets: List[str] = []  # セルが多すぎるため変換しないシート
    total_cells = 0  # 変換するセルの数の合計
    csv_areas = {}  # 出力するはずのシートと範囲（検証用）

    # CSV Markdown出力が有効な場合、通常Markdownは最終的に出力されず破棄されるため、
    # 通常Markdown用の組み立て（テーブル検出・抽出・形式判定・整形・脚注管理）を
    # シートループごとスキップする (Issue #26)
    emit_normal_md = not opts.get("csv_markdown_enabled", True)

    strikethrough = None
    if not emit_normal_md:
        try:
            strikethrough = StrikethroughReader(wb, input_path)
        except Exception as e:
            warn(f"Failed to read strikethrough formatting: {e}")

    formula_reader = None
    if opts["value_mode"] == "both":
        try:
            formula_reader = FormulaReader(input_path)
        except Exception as e:
            warn(f"Failed to read formulas: {e}")

    # DrawingML 索引 (Issue #26)
    # 画像抽出と shapes モードの Mermaid 図形抽出で共用し、xlsx ZIP のオープンと
    # workbook.xml / rels の解析をワークブックにつき1回に抑える。
    needs_drawing_index = (
        (opts.get("mermaid_enabled", False) and opts.get("mermaid_detect_mode") == "shapes")
        or (opts.get("csv_markdown_enabled", True) and opts.get("image_extraction", True))
        or opts.get("shape_svg", False)
    )
    drawing_index = WorkbookDrawingIndex(input_path) if needs_drawing_index else None

    try:
        # シート単位ループ
        for sname in sheets:
            sheet_counter += 1
            ws = wb[sname]

            # 保護状態チェック
            if getattr(getattr(ws, "protection", None), "sheet", False):
                info(f"Sheet '{sname}' is protected (read-only); proceeding with read-only extraction.")

            # シートごとのMarkdown行を初期化（通常Markdown出力時のみ）
            if emit_normal_md:
                if split_by_sheet:
                    current_md_lines = []
                    current_md_lines.append(f"# {sname}")
                    current_md_lines.append("")
                    current_md_lines.append(f"- 仕様バージョン: {VERSION}")
                    current_md_lines.append(f"- 元ファイル: {Path(input_path).name}")
                    current_md_lines.append("\n---\n")
                    sheet_md_dict[sname] = current_md_lines
                    sheet_footnotes_dict[sname] = []
                    # split_by_sheetモードではシート単位で脚注を独立管理
                    if opts["footnote_scope"] == "book":
                        footnotes = []
                        global_footnote_start = 1
                else:
                    current_md_lines = md_lines

            if opts["max_sheet_count"] and sheet_counter > opts["max_sheet_count"]:
                if emit_normal_md:
                    current_md_lines.append(f"## {sname}\n（シート数上限によりスキップ）\n\n---\n")
                continue

            if emit_normal_md and not split_by_sheet:
                current_md_lines.append(f"## {sname}\n")

            # グラフだけのシートにはセルがないため、変換しなかったことを知らせて次へ進む
            if isinstance(ws, Chartsheet):
                warn(f"Sheet '{sname}' is a chart sheet and has no cells to convert; skipping")
                chart_sheets.append(sname)
                if emit_normal_md:
                    current_md_lines.append("（グラフだけのシートのため、変換していません）\n\n---\n")
                continue

            if config.read_only and opts["hidden_policy"] == "exclude":
                warn(f"Hidden rows and columns cannot be read with read_only; the values in sheet '{sname}' are not excluded")

            if opts["merge_policy"] == "warn" and getattr(ws, "merged_cells", None):
                warn(f"Sheet '{sname}' has merged cells; the top-left value is repeated in all of them (merge_policy=warn)")

            # 画像抽出（CSV Markdown用。画像だけがある範囲も使用範囲に含めるため、印刷領域より先に行う）
            cell_to_image = {}
            is_skipped = opts["no_print_area_mode"] == "skip_sheet" and not getattr(ws, "print_area", None)
            if opts.get("csv_markdown_enabled", True) and opts.get("image_extraction", True) and not is_skipped:
                cell_to_image = extract_images_from_sheet(ws, Path(csv_output_dir), image_file_names[sname], csv_basename, opts, xlsx_path=input_path, drawing_index=drawing_index)

            # 印刷領域取得
            areas = get_print_areas(ws, opts["no_print_area_mode"], cell_to_image)
            if areas and not emit_normal_md:
                # CSV Markdownでは、複数の印刷領域を外接矩形として1つのCSVにまとめる (仕様 §3.2.1)
                areas = [bounding_area(areas)]

            # 空のセルも1つずつ出力するため、離れたセルが1つあるだけで、小さなファイルでもメモリを使い切る
            count = cell_count(areas)
            if opts["max_total_cells"] and total_cells + count > opts["max_total_cells"]:
                warn(f"Sheet '{sname}' has {count} cells including empty ones, which exceeds --max-total-cells "
                     f"({opts['max_total_cells']} per workbook); skipping. Set a print area or raise the limit to convert it")
                oversized_sheets.append(sname)
                if emit_normal_md:
                    current_md_lines.append("（セルが多すぎるため、変換していません。上限は --max-total-cells で変更できます）\n\n---\n")
                else:
                    csv_areas[sname] = areas[0]
                continue
            total_cells += count

            # shapes検出モード時のMermaid生成
            # 通常Markdown用とCSV Markdown用で同一の結果になるため、シートごとに
            # 1回だけ抽出して両方で使い回す (Issue #26)
            shapes_mermaid = None
            shapes_mermaid_ready = False
            if emit_normal_md and opts.get("mermaid_enabled", False) and opts.get("mermaid_detect_mode") == "shapes":
                shapes_mermaid = _v14_extract_shapes_to_mermaid(
                    input_path, ws, opts, drawing_index=drawing_index, print_areas=areas)
                shapes_mermaid_ready = True
                if shapes_mermaid:
                    current_md_lines.append(shapes_mermaid + "\n")
                    current_md_lines.append("\n---\n")

            if not areas:
                if emit_normal_md:
                    current_md_lines.append("（テーブルなし）\n\n---\n")
                continue

            # 人の確認用の図形のSVG（指定時のみ、Markdownとは別のファイル）
            if opts.get("shape_svg", False):
                svg_parent = csv_output_dir if not emit_normal_md else Path(output_path or input_path).parent
                write_shape_svg(ws, areas, opts, drawing_index, Path(svg_parent) / f"{csv_basename}_shapes")

            # 通常Markdown用のテーブル検出・抽出・整形
            if emit_normal_md:
                # 矩形和集合計算
                unioned = union_rects(areas)

                # 脚注スコープ処理
                if opts["footnote_scope"] == "sheet":
                    footnotes = []
                    global_footnote_start = 1

                table_id = 0

                # 矩形・テーブル単位ループ
                for union_area in unioned:
                    # 結合セルマップ作成
                    merged_lookup = build_merged_lookup(ws, union_area)

                    # テーブル分割検出（結合セルマップは構築済みのものを再利用）
                    tables = grid_to_tables(ws, union_area, hidden_policy=opts["hidden_policy"], opts=opts, merged_lookup=merged_lookup)
                    if not tables:
                        continue

                    # 各テーブル単位ループ
                    for tbl in tables:
                        table_id += 1

                        # テーブル抽出
                        md_rows, note_refs, truncated, table_title = extract_table(ws, tbl, opts, footnotes, global_footnote_start, merged_lookup, print_area=union_area)

                        if table_title:
                            current_md_lines.append(f"### {table_title}")
                        else:
                            current_md_lines.append(f"### Table {table_id}")
                        for (n, txt) in note_refs:
                            footnotes.append((n, txt))
                        global_footnote_start += len(note_refs)

                        if not md_rows:
                            current_md_lines.append("（テーブルなし）\n")
                            continue

                        # テーブル形式判定・出力
                        format_type, formatted_output = dispatch_table_output(ws, tbl, md_rows, opts, merged_lookup, xlsx_path=input_path)

                        if format_type == "text":
                            current_md_lines.append(formatted_output + "\n")
                        elif format_type == "nested":
                            current_md_lines.append(formatted_output + "\n")
                        elif format_type == "code":
                            current_md_lines.append(formatted_output + "\n")
                        elif format_type == "mermaid":
                            current_md_lines.append(formatted_output + "\n")
                        elif format_type == "empty":
                            current_md_lines.append("\n")
                        else:
                            # 通常テーブル形式
                            hdr = opts.get("header_detection", True)
                            table_md = make_markdown_table(
                                md_rows,
                                header_detection=hdr,
                                align_detect=opts["align_detection"],
                                align_threshold=opts["numbers_right_threshold"],
                            )
                            current_md_lines.append(table_md + "\n")
                            if truncated:
                                current_md_lines.append("_※ このテーブルは max_cells_per_table 制限により途中で打ち切られました。_\n")

                if formula_reader is not None:
                    try:
                        formulas = formula_reader.read(ws, areas, opts, build_merged_lookup(ws))
                        if formulas:
                            current_md_lines.append(formula_block(formula_lines(formulas)))
                    except Exception as e:
                        warn(f"Failed to read formulas of sheet '{sname}': {e}")

                current_md_lines.append("\n---\n")

            # CSV Markdown出力処理
            if opts.get("csv_markdown_enabled", True):
                # CSVデータ収集
                # 仕様 §「印刷領域内のみが変換対象となる」を満たすため、設定された印刷領域を
                # 画像位置で拡張しない。領域外の画像は extract_print_area_for_csv の範囲反復で
                # 自然にフィルタされる。
                csv_area = csv_areas[sname] = areas[0]
                merged_lookup = build_merged_lookup(ws, csv_area)
                try:
                    csv_rows = extract_print_area_for_csv(ws, csv_area, opts, merged_lookup, cell_to_image)
                    if csv_rows:
                        csv_markdown_data[sname] = {
                            "rows": csv_rows,
                            "range": coords_to_excel_range(*csv_area),
                            "area": csv_area,
                            "mermaid": None,
                        }
                except Exception as e:
                    warn(f"CSV data extraction failed for sheet '{sname}': {e}")

                if strikethrough is not None and sname in csv_markdown_data:
                    try:
                        csv_markdown_data[sname]["strikethrough"] = strikethrough.note(ws, csv_area, opts, merged_lookup)
                    except Exception as e:
                        warn(f"Failed to read strikethrough formatting of sheet '{sname}': {e}")

                if formula_reader is not None and sname in csv_markdown_data:
                    try:
                        csv_markdown_data[sname]["formulas"] = formula_reader.read(ws, [csv_area], opts, merged_lookup)
                    except Exception as e:
                        warn(f"Failed to read formulas of sheet '{sname}': {e}")

                # CSV Markdown用Mermaid抽出（通常Markdown用に抽出済みならその結果を再利用）
                if opts.get("mermaid_enabled", False) and sname in csv_markdown_data:
                    detect_mode = opts.get("mermaid_detect_mode", "shapes")
                    if detect_mode == "shapes":
                        if not shapes_mermaid_ready:
                            shapes_mermaid = _v14_extract_shapes_to_mermaid(
                                input_path, ws, opts, drawing_index=drawing_index, print_areas=areas)
                            shapes_mermaid_ready = True
                        if shapes_mermaid:
                            csv_markdown_data[sname]["mermaid"] = shapes_mermaid
                    elif detect_mode in ("column_headers", "heuristic"):
                        # CSV Markdownではcolumn_headers/heuristicモード非対応（テーブル分割なしのため）
                        warn(f"mermaid_detect_mode='{detect_mode}' is not supported for CSV markdown output (only 'shapes' is supported). Mermaid output will be skipped for sheet '{sname}'.")

            # シート単位スコープの脚注を保存・出力（通常Markdown出力時のみ）
            if emit_normal_md and (split_by_sheet or opts["footnote_scope"] == "sheet"):
                if split_by_sheet:
                    sheet_footnotes_dict[sname] = list(footnotes)
                if footnotes and opts["hyperlink_mode"] in ("footnote", "both"):
                    footnotes_sorted = sorted(set(footnotes), key=lambda x: x[0])
                    current_md_lines.append("\n")
                    for idx, txt in footnotes_sorted:
                        current_md_lines.append(f"[^{idx}]: {txt}")

    finally:
        if drawing_index is not None:
            drawing_index.close()
        if formula_reader is not None:
            formula_reader.close()

    # 通常モード: ドキュメント末尾に脚注を追加
    if emit_normal_md and not split_by_sheet:
        if opts["footnote_scope"] != "sheet" and footnotes and opts["hyperlink_mode"] in ("footnote", "both"):
            footnotes_sorted = sorted(set(footnotes), key=lambda x: x[0])
            md_lines.append("\n")
            for idx, txt in footnotes_sorted:
                md_lines.append(f"[^{idx}]: {txt}")

    # 出力ファイル書き込み
    if opts.get("csv_markdown_enabled", True):
        # CSV Markdown出力モード
        if csv_markdown_data:
            not_converted = [sname for sname in sheets if sname not in csv_markdown_data]
            try:
                if split_by_sheet:
                    # シートごと分割出力
                    output_dir = Path(output_path).parent if output_path else Path(input_path).parent
                    output_basename = Path(output_path).stem if output_path else Path(input_path).stem
                    output_files = []

                    for sname in sheets:
                        if sname not in csv_markdown_data:
                            continue
                        single_sheet_data = {sname: csv_markdown_data[sname]}
                        csv_file = write_csv_markdown(
                            wb, single_sheet_data,
                            f"{output_basename}_{split_file_names[sname]}",
                            opts, csv_output_dir or str(output_dir),
                            source_path=input_path,
                            # 変換しなかったシートがあることを、分けたファイルのどれを見ても分かるようにする
                            expected_areas={name: csv_areas[name] for name in [sname, *oversized_sheets]},
                            chart_sheets=chart_sheets, not_converted=not_converted,
                            oversized_sheets=oversized_sheets
                        )
                        if csv_file:
                            output_files.append(csv_file)

                    return "\n".join([f"シートごとに分割してCSVマークダウン出力しました:"] + output_files)
                else:
                    # 通常モード: 単一ファイルに全シート出力
                    csv_file = write_csv_markdown(wb, csv_markdown_data, csv_basename, opts, csv_output_dir,
                                                  source_path=input_path, expected_areas=csv_areas,
                                                  chart_sheets=chart_sheets, not_converted=not_converted,
                                                  oversized_sheets=oversized_sheets)
                    return csv_file or "CSV markdown output completed"
            except Exception as e:
                warn(f"CSV markdown output failed: {e}")
                return None
        elif oversized_sheets:
            # 書き出すファイルがないため、出力に書く代わりにエラーで知らせる
            raise ExcelConversionError(
                f"No sheet was converted: {', '.join(oversized_sheets)} exceeds --max-total-cells ({opts['max_total_cells']})")
        else:
            warn("No CSV data to output")
            return None

    # 通常Markdown出力モード
    if split_by_sheet:
        # シートごと分割出力
        output_dir = Path(output_path).parent if output_path else Path(input_path).parent
        output_basename = Path(output_path).stem if output_path else Path(input_path).stem
        output_files = []

        for sname in sheets:
            if sname not in sheet_md_dict:
                continue
            sheet_output_path = output_dir / f"{output_basename}_{split_file_names[sname]}.md"
            Path(sheet_output_path).write_text("\n".join(sheet_md_dict[sname]), encoding="utf-8")
            output_files.append(str(sheet_output_path))

        return "\n".join([f"シートごとに分割して出力しました:"] + output_files)
    else:
        # 通常モード: 単一ファイルに出力
        if not output_path:
            output_path = str(Path(input_path).with_suffix(".md"))
        Path(output_path).write_text("\n".join(md_lines), encoding="utf-8")
        return output_path

# -*- coding: utf-8 -*-
"""CLI entrypoints for excel2md.

仕様書参照: §3.1.2 主要設定オプション
"""

import argparse
import logging
import os
import sys
from contextlib import contextmanager
from dataclasses import replace
from pathlib import Path

from .config import ConversionConfig
from .exceptions import ExcelConversionError
from .output import logger
from .runner import convert_and_write, convert_workbook, summarize_paths, write_conversion
from . import __version__ as VERSION


def build_argparser() -> argparse.ArgumentParser:
    """引数の定義。変換設定の既定値は ConversionConfig から取り、二重に持たない。"""
    defaults = ConversionConfig()
    p = argparse.ArgumentParser(
        prog="excel2md",
        usage="%(prog)s [options] input",
        description="Convert Excel workbooks (.xlsx / .xlsm) to Markdown.",
        epilog=(
            "examples:\n"
            "  excel2md book.xlsx                     write book.md and book_images/ next to the input\n"
            "  excel2md book.xlsx --csv-markdown-enabled  write book_csv.md, one CSV block per sheet\n"
            "  excel2md book.xlsx -o out/spec.md      choose the output file\n"
            "  excel2md book.xlsx --mermaid-enabled   also convert shapes to Mermaid flowcharts\n"
            "  excel2md - -o - < book.xlsx            read standard input, write standard output"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    def add(group, name, help, **kwargs):
        default = getattr(defaults, name[2:].replace("-", "_"))
        shown = "none" if default is None else f"'{default}'" if default == "" else default
        if isinstance(default, bool):
            kwargs["action"] = argparse.BooleanOptionalAction
            shown = "on" if default else "off"
        group.add_argument(name, default=default, help=f"{help} (default: {shown})".replace("%", "%%"), **kwargs)

    p.add_argument("input", help="path to an .xlsx/.xlsm file, or - to read it from standard input")
    p.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")
    p.add_argument("-q", "--quiet", action="store_true", help="show only warnings and errors, not progress")

    g = p.add_argument_group("output")
    g.add_argument("-o", "--output", help="output .md file, or - for standard output (default: next to the input file)")
    g.add_argument("--input-name", default="stdin.xlsx", metavar="NAME", help="file name to record when reading from standard input (default: stdin.xlsx)")
    add(g, "--csv-output-dir", "directory for the Markdown and images when -o is not given", metavar="DIR")
    add(g, "--csv-markdown-enabled", "write each sheet as one CSV block instead of headings, text and tables")
    add(g, "--split-by-sheet", "write one file per sheet")
    add(g, "--image-extraction", "extract images")
    add(g, "--csv-include-description", "include the section that explains the CSV format to AI")
    add(g, "--csv-include-metadata", "include the validation metadata section")

    g = p.add_argument_group("what to convert")
    add(g, "--no-print-area-mode", "range to convert when a sheet has no print area", choices=["used_range", "entire_sheet_range", "skip_sheet"])
    add(g, "--hidden-policy", "exclude: leave out hidden sheets, rows and columns; ignore / include: convert them as well", choices=["ignore", "include", "exclude"])
    add(g, "--max-sheet-count", "convert only the first N sheets (0: all)", type=int, metavar="N")
    add(g, "--max-cells-per-sheet", "drop the rows beyond this many cells per sheet (0: no limit)", type=int, metavar="N")
    add(g, "--max-cells-per-table", "cut off each Markdown table at this many cells", type=int, metavar="N")
    add(g, "--max-uncompressed-mb", "refuse workbooks that unzip to more than this size (0: no limit)", type=int, metavar="MB")
    add(g, "--read-only", "load with less memory; formulas, images without DrawingML and some styles are not available")

    g = p.add_argument_group("cell values")
    add(g, "--value-mode", "output displayed values, formulas, or both", choices=["display", "formula", "both"])
    add(g, "--prefer-excel-display", "format numbers and times as Excel displays them instead of the stored values")
    add(g, "--merge-policy", "top_left_only: value in the top-left cell of a merged range; others: value in every cell", choices=["expand", "repeat", "warn", "top_left_only"])
    add(g, "--csv-apply-merge-policy", "apply --merge-policy to CSV Markdown")
    add(g, "--csv-normalize-values", "apply the number options below to CSV Markdown")
    add(g, "--strip-whitespace", "strip spaces around cell values")
    add(g, "--date-default-format", "date format; the time is appended when the cell shows one", metavar="FORMAT")
    add(g, "--date-format-override", "date format used as is for every date", metavar="FORMAT")
    add(g, "--numeric-thousand-sep", "thousands separators in numbers", choices=["keep", "remove"])
    add(g, "--percent-format", "numeric: remove the percent sign", choices=["keep", "numeric"])
    add(g, "--percent-divide-100", "with --percent-format numeric, divide by 100 (12% -> 0.12)")
    add(g, "--currency-symbol", "currency symbols in numbers", choices=["keep", "strip"])

    g = p.add_argument_group("links and Markdown tables")
    add(g, "--hyperlink-mode", "how to write links; CSV Markdown writes footnote and both as inline_plain", choices=["inline", "inline_plain", "footnote", "both", "text_only"])
    add(g, "--footnote-scope", "number footnotes through the workbook or per sheet", choices=["book", "sheet"])
    add(g, "--header-detection", "use the first row as the table header; heuristic: only if it looks like one", choices=["none", "first_row", "heuristic"])
    add(g, "--align-detection", "right-align numeric columns", choices=["none", "numbers_right"])
    add(g, "--numbers-right-threshold", "ratio of numbers that makes a column numeric", type=float, metavar="RATIO")
    add(g, "--markdown-escape-level", "how much Markdown syntax in cells to escape", choices=["safe", "minimal", "aggressive"])

    g = p.add_argument_group("Mermaid flowcharts")
    add(g, "--mermaid-enabled", "generate Mermaid flowcharts")
    add(g, "--mermaid-detect-mode", "shapes: from drawings; column_headers / heuristic: from tables (Markdown tables only)", choices=["none", "column_headers", "heuristic", "shapes"])
    add(g, "--mermaid-direction", "direction of the flowchart", choices=["TD", "LR", "BT", "RL"])
    add(g, "--mermaid-columns", "column names used by column_headers, in this order", metavar="NAMES")
    add(g, "--mermaid-keep-source-table", "also output the table the flowchart was made from")
    add(g, "--mermaid-dedupe-edges", "merge duplicate edges")
    add(g, "--mermaid-node-id-policy", "how node ids are made", choices=["auto", "shape_id", "explicit"])
    add(g, "--mermaid-group-column-behavior", "how the group column is used", choices=["subgraph", "ignore"])
    add(g, "--mermaid-heuristic-min-rows", "heuristic: minimum number of rows", type=int, metavar="N")
    add(g, "--mermaid-heuristic-arrow-ratio", "heuristic: minimum ratio of rows with an arrow", type=float, metavar="RATIO")
    add(g, "--mermaid-heuristic-len-median-ratio-min", "heuristic: minimum ratio of median text lengths", type=float, metavar="RATIO")
    add(g, "--mermaid-heuristic-len-median-ratio-max", "heuristic: maximum ratio of median text lengths", type=float, metavar="RATIO")

    # 効果のないオプション。既存のスクリプトが失敗しないように受け付け、ヘルプには載せない
    p.add_argument("--escape-pipes", action=argparse.BooleanOptionalAction, default=defaults.escape_pipes, help=argparse.SUPPRESS)
    p.add_argument("--dispatch-skip-code-and-mermaid-on-fallback", action=argparse.BooleanOptionalAction, default=defaults.dispatch_skip_code_and_mermaid_on_fallback, help=argparse.SUPPRESS)
    p.add_argument("--mermaid-diagram-type", choices=["flowchart", "sequence", "state"], default=defaults.mermaid_diagram_type, help=argparse.SUPPRESS)
    p.add_argument("--sort-tables", choices=["document_order"], default=defaults.sort_tables, help=argparse.SUPPRESS)
    p.add_argument("--locale", default=defaults.locale, help=argparse.SUPPRESS)
    return p


@contextmanager
def _messages_on_stderr(quiet: bool):
    """変換中の警告と経過を標準エラー出力へ表示する。"""
    handler = logging.StreamHandler(sys.stderr)
    handler.setFormatter(_LevelTagFormatter())
    level = logger.level
    logger.addHandler(handler)
    logger.setLevel(logging.WARNING if quiet else logging.INFO)
    try:
        yield
    finally:
        logger.removeHandler(handler)
        logger.setLevel(level)


class _LevelTagFormatter(logging.Formatter):
    """[WARN] のような短い見出しを付ける。"""

    def format(self, record):
        level = "WARN" if record.levelno == logging.WARNING else record.levelname
        return f"[{level}] {record.getMessage()}"


def _write_stdout(text: str) -> None:
    """端末の文字コードや改行変換に左右されないよう、UTF-8 のバイト列で書き出す。"""
    sys.stdout.flush()
    try:
        sys.stdout.buffer.write(text.encode("utf-8"))
        sys.stdout.buffer.flush()
    except BrokenPipeError:
        # `| head` などで受け手が先に終了した。終了処理での再度の書き出しも防ぐ
        os.dup2(os.open(os.devnull, os.O_WRONLY), sys.stdout.fileno())


def _convert(args) -> None:
    config = ConversionConfig.from_args(args)
    if args.input == "-":
        source = sys.stdin.buffer.read()
        source_name, default_dir = Path(args.input_name).name, Path(".")
    else:
        source = Path(args.input)
        source_name, default_dir = source.name, source.parent

    if args.output == "-":
        if not config.csv_output_dir:
            # 画像の置き場所がないため抽出しない。出力には未変換の要素として残る
            config = replace(config, image_extraction=False)
        conversion = convert_workbook(source, config, source_name)
        if conversion.documents:
            if config.csv_output_dir:
                write_conversion(replace(conversion, documents={}), config.csv_output_dir)
            _write_stdout(next(iter(conversion.documents.values())))
            return
    else:
        _, paths = convert_and_write(source, config, source_name, args.output, default_dir)
        if paths:
            print(summarize_paths(paths, config))
            return
    raise ExcelConversionError(f"Nothing to output: no convertible content found in {source_name}")


def main(argv=None):
    parser = build_argparser()
    args = parser.parse_args(argv)
    if args.output == "-" and args.split_by_sheet:
        parser.error("--split-by-sheet cannot be combined with -o - (standard output)")
    with _messages_on_stderr(args.quiet):
        try:
            _convert(args)
        except ExcelConversionError as e:
            print(f"[ERROR] {e}", file=sys.stderr)
            sys.exit(2)


if __name__ == "__main__":
    main()

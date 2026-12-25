# excel2md

[English](https://github.com/elvezjp/excel2md/blob/main/README.md) | [日本語](https://github.com/elvezjp/excel2md/blob/main/README_ja.md)

[![Elvez](https://img.shields.io/badge/Elvez-Product-3F61A7?style=flat-square)](https://elvez.co.jp/)
[![IXV Ecosystem](https://img.shields.io/badge/IXV-Ecosystem-3F61A7?style=flat-square)](https://elvez.co.jp/ixv/)
[![PyPI version](https://img.shields.io/pypi/v/excel2md?style=flat-square)](https://pypi.org/project/excel2md/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/Python-3.11+-blue?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Stars](https://img.shields.io/github/stars/elvezjp/excel2md?style=social)](https://github.com/elvezjp/excel2md/stargazers)

![excel2md conversion example: from Excel sheets to Markdown / CSV markdown / Mermaid flowchart](https://raw.githubusercontent.com/elvezjp/excel2md/main/docs/assets/example.png)

Excel to Markdown converter. Reads Excel workbooks (.xlsx/.xlsm) and automatically generates Markdown format output.

The default output is **CSV markdown**. It keeps the rows and columns of each sheet as CSV and adds links to images. Shapes are added as Mermaid when requested. The format is meant to let both AI and people read design documents and specifications written in Excel, and any information that is not written is listed at the end of the file.

The conversion follows fixed rules. excel2md itself does not use AI and does not connect to the network.

## Features

- **CSV Markdown Output**: Exports the whole print area as one CSV per sheet, without splitting it into tables
- **Check Against the Original**: Compares every CSV cell with the original Excel values, and writes the result and the information not included (unsupported formatting, shapes, and so on) at the end of the file
- **Mermaid Flowcharts**: Generates Mermaid diagrams from Excel shapes and tables. Descriptions of each shape's cell range and callout targets can be added
- **Image Extraction**: Extracts images from Excel files and outputs them as Markdown image links
- **Strikethrough Notes**: Lists the addresses of struck-through cells after the CSV, so that deleted items do not look valid
- **Standard Markdown Output**: A mode that detects tables and converts them to Markdown tables is also available
- **Hyperlink Support**: Multiple output modes (inline, footnote, plain text)
- **Split by Sheet**: Generate individual files per sheet
- **Customizable**: Detailed settings for formatting, alignment, and data processing

## Use Cases

- **Checking Code Against Design Documents**: Convert Excel design documents into a form that can be traced back to the original by cell address. AI or people then compare the result with the code
- **AI/LLM Processing**: CSV markdown format optimized for token efficiency
- **Document Generation**: Convert Excel specifications to Markdown
- **Flowchart Extraction**: Extract diagrams from Excel shapes
- **Data Migration**: Export Excel data to portable Markdown format
- **Version Control**: Track Excel changes in text-based format

## Documentation

- [CHANGELOG.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG.md) - Version history
- [CONTRIBUTING.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING.md) - Contribution guidelines
- [SECURITY.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY.md) - Security policy and best practices
- Technical specifications are kept at the repository root as `spec.md` and `spec_appendix.md`

## Installation

Requires Python 3.11 or higher.

```bash
pip install excel2md
# or with uv
uv add excel2md
```

After installation, the `excel2md` command is available on your `PATH`.

## Usage

```bash
excel2md input.xlsx
```
This generates:
- `input_csv.md`: CSV markdown format (default)
- `input_images/`: Image directory (if images exist)

`input_csv.md` is a single file with an explanation of the format before the CSV of the sheets, and the result of the check after it. The following is an excerpt of the output (`…` marks omitted parts). The explanations in the output are in Japanese.

````markdown
## 見積計算

```csv
見積計算 仕様（ダミー）,,,,
,,,,
品目,単価,数量,金額,判定
部品A,1200,3,3600,承認不要
部品B,850,10,8500,課長承認
旧部品C,400,2,800,承認不要
…
```

- **取り消し線**: A6:E6

…

- **照合した値**: 25
- **ステータス**: OK
- **出力していない情報**: 上付きと下付きの書式1個（値は普通の文字で出力している）: B9の「5」（上付き）
- **出力していない情報**: 印刷するヘッダーとフッター: 「社外秘 文書番号 D-001」
````

**Note**
- Output filenames and directories are based on input filename (e.g., `input.xlsx` → `input_csv.md`, `input_images/`)
- Output is saved in the same directory as input file (use `--csv-output-dir` to change)

### Adding Information for AI to Read

excel2md does not use AI. The options here add information that helps when you later have AI read the converted result.

In design documents, formulas, the way values look on the Excel screen, and shapes matter as well as calculated results. The following options add them to the same file, and the rows and columns of the CSV stay the same.

```bash
excel2md input.xlsx --value-mode both --excel-number-format --mermaid-enabled --mermaid-shape-positions --csv-front-matter
```

| Option | What it adds |
|--------|--------------|
| `--value-mode both` | A list of formulas (`D4: =B4*C4`) |
| `--excel-number-format` | Numbers and dates as shown on the Excel screen, such as `50%`, `007`, `R8.4.1` |
| `--mermaid-enabled` | Shapes and how they are connected (Mermaid) |
| `--mermaid-shape-positions` | Positions that Mermaid cannot express, such as each shape's cell range, the shapes inside a frame, and callout targets |
| `--csv-front-matter` | The hash of the source file, the conversion time and the result of the check. You can tell whether the document changed after the conversion |

- You give the resulting `input_csv.md` to AI yourself. The rows and columns of the CSV match the cells of the original, so you can go back to the original by address, as in "the unit price that differs is B5 of the design document". If the CSV does not start at A1, the metadata at the end (「Excel範囲」) shows the address of its top-left cell
- If the metadata at the end says `FAILED`, or lists information not included (「出力していない情報」), check that part in the original Excel file
- For documents with many shapes, `--shape-svg` writes drawings that people can compare with the original

### Common Examples

**Convert with Mermaid flowchart support:**
```bash
excel2md input.xlsx --mermaid-enabled
```

**Generate individual files per sheet:**
```bash
excel2md input.xlsx --split-by-sheet
```

**Specify CSV markdown output directory:**
```bash
excel2md input.xlsx --csv-output-dir ./output
# CSV markdown: ./output/input_csv.md
# Images: ./output/input_images/
```

**Read from standard input and write to standard output:**
```bash
rclone cat remote:folder/book.xlsx | excel2md - --input-name book.xlsx -o -
```
Neither the workbook nor the result is written to disk, even during the conversion. Images cannot be written to standard output, so they are not extracted and are listed under 「出力していない情報」 (information not in the output). If you need the images, specify where to save them with `--csv-output-dir`.

**Output standard Markdown only (no CSV output):**
```bash
excel2md input.xlsx -o output.md --no-csv-markdown-enabled
```

**Hyperlinks in Markdown syntax (the default is plain text, `text (URL)`):**
```bash
excel2md input.xlsx --hyperlink-mode inline
```

**Reduce token count (exclude CSV summary section):**
```bash
excel2md input.xlsx --no-csv-include-description
```

## Use as a Library

`excel2md` is also usable as a Python library.

```python
from excel2md import convert_to_markdown

# Pass a path, or raw xlsx bytes (handy for Pyodide / web uploads)
result = convert_to_markdown("input.xlsx", csv_output_dir="output")

print(result["markdown"])      # Generated Markdown string (CSV markdown by default)
print(result["output_path"])   # Where the .md file was written
```

Without `csv_output_dir`, the file is written to a temporary folder.

CLI options map 1:1 to keyword arguments (e.g. `mermaid_enabled=True`, `split_by_sheet=True`). For multiple conversions sharing the same configuration, use `ConversionConfig` + `ExcelConverter` directly.


### From source

```bash
git clone https://github.com/elvezjp/excel2md.git
cd excel2md
uv sync
```

See [CONTRIBUTING.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING.md) for the full developer setup.


## Key Options

### Output Control

| Option | Default | Description |
|--------|---------|-------------|
| `--input-name` | stdin | Original file name when the input is `-` (standard input). Used in the headings, the source file name and the output file names |
| `--split-by-sheet` | false | Generate individual files per sheet |
| `--csv-markdown-enabled` | true | Enable CSV markdown output |
| `--csv-output-dir` | Same as input | Output directory for CSV markdown and images |
| `--csv-include-description` | true | Include summary section in CSV output |
| `--csv-include-metadata` | true | Include validation metadata in CSV output |
| `--csv-front-matter` | false | Write the source file and its hash, sheet ranges, version, time and verification result as YAML at the top of CSV output |
| `--image-extraction` | true | Enable image extraction (CSV markdown only) |
| `--hidden-policy` | ignore | Hidden rows and columns. Their values are written by default. With `exclude`, the rows and columns stay and their values are left empty |
| `-o`, `--output` | - | Output file path for standard Markdown (used with `--no-csv-markdown-enabled`). For CSV markdown, it is used only as the start of the file names made by `--split-by-sheet`. With `-`, either format is written to standard output (cannot be used with `--split-by-sheet`) |

### Hyperlink Formats

Set with `--hyperlink-mode`. The default is `footnote`. CSV markdown does not support footnotes, so `footnote` and `both` give the same output as `inline_plain` there.

| Mode | Description | Output Example |
|------|-------------|----------------|
| `inline` | Markdown format | `[text](URL)` |
| `inline_plain` | Plain text format | `text (URL)` |
| `footnote` | Footnote format | `text[^1]` + `[^1]: URL` |
| `text_only` | Display text only | `text` |
| `both` | Inline + footnote | Both formats |

### Mermaid Flowcharts

| Option | Default | Description |
|--------|---------|-------------|
| `--mermaid-enabled` | false | Enable Mermaid conversion |
| `--mermaid-detect-mode` | shapes | Detection mode: `shapes` (from shapes; the only mode for CSV markdown), `column_headers`, `heuristic` (from tables; standard Markdown only) |
| `--mermaid-direction` | TD | Flowchart direction: `TD`, `LR`, `BT`, `RL` |
| `--mermaid-keep-source-table` | true | Output original table along with Mermaid (standard Markdown only) |
| `--mermaid-shape-positions` | false | After the Mermaid block, describe each shape's cell range, enclosed shapes, callout target, and color (with `--mermaid-enabled` in `shapes` mode; not available with `--read-only`) |

### Shape SVG for Review

| Option | Default | Description |
|--------|---------|-------------|
| `--shape-svg` | false | Write an SVG of the shapes and nearby cells to `<file name>_shapes/<sheet name>.svg`, for people to check the conversion against the original. The Markdown is unchanged. Not available with `--read-only` |

### Table Processing

Except for `--no-print-area-mode`, these apply only to standard Markdown.

| Option | Default | Description |
|--------|---------|-------------|
| `--header-detection` | first_row | Treat first row as header |
| `--align-detection` | numbers_right | Right-align numeric columns |
| `--max-cells-per-table` | 200000 | Maximum cells per table |
| `--no-print-area-mode` | used_range | Behavior when print area not set |


### Verifying the Output

The CSV markdown ends with the result of comparing every CSV cell with the original Excel values. To check a file again later:

```bash
excel2md-verify input.xlsx input_csv.md
```

Differences are reported as `FAILED` with the cell address and both values. Information that does not appear in the CSV, such as shapes, charts, comments, superscripts and subscripts, and the fact that rows and columns are hidden, is listed as information not included (「出力していない情報」).

The check uses the settings of the conversion, which are recorded in the verification metadata (「既定と異なる設定」). A file converted with `--no-csv-include-metadata` has no such record, so if it was converted with settings other than the defaults, write the same settings in a YAML file and pass it with `--config` (PyYAML is required). Without it, the result may be `FAILED` even when the content is correct.

If a workbook does not store the calculated results of its formulas (for example, when it was made with a tool other than Excel), the values cannot be written and the result is `FAILED`. Open and save it in Excel once, and it can be converted.

### Number and Date Display

| Option | Default | Description |
|--------|---------|-------------|
| `--value-mode` | `display` | Output of cells with formulas (`display`: calculated results / `formula`: the formulas / `both`: the CSV holds the results, and a list of formulas such as `D4: =B4*C4` follows it) |
| `--excel-number-format` | false | Write numbers, dates and times as Excel displays them (for example `50%`, `007`, `2026/4/1 9:30`, `R8.4.1`). Without it: `0.5`, `7`, `2026-04-01` |

### Advanced Options

List all options:

```bash
excel2md --help
```

Key advanced options:
- Cell merge policy
- Date/number format control
- Whitespace handling
- Markdown escape level
- Hidden row/column policy
- Locale-specific formatting

`--read-only` cannot read merged cells, hyperlinks, hidden rows and columns, or column widths. For workbooks that use them, link targets and shape positions are not written, and the check may end in `FAILED`.


## Output Examples

Real input / output samples (including images) live under [docs/examples/](https://github.com/elvezjp/excel2md/tree/main/docs/examples). It contains:

- Input `.xlsx` files
- `output-default/` — default mode (CSV markdown + image extraction)
- `output-markdown/` — standard Markdown mode (`--no-csv-markdown-enabled`)
- `output-mermaid/` — Mermaid flowchart enabled (`--mermaid-enabled`)
- `output-ai/` — the options from "Adding Information for AI to Read", plus the SVG for checking shapes (`--shape-svg`)
- `output-macro/` — conversion of an `.xlsm` (macro-enabled) workbook

The regeneration commands for each pattern are documented in [docs/examples/README.md](https://github.com/elvezjp/excel2md/blob/main/docs/examples/README.md).


## Directory Structure

```
excel2md/
├── excel_to_md.py          # Entry point
├── excel2md/               # Main package
├── tests/                  # Test suite
├── spec.md                 # Specification
├── spec_appendix.md        # Specification appendix
├── scripts/                # Development scripts (benchmarks, etc.)
├── docs/                   # Documentation
├── pyproject.toml          # Project metadata
├── LICENSE                 # MIT License
├── README.md / _ja.md     # README (English / Japanese)
├── CONTRIBUTING.md / _ja.md # Contribution guide (English / Japanese)
├── SECURITY.md / _ja.md   # Security policy (English / Japanese)
└── CHANGELOG.md / _ja.md  # Version history (English / Japanese)
```

Past release source trees are no longer kept as directories. See [CHANGELOG.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG.md) for the version history, or the git commit history if you need the actual source of an older release.

## Security

For security concerns, please see [SECURITY.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY.md).

**Key security notes:**
- Only process Excel files from trusted sources
- excel2md does not save changes to input workbooks; use `--read-only` when you prefer openpyxl read-only loading
- Excel macros are not executed
- No AI or external service is used for the conversion. Files are processed locally, without connecting to the network
- Sanitize Markdown output to prevent injection

## Contributing

Contributions are welcome! See [CONTRIBUTING.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING.md) for details.

- Report bugs via [GitHub Issues](https://github.com/elvezjp/excel2md/issues)
- Submit pull requests for improvements
- Follow existing code style
- Add tests for new features

## Changelog

See [CHANGELOG.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG.md) for details.

## Background

This tool was created during the development of **IXV**, an AI development ecosystem designed for Japanese engineering teams.

IXV delivers a methodology and OSS that put AI to practical use in real development workflows. This repository publishes a portion of that work.

## License

MIT License - See [LICENSE](https://github.com/elvezjp/excel2md/blob/main/LICENSE) for details.

## Contact

- **Email**: info@elvez.co.jp
- **Company**: Elvez, Inc.

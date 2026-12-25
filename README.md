# excel2md

[English](https://github.com/elvezjp/excel2md/blob/main/README.md) | [日本語](https://github.com/elvezjp/excel2md/blob/main/README_ja.md)

[![Elvez](https://img.shields.io/badge/Elvez-Product-3F61A7?style=flat-square)](https://elvez.co.jp/)
[![IXV Ecosystem](https://img.shields.io/badge/IXV-Ecosystem-3F61A7?style=flat-square)](https://elvez.co.jp/ixv/)
[![PyPI version](https://img.shields.io/pypi/v/excel2md?style=flat-square)](https://pypi.org/project/excel2md/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/Python-3.10+-blue?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Stars](https://img.shields.io/github/stars/elvezjp/excel2md?style=social)](https://github.com/elvezjp/excel2md/stargazers)

![excel2md conversion example: from Excel sheets to Markdown / CSV markdown / Mermaid flowchart](https://raw.githubusercontent.com/elvezjp/excel2md/main/docs/assets/example.png)

Excel to Markdown converter. Reads Excel workbooks (.xlsx/.xlsm) and automatically generates Markdown format output.

## Features

- **Smart Table Detection**: Automatically detects Excel print areas and converts them to Markdown tables
- **Grid-paper specifications**: Sheets become headings, text, lists, tables, images and shapes, in their original order
- **CSV Markdown Output**: Exports entire sheets in CSV format with validation metadata (`--csv-markdown-enabled`)
- **Image Extraction**: Extracts images from Excel files and outputs them as Markdown image links
- **Text in shapes**: Text boxes, callouts and the lines between shapes are written as text; callouts show the cell or shape they point at
- **Charts, SmartArt and comments**: Charts become tables of their values, SmartArt becomes nested lists, and cell comments are listed
- **Colours and hidden content**: Notes describe colours that carry meaning (standard Markdown) and rows, columns and sheets hidden in Excel (both formats)
- **Form controls and validation**: Check boxes and option buttons appear in their cells with their state (☑ / ☐), and drop-down choices and header/footer text are listed
- **Mermaid Diagrams**: Generates flowcharts and sequence diagrams from Excel shapes and tables (`--mermaid-enabled`), including lines between boxes made of cells, as in ER diagrams
- **Hyperlink Support**: Multiple output modes (inline, footnote, plain text)
- **Split by Sheet**: Generate individual files per sheet
- **Customizable**: Detailed settings for formatting, alignment, and data processing

## Use Cases

- **Document Generation**: Convert Excel specifications to Markdown
- **AI/LLM Processing**: CSV markdown format optimized for token efficiency
- **Flowchart Extraction**: Extract diagrams from Excel shapes
- **Data Migration**: Export Excel data to portable Markdown format
- **Version Control**: Track Excel changes in text-based format

## Documentation

- [CHANGELOG.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG.md) - Version history
- [CONTRIBUTING.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING.md) - Contribution guidelines
- [SECURITY.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY.md) - Security policy and best practices
- Technical specifications are kept at the repository root as `spec.md` and `spec_appendix.md`

## Installation

Requires Python 3.10 or higher.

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
- `input.md`: standard Markdown
- `input_images/`: Image directory (if images exist)

**Note**
- Output filenames and directories are based on input filename (e.g., `input.xlsx` → `input.md`, `input_images/`)
- Output is saved in the same directory as input file (use `-o` to choose the file, or `--csv-output-dir` to choose the directory)
- The exit code is 2 when the output cannot be written or there is nothing to convert

### Common Examples

**Show all options and the version:**
```bash
excel2md --help
excel2md --version
```
If the `excel2md` command is not on your PATH, use `python -m excel2md`.

**Convert diagrams to Mermaid:**
```bash
excel2md input.xlsx --mermaid-enabled
```

**Generate individual files per sheet:**
```bash
excel2md input.xlsx --split-by-sheet
```

**Choose the output file:**
```bash
excel2md input.xlsx -o output/spec.md
# Images: output/spec_images/
```

**Use standard input and output:**
```bash
cat input.xlsx | excel2md - -o - --input-name input.xlsx > output.md
```
Only the Markdown goes to standard output; warnings go to standard error. Images are written only when `--csv-output-dir` is given.

**Specify the output directory:**
```bash
excel2md input.xlsx --csv-output-dir ./output
# Markdown: ./output/input.md
# Images: ./output/input_images/
```

**Output CSV markdown (the default format up to v2):**
```bash
excel2md input.xlsx --csv-markdown-enabled
# input_csv.md
```

**Plain text hyperlinks (no Markdown syntax):**
```bash
excel2md input.xlsx --hyperlink-mode inline_plain
```

**Reduce the token count of CSV markdown (exclude the summary section):**
```bash
excel2md input.xlsx --csv-markdown-enabled --no-csv-include-description
```

**Check that nothing is missing from the result:**
```bash
excel2md-verify input.xlsx input.md
```
Checks that the cell values and the text in shapes are in the Markdown, and lists what is missing with its cell. Give the same options as for the conversion, such as `--hidden-policy exclude`.

## Use as a Library

`excel2md` is also usable as a Python library.

```python
from excel2md import convert_to_markdown

# Pass a path, bytes, or a file object. No files are created
result = convert_to_markdown("input.xlsx")

result["markdown"]    # Generated Markdown string
result["documents"]   # File name -> Markdown (one per sheet with split_by_sheet=True)
result["files"]       # Path relative to the Markdown -> bytes of the extracted image
result["warnings"]    # Warnings, such as elements that could not be converted

# Give output_path to write files, including images
convert_to_markdown("input.xlsx", output_path="output/spec.md")
```

`ExcelConversionError` (or a subclass) is raised when conversion is not possible. Warnings and progress are also sent to the `excel2md` logger.

CLI options map 1:1 to keyword arguments (e.g. `mermaid_enabled=True`, `split_by_sheet=True`). For multiple conversions sharing the same configuration, use `ConversionConfig` + `ExcelConverter` directly.


### From source

```bash
git clone https://github.com/elvezjp/excel2md.git
cd excel2md
uv sync
```

See [CONTRIBUTING.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING.md) for the full developer setup.


## Use with AI Agents

[skills/excel2md](https://github.com/elvezjp/excel2md/tree/main/skills/excel2md) is an Agent Skill that tells agents such as Claude how to run excel2md and check its output. For Claude Code, copy the folder to `~/.claude/skills/` or to `.claude/skills/` in your project. It requires excel2md 3.0 or later.

## Key Options

### Output Control

| Option | Default | Description |
|--------|---------|-------------|
| `--split-by-sheet` | false | Generate individual files per sheet |
| `--csv-markdown-enabled` | false | Output CSV markdown instead of standard Markdown |
| `--csv-output-dir` | Same as input | Output directory for the Markdown and images (`-o` takes precedence) |
| `--csv-include-description` | true | Include summary section in CSV output |
| `--csv-include-metadata` | true | Include validation metadata in CSV output |
| `--image-extraction` | true | Enable image extraction |
| `-o`, `--output` | - | Output file path (`-` for standard output) |

### Hyperlink Formats

| Mode | Description | Output Example |
|------|-------------|----------------|
| `inline` | Markdown format | `[text](URL)` |
| `inline_plain` | Plain text format | `text (URL)` |
| `footnote` | Footnote format | `[text][^1]` + `[^1]: URL` |
| `text_only` | Display text only | `text` |
| `both` | Inline + footnote | Both formats |

### Mermaid Diagrams

| Option | Default | Description |
|--------|---------|-------------|
| `--mermaid-enabled` | false | Enable Mermaid conversion |
| `--mermaid-detect-mode` | shapes | Detection mode: `shapes`, `column_headers`, `heuristic` |
| `--mermaid-direction` | TD | Flowchart direction: `TD`, `LR`, `BT`, `RL` |
| `--mermaid-keep-source-table` | true | Output original table along with Mermaid |

### Table Processing

| Option | Default | Description |
|--------|---------|-------------|
| `--header-detection` | first_row | How to choose the header row (none / first_row / heuristic) |
| `--value-mode` | display | Output displayed values, formulas, or both (display / formula / both) |
| `-q`, `--quiet` | off | Show only warnings and errors, not progress |
| `--align-detection` | numbers_right | Right-align numeric columns |
| `--max-cells-per-table` | 200000 | Maximum cells per table |
| `--no-print-area-mode` | used_range | Behavior when print area not set |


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


## Output Examples

Real input / output samples (including images) live under [docs/examples/](https://github.com/elvezjp/excel2md/tree/main/docs/examples). It contains:

- Input `.xlsx` files
- `output-markdown/` — default mode (standard Markdown + image extraction)
- `output-csv/` — CSV markdown (`--csv-markdown-enabled`)
- `output-design/` — a grid-paper specification
- `output-mermaid/` — Mermaid flowchart enabled (`--mermaid-enabled`)

The regeneration commands for each pattern are documented in [docs/examples/README.md](https://github.com/elvezjp/excel2md/blob/main/docs/examples/README.md).


## Directory Structure

```
excel2md/
├── excel_to_md.py          # Entry point
├── excel2md/               # Main package
├── tests/                  # Test suite
├── spec.md                 # Specification
├── spec_appendix.md        # Specification appendix
├── skills/                 # Skill for AI agents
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

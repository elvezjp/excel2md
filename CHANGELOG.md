# Changelog

[English](./CHANGELOG.md) | [日本語](./CHANGELOG_ja.md)

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Breaking Changes
- The default output is now standard Markdown instead of CSV markdown, so that headings, text, tables and shapes in specifications keep their original order
  - The output file is named `book.md` instead of `book_csv.md`
  - To keep the previous format, use `--csv-markdown-enabled` on the command line or `csv_markdown_enabled=True` in the library
  - Nothing changes if you already use `--no-csv-markdown-enabled` or `csv_markdown_enabled=False`
- `--csv-output-dir` also applies to standard Markdown (it was ignored before)
- Standard Markdown also writes no file and exits with code 2 when there is nothing to convert

### Added
- Shapes, lines, charts, SmartArt and other objects that could not be converted are now reported both as warnings and in the output ([#53](https://github.com/elvezjp/excel2md/issues/53))
- Mermaid: line ends not attached to a shape are connected to a nearby shape, and short text boxes next to a line become its label
- Resource limits against malicious workbooks ([#54](https://github.com/elvezjp/excel2md/issues/54)). XML with a DTD, files that unzip to a huge size, and huge merged ranges raise `WorkbookLimitError` before loading; oversized sheets are reduced to the cells with values, or truncated with a notice (`--max-uncompressed-mb` / `--max-cells-per-sheet`)
- `-o` now also works for CSV Markdown and writes to exactly that path. Output directories are created automatically
- Standard input and output (`excel2md - -o -`, `--input-name`) ([#55](https://github.com/elvezjp/excel2md/issues/55))
- Library: file objects as input, the `source_name` argument, and `documents` / `files` / `warnings` in the result
- `--version`, `--quiet` and `python -m excel2md`. `--help` now groups options by purpose and describes every one
- Ships type information (`py.typed`)
- Standard Markdown separates each sheet into headings, text, lists, tables and code, including "grid paper" sheets whose tables are drawn with merged cells or borders only
- Standard Markdown also extracts images and links them where they appear
- Charts (including chart sheets) are output as tables of their values, SmartArt as nested lists, and cell comments as a list
- Text in shapes and the lines between them are written as text, so their content is kept without `--mermaid-enabled`. Callouts also show the cell or shape they point at
- Mermaid: block arrows placed between two shapes are treated as lines
- Sample design document `docs/examples/test_design.xlsx` and its converted output
- Agent Skill that tells AI agents how to use excel2md (`skills/excel2md`)
- Plain Markdown: content shown only by cell fills, such as bars in a schedule, is written as `■`, and struck-through text as `~~`
- Plain Markdown: merged headers of two or three rows are joined into one row, such as "Plan / Owner"
- Cells with a `HYPERLINK` formula are written as links
- Twenty-one dummy business workbooks with tests of their converted output (`tests/fixtures/business/`)
- Plain Markdown: notes written just right of a table row are added as its last column
- Form controls such as check boxes, option buttons and combo boxes are output in the cells they lie on (they were silently lost before)
- Drop-down choices, conditions and prompts of data validations, and header/footer text are output
- Frames and swimlanes in drawings are output as Mermaid `subgraph`s and in the list of shapes
- Colours used on part of a table, or explained in the sheet, are described after the table
- A note tells which rows, columns and sheets are hidden in Excel
- The alternative text of images is output
- Headers using "Center Across Selection" are joined like merged headers
- Weekday, year-month and fraction number formats
- A note lists cells left out because they are outside the print area
- The conditions and colours of conditional formatting are output
- Sequence diagrams drawn with shapes become Mermaid `sequenceDiagram`s (#53)
- Lines between boxes made of cells are output as connections, for ER diagrams and flows (#53)
- JSON and XML examples become code blocks
- Indentation inside table columns is kept, so that the hierarchy is visible
- `excel2md-verify` also checks standard Markdown. It looks for the cell values and the text in shapes, and lists what is missing with its cell. Conversion options and several files from `--split-by-sheet` can be given

### Fixed
- Links to images placed outside the cells with content were missing from CSV Markdown when the sheet had no print area
- Multiple print areas could not be parsed, so the whole sheet was output. CSV now uses their bounding rectangle and leaves cells outside every area empty
- The time part of date-time cells was dropped
- In standard Markdown, footnote/link syntax and `<br>` were escaped and did not work, and `|` was escaped twice. Columns of decimals or negative numbers are now right-aligned too
- Workbooks containing a chart sheet crashed
- `--split-by-sheet` overwrote sheets whose names became identical after replacing symbols; a number is now appended
- `--hidden-policy exclude` had no effect on CSV Markdown or hidden sheets, and only the first of several adjacent hidden columns was recognized
- `excel2md-verify` always reported FAILED for the default multi-sheet output
- Only the first shape or image of a group was output
- Only one image was output when several started in the same cell
- Mermaid: arrow heads were ignored, some shapes such as hexagons produced invalid syntax, and a node named `end` broke the diagram. Flow inference now applies only to drawings without any line
- The exit code was 0 when writing failed or there was nothing to convert; it is now 2
- Converting bytes left a temporary folder behind every time
- CSV Markdown showed `.xlsx` as the source file name even for `.xlsm`
- Formulas without a stored result (e.g. in workbooks created by programs) were output as blanks. The formula is now output, with a warning
- `--value-mode formula` / `both` had no effect
- `--header-detection none` / `heuristic` produced Markdown that does not render as a table
- Charts and other objects in workbooks created by openpyxl were not reported as unconverted
- Standard Markdown could lose content, such as rows below a row with a single value, the table below a merged title, and every column but the first in rows taken as code
- Tables containing URLs could be taken as source code
- `<` was not escaped in standard Markdown, so text such as `<div>` disappeared when rendered
- A single unsupported chart could prevent the whole workbook from opening
- Mermaid: names and group names containing symbols could break diagrams made from tables
- Plain Markdown: a line with a label and its value, such as a date, was taken for a heading
- Columns with negative numbers written as `▲100` / `△100` were not right-aligned
- Plain Markdown: list levels made with leading spaces or cell indents were lost
- Plain Markdown: a note such as "（単位：千円）" was used as the table title
- `--read-only` ignored print areas and output content outside them
- In the CSV format, line breaks in the text of a cell holding an image split its record over several lines
- In the CSV format, a cell holding only ``` ended the CSV block early
- In Mermaid charts made from tables, nodes named like "group1" clashed with the groups
- Borderless tables were split when a shape or chart lay beside them
- Separate diagrams on one sheet were merged into one Mermaid chart, out of order with the text
- A line holding only a link became the title of the table below
- Comments without an author showed "None"
- Dates shown only as a weekday (format `aaa`) were output as numbers such as 46113
- Two-row headers without horizontal merges, such as day and weekday, were not joined
- The first row of tables without a header became the header (when rows start with serial numbers or "□")
- Mermaid: labels with `[` `]` `{` `}` `|` `'` showed stray `&` characters, and labels starting with `` ` `` broke the diagram
- Standard Markdown: text starting with "1.5" or "3.1 ..." became a numbered list item such as "1. 5"
- The part after `#` was lost from external links
- CSV Markdown: sheets referred to by data validations and the like gained empty rows
- Data validations for dates and times were not output
- Standard Markdown: links in joined headers left unused footnotes
- Standard Markdown: colours in the first row of tables without a header were missing from the colour notes
- `--percent-divide-100` did not divide values with thousands separators, and added rounding errors
- Standard Markdown: with `--merge-policy expand`, joined headers lost the names of the second and later columns
- Standard Markdown: outline items starting with "---" or "#" became rules or headings
- The validation metadata of CSV Markdown compared the output size with itself and was always OK

### Changed
- Numbers and times now follow Excel's number formats (e.g. `0.125` → `12.5%`, `7` → `0007`, `1234567` → `1,234,567`). Use `--no-prefer-excel-display` for the stored values. Dates are still normalized to `YYYY-MM-DD`
- The library no longer creates files unless an output location is given. `output_path` and `result` are then `None` and images are in `files`. Previously they were written to a temporary folder
- The library sends warnings and progress to the `excel2md` logger instead of standard error
- Removed the footnote warning shown for the default link style in CSV Markdown (the output is unchanged)
- The `safe` escape level of standard Markdown now escapes only the characters that need it (e.g. `2024\-01\-01` → `2024-01-01`)
- Mermaid: text boxes and callouts without lines are written as text instead of flowchart nodes. Flow is guessed for drawings without lines only when they mostly use flowchart shapes
- Plain Markdown: flowcharts, shape text, charts and SmartArt are placed between the text at their position on the sheet
- Workbooks with many merged cells load faster (40 grid-paper sheets with about 25,000 merged boxes: from about 20 to 5 seconds)
- Wide tables convert faster (1,000 columns by 150 rows: from about 12 to 4 seconds)
- In standard Markdown tables, the rows below the top of a vertically merged cell show "〃" instead of a blank (with `--merge-policy top_left_only`)
- Split large functions and modules, without changing the output. `--escape-pipes`, which has no effect, is no longer in the help but still accepted
- `excel2md-verify` exits with code 2, instead of ignoring the config file, when it has unknown options or cannot be read without PyYAML

## [2.3.0] - 2026-07-02

### Performance
- **Skipped the normal-Markdown pipeline when CSV markdown output is enabled (the default)** ([#26](https://github.com/elvezjp/excel2md/issues/26), [#10](https://github.com/elvezjp/excel2md/issues/10))
  - `runner.run()` used to run table detection, extraction, format dispatch, Markdown formatting, and footnote management for every sheet and then discard the result whenever CSV markdown output was enabled
  - Conversion output is unchanged; benchmark: 50,000 cells 1.05s → 0.45s, 200,000 cells 4.87s → 1.88s (about 60% faster)
- **Shapes-mode Mermaid extraction now runs once per sheet** ([#26](https://github.com/elvezjp/excel2md/issues/26))
  - Previously executed twice with identical arguments (once for the discarded normal Markdown, once for CSV markdown), each opening the xlsx ZIP and building a full-sheet cell grid
- **`grid_to_tables()` accepts a pre-built `merged_lookup`** ([#26](https://github.com/elvezjp/excel2md/issues/26))
  - Eliminates rebuilding the same merged-cell lookup for the same print area; built internally when omitted, so existing callers are unaffected

### Added
- **`excel2md.drawing_index.WorkbookDrawingIndex`** — parses the xlsx ZIP (workbook.xml / workbook.xml.rels / sheet rels) once per workbook and resolves sheet name → drawing path / image relationships ([#26](https://github.com/elvezjp/excel2md/issues/26))
  - Replaces the nearly identical ~60-line resolution logic that was duplicated in `image_extraction.py` and `mermaid_generator.py`, each of which reopened the ZIP per sheet
  - Sheets without drawings now skip the Mermaid cell-grid construction entirely
- Benchmark script `scripts/benchmark_issue26.py` for measuring conversion time on generated fixtures (50k/200k cells, merged cells, multi-sheet Mermaid)

### Changed
- Repository layout: replaced the version-numbered source directory (`v2.2.1/`) and the `versions/` snapshot archive with a flat layout at repo root; past releases are still fully preserved in git history and documented in this changelog. `docs/examples/` was flattened the same way. Removed the now-obsolete Dependabot "older versions" dismissal policy from SECURITY.md since duplicate alerts no longer occur ([#11](https://github.com/elvezjp/excel2md/issues/11))

### Tests
- Added `TestIssue26CsvOnlySkipsNormalMarkdown` (CSV-only path must not run table detection/extraction; shapes Mermaid runs exactly once per sheet) and `tests/test_drawing_index.py` (6 cases) — 336 tests total

### Documentation
- Added the implementation plan and measurement record at `docs/20260702issue26_performance_plan.md`
- Updated `spec.md` to v2.3 (module list, dependency graph, overall processing flow, root-relative commands)
- Regenerated the example outputs under `docs/examples/` with v2.3.0; contents match the previous outputs except for generation timestamps and the version line, confirming the performance changes do not affect conversion output. Documented the `mkdir -p` prerequisite for the `-o` regeneration commands in `docs/examples/README.md`

## [2.2.1] - 2026-05-14

### Added
- **Library-level exception types: `ExcelConversionError` (base) and `WorkbookOpenError`** ([#36](https://github.com/elvezjp/excel2md/issues/36))
  - Exposed from both `excel2md` and `excel_to_md` so library consumers can catch conversion errors without inspecting strings

### Changed
- **`load_workbook_safe()` no longer calls `sys.exit(2)` on open failures; it now raises `WorkbookOpenError` instead** ([#36](https://github.com/elvezjp/excel2md/issues/36))
  - Previously, passing a bad path or corrupt bytes to `ExcelConverter` / `convert_to_markdown` terminated the caller's entire process — unacceptable for the PyPI-published reusable API (Pyodide / MCP servers / notebooks / web services)
  - The original openpyxl exception is preserved via `raise ... from e` (accessible as `__cause__`)
  - CLI behavior is unchanged: `cli.main()` now catches `ExcelConversionError`, prints `[ERROR] ...` to stderr, and exits with code 2 — same user experience as before
- Bumped `excel2md.__version__` to `"2.2.1"` (was still `"2.2.0"` after the v2.2.0 → v2.2.1 directory copy)

### Fixed
- **Fixed CSV markdown leaking content outside the declared print area when out-of-area images existed** ([#14](https://github.com/elvezjp/excel2md/issues/14))
  - `runner.run()` expanded `union_area` to cover every image position reported by `extract_images_from_sheet`, so an image placed outside the print area dragged the CSV output range with it and pulled in unrelated cell values
  - The expansion contradicted both the v2.1.0 spec (§"印刷領域内のみが変換対象となる") and the v1.8-and-earlier behavior
  - Removed the expansion block; `extract_print_area_for_csv()` iterates strictly within the declared print area and out-of-area `cell_to_image` entries are now ignored
  - Note: `extract_images_from_sheet` is still invoked, so image files outside the print area may still be written to disk. That side effect is tracked separately and out of scope for this fix.

### Changed
- Added new active development directory `v2.2.1/`. `v2.2.0/` is preserved as a frozen snapshot at the v2.2.0 release point, per the repository versioning policy (existing `v*/` directories are frozen; new versions go into a new directory)
- **Repository layout: moved past version directories (`v1.7`, `v1.8`, `v2.0`, `v2.0.1`, `v2.1.0`, `v2.1.1`, `v2.2.0`) under `versions/`** ([#11](https://github.com/elvezjp/excel2md/issues/11))
  - The active development directory (`v2.2.1/`) remains at the repository root
  - `pyproject.toml`'s sdist `exclude` was consolidated to `versions/**`; the wheel/sdist contents shipped to PyPI are unchanged
  - All moves are recorded as git renames, preserving history
- Added `versions/README.md` describing the purpose of the directory and that its contents are not published to PyPI

### Tests
- Added `TestIssue14CsvPrintAreaRespect` to `tests/test_runner_regression.py` covering an A1:B2 print area with an out-of-area image at (5, 5) and out-of-area data cells — asserts the declared range stays `A1:B2` and that neither the outside image link nor the out-of-area cell values leak into the CSV output
- **Added test coverage for `.xlsm` (macro-enabled workbook) support** ([#43](https://github.com/elvezjp/excel2md/issues/43))
  - Added `v2.2.1/tests/fixtures/test_macro.xlsm` (basic table + a sheet containing VBA macros)
  - Added `v2.2.1/tests/test_xlsm_support.py` — regression-checks that the openpyxl default (`keep_vba=False`) discards the VBA binary, that the project's `workbook_loader.load_workbook_safe` opens `.xlsm`, that both path and bytes inputs convert successfully, that the basic table parity-matches an equivalent `.xlsx`, and that no macro-induced side effects appear during conversion

### Documentation
- Documented `.xlsm` support scope (read-only, VBA discarded, macros not executed) and the new fixture in `v2.2.1/spec.md` §3.1.1 / §11.3 ([#43](https://github.com/elvezjp/excel2md/issues/43))
- Clarified in `SECURITY.md` / `SECURITY_ja.md` that `.xlsm` files are loaded via `openpyxl.load_workbook(..., keep_vba=False)`, so the VBA binary is discarded and auto-run macros such as `Auto_Open` / `Workbook_Open` are never triggered ([#43](https://github.com/elvezjp/excel2md/issues/43))
- Added v2.2.1 example outputs under `docs/examples/v2.2.1/` (samples for `test_standard.xlsx`, `test_mermaid.xlsx`, and `test_macro.xlsm`) and updated `docs/examples/README.md` with the `.xlsm` generation commands

## [2.2.0] - 2026-05-13

### Added
- **Library API surface**: `ConversionConfig`, `ExcelConverter`, and `convert_to_markdown` are now exposed from both `excel2md` and `excel_to_md` ([#16](https://github.com/elvezjp/excel2md/issues/16))
  - `convert_to_markdown(data: bytes | str | Path, **opts) -> dict` — one-shot convenience for non-CLI callers (Pyodide / MCP servers / notebooks / web services)
  - `ConversionConfig` — type-hinted dataclass mirroring CLI options, with `from_args()` and `to_opts_dict()` helpers
  - `ExcelConverter` — reusable class wrapping config + bytes-in/dict-out conversion
- Pure Python implementation works inside Pyodide via `micropip.install('excel2md')`; no native dependencies
- GitHub Actions Trusted Publisher workflows for PyPI and TestPyPI publishing ([#19](https://github.com/elvezjp/excel2md/issues/19))
  - `.github/workflows/publish.yml` — tag-triggered production release
  - `.github/workflows/publish-testpypi.yml` — manual TestPyPI rehearsal
  - See [docs/20260513_pypi_trusted_publisher_setup.md](docs/20260513_pypi_trusted_publisher_setup.md) for administrator setup
- **First public release on PyPI as `excel2md`**
- Registered the standalone verification CLI as `excel2md-verify` under `project.scripts` ([#38](https://github.com/elvezjp/excel2md/issues/38))

### Fixed
- **Fixed missing `verify_csv_markdown` module that silently disabled CSV Markdown verification metadata** ([#38](https://github.com/elvezjp/excel2md/issues/38))
  - `csv_export.py` imported the sibling file `v2.2.0/verify_csv_markdown.py` via a `sys.path` hack, but the module was not included in the wheel/sdist
  - In development it only resolved because Python automatically prepends the cwd to `sys.path` when running scripts; after `pip install` users hit `[WARN] Failed to append verification metadata: No module named 'verify_csv_markdown'` and the verification metadata block was dropped
  - Moved `verify_csv_markdown.py` into `v2.2.0/excel2md/` and switched to a relative import (`from .verify_csv_markdown import ...`)

### Changed
- `runner.run()` internally normalizes both `argparse.Namespace` (CLI) and `ConversionConfig` (library) inputs. CLI behavior is unchanged; the inline options dictionary was replaced with `ConversionConfig.to_opts_dict()`, with a roundtrip test guaranteeing exact equivalence
- `pyproject.toml` `authors` now includes `email = "info@elvez.co.jp"` for PyPI metadata
- Added new active development directory `v2.2.0/`. `v2.1.1/` is preserved as a frozen snapshot at the v2.1.1 release point (commit 034fa57), per the repository versioning policy (existing `v*/` directories are frozen; new versions go into a new directory)

### Notes
- `v2.1.1/` was assigned an internal version number only and was never published to PyPI; `v2.2.0` is the first PyPI release
- The frozen `v2.1.1/` snapshot does **not** contain the library API (`ConversionConfig` / `ExcelConverter` / `convert_to_markdown`) introduced in this release — those are only present in `v2.2.0/`

## [2.1.1] - 2026-05-11

### Fixed
- **Restored backward-compatible re-exports of `is_code_block` and `build_code_block_from_rows`** ([#15](https://github.com/elvezjp/excel2md/issues/15))
  - Both symbols moved into `excel2md.table_formatting` in v2.0 and stopped being importable from the top-level `excel2md` / `excel_to_md` modules
  - Re-exported from `excel2md/__init__.py` and `excel_to_md.py` to restore the v1.8 public API surface
- **Fixed inconsistent return arity from `extract_table()` on truncation path** ([#24](https://github.com/elvezjp/excel2md/issues/24))
  - The `max_cells_per_table` truncation branch returned a 3-tuple while `runner.run()` unpacked a 4-tuple, raising `ValueError`
  - Truncation path now returns the 4-tuple `(md_rows, note_refs, True, table_title)`
- **Fixed duplicated footnote numbering across multiple tables** ([#25](https://github.com/elvezjp/excel2md/issues/25))
  - `runner.run()` passed the same `global_footnote_start` to every table, causing `[^1]` to be re-issued and references to become ambiguous
  - Now advances the start counter by `len(note_refs)` after each table, so `footnote_scope=book` numbers sequentially across the workbook and `footnote_scope=sheet` resets per sheet
- **Fixed sheet-scope footnote definitions being dropped in non-`split-by-sheet` mode**
  - When `footnote_scope=sheet` was used without `--split-by-sheet`, per-sheet footnote definitions were not emitted
  - Now emits them at the end of each sheet's section as expected

### Tests
- Added `tests/test_public_api.py` to lock in the v1.x re-export surface
- Added `tests/test_runner_regression.py` covering the truncation and footnote-numbering regressions

### Notes
- `v2.1.0/` is preserved as a frozen release snapshot. All fixes above live under `v2.1.1/`.

## [2.1.0] - 2026-04-17

### Changed
- **Raised minimum supported Python version to 3.10**
  - Python 3.9 has reached end-of-life (2025-10) and is no longer supported
  - `requires-python` updated to `>=3.10`
  - CI matrix updated to test against minimum (3.10) and latest (3.14) Python versions

### Security
- **Updated pytest to 9.0.3** ([CVE-2025-71176](https://github.com/advisories/GHSA-6w46-j5rx-g56g))
  - Fixes vulnerable tmpdir handling in pytest
- **Updated Pygments to 2.20.0** ([CVE-2026-4539](https://github.com/advisories/GHSA-5239-wwwm-4pmq))
  - Fixes ReDoS caused by inefficient regex for GUID matching

### Documentation
- Updated spec.md / spec_appendix.md headers to v2.1
- Updated README.md / README_ja.md Python badge and path references

## [2.0.1] - 2026-04-16

### Fixed
- **Fixed missing `is_code_block` import in mermaid_generator.py** ([#13](https://github.com/elvezjp/excel2md/issues/13))
  - Fixed `NameError` occurring in heuristic detection mode
  - Added `from .table_formatting import is_code_block`

- **Resolved duplicate `import re`** ([#13](https://github.com/elvezjp/excel2md/issues/13))
  - Removed duplicate `import re` and `import re as _re` (leftover from v1.8 migration)
  - Unified to `_re`

### Documentation
- Fixed module dependency diagram in specification (spec.md)
- Added code block exclusion note to heuristic detection mode conditions in spec.md

## [2.0.0] - 2026-01-26

### Changed
- **Modularized codebase**
  - Split single implementation file into feature-based modules
  - Restructured as `excel2md/` package

### Documentation
- Reorganized specification structure
- Separated details and supplements into appendix

### Tests
- Added module-level test suites

### Compatibility
- Maintained feature compatibility with v1.8

## [1.8.0] - 2026-01-24

### Added
- **Image extraction**
  - Automatically extracts images from Excel files as external files
  - Image filename format: `{sheet_name}_img_{number}.{extension}`
  - Save location: subdirectory based on Markdown filename
  - Supported formats: PNG, JPEG, GIF
  - Automatic image format detection (format attribute or magic byte detection)
  - Automatic cell position identification (TwoCellAnchor, OneCellAnchor support)
  - Automatic Markdown link generation: `![alt text](relative_path)`
  - Image links work in CSV Markdown mode
  - Uses cell value as alt text (generates cell reference if empty)
  - Graceful error handling (skips image and continues)

### Tests
- Added comprehensive unit tests for image extraction (18 test cases)
  - Image format detection tests (PNG, JPEG, GIF)
  - Anchor position extraction tests (TwoCellAnchor, OneCellAnchor)
  - Integration tests with CSV extraction
  - Error handling and edge case tests
  - Integration tests using actual openpyxl worksheets

### Documentation
- Added image extraction feature description to README.md
  - Added image extraction to feature list
  - Added usage examples and output examples
  - Added detailed behavior description of image extraction
- Added technical specifications to spec.md (v1.7)
  - Added section 7.8: Image Extraction and Markdown Link Generation
  - Documented image processing flow, format detection, and error handling

### Code Quality
- Compliant with PEP 8 style guidelines
- Added comprehensive docstrings (PEP 257 compliant)
- Added detailed inline comments for complex logic
- Used more descriptive variable names (ext -> file_extension, etc.)

## [1.7.0] - 2025-12-25

### Added
- **Mermaid output support in CSV Markdown**
  - `--mermaid-enabled` option now works with CSV Markdown
  - Only supported for `mermaid_detect_mode="shapes"` (extracts flowcharts from Excel shapes)
  - `column_headers` / `heuristic` modes are not supported in CSV Markdown (outputs WARN log and skips)
  - Outputs Mermaid code block immediately after each sheet's CSV block

- **Description section exclusion option**
  - Added `--csv-include-description` / `--no-csv-include-description` options
  - Allows exclusion of CSV Markdown description section
  - Supports token count reduction when converting and combining multiple files
  - Default is `true` (outputs description section as before)

### Changed
- Maintained backward compatibility with v1.6

## [1.6.0] - 2025-11-18

### Added
- **Hyperlink plain text output mode (inline_plain)**
  - Added `--hyperlink-mode inline_plain` option
  - Outputs cell hyperlinks in plain text format: `display text (URL)`
  - For internal links: `display text (-> location)`
  - Explicitly displays link information without Markdown syntax

- **Split by sheet output**
  - Added `--split-by-sheet` option
  - Outputs each sheet as an individual Markdown file
  - Filename format: `{output_filename}_{sheet_name}.md`
  - Each sheet file includes sheet name, spec version, and source filename
  - Uses independent footnote numbering per sheet

### Changed
- Maintained backward compatibility with v1.5

## [1.5.0] - 2025-11-11

### Added
- **CSV Markdown output (enabled by default)**
  - Filename format: `{basename}_csv.md`
  - Each sheet's print area as CSV code blocks
  - Auto-generated summary section and validation metadata section
  - Converts cell line breaks to spaces (guarantees 1 record = 1 line)
  - Outputs display text only for hyperlinks

- **Batch processing support**
  - Updated `batch_test.py` for v1.5
  - Added CSV Markdown output statistics display

- **New options**
  - `--csv-markdown-enabled` / `--no-csv-markdown-enabled`: Enable/disable CSV Markdown output
  - `--csv-output-dir`: Output directory for CSV Markdown
  - `--csv-include-metadata` / `--no-csv-include-metadata`: Include validation metadata
  - `--csv-apply-merge-policy` / `--no-csv-apply-merge-policy`: Apply merge_policy during CSV extraction
  - `--csv-normalize-values` / `--no-csv-normalize-values`: Apply numeric normalization to CSV values

### Changed
- Maintained backward compatibility with v1.4

## [1.4.0] - 2025-11-08

### Added
- **Mermaid flowchart conversion**
  - Column name-based detection: Detects `From` / `To` / `Label` columns for flowchart generation
  - Heuristic detection: Automatic detection from table structure
  - Shape detection: Extracts flowcharts from Excel DrawingML shapes
  - Automatic node ID generation, duplicate edge removal, subgraph support

- **New options**
  - `--mermaid-enabled`: Enable Mermaid flowchart conversion
  - `--mermaid-detect-mode`: Detection mode (`shapes` / `column_headers` / `heuristic`)
  - `--mermaid-direction`: Flowchart direction (`TD` / `LR` / `BT` / `RL`)
  - `--mermaid-keep-source-table`: Output original table alongside Mermaid

## [1.3.0] - 2025-11-08

### Added
- **Core implementation**
  - Maximal rectangle decomposition algorithm (histogram method + carving method)
  - Print area and empty cell detection
  - Merged cell and empty detection
  - Markdown output (table format)
  - Hyperlink processing (footnote format)
  - Performance optimization and limits

- **Basic options**
  - `-o`, `--output`: Output file path
  - `--header-detection`: Treat first row as header
  - `--align-detection`: Right-align numeric columns (80% rule)
  - `--no-print-area-mode`: Behavior when print area not set
  - `--max-cells-per-table`: Maximum cells per table
  - `--markdown-escape-level`: Markdown symbol escape level
  - `--hyperlink-mode`: Hyperlink output method
  - `--footnote-scope`: Footnote numbering scope

### Technical Details
- Supports Python 3.9 and above
- Uses openpyxl 3.1.5+ as dependency
- Safe file reading with `read_only=True, data_only=True` mode

## Links

- [Repository](https://github.com/elvezjp/excel2md)
- [Issues](https://github.com/elvezjp/excel2md/issues)

---

## Version Comparison

| Version | Key Features |
|---------|-------------|
| 2.3.0   | Performance: skip normal-Markdown pipeline for CSV output, workbook-level DrawingML index (#26, #10); source moved to repository root |
| 2.2.1   | Library exceptions (`ExcelConversionError` / `WorkbookOpenError`) (#36), CSV print-area fix (#14), `.xlsm` test coverage (#43), past versions moved under `versions/` |
| 2.2.0   | Library API (`ConversionConfig` / `ExcelConverter` / `convert_to_markdown`) (#16), first PyPI release (#19) |
| 2.1.1   | Bug fixes: v1.x re-exports (#15), truncation arity (#24), footnote numbering (#25) |
| 2.1.0   | Raised minimum Python to 3.10, security updates (pytest, Pygments) |
| 2.0.1   | Bug fix in mermaid_generator.py (missing import, duplicate resolution) |
| 2.0.0   | Codebase modularization |
| 1.8.0   | Image extraction (extract images from Excel as external files) |
| 1.7.0   | CSV Markdown mode extensions (Mermaid output, description exclusion) |
| 1.6.0   | Hyperlink plain text output, split by sheet output |
| 1.5.0   | CSV Markdown output |
| 1.4.0   | Mermaid flowchart conversion |
| 1.3.0   | Core implementation |

# Changelog

[English](./CHANGELOG.md) | [日本語](./CHANGELOG_ja.md)

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed
- **Verification metadata now checks the output against the original Excel file**
  - It used to compare the row and column counts of the output with themselves, so the status was always `OK` even when values were missing
  - Every CSV cell is compared with the original value. Differences are reported as `FAILED` with the cell address and both values. Files that used to be `OK` may become `FAILED` (for example, formulas without a stored result)
  - Information left out of the output, such as times of day, shapes, charts and comments, is listed. So are superscripts and subscripts (`10⁵` is output as `105`), printed headers and footers, and the hidden state of sheets, rows and columns
  - The "検証フェーズ" line is now "検証方法", and "照合した値", "エラー数", "エラー", "出力していない情報" and "既定と異なる設定" were added. When a file with YAML front matter is checked against an original that changed after the conversion, "原本の変更" is also written
  - When a difference is found, the conversion also prints a warning (`CSV markdown does not match the original Excel file`). The exit code does not change
  - Removed the internal functions `parse_excel_metadata`, `validate_metadata` and `append_verification_metadata_from_data` of `excel2md.verify_csv_markdown`. The return values of `verify_csv_markdown()` and `parse_csv_markdown()` and the arguments of `update_metadata_section()` also changed
  - `excel2md-verify` performs the same check, and can now read single-sheet files with a description and files with Mermaid
- **Edges are no longer created from shape proximity alone** (`--mermaid-enabled`, shapes mode) ([#53](https://github.com/elvezjp/excel2md/issues/53))
  - Drawings with few connected lines used to get non-existent edges, emitted as `-.->|inferred|`
  - Lines without a connection setting are now resolved from the position of their ends and marked `推定` (inferred). Lines and texts that cannot be resolved to a single target are reported in Mermaid comments
- **The description at the top now says only what applies to the output**. It no longer describes Mermaid for workbooks without shapes, or link targets with `--read-only`. It says that the range of a sheet without a print area follows the setting
- **Hidden shapes and lines are no longer written to Mermaid** (`--mermaid-enabled`, shapes mode), because they do not appear on screen. Their number is reported in a Mermaid comment
- A warning is printed when images far from the values extend the output range by a large amount (more than 200 rows or 50 columns; setting a print area limits the range)

### Fixed
- Standard Markdown wrote `javascript:`, `vbscript:` and `data:` link targets as they were. Only the text is written now, with a warning, as the specification says (`spec_appendix.md` B.4). Other links and CSV Markdown are unchanged
- Fixed shape text containing `%%` acting as a Mermaid comment or directive (`%%{init: …}%%`), which made text disappear or the whole diagram fail to render. Also fixed the syntax error for text starting with a backtick
- Fixed lines whose stored connection points to no shape (for example, after the connected shape was deleted) not being output. The target is now resolved from the position of the line
- Fixed shape IDs containing characters other than letters and digits being used as Mermaid node IDs as they are
- Fixed image files being overwritten for sheet names that differ only in composed and decomposed characters
- A shape whose text is a Mermaid reserved word such as `end` or `style` broke the whole diagram. Labels with `()` or `|` in Mermaid generated from tables did the same, and symbols were preceded by `\`
- The text of shapes linked to a cell was replaced with the text of nearby cells in Mermaid, and line breaks inside a paragraph were lost
- When a shape without text is labelled with the text of nearby cells, a Mermaid comment now says so
- In workbooks with duplicate shape IDs, lines were connected to the wrong shape
- Text such as `C:\new`, or a line with only ```` ``` ````, broke the Mermaid label or code block
- Links and footnotes in standard Markdown were escaped (`\[text\]\(…\)`, `text\[^1\]`) and did not work as links
- The part of a link after `#` (`sec2` in `https://example.com/p#sec2`) was dropped
- Large numbers such as `20260401` in cells with a date format were written as `#VALUE!`. The value is now written as it is
- When a link covered a range with empty cells, the link target was written as the value of the empty cells
- The original file name written in CSV Markdown could be wrong (`.xlsm` shown as `.xlsx`, the sheet name added with `--split-by-sheet`, the document title used for single-sheet workbooks)
- Shapes and images whose position is not tied to a cell were ignored. Shapes are now included in Mermaid and the other shape outputs, and images are listed as information not included
- With `--read-only`, conversion stopped on workbooks that do not record the sheet size
- `--merge-policy warn` did not print a warning
- With `--split-by-sheet`, sheets with similar names such as `Spec(1)` and `Spec.1.` overwrote each other's file and only one was left. A number such as `_2` is now added from the second one on. Image file names are fixed in the same way
- Print areas given as whole columns (`$A:$C`) or whole rows (`$1:$5`) were ignored and the whole used range was output. With `--read-only`, every print area was ignored. Both are fixed
- `--hidden-policy exclude` had no effect on CSV Markdown. The values in hidden rows and columns are now left empty, and the rows and columns themselves are kept. When adjacent columns were hidden together, only the first one was excluded; this is fixed for standard Markdown too
- `--value-mode formula` wrote the calculated results instead of the formulas. This is fixed
- Converting a workbook with a chart sheet stopped with an error. The other sheets are converted now, and the chart sheets that were not converted are named in the output and in a warning
- Dates stored with the built-in Japanese formats (such as `yyyy年m月d日`), and formats showing only the weekday or the Japanese era year, were written as serial numbers such as `46113`. They are now written like other dates (`2026-04-01`)
- Fixed the CSV code block being closed early by a row containing only backticks
- Shapes-mode Mermaid no longer loses the following information ([#53](https://github.com/elvezjp/excel2md/issues/53))
  - Shapes and lines inside groups (previously only one shape per group was read)
  - Arrow direction (arrowhead at the start, both ends, or neither)
  - Text beside a line (previously emitted as an unrelated node)
- Lines stored as line-shaped `xdr:sp` elements (workbooks converted from older formats) are now emitted as edges instead of boxes
- Text such as `[Back]` in shapes was rendered as `&[Back&]` by Mermaid. Only `"` and `<` are escaped now (`spec_appendix.md` B.3)
- When a shape without text took the text of nearby cells, dates looked different from the CSV (`2026-04-01 00:00:00`). The same text as in the CSV is used now
- A single preparation (hexagon) shape produced invalid Mermaid syntax and prevented the whole diagram from rendering
- Sheets with multiple print areas ignored the setting and output the whole used range. CSV Markdown now merges the areas into their bounding rectangle, as its description states
- Image links missing from CSV Markdown
  - Images placed to the right of or below the cells with values
  - Several images in one cell, and grouped images (only one was output)
- A line break in the text of a cell holding an image split one CSV record into several lines
- Shapes were not read from workbooks whose drawing relationships use absolute paths

### Added
- **Strikethrough note**: the addresses of cells with strikethrough are written after the CSV (for example `- **取り消し線**: B5:D5、C8の「旧項目」`). The CSV values are unchanged, and so is the output of sheets without strikethrough. `excel2md-verify` checks the note too, so files with strikethrough converted by earlier versions become `FAILED`
- **`--value-mode both`**: writes the list of formulas after the CSV, in addition to the calculated results (for example `D4: =B4*C4`). The CSV is the same as the default. Until now, `both` did not output any formula
- **`--csv-front-matter`**: option to write the source file and its hash, sheet ranges, version, time and verification result as YAML at the top of CSV Markdown (off by default). AI agents and tools can tell whether the original has changed since the conversion
- **`--excel-number-format`**: option to write numbers, dates and times as Excel displays them (percent, zero padding, thousands separators, time of day, Japanese eras, weekdays). The default output is unchanged
- `--mermaid-shape-positions` — describes each shape's cell range, enclosed shapes, callout target, and color after the Mermaid block (off by default), covering positional information Mermaid cannot express, such as which item a cross mark or red frame is on ([#53](https://github.com/elvezjp/excel2md/issues/53))
- `--shape-svg` — writes one SVG per sheet showing the shapes and nearby cells (off by default), for people to check the conversion against the original. The Markdown is unchanged ([#53](https://github.com/elvezjp/excel2md/issues/53))
- Internal modules: `drawing_shapes` (reading shapes and lines), `cell_grid` (coordinates and cells), `shape_positions` (position text), `shape_svg` (SVG for review), `original_cells` (reading the original for verification), `number_format` (number formats), `strikethrough` (strikethrough notes), `formula_list` (list of formulas) and `front_matter` (YAML at the top)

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

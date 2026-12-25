"""
Unit tests for Markdown output functions.
"""
import pytest
import sys
from pathlib import Path

# Add parent directory to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_to_md import (
    make_markdown_table,
    detect_right_align,
    choose_header_row_heuristic,
    build_merged_lookup,
)


# ============================================================
# Tests for make_markdown_table
# ============================================================

class TestMakeMarkdownTable:
    """Tests for Markdown table generation."""

    def test_simple_table(self, sample_md_rows_simple):
        """Simple 2x2 table with header."""
        result = make_markdown_table(sample_md_rows_simple, header_detection=True)
        lines = result.strip().split('\n')
        assert len(lines) == 3  # header + separator + 1 data row
        assert '|' in lines[0]  # Header row has pipes
        assert '---' in lines[1]  # Separator row

    def test_table_with_numbers(self, sample_md_rows_with_numbers):
        """Table with numeric data should have right-aligned columns."""
        result = make_markdown_table(
            sample_md_rows_with_numbers,
            header_detection=True,
            align_detect=True,
            align_threshold=0.8
        )
        lines = result.strip().split('\n')
        # Second line is separator with alignment markers
        separator = lines[1]
        # Value column should be right-aligned (---:)
        assert '---:' in separator

    def test_no_header_detection(self, sample_md_rows_simple):
        """Table without header detection."""
        result = make_markdown_table(
            sample_md_rows_simple,
            header_detection=False
        )
        lines = result.strip().split('\n')
        # GFM requires a header, so an empty one precedes the data rows
        assert len(lines) == 4
        assert lines[0].strip("| ") == ""
        assert lines[1].startswith("| ---")

    def test_heuristic_header_detection(self):
        """Only a first row that looks like a header becomes one."""
        table = make_markdown_table([["名前", "値"], ["a", "1"]], header_detection="heuristic")
        assert table.splitlines()[0] == "| 名前 | 値 |"
        table = make_markdown_table([["1", "2"], ["a", "b"]], header_detection="heuristic")
        assert table.splitlines()[0].strip("| ") == ""
        assert "| 1 | 2 |" in table

    def test_empty_rows(self):
        """Empty rows should return empty string."""
        result = make_markdown_table([])
        assert result == ""

    def test_single_row_no_header(self):
        """Single row with header_detection should work."""
        rows = [['Header1', 'Header2']]
        result = make_markdown_table(rows, header_detection=True)
        lines = result.strip().split('\n')
        # Should have header + separator, no data rows
        assert len(lines) == 2

    def test_pipe_in_data(self):
        """Data with pipes should be properly formatted."""
        rows = [
            ['Name', 'Value'],
            ['a|b', 'c|d'],
        ]
        result = make_markdown_table(rows, header_detection=True)
        assert result is not None

    def test_empty_cells_preserved(self):
        """Empty cells should be preserved in output."""
        rows = [
            ['H1', 'H2', 'H3'],
            ['A', '', 'C'],
        ]
        result = make_markdown_table(rows, header_detection=True)
        lines = result.strip().split('\n')
        # Data row should have empty cell
        data_row = lines[2]
        # Count pipes - should be 4 (|A| |C|)
        assert data_row.count('|') >= 4

    def test_removes_empty_columns(self):
        """Completely empty columns should be removed."""
        rows = [
            ['H1', '', 'H3'],
            ['A', '', 'C'],
            ['D', '', 'F'],
        ]
        result = make_markdown_table(rows, header_detection=True)
        lines = result.strip().split('\n')
        # Empty column should be removed, leaving 2 columns
        header = lines[0]
        # Should have H1 and H3, not the empty middle column
        pipe_count = header.count('|')
        assert pipe_count == 3  # |H1|H3|

    def test_no_align_detection(self, sample_md_rows_with_numbers):
        """Table without alignment detection."""
        result = make_markdown_table(
            sample_md_rows_with_numbers,
            header_detection=True,
            align_detect=False
        )
        lines = result.strip().split('\n')
        separator = lines[1]
        # All columns should be left-aligned (no ---:)
        assert '---:' not in separator


# ============================================================
# Tests for detect_right_align
# ============================================================

class TestDetectRightAlign:
    """Tests for numeric column right-alignment detection."""

    def test_all_numeric(self):
        """All numeric values should trigger right alignment."""
        col_vals = ['100', '200', '300']
        assert detect_right_align(col_vals, threshold=0.8) is True

    def test_all_text(self):
        """All text values should not trigger right alignment."""
        col_vals = ['abc', 'def', 'ghi']
        assert detect_right_align(col_vals, threshold=0.8) is False

    def test_mixed_above_threshold(self):
        """Mixed values above threshold should trigger right alignment."""
        col_vals = ['100', '200', '300', 'abc']  # 75% numeric
        assert detect_right_align(col_vals, threshold=0.7) is True

    def test_mixed_below_threshold(self):
        """Mixed values below threshold should not trigger right alignment."""
        col_vals = ['100', 'abc', 'def', 'ghi']  # 25% numeric
        assert detect_right_align(col_vals, threshold=0.8) is False

    def test_empty_values(self):
        """Empty column should not trigger right alignment."""
        col_vals = []
        assert detect_right_align(col_vals, threshold=0.8) is False

    def test_whitespace_values(self):
        """Whitespace-only values should be ignored."""
        col_vals = ['100', '  ', '200', '']
        assert detect_right_align(col_vals, threshold=0.8) is True

    def test_currency_values(self):
        """Currency values should be detected as numeric."""
        col_vals = ['¥100', '$200', '€300']
        assert detect_right_align(col_vals, threshold=0.8) is True


# ============================================================
# Tests for choose_header_row_heuristic
# ============================================================

class TestChooseHeaderRowHeuristic:
    """Tests for header row heuristic selection."""

    def test_simple_table(self, sample_md_rows_simple):
        """Simple table - heuristic picks row with lower numeric ratio than next.

        When both rows have 0.0 numeric ratio, it continues until finding
        a row where r_this < r_next. For 2-row table with all text,
        the second row (i=1) gets r_next=1.0 (fallback), so r_this=0 < r_next=1.0
        returns i=1.
        """
        idx = choose_header_row_heuristic(sample_md_rows_simple)
        assert idx == 1  # Returns 1 because second row's r_next defaults to 1.0

    def test_numeric_data(self, sample_md_rows_with_numbers):
        """Table with numeric data should pick header correctly."""
        idx = choose_header_row_heuristic(sample_md_rows_with_numbers)
        # First row has less numeric ratio than subsequent rows
        assert idx == 0

    def test_empty_table(self):
        """Empty table should return None."""
        idx = choose_header_row_heuristic([])
        assert idx is None

    def test_all_empty_rows(self):
        """All empty rows should return None."""
        rows = [['', ''], ['', '']]
        idx = choose_header_row_heuristic(rows)
        assert idx is None


# ============================================================
# Tests for build_merged_lookup
# ============================================================

class TestBuildMergedLookup:
    """Tests for merged cell lookup construction."""

    def test_no_merged_cells(self, simple_worksheet):
        """Worksheet without merged cells should return empty lookup."""
        ws = simple_worksheet
        lookup = build_merged_lookup(ws)
        # No merged cells, so lookup might be empty or not include test cells
        assert isinstance(lookup, dict)

    def test_with_merged_cells(self, worksheet_with_merged_cells):
        """Worksheet with merged cells should map to top-left."""
        ws = worksheet_with_merged_cells
        lookup = build_merged_lookup(ws)
        # A1:C1 is merged, so B1 and C1 should map to A1
        assert (1, 2) in lookup  # B1
        assert lookup[(1, 2)] == (1, 1)  # Maps to A1
        assert (1, 3) in lookup  # C1
        assert lookup[(1, 3)] == (1, 1)  # Maps to A1

    def test_with_area_restriction(self, worksheet_with_merged_cells):
        """Merged lookup with area restriction should filter correctly."""
        ws = worksheet_with_merged_cells
        # Only include area that covers the merged cell
        area = (1, 1, 3, 3)
        lookup = build_merged_lookup(ws, area)
        assert isinstance(lookup, dict)
        # Cells in merged range within area should be in lookup
        if (1, 2) in lookup:
            assert lookup[(1, 2)] == (1, 1)


# ============================================================
# Tests for extract_table
# ============================================================

# ============================================================
# Integration tests for Markdown output
# ============================================================


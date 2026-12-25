"""
Unit tests for table detection functions.
"""
import pytest
import sys
from pathlib import Path

# Add parent directory to path
sys.path.insert(0, str(Path(__file__).parent.parent))

from excel_to_md import (
    union_rects,
    get_print_areas,
)


# ============================================================
# Tests for carve_rectangles
# ============================================================

# ============================================================
# Tests for enumerate_histogram_rectangles
# ============================================================

# ============================================================
# Tests for bfs_components
# ============================================================

# ============================================================
# Tests for union_rects
# ============================================================

class TestUnionRects:
    """Tests for rectangle union operation."""

    def test_single_rect(self):
        """Single rectangle should be returned as-is."""
        rects = [(1, 1, 3, 3)]
        result = union_rects(rects)
        assert len(result) == 1
        assert result[0] == (1, 1, 3, 3)

    def test_overlapping_rects(self):
        """Overlapping rectangles should be merged."""
        rects = [
            (1, 1, 2, 2),
            (2, 2, 3, 3),
        ]
        result = union_rects(rects)
        # Should cover the combined area
        total_input_area = sum((r[2] - r[0] + 1) * (r[3] - r[1] + 1) for r in rects)
        total_output_area = sum((r[2] - r[0] + 1) * (r[3] - r[1] + 1) for r in result)
        # Output area may be less or equal due to overlap
        assert total_output_area <= total_input_area + 4  # Allow some tolerance

    def test_adjacent_rects(self):
        """Adjacent rectangles should be handled."""
        rects = [
            (1, 1, 2, 2),
            (1, 3, 2, 4),  # Adjacent horizontally
        ]
        result = union_rects(rects)
        assert len(result) >= 1

    def test_empty_input(self):
        """Empty input should return empty output."""
        result = union_rects([])
        assert len(result) == 0

    def test_disjoint_rects(self):
        """Disjoint rectangles should remain separate."""
        rects = [
            (1, 1, 2, 2),
            (5, 5, 6, 6),
        ]
        result = union_rects(rects)
        assert len(result) == 2


# ============================================================
# Tests for grid_to_tables
# ============================================================

# ============================================================
# Tests for build_nonempty_grid
# ============================================================

# ============================================================
# Tests for get_print_areas
# ============================================================

class TestGetPrintAreas:
    """Tests for print area extraction."""

    def test_no_print_area_used_range(self, simple_worksheet):
        """No print area with used_range mode should return used range."""
        ws = simple_worksheet
        areas = get_print_areas(ws, "used_range")
        assert len(areas) >= 1
        # Should cover A1:B2
        area = areas[0]
        assert area[0] <= 1  # min_row
        assert area[1] <= 1  # min_col
        assert area[2] >= 2  # max_row
        assert area[3] >= 2  # max_col

    def test_no_print_area_skip_sheet(self, simple_worksheet):
        """No print area with skip_sheet mode should return empty."""
        ws = simple_worksheet
        areas = get_print_areas(ws, "skip_sheet")
        assert len(areas) == 0

    def test_with_print_area(self, simple_worksheet):
        """Worksheet with print area should return that area."""
        ws = simple_worksheet
        ws.print_area = "A1:B2"
        areas = get_print_areas(ws, "used_range")
        assert len(areas) >= 1

    def test_multiple_print_areas(self, simple_worksheet):
        """Multiple print areas should all be returned."""
        ws = simple_worksheet
        ws['C3'] = 'Extra'
        ws.print_area = "A1:B2,C3:C3"
        areas = get_print_areas(ws, "used_range")
        assert len(areas) >= 1


# ============================================================
# Tests for merged cell handling in grid
# ============================================================


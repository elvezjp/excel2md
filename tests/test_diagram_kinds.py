"""シーケンス図と、セルで描いた図のテスト。"""
import sys
from pathlib import Path

import openpyxl
import pytest

from excel2md import convert_to_markdown

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from make_design_sample import add_drawings, box, grid_paper, shape  # noqa: E402
from make_more_business_samples import SEQUENCE, label, loose_line  # noqa: E402


def convert(path, drawings, build=lambda ws: None, **options):
    wb = openpyxl.Workbook()
    grid_paper(wb.active, 40, 30)
    build(wb.active)
    wb.save(path)
    path.write_bytes(add_drawings(path.read_bytes(), {1: drawings}))
    return convert_to_markdown(path, **options)


@pytest.mark.parametrize("csv", [False, True])
def test_sequence_diagram(tmp_path, csv):
    result = convert(tmp_path / "a.xlsx", SEQUENCE, mermaid_enabled=True, csv_markdown_enabled=csv)
    assert "sequenceDiagram" in result["markdown"] and "p3-->>p2: 201 Created" in result["markdown"]
    assert result["warnings"] == []


def test_vertical_lines_without_messages_are_not_lifelines(tmp_path):
    shapes = [shape(2, "甲", 1, 3, 6, 2), shape(3, "乙", 13, 3, 6, 2), *(loose_line(n, x, 5, 0, 9, arrow=False) for n, x in ((4, 4), (5, 16)))]
    result = convert(tmp_path / "a.xlsx", shapes, mermaid_enabled=True)
    assert "sequenceDiagram" not in result["markdown"]
    assert "つながる図形が分からない線 2件" in result["markdown"]


def two_boxes(ws):
    box(ws, 4, 2, 9, "顧客")
    box(ws, 4, 20, 9, "受注")


def test_line_between_cells(tmp_path):
    result = convert(tmp_path / "a.xlsx", [loose_line(2, 10, 3.5, 9, 0)], two_boxes)
    assert "- 顧客 → 受注" in result["markdown"] and "- B4: 顧客" not in result["markdown"]


def test_line_from_a_shape_to_cells(tmp_path):
    shapes = [shape(2, "外部", 1, 9, 6, 2), loose_line(3, 4, 4, 0, 5, arrow=False)]
    assert "- 顧客 — 外部" in convert(tmp_path / "a.xlsx", shapes, two_boxes)["markdown"]


def test_line_inside_one_table_stays_unresolved(tmp_path):
    result = convert(tmp_path / "a.xlsx", [loose_line(2, 2, 3.5, 5, 0)], two_boxes)
    assert "つながる図形が分からない線 1件" in result["markdown"]


def test_multiplicity_is_not_a_node(tmp_path):
    shapes = [loose_line(2, 10, 3.5, 9, 0, arrow=False), label(3, "1", 10.5, 2.5, 1), label(4, "N", 17.5, 2.5, 1)]
    markdown = convert(tmp_path / "a.xlsx", shapes, two_boxes, mermaid_enabled=True)["markdown"]
    assert '---|"1 : N"|' in markdown and '["1"]' not in markdown


@pytest.mark.parametrize("rows, header", [
    ([["1", "x"], ["2", "y"], ["3", "z"]], False), ([["□", "x"], ["□", "y"]], False),
    ([["No", "x"], ["1", "y"], ["2", "z"]], True), ([["1", "x"], ["1", "y"], ["2", "z"]], True),
])
def test_tables_without_a_header(tmp_path, rows, header):
    wb = openpyxl.Workbook()
    for row in rows:
        wb.active.append(row)
    wb.save(tmp_path / "a.xlsx")
    markdown = convert_to_markdown(tmp_path / "a.xlsx")["markdown"]
    assert ("|  |  |" not in markdown) == header


def test_angle_brackets_in_text_are_not_code(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "<name>"
    wb.save(tmp_path / "a.xlsx")
    assert "```" not in convert_to_markdown(tmp_path / "a.xlsx")["markdown"]

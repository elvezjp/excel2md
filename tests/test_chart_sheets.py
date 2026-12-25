"""グラフだけのシートがあるブックの変換のテスト。仕様書参照: spec.md §9.3"""
import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference

from excel2md import convert_to_markdown
from excel2md.verify_csv_markdown import verify_csv_markdown

NOTE = "- **変換していないシート**: グラフ1（グラフだけのシート）"
WARNING = "Sheet 'グラフ1' is a chart sheet"


@pytest.fixture
def make_book(tmp_path):
    def make(sheets):
        """グラフだけのシートは先頭に置く。"""
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        chart_sheet = workbook.create_chartsheet("グラフ1")
        for name in sheets:
            workbook.create_sheet(name).append([name, 1])
        chart = BarChart()
        if sheets:
            chart.add_data(Reference(workbook[sheets[0]], min_col=2, min_row=1))
        chart_sheet.add_chart(chart)
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        return str(path)
    return make


@pytest.mark.parametrize("sheets", [["表"], ["表", "明細"]])
@pytest.mark.parametrize("options", [
    {}, {"read_only": True}, {"csv_include_description": False}, {"mermaid_enabled": True, "shape_svg": True},
])
def test_the_other_sheets_are_converted(make_book, tmp_path, capsys, sheets, options):
    path = make_book(sheets)
    result = convert_to_markdown(path, csv_output_dir=str(tmp_path), **options)
    for name in sheets:
        assert f"```csv\n{name},1\n```" in result["markdown"]
    assert result["markdown"].count(NOTE) == 1
    assert "- **検証ステータス**: OK" in result["markdown"]
    assert WARNING in capsys.readouterr().err
    assert verify_csv_markdown(path, result["output_path"])["validation"]["status"] == "OK"


def test_split_by_sheet(make_book, tmp_path):
    path = make_book(["表", "明細"])
    convert_to_markdown(path, csv_output_dir=str(tmp_path), split_by_sheet=True)
    files = sorted(tmp_path.glob("*.md"))
    assert len(files) == 2
    for file in files:
        assert NOTE in file.read_text(encoding="utf-8")
        assert verify_csv_markdown(path, str(file))["validation"]["status"] == "OK"


@pytest.mark.parametrize("split", [False, True])
def test_standard_markdown(make_book, tmp_path, capsys, split):
    path = make_book(["表"])
    convert_to_markdown(path, output_path=str(tmp_path / "out.md"), csv_markdown_enabled=False, split_by_sheet=split)
    text = "\n".join(p.read_text(encoding="utf-8") for p in tmp_path.glob("*.md"))
    assert "グラフ1\n\n（グラフだけのシートのため、変換していません）" in text or split
    assert text.count("（グラフだけのシートのため、変換していません）") == 1
    assert "表" in text and WARNING in capsys.readouterr().err


def test_sheet_limit_comes_first(make_book, tmp_path):
    workbook_path = make_book(["表"])
    result = convert_to_markdown(workbook_path, csv_output_dir=str(tmp_path), max_sheet_count=2)
    assert "```csv\n表,1\n```" in result["markdown"]


def test_book_without_chart_sheets_has_no_note(tmp_path):
    workbook = openpyxl.Workbook()
    workbook.active["A1"] = "値"
    workbook.save(tmp_path / "book.xlsx")
    markdown = convert_to_markdown(str(tmp_path / "book.xlsx"), csv_output_dir=str(tmp_path))["markdown"]
    assert "変換していないシート" not in markdown

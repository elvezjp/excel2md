"""--hidden-policy のテスト。仕様書参照: spec.md §3.1、§3.2.1"""
import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.csv_export import extract_print_area_for_csv
from excel2md.verify_csv_markdown import verify_csv_markdown


@pytest.fixture
def convert(tmp_path):
    def run(edit, **options):
        """A1:F4 の各セルに、そのセルの番地を入れ、C〜E列と3行目を非表示にしたブックを変換する。"""
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        for row in sheet["A1:F4"]:
            for cell in row:
                cell.value = cell.coordinate
        sheet.row_dimensions[3].hidden = True
        sheet.column_dimensions.group("C", "E", hidden=True)
        if edit:
            edit(sheet)
        path = tmp_path / "book.xlsx"
        workbook.save(path)
        result = convert_to_markdown(str(path), csv_output_dir=str(tmp_path), output_path=str(tmp_path / "out.md"), **options)
        if options.get("csv_markdown_enabled", True):
            status = "FAILED" if options.get("read_only") else "OK"
            assert f"- **検証ステータス**: {status}" in result["markdown"]
            assert verify_csv_markdown(str(path), result["output_path"])["validation"]["status"] == status
        return result["markdown"]
    return run


def rows(markdown):
    return markdown.split("```csv\n")[1].split("```")[0].splitlines()


ALL = [",".join(f"{c}{r}" for c in "ABCDEF") for r in range(1, 5)]


@pytest.mark.parametrize("options", [{}, {"hidden_policy": "ignore"}, {"hidden_policy": "include"}])
def test_hidden_cells_are_output_unless_excluded(convert, options):
    markdown = convert(None, **options)
    assert rows(markdown) == ALL
    assert "- **非表示の行と列**" not in markdown
    assert "- **出力していない情報**: 行と列が非表示に設定されていること（値15個は出力している）: C1、D1、E1、C2、" in markdown


def test_excluded_values_are_empty_and_reported(convert):
    markdown = convert(None, hidden_policy="exclude")
    assert rows(markdown) == ["A1,B1,,,,F1", "A2,B2,,,,F2", ",,,,,", "A4,B4,,,,F4"]
    assert "- **出力していない情報**: 非表示の行と列にある値15個: C1、D1、E1、C2、" in markdown
    assert "- **非表示の行と列**: 行と列を残し、セルの値を空にして出力" in markdown


def test_links_in_hidden_cells_are_excluded(convert):
    def link(sheet):
        sheet["C1"].hyperlink = "https://example.com/"
    assert "example.com" not in convert(link, hidden_policy="exclude")


@pytest.mark.parametrize("policy, first, second", [
    ("top_left_only", "A1,B1,C1,,,", "A2,B2,,,,F2"),
    ("repeat", "A1,B1,C1,,,C1", "A2,B2,,,,F2"),
])
def test_merged_cells_partly_visible_are_output(convert, policy, first, second):
    def merge(sheet):
        sheet.merge_cells("C1:F1")  # F列が見えている
        sheet.merge_cells("C2:E2")  # すべて隠れている
    result = rows(convert(merge, hidden_policy="exclude", merge_policy=policy))
    assert result[:2] == [first, second]


def test_image_links_are_kept_without_the_hidden_text():
    sheet = openpyxl.Workbook().active
    sheet["B1"] = "隠した文字"
    sheet.column_dimensions["B"].hidden = True
    result = extract_print_area_for_csv(sheet, (1, 1, 1, 2), {"hidden_policy": "exclude"}, {}, {(1, 2): "b.png"})
    assert result == [["", "![Image at B1](b.png)"]]


def test_read_only_warns(convert, capsys):
    assert rows(convert(None, hidden_policy="exclude", read_only=True)) == ALL
    assert "Hidden rows and columns cannot be read with read_only" in capsys.readouterr().err


def test_standard_markdown(convert):
    def merge(sheet):
        sheet.merge_cells("C2:E2")
    markdown = convert(merge, hidden_policy="exclude", csv_markdown_enabled=False)
    for hidden in ("C1", "D1", "E1", "C2", "A3", "F3", "D4"):
        assert hidden not in markdown
    for shown in ("A1", "F1", "B4"):
        assert shown in markdown

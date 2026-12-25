"""変更全体の見直しで見つかった不具合の回帰確認。"""
import openpyxl
import pytest
from openpyxl.styles import Alignment, Border, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

from excel2md import convert_to_markdown
from excel2md.mermaid_generator import escape_label


@pytest.fixture
def convert(tmp_path):
    def run(wb, **options):
        path = tmp_path / "a.xlsx"
        wb.save(path)
        return convert_to_markdown(path, **options)["markdown"]
    return run


@pytest.fixture
def ws():
    return openpyxl.Workbook().active


@pytest.mark.parametrize("text, expected", [
    ("[x] {y} | 'z'", "[x] {y} | 'z'"), ('"a"', "#quot;a#quot;"), ("<b>", "#lt;b#gt;"), ("`a`", "#96;a#96;"),
    ("No.#1; &amp;", "No.#35;1; #amp;amp;"), ("C# & D", "C# & D"), ("a\nb", "a<br/>b"),
])
def test_mermaid_labels(text, expected):
    assert escape_label(text) == expected


@pytest.mark.parametrize("text", ["0.011", "3.1 を参照すること。", "１.５倍にする。"])
def test_decimals_are_not_list_numbers(convert, ws, text):
    ws["A1"], ws["A2"] = text, "次の文。"
    assert text in convert(ws.parent).replace("\\", "")


def test_link_keeps_the_position_in_the_target(convert, ws):
    ws["A1"] = "手順"
    ws["A1"].hyperlink = Hyperlink(ref="A1", target="https://example.com/p", location="sec2")
    assert "https://example.com/p#sec2" in convert(ws.parent)


def test_references_do_not_grow_other_sheets(convert, ws):
    rule = DataValidation(type="list", formula1="Master!$A$1:$A$300")
    rule.add("B1")
    ws.add_data_validation(rule)
    ws["A1"] = "区分"
    ws.parent.create_sheet("Master")["A1"] = "x"
    assert "A1:A300" not in convert(ws.parent, csv_markdown_enabled=True)


@pytest.mark.parametrize("kind, limits, expected", [
    ("date", ("46113", "46477"), "日付 2026-04-01 から 2027-03-31 まで"), ("time", ("0.375", "0.75"), "時刻 09:00 から 18:00 まで"),
    ("date", ("TODAY()", "TODAY()+7"), "日付 =TODAY() から =TODAY()+7 まで"),
])
def test_date_validations(convert, ws, kind, limits, expected):
    rule = DataValidation(type=kind, operator="between", formula1=limits[0], formula2=limits[1])
    rule.add("B1")
    ws.add_data_validation(rule)
    ws["A1"] = "期間"
    assert f"- B1: {expected}" in convert(ws.parent)


def test_links_in_joined_headers_make_one_footnote(convert, ws):
    for row in (["No", "予定", None], [None, "開始", "終了"], [1, 2, 3], [2, 3, 4]):
        ws.append(row)
    ws["B1"].hyperlink = "https://example.com/x"
    ws.merge_cells("A1:A2")
    ws.merge_cells("B1:C1")
    thin = Side(style="thin")
    for row in ws["A1:C4"]:
        for cell in row:
            cell.border = Border(thin, thin, thin, thin)
    markdown = convert(ws.parent)
    assert markdown.count("https://example.com/x") == 1 and "| No | 予定[^1] / 開始 | 予定[^1] / 終了 |" in markdown


def test_colour_in_the_first_row_without_a_header(convert, ws):
    for row in ([1, "申請"], [2, "承認"], [3, "通知"], [4, "保管"]):
        ws.append(row)
    ws["B1"].fill = PatternFill("solid", fgColor="FFFF00")
    assert "背景が黄: 「1」の行の「申請」" in convert(ws.parent)


def test_percent_divide_100(convert, ws):
    ws["A1"], ws["A2"] = 12.345, 0.011
    ws["A1"].number_format, ws["A2"].number_format = "#,##0.0%", "0.0%"
    markdown = convert(ws.parent, percent_format="numeric", percent_divide_100=True)
    assert "12.345" in markdown and "0.011" in markdown and "0.0110" not in markdown


def test_markdown_syntax_in_an_outline_is_escaped(convert, ws):
    ws["A1"], ws["B2"], ws["B3"] = "一覧", "---", "# x"
    ws["B2"].alignment = ws["B3"].alignment = Alignment(indent=1)
    markdown = convert(ws.parent)
    assert "- \\---" in markdown and "- \\# x" in markdown

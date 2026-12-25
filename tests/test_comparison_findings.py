"""ほかの変換ツールと比べて見つかった弱点の回帰テスト。"""
import sys
from datetime import date
from pathlib import Path

import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill

from excel2md import convert_to_markdown
from excel2md.colors import color_name
from excel2md.number_format import format_number

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from make_design_sample import add_drawings, line, shape  # noqa: E402

TABLE = [["月", "売上"], ["4月", 1], ["5月", 2], ["6月", 3]]


def markdown_of(wb, path, drawings=(), **options):
    wb.save(path)
    if drawings:
        path.write_bytes(add_drawings(path.read_bytes(), {1: list(drawings)}))
    return convert_to_markdown(path, **options)["markdown"]


def book(rows=()):
    wb = openpyxl.Workbook()
    for row in rows:
        wb.active.append(row)
    return wb


@pytest.mark.parametrize("anchor", ["E1", "E3", "J3"])
def test_chart_beside_a_table_does_not_split_it(tmp_path, anchor):
    wb = book(TABLE)
    chart = BarChart()
    chart.add_data(Reference(wb.active, min_col=2, min_row=1, max_row=4), titles_from_data=True)
    wb.active.add_chart(chart, anchor)
    markdown = markdown_of(wb, tmp_path / "a.xlsx")
    assert "| 4月 | 1 |\n| 5月 | 2 |\n| 6月 | 3 |" in markdown
    assert markdown.index("| 6月 | 3 |") < markdown.index("**グラフ")


def test_shape_beside_continuous_lines_follows_them(tmp_path):
    markdown = markdown_of(book([["前の行"], ["後の行"], [None], ["離れた文。"]]), tmp_path / "a.xlsx", [shape(2, "注記", 3, 0, 4, 1)])
    positions = [markdown.index(text) for text in ("前の行  \n後の行", "注記", "離れた文")]
    assert positions == sorted(positions)


FLOW = [
    shape(2, "作成", 0, 2, 2, 2), shape(3, "確認", 4, 2, 2, 2), line(4, (2, 3), (3, 1), 2, 3, 2, 0),
    shape(5, "申請", 0, 22, 2, 2), shape(6, "承認", 4, 22, 2, 2), line(7, (5, 3), (6, 1), 2, 23, 2, 0),
]


def test_separate_diagrams(tmp_path):
    wb = book([["一つ目"]])
    wb.active["A20"] = "二つ目"
    markdown = markdown_of(wb, tmp_path / "a.xlsx", FLOW, mermaid_enabled=True)
    positions = [markdown.index(text) for text in ("一つ目", '"作成"', "二つ目", '"申請"')]
    assert positions == sorted(positions) and markdown.count("```mermaid") == 2
    csv = markdown_of(wb, tmp_path / "a.xlsx", FLOW, mermaid_enabled=True, csv_markdown_enabled=True)
    assert csv.count("```mermaid") == 1 and csv.count(" --> ") == 2


def test_lanes_need_every_shape_inside_one_lane(tmp_path):
    wb = book([["営業", None, None, None, "経理"]])
    markdown = markdown_of(wb, tmp_path / "a.xlsx", FLOW[:3], mermaid_enabled=True)
    assert 'subgraph lane1["営業"]' in markdown and 'subgraph lane2["経理"]' in markdown
    wb = book([["営業", "経理"]])  # 「作成」が2つの欄にまたがる
    assert "subgraph" not in markdown_of(wb, tmp_path / "a.xlsx", FLOW[:3], mermaid_enabled=True)


def test_rows_of_a_table_above_are_not_lanes(tmp_path):
    wb = openpyxl.Workbook()
    for col, (name, value) in {1: ("項目", "甲"), 5: ("値", "乙")}.items():
        wb.active.cell(1, col, name)
        wb.active.cell(2, col, value)
    assert "subgraph" not in markdown_of(wb, tmp_path / "a.xlsx", FLOW[:3], mermaid_enabled=True)


def test_link_between_a_frame_and_its_content(tmp_path):
    """Mermaid は、subgraph とその中を結ぶ線があると図全体を表示できない。"""
    shapes = [
        shape(2, "外", 0, 0, 12, 12), shape(3, "中1", 1, 2, 2, 2), shape(4, "中2", 6, 2, 2, 2),
        line(5, (3, 3), (4, 1), 3, 3, 3, 0), line(6, (4, 2), (2, 2), 7, 4, 0, 8),
    ]
    assert "subgraph" not in markdown_of(book(), tmp_path / "a.xlsx", shapes, mermaid_enabled=True)


def test_notes_on_color(tmp_path):
    wb = book([["番号", "状態", "備考"], *[[n, "済", f"備考{n}"] for n in range(1, 7)], ["合計", 6, 6]])
    ws = wb.active
    red, gray = PatternFill("solid", fgColor="FF0000"), PatternFill("solid", fgColor="D9D9D9")
    for cell in (*ws[1], *ws[8]):
        cell.fill = gray
    for row in range(2, 8):
        ws.cell(row, 1).fill = red  # 列全体
    ws["B3"].fill = red
    for cell in ws[5]:
        cell.fill = gray
    notes = [part for part in markdown_of(wb, tmp_path / "a.xlsx").splitlines() if part.startswith("※")]
    assert notes == ["※ 背景が灰色: 「4」の行／背景が赤: 「2」の行の「済」"] or notes == [
        "※ 背景が赤: 「2」の行の「済」／背景が灰色: 「4」の行"]


def test_striped_table_has_no_note(tmp_path):
    wb = book([["番号", "状態"], *[[n, "済"] for n in range(6)]])
    for row in (3, 5, 7):
        for cell in wb.active[row]:
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
    assert "※" not in markdown_of(wb, tmp_path / "a.xlsx")


def test_explained_color_in_text(tmp_path):
    wb = book([["赤字は変更した文です。"], ["前と同じ文です。"], ["変わった文です。"]])
    wb.active["A3"].font = Font(color="FF0000")
    assert "※ 文字が赤: 「変わった文です。」" in markdown_of(wb, tmp_path / "a.xlsx")


@pytest.mark.parametrize("rgb, name", [
    ("FF0000", "赤"), ("FFC7CE", "薄い赤"), ("FFFF00", "黄"), ("4472C4", "青"), ("FFFFFF", ""), ("000000", ""), ("BFBFBF", "灰色"),
])
def test_color_name(rgb, name):
    assert color_name(rgb) == name


@pytest.mark.parametrize("csv", [False, True])
def test_hidden_content_is_noted(tmp_path, csv):
    wb = book([[n, f"値{n}"] for n in range(1, 8)])
    for row in (2, 4, 5, 6):
        wb.active.row_dimensions[row].hidden = True
    wb.active.column_dimensions["B"].hidden = True
    note = "※ Excelでは非表示: B列「値1」、2行目「2」、4〜6行目"
    assert note in markdown_of(wb, tmp_path / "a.xlsx", csv_markdown_enabled=csv)
    assert "非表示" not in markdown_of(wb, tmp_path / "a.xlsx", csv_markdown_enabled=csv, hidden_policy="exclude")


def test_center_across_selection(tmp_path):
    wb = book([["区分", "上期", None, "下期", None], [None, "計画", "実績", "計画", "実績"], ["東", 1, 2, 3, 4]])
    for cell in wb.active[1][1:]:
        cell.alignment = Alignment(horizontal="centerContinuous")
    assert "| 区分 | 上期 / 計画 | 上期 / 実績 | 下期 / 計画 | 下期 / 実績 |" in markdown_of(wb, tmp_path / "a.xlsx")


@pytest.mark.parametrize("number_format, day, expected", [
    ("yyyy/m/d(aaa)", 1, "2026-04-01（水）"), ("yyyy/m/d aaaa", 1, "2026-04-01（水曜日）"), ("ddd d mmm yyyy", 1, "2026-04-01（Wed）"),
    ('yyyy"年"m"月"', 1, "2026年4月"), ("yyyy/mm", 1, "2026-04"), ("yyyy/mm", 5, "2026-04-05"), ("m/d", 1, "2026-04-01"),
])
def test_dates(tmp_path, number_format, day, expected):
    wb = book([["日付です", date(2026, 4, day)], ["x", "y"]])
    wb.active["B1"].number_format = number_format
    assert f"| 日付です | {expected} |" in markdown_of(wb, tmp_path / "a.xlsx")


@pytest.mark.parametrize("value, number_format, expected", [
    (0.5, "# ?/?", "1/2"), (1.25, "# ?/?", "1 1/4"), (-2, "# ?/?", "-2"), (0, "# ?/?", "0"), (0.3125, "# ??/??", "5/16"),
    (0.5, "# ?/8", "4/8"), (1.5, "?/?", "3/2"),
])
def test_fractions(value, number_format, expected):
    assert format_number(value, number_format) == expected


def test_comment_without_author_and_linked_line(tmp_path):
    wb = book([["規程"], [None], ["甲", "乙"], ["1", "2"]])
    wb.active["A1"].hyperlink = "https://example.com/"
    wb.active["A3"].comment = Comment("必須", None)
    markdown = markdown_of(wb, tmp_path / "a.xlsx")
    assert "- A3: 必須" in markdown and "\n規程[^1]" in markdown and "### Table 1" in markdown


def test_vertically_merged_cells_differ_from_blanks(tmp_path):
    wb = book([["機能", "画面", "件数"], ["顧客", "一覧", 3], [None, "詳細", None], [None, "登録", 5], [None, "空欄", 7]])
    wb.active.merge_cells("A2:A4")
    wb.active.merge_cells("C2:C3")
    markdown = markdown_of(wb, tmp_path / "a.xlsx")
    assert "| --- | --- | ---: |\n| 顧客 | 一覧 | 3 |\n| 〃 | 詳細 | 〃 |\n| 〃 | 登録 | 5 |\n|  | 空欄 | 7 |" in markdown


def test_merged_rows_below_a_title_row(tmp_path):
    wb = book([["全体の表題", None], ["機能", "画面"], ["顧客", "一覧"], [None, "詳細"]])
    wb.active.merge_cells("A1:B1")
    wb.active.merge_cells("A3:A4")
    assert "### 全体の表題" in (markdown := markdown_of(wb, tmp_path / "a.xlsx")) and "| 〃 | 詳細 |" in markdown


@pytest.mark.parametrize("csv", [False, True])
def test_cells_outside_the_print_area_are_noted_without_content(tmp_path, csv):
    wb = book(TABLE)
    wb.active["F10"] = "作業メモ"
    wb.active.print_area = "A1:B4"
    markdown = markdown_of(wb, tmp_path / "a.xlsx", csv_markdown_enabled=csv)
    assert "※ 印刷範囲の外にあるため出力していないセル: F10" in markdown and "作業メモ" not in markdown


def test_color_on_part_of_a_cell(tmp_path):
    red = InlineFont(color="FF0000")
    wb = book([["番号", "内容"], [1, CellRichText("上限は", TextBlock(red, "100件"), "とする")], [2, "変更なし"]])
    assert "※ 文字が赤: 「1」の行の「100件」" in markdown_of(wb, tmp_path / "a.xlsx")


def test_conditional_formats(tmp_path):
    wb = book([["項目", "残"], ["紙", 2], ["ペン", 50]])
    red = PatternFill(bgColor="FFC7CE")
    formats = wb.active.conditional_formatting
    formats.add("B2:B3", CellIsRule(operator="lessThan", formula=["10"], fill=red))
    formats.add("A2:B3", FormulaRule(formula=['$B2="済"'], font=Font(strike=True)))
    formats.add("B2:B3", ColorScaleRule(start_type="min", start_color="FF0000", end_type="max", end_color="00FF00"))
    markdown = markdown_of(wb, tmp_path / "a.xlsx")
    assert "- B2:B3: 値が 10 より小さい → 背景が薄い赤\n- A2:B3: =$B2=\"済\" を満たす → 取り消し線\n" in markdown

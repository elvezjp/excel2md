"""取り消し線、HYPERLINK 関数、塗りつぶし、複数行の見出しのテスト。"""
import openpyxl
import pytest
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Border, Font, PatternFill, Side

from excel2md import convert_to_markdown

THIN = Side(style="thin")


@pytest.fixture
def convert(tmp_path):
    def run(rows, edit=lambda ws: None, borders=True, **options):
        wb = openpyxl.Workbook()
        ws = wb.active
        for row in rows:
            ws.append(row)
        if borders:
            for row in ws.iter_rows():
                for cell in row:
                    cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
        edit(ws)
        wb.save(tmp_path / "a.xlsx")
        return convert_to_markdown(tmp_path / "a.xlsx", **options)["markdown"]
    return run


def paint(ws, area, color="5B9BD5"):
    for row in ws[area]:
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=color)


class TestStrike:
    def test_whole_cell(self, convert):
        def edit(ws):
            ws["A2"].font = Font(strike=True)
        assert "| ~~x\\*y~~ | b |" in convert([["h", "i"], ["x*y", "b"]], edit)

    def test_part_of_a_cell(self, convert):
        value = CellRichText("残す ", TextBlock(InlineFont(strike=True), " 消す "), TextBlock(InlineFont(b=True), "残す"))
        assert "| 残す  ~~消す~~ 残す | b |" in convert([["h", "i"], [value, "b"]])

    def test_part_of_a_bullet(self, convert):
        value = CellRichText("・残す", TextBlock(InlineFont(strike=True), "消す"))
        assert "- 残す~~消す~~\n" in convert([[value], ["・次"]], borders=False)


class TestHyperlinkFormula:
    @pytest.mark.parametrize("formula, expected", [
        ('=HYPERLINK("https://example.com/?a=1&b=2","資料")', "[資料](https://example.com/?a=1&b=2)"),
        ('=HYPERLINK("https://example.com/")', "](https://example.com/)"),
        ('=HYPERLINK("#Sheet!A1","先頭へ")', "[先頭へ](Sheet!A1)"),
    ])
    def test_literal_target(self, convert, formula, expected):
        assert expected in convert([["h", "i"], [formula, "b"]], hyperlink_mode="inline")

    def test_formula_mode_keeps_the_formula(self, convert):
        assert "HYPERLINK(" in convert([["h", "i"], ['=HYPERLINK("https://example.com/","x")', "b"]], value_mode="formula")


class TestFills:
    ROWS = [["工程", "1", "2", "3"], ["設計", None, None, None], ["開発", None, None, None]]

    def test_bars(self, convert):
        def edit(ws):
            paint(ws, "A1:D1", "D9E1F2")
            paint(ws, "B2:C2")
            paint(ws, "C3:D3")
        text = convert(self.ROWS, edit)
        assert "| 設計 | ■ | ■ |  |\n| 開発 |  | ■ | ■ |\n\n※ ■ は塗りつぶしたセル\n" in text

    def test_colors_are_numbered(self, convert):
        def edit(ws):
            paint(ws, "B2:C2")
            paint(ws, "D3:D3", "FFC000")
        text = convert(self.ROWS, edit)
        assert "| 設計 | ■1 | ■1 |  |\n| 開発 |  |  | ■2 |" in text
        assert "■1 = #5B9BD5、■2 = #FFC000" in text

    @pytest.mark.parametrize("area", ["C2:C3", "A2:D2", "A1:D3"])
    def test_decoration_is_ignored(self, convert, area):
        assert "■" not in convert(self.ROWS, lambda ws: paint(ws, area))


class TestHeaderRows:
    ROWS = [["No", "予定", None], [None, "担当", "日付"], [1, "A", "4/1"]]

    @staticmethod
    def merge(ws):
        ws.merge_cells("A1:A2")
        ws.merge_cells("B1:C1")

    def test_joined(self, convert):
        text = convert(self.ROWS, self.merge)
        assert "| No | 予定 / 担当 | 予定 / 日付 |\n| ---: | --- | --- |\n| 1 | A | 4/1 |" in text

    def test_not_joined_without_header_detection(self, convert):
        assert "予定 / " not in convert(self.ROWS, self.merge, header_detection="none")

    def test_merged_category_is_not_a_header(self, convert):
        text = convert([["分類", "x"], [None, "y"], ["他", "z"]], lambda ws: ws.merge_cells("A1:A2"))
        assert "| 分類 | x |" in text

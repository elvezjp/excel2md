"""変換時に内容が欠ける・壊れる不具合の回帰テスト (実ファイルを変換して確認する)。"""
import csv
import datetime as dt
import re
import shutil
from pathlib import Path

import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.hyperlink import Hyperlink

from excel2md.cell_utils import md_escape
from excel2md.cli import main
from excel2md.verify_csv_markdown import verify_csv_markdown

FIXTURES = Path(__file__).parent / "fixtures"


def convert(path, *options):
    """CLI で CSV Markdown に変換し、本文を返す。"""
    main([str(path), "--csv-output-dir", str(path.parent), "--csv-markdown-enabled", "--no-csv-include-metadata", *options])
    return (path.parent / f"{path.stem}_csv.md").read_text(encoding="utf-8")


def convert_plain(path, *options):
    """CLI で標準 Markdown に変換し、本文を返す。"""
    out = path.parent / "out.md"
    main([str(path), "-o", str(out), "--no-csv-markdown-enabled", *options])
    return out.read_text(encoding="utf-8")


def csv_blocks(text):
    return [list(csv.reader(b.splitlines())) for b in re.findall(r"```csv\n(.*?)```", text, re.DOTALL)]


class TestImagesOutsideUsedRange:
    def test_links_are_output_without_print_area(self, tmp_path):
        path = Path(shutil.copy(FIXTURES / "test_standard.xlsx", tmp_path))
        text = convert(path)
        assert "![Image at B3](test_standard_images/画像_img_1.png)" in text
        assert "![Image at B6](test_standard_images/画像_img_2.jpg)" in text

    def test_verifier_accepts_the_output(self, tmp_path):
        path = Path(shutil.copy(FIXTURES / "test_standard.xlsx", tmp_path))
        convert(path)
        result = verify_csv_markdown(str(path), str(tmp_path / "test_standard_csv.md"))
        assert result["validation"]["status"] == "OK", result["validation"]


class TestPrintAreas:
    def _book(self, path, title, areas):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = title
        for r in range(1, 11):
            for c in range(1, 8):
                ws.cell(r, c, f"v{r}-{c}")
        ws.print_area = areas
        wb.save(path)

    @pytest.mark.parametrize("title", ["Sheet", "a,b 'c'!d"])
    def test_multiple_areas_csv(self, tmp_path, title):
        path = tmp_path / "multi.xlsx"
        self._book(path, title, "B2:C3,E5:F6")
        [rows] = csv_blocks(convert(path))
        assert rows == [
            ["v2-2", "v2-3", "", "", ""],
            ["v3-2", "v3-3", "", "", ""],
            ["", "", "", "", ""],
            ["", "", "", "v5-5", "v5-6"],
            ["", "", "", "v6-5", "v6-6"],
        ]

    def test_multiple_areas_plain_markdown(self, tmp_path):
        path = tmp_path / "multi.xlsx"
        self._book(path, "Sheet", "B2:C3,E5:F6")
        values = set(re.findall(r"v\d+\-\d", convert_plain(path)))
        assert values == {rf"v{r}-{c}" for r, c in
                          [(2, 2), (2, 3), (3, 2), (3, 3), (5, 5), (5, 6), (6, 5), (6, 6)]}


class TestDisplayedValues:
    CASES = [
        (dt.datetime(2026, 1, 5, 13, 30), "yyyy/m/d h:mm", "2026-01-05 13:30"),
        (dt.datetime(2026, 1, 5, 13, 30, 15), "yyyy/m/d h:mm:ss", "2026-01-05 13:30:15"),
        (dt.datetime(2026, 1, 5), "yyyy/m/d", "2026-01-05"),
        (dt.datetime(2026, 1, 5), 'yyyy"hs"m', "2026-01-05"),
        (dt.datetime(2026, 1, 5, 23, 59, 59, 900000), "yyyy/m/d h:mm:ss", "2026-01-06 00:00:00"),
        (dt.time(9, 5), "h:mm", "09:05"),
        (dt.timedelta(hours=30), "[h]:mm", "30:00"),
        (0.125, "0.0%", "12.5%"),
        (7, "0000", "0007"),
        (1234567, "#,##0", "1,234,567"),
        (True, "General", "TRUE"),
        (0.5, "# ?/?", "0.5"),
        (5, ";;;", "5"),
    ]

    def _book(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        for i, (value, fmt, _) in enumerate(self.CASES, start=1):
            ws.cell(i, 1, value).number_format = fmt
        wb.save(path)

    def test_csv(self, tmp_path):
        path = tmp_path / "f.xlsx"
        self._book(path)
        [rows] = csv_blocks(convert(path))
        assert [r[0] for r in rows] == [expected for _, _, expected in self.CASES]

    def test_raw_values_can_be_requested(self, tmp_path):
        path = tmp_path / "f.xlsx"
        self._book(path)
        [rows] = csv_blocks(convert(path, "--no-prefer-excel-display"))
        assert ["0.125"] in rows and ["1234567"] in rows

    def test_date_format_override_is_respected(self, tmp_path):
        path = tmp_path / "f.xlsx"
        self._book(path)
        [rows] = csv_blocks(convert(path, "--date-format-override", "YYYY/MM"))
        assert rows[0] == ["2026/01"]


class TestPlainMarkdownLinks:
    def _book(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["name", "num", "link"])
        ws.append(["x|y", 1.5, "a_b"])
        ws["C2"].hyperlink = "https://example.com/a_b(1)?q=x|y"
        ws.append(["1行目\n2行目", -3, "z"])
        wb.save(path)

    def test_footnote(self, tmp_path):
        path = tmp_path / "l.xlsx"
        self._book(path)
        text = convert_plain(path)
        assert r"a_b[^1]" in text
        assert "[^1]: https://example.com/a_b(1)?q=x|y" in text

    def test_inline(self, tmp_path):
        path = tmp_path / "l.xlsx"
        self._book(path)
        text = convert_plain(path, "--hyperlink-mode", "inline")
        assert r"[a_b](https://example.com/a_b%281%29?q=x%7Cy)" in text

    def test_inline_plain(self, tmp_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["外部", "内部"])
        ws.append(["go", "go"])
        ws["A2"].hyperlink = "https://example.com/a_b-c*d*"
        ws["B2"].hyperlink = Hyperlink(ref="B2", location="'_a|b_'!A1")
        path = tmp_path / "p.xlsx"
        wb.save(path)
        text = convert_plain(path, "--hyperlink-mode", "inline_plain")
        assert r"| go (https://example.com/a_b-c\*d\*) | go (→'\_a\|b\_'!A1) |" in text

    def test_cells_stay_valid(self, tmp_path):
        path = tmp_path / "l.xlsx"
        self._book(path)
        text = convert_plain(path)
        assert "| --- | ---: | --- |" in text  # 小数・負数も数値列として右寄せ
        assert r"| x\|y | 1.5 |" in text
        assert "1行目<br>2行目" in text

    def test_md_escape_escapes_once(self):
        assert md_escape("a|b\nc", "safe") == r"a\|b<br>c"
        assert md_escape("a|b\nc", "minimal") == r"a\|b<br>c"


@pytest.mark.parametrize("run", [convert, convert_plain])
def test_chart_sheet_is_output_as_table(tmp_path, run):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["data", 1])
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=1))
    wb.create_chartsheet("Graph", 0).add_chart(chart)
    path = tmp_path / "chart.xlsx"
    wb.save(path)
    text = run(path)
    assert "data" in text
    assert "## Graph\n\n### グラフ（縦棒）\n\n| 項目 | 系列1 |" in text


@pytest.mark.parametrize("option, suffix", [("--csv-markdown-enabled", "_csv"), ("--no-csv-markdown-enabled", "")])
def test_split_by_sheet_does_not_overwrite(tmp_path, option, suffix):
    wb = openpyxl.Workbook()
    wb.active.title = "a.b"
    wb["a.b"].append(["first"])
    wb.create_sheet("a_b").append(["second"])
    wb.create_sheet("A.B_").append(["third"])
    path = tmp_path / "s.xlsx"
    wb.save(path)
    main([str(path), "--split-by-sheet", option])
    # 置換が不要なシートは従来どおりの名前になる
    assert "second" in (tmp_path / f"s_a_b{suffix}.md").read_text(encoding="utf-8")
    assert "first" in (tmp_path / f"s_a_b_2{suffix}.md").read_text(encoding="utf-8")
    assert "third" in (tmp_path / f"s_A_B_{suffix}.md").read_text(encoding="utf-8")


class TestHiddenPolicy:
    def _book(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(1, 5):
            ws.append([f"{c}{r}" for c in "ABCDE"])
        ws.row_dimensions[2].hidden = True
        ws.column_dimensions.group("B", "C", hidden=True)  # 連続列は1件にまとめて保存される
        ws["A4"] = "merged"
        ws["B4"] = None
        hidden = wb.create_sheet("Hidden")
        hidden.append(["secret-sheet"])
        hidden.sheet_state = "hidden"
        wb.save(path)

    def test_exclude_csv(self, tmp_path):
        path = tmp_path / "h.xlsx"
        self._book(path)
        text = convert(path, "--hidden-policy", "exclude")
        assert csv_blocks(text) == [[["A1", "D1", "E1"], ["A3", "D3", "E3"], ["merged", "D4", "E4"]]]
        assert "Hidden" not in text

    def test_exclude_plain(self, tmp_path):
        path = tmp_path / "h.xlsx"
        self._book(path)
        text = convert_plain(path, "--hidden-policy", "exclude")
        assert "secret" not in text and "Hidden" not in text
        assert not re.search(r"[ABCDE]2|[BC][134]", text)

    def test_default_keeps_everything(self, tmp_path):
        path = tmp_path / "h.xlsx"
        self._book(path)
        text = convert(path)
        assert "B2" in text and "secret-sheet" in text

    def test_merged_value_survives_hidden_origin(self, tmp_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "title"
        ws.merge_cells("A1:B2")
        ws["C1"], ws["C2"] = "c1", "c2"
        ws.row_dimensions[1].hidden = True
        path = tmp_path / "m.xlsx"
        wb.save(path)
        assert csv_blocks(convert(path, "--hidden-policy", "exclude")) == [[["title", "", "c2"]]]

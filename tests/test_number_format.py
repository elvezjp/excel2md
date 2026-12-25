"""Excelの表示形式どおりの出力 (--excel-number-format) のテスト。

仕様書参照: spec_appendix.md §C.8
"""
import datetime

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.number_format import display_text, is_date_code
from excel2md.verify_csv_markdown import verify_csv_markdown

MOMENT = datetime.datetime(2026, 4, 1, 9, 5, 7)


@pytest.mark.parametrize("value, code, expected", [
    (1234567.5, "#,##0", "1,234,568"), (0, "#,##0", "0"), (7, "000", "007"), (1.5, "0.00", "1.50"),
    (0.5, "0%", "50%"), (0.1234, "0.0%", "12.3%"), (1230004, "000-0000", "123-0004"), (0.5, ".00", ".50"),
    (1.005, "0.00", "1.01"), (0.1 + 0.2, "0.00", "0.30"), (1, "0.##", "1."), (3, '0"件"', "3件"),
    (1234, '"¥"#,##0', "¥1,234"), (1234, "[$¥-411]#,##0", "¥1,234"), (1234, "\\¥#,##0_ ", "¥1,234"),
    (-1234, "#,##0;[Red]-#,##0", "-1,234"), (-1234, "#,##0;[赤]▲#,##0", "▲1,234"), (-5, "0_);(0)", "(5)"),
    (-1234, "#,##0", "-1,234"), (0, '0;-0;"－"', "－"), (1234567, "#,##0,", "1,235"),
    (1234567, '0.0,,"百万"', "1.2百万"), (12345, "0.00E+00", "1.23E+04"), (0.00012, "0.0E-0", "1.2E-4"),
    (123, '[<100]"小"0;"大"0', "大123"), (5, 'G/標準"円"', "5円"), (1, '"済"', "済"),
    ("山田", '@"様"', "山田様"), ("x", '0;0;0;"["@"]"', "[x]"),
])
def test_numbers_and_strings(value, code, expected):
    assert display_text(value, code).text == expected


@pytest.mark.parametrize("value, code, expected", [
    (MOMENT, "yyyy/m/d h:mm", "2026/4/1 9:05"), (MOMENT, "yyyy-mm-dd hh:mm:ss", "2026-04-01 09:05:07"),
    (MOMENT, "mm-dd-yy", "2026/4/1"), (MOMENT, "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", "2026年4月1日"),
    (MOMENT, '[$-411]ggge"年"m"月"d"日"', "令和8年4月1日"), (MOMENT, "[$-411]ge.m.d;@", "R8.4.1"),
    (MOMENT, "m/d(aaa)", "4/1(水)"), (MOMENT, "aaaa", "水曜日"), (MOMENT, "h:mm AM/PM", "9:05 AM"),
    (MOMENT, "mm:ss", "05:07"), (MOMENT, "d-mmm-yy", "1-Apr-26"),
    (datetime.datetime(2019, 4, 30), "[$-411]gge", "平31"),
    (datetime.datetime(2019, 5, 1), '[$-ja-JP-x-gannen]ggge"年"', "令和元年"),
    (datetime.datetime(2026, 4, 1, 9, 5, 7, 960000), "h:mm:ss.0", "9:05:08.0"),
    (datetime.datetime(2026, 4, 1, 23, 59, 59, 900000), "yyyy-mm-dd", "2026-04-01"),
    (datetime.datetime(2026, 4, 1, 9, 5, 59, 900000), "h:mm", "9:05"),
    (datetime.time(9, 30), "h:mm", "9:30"), (datetime.time(0, 0), "yyyy/m/d", "1900/1/0"),
    (datetime.timedelta(hours=30, minutes=5), "[h]:mm", "30:05"), (1.25, "[h]:mm", "30:00"),
    (46113, '[$-411]ge"."m"."d', "R8.4.1"),
])
def test_dates(value, code, expected):
    assert display_text(value, code).text == expected


@pytest.mark.parametrize("value, code", [
    (5, "General"), (True, "0"), (0.25, "# ?/?"), (1234, "[DBNum1]0"), (5, ";;;"), ("文字", "0"), (MOMENT, "bbbb"),
])
def test_formats_that_cannot_be_shown_fall_back_to_the_value(value, code):
    assert display_text(value, code) is None


@pytest.mark.parametrize("value, code, exact", [
    (0.5, "0%", True), (0.123, "0%", False), (1234, "#,##0", True), (1234.5, "#,##0", False), (1, '"済"', False),
    (MOMENT, "yyyy/m/d h:mm:ss", True), (MOMENT, "yyyy/m/d h:mm", False), (MOMENT, "yyyy/m/d", False),
    (MOMENT.replace(microsecond=123000), "yyyy/m/d h:mm:ss", False),
    (MOMENT.replace(microsecond=123000), "yyyy/m/d h:mm:ss.000", True),
    (MOMENT.replace(microsecond=123000), "yyyy/m/d h:mm", False),
    (MOMENT, "m/d h:mm:ss", False), (datetime.time(9, 30), "h:mm", True),
])
def test_loss_of_information_is_known(value, code, exact):
    assert display_text(value, code).is_exact is exact


def test_date_codes():
    assert is_date_code("[$-411]ge") and is_date_code("aaa") and is_date_code("[h]:mm")
    assert not is_date_code('0"day"') and not is_date_code("#,##0_a") and not is_date_code("General")


CELLS = [
    ("A1", 0.5, "0%", "0.5", "50%"),
    ("B1", 7, "000", "7", "007"),
    ("C1", 1234567, "#,##0", "1234567", '"1,234,567"'),
    ("D1", MOMENT, "yyyy/m/d h:mm:ss", "2026-04-01", "2026/4/1 9:05:07"),
    ("E1", MOMENT, "bbbb/m/d", "2026-04-01", "2026-04-01 09:05:07"),
    ("F1", 1234.5, "General", "1234.5", "1234.5"),
    ("G1", "#N/A", '@"様"', "#N/A", "#N/A"),
]


@pytest.fixture
def book(tmp_path):
    workbook = openpyxl.Workbook()
    for address, value, code, _, _ in CELLS:
        workbook.active[address] = value
        workbook.active[address].number_format = code
    path = tmp_path / "book.xlsx"
    workbook.save(path)
    return path


def test_default_output_is_unchanged(book, tmp_path):
    markdown = convert_to_markdown(str(book), csv_output_dir=str(tmp_path))["markdown"]
    assert "```csv\n" + ",".join(c[3] for c in CELLS) + "\n```" in markdown
    assert "表示形式" not in markdown


def test_output_follows_the_number_format(book, tmp_path):
    result = convert_to_markdown(str(book), csv_output_dir=str(tmp_path), excel_number_format=True)
    assert "```csv\n" + ",".join(c[4] for c in CELLS) + "\n```" in result["markdown"]
    assert "- **検証ステータス**: OK" in result["markdown"]
    assert "- **出力していない情報**" not in result["markdown"]
    assert verify_csv_markdown(str(book), result["output_path"])["validation"]["status"] == "OK"
    with open(result["output_path"], encoding="utf-8") as f:
        content = f.read().replace(",007,", ",7,")
    with open(result["output_path"], "w", encoding="utf-8") as f:
        f.write(content)
    assert verify_csv_markdown(str(book), result["output_path"])["validation"]["errors"] == [
        "シート「Sheet」 B1: 原本「007」、CSV「7」"]


def test_read_only_mode(book, tmp_path):
    result = convert_to_markdown(str(book), csv_output_dir=str(tmp_path), excel_number_format=True, read_only=True)
    assert "```csv\n" + ",".join(c[4] for c in CELLS) + "\n```" in result["markdown"]


def test_rounded_cells_are_noted(tmp_path):
    workbook = openpyxl.Workbook()
    workbook.active["A1"] = 1234.5
    workbook.active["A1"].number_format = "#,##0"
    workbook.save(tmp_path / "book.xlsx")
    markdown = convert_to_markdown(str(tmp_path / "book.xlsx"), csv_output_dir=str(tmp_path),
                                   excel_number_format=True)["markdown"]
    assert "Excelの表示に合わせ、桁や時刻などの一部を省いたセル1個: A1" in markdown


def test_japanese_builtin_dates(tmp_path):
    """日本語環境のExcelは、番号だけで日付の形式を指定する (31 は yyyy年m月d日)。"""
    workbook = openpyxl.Workbook()
    cell = workbook.active["A1"]
    cell.value = 46113
    cell.number_format = "0"
    cell._style.numFmtId = 31
    path = tmp_path / "book.xlsx"
    workbook.save(path)
    default = convert_to_markdown(str(path), csv_output_dir=str(tmp_path))["markdown"]
    assert "```csv\n46113\n```" in default and "日付を通し番号の数値で出力したセル1個: A1" in default
    shown = convert_to_markdown(str(path), csv_output_dir=str(tmp_path), excel_number_format=True)["markdown"]
    assert "```csv\n2026年4月1日\n```" in shown and "- **検証ステータス**: OK" in shown

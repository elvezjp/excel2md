# -*- coding: utf-8 -*-
"""数式の出力のテスト (value_mode と、計算結果が保存されていない数式)。"""

import re
import zipfile

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

from excel2md import convert_to_markdown
from excel2md.formulas import find_uncalculated


def make_book(path, results=None):
    """A3 に数式を持つブックを作る。results は Excel が保存する計算結果 (セル → 値)。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"], ws["A3"] = 1000, 2000, "=SUM(A1:A2)"
    ws["A3"].number_format = "#,##0"
    ws["B1"] = "=_xlfn.CONCAT(A1,A2)"
    ws["B2"] = ArrayFormula("B2", "=SUM(A1:A2*2)")
    wb.create_sheet("値だけ")["A1"] = "text"
    raw = path.with_suffix(".raw")
    wb.save(raw)
    with zipfile.ZipFile(raw) as src, zipfile.ZipFile(path, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "xl/worksheets/sheet1.xml":
                for cell, value in (results or {}).items():
                    pattern = rf'(<c r="{cell}"[^>]*>.*?</f>)<v\s*/>|(<c r="{cell}"[^>]*>.*?</f>)<v></v>'
                    data, count = re.subn(
                        pattern.encode(), lambda m, value=value: (m[1] or m[2]) + f"<v>{value}</v>".encode(), data
                    )
                    assert count == 1, data
            dst.writestr(name, data)
    return path


def rows(result):
    return result["markdown"].split("```csv\n")[1].split("\n```")[0].splitlines()


ALL = {"A3": 3000, "B1": 10002000, "B2": 6000}


def test_uncalculated_formulas_are_not_dropped(tmp_path):
    result = convert_to_markdown(make_book(tmp_path / "a.xlsx", {"B2": 6000}), csv_markdown_enabled=True)
    assert rows(result) == ['1000,"=CONCAT(A1,A2)"', "2000,6000", "=SUM(A1:A2),"]
    warnings = [w for w in result["warnings"] if "without a calculated value" in w]
    assert len(warnings) == 1 and "2 formula(s)" in warnings[0] and "B1, A3" in warnings[0]


@pytest.mark.parametrize("mode, expected", [
    ("display", ["1000,10002000", "2000,6000", '"3,000",']),
    ("formula", ['1000,"=CONCAT(A1,A2)"', "2000,=SUM(A1:A2*2)", "=SUM(A1:A2),"]),
    ("both", ['1000,"10002000 (=CONCAT(A1,A2))"', "2000,6000 (=SUM(A1:A2*2))", '"3,000 (=SUM(A1:A2))",']),
])
def test_value_mode(tmp_path, mode, expected):
    result = convert_to_markdown(make_book(tmp_path / "a.xlsx", ALL), value_mode=mode, csv_markdown_enabled=True)
    assert rows(result) == expected
    assert not any("calculated" in w for w in result["warnings"])


def test_plain_markdown(tmp_path):
    book = make_book(tmp_path / "a.xlsx", ALL)
    markdown = convert_to_markdown(book, value_mode="formula", csv_markdown_enabled=False)["markdown"]
    assert "=SUM(A1:A2)" in markdown


@pytest.mark.parametrize("xml, expected", [
    (b'<c r="A1"><f>1+1</f><v>2</v></c>', set()),
    (b'<c r="A1"><f>1+1</f><v/></c>', {"A1"}),
    (b'<c r="A1" s="1"><f>1+1</f></c><c r="B1"><v>1</v></c>', {"A1"}),
    (b'<c r="A1"><f t="shared" si="0"/><v></v></c>', {"A1"}),
    (b'<x:c r="AB12"><x:f>1+1</x:f></x:c>', {"AB12"}),
    # 計算結果が空文字列
    (b'<c r="A1" t="str"><f>IF(1,"","")</f><v></v></c>', set()),
    (b'<c r="A1"/><c r="B1"><f>1</f></c>', {"B1"}),
])
def test_find_uncalculated(xml, expected):
    assert find_uncalculated(xml) == expected

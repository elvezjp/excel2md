"""フォームの部品、入力規則、ヘッダーとフッターのテスト。"""
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.sheet_settings import _header_text

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
from make_business_samples import add_form_controls, form_control  # noqa: E402


def rewrite(path, controls=(), replace=()):
    """保存済みのブックに部品を加え、シートの XML の文字列を置き換える。"""
    if controls:
        path.write_bytes(add_form_controls(path.read_bytes(), {1: list(controls)}))
    with zipfile.ZipFile(path) as source:
        parts = {name: source.read(name) for name in source.namelist()}
    for old, new in replace:
        assert old.encode() in parts["xl/worksheets/sheet1.xml"]
        parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(old.encode(), new.encode())
    with zipfile.ZipFile(path, "w") as target:
        for name, data in parts.items():
            target.writestr(name, data)


@pytest.mark.parametrize("csv", [False, True])
def test_controls_on_merged_cells_and_beyond_the_used_range(tmp_path, csv):
    path = tmp_path / "a.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "区分"
    wb.active["B1"] = 3
    wb.active.merge_cells("B1:D2")
    wb.save(path)
    hidden = form_control("Checkbox", 1, 1, "隠した部品").replace("position:absolute", "visibility: hidden")
    rewrite(path, [
        form_control("Checkbox", 2, 4, "右"), form_control("Checkbox", 2, 3, "左<br>側", Checked=1),
        form_control("Radio", 6, 1, "範囲の外", Checked=1), form_control("Spin", 6, 1), hidden,
    ])
    result = convert_to_markdown(path, csv_markdown_enabled=csv)
    assert "☑ 左側 ☐ 右 3" in result["markdown"].replace("左 側", "左側")
    assert "◉ 範囲の外" in result["markdown"] and "隠した" not in result["markdown"]
    assert result["warnings"] == []


def test_control_slightly_above_its_row_belongs_to_that_row(tmp_path):
    path = tmp_path / "a.xlsx"
    wb = openpyxl.Workbook()
    for value in ("1行目", "2行目"):
        wb.active.append([value])
    wb.save(path)
    control = form_control("Checkbox", 1, 1, Checked=1).replace("0, 5, 0, 2, 1, 0, 0, 18", "0, 5, 0, 17, 1, 0, 1, 16")
    rewrite(path, [control])
    markdown = convert_to_markdown(path)["markdown"]
    assert "☑ 2行目" in markdown and "☑ 1行目" not in markdown


def test_validations_referring_to_other_sheets(tmp_path):
    """別のシートを参照する入力規則は、拡張領域に書かれることがある。"""
    path = tmp_path / "a.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "状態"
    ws = wb.create_sheet("一覧 表")
    for value in ("未着手", "完了"):
        ws.append([value])
    wb.save(path)
    rewrite(path, replace=[("</worksheet>", (
        '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        '<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1">'
        '<x14:dataValidation type="list" allowBlank="1" xr:uid="{0}"><x14:formula1><xm:f>\'一覧 表\'!$A$1:$A$2</xm:f></x14:formula1>'
        '<xm:sqref>B2:B9 D1</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>'
    ).replace("<extLst>", '<extLst xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision">'))])
    assert "- D1, B2:B9: 未着手 / 完了" in convert_to_markdown(path)["markdown"]


def test_validations_outside_the_print_area_are_left_out(tmp_path):
    path = tmp_path / "a.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "状態"
    for area, choices in (("A2", '"内側"'), ("H20", '"外側"')):
        rule = openpyxl.worksheet.datavalidation.DataValidation(type="list", formula1=choices)
        rule.add(area)
        wb.active.add_data_validation(rule)
    wb.active.print_area = "A1:C3"
    wb.save(path)
    markdown = convert_to_markdown(path)["markdown"]
    assert "- A2: 内側" in markdown and "外側" not in markdown


@pytest.mark.parametrize("value, expected", [
    ('&L&"游ゴシック,太字"&12基本設計書&K00FF00 第2版&R&D', "基本設計書 第2版"),
    ("見積書 &A&R社外秘 A&&B", "見積書 ［シート名］ / 社外秘 A&B"),
    ("&CPage &P of &N", ""),
    ("&C- &P -&R&F", ""),
])
def test_header_text(value, expected):
    assert _header_text(value).replace("&amp;", "&") == expected

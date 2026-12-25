"""悪意のあるブックや巨大な範囲に対する上限 (Issue #54) のテスト。"""
import zipfile

import openpyxl
import pytest

from excel2md import ExcelConversionError, WorkbookLimitError, convert_to_markdown
from excel2md.cli import main

from .drawing_helpers import anchor, picture, save_with_drawing


def rewrite(path, member, edit):
    """xlsx 内の1ファイルを書き換えた複製を作る。"""
    out = path.with_name("edited.xlsx")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            data = src.read(name)
            dst.writestr(name, edit(data) if name == member else data)
    return out


@pytest.fixture
def book(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "first"
    wb.active.merge_cells("B2:C3")
    path = tmp_path / "book.xlsx"
    wb.save(path)
    return path


@pytest.mark.parametrize("member", ["xl/worksheets/sheet1.xml", "xl/workbook.xml", "xl/styles.xml"])
@pytest.mark.parametrize("padding", [b"", b"<!--" + b"x" * 200_000 + b"-->"], ids=["short", "long"])
def test_dtd_is_rejected(book, member, padding):
    dtd = padding + b'<!DOCTYPE x [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;">]>'

    def add_dtd(data):
        if data.startswith(b"<?xml"):
            head, rest = data.split(b"?>", 1)
            return head + b"?>" + dtd + rest
        return dtd + data

    with pytest.raises(WorkbookLimitError, match="DTD"):
        convert_to_markdown(str(rewrite(book, member, add_dtd)))


def test_huge_merge_is_rejected_before_loading(book):
    edited = rewrite(book, "xl/worksheets/sheet1.xml", lambda d: d.replace(b"B2:C3", b"B2:XFD1048576"))
    with pytest.raises(WorkbookLimitError, match="merged cells"):
        convert_to_markdown(str(edited))


def test_uncompressed_size(book, capsys):
    edited = rewrite(book, "docProps/app.xml", lambda d: d + b" " * 3 * 1024 * 1024)
    with pytest.raises(ExcelConversionError, match="over the limit of 2 MB"):
        convert_to_markdown(str(edited), max_uncompressed_mb=2)
    assert "first" in convert_to_markdown(str(edited))["markdown"]
    with pytest.raises(SystemExit) as error:
        main([str(edited), "--max-uncompressed-mb", "2"])
    assert error.value.code == 2
    assert "--max-uncompressed-mb" in capsys.readouterr().err


@pytest.mark.parametrize("csv_mode", [True, False])
class TestCellLimit:
    def test_blank_range_is_trimmed_without_loss(self, book, csv_mode):
        wb = openpyxl.load_workbook(book)
        wb.active["D5"] = "last"
        wb.active["XFD1048576"].font = openpyxl.styles.Font(bold=True)  # 書式だけのセル
        wb.save(book)
        text = convert_to_markdown(str(book), csv_markdown_enabled=csv_mode)["markdown"]
        assert "first" in text and "last" in text
        assert "上限" not in text

    def test_far_value_truncates_with_notice(self, book, csv_mode):
        wb = openpyxl.load_workbook(book)
        wb.active["J1000"] = "far"
        wb.save(book)
        text = convert_to_markdown(str(book), csv_markdown_enabled=csv_mode, max_cells_per_sheet=1000)["markdown"]
        assert "first" in text and "far" not in text
        assert "101行目以降（セル数の上限を超えたため）" in text


def test_invalid_image_position_is_clamped(tmp_path):
    path = save_with_drawing(tmp_path / "i.xlsx", anchor(picture(2, "rId1"), x=10**12, y=10**12), images=[b"\x89PNG"])
    text = convert_to_markdown(str(path), max_cells_per_sheet=100_000, csv_markdown_enabled=True)["markdown"]
    assert "x," in text

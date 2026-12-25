"""資源を使い切るように細工したブックへの対策のテスト (Issue #54、spec_appendix.md §B.6)。"""

import re
import zipfile

import openpyxl
import pytest

from excel2md import ConversionConfig, convert_to_markdown
from excel2md.cli import main
from excel2md.exceptions import ExcelConversionError, WorkbookOpenError
from excel2md.original_cells import OriginalWorkbook
from excel2md.verify_csv_markdown import verify_csv_markdown
from excel2md.workbook_loader import count_range_cells

SHEET = "xl/worksheets/sheet1.xml"
DRAWING = "xl/drawings/drawing1.xml"
WHOLE_SHEET = "A1:XFD1048576"
FAR_ROW = '<row r="1048576"><c r="XFD1048576"><v>1</v></c></row></sheetData>'
SHAPE = (
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
    ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>'
    "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
    "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
    '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="s"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>'
    '<a:xfrm><a:off x="0" y="800000"/><a:ext cx="1200000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"/></xdr:spPr>'
    "<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>受付</a:t></a:r></a:p></xdr:txBody></xdr:sp>"
    "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>")
SHAPE_RELS = (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1"'
    ' Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"'
    ' Target="../drawings/drawing1.xml"/></Relationships>')


def make_book(path, replace=(), sheets=("表",), add=None, part=SHEET):
    """小さなブックを作り、part の XML を (元の文字, 新しい文字) で書き換える。"""
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name in sheets:
        sheet = book.create_sheet(name)
        sheet["A1"], sheet["B2"] = "項目", "値"
    book.save(path)
    with zipfile.ZipFile(path) as source:
        members = {name: source.read(name).decode("utf-8") for name in source.namelist()}
    for old, new in replace:
        assert old in members[part]
        members[part] = members[part].replace(old, new)
    members.update(add or {})
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for name, text in members.items():
            target.writestr(name, text)
    return path


def convert(path, tmp_path, **options):
    return convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"), **options)["markdown"]


class TestEntities:
    DOCTYPE = '<!DOCTYPE x [<!ENTITY a "AAAAAAAAAA"><!ENTITY b "&a;&a;&a;">]>'
    CELL = '<row r="5"><c r="A5" t="inlineStr"><is><t>&b;</t></is></c></row></sheetData>'

    @pytest.mark.parametrize("read_only", [False, True])
    def test_entities_in_sheet_are_refused(self, tmp_path, read_only):
        path = make_book(tmp_path / "book.xlsx", [("<worksheet", self.DOCTYPE + "<worksheet"), ("</sheetData>", self.CELL)])
        with pytest.raises(WorkbookOpenError):
            convert(path, tmp_path, read_only=read_only)

    def test_error_message_and_exit_code(self, tmp_path, capsys):
        path = make_book(tmp_path / "book.xlsx", [("<worksheet", self.DOCTYPE + "<worksheet"), ("</sheetData>", self.CELL)])
        with pytest.raises(SystemExit) as exit_info:
            main([str(path)])
        assert exit_info.value.code == 2
        assert "declares entities" in capsys.readouterr().err

    @pytest.mark.parametrize("part", ["xl/workbook.xml", "xl/_rels/workbook.xml.rels"])
    def test_entities_in_workbook_are_refused(self, tmp_path, part):
        root = {"xl/workbook.xml": "<workbook", "xl/_rels/workbook.xml.rels": "<Relationships"}[part]
        path = make_book(tmp_path / "book.xlsx", [(root, self.DOCTYPE + root)], part=part)
        with pytest.raises(WorkbookOpenError):
            convert(path, tmp_path)

    def test_own_reader_refuses_entities(self, tmp_path):
        """照合で原本を読む処理は、openpyxl を通らない。"""
        path = make_book(tmp_path / "book.xlsx", [("<worksheet", self.DOCTYPE + "<worksheet"), ("</sheetData>", self.CELL)])
        with OriginalWorkbook(str(path)) as original, pytest.raises(ValueError):
            original.sheet("表")

    def test_unused_svg_with_entities_is_accepted(self, tmp_path):
        """Excelに貼ったSVGには、描画ソフトが書いたエンティティの宣言が残っていることがある。"""
        svg = '<!DOCTYPE svg [<!ENTITY ns "http://www.w3.org/2000/svg">]><svg xmlns="&ns;"/>'
        path = make_book(tmp_path / "book.xlsx", add={"xl/media/image1.svg": svg})
        assert "- **検証ステータス**: OK" in convert(path, tmp_path)


class TestSheetSize:
    def test_huge_sheet_is_skipped_and_reported(self, tmp_path, capsys):
        path = make_book(tmp_path / "book.xlsx", [("</sheetData>", FAR_ROW)], sheets=("巨大", "普通"))
        text = convert(path, tmp_path)
        assert "項目,\n,値\n" in text
        assert "- **変換していないシート**: 巨大（セルが多すぎる" in text
        assert "シートが出力されていない" in text
        assert "- **検証ステータス**: FAILED" in text
        assert "Sheet '巨大' has 17179869184 cells" in capsys.readouterr().err
        result = verify_csv_markdown(str(path), str(tmp_path / "out" / "book_csv.md"))
        assert result["validation"]["status"] == "FAILED"

    def test_split_by_sheet(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx", [("</sheetData>", FAR_ROW)], sheets=("巨大", "普通"))
        text = convert(path, tmp_path, split_by_sheet=True)
        assert "- **変換していないシート**: 巨大" in text
        assert "- **検証ステータス**: FAILED" in text
        output = tmp_path / "out" / "book_普通_csv.md"
        assert list((tmp_path / "out").glob("*.md")) == [output]
        validation = verify_csv_markdown(str(path), str(output))["validation"]
        assert validation["status"] == "FAILED"
        assert validation["errors"] == ["シート「巨大」 シートが出力されていない"]

    def test_error_when_no_sheet_is_left(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx", [("</sheetData>", FAR_ROW)])
        with pytest.raises(ExcelConversionError, match="--max-total-cells"):
            convert(path, tmp_path)

    def test_standard_markdown(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx", [("</sheetData>", FAR_ROW)], sheets=("巨大", "普通"))
        text = convert_to_markdown(str(path), output_path=str(tmp_path / "book.md"), csv_markdown_enabled=False)["markdown"]
        assert text.count("セルが多すぎるため、変換していません") == 1
        assert "項目" in text.split("## 普通")[1]

    def test_limit_is_shared_by_all_sheets(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx", sheets=("一", "二", "三"))
        assert "変換していないシート**: 三（" in convert(path, tmp_path, max_total_cells=8)
        assert "変換していないシート" not in convert(path, tmp_path, max_total_cells=12)
        assert "変換していないシート" not in convert(path, tmp_path, max_total_cells=0)

    def test_limit_is_recorded_for_verification(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx")
        assert '"max_total_cells": 100' in convert(path, tmp_path, max_total_cells=100)

    def test_print_area_limits_the_count(self, tmp_path):
        """印刷領域の外にある離れたセルは数えず、図形の文字を集めるときにも空のセルを作らない。"""
        path = tmp_path / "book.xlsx"
        make_book(path, [("</sheetData>", FAR_ROW), ("</worksheet>", '<drawing xmlns:r="http://schemas.openxmlformats.org'
                         '/officeDocument/2006/relationships" r:id="rId1"/></worksheet>')],
                  add={DRAWING: SHAPE, "xl/worksheets/_rels/sheet1.xml.rels": SHAPE_RELS})
        with zipfile.ZipFile(path) as source:
            members = {name: source.read(name).decode("utf-8") for name in source.namelist()}
        area = '<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">表!$A$1:$B$2</definedName></definedNames>'
        members["xl/workbook.xml"] = re.sub(r"<definedNames ?/>|(?=<calcPr)", area, members["xl/workbook.xml"], count=1)
        with zipfile.ZipFile(path, "w") as target:
            for name, text in members.items():
                target.writestr(name, text)
        text = convert(path, tmp_path, mermaid_enabled=True)
        assert "項目,\n,値\n" in text
        assert "受付" in text

    def test_declared_size_with_read_only(self, tmp_path):
        """read_only では、ファイルに書かれたシートの大きさがそのまま使われる。"""
        path = make_book(tmp_path / "book.xlsx", [('ref="A1:B2"', f'ref="{WHOLE_SHEET}"')], sheets=("巨大", "普通"))
        assert "変換していないシート**: 巨大（" in convert(path, tmp_path, read_only=True)
        assert "変換していないシート" not in convert(path, tmp_path)


class TestRanges:
    MERGE = ("</sheetData>", f'</sheetData><mergeCells count="1"><mergeCell ref="{WHOLE_SHEET}"/></mergeCells>')
    LINK = ("</sheetData>", f'</sheetData><hyperlinks><hyperlink ref="{WHOLE_SHEET}" location="表!A1"/></hyperlinks>')

    @pytest.mark.parametrize("replacement", [MERGE, LINK])
    def test_huge_range_is_refused_before_loading(self, tmp_path, replacement):
        path = make_book(tmp_path / "book.xlsx", [replacement])
        with pytest.raises(WorkbookOpenError, match="17179869184 cells"):
            convert(path, tmp_path)

    def test_verify_command_refuses_too(self, tmp_path):
        path = make_book(tmp_path / "book.xlsx")
        convert(path, tmp_path)
        make_book(path, [self.MERGE])
        with pytest.raises(WorkbookOpenError):
            verify_csv_markdown(str(path), str(tmp_path / "out" / "book_csv.md"))

    def test_count_adds_up_all_ranges(self, tmp_path):
        book = openpyxl.Workbook()
        for sheet in (book.active, book.create_sheet()):
            sheet.merge_cells("A1:B3")
            sheet.merge_cells("C1:C2")
        book.save(tmp_path / "book.xlsx")
        assert count_range_cells(tmp_path / "book.xlsx") == 16

    def test_moved_sheet_with_prefix_is_counted(self, tmp_path):
        """シートの場所と、名前空間の接頭辞は、ブックの中で自由に決められる。"""
        path = tmp_path / "book.zip"
        with zipfile.ZipFile(path, "w") as target:
            target.writestr("a.png", b"\x89PNG\r\n")
            target.writestr("x/y.bin", '<s:w xmlns:s="u"><s:mergeCell ref="A1:B2"/><s:mergeCell ref="?"/><s:mergeCell ref="A9:B1"/></s:w>')
        assert count_range_cells(path) == 4

    @pytest.mark.parametrize("hidden_policy", ["ignore", "exclude"])
    def test_column_range_beyond_the_last_column(self, tmp_path, hidden_policy):
        path = make_book(tmp_path / "book.xlsx", [
            ("<sheetData>", '<cols><col min="3" max="99999999999" hidden="1" width="9"/></cols><sheetData>')])
        assert "- **検証ステータス**: OK" in convert(path, tmp_path, hidden_policy=hidden_policy)


def test_default_limit():
    assert ConversionConfig().max_total_cells == 5_000_000

"""複数の印刷領域の統合と、画像リンクの欠落に関するテスト。

仕様書参照: spec.md §3.2.1、§8.3
"""
import zipfile

import openpyxl
import pytest

from excel2md import convert_to_markdown
from excel2md.drawing_index import _resolve_target
from excel2md.workbook_loader import get_print_areas
from tests.test_drawing_shapes import NS, REL

# 1x1の透明なPNG
PNG = bytes.fromhex("89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
                    "0000000d49444154789c6360000002000001000500010d0a2db40000000049454e44ae426082")


def picture(rid):
    return f'<xdr:pic><xdr:blipFill><a:blip xmlns:r="{REL}" r:embed="{rid}"/></xdr:blipFill></xdr:pic>'


def anchor(content, column, row):
    return (f"<xdr:oneCellAnchor><xdr:from><xdr:col>{column}</xdr:col><xdr:row>{row}</xdr:row></xdr:from>"
            f"{content}</xdr:oneCellAnchor>")


@pytest.fixture
def convert(tmp_path):
    """anchors の画像は、リレーションの rId1、rId2 を参照する。"""
    def run(cells, *anchors, title="図", print_area=None, absolute=False, **options):
        source, path = tmp_path / "source.xlsx", tmp_path / "book.xlsx"
        workbook = openpyxl.Workbook()
        workbook.active.title = title
        for address, value in cells.items():
            workbook.active[address] = value
        if print_area:
            workbook.active.print_area = print_area
        workbook.save(source)
        root = "/xl/" if absolute else "../"
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as dst:
            for name in src.namelist():
                dst.writestr(name, src.read(name))
            if anchors:
                head = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                dst.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                             f'{head}<Relationship Id="rId1" Type="{REL}/drawing" Target="{root}drawings/drawing1.xml"/></Relationships>')
                dst.writestr("xl/drawings/_rels/drawing1.xml.rels", head + "".join(
                    f'<Relationship Id="rId{i}" Type="{REL}/image" Target="{root}media/image{i}.png"/>' for i in (1, 2))
                    + "</Relationships>")
                dst.writestr("xl/drawings/drawing1.xml", f"<xdr:wsDr {NS}>{''.join(anchors)}</xdr:wsDr>")
                for i in (1, 2):
                    dst.writestr(f"xl/media/image{i}.png", PNG)
        markdown = convert_to_markdown(str(path), csv_output_dir=str(tmp_path / "out"),
                                       csv_include_description=False, **options)["markdown"]
        return markdown.split("```csv\n")[1].split("```")[0].splitlines() if "```csv" in markdown else markdown
    return run


class TestPrintAreas:
    CELLS = {"A1": "左上", "B2": "b", "C3": "間", "D4": "d", "E5": "右下", "G9": "領域外"}

    def test_areas_are_merged_into_one_bounding_rectangle(self, convert):
        rows = convert(self.CELLS, print_area="A1:B2,D4:E5")
        assert rows == ["左上,,,,", ",b,,,", ",,間,,", ",,,d,", ",,,,右下"]

    @pytest.mark.parametrize("title", ["a,b", "it's, ok", "a!b"])
    def test_sheet_names_with_separators(self, convert, title):
        assert len(convert(self.CELLS, title=title, print_area="A1:B2,D4:E5")) == 5

    def test_side_by_side_areas_do_not_overwrite_each_other(self, convert):
        assert convert(self.CELLS, print_area="A1:B2,D1:E2") == ["左上,,,,", ",b,,,"]

    def test_standard_markdown_leaves_out_cells_between_the_areas(self, convert):
        cells = {**self.CELLS, "B1": "項目", "A2": "1", "E4": "値", "D5": "2"}
        markdown = convert(cells, print_area="A1:B2,D4:E5", csv_markdown_enabled=False)
        assert "左上" in markdown and "右下" in markdown
        assert "間" not in markdown and "領域外" not in markdown


class TestImages:
    def test_image_beyond_the_used_range_keeps_its_link(self, convert):
        rows = convert({"A1": "見出し"}, anchor(picture("rId1"), 2, 3))
        assert rows == ["見出し,,", ",,", ",,", ",,![Image at C4](book_images/図_img_1.png)"]

    def test_image_below_the_last_value_in_the_print_area(self, convert):
        rows = convert({"A1": "見出し"}, anchor(picture("rId1"), 1, 3), print_area="A1:C10")
        assert rows[3] == ",![Image at B4](book_images/図_img_1.png)" and len(rows) == 4

    def test_image_outside_the_print_area_is_not_output(self, convert):
        assert convert({"A1": "a", "B1": "b"}, anchor(picture("rId1"), 5, 5), print_area="A1:B1") == ["a,b"]

    def test_images_in_one_cell_are_all_linked(self, convert):
        rows = convert({"A1": "図1"}, anchor(picture("rId1"), 0, 0), anchor(picture("rId2"), 0, 0))
        assert rows == ["![図1](book_images/図_img_1.png) ![図1](book_images/図_img_2.png)"]

    def test_grouped_images_are_all_linked(self, convert):
        group = f"<xdr:grpSp>{picture('rId1')}{picture('rId2')}</xdr:grpSp>"
        assert "_img_1.png" in convert({"A1": "図"}, anchor(group, 0, 0))[0]
        assert "_img_2.png" in convert({"A1": "図"}, anchor(group, 0, 0))[0]

    def test_absolute_relationship_targets(self, convert):
        assert "_img_1.png" in convert({"A1": "図"}, anchor(picture("rId1"), 0, 0), absolute=True)[0]

    def test_line_break_in_alt_text_keeps_one_line_per_row(self, convert):
        rows = convert({"A1": "上\n下", "A2": "次"}, anchor(picture("rId1"), 0, 0))
        assert rows == ["![上 下](book_images/図_img_1.png)", "次"]

    def test_skipped_sheet_writes_no_images(self, convert, tmp_path):
        convert({"A1": "図"}, anchor(picture("rId1"), 0, 0), no_print_area_mode="skip_sheet")
        assert not (tmp_path / "out" / "book_images").exists()


def test_used_range_counts_images_as_content():
    sheet = openpyxl.Workbook().active
    sheet["C3"] = 1
    assert get_print_areas(sheet, "used_range") == [(3, 3, 3, 3)]
    assert get_print_areas(sheet, "used_range", [(1, 5)]) == [(1, 3, 3, 5)]


@pytest.mark.parametrize("target, expected", [
    ("../media/a.png", "xl/media/a.png"), ("/xl/media/a.png", "xl/media/a.png"),
    ("a.png", "xl/drawings/a.png")])
def test_resolve_target(target, expected):
    assert _resolve_target("xl/drawings", target) == expected

"""人の確認用のSVG (shape_svg) のテスト。

仕様書参照: spec_appendix.md §C.6
"""
import time
import xml.etree.ElementTree as ET

import pytest
from openpyxl.styles import Border, PatternFill, Side

from excel2md import convert_to_markdown
from excel2md.image_extraction import unique_file_names
from tests.test_drawing_shapes import NS, SOLID_LINE, group, line, make_book, shape  # noqa: F401

SVG = "{http://www.w3.org/2000/svg}"


@pytest.fixture
def convert(make_book, tmp_path):  # noqa: F811
    def run(*elements, cells=None, edit=None, **options):
        path = make_book(*elements, cells=cells or {"A1": "見出し"}, edit=edit)
        options = {"shape_svg": True, "csv_output_dir": str(tmp_path / "out"), **options}
        return convert_to_markdown(str(path), **options)
    return run


@pytest.fixture
def svg(convert, tmp_path):
    def run(*elements, **kwargs):
        convert(*elements, **kwargs)
        return ET.parse(tmp_path / "out" / "book_shapes" / "図.svg").getroot()
    return run


def texts(root):
    return [t.text for t in root.iter(SVG + "text")]


def paths(root):
    return [p for g in root.iterfind(SVG + "g") for p in g.iterfind(SVG + "path")]


def text_x(root, text):
    return next(float(t.get("x")) for t in root.iter(SVG + "text") if t.text == text)


def test_no_file_unless_requested(convert, tmp_path):
    plain = convert(shape(2, "A", 0, 0), shape_svg=False)["markdown"]
    assert not (tmp_path / "out" / "book_shapes").exists()
    drawn = convert(shape(2, "A", 0, 0))["markdown"]
    assert (tmp_path / "out" / "book_shapes" / "図.svg").exists()

    def without_time(markdown):
        return [row for row in markdown.splitlines() if "生成日時" not in row]
    assert without_time(plain) == without_time(drawn)


def test_standard_markdown_writes_next_to_the_output(make_book, tmp_path):  # noqa: F811
    path = make_book(shape(2, "A", 0, 0), cells={"A1": "見出し"})
    target = tmp_path / "std" / "x.md"
    target.parent.mkdir()
    convert_to_markdown(str(path), output_path=target, csv_markdown_enabled=False, shape_svg=True)
    assert (tmp_path / "std" / "book_shapes" / "図.svg").exists()


def test_sheet_without_shapes_has_no_file(convert, tmp_path):
    convert()
    assert not (tmp_path / "out" / "book_shapes").exists()


def test_shapes_lines_and_cells_are_drawn_where_they_are(svg):
    root = svg(shape(2, "A", 100, 40), group(300, 0, 200, 80, (0, 0, 100, 40), shape(3, "B", 50, 20, 50, 20)),
               line(4, 200, 60, 200, 0), cells={"A1": "項目", "C10": "値"})
    a, b, arrow = [p.get("d") for p in paths(root)][:3]
    assert a == "M100 40L200 40L200 80L100 80Z"
    assert b == "M400 40L500 40L500 80L400 80Z"
    assert arrow == "M200 60L400 60"
    assert {"A", "B", "項目", "値"} <= set(texts(root))
    assert text_x(root, "値") == pytest.approx(2 * 61 + 2, abs=8)


def test_arrowhead_is_only_on_the_side_that_has_one(svg):
    def heads(**kwargs):
        root = svg(line(4, 0, 0, 100, 0, **kwargs), shape(2, "A", 200, 200))
        return [p.get("d").split("L")[0] for p in paths(root)[1:] if p.get("fill") not in (None, "none")]
    assert heads(tail=True) == ["M100 0"]
    assert heads(head=True, tail=False) == ["M0 0"]
    assert heads(tail=False) == []


def test_colors_and_dashes(svg):
    look = '<a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill>' + SOLID_LINE.replace("000000", "FF0000") % '<a:prstDash val="dash"/>'
    path = paths(svg(shape(2, "A", 0, 0, look=look)))[0]
    assert (path.get("fill"), path.get("stroke")) == ("#FFFF00", "#FF0000")
    assert path.get("stroke-dasharray")


def test_unknown_shape_is_marked_not_dropped(svg):
    root = svg(shape(2, "雲の中", 0, 0, kind="cloud"))
    assert "雲の中" in texts(root)
    assert paths(root)[0].get("stroke-dasharray")
    assert any("形を再現していない" in t for t in texts(root))


def test_shape_without_position_is_reported(svg):
    lost = line(4, 0, 0, 0, 0)
    assert any("描いていない図形と線が1個" in t for t in texts(svg(shape(2, "A", 0, 0), lost)))


def test_hidden_shape_is_not_drawn(svg):
    hidden = shape(3, "隠し", 0, 100).replace('name="図形 3"', 'name="図形 3" hidden="1"')
    assert "隠し" not in texts(svg(shape(2, "A", 0, 0), hidden))


def test_markup_in_text_is_escaped(svg):
    root = svg(shape(2, "&lt;script&gt; &amp;", 0, 0, 300), cells={"A9": "<b>&"})
    assert "<script> &" in texts(root) and "<b>&" in texts(root)
    assert root.find(f".//{SVG}script") is None


def test_long_text_is_kept(svg):
    long = "とても長い文字がセルに入っている場合でも全文を残す"
    root = svg(shape(2, "図形の幅より長い文字は折り返す", 200, 100, 60, 100), cells={"A1": long, "B1": "隣"})
    assert long in texts(root)
    inside = [t.text for t in root.iterfind(f"{SVG}g//{SVG}text")]
    assert "".join(inside) == "図形の幅より長い文字は折り返す" and len(inside) > 1


def test_borders_fills_and_merged_cells(svg):
    def edit(workbook):
        sheet = workbook.active
        sheet.merge_cells("A1:C1")
        sheet["A1"].fill = PatternFill("solid", fgColor="FFFFFF00")
        sheet["A2"].border = Border(bottom=Side(style="thin"))
    root = svg(shape(2, "A", 0, 100), edit=edit)
    yellow = [r for r in root.iter(SVG + "rect") if r.get("fill") == "#FFFF00"]
    assert len(yellow) == 1 and float(yellow[0].get("width")) == pytest.approx(3 * 64, abs=12)
    assert root.find(f"{SVG}path").get("d").count("M") == 1


def test_cells_outside_the_print_area_are_not_drawn(svg):
    def edit(workbook):
        workbook.active.print_area = "A1:B5"
    out = texts(svg(shape(2, "A", 0, 0), cells={"A1": "中", "D1": "社内メモ"}, edit=edit))
    assert "中" in out and "社内メモ" not in out


def test_long_sheet_draws_only_rows_around_the_shapes(svg):
    cells = {f"A{r}": f"行{r}" for r in range(1, 5001)}
    start = time.perf_counter()
    out = texts(svg(shape(2, "A", 100, 2000), cells=cells))
    assert time.perf_counter() - start < 5
    assert "行100" in out and "行1" not in out and "行5000" not in out


def test_failure_keeps_the_markdown(convert, monkeypatch, capsys):
    def fail(*args):
        raise ValueError("想定外")
    monkeypatch.setattr("excel2md.shape_svg.build_shape_svg", fail)
    assert "見出し" in convert(shape(2, "A", 0, 0))["markdown"]
    assert "Shape SVG output failed" in capsys.readouterr().err


def test_command_line_option():
    from excel2md.cli import build_argparser
    assert build_argparser().parse_args(["a.xlsx"]).shape_svg is False
    assert build_argparser().parse_args(["a.xlsx", "--shape-svg"]).shape_svg is True


def test_read_only_warns_and_keeps_the_markdown(convert, tmp_path, capsys):
    assert "見出し" in convert(shape(2, "A", 0, 0), read_only=True)["markdown"]
    assert not (tmp_path / "out" / "book_shapes").exists()
    assert "not available with --read-only" in capsys.readouterr().err


@pytest.mark.parametrize("body, attrs, side", [
    ('wrap="none"', "", 2), ('wrap="none"', 'rot="5400000"', 3), ('wrap="none" vert="eaVert"', "", 3)])
def test_text_outside_the_shape_is_inside_the_viewport(svg, body, attrs, side):
    long = "図形の枠よりもずっと長い、折り返さない説明の文字"
    root = svg(shape(2, long, 0, 0, 40, 40, attrs=attrs).replace("<a:bodyPr/>", f"<a:bodyPr {body}/>"))
    assert float(root.get("viewBox").split()[side]) > len(long) * 11 * 96 / 72


def test_file_names_never_collide():
    names = unique_file_names(["A|B", "A<B", "A_B_2", "a>b", "図"])
    assert names["A_B_2"] == "A_B_2" and names["図"] == "図"
    assert len({n.lower() for n in names.values()}) == 5


def test_transparency_is_kept(svg):
    look = '<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="30000"/></a:srgbClr></a:solidFill>'
    see_through, solid = paths(svg(shape(2, "", 0, 0, look=look), shape(3, "", 200, 0, look=look.replace("30000", "100000"))))
    assert see_through.get("fill-opacity") == "0.3" and solid.get("fill-opacity") is None


def test_hidden_group_and_line_without_color_are_not_drawn(svg):
    hidden = group(300, 0, 100, 40, (300, 0, 100, 40), shape(3, "B", 300, 0)).replace(
        'name="グループ"', 'name="グループ" hidden="1"')
    unseen = line(4, 100, 20, 200, 0).replace(SOLID_LINE % '<a:tailEnd type="triangle"/>', "<a:ln><a:noFill/></a:ln>")
    root = svg(shape(2, "A", 0, 0), hidden, unseen)
    assert "A" in texts(root) and "B" not in texts(root) and len(paths(root)) == 1


def test_chart_in_a_group_is_shown_where_it_is(svg):
    chart = ('<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="グラフ"/><xdr:cNvGraphicFramePr/>'
             '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="952500" y="0"/><a:ext cx="952500" cy="952500"/></xdr:xfrm>'
             "</xdr:graphicFrame>")
    out = texts(svg(group(0, 0, 200, 100, (0, 0, 200, 100), shape(2, "A", 0, 0), chart)))
    assert "グラフなど" in out and not any("位置が分からず" in t for t in out if t)

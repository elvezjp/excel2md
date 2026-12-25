"""図形と線の読み取り (drawing_shapes / shapesモードのMermaid) のテスト。

仕様書参照: spec_appendix.md §C.4
座標はピクセルで書き、DrawingMLへ書き出すときにEMUへ変換する。
"""
import time
import zipfile

import openpyxl
import pytest

from excel2md.mermaid_generator import _v14_extract_shapes_to_mermaid

MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS = ('xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SOLID_LINE = '<a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill>%s</a:ln>'


def emu(value):
    return int(value * 9525)


def xfrm(x, y, w, h, attrs="", child=""):
    return (f'<a:xfrm {attrs}><a:off x="{emu(x)}" y="{emu(y)}"/>'
            f'<a:ext cx="{emu(w)}" cy="{emu(h)}"/>{child}</a:xfrm>')


def shape(id_, text, x, y, w=100, h=40, kind="rect", plain=False, look=None, adjust="", attrs=""):
    look = look or ("<a:noFill/><a:ln><a:noFill/></a:ln>" if plain else SOLID_LINE % "")
    return (f'<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{id_}" name="図形 {id_}"/><xdr:cNvSpPr/></xdr:nvSpPr>'
            f'<xdr:spPr>{xfrm(x, y, w, h, attrs)}<a:prstGeom prst="{kind}"><a:avLst>{adjust}</a:avLst></a:prstGeom>{look}</xdr:spPr>'
            f'<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>')


def label(id_, text, x, y, w=40, h=20):
    return shape(id_, text, x, y, w, h, plain=True)


def line(id_, x, y, w, h, start=None, end=None, head=False, tail=True,
         attrs="", kind="straightConnector1"):
    ends = ('<a:headEnd type="triangle"/>' if head else "") + ('<a:tailEnd type="triangle"/>' if tail else "")
    links = ((f'<a:stCxn id="{start}" idx="0"/>' if start else "")
             + (f'<a:endCxn id="{end}" idx="0"/>' if end else ""))
    return (f'<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="{id_}" name="線 {id_}"/>'
            f'<xdr:cNvCxnSpPr>{links}</xdr:cNvCxnSpPr></xdr:nvCxnSpPr>'
            f'<xdr:spPr>{xfrm(x, y, w, h, attrs)}<a:prstGeom prst="{kind}"><a:avLst/></a:prstGeom>'
            f'{SOLID_LINE % ends}</xdr:spPr></xdr:cxnSp>')


def group(x, y, w, h, child_box, *children):
    cx, cy, cw, ch = child_box
    child = (f'<a:chOff x="{emu(cx)}" y="{emu(cy)}"/><a:chExt cx="{emu(cw)}" cy="{emu(ch)}"/>')
    return (f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="900" name="グループ"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>'
            f'<xdr:grpSpPr>{xfrm(x, y, w, h, child=child)}</xdr:grpSpPr>{"".join(children)}</xdr:grpSp>')


@pytest.fixture
def make_book(tmp_path):
    def make(*elements, cells=None, corners=None, ends=None, edit=None):
        """corners と ends は、要素の番号 → アンカーの左上と右下 (列, 行)。edit は、保存前のブックを変更する関数。"""
        source, path = tmp_path / "source.xlsx", tmp_path / "book.xlsx"
        workbook = openpyxl.Workbook()
        workbook.active.title = "図"
        for address, value in (cells or {}).items():
            workbook.active[address] = value
        if edit:
            edit(workbook)
        workbook.save(source)
        corner = ("<xdr:col>{0}</xdr:col><xdr:colOff>0</xdr:colOff>"
                  "<xdr:row>{1}</xdr:row><xdr:rowOff>0</xdr:rowOff>")
        starts = [(corners or {}).get(i, (0, 0)) for i in range(len(elements))]
        anchors = "".join(
            f"<xdr:twoCellAnchor><xdr:from>{corner.format(*start)}</xdr:from><xdr:to>{corner.format(*(ends or {}).get(i, (start[0] + 1, start[1] + 1)))}</xdr:to>"
            f"{e}<xdr:clientData/></xdr:twoCellAnchor>" for i, (e, start) in enumerate(zip(elements, starts)))
        with zipfile.ZipFile(source) as src, zipfile.ZipFile(path, "w") as dst:
            for name in src.namelist():
                dst.writestr(name, src.read(name))
            dst.writestr("xl/worksheets/_rels/sheet1.xml.rels",
                         '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         f'<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing1.xml"/>'
                         "</Relationships>")
            dst.writestr("xl/drawings/drawing1.xml", f"<xdr:wsDr {NS}>{anchors}</xdr:wsDr>")
        return path
    return make


@pytest.fixture
def to_mermaid(make_book):
    def convert(*elements, cells=None, corners=None, ends=None, print_areas=None, **opts):
        path = make_book(*elements, cells=cells, corners=corners, ends=ends)
        return _v14_extract_shapes_to_mermaid(
            str(path), openpyxl.load_workbook(path).active, {"mermaid_node_id_policy": "shape_id", **opts},
            print_areas=print_areas)
    return convert


A = shape(2, "A", 0, 0)
B = shape(3, "B", 300, 0)


class TestArrowDirection:
    @pytest.mark.parametrize("head, tail, expected", [
        (False, True, "s2 --> s3"),
        (True, False, "s3 --> s2"),
        (True, True, "s2 <--> s3"),
        (False, False, "s2 --- s3"),
    ])
    def test_direction_follows_arrowheads(self, to_mermaid, head, tail, expected):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 2, 3, head=head, tail=tail))
        assert f"  {expected}\n" in out


class TestGroups:
    def test_all_shapes_and_lines_in_nested_groups_are_read(self, to_mermaid):
        inner = group(300, 0, 100, 40, (300, 0, 100, 40), B)
        out = to_mermaid(group(0, 0, 400, 40, (0, 0, 400, 40), A, inner, line(4, 100, 20, 200, 0, 2, 3)))
        assert 's2["A"]' in out and 's3["B"]' in out and "s2 --> s3" in out

    def test_group_scale_and_offset_are_applied(self, to_mermaid):
        # グループ内の座標は (0,0)-(50,20) だが、シート上では (300,0)-(400,40) にある
        scaled = group(300, 0, 100, 40, (0, 0, 50, 20), shape(3, "B", 0, 0, 50, 20))
        out = to_mermaid(A, scaled, line(4, 100, 20, 200, 0))
        assert 's2 -->|"推定"| s3' in out


class TestRobustness:
    def test_shape_in_alternate_content_is_read_once(self, to_mermaid):
        wrapped = (f'<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="a14">{B}</mc:Choice>'
                   f'<mc:Fallback>{shape(3, "代替", 300, 0)}</mc:Fallback></mc:AlternateContent>')
        out = to_mermaid(A, wrapped, line(4, 100, 20, 200, 0, 2, 3))
        assert 's3["B"]' in out and "s2 --> s3" in out
        assert "代替" not in out

    def test_broken_position_does_not_lose_the_whole_drawing(self, to_mermaid):
        broken = shape(5, "C", 0, 100).replace('<a:off x="0"', '<a:off x="不正"')
        out = to_mermaid(A, B, broken, line(4, 100, 20, 200, 0, 2, 3))
        assert 's5["C"]' in out and "s2 --> s3" in out

    def test_shapes_sharing_an_id_are_all_kept(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 2, 3),
                         label(7, "はい", 180, 0), shape(7, "C", 0, 200))
        assert '|"はい"|' in out and '["C"]' in out

    def test_large_drawing_finishes_quickly(self, to_mermaid):
        rows = range(300)
        boxes = [shape(1000 + 2 * r + c, f"{r}-{c}", c * 300, r * 60) for r in rows for c in (0, 1)]
        arrows = [line(5000 + r, 100, r * 60 + 20, 200, 0) for r in rows]
        start = time.perf_counter()
        out = to_mermaid(*boxes, *arrows)
        assert time.perf_counter() - start < 5
        assert out.count("推定") == 300


class TestUnconnectedLines:
    def test_ends_touching_shapes_are_resolved_and_marked(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 105, 20, 190, 0))
        assert 's2 -->|"推定"| s3' in out

    def test_flipped_line_keeps_its_direction(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, attrs='flipH="1"'))
        assert 's3 -->|"推定"| s2' in out

    def test_rotated_elbow_connector(self, to_mermaid):
        # 90度回転した線。枠は (150,-50)-(250,150) を縦横入れ替えた位置に描かれる
        top, bottom = shape(2, "A", 250, -40), shape(3, "B", 50, 100)
        out = to_mermaid(top, bottom, line(4, 150, -50, 100, 200, attrs='rot="5400000"', kind="bentConnector3"))
        assert 's2 -->|"推定"| s3' in out

    def test_unresolved_arrow_is_reported_not_guessed(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 120, 0))
        assert "-->" not in out
        assert "%% つながり先を特定できない線: 「A」 → 不明" in out

    def test_equally_close_shapes_are_not_guessed(self, to_mermaid):
        overlapping = shape(5, "C", 300, 10)
        out = to_mermaid(A, B, overlapping, line(4, 100, 20, 200, 0))
        assert "「A」 → 不明" in out

    def test_shape_inside_a_frame_wins_over_the_frame(self, to_mermaid):
        frame = shape(5, "枠", 295, -50, 200, 200)
        out = to_mermaid(A, frame, B, line(4, 100, 20, 200, 0))
        assert 's2 -->|"推定"| s3' in out

    def test_arrow_touching_a_lifeline_belongs_to_its_owner(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 50, 40, 0, 200, start=2, tail=False),
                         line(5, 350, 40, 0, 200, start=3, tail=False), line(6, 50, 120, 300, 0))
        assert 's2 -->|"推定"| s3' in out
        assert "%%" not in out

    def test_nearby_shapes_are_not_connected_without_a_line(self, to_mermaid):
        out = to_mermaid(A, B, shape(5, "C", 0, 60))
        assert "--" not in out and "-.-" not in out


class TestLinesSavedAsShapes:
    """古い形式から変換したブックの、線の形をした図形 (xdr:sp)。"""

    def as_shape(self, connector):
        return connector.replace("cxnSp>", "sp>").replace("nvCxnSpPr", "nvSpPr").replace("cNvCxnSpPr", "cNvSpPr")

    @pytest.mark.parametrize("kind", ["line", "straightConnector1", "bentConnector3"])
    def test_line_shape_becomes_an_edge(self, to_mermaid, kind):
        out = to_mermaid(A, B, self.as_shape(line(4, 100, 20, 200, 0, kind=kind)))
        assert 's2 -->|"推定"| s3' in out
        assert "s4[" not in out and "線 4" not in out

    def test_line_shape_with_text_stays_a_node(self, to_mermaid):
        out = to_mermaid(A, B, shape(4, "注記", 100, 20, 200, 0, kind="line"))
        assert 's4["注記"]' in out

    def test_filled_arrow_shape_stays_a_node(self, to_mermaid):
        assert 's4["移行"]' in to_mermaid(A, B, shape(4, "移行", 100, 0, 200, 40, kind="rightArrow"))


class TestSpecialCharacters:
    @pytest.mark.parametrize("xml, expected", [
        ("[戻る]", "[戻る]"), ("{a|b}", "{a|b}"), ("it's", "it's"),
        ('a "b"', "a &quot;b&quot;"), ("&lt;id> → A->B", "&lt;id> → A->B"),
    ])
    def test_only_quote_and_tag_start_are_escaped(self, to_mermaid, xml, expected):
        out = to_mermaid(shape(2, xml, 0, 0), B, line(4, 100, 20, 200, 0, 2, 3), label(5, xml, 180, 0))
        assert f's2["{expected}"]' in out
        assert f's2 -->|"{expected}"| s3' in out


def test_preparation_shape_uses_valid_mermaid_syntax(to_mermaid):
    assert 's2{{"準備"}}' in to_mermaid(shape(2, "準備", 0, 0, kind="flowChartPreparation"))


class TestLineLabels:
    def test_text_beside_a_line_becomes_its_label(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 2, 3), label(5, "[はい]", 180, 0))
        assert 's2 -->|"[はい]"| s3' in out
        assert "s5[" not in out
        assert "%% 線の文字は、図形の位置から対応付けたもの（推定）" in out

    def test_label_on_an_inferred_line(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0), label(5, "はい", 180, 0))
        assert 's2 -->|"はい（推定）"| s3' in out

    def test_label_follows_the_bend_of_the_line(self, to_mermaid):
        # 折れ線は x=200 で縦に下りる。直線とみなすと遠い位置にある文字
        low = shape(3, "B", 300, 300)
        out = to_mermaid(A, low, line(4, 100, 20, 200, 300, 2, 3, kind="bentConnector3"),
                         label(5, "はい", 205, 40))
        assert 's2 -->|"はい"| s3' in out

    def test_ambiguous_text_stays_a_node_and_is_reported(self, to_mermaid):
        # 2本の線のちょうど中間にある文字
        out = to_mermaid(A, B, line(4, 100, 5, 200, 0, 2, 3), line(6, 100, 35, 200, 0, 3, 2),
                         label(5, "どちら", 180, 10))
        assert 's5["どちら"]' in out
        assert "|" not in out
        assert "%% どの線の文字か特定できない: 「どちら」" in out

    def test_distant_text_and_outlined_shapes_stay_nodes(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 2, 3), label(5, "注記", 180, 200),
                         shape(6, "処理", 180, 0, 40, 20))
        assert 's5["注記"]' in out and 's6["処理"]' in out
        assert "s2 --> s3" in out

    def test_connected_text_box_stays_a_node(self, to_mermaid):
        out = to_mermaid(A, label(3, "B", 300, 10), line(4, 100, 20, 200, 0, 2, 3))
        assert 's3["B"]' in out and "s2 --> s3" in out

    def test_text_of_a_line_that_is_not_drawn_is_kept(self, to_mermaid):
        # 接続先が画像などで、Mermaidのノードにならない線
        out = to_mermaid(A, line(4, 100, 20, 200, 0, 2, 999), label(5, "はい", 180, 0))
        assert 's5["はい"]' in out
        assert "%% つながり先を特定できない線: 「A」 → 不明" in out

    def test_text_nearest_to_an_unresolved_line_is_not_given_to_another(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 12, 200, 0, 2, 3), line(6, 100, 38, 120, 0),
                         label(5, "はい", 140, 24, h=24))
        assert "s2 --> s3" in out
        assert 's5["はい"]' in out

    def test_empty_text_box_does_not_label_a_line(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 2, 3), label(5, "", 180, 0))
        assert "s2 --> s3" in out


class TestSequenceFrames:
    """シーケンス図の「loop」などの枠に、線の端を取られないこと。"""
    PARTS = [shape(2, "画面", 40, 60, 120, 34), shape(3, "API", 260, 60, 120, 34), shape(4, "DB", 480, 60, 120, 34),
             line(5, 100, 94, 0, 306, 2, tail=False), line(6, 320, 94, 0, 306, 3, tail=False),
             line(7, 540, 94, 0, 306, 4, tail=False), line(8, 100, 150, 220, 0), line(9, 320, 200, 220, 0)]

    @pytest.mark.parametrize("box", [(80, 130, 480, 150), (280, 130, 290, 150), (80, 130, 260, 100), (20, 20, 640, 400)])
    def test_lines_reach_the_lifelines(self, to_mermaid, box):
        frame = shape(10, "loop", *box, look="<a:noFill/>" + SOLID_LINE % "")
        out = to_mermaid(*self.PARTS, frame)
        assert 's2 -->|"推定"| s3' in out and 's3 -->|"推定"| s4' in out and "不明" not in out

    def test_line_ending_inside_a_box_is_still_connected(self, to_mermaid):
        out = to_mermaid(shape(2, "A", 0, 0, 100, 100), shape(3, "B", 300, 0, 100, 100), line(4, 50, 50, 300, 0))
        assert 's2 -->|"推定"| s3' in out


class TestDuplicateIds:
    def test_line_goes_to_the_shape_it_touches(self, to_mermaid):
        copied = shape(2, "C", 0, 300)
        assert 's2 -->|"推定"| s3' in to_mermaid(A, B, copied, line(9, 100, 20, 200, 0))
        out = to_mermaid(A, B, copied, line(9, 100, 320, 200, -300, 2, 3))
        assert 's2["A"]' in out and 's2_2["C"]' in out and 's2_2 -->|"推定"| s3' in out

    def test_ambiguous_connection_is_not_guessed(self, to_mermaid):
        out = to_mermaid(A, B, shape(2, "C", 0, 300), line(9, 150, 200, 150, -180, 2, 3))
        assert "s2 --" not in out and "つながり先を特定できない線: 不明 → 「B」" in out


class TestTexts:
    def test_linked_cell_text_and_line_breaks_are_read(self, to_mermaid):
        linked = A.replace("<a:r><a:t>A</a:t></a:r>", '<a:fld id="{1}" type="TxLink"><a:rPr/><a:t>1,200円</a:t></a:fld>')
        broken = B.replace("<a:t>B</a:t></a:r>", "<a:t>Order</a:t></a:r><a:br/><a:r><a:t>Entry</a:t></a:r>")
        out = to_mermaid(linked, broken, cells={"B2": "となりのセル"})
        assert 's2["1,200円"]' in out and 's3["Order\nEntry"]' in out

    @pytest.mark.parametrize("text, expected", [
        (r"C:\new\name", "C:&bsol;new&bsol;name"), ("R&amp;D &amp;lt;", "R&D &amp;lt;"), ("#12;", "#35;12;"),
        ("```", "#96;#96;#96;"),
    ])
    def test_text_that_mermaid_would_change(self, to_mermaid, text, expected):
        assert f's2["{expected}"]' in to_mermaid(shape(2, text, 0, 0))

    @pytest.mark.parametrize("word", ["end", "style", "class", "graph", "click", "subgraph"])
    def test_reserved_word_is_not_used_as_an_id(self, to_mermaid, word):
        out = to_mermaid(shape(2, word, 0, 0), B, line(4, 100, 20, 200, 0, 2, 3), mermaid_node_id_policy="auto")
        assert f'{word}_["{word}"]' in out and f"{word}_ --> B" in out

    def test_text_taken_from_cells_is_marked(self, to_mermaid):
        out = to_mermaid(shape(2, "", 0, 0), B, cells={"B2": "となりのセル"}, corners={1: (10, 10)})
        assert "%% 文字のない図形に、周りのセルの文字を付けたもの（推定）: s2\n" in out
        assert "推定" not in to_mermaid(A, B)


def test_anchor_written_in_two_ways_is_read_once(make_book):
    path = make_book(A)
    with zipfile.ZipFile(path) as book:
        files = {name: book.read(name) for name in book.namelist()}
    drawing = files["xl/drawings/drawing1.xml"].decode()
    start, end = drawing.index("<xdr:twoCellAnchor>"), drawing.index("</xdr:wsDr>")
    anchor = drawing[start:end]
    files["xl/drawings/drawing1.xml"] = (
        f'{drawing[:start]}<mc:AlternateContent xmlns:mc="{MC}"><mc:Choice Requires="a14">{anchor}</mc:Choice>'
        f"<mc:Fallback>{anchor}</mc:Fallback></mc:AlternateContent>{drawing[end:]}")
    with zipfile.ZipFile(path, "w") as book:
        for name, content in files.items():
            book.writestr(name, content)
    out = _v14_extract_shapes_to_mermaid(str(path), openpyxl.load_workbook(path).active, {})
    assert out.count('["A"]') == 1


class TestReviewFixes:
    """レビューで見つかった問題。"""

    def test_percent_signs_do_not_become_a_directive_or_a_comment(self, to_mermaid):
        out = to_mermaid(shape(2, "%%{init: {'theme':'dark'}}%% x", 0, 0))
        assert "%%{" not in out and "#37;#37;{init: {'theme':'dark'}}#37;#37; x" in out
        paragraphs = shape(2, "a", 0, 0).replace("</a:p>", "</a:p><a:p><a:r><a:t>%% 重要</a:t></a:r></a:p>")
        assert 's2["a\n#37;#37; 重要"]' in to_mermaid(paragraphs)

    def test_percent_signs_in_comments_do_not_become_a_directive(self, to_mermaid):
        out = to_mermaid(shape(2, "%%{init: {}}%%", 0, 0), line(4, 500, 500, 100, 0, 2))
        assert "%% つながり先を特定できない線: 「% %{init: {}}% %」 → 不明" in out

    def test_leading_backtick_is_not_a_markdown_string(self, to_mermaid):
        assert 's2["#96;code` x"]' in to_mermaid(shape(2, "`code` x", 0, 0))

    def test_text_laid_over_an_empty_shape_is_the_text_of_that_shape(self, to_mermaid):
        out = to_mermaid(shape(2, "", 0, 0), label(5, "開始", 30, 10), B, line(4, 100, 20, 200, 0, 2, 3))
        assert 's2["開始"]' in out and "  s2 --> s3" in out and "s5" not in out
        assert "%% 文字のない図形に、重ねて置かれた文字を付けたもの（推定）: s2" in out

    def test_text_inside_a_frame_is_still_the_text_of_a_line(self, to_mermaid):
        frame = shape(9, "", 0, 0, 500, 200)
        out = to_mermaid(frame, shape(2, "A", 20, 20), shape(3, "B", 320, 20), line(4, 120, 40, 200, 0, 2, 3),
                         label(5, "はい", 200, 20))
        assert '  s2 -->|"はい"| s3' in out

    def test_connection_to_a_missing_shape_is_resolved_by_position(self, to_mermaid):
        out = to_mermaid(A, B, line(4, 100, 20, 200, 0, 99, 3))
        assert '  s2 -->|"推定"| s3' in out

    def test_shape_id_with_symbols_cannot_add_an_edge(self, to_mermaid):
        out = to_mermaid(shape("2 --&gt; s3; %%", "A", 0, 0), B)
        assert '  s2_____s3____["A"]' in out and "-->" not in out

    def test_hidden_shapes_are_left_out_and_counted(self, to_mermaid):
        hidden = shape(7, "secret", 0, 100).replace('name="図形 7"', 'name="図形 7" hidden="1"')
        out = to_mermaid(A, hidden)
        assert "secret" not in out and "%% 非表示の図形と線1個は出力していない" in out

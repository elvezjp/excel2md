"""図形・グループ・未変換要素の報告に関するテスト。"""
import pytest

from excel2md.cli import main
from excel2md.drawing_shapes import parse_drawing
from excel2md.verify_csv_markdown import verify_csv_markdown

from .drawing_helpers import (
    anchor, connector, drawing_xml, graphic_frame, group, picture, save_with_drawing, shape,
)

PNG = b"\x89PNG\r\n\x1a\n"


def convert(path, *options):
    main([str(path), "--csv-output-dir", str(path.parent), "--no-csv-include-description", *options])
    return (path.parent / f"{path.stem}_csv.md").read_text(encoding="utf-8")


def mermaid_lines(path, *options):
    text = convert(path, "--mermaid-enabled", *options)
    return [line.strip() for line in text.split("```mermaid\n")[1].split("```")[0].splitlines()]


class TestGroups:
    def test_all_members_are_converted(self, tmp_path):
        inner = group(shape(3, "B", 0, 4) + shape(4, "C", 0, 8), 0, 4, 2, 6)
        content = group(shape(2, "A") + inner + connector(5, 2, 3) + connector(6, 3, 4), 0, 0, 2, 10)
        path = save_with_drawing(tmp_path / "g.xlsx", anchor(content, 0, 0, 2, 10))
        assert mermaid_lines(path) == [
            "flowchart TD", 'A["A"]', 'B["B"]', 'C["C"]', "A --> B", "B --> C",
        ]

    def test_child_coordinates_are_scaled(self):
        # 子の座標系 (0..10) を、シート上の (10..30) へ2倍に拡大して写す
        content = group(shape(2, "A", 5, 5, 5, 5), 10, 10, 20, 20, child=(0, 0, 10, 10))
        [item] = parse_drawing(drawing_xml(anchor(content, 10, 10, 20, 20))).items
        assert item.rect == (2000000, 2000000, 3000000, 3000000)
        assert item.cell == (21, 21)

    def test_grouped_images_and_images_in_same_cell(self, tmp_path):
        path = save_with_drawing(
            tmp_path / "p.xlsx",
            anchor(group(picture(2, "rId1", 1, 0) + picture(3, "rId2", 1, 3), 1, 0, 1, 4), 1, 0, 0, 3),
            anchor(picture(4, "rId3"), 0, 0), anchor(picture(5, "rId4"), 0, 0),
            images=[PNG + bytes([n]) for n in range(4)],
        )
        text = convert(path)
        for n in range(1, 5):
            assert f"Sheet_img_{n}.png)" in text
            assert (tmp_path / "p_images" / f"Sheet_img_{n}.png").read_bytes()[-1] == n - 1


class TestConnectors:
    @pytest.mark.parametrize("heads, expected", [
        ("end", "A --> B"), ("start", "B --> A"), ("both", "A <--> B"), ("none", "A --- B"),
    ])
    def test_arrow_heads(self, tmp_path, heads, expected):
        path = save_with_drawing(
            tmp_path / "c.xlsx", anchor(shape(2, "A")), anchor(shape(3, "B", 0, 5), 0, 5),
            anchor(connector(4, 2, 3, heads=heads)),
        )
        assert mermaid_lines(path)[-1] == expected

    def test_unattached_ends_snap_to_near_shapes(self, tmp_path):
        frame = shape(9, "枠", -1, -1, 20, 20)  # 全体を囲む枠より、近くの図形を優先する
        path = save_with_drawing(
            tmp_path / "s.xlsx", anchor(frame), anchor(shape(2, "A", 0, 0)), anchor(shape(3, "B", 6, 6)),
            # 右下 (6,6) から左上 (2,2) へ向かう線
            anchor(connector(4, x=3, y=3, w=2, h=2, extra='flipH="1" flipV="1"')),
        )
        assert mermaid_lines(path)[-1] == "B --> A"

    def test_far_line_is_reported(self, tmp_path):
        path = save_with_drawing(
            tmp_path / "f.xlsx", anchor(shape(2, "A")), anchor(shape(3, "B", 0, 20), 0, 20),
            anchor(connector(4, 2, None, x=1, y=2, h=5), 1, 2),
        )
        text = convert(path, "--mermaid-enabled")
        assert "-->" not in text
        assert "inferred" not in text
        assert "つながる図形が分からない線 1件（「コネクタ 4」 B3）" in text

    def test_text_box_on_a_line_becomes_its_label(self, tmp_path):
        path = save_with_drawing(
            tmp_path / "l.xlsx", anchor(shape(2, "判定", preset="flowChartDecision")), anchor(shape(3, "B", 0, 10)),
            anchor(shape(4, "C", 10, 0)), anchor(connector(5, 2, 3, x=1, y=2, w=0, h=8)),
            anchor(connector(6, 2, 4, x=2, y=1, w=8, h=0)),
            anchor(shape(7, "はい", 1, 5, 1, 1, text_box=True)), anchor(shape(8, "いいえ", 5, 0, 1, 1, text_box=True)),
            anchor(shape(9, "注記", 20, 20, 1, 1, text_box=True)),
        )
        lines = mermaid_lines(path)
        assert '_ -->|"はい"| B' in lines and '_ -->|"いいえ"| C' in lines
        assert any('"注記"' in line for line in lines)
        assert not any('["はい"]' in line for line in lines)


class TestNodes:
    def test_syntax(self, tmp_path):
        presets = ["hexagon", "parallelogram", "can", "flowChartPredefinedProcess", "flowChartConnector"]
        path = save_with_drawing(tmp_path / "n.xlsx", *(
            anchor(shape(n, f"N{n}", preset=preset)) for n, preset in enumerate(presets)
        ), anchor(connector(20, 0, 1)))
        lines = mermaid_lines(path)
        assert lines[1:6] == ['N0{{"N0"}}', 'N1[/"N1"/]', 'N2[("N2")]', 'N3[["N3"]]', 'N4(("N4"))']

    def test_reserved_id_and_line_break(self, tmp_path):
        path = save_with_drawing(tmp_path / "e.xlsx", anchor(shape(2, "end")), anchor(shape(3, "1行目\n2行目")))
        lines = mermaid_lines(path)
        assert 'end_["end"]' in lines
        assert '_1_2_["1行目<br/>2行目"]' in lines


class TestUnconverted:
    CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"

    def _book(self, tmp_path):
        return save_with_drawing(
            tmp_path / "u.xlsx",
            anchor(shape(2, "開始")), anchor(shape(3, "終了", 0, 5), 0, 5), anchor(connector(4, 2, 3)),
            anchor(graphic_frame(6, "組織図", self.DIAGRAM), 3, 3),
        )

    def test_reported_in_body_and_stderr(self, tmp_path, capsys):
        path = self._book(tmp_path)
        text = convert(path)
        assert "> - 図形 2件（「開始」 A1、「終了」 A6）\n> - 線 1件\n" in text
        assert "> - SmartArt 1件（「組織図」 D4）" in text
        err = capsys.readouterr().err
        assert "not converted: 図形 2件" in err and "--mermaid-enabled" in err

    def test_converted_shapes_are_not_reported(self, tmp_path):
        path = self._book(tmp_path)
        text = convert(path, "--mermaid-enabled")
        assert "図形 2件" not in text and "SmartArt 1件" in text
        result = verify_csv_markdown(str(path), str(tmp_path / "u_csv.md"))
        assert result["validation"]["status"] == "OK", result["validation"]

    def test_plain_markdown(self, tmp_path):
        path = save_with_drawing(tmp_path / "i.xlsx", anchor(picture(2, "rId1")), images=[PNG])
        out = tmp_path / "out.md"
        main([str(path), "-o", str(out), "--no-csv-markdown-enabled", "--no-image-extraction"])
        assert "> - 画像 1件（「図 2」 A1）" in out.read_text(encoding="utf-8")

    def test_alternate_content_is_not_counted_twice(self):
        content = ('<mc:AlternateContent><mc:Choice Requires="x">' + anchor(shape(2, "新")) +
                   "</mc:Choice><mc:Fallback>" + anchor(shape(3, "旧")) + "</mc:Fallback></mc:AlternateContent>")
        assert [i.text for i in parse_drawing(drawing_xml(content)).items] == ["新"]

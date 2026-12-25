"""図形の位置の説明 (mermaid_shape_positions) のテスト。

仕様書参照: spec_appendix.md §C.4.6
図形の座標はピクセル。列幅と行の高さは既定値 (列64px、行20px) のまま使う。
"""
import datetime

import openpyxl
import pytest

from tests.test_drawing_shapes import SOLID_LINE, group, label, line, make_book, shape, to_mermaid  # noqa: F401

COL, ROW = 64, 20


def at(column, row):
    """0から始まる列と行の、左上の座標。"""
    return column * COL, row * ROW


def callout(kind, tip, x, y, w=100, h=40):
    (tx, ty) = tip
    if kind.startswith("wedge"):
        values = {"adj1": (tx - x - w / 2) / w, "adj2": (ty - y - h / 2) / h}
    else:
        values = {"adj4": (tx - x) / w, "adj3": (ty - y) / h}
    adjust = "".join(f'<a:gd name="{n}" fmla="val {round(v * 100000)}"/>' for n, v in values.items())
    return shape(9, "注記", x, y, w, h, kind=kind, adjust=adjust)


@pytest.fixture
def positions(to_mermaid):  # noqa: F811
    def convert(*elements, **kwargs):
        out = to_mermaid(*elements, mermaid_shape_positions=True, **kwargs)
        block, text = out.split("\n```\n\n")
        assert block.startswith("```mermaid\n")
        return text
    return convert


def test_not_output_unless_requested(to_mermaid):  # noqa: F811
    assert to_mermaid(shape(2, "A", 0, 0)).endswith("\n```")


def test_cell_range_and_same_row(positions):
    out = positions(shape(2, "①", *at(0, 3), 20, 20), cells={"C4": "取引先名", "C5": "別の行"})
    assert "- `s2`「①」: 四角、A4。同じ行のセル: C4「取引先名」" in out
    assert "別の行" not in out


def test_cells_are_quoted_as_in_the_csv(positions):
    cells = {"C4": datetime.datetime(2026, 4, 1, 9, 30)}
    assert "C4「2026-04-01」" in positions(shape(2, "①", *at(0, 3), 20, 20), cells=cells)


def test_frame_lists_cells_and_shapes_inside(positions):
    red = '<a:noFill/>' + SOLID_LINE.replace("000000", "FF0000") % ""
    out = positions(shape(2, "", *at(1, 1), COL * 4, ROW * 6, look=red),
                    shape(3, "A", *at(2, 3), 40, 20), cells={"B2": "数量", "B4": "単価", "B9": "枠の外"})
    assert ("- `s2`（文字なし）: 四角、枠線 赤(#FF0000)、B2:E7。中の図形: `s3`「A」。"
            "範囲内のセル: B2「数量」、B4「単価」") in out
    assert "枠の外" not in out


def test_many_cells_are_counted_not_dropped_silently(positions):
    out = positions(shape(2, "枠", 0, 0, COL * 2, ROW * 20), cells={f"A{r}": f"値{r}" for r in range(1, 16)})
    assert "A10「値10」 ほか5セル" in out


@pytest.mark.parametrize("kind", ["wedgeRectCallout", "wedgeRoundRectCallout", "borderCallout1"])
def test_callout_tip_points_to_a_row(positions, kind):
    tip = (COL * 2 + 10, ROW * 5 + 10)
    out = positions(callout(kind, tip, 400, 10), cells={"B6": "納期"})
    assert "吹き出しの先: C6。先と同じ行のセル: B6「納期」" in out


def test_callout_tip_points_to_a_shape(positions):
    out = positions(shape(2, "A", 0, 200), callout("wedgeRectCallout", (50, 220), 400, 10))
    assert "吹き出しの先: A12、`s2`「A」" in out


def test_ranges_are_right_even_if_the_book_font_widens_columns(positions):
    # 標準フォントの違いで、列の実際の幅が72pxになっているブック。
    # グループ内の図形にはセルの番地がないため、他の図形のアンカーから求める
    wide = shape(2, "目印", 720, 0, 144, 40)
    inner = group(648, 0, 60, 20, (648, 0, 60, 20), shape(3, "中", 648, 0, 60, 20))
    out = positions(wide, inner, corners={0: (10, 0)}, ends={0: (12, 2)})
    assert "`s2`「目印」: 四角、K1:L2" in out
    assert "`s3`「中」: 四角、J1" in out


@pytest.mark.parametrize("width", [64, 72])
def test_right_end_of_a_frame_also_corrects_the_columns(positions, width):
    """すべての図形が左端のA列から始まるシートでは、枠の右端の位置から補正する。"""
    frame = shape(2, "枠", 0, 20, width * 8, 60)
    out = positions(frame, cells={"H2": "中", "I2": "外"}, corners={0: (0, 1)}, ends={0: (8, 4)})
    assert "`s2`「枠」: 四角、A2:H4。範囲内のセル: H2「中」" in out
    grouped = group(width * 8, 60, 100, 40, (0, 0, 100, 40), shape(3, "A", 0, 0))
    assert "`s3`「A」: 四角、I4:" in positions(grouped, corners={0: (8, 3)}, ends={0: (10, 5)})


def test_rotated_shape_does_not_mislead_the_columns(positions):
    rotated = shape(2, "縦", 100, 100, 200, 20, attrs='rot="5400000"')
    out = positions(rotated, shape(3, "A", *at(8, 0), 40, 20), corners={0: (3, 0)})
    assert "`s3`「A」: 四角、I1" in out


def test_shape_without_position_is_still_listed(positions):
    broken = shape(2, "A", 0, 0).replace("<a:xfrm ", "<a:old ").replace("</a:xfrm>", "</a:old>")
    assert "- `s2`「A」: 四角" in positions(broken)


def test_attached_line_text_is_not_listed(positions):
    out = positions(shape(2, "A", 0, 0), shape(3, "B", 300, 0), line(4, 100, 20, 200, 0, 2, 3),
                    label(5, "はい", 180, 0))
    assert "s5" not in out and out.count("\n- ") == 2


def test_long_and_multiline_cell_text_stays_on_one_line(positions):
    out = positions(shape(2, "①", 0, 0, 20, 20), cells={"C1": "一行目\n" + "長" * 100})
    assert "C1「一行目 " + "長" * 36 + "…」" in out


def test_small_mark_on_an_input_cell_shows_the_item_name_beside_it(positions):
    out = positions(shape(2, "", *at(4, 5), COL, ROW), cells={"B6": "残業理由", "E6": "[ ]"})
    assert "範囲内のセル: E6「[ ]」。同じ行のセル: B6「残業理由」" in out


def test_callout_into_a_table_shows_the_column_heading(positions):
    table = {"B2": "単価", "C2": "金額", "B3": 10, "C3": 20, "B4": 30, "C4": 40}
    out = positions(callout("wedgeRectCallout", (COL * 2 + 5, ROW * 3 + 5), 400, 200), cells=table)
    assert "先と同じ行のセル: B4「30」、C4「40」。列の先頭のセル: C2「金額」" in out


def test_frame_over_several_rows_lists_only_its_own_cells(positions):
    out = positions(shape(2, "", *at(1, 0), COL, ROW * 3), cells={"A1": "外", "B1": "甲", "B3": "乙"})
    assert "範囲内のセル: B1「甲」、B3「乙」" in out and "外" not in out


def test_cells_outside_the_print_area_are_not_quoted(positions):
    out = positions(shape(2, "①", 0, 0, 20, 20), cells={"B1": "項目", "D1": "社内メモ"},
                    print_areas=[(1, 1, 5, 3)])
    assert "B1「項目」" in out and "社内メモ" not in out


def test_failure_keeps_the_diagram(to_mermaid, monkeypatch, capsys):  # noqa: F811
    def fail(*args):
        raise ValueError("想定外")
    monkeypatch.setattr("excel2md.mermaid_generator.describe_positions", fail)
    out = to_mermaid(shape(2, "A", 0, 0), mermaid_shape_positions=True)
    assert 's2["A"]' in out and out.endswith("```")
    assert "Shape position description failed" in capsys.readouterr().err


def test_command_line_option(tmp_path):
    from excel2md.cli import build_argparser
    from excel2md.config import ConversionConfig
    assert ConversionConfig().to_opts_dict()["mermaid_shape_positions"] is False
    assert build_argparser().parse_args(["a.xlsx"]).mermaid_shape_positions is False
    assert build_argparser().parse_args(["a.xlsx", "--mermaid-shape-positions"]).mermaid_shape_positions is True


def test_read_only_warns_and_keeps_the_diagram(to_mermaid, monkeypatch, capsys):  # noqa: F811
    load = openpyxl.load_workbook
    monkeypatch.setattr(openpyxl, "load_workbook", lambda path: load(path, read_only=True))
    out = to_mermaid(shape(2, "A", 0, 0), mermaid_shape_positions=True)
    assert 's2["A"]' in out and "図形の位置" not in out
    assert "not available with --read-only" in capsys.readouterr().err


def test_text_cannot_add_markup_outside_the_code_block(positions):
    text = "&lt;img src=x onerror=alert(1)&gt; ![t](http://e.example/p.png)"
    out = positions(shape(2, text, *at(0, 3), 20, 20), cells={"C4": "<b>x</b> [a](http://e.example/)"})
    assert "<img" not in out and "<b>" not in out and "](" not in out
    assert "「&lt;img src=x onerror=alert(1)> ![t]\\(http://e.example/p.png)」" in out
    assert "C4「&lt;b>x&lt;/b> [a]\\(http://e.example/)」" in out


def test_default_column_width_without_anchors_to_cells(to_mermaid):  # noqa: F811
    """既定の列幅は64ピクセル。アンカーにセルの番号がない図形でも、20列先でずれない。"""
    from excel2md.cell_grid import CellGrid
    import openpyxl
    grid = CellGrid(openpyxl.Workbook().active, ({}, {}))
    assert grid.cell_at(64 * 30 * 9525 + 9525, 0) == (0, 30)
    assert grid.cell_at(64 * 30 * 9525 - 9525, 0) == (0, 29)

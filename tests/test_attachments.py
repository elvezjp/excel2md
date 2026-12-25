# -*- coding: utf-8 -*-
"""グラフ・SmartArt・コメントの出力のテスト。"""

import re

import openpyxl
import pytest
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment

from excel2md import convert_to_markdown

from .drawing_helpers import anchor, graphic_frame, save_with_drawing

CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CHARTEX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
MAIN = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def section(result, heading):
    """見出しから次の見出しまで。"""
    text = result["markdown"]
    return re.split(r"\n\n(?:###|---)", text[text.index(heading):])[0]


def convert_frame(path, uri, reference, xml):
    save_with_drawing(path, anchor(graphic_frame(2, "図 1", uri, reference)), parts=[("xl/parts/part1.xml", xml)])
    return convert_to_markdown(path, csv_markdown_enabled=True)


def convert_chart(path, body):
    return convert_frame(
        path, CHART, f'<c:chart xmlns:c="{CHART}" xmlns:r="{REL}" r:id="rIdP1"/>',
        f'<c:chartSpace xmlns:c="{CHART}" xmlns:a="{MAIN}"><c:chart>{body}</c:chart></c:chartSpace>',
    )


def cache(tag, values, code=None):
    kind = "num" if code else "str"
    points = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values) if v is not None)
    return (f"<c:{tag}><c:{kind}Ref><c:f>S!A1</c:f><c:{kind}Cache>{f'<c:formatCode>{code}</c:formatCode>' if code else ''}"
            f'<c:ptCount val="{len(values)}"/>{points}</c:{kind}Cache></c:{kind}Ref></c:{tag}>')


def test_chart_uses_cached_values_and_formats(tmp_path):
    result = convert_chart(tmp_path / "c.xlsx", (
        "<c:title><c:tx><c:rich><a:p><a:r><a:t>売上</a:t></a:r><a:r><a:t>推移</a:t></a:r></a:p></c:rich></c:tx></c:title>"
        "<c:plotArea><c:barChart><c:barDir val=\"bar\"/><c:ser>"
        + cache("tx", ["東"]) + cache("cat", [45383, 45413], "yyyy/m/d") + cache("val", [1234567, None], "#,##0")
        + "</c:ser></c:barChart><c:lineChart><c:ser>"
        + cache("tx", ["率"]) + cache("cat", [45383, 45413], "yyyy/m/d") + cache("val", [0.5, 0.25], "0%")
        + "</c:ser></c:lineChart></c:plotArea>"
    ))
    assert section(result, "### グラフ") == (
        "### グラフ: 売上推移（横棒・折れ線）\n\n| 項目 | 東 | 率 |\n| --- | ---: | ---: |\n"
        "| 2024-04-01 | 1,234,567 | 50% |\n| 2024-05-01 |  | 25% |"
    )
    assert not any("not converted" in w for w in result["warnings"])


def test_multi_level_categories(tmp_path):
    levels = "".join(
        "<c:lvl>" + "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in level) + "</c:lvl>"
        for level in ([(0, "4月"), (1, "5月"), (2, "4月")], [(0, "2023"), (2, "2024")])
    )
    result = convert_chart(tmp_path / "m.xlsx", (
        "<c:plotArea><c:pieChart><c:ser><c:cat><c:multiLvlStrRef><c:multiLvlStrCache><c:ptCount val=\"3\"/>"
        f"{levels}</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>{cache('val', [1, 2, 3], 'General')}"
        "</c:ser></c:pieChart></c:plotArea>"
    ))
    assert "| 2023 / 4月 | 1 |\n| 2023 / 5月 | 2 |\n| 2024 / 4月 | 3 |" in section(result, "### グラフ（円）")


def test_chart_without_cache_reads_cells(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上 'A'"
    for row in (["月", "東"], ["4月", 0.5], ["5月", 1]):
        ws.append(row)
    ws["B2"].number_format = "0%"
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=3))
    ws.add_chart(chart, "D2")
    wb.save(tmp_path / "o.xlsx")
    result = convert_to_markdown(tmp_path / "o.xlsx", csv_markdown_enabled=True)
    assert section(result, "### グラフ") == "### グラフ（縦棒）\n\n| 項目 | 東 |\n| --- | ---: |\n| 4月 | 50% |\n| 5月 | 1 |"


def test_extended_chart(tmp_path):
    xml = (
        f'<cx:chartSpace xmlns:cx="{CHARTEX}" xmlns:a="{MAIN}"><cx:chartData><cx:data id="0">'
        '<cx:strDim type="cat"><cx:lvl ptCount="2"><cx:pt idx="0">開始</cx:pt><cx:pt idx="1">増加</cx:pt></cx:lvl></cx:strDim>'
        '<cx:numDim type="val"><cx:lvl ptCount="2" formatCode="#,##0"><cx:pt idx="0">1000</cx:pt><cx:pt idx="1">20</cx:pt></cx:lvl></cx:numDim>'
        '</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall">'
        '<cx:tx><cx:txData><cx:v>利益</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series>'
        '</cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>'
    )
    result = convert_frame(tmp_path / "x.xlsx", CHARTEX, f'<cx:chart xmlns:cx="{CHARTEX}" xmlns:r="{REL}" r:id="rIdP1"/>', xml)
    assert section(result, "### グラフ") == (
        "### グラフ（ウォーターフォール）\n\n| 項目 | 利益 |\n| --- | ---: |\n| 開始 | 1,000 |\n| 増加 | 20 |"
    )


@pytest.mark.parametrize("body", ["", "<c:plotArea><c:barChart/></c:plotArea>"])
def test_unreadable_chart_is_reported(tmp_path, body):
    result = convert_chart(tmp_path / "e.xlsx", body)
    assert "> - グラフ 1件（「図 1」 A1）" in result["markdown"]
    assert any("グラフ 1件" in w for w in result["warnings"])


def test_smart_art(tmp_path):
    def point(id, text, kind=""):
        return f'<dgm:pt modelId="{id}"{kind}><dgm:t><a:p><a:r><a:t>{text}</a:t></a:r></a:p></dgm:t></dgm:pt>'
    links = [("d", "1", 1), ("d", "2", 0), ("1", "3", 0)]
    xml = (
        f'<dgm:dataModel xmlns:dgm="{DIAGRAM}" xmlns:a="{MAIN}"><dgm:ptLst>'
        + point("d", "", ' type="doc"') + point("1", "開発部") + point("2", "社長") + point("3", "基盤課")
        + point("9", "表示用", ' type="pres"') + "</dgm:ptLst><dgm:cxnLst>"
        + "".join(f'<dgm:cxn modelId="c{d}" srcId="{s}" destId="{d}" srcOrd="{o}"/>' for s, d, o in links)
        + "</dgm:cxnLst></dgm:dataModel>"
    )
    result = convert_frame(tmp_path / "s.xlsx", DIAGRAM, f'<dgm:relIds xmlns:dgm="{DIAGRAM}" xmlns:r="{REL}" r:dm="rIdP1"/>', xml)
    assert section(result, "### SmartArt") == "### SmartArt: 図 1\n\n- 社長\n- 開発部\n  - 基盤課"
    assert "変換できなかった要素" not in result["markdown"]


class TestComments:
    def _book(self, path, print_area=None):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "x"
        ws["A1"].comment = Comment("田中:\n要確認\n* 至急", "田中")
        ws["C5"].comment = Comment(
            "[スレッド化されたコメント]\n\n使用しているバージョンの Excel で読み取れます。\n\nコメント:\n    確認しました\n返信:\n    了解",
            "tc={00000000-0000}",
        )
        ws.print_area = print_area
        wb.save(path)
        return path

    @pytest.mark.parametrize("csv", [True, False])
    def test_listed_with_author_and_replies(self, tmp_path, csv):
        result = convert_to_markdown(self._book(tmp_path / "c.xlsx"), csv_markdown_enabled=csv)
        assert section(result, "### コメント") == (
            "### コメント\n\n- A1（田中）: 要確認<br>\\* 至急\n- C5: 確認しました<br>返信:<br>了解"
        )

    def test_outside_print_area_is_left_out(self, tmp_path):
        result = convert_to_markdown(self._book(tmp_path / "p.xlsx", "A1:B2"))
        assert "- A1" in result["markdown"] and "C5" not in result["markdown"]

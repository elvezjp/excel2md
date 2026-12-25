# -*- coding: utf-8 -*-
"""設計書風のサンプル docs/examples/test_design.xlsx を作る。

方眼紙、升目を結合した表、図形、吹き出しなど、日本の業務で使われる設計書の書き方を1冊にまとめたもの。
内容は架空のもの。

使い方: uv run python scripts/make_design_sample.py
"""

import datetime
import re
import zipfile
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.utils import get_column_letter

OUTPUT = Path(__file__).resolve().parent.parent / "docs" / "examples" / "test_design.xlsx"

THIN = Side(style="thin")
HEADER = PatternFill("solid", fgColor="D9E1F2")
CREATED = datetime.datetime(2026, 4, 1)

COLUMN_EMU = 25 * 9525  # 方眼紙の列幅 (25 ピクセル)
ROW_EMU = 18 * 12700  # 行の高さ (18 ポイント)

NS = (
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
)
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ----------------------------------------------------------------------
# セル
# ----------------------------------------------------------------------

def grid_paper(ws, columns=36, rows=60):
    for col in range(1, columns + 1):
        ws.column_dimensions[get_column_letter(col)].width = 25 / 7
    for row in range(1, rows + 1):
        ws.row_dimensions[row].height = 18
    ws.sheet_view.showGridLines = False


def box(ws, row, col, width, value=None, height=1, fill=None, bold=False, center=False):
    """升目を結合し、罫線で囲む。"""
    for r in range(row, row + height):
        for c in range(col, col + width):
            ws.cell(r, c).border = Border(
                left=THIN if c == col else None, right=THIN if c == col + width - 1 else None,
                top=THIN if r == row else None, bottom=THIN if r == row + height - 1 else None,
            )
            if fill:
                ws.cell(r, c).fill = fill
    cell = ws.cell(row, col, value)
    cell.font = Font(bold=bold)
    cell.alignment = Alignment(vertical="center", horizontal="center" if center else None, wrap_text=True)
    if width > 1 or height > 1:
        ws.merge_cells(start_row=row, start_column=col, end_row=row + height - 1, end_column=col + width - 1)


def boxed_table(ws, row, col, widths, records):
    for r, record in enumerate(records):
        left = col
        for width, value in zip(widths, record):
            box(ws, row + r, left, width, value, fill=None if r else HEADER, bold=not r, center=not r)
            left += width


def page_header(ws, title):
    for col, width, label, value in ((1, 4, "文書名", "受注管理システム 基本設計書"), (19, 4, "画面・機能", title)):
        box(ws, 1, col, width, label, fill=HEADER, bold=True, center=True)
        box(ws, 1, col + width, 14, value)


def cover(ws):
    grid_paper(ws, rows=40)
    ws.merge_cells("F12:AE14")
    ws["F12"] = "受注管理システム 基本設計書"
    ws["F12"].font = Font(size=24, bold=True)
    ws["F12"].alignment = Alignment(horizontal="center", vertical="center")
    for row, (label, value) in enumerate((("文書番号", "SMP-BD-001"), ("版数", "第1.1版"), ("作成日", CREATED)), start=26):
        box(ws, row, 20, 5, label, fill=HEADER, bold=True, center=True)
        box(ws, row, 25, 8, value)
    ws["Y28"].number_format = "yyyy年m月d日"


def history(ws):
    ws.append(["版数", "改訂日", "改訂内容", "担当"])
    ws.append(["1.0", datetime.date(2026, 4, 1), "新規作成", "設計担当A"])
    ws.append(["1.1", datetime.date(2026, 5, 15), "受注登録画面に「納品希望日」を追加\n処理フローに在庫確認を追加", "設計担当B"])
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if cell.row == 1:
                cell.font, cell.fill = Font(bold=True), HEADER
    for col, width in zip("ABCD", (8, 14, 40, 14)):
        ws.column_dimensions[col].width = width


def screen(ws):
    grid_paper(ws)
    page_header(ws, "受注登録画面")
    ws["A3"] = "1. 概要"
    ws["A3"].font = Font(bold=True)
    ws["B4"] = "営業担当者が、顧客からの注文を登録する画面。"
    ws["B5"] = "登録した内容は、在庫確認の後に出荷担当者へ通知される。"
    ws["A7"] = "2. 画面レイアウト"
    ws["A7"].font = Font(bold=True)
    ws["A25"] = "3. 項目定義"
    ws["A25"].font = Font(bold=True)
    boxed_table(ws, 26, 2, (2, 7, 5, 4, 3, 13), [
        ("No", "項目名", "種類", "桁数", "必須", "説明"),
        (1, "顧客コード", "テキスト", 8, "○", "顧客マスタに存在すること"),
        (2, "商品", "リスト", None, "○", "販売中の商品だけを表示する"),
        (3, "数量", "数値", 5, "○", "1以上。在庫数を超える場合は警告する"),
        (4, "納品希望日", "日付", None, None, "翌営業日以降"),
    ])
    ws["A32"] = "4. 補足"
    ws["A32"].font = Font(bold=True)
    for row, text in enumerate(("・登録ボタンは、必須項目がそろうまで押せない。", "・入力の途中で画面を閉じる場合は、確認を表示する。"), start=33):
        ws.cell(row, 2, text)


def flow(ws):
    grid_paper(ws)
    page_header(ws, "受注登録処理")
    ws["A3"] = "処理の流れ"
    ws["A3"].font = Font(bold=True)


def table_definition(ws):
    grid_paper(ws)
    page_header(ws, "テーブル定義")
    ws["A3"] = "受注（ORDERS）"
    ws["A3"].font = Font(bold=True)
    boxed_table(ws, 4, 1, (2, 8, 8, 6, 4, 8), [
        ("No", "論理名", "物理名", "型", "NULL", "備考"),
        (1, "受注番号", "ORDER_ID", "CHAR(10)", "不可", "主キー"),
        (2, "顧客コード", "CUSTOMER_ID", "CHAR(8)", "不可", "外部キー"),
        (3, "受注金額", "TOTAL_AMOUNT", "NUMBER(12)", "不可", "税抜き"),
        (4, "納品希望日", "DELIVERY_DATE", "DATE", "可", None),
    ])


# ----------------------------------------------------------------------
# 図形
# ----------------------------------------------------------------------

def _anchor(content, x, y, w, h):
    def marker(tag, col, row):
        column_offset, row_offset = round(col % 1 * COLUMN_EMU), round(row % 1 * ROW_EMU)
        return (f"<xdr:{tag}><xdr:col>{int(col)}</xdr:col><xdr:colOff>{column_offset}</xdr:colOff>"
                f"<xdr:row>{int(row)}</xdr:row><xdr:rowOff>{row_offset}</xdr:rowOff></xdr:{tag}>")
    return (f'<xdr:twoCellAnchor>{marker("from", x, y)}{marker("to", x + w, y + h)}{content}'
            "<xdr:clientData/></xdr:twoCellAnchor>")


def _transform(x, y, w, h):
    return (f'<a:xfrm><a:off x="{round(x * COLUMN_EMU)}" y="{round(y * ROW_EMU)}"/>'
            f'<a:ext cx="{round(w * COLUMN_EMU)}" cy="{round(h * ROW_EMU)}"/></a:xfrm>')


def shape(number, text, x, y, w, h, preset="rect", adjust=(), text_box=False, fill="FFFFFF"):
    """左上が列 x・行 y (0から数える) の図形。"""
    guides = "".join(f'<a:gd name="adj{n}" fmla="val {value}"/>' for n, value in enumerate(adjust, 1))
    line = "<a:ln><a:noFill/></a:ln>" if text_box else '<a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:ln>'
    paragraphs = "".join(
        f'<a:p><a:pPr algn="{"l" if text_box else "ctr"}"/><a:r><a:rPr lang="ja-JP" sz="900"><a:solidFill>'
        f'<a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>{escape(part)}</a:t></a:r></a:p>'
        for part in text.split("\n")
    )
    return _anchor(
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{number}" name="図形 {number}"/>'
        f'<xdr:cNvSpPr{" txBox=" + chr(34) + "1" + chr(34) if text_box else ""}/></xdr:nvSpPr>'
        f'<xdr:spPr>{_transform(x, y, w, h)}<a:prstGeom prst="{preset}"><a:avLst>{guides}</a:avLst></a:prstGeom>'
        f'<a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>{line}</xdr:spPr>'
        f'<xdr:txBody><a:bodyPr vertOverflow="clip" wrap="square" lIns="36000" tIns="18000" rIns="36000" bIns="18000" anchor="ctr"/>'
        f"<a:lstStyle/>{paragraphs}</xdr:txBody></xdr:sp>", x, y, w, h)


def line(number, start, end, x, y, w, h):
    """start・end は (図形の番号, 接続点)。接続点は 0:上 1:左 2:下 3:右。"""
    return _anchor(
        f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{number}" name="矢印 {number}"/><xdr:cNvCxnSpPr>'
        f'<a:stCxn id="{start[0]}" idx="{start[1]}"/><a:endCxn id="{end[0]}" idx="{end[1]}"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr>'
        f'<xdr:spPr>{_transform(x, y, w, h)}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>',
        x, y, w, h)


SCREEN_SHAPES = [
    shape(2, "受注登録", 2, 8, 20, 2, fill="D9E1F2"),
    shape(3, "顧客コード", 3, 11, 5, 1), shape(4, "商品", 3, 13, 5, 1),
    shape(5, "数量", 3, 15, 5, 1), shape(6, "納品希望日", 3, 17, 5, 1),
    shape(7, "登録", 16, 20, 5, 2, "roundRect", fill="BDD7EE"),
    # 吹き出しの調整値は、中心から先端までの距離 (幅・高さに対する割合の10万倍)
    shape(8, "入力した顧客コードから、顧客名を右に表示する", 25, 10, 9, 3, "wedgeRectCallout", (-255000, 0), fill="FFF2CC"),
    shape(9, "必須項目がそろうと押せる", 25, 19, 9, 2, "wedgeRoundRectCallout", (-150000, 25000, 16667), fill="FFF2CC"),
]

FLOW_SHAPES = [
    shape(2, "開始", 4, 4, 8, 2, "flowChartTerminator"),
    shape(3, "入力内容を確認する", 4, 8, 8, 2, "flowChartProcess"),
    shape(4, "在庫はあるか", 3, 12, 10, 4, "flowChartDecision"),
    shape(5, "受注を登録する", 4, 19, 8, 2, "flowChartProcess"),
    shape(6, "受注テーブル", 20, 18, 7, 4, "flowChartMagneticDisk"),
    shape(7, "在庫不足を通知する", 20, 13, 8, 2, "flowChartProcess"),
    shape(8, "終了", 4, 24, 8, 2, "flowChartTerminator"),
    line(10, (2, 2), (3, 0), 8, 6, 0, 2), line(11, (3, 2), (4, 0), 8, 10, 0, 2), line(12, (4, 2), (5, 0), 8, 16, 0, 3),
    line(13, (4, 3), (7, 1), 13, 14, 7, 0), line(14, (5, 2), (8, 0), 8, 21, 0, 3),
    shape(15, "はい", 9, 17, 3, 1, text_box=True), shape(16, "いいえ", 15, 13, 3, 1, text_box=True),
    shape(17, "書き込み", 13, 19, 6, 2, "rightArrow", (50000, 50000), fill="DDEBF7"),
    shape(18, "※ 在庫の確認は、登録ボタンを押した時点の在庫数で行う。", 18, 25, 16, 2, text_box=True),
]


def add_drawings(book: bytes, drawings) -> bytes:
    """シート番号ごとの図形を、保存済みのブックへ加える。"""
    result = BytesIO()
    with zipfile.ZipFile(BytesIO(book)) as source, zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as target:
        parts = {name: source.read(name) for name in source.namelist()}
        for number, shapes in drawings.items():
            sheet = f"xl/worksheets/sheet{number}.xml"
            parts[sheet] = parts[sheet].replace(b"</worksheet>", f'<drawing xmlns:r="{REL}" r:id="rId1"/></worksheet>'.encode())
            parts[f"xl/worksheets/_rels/sheet{number}.xml.rels"] = (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="{REL}/drawing" Target="../drawings/drawing{number}.xml"/></Relationships>'
            ).encode()
            parts[f"xl/drawings/drawing{number}.xml"] = (
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr {NS}>{"".join(shapes)}</xdr:wsDr>'
            ).encode()
            parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
                b"</Types>", f'<Override PartName="/xl/drawings/drawing{number}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'.encode())
        # 作り直すたびに差分が出ないよう、日時を固定する
        parts["docProps/core.xml"] = re.sub(rb"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ", b"2026-04-01T00:00:00Z", parts["docProps/core.xml"])
        for name, data in parts.items():
            target.writestr(zipfile.ZipInfo(name, CREATED.timetuple()[:6]), data, zipfile.ZIP_DEFLATED)
    return result.getvalue()


def main():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, build in (("表紙", cover), ("改訂履歴", history), ("画面設計", screen), ("処理フロー", flow), ("テーブル定義", table_definition)):
        ws = wb.create_sheet(title)
        build(ws)
        ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A4
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    buffer = BytesIO()
    wb.save(buffer)
    OUTPUT.write_bytes(add_drawings(buffer.getvalue(), {3: SCREEN_SHAPES, 4: FLOW_SHAPES}))
    print(OUTPUT)


if __name__ == "__main__":
    main()

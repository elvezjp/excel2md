# -*- coding: utf-8 -*-
"""業務でよく使われる Excel のダミーのうち、帳票・勤怠・管理表・設計書・図をまとめたもの。

内容はすべて架空のもの。使い方は make_business_samples.py と同じ。
"""

from datetime import date, time, timedelta

from make_business_samples import fill, grid, merge, put, text, write_samples
from make_design_sample import HEADER, _anchor, _transform, box, boxed_table, grid_paper, line, shape
from openpyxl.styles import Alignment, Font, PatternFill


def number_formats(ws, columns, rows, number_format):
    for column in columns:
        for row in rows:
            ws[f"{column}{row}"].number_format = number_format


# ----------------------------------------------------------------------
# 経理の帳票
# ----------------------------------------------------------------------

def invoice(ws):
    """宛名と発行元が左右に並び、明細の下に空の行と合計欄がある請求書。"""
    for column, width in zip("ABCDEF", (6, 24, 8, 8, 12, 14)):
        ws.column_dimensions[column].width = width
    merge(ws, "A1:F1", "A10:B10", "C10:D10")
    text(ws, "A1", "請　求　書", size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center")
    put(ws, [["株式会社サンプル商事 御中", None, None, None, "請求番号", "INV-0012"],
             [None, None, None, None, "請求日", date(2026, 4, 30)], [None],
             ["下記のとおりご請求申し上げます。", None, None, None, "見本システム株式会社"],
             [None, None, None, None, "〒000-0000 東京都見本区1-2-3"], ["件名", "受注管理システム保守"]], top=3)
    ws["F4"].number_format = 'yyyy"年"m"月"d"日"'
    text(ws, "A10", "ご請求金額", bold=True)
    text(ws, "C10", 132000, bold=True, size=14)
    ws["C10"].number_format = '"¥"#,##0"-"'
    put(ws, [["No", "品名", "数量", "単位", "単価", "金額"], [1, "保守作業", 1, "式", 100000, 100000],
             [2, "追加調査", 2, "時間", 10000, 20000], [None], [None], [None] * 4 + ["小計", 120000],
             [None] * 4 + ["消費税(10%)", 12000], [None] * 4 + ["合計", 132000]], top=12)
    grid(ws, "A12:F16")
    grid(ws, "E17:F19")
    number_formats(ws, "EF", range(13, 20), "#,##0")
    put(ws, [["【お振込先】"], ["見本銀行 本店 普通 0000000"], ["※振込手数料はご負担ください。"]], top=21)


def balance_sheet(ws):
    """左右に分かれ、字下げで内訳を表す貸借対照表。"""
    merge(ws, "A1:D1", "A3:B3", "C3:D3", "C9:D9")
    ws["A1"] = "貸借対照表"
    ws["D2"] = "（単位：百万円）"
    put(ws, [["資産の部", None, "負債の部", None], ["流動資産", 500, "流動負債", 200], ["　現金預金", 300, "　買掛金", 150],
             ["　売掛金", 200, "　未払金", 50], ["固定資産", 300, "固定負債", 100], [None, None, "負債合計", 300],
             [None, None, "純資産の部", None], [None, None, "資本金", 500], ["資産合計", 800, "負債・純資産合計", 800]], top=3)
    grid(ws, "A3:D11")


def sales_by_term(ws):
    """縦横に結合した2段の見出しと、「▲」で表す負の数。"""
    merge(ws, "A1:A2", "B1:C1", "D1:E1", "F1:F2")
    put(ws, [["部門", "2024年度", None, "2025年度", None, "増減率"], [None, "上期", "下期", "上期", "下期", None],
             ["東日本", 120, 130, 140, 150, 0.16], ["西日本", 80, 85, 70, 75, -0.12], ["合計", 200, 215, 210, 225, 0.048]])
    grid(ws, "A1:F5")
    number_formats(ws, "F", range(3, 6), '0.0%;[Red]"▲"0.0%')
    ws["F4"].font = Font(color="FF0000")


# ----------------------------------------------------------------------
# 勤怠と集計
# ----------------------------------------------------------------------

def timesheet(ws):
    """曜日だけを表示する日付、時刻、24時間を超える合計時間。"""
    put(ws, [["勤務表", None, "2026年4月"], ["氏名", "担当A", None, "所属", "開発部"], [None],
             ["日", "曜", "開始", "終了", "休憩", "実働", "備考"]])
    for row in range(5, 11):
        day = date(2026, 4, row - 4)
        ws.cell(row, 1, day).number_format = "d"
        ws.cell(row, 2, day).number_format = "aaa"
        if day.weekday() >= 5:
            fill(ws, f"A{row}:G{row}", "F2DCDB")
            ws.cell(row, 7, "休日")
            continue
        for col, value in enumerate((time(9, 0), time(18, 30), time(1, 0), timedelta(hours=8, minutes=30)), 3):
            ws.cell(row, col, value).number_format = "h:mm" if col < 6 else "[h]:mm"
    merge(ws, "A11:E11")
    ws["A11"] = "合計"
    ws["F11"] = timedelta(hours=34)
    ws["F11"].number_format = "[h]:mm"
    grid(ws, "A4:G11")


def shifts(ws):
    """日付と曜日の2段の見出し。"""
    ws["A1"] = "5月 シフト表"
    merge(ws, "A2:A3")
    put(ws, [["氏名", *range(1, 8)], [None, *"金土日月火水木"], ["担当A", *"早早休遅遅休早"], ["担当B", *"遅遅早休早早休"]], top=2)
    grid(ws, "A2:H5")
    put(ws, [["早：8:00〜17:00", None, "遅：12:00〜21:00", None, "休：休み"]], top=7)


def survey(ws):
    """縦に結合した分類ごとの集計と、自由回答。"""
    ws["A1"], ws["A2"] = "問1 満足度（単一回答）", "n=200"
    merge(ws, "A3:B3", "A4:A5", "A6:A7")
    put(ws, [[None, None, "満足", "やや満足", "不満", "計"], ["性別", "男性", 40, 30, 30, 100], [None, "女性", 50, 30, 20, 100],
             ["年代", "20代", 20, 20, 10, 50], [None, "30代以上", 70, 40, 40, 150]], top=3)
    grid(ws, "A3:F7")
    put(ws, [["自由回答"], ["・画面が見やすい"], ["・検索が遅い（3件）"]], top=9)


# ----------------------------------------------------------------------
# プロジェクトの管理表
# ----------------------------------------------------------------------

def work_breakdown(ws):
    """階層を列で分けた WBS。"""
    put(ws, [["大項目", "中項目", "小項目", "担当", "開始", "終了", "進捗"], ["設計"],
             [None, "基本設計", None, "担当A", date(2026, 4, 1), date(2026, 4, 10), 1],
             [None, None, "画面設計", "担当A", date(2026, 4, 1), date(2026, 4, 5), 1],
             [None, None, "DB設計", "担当B", date(2026, 4, 6), date(2026, 4, 10), 0.5], ["開発"],
             [None, "実装", None, "担当C", date(2026, 4, 11), date(2026, 4, 30), 0]])
    grid(ws, "A1:G7")
    number_formats(ws, "EF", range(2, 8), "m/d")
    number_formats(ws, "G", range(2, 8), "0%")


def questions(ws):
    """改行の入った質問と回答。未回答だけに色が付いている。"""
    put(ws, [["No.", "分類", "質問", "質問日", "回答", "回答日", "状態"],
             [1, "仕様", "受注の取消は当日中だけですか？\n翌日以降はどうしますか？", date(2026, 4, 2),
              "当日中のみです。\n翌日以降は返品として扱います。", date(2026, 4, 3), "完了"],
             [2, "画面", "ボタンの色は？", date(2026, 4, 4), None, None, "未回答"]])
    grid(ws, "A1:G3")
    ws["G3"].fill = PatternFill("solid", fgColor="FFFF00")


def release_steps(ws):
    """見出しのない、罫線もない手順。"""
    put(ws, [["□", "1", "事前確認"], [None, None, "・バックアップを取得する\n・関係者へ連絡する"], ["□", "2", "停止"],
             [None, None, "$ systemctl stop app"], ["□", "3", "反映"], [None, None, "$ cp -r build /opt/app\n$ systemctl start app"]])


# ----------------------------------------------------------------------
# 設計書
# ----------------------------------------------------------------------

def report_layout(ws):
    """方眼紙に描いた帳票のレイアウト。"""
    grid_paper(ws, 40, 20)
    text(ws, "B1", "売上日報", bold=True)
    box(ws, 3, 2, 10, "発行日：YYYY/MM/DD")
    box(ws, 3, 30, 8, "頁：ZZ9")
    boxed_table(ws, 5, 2, (6, 14, 8, 8), [("伝票番号", "得意先名", "数量", "金額"), ("9(8)", "N(20)", "ZZ,ZZ9", "ZZZ,ZZ9")])
    put(ws, [["① 伝票番号の昇順"], ["② 1頁50行"], ["③ 得意先ごとに改頁"]], top=10, left=2)


def api(ws):
    """JSON の例を含む API の仕様。"""
    text(ws, "A1", "受注登録API", bold=True, size=14)
    put(ws, [["メソッド", "POST"], ["URL", "/api/v1/orders"], ["認証", "Bearer"]], top=3)
    grid(ws, "A3:B5")
    text(ws, "A7", "リクエスト例", bold=True)
    code = ["{", '  "customer": "C001",', '  "items": [', '    {"code": "A-1", "qty": 2}', "  ]", "}"]
    put(ws, [[row] for row in code], top=8)
    text(ws, "A15", "エラー", bold=True)
    put(ws, [["コード", "内容"], [400, "入力が正しくない"], [409, "在庫が不足"]], top=16)
    grid(ws, "A16:B18")


def permissions(ws):
    """縦横に結合した見出しの権限表。"""
    merge(ws, "A1:B2", "C1:E1", "A3:A4")
    put(ws, [["機能＼権限", None, "権限"], [None, None, "管理者", "一般", "参照"], ["受注", "登録", "○", "○", "×"],
             [None, "削除", "○", "×", "×"], ["マスタ", "更新", "○", "×", "－"]])
    grid(ws, "A1:E5")
    ws["A7"] = "凡例：○ 可、× 不可、－ 対象外"


def requirements(ws):
    """列の位置で階層を表した文章。"""
    for column, width in zip("ABC", (4, 4, 80)):
        ws.column_dimensions[column].width = width
    for row, (col, value) in enumerate((
        (1, "1. 目的"), (2, "本書は、受注管理システムの要件を示す。"), (1, "2. 範囲"), (2, "(1) 対象業務"), (3, "受注、出荷、請求"),
        (2, "(2) 対象外"), (3, "会計"), (1, "3. 非機能要件"), (2, "3.1 性能"), (3, "・応答は3秒以内とする。"),
        (3, "　（ピーク時は5秒以内）"), (2, "3.2 可用性"), (3, "・稼働率は99.9%とする。"),
    ), 1):
        ws.cell(row, col, value)


# ----------------------------------------------------------------------
# 図
# ----------------------------------------------------------------------

def loose_line(number, x, y, w, h, arrow=True, dashed=False, flip=False):
    """図形につながっていない線。flip なら右から左へ向かう。"""
    transform = _transform(x, y, w, h)
    if flip:
        transform = transform.replace("<a:xfrm", '<a:xfrm flipH="1"', 1)
    return _anchor(
        f'<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="{number}" name="線 {number}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>'
        f'<xdr:spPr>{transform}<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="404040"/></a:solidFill>'
        f'{"<a:prstDash val=" + chr(34) + "dash" + chr(34) + "/>" if dashed else ""}'
        f'{"<a:tailEnd type=" + chr(34) + "triangle" + chr(34) + "/>" if arrow else ""}</a:ln></xdr:spPr></xdr:cxnSp>',
        x, y, w, h)


def label(number, value, x, y, w):
    return shape(number, value, x, y, w, 1, text_box=True)


def diagram(title):
    def build(ws):
        grid_paper(ws, 40, 30)
        text(ws, "A1", title, bold=True)
    return build


def entities(ws):
    """セルで描いた ER 図。図形は線と多重度だけ。"""
    diagram("ER図")(ws)
    for left, names in ((2, ("顧客", "顧客コード", "顧客名")), (20, ("受注", "受注番号", "顧客コード"))):
        for row, name in enumerate(names, 4):
            box(ws, row, left, 9, name, fill=HEADER if row == 4 else None)


def cell_flow(ws):
    """セルを箱に見立て、矢印だけを図形で描いたフロー。"""
    diagram("承認フロー")(ws)
    for row, left, name in ((3, 2, "申請"), (3, 14, "一次承認"), (3, 26, "最終承認"), (9, 14, "差戻し")):
        box(ws, row, left, 7, name, height=2, center=True)


SEQUENCE = [
    shape(2, "利用者", 1, 3, 6, 2), shape(3, "Web画面", 13, 3, 6, 2), shape(4, "受注API", 25, 3, 6, 2),
    *(loose_line(n, x, 5, 0, 16, arrow=False, dashed=True) for n, x in ((5, 4), (6, 16), (7, 28))),
    loose_line(8, 4, 8, 12, 0), label(9, "登録を押す", 6, 7, 6),
    loose_line(10, 16, 11, 12, 0), label(11, "POST /orders", 18, 10, 7),
    loose_line(12, 16, 14, 12, 0, dashed=True, flip=True), label(13, "201 Created", 18, 13, 7),
    loose_line(14, 4, 17, 12, 0, dashed=True, flip=True), label(15, "完了を表示", 6, 16, 6),
]
# 時間軸の上の細い四角に、矢印がつながっている
SEQUENCE_WITH_BARS = [
    shape(2, "ブラウザ", 1, 3, 6, 2), shape(3, "認証サーバー", 15, 3, 6, 2),
    loose_line(4, 4, 5, 0, 14, arrow=False), loose_line(5, 18, 5, 0, 14, arrow=False),
    shape(6, "", 3.7, 7, 0.6, 8), shape(7, "", 17.7, 7, 0.6, 6),
    line(8, (6, 3), (7, 1), 4.3, 8, 13.4, 0), label(9, "ID; パスワード", 8, 7, 6),
    line(10, (7, 1), (6, 3), 4.3, 12, 13.4, 0), label(11, "トークン #1", 8, 11, 6), label(12, "期限は1時間", 24, 8, 8),
]
ENTITY_LINES = [loose_line(2, 10, 5, 9, 0, arrow=False), label(3, "1", 10.5, 4, 1), label(4, "N", 17.5, 4, 1)]
CELL_FLOW_LINES = [
    loose_line(2, 8, 3, 5, 0), loose_line(3, 20, 3, 5, 0), loose_line(4, 16, 4, 0, 4), label(5, "否認", 17, 5.5, 3),
]
JOBS = [
    shape(2, "開始", 2, 3, 6, 2, "flowChartTerminator"), shape(3, "受注集計\nJOB001", 2, 7, 8, 2, "flowChartPredefinedProcess"),
    shape(4, "正常終了？", 2, 11, 8, 3, "flowChartDecision"), shape(5, "集計ファイル", 2, 17, 8, 2, "flowChartMultidocument"),
    shape(6, "エラー通知", 16, 11, 8, 2, "flowChartDocument"), shape(7, "A", 2, 22, 2, 2, "flowChartOffpageConnector"),
    line(8, (2, 2), (3, 0), 5, 5, 1, 2), line(9, (3, 2), (4, 0), 6, 9, 0, 2),
    line(10, (4, 2), (5, 0), 6, 14, 0, 3), label(11, "Yes", 6.5, 15, 3),
    line(12, (4, 3), (6, 1), 10, 12, 6, 0), label(13, "No", 12, 11, 3), line(14, (5, 2), (7, 0), 3, 19, 0, 3),
]


def book(sheets):
    def build(wb):
        for name, fill_sheet in sheets.items():
            fill_sheet(wb.create_sheet(name))
    return build


SAMPLES = {
    "accounting": (book({"請求書": invoice, "貸借対照表": balance_sheet, "売上推移": sales_by_term}), {}),
    "attendance": (book({"勤務表": timesheet, "シフト表": shifts, "アンケート集計": survey}), {}),
    "project_management": (book({"WBS": work_breakdown, "QA表": questions, "リリース手順": release_steps}), {}),
    "design_documents": (
        book({"帳票レイアウト": report_layout, "API仕様": api, "権限表": permissions, "要件": requirements}), {},
    ),
    "diagrams": (
        book({
            "シーケンス図": diagram("受注登録のシーケンス"), "認証シーケンス": diagram("ログインのシーケンス"),
            "ER図": entities, "セルのフロー": cell_flow, "ジョブフロー": diagram("夜間バッチ"),
        }),
        {1: SEQUENCE, 2: SEQUENCE_WITH_BARS, 3: ENTITY_LINES, 4: CELL_FLOW_LINES, 5: JOBS},
    ),
}


if __name__ == "__main__":
    write_samples(SAMPLES)

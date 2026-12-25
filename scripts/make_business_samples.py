# -*- coding: utf-8 -*-
"""業務でよく使われる Excel のダミーを tests/fixtures/business/ に作る。

内容はすべて架空のもの。変換結果 (同じ名前の .md) は tests/test_business_samples.py が比べる。

使い方:
    uv run python scripts/make_business_samples.py            ダミーのブックを作る
    uv run python scripts/make_business_samples.py --expected  変換結果も作り直す (差分を必ず確認すること)
"""

import sys
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import openpyxl
from make_design_sample import HEADER, THIN, add_drawings, box, boxed_table, grid_paper, line, shape
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Border, Font, PatternFill

OUTPUT = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "business"
OPTIONS = {"mermaid_enabled": True}


def put(ws, values, top=1, left=1):
    for r, row in enumerate(values, top):
        for c, value in enumerate(row, left):
            if value is not None:
                ws.cell(r, c, value)


def grid(ws, area):
    """area のセルすべてを罫線で囲む。"""
    for row in ws[area]:
        for cell in row:
            cell.border = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def fill(ws, area, color):
    for row in ws[area]:
        for cell in row:
            cell.fill = PatternFill("solid", fgColor=color)


def merge(ws, *areas):
    for area in areas:
        ws.merge_cells(area)


def text(ws, position, value, **font):
    ws[position] = value
    if font:
        ws[position].font = Font(**font)


# ----------------------------------------------------------------------

def test_specification(wb):
    """2段の見出し、縦に結合した分類、表の下の注記。"""
    ws = wb.create_sheet("単体テスト")
    text(ws, "A1", "単体テスト仕様書", size=16, bold=True)
    put(ws, [["対象機能：受注登録", None, None, None, None, "作成日", date(2026, 5, 1)]], top=2)
    put(ws, [
        ["No", "大項目", "中項目", "確認内容", "予定", None, "結果", None, "備考"],
        [None, None, None, None, "担当", "日付", "担当", "日付", None],
        [1, "画面表示", "初期表示", "各項目が空欄で表示されること\n登録ボタンが押せないこと", "A", date(2026, 5, 2), "A", date(2026, 5, 2)],
        [2, None, None, "商品リストに販売中の商品だけが表示されること", "A", date(2026, 5, 2), "A", date(2026, 5, 3), "※1"],
        [3, None, "エラー表示", "数量に0を入力するとエラーになること", "B", date(2026, 5, 2)],
        [4, "登録", "正常", "登録完了メッセージが表示されること", "B", date(2026, 5, 3)],
    ], top=4)
    grid(ws, "A4:I9")
    fill(ws, "A4:I5", "D9E1F2")
    merge(ws, "A4:A5", "B4:B5", "C4:C5", "D4:D5", "E4:F4", "G4:H4", "I4:I5", "B6:B8", "C6:C7")
    ws["A11"] = "※1 商品マスタの更新後に再確認する。"

    ws = wb.create_sheet("デシジョンテーブル")
    put(ws, [
        [None, "条件／動作", "1", "2", "3", "4"],
        ["条件", "在庫あり", "Y", "Y", "N", "N"], [None, "会員", "Y", "N", "Y", "N"],
        ["動作", "割引を適用", "X", None, "X", None], [None, "入荷待ちにする", None, None, "X", "X"],
    ])
    grid(ws, "A1:F5")
    merge(ws, "A2:A3", "A4:A5")


def estimate(wb):
    """宛名、項目と値の並び、小計のある明細、金額の書式。"""
    ws = wb.create_sheet("見積書")
    merge(ws, "A1:F1")
    text(ws, "A1", "御 見 積 書", size=20, bold=True)
    put(ws, [["サンプル商事株式会社　御中", None, None, None, "見積番号", "Q-0012"], [None] * 4 + ["発行日", date(2026, 4, 1)]], top=3)
    ws["A5"] = "下記のとおり御見積申し上げます。"
    put(ws, [["件名：", "受注管理システム開発"], ["納期：", "2026年9月末"], ["支払条件：", "検収月末締め翌月末払い"]], top=7)
    put(ws, [["御見積金額", 3300000, "（税込）"]], top=11)
    ws["B11"].number_format = '"¥"#,##0"-"'
    put(ws, [
        ["No", "品名", "数量", "単位", "単価", "金額"],
        [1, "基本設計", 1, "式", 1000000, 1000000], [2, "開発・テスト", 4, "人月", 500000, 2000000], [3, "値引き", 1, "式", -100000, -100000],
        [], [None] * 4 + ["小計", 2900000], [None] * 4 + ["消費税（10%）", 290000], [None] * 4 + ["合計", 3190000],
    ], top=13)
    for row in ws["E14:F20"]:
        for cell in row:
            cell.number_format = '#,##0;"▲"#,##0'
    grid(ws, "A13:F17")
    grid(ws, "E18:F20")
    put(ws, [["【備考】"], ["・有効期限は発行日から30日とする。"], ["・機器の費用は含まない。"]], top=22)


def minutes(wb):
    """左に項目名、右に複数行の文章がある表。"""
    ws = wb.create_sheet("議事録")
    put(ws, [
        ["会議名", "第3回 定例会議"], ["日時", datetime(2026, 4, 10, 13, 30)], ["場所", "会議室A"],
        ["出席者", "設計担当A、設計担当B\n営業担当C"], ["議題", "1. 進捗の確認\n2. 課題の確認\n3. 次回の予定"],
        ["決定事項", "・納品希望日を必須にしない。\n・通知はメールで行う。"], ["宿題", "（設計担当A）通知文の案を作る。4/17まで"],
    ])
    ws["B2"].number_format = "yyyy/m/d h:mm"
    ws.column_dimensions["B"].width = 80
    grid(ws, "A1:B7")
    fill(ws, "A1:A7", "D9E1F2")


def schedule(wb):
    """塗りつぶしの帯で期間を表す工程表。"""
    ws = wb.create_sheet("工程表")
    ws["A1"] = "開発スケジュール"
    put(ws, [["工程", "担当", "4月", None, None, None, "5月"], [None, None, *["1週", "2週", "3週", "4週"] * 2],
             ["基本設計", "A"], ["詳細設計", "B"], ["開発", "C"], ["テスト", "A"]], top=3)
    grid(ws, "A3:J8")
    fill(ws, "A3:J4", "D9E1F2")
    merge(ws, "A3:A4", "B3:B4", "C3:F3", "G3:J3")
    for area, color in (("C5:E5", "5B9BD5"), ("E6:G6", "5B9BD5"), ("G7:I7", "5B9BD5"), ("I8:J8", "FFC000")):
        fill(ws, area, color)
    ws["A10"] = "青は実施済み、橙は予定を表す。"


def issues(wb):
    """取り消し線、HYPERLINK 関数、セルのコメント。"""
    ws = wb.create_sheet("課題管理")
    ws["A1"] = "課題一覧"
    put(ws, [
        ["ID", "件名", "内容", "状態", "期限"], ["Q-1", "税率", "10%で計算するか", "完了", date(2026, 4, 8)],
        ["Q-2", "帳票", "A4横でよいか", "取り下げ"], ["Q-3", '=HYPERLINK("https://example.com/q3","関連資料")', None, "未着手", date(2026, 4, 30)],
    ], top=3)
    ws["C5"].font = Font(strike=True)
    ws["C6"] = CellRichText("通知は", TextBlock(InlineFont(strike=True), "電話"), "メールで行う。")
    ws["E6"].comment = Comment("月末までに回答をもらう。", "設計担当A")


def function_specification(wb):
    """方眼紙に書いた機能仕様。段落番号、項目と値、升目の表、SQL。"""
    ws = wb.create_sheet("機能仕様")
    grid_paper(ws, 40, 40)
    text(ws, "A1", "1. 機能概要", bold=True)
    for position, value in (
        ("B2", "1.1 目的"), ("C3", "受注内容を登録し、在庫を引き当てる。長い文章は次の行に"), ("C4", "続けて書かれることがある。"),
        ("B6", "1.2 処理内容"), ("C7", "(1)"), ("E7", "入力チェックを行う。"), ("D8", "①"), ("E8", "必須項目が空の場合はエラーとする。"),
        ("D9", "②"), ("E9", "桁数を超えた場合はエラーとする。"), ("C10", "(2)"), ("E10", "在庫を引き当てる。"),
        ("C12", "対象区分"), ("H12", "："), ("J12", "☑ 新規　□ 変更　□ 取消"), ("C13", "起動方法"), ("H13", "："), ("J13", "画面"),
        ("B20", "（注）メッセージは多言語化しない。"), ("A28", "SELECT * FROM ORDERS"), ("A29", "WHERE ORDER_ID = :id"), ("A30", "ORDER BY ORDER_ID;"),
    ):
        ws[position] = value
    text(ws, "A15", "2. メッセージ一覧", bold=True)
    boxed_table(ws, 16, 2, (5, 20, 8), [
        ("ID", "メッセージ", "種別"), ("E001", "必須項目を入力してください。", "エラー"), ("I001", "登録しました。", "情報")])
    text(ws, "A22", "3. 入出力", bold=True)
    box(ws, 23, 2, 6, "入力", fill=HEADER)
    box(ws, 23, 8, 20, "受注データ")
    box(ws, 24, 2, 6, "出力", fill=HEADER, height=2)
    box(ws, 24, 8, 20, "受注テーブル")
    box(ws, 25, 8, 20, "操作ログ")


def application_form(wb):
    """方眼紙の申請書。押印欄、項目名が左にある升目、和暦の日付。"""
    ws = wb.create_sheet("申請書")
    grid_paper(ws, 36, 30)
    ws.merge_cells("K2:Z3")
    text(ws, "K2", "システム利用申請書", size=16, bold=True)
    for col, label in ((25, "承認"), (29, "確認"), (33, "申請")):
        box(ws, 5, col, 4, label, fill=HEADER, center=True)
        box(ws, 6, col, 4, height=3)
    ws["B8"] = "申請日："
    ws["F8"] = date(2026, 4, 1)
    ws["F8"].number_format = '[$-411]ggge"年"m"月"d"日"'
    for row, height, label, value in (
        (10, 1, "所属", "営業部 第一課"), (11, 1, "氏名", "営業担当C"), (12, 1, "利用区分", "■新規　□変更　□廃止"), (13, 3, "申請理由", "受注の登録を担当するため。"),
    ):
        box(ws, row, 2, 6, label, height=height, fill=HEADER)
        box(ws, row, 8, 29, value, height=height)
    ws["B17"] = "※ 太枠の中を記入してください。"


def order_list(wb):
    """ゼロ埋めのコード、書式の違う数値、非表示の列、左右に並んだ別の表。"""
    ws = wb.create_sheet("受注一覧")
    put(ws, [["受注番号", "顧客", "内部メモ", "数量", "金額", "前年比", "受注日"],
             [12, "サンプル商事", "担当変更あり", 10, 120000, 1.125, date(2026, 4, 1)],
             [13, "見本工業", None, 5, 60500, 0.98, date(2026, 4, 2)], [14, "例示物産", None, 0, -3000, None, date(2026, 4, 2)]])
    for row in range(2, 5):
        for col, number_format in (("A", "00000"), ("E", '#,##0;[Red]"△"#,##0'), ("F", "0.0%"), ("G", "yyyy/mm/dd")):
            ws[f"{col}{row}"].number_format = number_format
    ws.column_dimensions["C"].hidden = True

    ws = wb.create_sheet("コード一覧")
    put(ws, [["区分", "名称"], ["1", "新規"], ["2", "変更"], ["9", "取消"]])
    put(ws, [["状態", "名称"], ["00", "受付"], ["10", "出荷済み"]], left=5)


def sales_report(wb):
    """表とグラフ。"""
    ws = wb.create_sheet("売上報告")
    text(ws, "A1", "四半期の売上", bold=True, size=14)
    put(ws, [["月", "計画", "実績"], ["4月", 100, 110], ["5月", 120, 90], ["6月", 130, 140]], top=3)
    grid(ws, "A3:C6")
    chart = BarChart()
    chart.title = "計画と実績"
    chart.add_data(Reference(ws, min_col=2, max_col=3, min_row=3, max_row=6), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=4, max_row=6))
    ws.add_chart(chart, "A8")
    ws["A25"] = "5月は納品の遅れにより計画を下回った。"


def screen_transition(wb):
    """図形で描いた画面遷移図。"""
    ws = wb.create_sheet("画面遷移")
    grid_paper(ws, 40, 30)
    text(ws, "A1", "画面遷移図", bold=True)
    ws["A22"] = "戻るボタンでの遷移は省略している。"


SCREEN_TRANSITION = [
    shape(2, "ログイン", 2, 3, 6, 2, "roundRect"), shape(3, "メニュー", 14, 3, 6, 2), shape(4, "受注一覧", 14, 10, 6, 2),
    shape(5, "受注登録", 27, 10, 6, 2), shape(6, "登録完了", 27, 16, 6, 2),
    line(10, (2, 3), (3, 1), 8, 4, 6, 0), line(11, (3, 2), (4, 0), 17, 5, 0, 5), line(12, (4, 3), (5, 1), 20, 11, 7, 0),
    line(13, (5, 2), (6, 0), 30, 12, 0, 4),
    shape(20, "認証成功", 9, 3, 4, 1, text_box=True), shape(21, "新規", 22, 10, 3, 1, text_box=True),
    shape(22, "権限のない利用者には、メニューに受注を表示しない。", 22, 5, 14, 2, text_box=True),
]

SAMPLES = {
    "test_specification": (test_specification, {}),
    "estimate": (estimate, {}),
    "minutes": (minutes, {}),
    "schedule": (schedule, {}),
    "issues": (issues, {}),
    "function_specification": (function_specification, {}),
    "application_form": (application_form, {}),
    "order_list": (order_list, {}),
    "sales_report": (sales_report, {}),
    "screen_transition": (screen_transition, {1: SCREEN_TRANSITION}),
}


def main():
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for name, (build, drawings) in SAMPLES.items():
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        build(wb)
        buffer = BytesIO()
        wb.save(buffer)
        path = OUTPUT / f"{name}.xlsx"
        path.write_bytes(add_drawings(buffer.getvalue(), drawings))
        if "--expected" in sys.argv:
            from excel2md import convert_to_markdown
            markdown = convert_to_markdown(path, **OPTIONS)["markdown"]
            path.with_suffix(".md").write_text(markdown, encoding="utf-8", newline="\n")
        print(path)


if __name__ == "__main__":
    main()

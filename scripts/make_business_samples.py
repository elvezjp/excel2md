# -*- coding: utf-8 -*-
"""業務でよく使われる Excel のダミーを tests/fixtures/business/ に作る。

内容はすべて架空のもの。変換結果 (同じ名前の .md) は tests/test_business_samples.py が比べる。

使い方:
    uv run python scripts/make_business_samples.py            ダミーのブックを作る
    uv run python scripts/make_business_samples.py --expected  変換結果も作り直す (差分を必ず確認すること)

make_more_business_samples.py も同じように使う。
"""

import re
import sys
import zipfile
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

import openpyxl
from make_design_sample import CREATED, HEADER, REL, THIN, add_drawings, box, boxed_table, grid_paper, line, shape
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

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


def outline(ws, area):
    """area の外周にだけ罫線を引く。"""
    rows = list(ws[area])
    for r, row in enumerate(rows):
        for c, cell in enumerate(row):
            old = cell.border
            cell.border = Border(
                left=THIN if c == 0 else old.left, right=THIN if c == len(row) - 1 else old.right,
                top=THIN if r == 0 else old.top, bottom=THIN if r == len(rows) - 1 else old.bottom,
            )


def framed_specification(wb):
    """ページ全体を枠で囲んだ方眼紙。文書情報の欄、字下げした番号、表の右の注記。"""
    ws = wb.create_sheet("処理設計")
    grid_paper(ws, 40, 30)
    for row, values in ((1, ("システム名", "受注管理", "作成者", "設計担当A")), (2, ("機能名", "在庫引当", "更新日", date(2026, 4, 1)))):
        for col, width, value, color in zip((1, 9, 21, 27), (8, 12, 6, 14), values, (HEADER, None, HEADER, None)):
            box(ws, row, col, width, value, fill=color)
    outline(ws, "A3:AN26")
    boxed_table(ws, 9, 3, (3, 10, 6, 14), [("No", "項目", "型", "説明"), (1, "受注番号", "文字", "必須"), (2, "倉庫", "文字", "省略時は既定の倉庫")])
    for position, value in (
        ("B4", "■ 処理概要"), ("C5", "受注番号ごとに在庫を確認し、引き当てる。"), ("C6", "引き当てできない場合は、入荷待ちとする。"),
        ("B8", "■ 入力項目"), ("AJ11", "← 要確認"),
        ("B14", "■ 判定条件"), ("C15", "在庫数 ≧ 受注数　…　引当"), ("C16", "在庫数 ＜ 受注数　…　入荷待ち"),
        ("B18", "■ エラー処理"), ("C19", "1) 在庫テーブルを更新できない場合"), ("D20", "a) ロックの場合は3回まで再試行する"),
        ("D21", "b) それ以外は処理を中止する"), ("C22", "2) 通信エラーの場合"), ("D23", "ログを出力して終了する"),
    ):
        ws[position] = value


def budget(wb):
    """3段の見出しと、単位の注記。"""
    ws = wb.create_sheet("予算")
    ws["A1"], ws["F2"] = "2026年度 予算表", "（単位：千円）"
    put(ws, [
        ["部門", "上期", None, None, None, "下期"], [None, "1Q", None, "2Q", None, "3Q"], [None, "計画", "実績", "計画", "実績", "計画"],
        ["営業", 100, 90, 110, None, 120], ["開発", 200, 210, 200, None, 220], ["計", 300, 300, 310, None, 340],
    ], top=3)
    grid(ws, "A3:F8")
    merge(ws, "A3:A5", "B3:E3", "B4:C4", "D4:E4")


def interface_specification(wb):
    """階層を列の位置で表す電文の項目定義と、CRUD図。"""
    ws = wb.create_sheet("電文仕様")
    ws["A1"] = "電文レイアウト（受注）"
    put(ws, [
        ["階層", None, None, "項目ID", "桁数", "備考"], ["ヘッダー"], [None, "共通"], [None, None, "送信日時", "SEND_DT", 14, "YYYYMMDDhhmmss"],
        ["明細", None, None, None, None, "最大100件"], [None, "商品"], [None, None, "商品コード", "ITEM_CD", 8, "前ゼロ"], [None, None, "数量", "QTY", 5],
    ], top=3)
    grid(ws, "A3:F10")
    merge(ws, "A3:C3")

    ws = wb.create_sheet("CRUD図")
    put(ws, [["機能", "テーブル"], [None, "受注", "受注明細", "在庫", "顧客"], ["受注登録", "C", "C", "R/U", "R"], ["受注取消", "U", "D", "U"]])
    grid(ws, "A1:E4")
    merge(ws, "A1:A2", "B1:E1")


def operation_manual(wb):
    """1列に書いた章立ての文書。空白とインデントでの字下げ、コマンド、最後の連絡先の表。"""
    ws = wb.create_sheet("運用手順")
    text(ws, "A1", "運用手順書", size=16, bold=True)
    put(ws, [[value] for value in (
        "第1章 日次作業", "1.1 起動確認", "手順1：管理画面を開く。", "手順2：状態が「稼働中」であることを確認する。", "※異常時は第2章を参照",
        "1.2 バックアップ", "次のコマンドを実行する。", "$ backup.sh --daily /var/data", "第2章 月次作業",
        "・ログの整理", "  ・90日を過ぎたログを削除", "・容量の確認", "・使用率80%で通知", "連絡先",
    )] + [["システム管理者", "内線1234"], ["夜間窓口", "内線5678"]], top=2)
    ws["A14"].alignment = Alignment(indent=1)


SCREEN_TRANSITION = [
    shape(2, "ログイン", 2, 3, 6, 2, "roundRect"), shape(3, "メニュー", 14, 3, 6, 2), shape(4, "受注一覧", 14, 10, 6, 2),
    shape(5, "受注登録", 27, 10, 6, 2), shape(6, "登録完了", 27, 16, 6, 2),
    line(10, (2, 3), (3, 1), 8, 4, 6, 0), line(11, (3, 2), (4, 0), 17, 5, 0, 5), line(12, (4, 3), (5, 1), 20, 11, 7, 0),
    line(13, (5, 2), (6, 0), 30, 12, 0, 4),
    shape(20, "認証成功", 9, 3, 4, 1, text_box=True), shape(21, "新規", 22, 10, 3, 1, text_box=True),
    shape(22, "権限のない利用者には、メニューに受注を表示しない。", 22, 5, 14, 2, text_box=True),
]

def flow_and_colors(wb):
    """担当のレーンと囲みのある業務フロー、離れた2つの図、色と非表示で意味を表した表。"""
    ws = wb.create_sheet("業務フロー")
    grid_paper(ws, 36, 40)
    text(ws, "B1", "出荷の流れ", bold=True)
    for col, name in ((2, "営業"), (14, "倉庫"), (26, "配送")):
        box(ws, 3, col, 12, name, fill=HEADER, center=True)
    text(ws, "B24", "システムの構成", bold=True)

    ws = wb.create_sheet("変更一覧")
    ws["A1"], ws["B1"], ws["D1"] = "番号", "予定", "実績"
    put(ws, [[None, "開始", "終了", "開始", "終了"], [1, "4/1", "4/3", "4/1", "4/3"], [2, "4/4", "4/8", "4/4", "4/10"],
             [3, "4/9", "4/10", "4/11", "4/12"], [4, "4/11", "4/15", None, None], [5, "4/16", "4/18", None, None]], top=2)
    for position in ("B1", "C1", "D1", "E1"):
        ws[position].alignment = Alignment(horizontal="centerContinuous")
    fill(ws, "A4:E4", "FFC7CE")
    ws["C5"].font = Font(color="FF0000")
    ws.row_dimensions[7].hidden = True
    ws["A9"] = "赤字は前回からの変更箇所"
    ws = wb.create_sheet("旧版")
    ws["A1"] = "前の版の予定は破棄した。"
    ws.sheet_state = "hidden"


FLOW_SHAPES = [
    shape(2, "受注確定", 3, 5, 8, 2), shape(3, "在庫引当", 15, 9, 8, 2), shape(4, "梱包", 15, 13, 8, 2),
    shape(5, "配達", 27, 17, 8, 2), line(6, (2, 2), (3, 0), 7, 7, 12, 2), line(7, (3, 2), (4, 0), 19, 11, 0, 2),
    line(8, (4, 2), (5, 0), 19, 15, 12, 2),
    shape(10, "社内ネットワーク", 2, 26, 22, 8), shape(11, "Webサーバー", 3, 28, 8, 2),
    shape(12, "DBサーバー", 15, 28, 8, 2, "can"), shape(13, "利用者", 28, 28, 7, 2, "ellipse"),
    line(14, (11, 3), (12, 1), 11, 29, 4, 0), line(15, (13, 1), (10, 3), 24, 29, 4, 0),
]


def form_control(kind, row, col, label="", dx=5, width=1, **settings):
    """Excel が書くものと同じ形のフォームの部品。row と col は 1 から数える。"""
    values = "".join(f"<x:{name}>{value}</x:{name}>" for name, value in settings.items())
    box = f'<v:textbox><div style="text-align:left"><font face="Yu Gothic UI" size="180">{label}</font></div></v:textbox>'
    return (
        f'<v:shape type="#_x0000_t201" style="position:absolute;z-index:1" filled="f" stroked="f">{box if label else ""}'
        f'<x:ClientData ObjectType="{kind}"><x:SizeWithCells/>'
        f"<x:Anchor>{col - 1}, {dx}, {row - 1}, 2, {col - 1 + width}, 0, {row - 1}, 18</x:Anchor>"
        f"<x:AutoFill>False</x:AutoFill>{values}</x:ClientData></v:shape>"
    )


def add_form_controls(book, sheets):
    """シート番号ごとのフォームの部品を、保存済みのブックへ加える。"""
    result = BytesIO()
    with zipfile.ZipFile(BytesIO(book)) as source, zipfile.ZipFile(result, "w", zipfile.ZIP_DEFLATED) as target:
        parts = {info: source.read(info) for info in source.infolist()}
        for number, controls in sheets.items():
            for info, data in list(parts.items()):
                if info.filename == f"xl/worksheets/sheet{number}.xml":
                    parts[info] = data.replace(b"</worksheet>", f'<legacyDrawing xmlns:r="{REL}" r:id="rId9"/></worksheet>'.encode())
                elif info.filename == "[Content_Types].xml":
                    vml = '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
                    parts[info] = re.sub(rb"(<Types[^>]*>)", rb"\1" + vml.encode(), data)
            for name, text in (
                (f"xl/worksheets/_rels/sheet{number}.xml.rels",
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 f'<Relationship Id="rId9" Type="{REL}/vmlDrawing" Target="../drawings/vmlDrawing{number}.vml"/></Relationships>'),
                (f"xl/drawings/vmlDrawing{number}.vml",
                 '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
                 f'xmlns:x="urn:schemas-microsoft-com:office:excel">{"".join(controls)}</xml>'),
            ):
                parts[zipfile.ZipInfo(name, CREATED.timetuple()[:6])] = text.encode()
        for info, data in parts.items():
            target.writestr(info, data, zipfile.ZIP_DEFLATED)
    return result.getvalue()


def entry_sheet(wb):
    """チェックボックスなどのフォームの部品、入力規則、ヘッダーとフッター。"""
    ws = wb.create_sheet("機器持出申請")
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 40
    text(ws, "A1", "機器持出申請書", size=16, bold=True)
    put(ws, [["申請者", None], ["区分", None], ["持出機器", None], ["返却予定", None], ["備考", "社外で使う場合は理由を書く"]], top=3)
    grid(ws, "A3:B7")
    ws["A9"] = "情報セキュリティの規程を確認しました"
    put(ws, [["点検項目", "結果", "担当"], ["暗号化されている", True, None], ["ウイルス対策が最新", False, None]], top=11)
    grid(ws, "A11:C13")
    for area, kind, first, prompt in (
        ("C12:C13", "list", "=部署一覧", None), ("B3", "textLength", "20", "姓と名の間は空ける"), ("B6", "list", '"当日,翌日,1週間以内"', None),
    ):
        rule = DataValidation(type=kind, formula1=first, operator="lessThanOrEqual", prompt=prompt)
        rule.add(area)
        ws.add_data_validation(rule)
    ws.oddHeader.left.text = "総務部 様式第3号"
    ws.oddHeader.right.text = "社外秘"
    ws.oddFooter.center.text = "&P / &N ページ"
    ws = wb.create_sheet("選択肢")
    put(ws, [["部署"], ["総務部"], ["情報システム部"], ["営業部"]])
    wb.defined_names["部署一覧"] = DefinedName("部署一覧", attr_text="選択肢!$A$2:$A$4")


ENTRY_CONTROLS = [
    form_control("Radio", 4, 2, "持出", Checked=1), form_control("Radio", 4, 2, "返却", dx=100),
    form_control("Checkbox", 5, 2, "ノートPC", Checked=1), form_control("Checkbox", 5, 2, "モニター", dx=100),
    form_control("Checkbox", 5, 2, "その他", dx=180), form_control("Checkbox", 9, 1, Checked=1),
    form_control("Drop", 13, 3, Sel=2, FmlaRange="選択肢!$A$2:$A$4"),
    form_control("Checkbox", 12, 2, "確認済み", Checked=1, FmlaLink="$B$12"),
    form_control("Checkbox", 13, 2, "確認済み", FmlaLink="$B$13"),
]
FORM_CONTROLS = {"entry_sheet": {1: ENTRY_CONTROLS}}

SAMPLES = {
    "entry_sheet": (entry_sheet, {}),
    "flow_and_colors": (flow_and_colors, {1: FLOW_SHAPES}),
    "test_specification": (test_specification, {}),
    "estimate": (estimate, {}),
    "minutes": (minutes, {}),
    "schedule": (schedule, {}),
    "issues": (issues, {}),
    "function_specification": (function_specification, {}),
    "application_form": (application_form, {}),
    "order_list": (order_list, {}),
    "sales_report": (sales_report, {}),
    "framed_specification": (framed_specification, {}),
    "budget": (budget, {}),
    "interface_specification": (interface_specification, {}),
    "operation_manual": (operation_manual, {}),
    "screen_transition": (screen_transition, {1: SCREEN_TRANSITION}),
}


def write_samples(samples):
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for name, (build, drawings) in samples.items():
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        build(wb)
        buffer = BytesIO()
        wb.save(buffer)
        path = OUTPUT / f"{name}.xlsx"
        path.write_bytes(add_form_controls(add_drawings(buffer.getvalue(), drawings), FORM_CONTROLS.get(name, {})))
        if "--expected" in sys.argv:
            from excel2md import convert_to_markdown
            markdown = convert_to_markdown(path, **OPTIONS)["markdown"]
            path.with_suffix(".md").write_text(markdown, encoding="utf-8", newline="\n")
        print(path)


if __name__ == "__main__":
    write_samples(SAMPLES)

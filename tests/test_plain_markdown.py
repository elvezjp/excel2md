# -*- coding: utf-8 -*-
"""標準 Markdown のテスト: シートを見出し・文章・表・箇条書き・画像に分ける。"""

import random
import re
from collections import Counter

import openpyxl
import pytest
from openpyxl.styles import Border, Font, Side
from openpyxl.utils import get_column_letter

from excel2md import convert_to_markdown

from .drawing_helpers import anchor, picture, save_with_drawing

THIN = Side(style="thin")


def render(wb, path, **options):
    """最初のシートの本文だけを返す。"""
    wb.save(path)
    text = convert_to_markdown(path, csv_markdown_enabled=False, **options)["markdown"]
    return re.search(r"^## [^\n]*\n\n(.*?)\n\n---$", text, re.S | re.M).group(1)


@pytest.fixture
def sheet(tmp_path):
    """セルの値を並べたシートを変換する関数。"""
    def convert(cells, setup=None, narrow=False, **options):
        wb = openpyxl.Workbook()
        ws = wb.active
        if isinstance(cells, dict):
            for position, value in cells.items():
                ws[position] = value
        else:
            for row in cells:
                ws.append(row)
        if narrow:
            for col in range(1, 41):
                ws.column_dimensions[get_column_letter(col)].width = 2.6
        if setup:
            setup(ws)
        return render(wb, tmp_path / "book.xlsx", **options)
    return convert


def outline(ws, range_string, merge=False):
    """範囲の外周にだけ罫線を引く。"""
    cells = ws[range_string]
    for r, row in enumerate(cells):
        for c, cell in enumerate(row):
            old = cell.border
            cell.border = Border(
                left=THIN if c == 0 else old.left, right=THIN if c == len(row) - 1 else old.right,
                top=THIN if r == 0 else old.top, bottom=THIN if r == len(cells) - 1 else old.bottom,
            )
    if merge:
        ws.merge_cells(range_string)


class TestNothingIsLost:
    """以前は、見出しの下に続く内容や、2列目以降の値が出力されないことがあった。"""

    def test_table_below_title(self, sheet):
        table = "| a | b |\n| ---: | ---: |\n| 1 | 2 |"
        assert sheet([["一覧"], ["a", "b"], [1, 2]]) == f"### 一覧\n\n{table}"

        def merge(ws):
            ws.merge_cells("A1:B1")
        assert sheet([["一覧"], ["a", "b"], [1, 2]], merge) == f"### 一覧\n\n{table}"

    def test_consecutive_lines(self, sheet):
        assert sheet([["一行目"], ["二行目"], ["三行目"]]) == "一行目  \n二行目  \n三行目"

    def test_urls_are_not_code(self, sheet):
        text = sheet([["https://example.com/if;a", "説明"], ["https://example.com/for;b", "補足"]])
        assert "```" not in text and "説明" in text and "補足" in text

    @pytest.mark.parametrize("seed", range(40))
    def test_random_sheets(self, tmp_path, seed):
        """値・結合・罫線・列幅をランダムに置いても、すべての値が1回ずつ出力される。"""
        rng = random.Random(seed)
        wb = openpyxl.Workbook()
        ws = wb.active
        if rng.random() < 0.5:
            for col in range(1, 13):
                ws.column_dimensions[get_column_letter(col)].width = 2.5
        merged = set()
        for _ in range(rng.randrange(8)):
            r, c = rng.randint(1, 18), rng.randint(1, 10)
            area = {(i, j) for i in range(r, r + rng.randint(1, 3)) for j in range(c, c + rng.randint(1, 3))}
            if len(area) > 1 and not area & merged:
                merged |= area
                ws.merge_cells(start_row=r, start_column=c, end_row=max(area)[0], end_column=max(a[1] for a in area))
        for _ in range(rng.randrange(12)):
            r, c = rng.randint(1, 18), rng.randint(1, 10)
            outline(ws, f"{get_column_letter(c)}{r}:{get_column_letter(c + rng.randint(0, 4))}{r + rng.randint(0, 4)}")
        styles = ["{}", "{}。", "・{}", "1. {}", "■ {}", "return {};", "【{}】", "# {}", "- {}", "① {}", "x\n{}"]
        expected = []
        for r in range(1, 21):
            for c in range(1, 13):
                cell = ws.cell(r, c)
                if rng.random() < rng.choice([0.05, 0.5]) and not isinstance(cell, openpyxl.cell.cell.MergedCell):
                    token = f"v{r}x{c}q"
                    cell.value = rng.choice(styles).format(token)
                    expected.append(token)
                    if rng.random() < 0.1:
                        cell.font = Font(b=True)
        wb.save(tmp_path / "r.xlsx")
        markdown = convert_to_markdown(tmp_path / "r.xlsx", csv_markdown_enabled=False)["markdown"]
        found = Counter(re.findall(r"v\d+x\d+q", markdown))
        assert found == Counter(expected), (found - Counter(expected), Counter(expected) - found)


class TestText:
    def test_headings(self, sheet):
        assert sheet([["第1章 総則"], ["本文。"], [], ["1.2 目的"], ["本文。"], [], ["【注意】"], ["本文。"]]) == (
            "### 第1章 総則\n\n本文。\n\n#### 1.2 目的\n\n本文。\n\n### 【注意】\n\n本文。"
        )

    @pytest.mark.parametrize("font, expected", [
        (Font(b=True), "### 目的\n\n本文です。"), (Font(sz=16), "### 目的\n\n本文です。"), (Font(), "目的  \n本文です。"),
    ])
    def test_heading_by_style(self, sheet, font, expected):
        assert sheet([["目的"], ["本文です。"]], lambda ws: setattr(ws["A1"], "font", font)) == expected

    @pytest.mark.parametrize("text", ["2024年度の計画", "1.5倍にする", "1. これは文なので見出しではない。"])
    def test_not_a_heading(self, sheet, text):
        assert "#" not in sheet([[text]])

    def test_numbered_lines_are_a_list(self, sheet):
        assert sheet([["1. 起動する"], ["2．入力する"], ["3. 終了する"]]) == "1. 起動する\n2. 入力する\n3. 終了する"

    def test_bullets_and_continuation(self, sheet):
        assert sheet({"A1": "手順は次のとおり。", "A2": "・起動", "B3": "・画面を開く", "C4": "補足", "A5": "・終了"}) == (
            "手順は次のとおり。\n\n- 起動\n  - 画面を開く  \n    補足\n- 終了"
        )

    def test_indentation_is_kept_as_nested_list(self, sheet):
        assert sheet({"A1": "販売", "B2": "受注", "C3": "登録", "B4": "出荷", "A5": "購買"}, narrow=True) == (
            "- 販売\n  - 受注\n    - 登録\n  - 出荷\n- 購買"
        )

    def test_marker_in_separate_cell(self, sheet):
        assert sheet({"A1": "1.", "B1": "概要", "B2": "本文。", "B3": "・", "C3": "項目"}, narrow=True) == (
            "### 1. 概要\n\n本文。\n\n- 項目"
        )

    @pytest.mark.parametrize("text, expected", [
        ("# x", "\\# x"), ("> x", "\\> x"), ("---", "\\---"), ("<div>", "\\<div>"), ("&lt;", "\\&lt;"),
        ("user_id", "user_id"), ("_x_", "\\_x\\_"), ("a (b) - c!", "a (b) - c!"),
    ])
    def test_escape(self, sheet, text, expected):
        assert sheet([[text]]) == expected

    def test_code_keeps_indentation_and_characters(self, sheet):
        assert sheet([["次を実行する。"], ["public void run() {"], ["  int a_b = c[0] * 2;"], ["}"]]) == (
            "次を実行する。\n\n```\npublic void run() {\n  int a_b = c[0] * 2;\n}\n```"
        )


class TestTables:
    def test_gap_between_columns(self, sheet):
        """空の列をはさんでも、対応する値は同じ行に出力する。"""
        assert sheet({"A1": "項目", "C1": "値", "A2": "a", "C2": "1"}) == "### Table 1\n\n| 項目 | 値 |\n| --- | ---: |\n| a | 1 |"

    def test_side_by_side(self, sheet):
        text = sheet([["a", "b", None, "c", "d"], ["x", "y", None, "z", "w"]])
        assert text.count("### Table") == 2 and "| x | y |" in text and "| z | w |" in text

    def test_note_after_table(self, sheet):
        assert sheet([["a", "b"], ["x", "y"], ["以上を確認すること。"]]).endswith("| x | y |\n\n以上を確認すること。")

    @pytest.mark.parametrize("merge", [True, False])
    def test_grid_paper(self, sheet, merge):
        """方眼紙の表は、セルを結合していても、罫線だけで描いていても同じ結果になる。"""
        cells = {
            "B2": "2.", "C2": "入力項目", "C3": "No", "E3": "項目名", "K3": "説明",
            "C4": 1, "E4": "受注番号", "K4": "自動で採番する" if not merge else "自動で採番する\n変更はできない",
            "B7": "※ 必須項目は別紙を参照",
        }
        if not merge:
            cells["K5"] = "変更はできない"

        def draw(ws):
            for area in ("C3:D3", "E3:J3", "K3:T3", "C4:D5", "E4:J5", "K4:T5"):
                outline(ws, area, merge)
        assert sheet(cells, draw, narrow=True) == (
            "### 2. 入力項目\n\n| No | 項目名 | 説明 |\n| ---: | --- | --- |\n"
            "| 1 | 受注番号 | 自動で採番する<br>変更はできない |\n\n※ 必須項目は別紙を参照"
        )

    def test_page_frame_is_not_a_table(self, sheet):
        cells = {"A1": "画面名", "F1": "受注登録", "B3": "概要を述べる。", "B4": "詳細を述べる。", "B5": "補足を述べる。"}

        def draw(ws):
            for area in ("A1:E1", "F1:T1", "A2:T9"):
                outline(ws, area)
        assert sheet(cells, draw, narrow=True) == (
            "### Table 1\n\n| 画面名 | 受注登録 |\n| --- | --- |\n\n概要を述べる。  \n詳細を述べる。  \n補足を述べる。"
        )

    def test_grid_paper_without_borders(self, sheet):
        cells = {"B1": "項番", "E1": "処理", "K1": "備考", "B2": 1, "E2": "登録", "B3": 2, "E3": "更新", "K3": "x"}
        assert sheet(cells, narrow=True) == (
            "### Table 1\n\n| 項番 | 処理 | 備考 |\n| ---: | --- | --- |\n| 1 | 登録 |  |\n| 2 | 更新 | x |"
        )

    @pytest.mark.parametrize("policy, row", [("top_left_only", "| 〃 | c |"), ("expand", "| a | c |")])
    def test_merge_policy(self, sheet, policy, row):
        text = sheet([["x", "y"], ["a", "b"], [None, "c"]], lambda ws: ws.merge_cells("A2:A3"), merge_policy=policy)
        assert text.endswith(row)

    def test_truncation_is_reported(self, sheet):
        text = sheet([["a", "b"], ["c", "d"], ["e", "f"]], max_cells_per_table=4)
        assert "| c | d |" in text and "| e |" not in text and "打ち切られました" in text


def test_images_are_placed_where_they_are(tmp_path):
    book = tmp_path / "i.xlsx"
    save_with_drawing(
        book, anchor(picture(1, "rId1"), x=0, y=1), anchor(picture(2, "rId1"), x=3, y=20),
        cells=[("前の文。",), (), ("後の文。",)], images=[b"\x89PNG\r\n\x1a\n"],
    )
    result = convert_to_markdown(book, csv_markdown_enabled=False)
    first, second = result["files"]
    order = [result["markdown"].index(text) for text in ("前の文。", f"]({first})", "後の文。", f"]({second})")]
    assert order == sorted(order)

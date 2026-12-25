# excel2md 仕様書

## 1. 目的・概要

### 1.1 目的

本ツールは、Microsoft Excelファイル（.xlsx / .xlsm）をMarkdown形式に変換するCLIツールである。Excelのテーブル、フローチャート図形、埋め込み画像を解析し、構造化されたMarkdownドキュメントとして出力する。

### 1.2 主要機能

| 機能カテゴリ | 機能概要 |
|-------------|---------|
| テーブル変換 | Excel表をMarkdownテーブルに変換 |
| Mermaid生成 | フローチャート図形・テーブルからMermaidコードを自動生成 |
| 画像抽出 | 埋め込み画像をファイル出力しMarkdownリンクとして参照 |
| CSV Markdown | 検証可能なCSV形式での出力（メタデータ付） |
| ハイパーリンク | 多様な形式（インライン、脚注、テキストのみ等）での出力 |

### 1.3 設計思想

- **堅牢性**: エラー発生時も処理を継続し、部分的な出力を確保
- **柔軟性**: 35以上のオプションによる細かな動作制御
- **モジュール性**: 機能ごとに分離されたモジュール構成

---

## 2. モジュール構成

### 2.1 モジュール一覧

```
excel2md/
├── __init__.py           # パッケージ初期化・バージョン定義
├── __main__.py           # python -m excel2md
├── cli.py                # CLIエントリーポイント・引数解析
├── converter.py          # ライブラリAPI
├── runner.py             # 変換と書き出しのオーケストレーション
├── output.py             # 警告・情報メッセージ
├── cell_utils.py         # セル値取得・テキスト正規化
├── workbook_loader.py    # Excelワークブック読み込み・座標変換
├── table_detection.py    # 結合セル・非表示の行と列・矩形の補助関数
├── layout.py             # シートを文章・表・画像に分ける
├── plain_markdown.py     # 標準Markdownの生成
├── table_formatting.py   # GFMテーブルの生成・ソースコードの判定
├── drawing_shapes.py     # DrawingML（図形・画像等）の解析
├── shapes_text.py        # 図形の文字とつながりの出力
├── attachments.py        # グラフ・SmartArt・コメントの出力
├── sheet_settings.py     # 入力規則とヘッダー・フッターの出力
├── form_controls.py      # チェックボックスなどのフォームの部品
├── unconverted.py        # 未変換要素の報告
├── cell_marks.py         # 取り消し線とHYPERLINK関数
├── number_format.py      # Excel表示形式の反映
├── formulas.py           # 数式の出力
├── mermaid_generator.py  # Mermaidフローチャート生成
├── image_extraction.py   # 画像抽出
├── drawing_index.py      # DrawingML索引（ワークブック単位のZIP/XML解析集約）
└── csv_export.py         # CSV Markdown出力
```

### 2.2 モジュール依存関係

```
cli.py
  └─→ runner.py
        ├─→ workbook_loader.py
        ├─→ layout.py
        │     └─→ table_detection.py
        ├─→ plain_markdown.py
        │     ├─→ mermaid_generator.py
        │     └─→ table_formatting.py
        ├─→ mermaid_generator.py
        │     ├─→ table_formatting.py
        │     └─→ drawing_index.py
        ├─→ shapes_text.py
        │     └─→ drawing_shapes.py
        ├─→ image_extraction.py
        │     └─→ drawing_index.py
        ├─→ drawing_index.py
        └─→ csv_export.py
              └─→ output.py
```

### 2.3 各モジュールの責務

| モジュール | 責務 |
|-----------|------|
| cli.py | コマンドライン引数の解析、標準入出力、メッセージの表示、終了コード |
| converter.py | ライブラリAPI（パス・bytes・ファイルオブジェクトの受け取り、結果の辞書化） |
| runner.py | 変換（convert_workbook。ファイルを作らない）と書き出し（write_conversion）の制御 |
| cell_utils.py | セル値の取得、日付・数値・通貨のフォーマット、制御文字除去 |
| workbook_loader.py | openpyxlによるワークブック読み込み、座標変換（A1形式⇔数値） |
| table_detection.py | 結合セルの対応表、非表示の行と列、矩形の和集合 |
| layout.py | 値と罫線の位置から、シートを文章・表・画像のまとまりに分ける |
| plain_markdown.py | まとまりごとの標準Markdownの生成（見出し、段落、箇条書き、表、リンク、脚注） |
| table_formatting.py | GFMテーブルの生成、ソースコードの判定 |
| mermaid_generator.py | Mermaidコードの生成（図形検出、ヒューリスティック検出対応） |
| shapes_text.py | フローチャートに含めない図形の文章化（文字、吹き出しの指す先、線でのつながり） |
| image_extraction.py | DrawingML解析による画像抽出 |
| drawing_index.py | xlsx ZIPと関係ファイル（workbook.xml / rels）のワークブック単位での一括解析、シート名→drawingパス・画像リレーションの索引提供 |
| csv_export.py | CSV形式Markdown出力、検証用メタデータ生成 |
| output.py | 警告・情報メッセージの `excel2md` ロガーへの出力と、変換ごとの警告の収集 |

---

## 3. 入出力仕様

### 3.1 入力

#### 3.1.1 対応ファイル形式

| 形式 | 拡張子 | 備考 |
|------|--------|------|
| Excel Open XML Workbook | .xlsx | 標準形式 |
| Excel Open XML Macro-Enabled Workbook | .xlsm | マクロ有効ブック（読み込みのみ。VBA は破棄しマクロは実行しない） |

`.xlsm` のサポート範囲は次のとおり:

- セル値・スタイル・図形・印刷範囲・ハイパーリンク・画像など、`.xlsx` と同等の読み込み機能を提供する。
- 読み込みは openpyxl の `load_workbook(..., keep_vba=False)`（既定）で行い、VBA バイナリは破棄される。本ツールはマクロを実行しない。
- 変換結果の Markdown には VBA／マクロ定義は一切含まれない。

#### 3.1.2 主要設定オプション

**印刷領域・範囲制御**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| no_print_area_mode | used_range | 印刷領域未設定時の処理（used_range / entire_sheet_range / skip_sheet） |
| max_sheet_count | 無制限 | 処理対象シート数の上限 |
| max_cells_per_table | 200000 | テーブルあたりの最大セル数 |
| max_cells_per_sheet | 2000000 | シートあたりの最大セル数（0で無制限。§9.5） |
| max_uncompressed_mb | 1024 | 展開後の合計サイズの上限（MB、0で無制限。§9.5） |
| read_only | false | 読み取り専用モード（スタイル情報制限あり） |

**セル値処理**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| value_mode | display | 値取得モード（display / formula / both） |
| merge_policy | top_left_only | 結合セル処理（top_left_only / repeat / expand / warn） |
| strip_whitespace | true | 前後空白の除去 |
| date_format_override | なし | 日付フォーマット強制指定 |
| date_default_format | YYYY-MM-DD | 日付の既定フォーマット（時刻を表示するセルには時刻を補う。§5.1.1） |
| prefer_excel_display | true | 数値・時刻をExcelの表示形式に沿って出力（falseで保存値のまま出力） |

**数値処理**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| numeric_thousand_sep | keep | 千単位区切り（keep / remove） |
| percent_format | keep | パーセント表記（keep / numeric） |
| currency_symbol | keep | 通貨記号（keep / strip） |

**ハイパーリンク**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| hyperlink_mode | footnote | リンク出力形式（inline / inline_plain / footnote / both / text_only） |

**テーブル検出・表示**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| header_detection | first_row | ヘッダー行の決め方（none / first_row / heuristic）。heuristicは先頭行が見出しらしい場合だけヘッダーにする。ヘッダーがないテーブルには空のヘッダー行を置く |
| align_detection | true | 数値列の右寄せ検出 |
| numbers_right_threshold | 0.8 | 右寄せ判定の数値比率閾値 |
| hidden_policy | ignore | 隠れ行・列・シートの処理（ignore / include / exclude）。excludeのみ出力から除外する |

**Mermaid関連**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| mermaid_enabled | false | Mermaid生成の有効化 |
| mermaid_detect_mode | shapes | 検出モード（none / column_headers / heuristic / shapes） |
| mermaid_diagram_type | flowchart | 図の種類（flowchart / sequence / state） |
| mermaid_direction | TD | フロー方向（TD / LR / BT / RL） |
| mermaid_keep_source_table | true | 元テーブルも出力 |

**入出力**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| input | （必須） | 入力ファイル。`-` で標準入力から読み込む |
| input_name | stdin.xlsx | 標準入力から読み込むときに元ファイル名として扱う名前 |
| output | なし | 出力ファイル。`-` で標準出力へ書き出す（§3.2.3） |
| quiet | false | 情報メッセージを表示しない（CLIのみ） |

**CSV Markdown関連**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| csv_markdown_enabled | false | 通常Markdownの代わりにCSV Markdownで出力する |
| csv_output_dir | なし | 出力ディレクトリ（どちらの形式にも適用） |
| csv_include_metadata | true | 検証用メタデータの付加 |
| csv_include_description | true | 説明セクションの付加 |

**画像抽出**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| image_extraction | true | 画像抽出の有効化 |

**その他**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| footnote_scope | book | 脚注番号のスコープ（book / sheet） |
| split_by_sheet | false | シートごとに分割出力 |

### 3.2 出力

#### 3.2.1 CSV Markdown

csv_markdown_enabled=true 時の出力形式。

**構成**
1. 概要セクション
   - ファイル情報
   - CSV生成方法の説明
   - CSV形式の仕様説明
   - 検証メタデータの説明
2. CSVデータセクション（シートごと）
   - シート見出し
   - CSVコードブロック
   - 画像リンク（該当する場合）
3. 検証用メタデータ（オプション）

**CSV形式仕様**
- 区切り文字: カンマ（,）
- 引用符: RFC 4180準拠
- セル内改行: スペースに変換（1行=1レコード）
- エンコーディング: UTF-8
- 空セル: 空文字列

**出力範囲**
- 印刷領域が複数ある場合は外接矩形を1つのCSVとし、どの領域にも属さないセルは空にする
- 印刷領域が未設定の場合、使用範囲に画像の位置を含める。設定済みの場合は画像で範囲を広げない
- グラフシートは、グラフのデータだけを出力する（§7.4）

#### 3.2.2 通常Markdown（既定）

csv_markdown_enabled=false（既定）時の出力形式。

**構成**
1. ドキュメントヘッダー（ファイル名、仕様バージョン、シート情報）
2. シートセクション（シートごとの見出しとテーブル）
3. 脚注セクション（ハイパーリンク等の脚注）

**テーブル表現**
- GFM（GitHub Flavored Markdown）テーブル形式
- ヘッダー行、区切り行、データ行で構成
- 列アラインメント（左寄せ/右寄せ）対応

#### 3.2.3 出力先

`{入力}` は入力ファイル名、`{出力}` は `-o` で指定したファイル名から、それぞれ拡張子を除いたもの。

| 指定 | CSV Markdown | 通常Markdown | 画像 |
|------|--------------|--------------|------|
| なし | `{入力}_csv.md` | `{入力}.md` | `{入力}_images/` |
| なし（シート分割） | `{入力}_{シート}_csv.md` | `{入力}_{シート}.md` | `{入力}_images/` |
| `-o` | 指定したパス | 指定したパス | `{出力}_images/` |
| `-o`（シート分割） | `{出力}_{シート}_csv.md` | `{出力}_{シート}.md` | `{出力}_images/` |
| `-o -` | 標準出力（UTF-8） | 標準出力（UTF-8） | csv_output_dir 指定時のみ書き出す |

- `-o` を省略した場合の出力先は入力ファイルと同じディレクトリ（標準入力の場合はカレントディレクトリ）。csv_output_dirで変更できる
- `-o` はcsv_output_dirより優先する。出力ディレクトリは自動で作成する
- 入力ファイルを上書きする指定はエラーとする。シート分割と `-o -` は併用できない
- 変換できる内容がなければ、どちらの形式でもファイルを作らず、CLIは終了コード2で終了する
- 標準出力で画像を書き出さない場合、画像は未変換要素として報告する（§7.3）
- ライブラリとして使う場合、出力先を指定しなければファイルを一切作らない

---

## 4. 処理フロー

### 4.1 全体処理フロー

```
[入力] Excelファイル + オプション
         ↓
    CLI引数解析
         ↓
    ワークブック読み込み
         ↓
    DrawingML索引構築（画像抽出/shapes Mermaidを使う場合のみ、
    ワークブックにつき1回。以降のシートループで共用）
         ↓
    ┌─────────────────┐
    │ シート単位ループ │
    └────────┬────────┘
             ↓
        保護状態チェック
             ↓
    ┌────────────────────────────┐
    │ 通常Markdown出力時のみ      │→ shapes検出モード時:
    │ （CSV Markdown無効時）      │   DrawingML図形からMermaid生成
    └────────────────────────────┘
             ↓
        印刷領域取得
             ↓
        矩形和集合計算
             ↓
    ┌────────────────────────────────────────────┐
    │ 通常Markdown出力時のみ（CSV Markdown無効時） │
    │  画像抽出（DrawingML索引を参照）             │
    │       ↓                                    │
    │  レイアウト解析（§4.2、矩形ごと）             │
    │       ↓                                    │
    │  まとまりごとにMarkdownを生成（§4.3）         │
    └────────────────────────────────────────────┘
             ↓
    ┌────────────────────────────────────────────┐
    │ CSV Markdown有効時（デフォルト）             │
    │  画像抽出（DrawingML索引を参照）             │
    │       ↓                                    │
    │  CSVデータ収集（結合セルマップ作成を含む）     │
    │       ↓                                    │
    │  shapes検出モード時: Mermaid抽出             │
    └────────────────────────────────────────────┘
             ↓
    脚注処理（footnote_scope設定に基づく・通常Markdown出力時のみ）
         ↓
[出力] CSV Markdown / 通常Markdown
```

CSV Markdown出力が有効な場合（デフォルト）、通常Markdownは最終出力に含まれないため、
通常Markdown用のレイアウト解析・整形・脚注処理は行わない（Issue #26）。

### 4.2 レイアウト解析フロー

通常Markdownでは、シートを文章・表・画像のまとまりに分け、上から順に出力する（layout.py）。
値のあるセルは必ずどれか1つのまとまりに入り、判定を誤っても値は失われない。

1. **罫線のある表**: 2辺以上に罫線があるセルと、外周を線で囲まれた長方形のつながりを1つの表とする
   - 列は縦線の位置で分ける。同じ長方形の中にある値は、同じ升目に `<br>` でまとめる
   - 左右に升目がなく3行以上の値を含む長方形は、表ではなくページの枠とみなす
2. **罫線のない部分**: 空行で分けた後、次のとおり分ける
   - 空の列をはさんで左右に2行2列以上の値があれば、左右を別の表とする（方眼紙を除く）
   - 値が2つ以上ある行の並びを表、値が1つだけの行の並びを文章とする
   - 「1.」「・」のような記号と本文だけの行は、文章の1行とする
   - 表の右3列以内に行ごとに1つずつ書かれた文字は注記とみなし、表の最後の列に加える
3. **画像**: 左上が表の中にある画像はその表の直後に、ほかはその位置に出力する
4. **図形とグラフ**: Mermaid、図形の文章、グラフ、SmartArtを、左上のある行の位置に出力する（§7.4）

**方眼紙**: 範囲内の列幅の中央値が5文字以下で、5列以上あるシートを方眼紙とみなす。空の列では表を分けず、値が複数ある行が1行だけの場合は文章とする。

### 4.3 まとまりの出力形式

**表**: GFMテーブルで出力する。mermaid_enabled=true かつ検出モードの条件に合う表からは、Mermaidフローチャートも出力する。
見出しは、直前にある見出しまたは表題、先頭行が全幅の結合セルであればその値、どちらもなければ `### Table n` とする。

**文章**: 行ごとに次の順で判定する。

| 形式 | 判定条件 |
|------|---------|
| 見出し | 50文字以内で句読点などで終わらず、「第1章」「1. 」「1.1 」「■」「【】」で始まる、太字である、または文字の大きさが本文より2pt以上大きい。同じ列に「1. 」「■」の行が続く場合は箇条書きとする |
| 表題 | 表の直前にある短い行。「（単位：千円）」のような括弧書きは除き、その前の行を表題とする |
| コードブロック | ソースコードらしい行（キーワードと `{}` `;` `//` 等の組み合わせ、SQL）が半分以上の範囲 |
| 箇条書き | 「・」「●」「1.」「①」「(1)」などで始まる行。列の位置、先頭の空白、セルのインデントで入れ子にする。文を含まず字下げだけで階層を表した一覧も同様 |
| 段落 | 上記以外。元の改行を保つ |

見出しの深さは番号の段数に従う（「1.」「第1章」は `###`、「1.1」「第1節」は `####`）。

---

## 5. セル・テーブル処理規則

### 5.1 セル値取得

セル値は以下の手順で取得・正規化される。

1. **値取得**: value_mode設定に基づき、表示値/数式/両方を取得
2. **日付判定**: 日付型の場合、指定フォーマットで文字列化
3. **Unicode正規化**: NFC形式に正規化
4. **制御文字除去**: 不可視制御文字の除去
5. **空白処理**: strip_whitespace=true時、前後空白を除去
6. **数値正規化**: 通貨記号、千単位区切り、パーセントの処理

#### 5.1.1 表示形式の反映

prefer_excel_display=true（既定）時、セルの表示形式を次のとおり反映する。

- **数値**: 桁区切り、小数桁、パーセント、通貨、ゼロ埋め、指数、正負・条件別のセクション、固定文字列を反映する
- **日付**: 表示形式によらず date_default_format で出力する。表示形式が時刻を含む場合は ` HH:MM`（秒を含む場合は ` HH:MM:SS`）を続ける
- **時刻・経過時間**: `HH:MM`（秒を含む場合は `HH:MM:SS`）、`[h]:mm` 等は合計時間で出力する
- **非対応の書式**: 分数など対応していない書式と、値を表示しない書式（`;;;`）では保存値を出力する

#### 5.1.2 数式

| value_mode | 計算結果あり | 計算結果なし |
|------------|--------------|--------------|
| display（既定） | 表示値 | 数式（警告を出す） |
| formula | 数式 | 数式（警告を出す） |
| both | `表示値 (数式)` | 数式（警告を出す） |

- 計算結果は、Excelがファイルを保存するときに書き込む。プログラムが作成し、Excelで一度も保存していないブックにはない
- 数式は `=` で始まる文字列とし、Excelが内部で付ける接頭辞（`_xlfn.` など）は除く
- read_only では数式を取得できないため、常に表示値を出力する

#### 5.1.3 取り消し線

通常Markdownでは、取り消し線のある文字を `~~` で囲む。セルの文字の一部だけに取り消し線がある場合も、その部分だけを囲む。

#### 5.1.4 フォームの部品

シートに置かれたフォームの部品は、重なっているセル（結合セルは左上）の値の前に、左から順に加える。使用範囲の外にあれば、範囲を広げる。

| 部品 | 出力 |
|------|------|
| チェックボックス | `☑ ラベル` / `☐ ラベル` |
| オプションボタン | `◉ ラベル` / `◯ ラベル` |
| コンボボックス、リストボックス | 選択中の値 |
| ラベル、グループボックス、ボタン | 表示されている文字 |

- 部品が状態を書き込むセルと重なっている場合、`TRUE` などの値は出力しない
- 非表示の部品、スピンボタン、スクロールバー、ActiveXの部品は出力しない
- read_only では出力しない

### 5.2 制御文字除去対象

| 範囲 | 説明 |
|------|------|
| U+0000-U+0008 | NULL～バックスペース前 |
| U+000B-U+000C | 垂直タブ、フォームフィード |
| U+000E-U+001F | シフトアウト～ユニットセパレータ |
| U+007F | DELETE |
| U+0080-U+009F | C1制御文字 |
| U+00AD | 軟ハイフン |
| U+200B-U+200D | ゼロ幅文字 |
| U+2060 | ワード結合子 |
| U+2066-U+2069 | 方向性制御文字 |

### 5.3 結合セル処理

| ポリシー | 動作 |
|---------|------|
| top_left_only | 左上セルのみ値を保持、他セルは空 |
| expand | 左上セルの値を全セルに展開 |
| repeat | expandと同等 |
| warn | expandしつつ警告を出力 |

---

## 6. Markdown生成規約

### 6.1 テーブル生成

**ヘッダー処理**
- header_detection=first_row: 先頭行をヘッダーとして扱う
- header_detection=heuristic: 先頭行が見出しらしい場合だけヘッダーとして扱う
- header_detection=none: 空のヘッダー行を置き、全行をデータ行とする

**列アラインメント**
- align_detection=true: 各列の数値比率が閾値（既定80%）以上なら右寄せ
- 右寄せ: 区切り行を `---:` で表現
- 左寄せ: 区切り行を `---` で表現

**複数行の見出し**: 先頭行に、縦に結合した見出しと横に結合した見出しの両方がある場合は、縦の結合が続く行まで（最大3行）を見出しとし、`予定 / 担当` のように1行にまとめる。

**塗りつぶし**: 工程表の帯のように、塗りつぶしだけで内容を表す空の升目には `■` を入れ、表の下に注記する。
- 色が複数ある場合は `■1`、`■2` のように番号を付け、注記に色を示す
- 罫線のある表のうち、塗られた升目と塗られていない空の升目が、同じ行にも同じ列にもある表だけを対象とする。見出し、1行おきの色分け、記入欄の列は対象にならない

### 6.2 エスケープ処理

**エスケープ対象文字**

文の途中でもMarkdownやHTMLとして解釈される文字: `\` `|` `*` `~` `[` `]` `<` `` ` ``、単語の端にある `_`、文字参照の先頭の `&`。
文章では、行頭の `#` `>` `+` `-` `1.` なども対象とする。

**エスケープレベル**

| レベル | 動作 |
|-------|------|
| safe（既定） | 上記の文字にバックスラッシュを付加 |
| minimal | パイプ記号のみエスケープ |
| aggressive | すべての文字をエスケープ（非推奨） |

**改行処理**

セル内の改行（`\r\n`, `\r`, `\n`）は `<br>` タグに変換される。

エスケープは表示テキストに適用し、リンク記法・`<br>`・数値には適用しない。リンク先は、記法を壊す文字（空白、括弧、`|` 等）だけをURLエンコードする。

### 6.3 ハイパーリンク出力形式

| モード | 出力例 | 用途 |
|-------|--------|------|
| inline | `[テキスト](URL)` | 標準的なMarkdownリンク |
| inline_plain | `テキスト (URL)` | 平文でのURL埋め込み |
| footnote | `テキスト[^1]` + 脚注 | 参考文献スタイル |
| both | inline形式 + 脚注 | 両方を出力 |
| text_only | `テキスト` | リンク情報を除去 |

`=HYPERLINK("リンク先","表示名")` のセルも、リンクを設定したセルと同じに扱う。リンク先がセル参照や式の場合は表示名だけを出力する。

### 6.4 脚注スコープ

| スコープ | 動作 |
|---------|------|
| book | ワークブック全体で連番（[^1], [^2], ...） |
| sheet | シートごとに番号をリセット |

---

## 7. Mermaid生成規約

### 7.1 検出モード

#### 7.1.1 shapes検出モード

DrawingMLの図形（Shape）とコネクタ（Connector）を解析してMermaidコードを生成する。

**検出対象**
- xdr:sp（Shape）: フローチャートの処理ボックス
- xdr:cxnSp（Connector）: ノード間の接続線
- グループ（xdr:grpSp）の内側の図形・接続線も、入れ子を含めて対象とする

**接続線の扱い**
- 向きは矢じりに従う（終点側 `-->`、始点側は向きを逆にした `-->`、両側 `<-->`、なし `---`）
- 図形に接続されていない端は、約4mm以内にある図形へ接続する（重なる場合は小さい図形を優先）
- 線から約8mm以内にある20文字以内のテキストボックスは、その線のラベルとする
- 2つの図形の間に置かれたブロック矢印（右矢印、下矢印、左右矢印など）は、両者をつなぐ線とみなし、中の文字をラベルとする

**フローチャートに含める図形**
- 線でつながった図形と、文字のある図形を含める
- 線につながっていないテキストボックスと吹き出しは含めず、文章として出力する（§7.4）
- 接続線が1本もない図は、フローチャート用の図形（flowChart で始まる種類）が半分以上の場合に限り、上下の位置関係から推定した流れを `-.->|inferred|` で出力する。それ以外はすべて文章として出力する

**図形タイプマッピング**

| Excel図形 | Mermaidノード形式 | 意味 |
|----------|------------------|------|
| flowChartDecision, diamond | `{"テキスト"}` | 判断 |
| flowChartTerminator, ellipse | `(["テキスト"])` | 開始/終了 |
| flowChartInputOutput, parallelogram, trapezoid | `[/"テキスト"/]` | 入出力 |
| flowChartPreparation, hexagon | `{{"テキスト"}}` | 準備 |
| flowChartManualOperation | `[\"テキスト"/]` | 手動操作 |
| flowChartPredefinedProcess | `[["テキスト"]]` | 定義済み処理 |
| flowChartMagneticDisk, can | `[("テキスト")]` | データベース |
| flowChartConnector | `(("テキスト"))` | 結合子 |
| その他 | `["テキスト"]` | 処理 |

#### 7.1.2 column_headers検出モード

テーブルのヘッダー行を解析し、フロー定義列（From, To, Label等）を特定する。

**列マッピング既定値**
- from列: "From"
- to列: "To"
- label列: "Label"
- group列: なし
- note列: なし

#### 7.1.3 heuristic検出モード

テーブルのパターンを統計的に分析してフローテーブルを検出する。

**判定条件**
0. コードブロック判定（`is_code_block`）に該当する場合はフローテーブルとみなさない
1. データ行数が最小行数（既定3行）以上
2. 先頭2列に値がある行が最小行数以上
3. 矢印記号（->, →, ⇒）を含む行の比率が閾値（既定30%）以上
4. 1列目と2列目の値の長さの中央値比率が許容範囲（既定0.4〜2.5）内

### 7.2 Mermaid生成規則

**図の種類**
- flowchart: フローチャート
- sequence: シーケンス図
- state: 状態遷移図

**フロー方向**
- TD: 上から下
- LR: 左から右
- BT: 下から上
- RL: 右から左

**ノードID生成**
- auto: テキストから自動生成（サニタイズ処理）
- shape_id: 図形IDを使用
- explicit: 明示的に指定されたIDを使用

**エッジ重複排除**
mermaid_dedupe_edges=true時、同一のFrom-Toペアは1つのエッジにまとめられる。

**サブグラフ**
group列が指定され、mermaid_group_column_behavior="subgraph"の場合、グループごとにサブグラフとして出力される。

### 7.3 未変換要素の報告

シートに次の要素があり、出力に含められなかった場合は、件数・名前・位置を標準エラー出力の警告と、
シートのCSVブロックの後（通常Markdownではシートの冒頭）の引用で知らせる。

- 文字がなく、線でもつながっていない図形
- つながる図形が分からない接続線
- グラフ、SmartArt、その他の描画オブジェクト
- 画像（image_extraction=false の場合、および実体を参照できない場合）

### 7.4 図形の文章・グラフ・SmartArt・コメント

CSV Markdownでは、シートの内容の後に次の順で出力する。
通常Markdownでは、本文の間のそれぞれの位置に、見出しを太字にして出力する。縦に3行より離れた図形は別々に出力し、コメントはシートの最後に置く。

| 対象 | 出力 |
|------|------|
| 図形 | `### 図形` と、`- A1: 文字` の一覧。吹き出しは先端の指すセルや図形を `- A1（C4 への吹き出し）: 文字` のように示す。線でのつながりは `- 開始 → 終了（ラベル）` の形で示す。Mermaidに出力した図形は除く |
| グラフ | `### グラフ: タイトル（種類）`、軸の名前、項目と系列の値の表。値はファイル内の控えを使い、なければ参照先のセルから読む。項目名が異なる系列は表を分ける |
| SmartArt | `### SmartArt: 名前` と、親子関係に沿った入れ子の箇条書き |
| コメント | `### コメント` と、`- A1（作成者）: 本文` の一覧。スレッド形式の返信も含む。印刷領域の外は除く |

内容を読み取れないグラフとSmartArtは、未変換要素として報告する（§7.3）。

### 7.5 入力規則とヘッダー・フッター

シートの最後に、内容がある場合だけ出力する。

- **入力規則**: `- C3:C10: 未着手 / 対応中 / 完了` のように、対象のセルと内容を示す。リストの選択肢が別のセルや名前を参照していれば、その値を読む。選択肢は50件、セル範囲は10件まで挙げる。整数・数値・文字数の条件、数式の条件、入力時の説明も出力する。日付と時刻の条件は出力しない。印刷領域の外は除く
- **ヘッダー・フッター**: `- ヘッダー: 左 / 中央 / 右` の形で示す。書式の指定は除き、ページ番号・日付・ファイル名・シート名だけの部分は出力しない

---

## 8. 画像抽出規約

### 8.1 抽出方式

**優先方式: DrawingML抽出**
1. Excelファイルをzipアーカイブとして開く
2. workbook.xmlからシートIDを取得
3. worksheets/_rels/sheet{ID}.xml.relsからDrawing参照を取得
4. drawings/drawing{N}.xmlから画像参照を抽出
5. mediaディレクトリから画像データを取得

**フォールバック: openpyxl抽出**
DrawingML抽出で画像が取得できない場合、openpyxlのws._imagesを使用する。

### 8.2 出力仕様

**出力ディレクトリ**
```
{output_dir}/{ファイル名}_images/
```

**ファイル名形式**
```
{サニタイズ済シート名}_img_{連番}.{拡張子}
```

**対応画像形式**
- PNG
- JPEG
- GIF
- BMP
- その他（magic bytesによる判定）

### 8.3 Markdownでの参照

画像はMarkdownの画像リンク形式で参照される。

- alt text: セル値がある場合はその値、なければ "Image at {セル参照}"
- パス: 出力ディレクトリからの相対パス

---

## 9. エラーハンドリング

### 9.1 基本方針

**処理継続優先**: エラーが発生しても可能な限り処理を継続し、部分的な出力を確保する。

### 9.2 ログ出力

| レベル | 形式 | 出力先 |
|-------|------|--------|
| 警告 | [WARN] メッセージ | 標準エラー出力 |
| 情報 | [INFO] メッセージ | 標準エラー出力 |

ライブラリとして使う場合は `excel2md` ロガーへ出力し、警告は変換結果の `warnings` にも含める。

### 9.3 例外処理ポリシー

| 例外発生箇所 | 処理 | ポリシー |
|-------------|------|---------|
| Excelファイル読み込み失敗 | 終了コード2で終了 | 即時終了 |
| 出力ファイルの書き込み失敗 | 終了コード2で終了 | 即時終了 |
| 変換できる内容が1つもない | 終了コード2で終了 | 即時終了 |
| シート処理エラー | 警告出力、次シートへ | 継続 |
| CSV抽出エラー | 警告出力、次シートへ | 継続 |
| Mermaid生成エラー | 警告出力、通常テーブルにフォールバック | 継続 |
| 画像抽出エラー | 警告出力、次画像へ | 継続 |
| メタデータ付記エラー | 警告出力、メタデータなしで出力 | 継続 |

### 9.4 代表的な警告メッセージ

| 状況 | メッセージ例 |
|------|-------------|
| 無効なURL | Invalid URL detected at C5: invalid://url |
| 印刷領域超過 | Print area max_row (100) exceeds sheet max_row (50), limiting to 50 |
| 画像抽出失敗 | Failed to extract image from media/image1.png: ... |
| 非対応検出モード | mermaid_detect_mode='column_headers' is not supported for CSV markdown |

### 9.5 資源の上限

悪意のあるファイルや、離れたセルで範囲が巨大になったシートによる資源の枯渇を防ぐ。

| 対象 | 上限 | 超えた場合 |
|------|------|-----------|
| 展開後の合計サイズ | max_uncompressed_mb（既定 1024 MB） | 読み込まずにエラー（WorkbookLimitError） |
| 結合セルの総数 | 500万セル | 読み込まずにエラー |
| DTD（エンティティ定義）を含むXML | 不可 | 読み込まずにエラー |
| 1シートの処理範囲 | max_cells_per_sheet（既定 200万セル） | 値のある範囲へ縮め、なお超える行は打ち切って報告（§7.3） |

出力するCSVの値は書き換えない。`=` `+` `-` `@` で始まる値を含む出力を表計算ソフトへ取り込むと、数式として評価されることがある。

---

## 10. 用語集

### 10.1 Excel関連

| 用語 | 定義 |
|------|------|
| 印刷領域 | ユーザーが定義した印刷対象範囲。未設定の場合はno_print_area_modeに従う |
| 使用範囲 | 値を持つセルの最小バウンディングボックス |
| 結合セル | 複数セルをマージして1つのセルとして扱うExcelの機能 |
| 結合トップレフト | 結合セル範囲の左上セル。値はここにのみ格納される |
| DrawingML | Office Open XMLで図形や画像を表現するためのマークアップ言語 |

### 10.2 レイアウト解析関連

| 用語 | 定義 |
|------|------|
| まとまり | シートを分けた単位。文章・表・画像のいずれか |
| 方眼紙 | 列幅を狭くそろえ、升目を組み合わせて文書や帳票を作ったシート |
| 升目 | 罫線で囲まれた、または結合された1つの枠。表の1セルになる |
| ページの枠 | 本文全体を囲む外枠。表としては扱わない |

### 10.3 Mermaid関連

| 用語 | 定義 |
|------|------|
| ノード | フローチャートの処理ボックス。図形タイプにより表現が異なる |
| エッジ | ノード間の接続を表す矢印 |
| サブグラフ | 複数のノードをグループ化した領域 |

### 10.4 出力形式関連

| 用語 | 定義 |
|------|------|
| CSV Markdown | CSVコードブロックと検証用メタデータを含むMarkdown出力 |
| 通常Markdown | GFMテーブル形式を基本とした標準的なMarkdown出力 |
| 脚注 | ドキュメント末尾にまとめて配置される参照情報 |
| インラインリンク | テキスト中に埋め込まれた形式のハイパーリンク |

---

## 11. テスト仕様

### 11.1 概要

本章は、excel2mdパッケージの単体テスト仕様を定義する。テストはpytestを使用し、openpyxlのモックまたはメモリ内Workbookを活用して、実際のExcelファイルなしでテスト可能とする。

#### 11.1.1 テストファイル構成

| ファイル | 対象 |
|---------|------|
| conftest.py / drawing_helpers.py | 共通のフィクスチャ、図形入りブックの作成 |
| test_attachments.py | グラフ・SmartArt・コメント |
| test_business_samples.py | 業務でよく使われる Excel のダミー（tests/fixtures/business/）の変換結果 |
| test_cell_marks.py | 取り消し線、HYPERLINK関数、塗りつぶし、複数行の見出し |
| test_cell_utils.py | セルの値とエスケープ |
| test_cli.py | コマンドラインとヘルプ |
| test_config.py | 設定 |
| test_converter.py | Pythonからの変換 |
| test_csv_markdown.py | CSV Markdown出力 |
| test_design_sample.py | 設計書風のサンプルを通した確認 |
| test_drawing_index.py | 図形情報の読み取り |
| test_drawing_shapes.py | 図形・接続線の解釈、図形の文章化 |
| test_form_controls.py | フォームの部品、入力規則、ヘッダーとフッター |
| test_formulas.py | 数式 |
| test_hyperlink.py | ハイパーリンク |
| test_image_extraction.py | 画像抽出 |
| test_markdown_output.py | GFMテーブル |
| test_mermaid.py | Mermaid |
| test_number_format.py | 表示形式 |
| test_output_correctness.py | 出力の欠落の回帰確認 |
| test_output_targets.py | 出力先と標準入出力 |
| test_plain_markdown.py | 通常Markdownとレイアウト解析 |
| test_public_api.py | 公開API |
| test_resource_limits.py | 資源の上限 |
| test_runner_regression.py | 変換処理の回帰確認 |
| test_table_detection.py | 印刷領域・結合セル |
| test_xlsm_support.py | .xlsm |

#### 11.1.2 テストの原則

1. **モック優先**: openpyxlのWorkbook/Worksheetオブジェクトをメモリ内で生成
2. **独立性**: 各テストは他のテストに依存しない
3. **再現性**: ファイルシステムや外部リソースに依存しない
4. **網羅性**: 正常系・異常系・境界値を網羅

#### 11.1.3 テスト実行方法

```bash
uv run pytest tests -v                    # 全テスト実行
uv run pytest tests/test_cell_utils.py -v  # 特定ファイルのみ
uv run pytest tests --cov=excel2md --cov-report=html  # カバレッジ付き
uv run --group lint ruff check            # 静的解析
uv run --group lint mypy                  # 型チェック
```

### 11.2 テスト方針

#### 11.2.1 セル処理（test_cell_utils.py）

- **空性判定**: 値なし、空文字、空白のみ、数値0、背景色の有無を組み合わせて検証
- **数値判定**: 整数、負数、桁区切り、通貨記号、パーセント、括弧表記の正常系と、不正形式の異常系を網羅
- **エスケープ**: 各エスケープレベル（safe/minimal/aggressive）での変換結果を検証

#### 11.2.2 レイアウト解析（test_plain_markdown.py）

- **表の分け方**: 罫線、空行・空列、方眼紙、ページの枠を組み合わせて検証
- **文章**: 見出し、箇条書き、段落、コードブロックの判定を検証
- **欠落の防止**: 無作為に作ったシートで、すべての値が出力に残ることを検証

#### 11.2.3 Markdown出力（test_markdown_output.py）

- **テーブル生成**: ヘッダー検出、列アラインメント、空列除去を検証

#### 11.2.4 CSV出力（test_csv_markdown.py）

- **データ抽出**: 結合セル、改行、ハイパーリンクを含むセルの処理を検証
- **オプション**: 各オプション（description、metadata、mermaid）の有効/無効時の出力を検証

#### 11.2.5 ハイパーリンク（test_hyperlink.py）

- **リンク種別**: 外部URL、内部参照、mailto等の各種リンク形式を検証
- **URL検証**: 有効なURL形式と無効な形式（javascript:等）の判定を検証

#### 11.2.6 Mermaid（test_mermaid.py）

- **コード判定**: プログラミング言語のキーワード・記号検出を検証
- **言語検出**: 各言語固有のパターンによる言語判定を検証
- **出力形式判定**: テキスト/ネスト/コード/テーブルの形式判定を検証

### 11.3 動作テスト項目

本節では、自動テストでカバーしにくい項目について、動作確認する試験項目を定義する。

#### 必要なテスト用Excelファイル

以下のExcelファイルを `tests/fixtures/` ディレクトリに準備する。

**test_standard.xlsx** - 標準テスト用（複数シート構成）
- Sheet1「基本テーブル」: 通常のテーブル（ヘッダー行あり、数値・文字列混在）
- Sheet2「結合セル」: 結合セルを含むテーブル
- Sheet3「複数テーブル」: 空行で分割された複数テーブル、印刷領域設定あり
- Sheet4「ハイパーリンク」: 外部URL、内部参照（シート内・他シート）、mailto
- Sheet5「画像」: PNG画像、JPEG画像を複数配置

**test_mermaid.xlsx** - Mermaidテスト用
- Sheet1「図形フロー」: フローチャート図形（矩形、ひし形、楕円、コネクタ）
- Sheet2「テーブルフロー」: From/To/Label列を持つフロー定義テーブル

**test_macro.xlsm** - `.xlsm` サポート確認用（Issue #43）
- Sheet1「基本テーブル」: 商品名・価格・在庫数の通常テーブル
- Sheet2「マクロ」: VBA マクロ（`HelloMacro` / `InsertToday`）入りシート
- 自動テスト `tests/test_xlsm_support.py` で、`.xlsm` の読み込み・変換・
  VBA 破棄・マクロ非実行を回帰確認する。

#### 11.3.1 CLI基本動作確認

```bash
uv run python excel_to_md.py --help
uv run python excel_to_md.py nonexistent.xlsx
```

- [ ] `--help` で全オプションの説明が表示される
- [ ] 存在しないファイル指定時、エラーメッセージと終了コード2で終了する

#### 11.3.2 test_standard.xlsx を使用した確認

**基本変換**
```bash
uv run python excel_to_md.py test_standard.xlsx
```
- [ ] エラーなく `test_standard.md` が生成される
- [ ] 5シート分の見出しと表が出力される

**出力形式オプション**
```bash
uv run python excel_to_md.py test_standard.xlsx --csv-markdown-enabled
uv run python excel_to_md.py test_standard.xlsx --split-by-sheet
uv run python excel_to_md.py test_standard.xlsx --csv-output-dir ./output
```
- [ ] `--csv-markdown-enabled` で `test_standard_csv.md` が生成され、CSVコードブロック、概要、メタデータが含まれる
- [ ] `--split-by-sheet` でシートごとに個別ファイル（5ファイル）が生成される
- [ ] `--csv-output-dir ./output` で指定ディレクトリに出力される

**Sheet1「基本テーブル」の確認**
- [ ] ヘッダー行が正しく認識される
- [ ] 数値列が右寄せで出力される

**Sheet2「結合セル」の確認**
- [ ] 結合セルの値が左上セルに出力される
- [ ] 結合範囲の他セルは空で出力される

**Sheet3「複数テーブル」の確認**
- [ ] 空行を境界として複数テーブルが検出される
- [ ] 印刷領域内のみが変換対象となる

**Sheet4「ハイパーリンク」の確認**
```bash
uv run python excel_to_md.py test_standard.xlsx --hyperlink-mode inline
uv run python excel_to_md.py test_standard.xlsx --hyperlink-mode inline_plain
uv run python excel_to_md.py test_standard.xlsx --hyperlink-mode footnote
```
- [ ] `inline` モードで `[テキスト](URL)` 形式で出力される
- [ ] `inline_plain` モードで `テキスト (URL)` 形式で出力される
- [ ] `footnote` モードで脚注形式 `テキスト[^1]` で出力される
- [ ] 内部リンク（シート参照）が `→シート名!セル` 形式で出力される
- [ ] mailtoリンクが正しく処理される

**Sheet5「画像」の確認**
- [ ] `test_standard_images/` ディレクトリが作成される
- [ ] PNG画像が `Sheet5_img_1.png` として抽出される
- [ ] JPEG画像が `Sheet5_img_2.jpg` として抽出される
- [ ] `![alt](test_standard_images/...)` 形式でリンクが出力される

```bash
uv run python excel_to_md.py test_standard.xlsx --no-image-extraction
```
- [ ] `--no-image-extraction` で画像が抽出されない

#### 11.3.3 test_mermaid.xlsx を使用した確認

**Sheet1「図形フロー」の確認**
```bash
uv run python excel_to_md.py test_mermaid.xlsx --mermaid-enabled --mermaid-detect-mode shapes
uv run python excel_to_md.py test_mermaid.xlsx --mermaid-enabled --mermaid-detect-mode shapes --mermaid-direction LR
```
- [ ] フローチャート図形からMermaidコードが生成される
- [ ] 矩形が `[テキスト]`、ひし形が `{テキスト}`、楕円が `([テキスト])` で出力される
- [ ] コネクタが `-->` で接続される
- [ ] `--mermaid-direction LR` で `flowchart LR` が出力される

**Sheet2「テーブルフロー」の確認**
```bash
uv run python excel_to_md.py test_mermaid.xlsx --mermaid-enabled --mermaid-detect-mode column_headers
uv run python excel_to_md.py test_mermaid.xlsx --mermaid-enabled --mermaid-detect-mode column_headers --no-mermaid-keep-source-table
```
- [ ] From/To/Label列からMermaidコードが生成される
- [ ] `--no-mermaid-keep-source-table` で元テーブルが出力されない

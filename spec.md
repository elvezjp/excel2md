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
├── cli.py                # CLIエントリーポイント・引数解析
├── runner.py             # メイン処理オーケストレーション
├── output.py             # ログ出力ユーティリティ
├── cell_utils.py         # セル値取得・テキスト正規化
├── workbook_source.py    # 変換するブックの渡し方（パス、またはメモリ上の内容）
├── workbook_loader.py    # Excelワークブック読み込み・座標変換
├── table_detection.py    # テーブル検出・矩形分解
├── table_extraction.py   # テーブル抽出・セル値取得
├── table_formatting.py   # テーブル形式判定・Markdown生成
├── mermaid_generator.py  # Mermaidフローチャート生成
├── drawing_shapes.py     # DrawingML図形・線の読み取りとつながりの解決
├── cell_grid.py          # シート上の座標とセルの対応
├── shape_positions.py    # 図形の位置の説明の生成
├── shape_svg.py          # 図形の確認用SVGの生成
├── image_extraction.py   # 画像抽出・ファイル出力
├── drawing_index.py      # DrawingML索引（ワークブック単位のZIP/XML解析集約）
├── csv_export.py         # CSV Markdown出力
├── number_format.py      # Excelの表示形式に従った文字列化
├── strikethrough.py      # 取り消し線の読み取りと注記
├── formula_list.py       # 数式の読み取りと一覧
├── front_matter.py       # 先頭のYAML（出所と照合の結果）
├── original_cells.py     # 原本に保存されている値の直接読み取り（検証用）
└── verify_csv_markdown.py # CSV Markdownと原本の照合
```

### 2.2 モジュール依存関係

```
cli.py
  └─→ runner.py
        ├─→ workbook_loader.py
        ├─→ table_detection.py
        │     └─→ cell_utils.py
        ├─→ table_extraction.py
        │     └─→ cell_utils.py
        ├─→ table_formatting.py
        ├─→ mermaid_generator.py
        │     ├─→ table_formatting.py
        │     ├─→ cell_utils.py
        │     ├─→ drawing_shapes.py
        │     ├─→ shape_positions.py
        │     │     ├─→ cell_grid.py
        │     │     └─→ drawing_shapes.py
        │     └─→ drawing_index.py
        ├─→ shape_svg.py
        │     ├─→ cell_grid.py
        │     ├─→ cell_utils.py
        │     ├─→ drawing_shapes.py
        │     ├─→ shape_positions.py
        │     └─→ drawing_index.py
        ├─→ image_extraction.py
        │     └─→ drawing_index.py
        ├─→ drawing_index.py
        ├─→ strikethrough.py
        │     ├─→ cell_utils.py
        │     ├─→ table_detection.py
        │     └─→ workbook_loader.py
        ├─→ formula_list.py
        │     ├─→ cell_utils.py
        │     ├─→ table_detection.py
        │     └─→ workbook_loader.py
        └─→ csv_export.py
              ├─→ cell_utils.py
              │     └─→ number_format.py
              ├─→ table_detection.py
              ├─→ workbook_loader.py
              ├─→ strikethrough.py
              ├─→ formula_list.py
              ├─→ front_matter.py
              ├─→ verify_csv_markdown.py
              │     ├─→ cell_utils.py
              │     ├─→ workbook_loader.py
              │     ├─→ strikethrough.py
              │     ├─→ formula_list.py
              │     ├─→ front_matter.py
              │     └─→ original_cells.py
              │           ├─→ drawing_index.py
              │           ├─→ drawing_shapes.py
              │           └─→ number_format.py
              └─→ output.py
```

### 2.3 各モジュールの責務

| モジュール | 責務 |
|-----------|------|
| cli.py | コマンドライン引数の解析、オプション辞書の構築 |
| config.py | 変換の設定と既定値（`ConversionConfig`） |
| converter.py | ライブラリとしての変換（`ExcelConverter`、`convert_to_markdown`） |
| exceptions.py | 変換エラーの例外型 |
| runner.py | 処理フロー全体の制御、各モジュールの呼び出し順序管理 |
| cell_utils.py | セル値の取得、日付・数値・通貨のフォーマット、制御文字除去 |
| workbook_source.py | 標準入力から読んだブックの保持、開くたびに独立した読み取り元の提供（ブックを開くすべてのモジュールが使う） |
| workbook_loader.py | openpyxlによるワークブック読み込み、座標変換（A1形式⇔数値） |
| table_detection.py | 非空セルの検出、連結成分解析、テーブル境界の特定 |
| table_extraction.py | テーブルデータの抽出、結合セル処理、ハイパーリンク処理 |
| table_formatting.py | 出力形式（コード/Mermaid/テキスト/ネスト/テーブル）の判定と生成 |
| mermaid_generator.py | Mermaidコードの生成（図形検出、ヒューリスティック検出対応） |
| drawing_shapes.py | グループ内を含む図形と線の読み取り、位置によるつながり先と線の文字の判断 |
| cell_grid.py | 図形の座標とセルの番地の相互変換 |
| shape_positions.py | 図形とセル、図形同士の位置関係の説明の生成 |
| shape_svg.py | 図形とその周りのセルを描いた、人の確認用のSVGの生成とファイル出力 |
| image_extraction.py | DrawingML解析による画像抽出、ファイル出力 |
| drawing_index.py | xlsx ZIPと関係ファイル（workbook.xml / rels）のワークブック単位での一括解析、シート名→drawingパス・画像リレーションの索引提供 |
| csv_export.py | CSV形式Markdown出力 |
| number_format.py | 数値と日時の、Excelの表示形式に従った文字列化 |
| strikethrough.py | 取り消し線のあるセルと文字の読み取り、セルの番地による注記の生成 |
| formula_list.py | 数式のあるセルの読み取り、セルの番地を付けた一覧の生成（`value_mode=both`） |
| front_matter.py | 先頭のYAMLの生成と更新（`csv_front_matter=true`） |
| original_cells.py | ブック内のXMLから、セルの値、結合、リンク、画像と図形の有無を直接読み取り（変換とは別の経路） |
| verify_csv_markdown.py | CSV Markdownと原本の照合、検証用メタデータ生成、`excel2md-verify` コマンド |
| output.py | 警告・情報メッセージの標準エラー出力 |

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
| read_only | false | 読み取り専用モード（スタイル情報制限あり） |

**セル値処理**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| value_mode | display | 値取得モード（display / formula / both）。formulaは、数式のあるセルに、計算結果ではなく数式（`=A1*2` など）を出力する。bothは、計算結果を出力し、数式の一覧をCSVの後に書く |
| merge_policy | top_left_only | 結合セル処理（top_left_only / repeat / expand / warn） |
| strip_whitespace | true | 前後空白の除去 |
| date_format_override | なし | 日付フォーマット強制指定 |
| date_default_format | YYYY-MM-DD | 日付の既定フォーマット |
| excel_number_format | false | 数値と日時を、Excelの表示形式どおりに出力（付録C.8） |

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
| header_detection | first_row | 先頭行をヘッダーとして検出（none / first_row / heuristic） |
| align_detection | numbers_right | 数値列の右寄せ検出（none / numbers_right） |
| numbers_right_threshold | 0.8 | 右寄せ判定の数値比率閾値 |
| hidden_policy | ignore | 隠れ行・列の処理（ignore / include / exclude）。excludeは空のセルとして扱い、ignoreとincludeは表示されている行・列と同じく出力する。read_only=trueでは隠れ行・列を読めないため、excludeは警告を出して無効になる |

**Mermaid関連**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| mermaid_enabled | false | Mermaid生成の有効化 |
| mermaid_detect_mode | shapes | 検出モード（none / column_headers / heuristic / shapes）。CSV Markdownは shapes だけに対応し、column_headers と heuristic では警告を出してMermaidを出力しない |
| mermaid_diagram_type | flowchart | 図の種類（flowchart / sequence / state） |
| mermaid_direction | TD | フロー方向（TD / LR / BT / RL） |
| mermaid_keep_source_table | true | 元テーブルも出力 |
| mermaid_shape_positions | false | 図形の位置の説明を出力（shapesモードのみ） |

**CSV Markdown関連**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| csv_markdown_enabled | true | CSV Markdown形式出力の有効化 |
| csv_output_dir | なし | CSV出力ディレクトリ |
| csv_include_metadata | true | 検証用メタデータの付加 |
| csv_include_description | true | 説明セクションの付加 |
| csv_front_matter | false | 元のファイル、シートの範囲、変換した版と日時、照合の結果を、先頭にYAMLで書く（付録C.11） |

**画像抽出**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| image_extraction | true | 画像抽出の有効化 |

**図形の確認用SVG**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| shape_svg | false | 図形とその周りのセルを描いたSVGを、シートごとに別ファイルで出力 |

**その他**

| オプション | 既定値 | 説明 |
|-----------|--------|------|
| footnote_scope | book | 脚注番号のスコープ（book / sheet） |
| split_by_sheet | false | シートごとに分割出力 |

#### 3.1.3 標準入力と標準出力

コマンドラインだけの機能とする。ライブラリの `convert_to_markdown()` では、`-` をファイル名として扱う。

**入力の `-`**
- 標準入力からブックを読む。ディスクには書かず、メモリに持つ
- `--input-name` は、元のファイル名を指定する。見出し、「元ファイル」、出力ファイルの名前に使う。パスを指定した場合は、ファイル名の部分だけを使う。省略すると `stdin` とする。入力が `-` でない場合は、使用法のエラーにする
- `-o -` も `--csv-output-dir` もない場合は、現在のフォルダーにその名前のブックがあるときと同じ場所に出力する

**`-o -`**
- Markdownを標準出力に書く。CSV Markdownと通常Markdownのどちらも書ける。文字コードはUTF-8、改行はLFとし、出力ファイルのパスは表示しない
- 内容はファイルに書く場合と同じとし、原本との照合も行う。検証用メタデータの「CSVマークダウンファイル」は `（標準出力）` とする
- 画像は標準出力に書けない。`csv_output_dir` を指定すればそこに抽出し、指定しなければ `image_extraction=false` として変換し、そのことを標準エラー出力に書く。画像のあるセルは「出力していない情報」に記載される（値がなく画像だけの行と列は、`--no-image-extraction` と同じく出力範囲に含まれない）
- `--split-by-sheet` との併用と、`--csv-output-dir` のない `--shape-svg` は、使用法のエラーにする
- 書く内容がない場合（対象のシートがない場合など）は、空のまま成功とせず、エラーにする

エラーの終了コードは2とし、標準出力には何も書かない。

### 3.2 出力

#### 3.2.1 CSV Markdown（既定）

csv_markdown_enabled=true（既定）時の出力形式。

**構成**
0. 先頭のYAML（`csv_front_matter=true` のときだけ）
1. 概要セクション
   - ファイル情報（先頭のYAMLがあれば書かない）
   - CSV生成方法の説明
   - CSV形式の仕様説明
   - 検証メタデータの説明
2. CSVデータセクション（シートごと）
   - シート見出し
   - Mermaidコードブロックと図形の位置の説明（`mermaid_enabled=true` で、図形のあるシートだけ）
   - CSVコードブロック（画像リンクは、画像のあるセルの中に書く）
   - 取り消し線の注記（取り消し線のあるシートだけ）
   - 数式の一覧（`value_mode=both` で、数式のあるシートだけ）
   - 変換していないシートの名前（グラフだけのシートがある場合。最後のシートの後に書く。シートごとの分割出力では、各ファイルに書く）
3. 検証用メタデータ（オプション）

**CSV形式仕様**
- 区切り文字: カンマ（,）
- 引用符: RFC 4180準拠。バッククォート3つ以上だけの行は、コードブロックが閉じないように引用符で囲む
- セル内改行: スペースに変換（1行=1レコード）
- エンコーディング: UTF-8
- 空セル: 空文字列

**出力範囲**
- 印刷領域内のみを出力する。複数の印刷領域は、外接矩形として1つのCSVに統合する（領域の間にあるセルも含まれる）
- 列全体（`$A:$C`）の印刷領域は使用範囲の最後の行まで、行全体（`$1:$5`）は最後の列までとする。数式の印刷領域は読めないため、警告を出し、未設定の場合と同じ範囲を出力する
- `hidden_policy=exclude` では、非表示の行と列のセルの値を空にする。行と列は残し、セルの番地がずれないようにする。結合セルの値は、範囲の一部が見えていれば出力する。画像のリンクは出力する
- 印刷領域が未設定で `no_print_area_mode=used_range` の場合は、値のあるセルと画像のあるセルを含む範囲を出力する

**取り消し線**
- CSVの値は原本のまま変えず、取り消し線のあるセルの番地をCSVコードブロックの後に書く。文字の一部だけの場合は、その文字も書く。取り消し線のないシートには書かない
  - 例: `- **取り消し線**: B5:D5、C8の「旧項目」`
- 規則は付録C.9を参照

**値と数式の両方**（value_mode=both）
- CSVの値は計算結果とし、数式はCSVコードブロックの後に、1行に1つずつセルの番地を付けて書く。CSVは `value_mode=display` と同じになる
- セルの中に `4 (=A1*2)` のように並べると、原本にない値になり、CSVとして読む道具も値を取り出せない。数式だけのCSVを加えると、1シートに1つのCSVという形が崩れる。そのため、CSVの外にセルの番地で書く
- 規則は付録C.10を参照

**先頭のYAML**（csv_front_matter=true）
- 変換結果だけを受け取ったAIや道具が、いまの原本から変換されたものか、照合に成功したか、変換していないシートがあるかを、本文を解釈せずに確かめられるようにする
- 書くのは、excel2mdが確かめた事実だけとする。文書の種類、要約、人が確認したという印は書かない
- 規則は付録C.11を参照

**検証用メタデータ**
- 書き出したファイルを読み直し、CSVの全セルを原本のExcelに保存されている値と照合する。原本の値は、変換とは別の経路で読む
- ステータスは、設定に従って変換した値と一致すれば `OK`、違うセルや出力されていないシートがあれば `FAILED` とし、セルの番地と両方の値を書く
- 設定や仕様によって出力していない情報（日時の時刻、図形、グラフ、コメントなど）は、ステータスを変えずに「出力していない情報」として書く
- 規則は付録C.7を参照

**シートごとの出力**（split_by_sheet=true。通常Markdownも同じ）
- ファイル名は `<Excelファイル名>_<シート名>_csv.md`（通常Markdownは `<出力ファイル名>_<シート名>.md`）。`-o` を指定した場合は、CSV Markdownでも、`<Excelファイル名>` の代わりにその名前（拡張子を除く）を使う
- シート名の、文字、数字、空白、`-`、`_` 以外は `_` に置き換える。ほかのシートと同じ名前になる場合は `_2` から番号を付ける

#### 3.2.2 通常Markdown

csv_markdown_enabled=false 時の出力形式。

**構成**
1. ドキュメントヘッダー（ファイル名、仕様バージョン、シート情報）
2. シートセクション（シートごとの見出しとテーブル）
3. 脚注セクション（ハイパーリンク等の脚注）

**テーブル表現**
- GFM（GitHub Flavored Markdown）テーブル形式
- ヘッダー行、区切り行、データ行で構成
- 列アラインメント（左寄せ/右寄せ）対応

#### 3.2.3 図形の確認用SVG

shape_svg=true 時に、Markdownとは別に `<Excelファイル名>_shapes/<シート名>.svg` を出力する。人が原本と見比べて、図形の変換を確認するためのもの。規則は付録C.6を参照。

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
    DrawingML索引構築（画像抽出/shapes Mermaid/図形の確認用SVGを使う場合のみ、
    ワークブックにつき1回。以降のシートループで共用）
         ↓
    ┌─────────────────┐
    │ シート単位ループ │
    └────────┬────────┘
             ↓
        保護状態チェック
             ↓
        画像抽出（CSV Markdown有効時のみ。画像のあるセルを
        使用範囲に含めるため、印刷領域より先に行う）
             ↓
        印刷領域取得（CSV Markdown有効時は外接矩形に統合）
             ↓
    ┌────────────────────────────┐
    │ 通常Markdown出力時のみ      │→ shapes検出モード時:
    │ （CSV Markdown無効時）      │   DrawingML図形からMermaid生成
    └────────────────────────────┘
             ↓
        図形の確認用SVGの出力（shape_svg有効時のみ）
             ↓
    ┌────────────────────────────────────────────┐
    │ 通常Markdown出力時のみ（CSV Markdown無効時） │
    │                                            │
    │       矩形和集合計算                        │
    │            ↓                               │
    │  ┌───────────────────────┐                 │
    │  │ 矩形・テーブル単位ループ │                │
    │  └─────────┬─────────────┘                 │
    │            ↓                               │
    │       結合セルマップ作成                     │
    │            ↓                               │
    │       テーブル分割検出                       │
    │       （結合セルマップを再利用）              │
    │            ↓                               │
    │  ┌─────────────────────┐                   │
    │  │ 各テーブル単位ループ  │                   │
    │  └────────┬────────────┘                   │
    │           ↓                                │
    │      テーブルタイトル検出                     │
    │           ↓                                │
    │      テーブル抽出                            │
    │      ・セル値取得・正規化                     │
    │      ・ハイパーリンク処理                     │
    │      ・Markdownエスケープ                    │
    │      ・脚注生成                              │
    │           ↓                                │
    │      テーブル形式判定・出力                   │
    │      ① コード形式判定                        │
    │      ② Mermaidフロー判定                     │
    │      ③ 単一行テキスト判定                     │
    │      ④ ネスト形式判定                        │
    │      ⑤ 通常テーブル形式                      │
    └────────────────────────────────────────────┘
             ↓
    ┌────────────────────────────────────────────┐
    │ CSV Markdown有効時（デフォルト）             │
    │  CSVデータ収集（結合セルマップ作成を含む）     │
    │       ↓                                    │
    │  shapes検出モード時: Mermaid抽出             │
    │  （通常Markdown用の抽出結果があれば再利用）    │
    └────────────────────────────────────────────┘
             ↓
    脚注処理（footnote_scope設定に基づく・通常Markdown出力時のみ）
         ↓
[出力] CSV Markdown / 通常Markdown
```

CSV Markdown出力が有効な場合（デフォルト）、通常Markdownは最終出力に含まれないため、
通常Markdown用のテーブル検出・抽出・整形・脚注処理はスキップされる（Issue #26）。
出力内容はスキップ導入前と同一である。

### 4.2 テーブル検出フロー

```
印刷領域/使用範囲
       ↓
  非空グリッド構築
  ・セル値の空性判定
  ・背景色の判定
  ・結合セルの考慮
       ↓
  連結成分検出（BFS）
  ・空行/空列をテーブル境界として認識
       ↓
  矩形分解（Histogram Algorithm）
  ・最大矩形の反復抽出
       ↓
  テーブルリスト生成
  ・各テーブルの矩形リスト
  ・バウンディングボックス
  ・セル座標集合
```

### 4.3 テーブル形式判定フロー

抽出されたテーブルは、以下の優先順位で形式が判定される。

| 優先度 | 形式 | 判定条件 |
|-------|------|---------|
| 1 | コード形式 | コードキーワード（public, class, def等）、コードシンボル（{}, ;, //等）の検出 |
| 2 | Mermaid形式 | mermaid_enabled=true かつ検出モードの条件に合致 |
| 3 | 単一行テキスト | 先頭行に1つの値のみ、枠線なし、他セルすべて空 |
| 4 | ネスト形式 | 各行の最初の非空セルにインデントがある |
| 5 | 通常テーブル | 上記いずれにも該当しない場合 |

---

## 5. セル・テーブル処理規則

### 5.1 セル値取得

セル値は以下の手順で取得・正規化される。

1. **値取得**: value_mode設定に基づき、表示値または数式を取得。both では表示値を取得し、数式は別に一覧にする（付録C.10）
2. **日付判定**: 日付型の場合、指定フォーマットで文字列化。数値のセルも、日本語環境のExcelが番号だけで指定する日付の形式や、曜日、和暦の年だけの形式なら日付とする（付録C.8）。excel_number_format=true の場合は、数値と日時をExcelの表示形式で文字列化（付録C.8）
3. **Unicode正規化**: NFC形式に正規化
4. **制御文字除去**: 不可視制御文字の除去
5. **空白処理**: strip_whitespace=true時、前後空白を除去
6. **数値正規化**: 通貨記号、千単位区切り、パーセントの処理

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

### 5.4 セル空性の判定

セルが「空」と判定される条件：
- セル値が空文字列または空白のみ
- かつ、背景色が無色または白色

白色と見なされるフィル：
- RGB: #FFFFFF
- インデックスカラー: 64（白色インデックス）
- 読み取り専用モード時: フィル情報不可のため無色と仮定

---

## 6. Markdown生成規約

### 6.1 テーブル生成

**ヘッダー処理**
- header_detection=true: 先頭行をヘッダーとして扱う
- header_detection=false: ヘッダーなし（全行がデータ行）

**列アラインメント**
- align_detection=true: 各列の数値比率が閾値（既定80%）以上なら右寄せ
- 右寄せ: 区切り行を `---:` で表現
- 左寄せ: 区切り行を `---` で表現

### 6.2 エスケープ処理

**エスケープ対象文字**

Markdownの予約文字: `\` `|` `*` `_` `~` `#` `>` `[` `]` `(` `)` `{` `}` `+` `-` `.` `!` `` ` ``

**エスケープレベル**

| レベル | 動作 |
|-------|------|
| safe（既定） | 上記予約文字にバックスラッシュを付加 |
| minimal | パイプ記号のみエスケープ |
| aggressive | すべての文字をエスケープ（非推奨） |

**改行処理**

セル内の改行（`\r\n`, `\r`, `\n`）は `<br>` タグに変換される。

### 6.3 ハイパーリンク出力形式

| モード | 出力例 | 用途 |
|-------|--------|------|
| inline | `[テキスト](URL)` | 標準的なMarkdownリンク |
| inline_plain | `テキスト (URL)` | 平文でのURL埋め込み |
| footnote | `テキスト[^1]` + 脚注 | 参考文献スタイル |
| both | inline形式 + 脚注 | 両方を出力 |
| text_only | `テキスト` | リンク情報を除去 |

エスケープするのは表示する文字だけで、リンクの記法とリンク先はそのまま書く（リンク先の `|` は `\|` とする）。`https://example.com/p#sec2` のように、リンク先に `#` より後ろがあれば、それも書く。

CSV Markdownは脚注に対応しないため、`footnote`（既定）と `both` では `inline_plain` と同じ出力になる。ブック内のリンクは `テキスト (→Sheet1!A1)` と書く。空のセルにリンクがある場合は、リンク先だけを `(リンク先)` と書く。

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
- xdr:grpSp（Group）: グループ内の図形と線も、入れ子を含めてすべて対象とする

**線の出力**

| Excelの線 | Mermaidの出力 |
|----------|---------------|
| 終点に矢印 | `A --> B` |
| 始点に矢印 | `B --> A` |
| 両端に矢印 | `A <--> B` |
| 矢印なし | `A --- B` |
| 接続が設定されておらず、位置からつながり先を判断した線 | `A -->\|"推定"\| B` |
| そばに文字がある線 | `A -->\|"文字"\| B`（つながりも位置から判断した場合は `文字（推定）`） |

図形同士が近いだけでは線を作らない。つながり先や線の文字を1つに決められない場合は、推測せずMermaidのコメント（`%%`）で知らせる。判断の規則は付録C.4を参照。

**図形タイプマッピング**

| Excel図形 | Mermaidノード形式 | 意味 |
|----------|------------------|------|
| flowChartDecision, diamond | `{"テキスト"}` | 判断 |
| flowChartTerminator, ellipse, roundRect | `(["テキスト"])` | 開始/終了 |
| flowChartInputOutput, trapezoid | `[("テキスト")]` | 入出力 |
| flowChartPreparation, hexagon | `{{"テキスト"}}` | 準備 |
| flowChartManualOperation | `[("テキスト")]` | 手動操作 |
| flowChartDocument | `[("テキスト")]` | 文書 |
| その他 | `["テキスト"]` | 処理 |

**図形の位置の説明**

`mermaid_shape_positions=true` の場合、Mermaidコードブロックの直後に、図形ごとの説明を箇条書きで出力する。画面項目の図の×印、赤枠、吹き出しなど、Mermaidでは表せない位置関係を補うためのもの。

```
図形の位置（先頭はMermaidのノードID）:

- `Web`「Webサーバー」: 四角、C6:I8
- `_9`（文字なし）: ×印、塗り 赤(#FF0000)、E7:G9。同じ行のセル: C8「旧区分」
- `_10`「見積確定後は変更不可」: 吹き出し、S12:AA14。吹き出しの先: N13、`_8`（文字なし）
```

セルの番地とセルの文字をそのまま書き、意味の解釈はしない。規則は付録C.4.6を参照。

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
ほかのシートと同じ名前になる場合は、シート名に `_2` から番号を付ける。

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
- 位置: 画像の左上があるセル。同じセルに複数の画像がある場合（グループ化した画像を含む）は、リンクを半角スペースで区切ってすべて書く
- 印刷領域が設定されている場合、領域外の画像のリンクは出力しない

---

## 9. エラーハンドリング

### 9.1 基本方針

**処理継続優先**: エラーが発生しても可能な限り処理を継続し、部分的な出力を確保する。

### 9.2 ログ出力

| レベル | 形式 | 出力先 |
|-------|------|--------|
| 警告 | [WARN] メッセージ | 標準エラー出力 |
| 情報 | [INFO] メッセージ | 標準エラー出力 |

### 9.3 例外処理ポリシー

| 例外発生箇所 | 処理 | ポリシー |
|-------------|------|---------|
| Excelファイル読み込み失敗 | 終了コード2で終了 | 即時終了 |
| 標準出力に書く内容がない | 終了コード2で終了 | 即時終了 |
| シート処理エラー | 警告出力、次シートへ | 継続 |
| グラフだけのシート | 警告出力、変換しなかったことを出力に記載し、次シートへ | 継続 |
| CSV抽出エラー | 警告出力、次シートへ | 継続 |
| Mermaid生成エラー | 警告出力、通常テーブルにフォールバック | 継続 |
| 画像抽出エラー | 警告出力、次画像へ | 継続 |
| 図形の位置の説明のエラー | 警告出力、説明なしでMermaidを出力 | 継続 |
| 図形の確認用SVGのエラー | 警告出力、そのシートのSVGを省略 | 継続 |
| 原本との照合で不一致 | 警告出力、検証用メタデータに `FAILED` と内容を記載 | 継続 |
| メタデータ付記エラー | 警告出力、メタデータなしで出力 | 継続 |

### 9.4 代表的な警告メッセージ

| 状況 | メッセージ例 |
|------|-------------|
| 無効なURL | Invalid URL detected at C5: invalid://url |
| 不正なリンク先（文字だけを出力） | Invalid URL detected at C5: javascript:alert(1) (only the text is written) |
| 印刷領域超過 | Print area max_row (100) exceeds sheet max_row (50), limiting to 50 |
| 画像抽出失敗 | Failed to extract image from media/image1.png: ... |
| グラフだけのシート | Sheet 'グラフ1' is a chart sheet and has no cells to convert; skipping |
| 原本との照合で不一致 | CSV markdown does not match the original Excel file (2 errors): book_csv.md |
| 非対応検出モード | mermaid_detect_mode='column_headers' is not supported for CSV markdown |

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

### 10.2 テーブル検出関連

| 用語 | 定義 |
|------|------|
| 非空セル | 値があるか、または背景色が設定されているセル |
| 連結成分 | 空行・空列で分断されていない、隣接するセルの集合 |
| 矩形 | 連続した行・列で構成される矩形領域。テーブルの基本単位 |
| バウンディングボックス | テーブルを囲む最小の矩形 |

### 10.3 Mermaid関連

| 用語 | 定義 |
|------|------|
| ノード | フローチャートの処理ボックス。図形タイプにより表現が異なる |
| エッジ | ノード間の接続を表す矢印 |
| サブグラフ | 複数のノードをグループ化した領域 |

### 10.4 出力形式関連

| 用語 | 定義 |
|------|------|
| CSV Markdown | CSVコードブロックと検証用メタデータを含むMarkdown出力（既定の出力形式） |
| 通常Markdown | GFMテーブル形式を基本とした標準的なMarkdown出力 |
| 脚注 | ドキュメント末尾にまとめて配置される参照情報 |
| インラインリンク | テキスト中に埋め込まれた形式のハイパーリンク |

---

## 11. テスト仕様

### 11.1 概要

本章は、excel2mdパッケージの単体テスト仕様を定義する。テストはpytestを使用し、openpyxlのモックまたはメモリ内Workbookを活用して、実際のExcelファイルなしでテスト可能とする。

#### 11.1.1 テストファイル構成

```
excel2md/
├── __init__.py
├── cli.py
├── runner.py
├── ...（その他モジュール）
└── tests/
    ├── __init__.py
    ├── conftest.py              # pytest fixtures
    ├── test_cell_utils.py       # セル処理関連
    ├── test_table_detection.py  # テーブル検出関連
    ├── test_markdown_output.py  # Markdown出力関連
    ├── test_csv_markdown.py     # CSVマークダウン出力関連
    ├── test_mermaid.py          # Mermaid変換関連
    ├── test_drawing_shapes.py   # 図形と線の読み取り関連
    ├── test_shape_positions.py  # 図形の位置の説明関連
    ├── test_shape_svg.py        # 図形の確認用SVG関連
    ├── test_chart_sheets.py     # グラフだけのシート関連
    ├── test_strikethrough.py    # 取り消し線の注記関連
    ├── test_value_mode.py       # 数式の出力関連
    ├── test_front_matter.py     # 先頭のYAML関連
    ├── test_screen_comparison.py # 画面で見えるものとの違いの記載関連
    ├── test_hidden_policy.py    # 非表示の行と列関連
    ├── test_sheet_file_names.py # シートごとのファイル名関連
    ├── test_print_areas_and_images.py     # 印刷領域の統合、画像リンク関連
    ├── test_number_format.py    # Excelの表示形式関連
    ├── test_verify_against_original.py    # 原本との照合関連
    ├── test_original_content.py # 値の置き換わりと、知らせない欠落の防止関連
    ├── test_hyperlink.py        # ハイパーリンク処理関連
    ├── test_image_extraction.py # 画像抽出関連
    ├── test_drawing_index.py    # 図形と画像の参照先の索引関連
    ├── test_config.py           # 設定とコマンドラインオプションの一致関連
    ├── test_converter.py        # ライブラリとしての変換関連
    ├── test_public_api.py       # 公開する名前関連
    ├── test_standard_streams.py # 標準入力と標準出力関連
    ├── test_xlsm_support.py     # .xlsm関連
    └── test_runner_regression.py # 処理フローの回帰テスト
```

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
```

### 11.2 テスト方針

#### 11.2.1 セル処理（test_cell_utils.py）

- **空性判定**: 値なし、空文字、空白のみ、数値0、背景色の有無を組み合わせて検証
- **数値判定**: 整数、負数、桁区切り、通貨記号、パーセント、括弧表記の正常系と、不正形式の異常系を網羅
- **エスケープ**: 各エスケープレベル（safe/minimal/aggressive）での変換結果を検証

#### 11.2.2 テーブル検出（test_table_detection.py）

- **グリッド構築**: 空行・空列によるテーブル分割、結合セルの影響を検証
- **連結成分**: 矩形、L字型、離散領域など多様な形状でのテーブル検出を検証
- **矩形分解**: 非矩形領域の長方形分解が正しく行われることを検証

#### 11.2.3 Markdown出力（test_markdown_output.py）

- **テーブル生成**: ヘッダー検出、列アラインメント、空列除去を検証
- **テーブル抽出**: 結合セル処理、ハイパーリンク処理、脚注生成を検証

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
- [ ] エラーなく `test_standard_csv.md` が生成される
- [ ] 5シート分のCSVコードブロックが出力される
- [ ] 概要セクションとメタデータセクションが含まれる

**出力形式オプション**
```bash
uv run python excel_to_md.py test_standard.xlsx --no-csv-markdown-enabled -o out.md
uv run python excel_to_md.py test_standard.xlsx --split-by-sheet
uv run python excel_to_md.py test_standard.xlsx --csv-output-dir ./output
```
- [ ] `--no-csv-markdown-enabled -o out.md` でGFMテーブル形式のMarkdownが出力される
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
- [ ] PNG画像が `画像_img_1.png` として抽出される
- [ ] JPEG画像が `画像_img_2.jpg` として抽出される
- [ ] CSVに `![alt](test_standard_images/...)` 形式でリンクが出力される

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
uv run python excel_to_md.py test_mermaid.xlsx --no-csv-markdown-enabled --mermaid-enabled --mermaid-detect-mode column_headers
uv run python excel_to_md.py test_mermaid.xlsx --no-csv-markdown-enabled --mermaid-enabled --mermaid-detect-mode column_headers --no-mermaid-keep-source-table
```
- [ ] From/To/Label列からMermaidコードが生成される
- [ ] `--no-mermaid-keep-source-table` で元テーブルが出力されない

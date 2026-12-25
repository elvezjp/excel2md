# excel2md

[English](https://github.com/elvezjp/excel2md/blob/main/README.md) | [日本語](https://github.com/elvezjp/excel2md/blob/main/README_ja.md)

[![Elvez](https://img.shields.io/badge/Elvez-Product-3F61A7?style=flat-square)](https://elvez.co.jp/)
[![IXV Ecosystem](https://img.shields.io/badge/IXV-Ecosystem-3F61A7?style=flat-square)](https://elvez.co.jp/ixv/)
[![PyPI version](https://img.shields.io/pypi/v/excel2md?style=flat-square)](https://pypi.org/project/excel2md/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/Python-3.11+-blue?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Stars](https://img.shields.io/github/stars/elvezjp/excel2md?style=social)](https://github.com/elvezjp/excel2md/stargazers)

![excel2md 変換例: Excel シートから Markdown / CSV マークダウン / Mermaid フローチャートへ](https://raw.githubusercontent.com/elvezjp/excel2md/main/docs/assets/example.png)

Excel → Markdown 変換ツール。Excelブック（.xlsx/.xlsm）を読み取り、Markdown形式で自動生成します。

既定の出力は、**CSVマークダウン**です。シートの行と列の並びをCSVでそのまま残し、画像のリンクを加えます。指定すれば、図形もMermaidで加えます。Excelで書かれた設計書や仕様書の内容を、AIも人も読み取れるようにするための形式で、出力していない情報があれば末尾に記載します。

変換は決まった手順で行います。excel2md 自体はAIを使わず、ネットワークにも接続しません。

## 特徴

- **CSVマークダウン出力**: 印刷領域の全体を、表に分割せず、シートごとに1つのCSVとして出力
- **原本との照合**: CSVの全セルを原本のExcelの値と照合し、結果と、出力していない情報（取り込めない書式や図形など）をファイルの末尾に記載
- **Mermaidフローチャート**: Excel図形やテーブルからMermaid図を生成。図形のセル範囲や、吹き出しの先の説明も追加可能
- **画像抽出**: Excelファイル内の画像を外部ファイルとして抽出し、Markdownリンク形式で出力
- **取り消し線の注記**: 取り消し線のあるセルの番地をCSVの後に記載し、削除した項目が有効に見えることを防止
- **標準Markdown出力**: 表を自動検出してMarkdownテーブルに変換するモードも選択可能
- **ハイパーリンク対応**: 複数の出力モード（インライン、脚注、平文）
- **シート分割出力**: シートごとに個別ファイルを生成可能
- **カスタマイズ可能**: 書式、配置、データ処理の詳細設定が可能

## ユースケース

- **設計書とコードの突き合わせ**: Excelの設計書を、セルの番地で原本をたどれる形に変換する。変換した結果とコードを、AIや人が見比べる
- **AI/LLM処理**: トークン効率に最適化されたCSVマークダウン形式
- **ドキュメント生成**: Excel仕様書をMarkdownに変換
- **フローチャート抽出**: Excel図形から図を抽出
- **データ移行**: ExcelデータをポータブルなMarkdown形式にエクスポート
- **バージョン管理**: Excelの変更をテキストベース形式で追跡

## ドキュメント

- [CHANGELOG_ja.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG_ja.md) - バージョン履歴
- [CONTRIBUTING_ja.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING_ja.md) - コントリビューション方法
- [SECURITY_ja.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY_ja.md) - セキュリティポリシーとベストプラクティス
- 技術仕様書はリポジトリ直下の `spec.md` / `spec_appendix.md` にあります

## インストール

Python 3.11 以上が必要です。

```bash
pip install excel2md
# または uv の場合
uv add excel2md
```

## 使い方

```bash
excel2md input.xlsx
```
これにより以下が生成されます:
- `input_csv.md`: CSVマークダウン形式（デフォルト）
- `input_images/`: 画像ディレクトリ（画像がある場合）

`input_csv.md` は、各シートのCSVの前後に、読み方の説明と照合の結果を付けた1つのファイルです。次は、変換結果の抜粋です（中略は `…`）。

````markdown
## 見積計算

```csv
見積計算 仕様（ダミー）,,,,
,,,,
品目,単価,数量,金額,判定
部品A,1200,3,3600,承認不要
部品B,850,10,8500,課長承認
旧部品C,400,2,800,承認不要
…
```

- **取り消し線**: A6:E6

…

- **照合した値**: 25
- **ステータス**: OK
- **出力していない情報**: 上付きと下付きの書式1個（値は普通の文字で出力している）: B9の「5」（上付き）
- **出力していない情報**: 印刷するヘッダーとフッター: 「社外秘 文書番号 D-001」
````

**注意**
- 出力ファイル名とディレクトリ名は入力ファイル名をベースに決定されます（例: `input.xlsx` → `input_csv.md`, `input_images/`）
- 入力ファイルと同じディレクトリに出力されます（`--csv-output-dir` で変更可能）

### AIが読むための情報を加える

excel2md はAIを使いません。ここでのオプションは、変換した結果を後でAIに読ませるときに、手がかりになる情報を加えるものです。

設計書では、計算結果だけでなく、数式や、Excelの画面での見え方、図形も手がかりになります。次のように指定すると、CSVの行と列はそのままに、これらを補った1つのファイルができます。

```bash
excel2md input.xlsx --value-mode both --excel-number-format --mermaid-enabled --mermaid-shape-positions --csv-front-matter
```

| 指定 | 加わる内容 |
|------|-----------|
| `--value-mode both` | 数式の一覧（`D4: =B4*C4`） |
| `--excel-number-format` | `50%`、`007`、`R8.4.1` など、Excelの画面と同じ数値と日時 |
| `--mermaid-enabled` | 図形と線のつながり（Mermaid） |
| `--mermaid-shape-positions` | 図形があるセル範囲、枠の中の図形、吹き出しの先など、Mermaidでは表せない位置 |
| `--csv-front-matter` | 元のファイルのハッシュ値、変換した日時、照合の結果。変換した後に設計書が変わったかを確かめられる |

- 出力した `input_csv.md` は、利用者が自分でAIに渡します。CSVの行と列は原本のセルと対応しているため、「単価が違うのは設計書のB5」のように、セルの番地で原本に戻れます。CSVの範囲がA1から始まらない場合は、末尾の「Excel範囲」に左上のセルの番地があります
- 末尾の「検証用メタデータ」が `FAILED` の場合や、「出力していない情報」がある場合は、その部分を原本のExcelで確かめてください
- 図形が多い設計書では、`--shape-svg` で図を出力すると、変換結果を人が原本と見比べられます

### よく使う例

**Mermaidフローチャート対応で変換:**
```bash
excel2md input.xlsx --mermaid-enabled
```

**シートごとに個別ファイルを生成:**
```bash
excel2md input.xlsx --split-by-sheet
```

**CSVマークダウンの出力先を指定:**
```bash
excel2md input.xlsx --csv-output-dir ./output
# CSVマークダウン: ./output/input_csv.md
# 画像: ./output/input_images/
```

**標準入力から読み、標準出力に書く:**
```bash
rclone cat remote:folder/book.xlsx | excel2md - --input-name book.xlsx -o -
```
変換の途中も含めて、ブックと変換結果をディスクに書きません。画像は標準出力に書けないため抽出せず、「出力していない情報」に記載します。画像も必要な場合は、`--csv-output-dir` で画像の出力先を指定してください。

**標準Markdownのみ出力（CSV出力なし）:**
```bash
excel2md input.xlsx -o output.md --no-csv-markdown-enabled
```

**ハイパーリンクをMarkdown記法で出力（既定は平文の `テキスト (URL)`）:**
```bash
excel2md input.xlsx --hyperlink-mode inline
```

**トークン数削減（CSV概要セクション除外）:**
```bash
excel2md input.xlsx --no-csv-include-description
```

## ライブラリとしての利用

`excel2md` は Python ライブラリとしても利用できます。

```python
from excel2md import convert_to_markdown

# パス、または xlsx の bytes を直接渡せる（Pyodide / Web アップロード向け）
result = convert_to_markdown("input.xlsx", csv_output_dir="output")

print(result["markdown"])      # 生成された Markdown 文字列（既定は CSVマークダウン）
print(result["output_path"])   # .md ファイルが書き出されたパス
```

`csv_output_dir` を省略すると、一時フォルダーに書き出します。

CLI オプションはキーワード引数として 1:1 で受け取れます（例: `mermaid_enabled=True`, `split_by_sheet=True`）。同じ設定を使い回す場合は `ConversionConfig` + `ExcelConverter` を直接利用するのが効率的です。


### ソースから利用

```bash
git clone https://github.com/elvezjp/excel2md.git
cd excel2md
uv sync
```

詳細は [CONTRIBUTING_ja.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING_ja.md) を参照してください。


## 主要オプション

### 出力制御

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--input-name` | stdin | 入力に `-`（標準入力）を指定したときの、元のファイル名。見出し、「元ファイル」、出力ファイルの名前に使う |
| `--split-by-sheet` | false | シートごとに個別ファイルを生成 |
| `--csv-markdown-enabled` | true | CSVマークダウン出力を有効化 |
| `--csv-output-dir` | 入力ファイルと同じ | CSVマークダウンと画像の出力先ディレクトリ |
| `--csv-include-description` | true | CSV出力に概要セクションを含める |
| `--csv-include-metadata` | true | CSV出力に検証メタデータを含める |
| `--csv-front-matter` | false | 元のファイルとハッシュ値、シートの範囲、変換した版と日時、照合の結果を、CSV出力の先頭にYAMLで書く |
| `--image-extraction` | true | 画像抽出を有効化（CSVマークダウンのみ） |
| `--hidden-policy` | ignore | 非表示の行と列の扱い。既定では値を出力する。`exclude` では、行と列を残し、値を空にする |
| `-o`, `--output` | - | 標準Markdownの出力ファイルパス（`--no-csv-markdown-enabled` を付けたときに使う）。CSVマークダウンでは、`--split-by-sheet` で分けたファイルの名前の先頭にだけ使われる。`-` を指定すると、どちらの形式も標準出力に書く（`--split-by-sheet` とは併用できない） |

### ハイパーリンク形式

`--hyperlink-mode` で指定します。既定は `footnote` です。CSVマークダウンは脚注に対応しないため、`footnote` と `both` では `inline_plain` と同じ出力になります。

| モード | 説明 | 出力例 |
|------|-------------|----------------|
| `inline` | Markdown形式 | `[テキスト](URL)` |
| `inline_plain` | 平文形式 | `テキスト (URL)` |
| `footnote` | 脚注形式 | `テキスト[^1]` + `[^1]: URL` |
| `text_only` | 表示テキストのみ | `テキスト` |
| `both` | インライン+脚注 | 両方の形式 |

### Mermaidフローチャート

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--mermaid-enabled` | false | Mermaid変換を有効化 |
| `--mermaid-detect-mode` | shapes | 検出モード: `shapes`（図形から。CSVマークダウンはこのモードだけ）, `column_headers`, `heuristic`（表から。標準Markdownのみ） |
| `--mermaid-direction` | TD | フローチャート方向: `TD`, `LR`, `BT`, `RL` |
| `--mermaid-keep-source-table` | true | 元のテーブルもMermaidと一緒に出力（標準Markdownのみ） |
| `--mermaid-shape-positions` | false | 図形ごとのセル範囲、枠の中の図形、吹き出しの先、色などをMermaidの後に出力（`--mermaid-enabled`の`shapes`モードで有効。`--read-only`では出力されない） |

### 図形の確認用SVG

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--shape-svg` | false | 図形とその周りのセルを描いたSVGを、`<ファイル名>_shapes/<シート名>.svg` に出力。変換結果を原本と見比べて確認するためのもので、Markdownの内容は変わらない。`--read-only`では出力されない |

### テーブル処理

`--no-print-area-mode` のほかは、標準Markdownだけに使います。

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--header-detection` | first_row | 先頭行をヘッダとして扱う |
| `--align-detection` | numbers_right | 数値列を右寄せ |
| `--max-cells-per-table` | 200000 | テーブルあたりの最大セル数 |
| `--no-print-area-mode` | used_range | 印刷領域未設定時の動作 |


### 変換結果の検証

CSVマークダウンの末尾には、CSVの全セルを原本のExcelの値と照合した結果が付きます。変換した後のファイルは、次のコマンドで改めて照合できます。

```bash
excel2md-verify input.xlsx input_csv.md
```

違いがあれば `FAILED` と表示し、セルの番地と両方の値を示します。図形、グラフ、コメント、上付きと下付きの書式、行と列が非表示に設定されていることなど、CSVに表れない情報がある場合は「出力していない情報」に記載します。

照合には、変換したときの設定を使います。設定は検証用メタデータの「既定と異なる設定」に記録されています。`--no-csv-include-metadata` で変換したファイルには記録がないため、既定と異なる設定で変換した場合は、同じ設定をYAMLに書いて `--config` で渡してください（PyYAMLが必要です）。渡さないと、内容が正しくても `FAILED` になる場合があります。

数式の計算結果が保存されていないブック（Excel以外の道具で作った場合など）は、値を出力できないため `FAILED` になります。一度Excelで開いて保存すると、変換できます。

### 数値と日時の表示形式

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--value-mode` | `display` | 数式のあるセルの出力（`display`: 計算結果 / `formula`: 数式 / `both`: CSVは計算結果のまま、CSVの後に `D4: =B4*C4` の形で数式の一覧を加える） |
| `--excel-number-format` | false | 数値と日時をExcelの表示どおりに出力（例: `50%`、`007`、`2026/4/1 9:30`、`R8.4.1`）。指定しない場合は `0.5`、`7`、`2026-04-01` |

### 高度なオプション

全オプションの一覧:

```bash
excel2md --help
```

主な高度なオプション:
- セル結合ポリシー
- 日付/数値フォーマット制御
- 空白処理
- Markdownエスケープレベル
- 非表示行/列ポリシー
- ロケール固有のフォーマット

`--read-only` では、結合セル、ハイパーリンク、非表示の行と列、列幅を読めません。該当するブックでは、リンク先や図形の位置の説明が出力されず、照合の結果が `FAILED` になる場合があります。


## 出力例

実際の入出力サンプル（画像含む）は [docs/examples/](https://github.com/elvezjp/excel2md/tree/main/docs/examples) 配下にあります。以下を含みます:

- 入力 `.xlsx` ファイル
- `output-default/` — デフォルト設定（CSV markdown + 画像抽出）
- `output-markdown/` — 標準 Markdown モード (`--no-csv-markdown-enabled`)
- `output-mermaid/` — Mermaid フローチャート有効 (`--mermaid-enabled`)
- `output-ai/` — 「AIが読むための情報を加える」の指定と、図形の確認用SVG (`--shape-svg`)
- `output-macro/` — `.xlsm`（マクロ有効ブック）の変換

各パターンの再生成コマンドは [docs/examples/README.md](https://github.com/elvezjp/excel2md/blob/main/docs/examples/README.md) を参照してください。


## ディレクトリ構成

```
excel2md/
├── excel_to_md.py          # エントリーポイント
├── excel2md/               # メインパッケージ
├── tests/                  # テストスイート
├── spec.md                 # 仕様書
├── spec_appendix.md        # 仕様書付録
├── scripts/                # 開発用スクリプト（ベンチマーク等）
├── docs/                   # ドキュメント
├── pyproject.toml          # プロジェクトメタデータ
├── LICENSE                 # MITライセンス
├── README.md / _ja.md     # README（英語 / 日本語）
├── CONTRIBUTING.md / _ja.md # コントリビューションガイド（英語 / 日本語）
├── SECURITY.md / _ja.md   # セキュリティポリシー（英語 / 日本語）
└── CHANGELOG.md / _ja.md  # バージョン履歴（英語 / 日本語）
```

過去バージョンのソースはディレクトリとしては保持していません。[CHANGELOG_ja.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG_ja.md) で変更履歴を確認し、必要であれば git のコミット履歴から参照してください。

## セキュリティ

セキュリティに関する懸念は [SECURITY_ja.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY_ja.md) をご確認ください。

**主要なセキュリティ注意事項:**
- 信頼できるソースからのExcelファイルのみを処理してください
- excel2md は入力ブックを保存しません。openpyxl の読み取り専用ロードを優先する場合は `--read-only` を使用してください
- Excelマクロは実行しません
- 変換にAIや外部のサービスを使いません。ファイルは手元で処理され、ネットワークには接続しません
- Markdown出力をサニタイズしてインジェクションを防止

## コントリビューション

コントリビューションを歓迎します！詳細は [CONTRIBUTING_ja.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING_ja.md) をご覧ください。

- バグ報告は [GitHub Issues](https://github.com/elvezjp/excel2md/issues) へ
- 改善のためのプルリクエストを提出
- 既存のコードスタイルに従ってください
- 新機能にはテストを追加してください

## 変更履歴

詳細は [CHANGELOG_ja.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG_ja.md) を参照してください。

## 開発の背景

本ツールは、日本の開発現場でAIを活かすためのAI開発エコシステム **IXV（イクシブ）** の開発過程で生まれた小さな実用品です。

IXVでは、開発方法論とOSSを提供することで、AI活用を現場に根付かせる取り組みを進めており、本リポジトリでは、その一部を切り出して公開しています。

## ライセンス

MIT License - 詳細は [LICENSE](https://github.com/elvezjp/excel2md/blob/main/LICENSE) を参照してください。

## 問い合わせ先

- **メールアドレス**: info@elvez.co.jp
- **宛先**: 株式会社エルブズ

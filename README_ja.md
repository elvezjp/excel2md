# excel2md

[English](https://github.com/elvezjp/excel2md/blob/main/README.md) | [日本語](https://github.com/elvezjp/excel2md/blob/main/README_ja.md)

[![Elvez](https://img.shields.io/badge/Elvez-Product-3F61A7?style=flat-square)](https://elvez.co.jp/)
[![IXV Ecosystem](https://img.shields.io/badge/IXV-Ecosystem-3F61A7?style=flat-square)](https://elvez.co.jp/ixv/)
[![PyPI version](https://img.shields.io/pypi/v/excel2md?style=flat-square)](https://pypi.org/project/excel2md/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow?style=flat-square)](https://opensource.org/licenses/MIT)
[![Python](https://img.shields.io/badge/Python-3.10+-blue?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Stars](https://img.shields.io/github/stars/elvezjp/excel2md?style=social)](https://github.com/elvezjp/excel2md/stargazers)

![excel2md 変換例: Excel シートから Markdown / CSV マークダウン / Mermaid フローチャートへ](https://raw.githubusercontent.com/elvezjp/excel2md/main/docs/assets/example.png)

Excel → Markdown 変換ツール。Excelブック（.xlsx/.xlsm）を読み取り、Markdown形式で自動生成します。

## 特徴

- **スマートテーブル検出**: Excel印刷領域を自動検出してMarkdownテーブルに変換
- **CSVマークダウン出力**: シート全体をCSV形式で出力（検証用メタデータ付き）
- **画像抽出**: Excelファイル内の画像を外部ファイルとして抽出し、Markdownリンク形式で出力
- **Mermaidフローチャート**: Excel図形やテーブルからMermaid図を生成
- **ハイパーリンク対応**: 複数の出力モード（インライン、脚注、平文）
- **シート分割出力**: シートごとに個別ファイルを生成可能
- **カスタマイズ可能**: 書式、配置、データ処理の詳細設定が可能

## ユースケース

- **ドキュメント生成**: Excel仕様書をMarkdownに変換
- **AI/LLM処理**: トークン効率に最適化されたCSVマークダウン形式
- **フローチャート抽出**: Excel図形から図を抽出
- **データ移行**: ExcelデータをポータブルなMarkdown形式にエクスポート
- **バージョン管理**: Excelの変更をテキストベース形式で追跡

## ドキュメント

- [CHANGELOG_ja.md](https://github.com/elvezjp/excel2md/blob/main/CHANGELOG_ja.md) - バージョン履歴
- [CONTRIBUTING_ja.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING_ja.md) - コントリビューション方法
- [SECURITY_ja.md](https://github.com/elvezjp/excel2md/blob/main/SECURITY_ja.md) - セキュリティポリシーとベストプラクティス
- 技術仕様書はリポジトリ直下の `spec.md` / `spec_appendix.md` にあります

## インストール

Python 3.10 以上が必要です。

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

**注意**
- 出力ファイル名とディレクトリ名は入力ファイル名をベースに決定されます（例: `input.xlsx` → `input_csv.md`, `input_images/`）
- 入力ファイルと同じディレクトリに出力されます（`--csv-output-dir` で変更可能）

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

**標準Markdownのみ出力（CSV出力なし）:**
```bash
excel2md input.xlsx -o output.md --no-csv-markdown-enabled
```

**平文ハイパーリンク（Markdown記法なし）:**
```bash
excel2md input.xlsx --hyperlink-mode inline_plain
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
result = convert_to_markdown("input.xlsx", csv_markdown_enabled=False)

print(result["markdown"])      # 生成された Markdown 文字列
print(result["output_path"])   # .md ファイルが書き出されたパス
```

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
| `--split-by-sheet` | false | シートごとに個別ファイルを生成 |
| `--csv-markdown-enabled` | true | CSVマークダウン出力を有効化 |
| `--csv-output-dir` | 入力ファイルと同じ | CSVマークダウンの出力先ディレクトリ |
| `--csv-include-description` | true | CSV出力に概要セクションを含める |
| `--csv-include-metadata` | true | CSV出力に検証メタデータを含める |
| `--csv-front-matter` | false | 元のファイルとハッシュ値、シートの範囲、変換した版と日時、照合の結果を、CSV出力の先頭にYAMLで書く |
| `--image-extraction` | true | 画像抽出を有効化 |
| `-o`, `--output` | - | 標準Markdownの出力ファイルパス |

### ハイパーリンク形式

| モード | 説明 | 出力例 |
|------|-------------|----------------|
| `inline` | Markdown形式 | `[テキスト](URL)` |
| `inline_plain` | 平文形式 | `テキスト (URL)` |
| `footnote` | 脚注形式 | `[テキスト][^1]` + `[^1]: URL` |
| `text_only` | 表示テキストのみ | `テキスト` |
| `both` | インライン+脚注 | 両方の形式 |

### Mermaidフローチャート

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--mermaid-enabled` | false | Mermaid変換を有効化 |
| `--mermaid-detect-mode` | shapes | 検出モード: `shapes`, `column_headers`, `heuristic` |
| `--mermaid-direction` | TD | フローチャート方向: `TD`, `LR`, `BT`, `RL` |
| `--mermaid-keep-source-table` | true | 元のテーブルもMermaidと一緒に出力 |
| `--mermaid-shape-positions` | false | 図形ごとのセル範囲、枠の中の図形、吹き出しの先、色などをMermaidの後に出力（`--mermaid-enabled`の`shapes`モードで有効。`--read-only`では出力されない） |

### 図形の確認用SVG

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--shape-svg` | false | 図形とその周りのセルを描いたSVGを、`<ファイル名>_shapes/<シート名>.svg` に出力。変換結果を原本と見比べて確認するためのもので、Markdownの内容は変わらない。`--read-only`では出力されない |

### テーブル処理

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

違いがあれば `FAILED` と表示し、セルの番地と両方の値を示します。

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


## 出力例

実際の入出力サンプル（画像含む）は [docs/examples/](https://github.com/elvezjp/excel2md/tree/main/docs/examples) 配下にあります。以下を含みます:

- 入力 `.xlsx` ファイル
- `output-default/` — デフォルト設定（CSV markdown + 画像抽出）
- `output-markdown/` — 標準 Markdown モード (`--no-csv-markdown-enabled`)
- `output-mermaid/` — Mermaid フローチャート有効 (`--mermaid-enabled`)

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

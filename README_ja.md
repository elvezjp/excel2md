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
- **方眼紙の設計書に対応**: 標準Markdownとして、見出し・文章・箇条書き・表・画像・図形に分け、元の並びで出力
- **CSVマークダウン出力**: シート全体をCSV形式で出力（検証用メタデータ付き、`--csv-markdown-enabled`）
- **画像抽出**: Excelファイル内の画像を外部ファイルとして抽出し、Markdownリンク形式で出力
- **図形の文字**: テキストボックス、吹き出し、図形同士のつながりを文章として出力。吹き出しは指しているセルや図形も示す
- **グラフ・SmartArt・コメント**: グラフは値の表、SmartArtは箇条書き、セルのコメントは一覧として出力
- **色と非表示**: 「赤字は変更箇所」のような色の意味と、Excelで非表示の行・列・シートを文章で注記（通常Markdown。非表示の注記はCSV Markdownにも出力）
- **フォームの部品と入力規則**: チェックボックスやオプションボタンの状態（☑ / ☐）をセルの内容として出力し、入力規則の選択肢とヘッダー・フッターの文字も出力
- **Mermaidの図**: Excel図形やテーブルから、フローチャートとシーケンス図を生成（`--mermaid-enabled`）。セルで描いた箱を結ぶ線（ER図など）にも対応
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
- `input.md`: 標準Markdown
- `input_images/`: 画像ディレクトリ（画像がある場合）

**注意**
- 出力ファイル名とディレクトリ名は入力ファイル名をベースに決定されます（例: `input.xlsx` → `input.md`, `input_images/`）
- 入力ファイルと同じディレクトリに出力されます（`-o` でファイルを、`--csv-output-dir` でディレクトリを変更可能）
- 出力できなかった場合や、変換できる内容がなかった場合は、終了コード 2 で終了します

### よく使う例

**すべてのオプションとバージョンを表示:**
```bash
excel2md --help
excel2md --version
```
`excel2md` コマンドが見つからない環境では、`python -m excel2md` でも実行できます。

**図をMermaidに変換:**
```bash
excel2md input.xlsx --mermaid-enabled
```

**シートごとに個別ファイルを生成:**
```bash
excel2md input.xlsx --split-by-sheet
```

**出力ファイルを指定:**
```bash
excel2md input.xlsx -o output/spec.md
# 画像: output/spec_images/
```

**標準入出力を使う:**
```bash
cat input.xlsx | excel2md - -o - --input-name input.xlsx > output.md
```
標準出力にはMarkdownだけを書き出し、警告は標準エラー出力に表示します。画像は `--csv-output-dir` を指定した場合だけ書き出します。

**出力先ディレクトリを指定:**
```bash
excel2md input.xlsx --csv-output-dir ./output
# Markdown: ./output/input.md
# 画像: ./output/input_images/
```

**CSVマークダウンで出力（v2までの既定の形式）:**
```bash
excel2md input.xlsx --csv-markdown-enabled
# input_csv.md
```

**平文ハイパーリンク（Markdown記法なし）:**
```bash
excel2md input.xlsx --hyperlink-mode inline_plain
```

**CSVマークダウンのトークン数を削減（概要セクション除外）:**
```bash
excel2md input.xlsx --csv-markdown-enabled --no-csv-include-description
```

**変換結果に抜けがないかを確かめる:**
```bash
excel2md-verify input.xlsx input.md
```
セルの値と図形の文字がMarkdownに残っているかを調べ、見つからないものをセルの位置とともに表示します。`--hidden-policy exclude` などを付けて変換した場合は、同じオプションを付けてください。

## ライブラリとしての利用

`excel2md` は Python ライブラリとしても利用できます。

```python
from excel2md import convert_to_markdown

# パス、bytes、ファイルオブジェクトを渡せる。ファイルは作られない
result = convert_to_markdown("input.xlsx")

result["markdown"]    # 生成された Markdown 文字列
result["documents"]   # ファイル名 → Markdown（split_by_sheet=True ならシートごと）
result["files"]       # Markdown からの相対パス → 抽出した画像の bytes
result["warnings"]    # 変換できなかった要素などの警告

# output_path を指定すると、画像も含めてファイルに書き出す
convert_to_markdown("input.xlsx", output_path="output/spec.md")
```

変換できない場合は `ExcelConversionError`（またはその派生クラス）が発生します。警告と経過は `excel2md` という名前のロガーにも出力します。

CLI オプションはキーワード引数として 1:1 で受け取れます（例: `mermaid_enabled=True`, `split_by_sheet=True`）。同じ設定を使い回す場合は `ConversionConfig` + `ExcelConverter` を直接利用するのが効率的です。


### ソースから利用

```bash
git clone https://github.com/elvezjp/excel2md.git
cd excel2md
uv sync
```

詳細は [CONTRIBUTING_ja.md](https://github.com/elvezjp/excel2md/blob/main/CONTRIBUTING_ja.md) を参照してください。


## AIエージェントでの利用

[skills/excel2md](https://github.com/elvezjp/excel2md/tree/main/skills/excel2md) は、Claude などのAIエージェントに excel2md の使い方と、変換結果の確認方法を伝える Agent Skill です。Claude Code では、このフォルダーを `~/.claude/skills/` またはプロジェクトの `.claude/skills/` にコピーして使います。excel2md 3.0 以降が必要です。

## 主要オプション

### 出力制御

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--split-by-sheet` | false | シートごとに個別ファイルを生成 |
| `--csv-markdown-enabled` | false | 標準Markdownの代わりに、CSVマークダウンで出力 |
| `--csv-output-dir` | 入力ファイルと同じ | Markdownと画像の出力先ディレクトリ（`-o` を優先） |
| `--csv-include-description` | true | CSV出力に概要セクションを含める |
| `--csv-include-metadata` | true | CSV出力に検証メタデータを含める |
| `--image-extraction` | true | 画像抽出を有効化 |
| `-o`, `--output` | - | 出力ファイルのパス（`-` で標準出力） |

### ハイパーリンク形式

| モード | 説明 | 出力例 |
|------|-------------|----------------|
| `inline` | Markdown形式 | `[テキスト](URL)` |
| `inline_plain` | 平文形式 | `テキスト (URL)` |
| `footnote` | 脚注形式 | `テキスト[^1]` + `[^1]: URL` |
| `text_only` | 表示テキストのみ | `テキスト` |
| `both` | インライン+脚注 | 両方の形式 |

### Mermaidの図

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--mermaid-enabled` | false | Mermaid変換を有効化 |
| `--mermaid-detect-mode` | shapes | 検出モード: `shapes`, `column_headers`, `heuristic` |
| `--mermaid-direction` | TD | フローチャート方向: `TD`, `LR`, `BT`, `RL` |
| `--mermaid-keep-source-table` | true | 元のテーブルもMermaidと一緒に出力 |

### テーブル処理

| オプション | デフォルト | 説明 |
|--------|---------|-------------|
| `--header-detection` | first_row | ヘッダー行の決め方（none / first_row / heuristic） |
| `--value-mode` | display | 表示値・数式・両方のどれを出力するか（display / formula / both） |
| `-q`, `--quiet` | off | 経過を表示せず、警告とエラーだけを表示 |
| `--align-detection` | numbers_right | 数値列を右寄せ |
| `--max-cells-per-table` | 200000 | テーブルあたりの最大セル数 |
| `--no-print-area-mode` | used_range | 印刷領域未設定時の動作 |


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
- `output-markdown/` — デフォルト設定（標準 Markdown + 画像抽出）
- `output-csv/` — CSV マークダウン (`--csv-markdown-enabled`)
- `output-design/` — 方眼紙の設計書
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
├── skills/                 # AIエージェント用の Skill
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

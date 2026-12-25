# Examples

[English](https://github.com/elvezjp/excel2md/blob/main/docs/examples/README.md) | 日本語

`excel2md` 実行結果のサンプルです。入力ファイル (xlsx / xlsm) と出力結果 (md / png / jpg / svg) を含みます。

## ディレクトリ構成

```
docs/examples/
├── test_standard.xlsx              # 入力: 標準テーブル / 結合セル / ハイパーリンク / 画像
├── test_mermaid.xlsx               # 入力: 図形のフロー / From・To・Label のフロー表
├── test_macro.xlsm                 # 入力: マクロ有効ブック
├── output-default/                 # デフォルト設定 (CSV markdown + 画像抽出)
│   ├── test_standard_csv.md
│   └── test_standard_images/
├── output-markdown/                # 標準 Markdown モード (--no-csv-markdown-enabled)
│   └── test_standard.md
├── output-mermaid/                 # Mermaid 有効 (--mermaid-enabled)
│   └── test_mermaid_csv.md
├── output-ai/                      # AIが読むための情報を加える指定 + 図形の確認用SVG
│   ├── test_mermaid_csv.md
│   └── test_mermaid_shapes/
└── output-macro/                   # .xlsm 変換サンプル
    ├── test_macro_csv.md
    └── test_macro.md
```

## 入力ファイル

| ファイル | 内容 |
|---|---|
| `test_standard.xlsx` | 標準的なテーブル、結合セル、複数テーブル、ハイパーリンク、画像を含む 5 シート |
| `test_mermaid.xlsx` | 図形と線で描いたフロー（`図形フロー`）と、`From` / `To` / `Label` 列を持つフローテーブル（`テーブルフロー`）の 2 シート。CSV マークダウンで Mermaid になるのは図形のシートだけ |
| `test_macro.xlsm` | マクロ有効ブック。基本テーブルと VBA マクロ入りシートを含む。VBA はロード時に破棄され、マクロは実行されない |

## 生成方法

なお、`-o` で出力先を指定するコマンドは出力ディレクトリを自動作成しない（存在しないと `FileNotFoundError` になる）ため、出力ディレクトリを削除した状態から再生成する場合は先に `mkdir -p docs/examples/output-markdown docs/examples/output-macro` で作成しておく。`--csv-output-dir` 指定時は自動作成される。

```bash
# デフォルト設定 (CSV markdown + 画像抽出)
excel2md docs/examples/test_standard.xlsx \
  --csv-output-dir docs/examples/output-default

# 標準 Markdown モード (CSV markdown 無効)
excel2md docs/examples/test_standard.xlsx \
  -o docs/examples/output-markdown/test_standard.md \
  --no-csv-markdown-enabled

# Mermaid フローチャート有効
excel2md docs/examples/test_mermaid.xlsx \
  --mermaid-enabled \
  --csv-output-dir docs/examples/output-mermaid

# AIが読むための情報を加える指定 (README の「AIが読むための情報を加える」) + 図形の確認用SVG
excel2md docs/examples/test_mermaid.xlsx \
  --value-mode both --excel-number-format \
  --mermaid-enabled --mermaid-shape-positions \
  --csv-front-matter --shape-svg \
  --csv-output-dir docs/examples/output-ai

# .xlsm 変換
excel2md docs/examples/test_macro.xlsm \
  --csv-output-dir docs/examples/output-macro
excel2md docs/examples/test_macro.xlsm \
  -o docs/examples/output-macro/test_macro.md \
  --no-csv-markdown-enabled
```

ソースから動かす場合は各コマンドの先頭に `uv run` を付ける。

再生成すると、内容が同じでも「生成日時」の行（`output-ai/` では先頭の YAML の `at` も）が変わる。

## 出力ごとの見どころ

| 出力 | 見どころ |
|---|---|
| `output-default/` | シートごとに 1 つの CSV、画像のリンク、末尾の「検証用メタデータ」（原本との照合の結果） |
| `output-markdown/` | 表を検出して Markdown テーブルにする標準 Markdown。ハイパーリンクは脚注 |
| `output-mermaid/` | 図形と線のつながりを Mermaid で出力 |
| `output-ai/` | 先頭の YAML（元のファイルのハッシュ値、照合の結果）、Mermaid の後の「図形の位置」、`test_mermaid_shapes/` の確認用 SVG |
| `output-macro/` | `.xlsm` の変換。VBA は出力しない |

現在の入力ファイルには、取り消し線、表示が値と変わる表示形式、非表示の行と列がない。そのため、取り消し線の注記、`--excel-number-format` による値の違い、「出力していない情報」は、どの出力にも表れない。数式があるのは `test_macro.xlsm` だけで、`--value-mode both` の数式の一覧も、`test_mermaid.xlsx` を変換した `output-ai/` には表れない。

## 照合

出力した CSV マークダウンは、`excel2md-verify` で原本と照合できる。サンプルは、どれも `Validation status: OK` になる。

```bash
excel2md-verify docs/examples/test_standard.xlsx docs/examples/output-default/test_standard_csv.md
excel2md-verify docs/examples/test_mermaid.xlsx  docs/examples/output-mermaid/test_mermaid_csv.md
excel2md-verify docs/examples/test_mermaid.xlsx  docs/examples/output-ai/test_mermaid_csv.md
excel2md-verify docs/examples/test_macro.xlsm    docs/examples/output-macro/test_macro_csv.md
```

# Examples

[English](https://github.com/elvezjp/excel2md/blob/main/docs/examples/README.md) | 日本語

`excel2md` 実行結果のサンプルです。入力ファイル (xlsx / xlsm) と出力結果 (md / png / jpg) を含みます。

## ディレクトリ構成

```
docs/examples/
├── test_standard.xlsx              # 入力: 標準テーブル / 結合セル / ハイパーリンク / 画像
├── test_mermaid.xlsx               # 入力: Mermaid 検出用のフロー記述
├── test_macro.xlsm                 # 入力: マクロ有効ブック
├── test_design.xlsx                # 入力: 方眼紙の設計書（図形・吹き出し入り）
├── output-markdown/                # デフォルト設定 (標準 Markdown + 画像抽出)
│   ├── test_standard.md
│   └── test_standard_images/
├── output-csv/                     # CSV マークダウン (--csv-markdown-enabled)
│   ├── test_standard_csv.md
│   └── test_standard_images/
├── output-mermaid/                 # Mermaid 有効 (--mermaid-enabled)
│   └── test_mermaid.md
├── output-design/                  # 方眼紙の設計書 (--mermaid-enabled)
│   └── test_design.md
└── output-macro/                   # .xlsm 変換サンプル
    ├── test_macro_csv.md
    └── test_macro.md
```

## 入力ファイル

| ファイル | 内容 |
|---|---|
| `test_standard.xlsx` | 標準的なテーブル、結合セル、複数テーブル、ハイパーリンク、画像を含む 5 シート |
| `test_mermaid.xlsx` | `From` / `To` / `Label` 列を持つフローテーブル（Mermaid フローチャート検出のサンプル） |
| `test_macro.xlsm` | マクロ有効ブック。基本テーブルと VBA マクロ入りシートを含む。VBA はロード時に破棄され、マクロは実行されない |
| `test_design.xlsx` | 架空の基本設計書。方眼紙、結合した升目の表、画面の模式図と吹き出し、フローチャートを含む。`scripts/make_design_sample.py` で作成 |

## 生成方法

出力ディレクトリは自動で作成される。

```bash
# デフォルト設定 (標準 Markdown + 画像抽出)
excel2md docs/examples/test_standard.xlsx \
  --csv-output-dir docs/examples/output-markdown

# CSV マークダウン
excel2md docs/examples/test_standard.xlsx \
  --csv-markdown-enabled \
  --csv-output-dir docs/examples/output-csv

# Mermaid フローチャート有効
excel2md docs/examples/test_mermaid.xlsx \
  --mermaid-enabled \
  --csv-output-dir docs/examples/output-mermaid

# 設計書（Mermaid 有効）
excel2md docs/examples/test_design.xlsx \
  --mermaid-enabled \
  --csv-output-dir docs/examples/output-design

# .xlsm 変換
excel2md docs/examples/test_macro.xlsm \
  --csv-output-dir docs/examples/output-macro
excel2md docs/examples/test_macro.xlsm \
  --csv-markdown-enabled \
  --csv-output-dir docs/examples/output-macro
```

ソースから動かす場合は各コマンドの先頭に `uv run` を付ける。

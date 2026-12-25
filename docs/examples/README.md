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
├── output-default/                 # デフォルト設定 (CSV markdown + 画像抽出)
│   ├── test_standard_csv.md
│   └── test_standard_images/
├── output-markdown/                # 標準 Markdown モード (--no-csv-markdown-enabled)
│   └── test_standard.md
├── output-mermaid/                 # Mermaid 有効 (--mermaid-enabled)
│   └── test_mermaid_csv.md
├── output-design/                  # 設計書を標準 Markdown + Mermaid で変換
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

# 設計書（標準 Markdown + Mermaid）
excel2md docs/examples/test_design.xlsx \
  -o docs/examples/output-design/test_design.md \
  --no-csv-markdown-enabled --mermaid-enabled

# .xlsm 変換
excel2md docs/examples/test_macro.xlsm \
  --csv-output-dir docs/examples/output-macro
excel2md docs/examples/test_macro.xlsm \
  -o docs/examples/output-macro/test_macro.md \
  --no-csv-markdown-enabled
```

ソースから動かす場合は各コマンドの先頭に `uv run` を付ける。

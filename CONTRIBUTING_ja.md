# excel2md への貢献

[English](./CONTRIBUTING.md) | [日本語](./CONTRIBUTING_ja.md)

このドキュメントでは、プロジェクトへの貢献に関するガイドラインを説明します。

## 貢献の方法

### バグの報告

バグを発見した場合は、以下の情報を含めて GitHub で Issue を作成してください：

- 明確で説明的なタイトル
- 問題を再現する手順
- 期待される動作
- 実際の動作
- サンプルの Excel ファイル（可能であれば）
- excel2md と Python のバージョン
- オペレーティングシステム

### 機能改善の提案

機能改善の提案を歓迎します！以下の内容で Issue を作成してください：

- 明確で説明的なタイトル
- 提案する機能の詳細な説明
- ユースケースとメリット
- 関連する例やモックアップ

### プルリクエスト

1. **リポジトリをフォーク**し、`main` からブランチを作成（ユーザ名/日付YYYYMMDD-内容）
   ```bash
   git checkout -b user/20260105-fix-feature
   ```

2. 既存のコードベースの**コーディングスタイルに従う**
   - 意味のある変数名と関数名を使用
   - 複雑なロジックにはコメントを追加
   - PEP 8 スタイルガイドラインに従う

3. 変更に対する**テストを作成**
   ```bash
   # テストを実行
   uv run pytest tests

   # カバレッジ付きでテストを実行
   uv run pytest tests --cov=excel2md --cov-report=html
   ```

4. 必要に応じて**ドキュメントを更新**
   - ユーザー向けの変更は README.md を更新
   - 仕様の変更は spec.md を更新
   - 新機能を導入する場合は例を追加

5. 明確なコミットメッセージで**変更をコミット**
   ```bash
   git commit -m "Add feature: description of your changes"
   ```

6. **フォークにプッシュ**してプルリクエストを送信
   ```bash
   git push origin user/20260105-fix-feature
   ```

7. **レビューを待つ** - メンテナーが PR をレビューし、変更を依頼する場合があります

## 開発環境のセットアップ

### 前提条件

- Python 3.10 以上
- uv パッケージマネージャー

### インストール

```bash
# uv をインストール（未インストールの場合）
# 詳細: https://docs.astral.sh/uv/getting-started/installation/
curl -LsSf https://astral.sh/uv/install.sh | sh

# フォークをクローン
git clone https://github.com/YOUR-USERNAME/excel2md.git
cd excel2md

# 依存関係をインストール（テスト用依存関係を含む）
uv sync --extra test
```

### テストの実行

```bash
# すべてのテストを実行
uv run pytest tests

# 特定のテストファイルを実行
uv run pytest tests/test_csv_markdown.py

# カバレッジ付きで実行
uv run pytest tests --cov=excel2md --cov-report=html
```

### 静的解析

```bash
uv run --group lint ruff check
uv run --group lint mypy
```

### 変更のテスト

PR を送信する前に、以下を確認してください：

1. 既存のすべてのテストがパスすること
2. 新機能には新しいテストが追加されていること
3. コードカバレッジが維持または改善されていること
4. ツールがさまざまな Excel ファイルで正しく動作すること

## コーディングガイドライン

### Python スタイル

- PEP 8 スタイルガイドラインに従う
- 適切な場所で型ヒントを使用
- 最大行長: 100 文字（長い文字列については柔軟に対応）
- 意味のある変数名を使用

### ドキュメント

- すべてのパブリック関数とクラスに docstring を追加
- 明確で簡潔な言葉を使用
- 役立つ場合は docstring に例を含める

### コミットメッセージ

- 現在形を使用（「Added feature」ではなく「Add feature」）
- 命令形を使用（「Moves cursor to...」ではなく「Move cursor to...」）
- 最初の行は 72 文字以下に制限
- 関連する場合は Issue とプルリクエストを参照

例：
```
Add CSV markdown description exclusion option

- Add --csv-include-description flag
- Update tests for new option
- Update documentation

Closes #123
```

## バージョン管理

貢献する際は：
- `main` ブランチに焦点を当てる。過去リリースは専用ディレクトリを持たず、CHANGELOG.md と git のコミット履歴から参照できる
- 可能な限り後方互換性を維持する
- 破壊的変更は明確にドキュメント化する

## コードレビュープロセス

1. メンテナーがプルリクエストをレビューします
2. 変更の依頼や質問がある場合があります
3. 承認されると、PR がマージされます
4. 貢献はリリースノートで謝辞を記載します

## コミュニティガイドライン

- 敬意を持ち、包括的であること
- 建設的なフィードバックを提供すること
- 可能な場合は他の人を助けること

## ご質問

貢献についてご質問がある場合は、お気軽に：
- 「question」ラベルを付けて Issue を作成
- メンテナーに連絡
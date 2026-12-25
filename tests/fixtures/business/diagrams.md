# 変換結果: diagrams.xlsx

- 仕様バージョン: 2.3.0
- シート数: 5
- シート一覧: シーケンス図, 認証シーケンス, ER図, セルのフロー, ジョブフロー

---

## シーケンス図

### 受注登録のシーケンス

```mermaid
sequenceDiagram
  participant p1 as 利用者
  participant p2 as Web画面
  participant p3 as 受注API
  p1->>p2: 登録を押す
  p2->>p3: POST /orders
  p3-->>p2: 201 Created
  p2-->>p1: 完了を表示
```

---

## 認証シーケンス

### ログインのシーケンス

```mermaid
sequenceDiagram
  participant p1 as ブラウザ
  participant p2 as 認証サーバー
  p1->>p2: ID#59; パスワード
  p2->>p1: トークン #35;1
```

**図形**

- Y9: 期限は1時間

---

## ER図

### ER図

### Table 1

| 顧客 |
| --- |
| 顧客コード |
| 顧客名 |

### Table 2

| 受注 |
| --- |
| 受注番号 |
| 顧客コード |

```mermaid
flowchart TD
  _["顧客"]
  __2["受注"]
  _ ---|"1 : N"| __2
```

---

## セルのフロー

### 承認フロー

申請 一次承認 最終承認

```mermaid
flowchart TD
  _["申請"]
  __2["一次承認"]
  __3["最終承認"]
  __4["差戻し"]
  _ --> __2
  __2 --> __3
  __2 -->|"否認"| __4
```

差戻し

---

## ジョブフロー

### 夜間バッチ

```mermaid
flowchart TD
  _(["開始"])
  _JOB001[["受注集計<br/>JOB001"]]
  __2{"正常終了？"}
  __3["集計ファイル"]
  __4["エラー通知"]
  A(("A"))
  _ --> _JOB001
  _JOB001 --> __2
  __2 -->|"Yes"| __3
  __2 -->|"No"| __4
  __3 --> A
```

---

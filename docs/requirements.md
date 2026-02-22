# jtcdocsgen 要件定義

## 概要

Markdown (.md) ファイルを JTC風（日本の大企業風）の Excel 設計書・仕様書 (.xlsx) に変換する Python CLI ツール。

## 技術スタック

- Python 3.10+
- openpyxl: Excel生成
- python-frontmatter: YAMLメタデータ解析
- mistune 3.x: Markdown → AST変換
- Pillow: 表画像レンダリング・画像リサイズ
- ビルド: hatchling

## CLI仕様

```bash
python -m jtcdocsgen input.md -o output.xlsx
```

- `input`: 入力Markdownファイルパス（必須）
- `-o / --output`: 出力Excelファイルパス（デフォルト: `output.xlsx`）

## 入力仕様

### YAMLフロントマター

```yaml
---
title: "文書タイトル"
doc_number: "DOC-2026-001"
version: "1.0"
date: "2026-01-01"
author: "作成者名"
revisions:
  - version: "1.0"
    date: "2026-01-01"
    author: "作成者名"
    description: "初版作成"
---
```

### サポートするMarkdown要素

- 見出し (H1〜H6)
- 段落
- 箇条書きリスト（ネスト対応）
- 番号付きリスト（ネスト対応）
- テーブル
- コードブロック
- インラインコード
- 太字・斜体・取り消し線
- リンク
- 画像（ローカルファイル）
- 水平線
- ブロック引用

## 出力仕様

### Excel構成

生成される .xlsx ファイルは最低3シートで構成される。

#### シート1: 表紙

- シート名: `表紙`
- 文書タイトル、文書番号、版数、日付、作成者を配置

#### シート2: 改訂履歴

- シート名: `改訂履歴`
- テーブル形式: 版数 | 日付 | 作成者 | 変更内容
- YAMLフロントマターの `revisions` から生成

#### シート3: 本文

- シート名: `本文`
- Markdownの本文をAST変換してセルに書き込む
- 12列グリッド (A〜L)

#### 追加シート: 表N

- Markdownのテーブルごとに別シート（`表1`, `表2`, ...）を作成
- 本文シートにはテーブル画像（Pillowで描画したPNG）を埋め込む

### レイアウト要件

#### 統一サイズ

- 全列幅: 均一 (7.75)
- 全行高: 均一 (18.0pt)
- フォントサイズ: 全て10pt（見出し含む）
- セル結合: なし

#### テキスト配置

- 全セル: 左揃え・上揃え
- テキスト折り返し: セル内折り返しなし（`wrap_text=False`）
- 長文は文字幅を考慮して複数行に分割（全角=2, 半角=1, 1行80半角文字相当）
- 分割されたテキストは下の行に続けて書き込み、隣接する空セルに視覚的にオーバーフロー

#### ページ設定

- 用紙サイズ: A4 縦
- ページ幅に合わせる (`fitToWidth=1`)
- 余白: 左右0.7インチ、上下0.75インチ

#### 自動改ページ

以下の要素がページをまたぐ場合、直前で改ページを挿入:

- 見出し（見出し + 数行分の内容が残りに収まらない場合）
- 表（ラベル + 表画像が収まらない場合）
- 図（ラベル + 画像が収まらない場合）
- コードブロック（全体が収まらない場合）

### 自動採番

- 章番号: 見出しレベルに応じて `1`, `1.1`, `1.1.1` 等を自動生成し、A列に記述
- 表番号: `表1`, `表2`, ... を表画像の直前に自動記述
- 図番号: `図1`, `図2`, ... を画像の直前に自動記述

### テーブル処理

- テーブルは別シートにフォーマット済みで作成（ヘッダー行グレー背景、罫線付き）
- Pillowで表をPNG画像としてレンダリング
- 本文シートに画像として挿入
- 画像の行数計算: `pixel / 1.2 / 15`

### 画像処理

- ローカル画像ファイルをExcelに埋め込み
- 最大幅600px、最大高さ400pxにリサイズ
- 画像の行数計算: `pixel / 1.2 / 15`
- URLリンク画像はプレースホルダーテキスト `[画像: alt]` で代替

### フォント

- 本文・見出し: 游ゴシック 10pt
- 見出し: 太字（H5は太字+斜体、H6は斜体のみ）
- コード: MS ゴシック 9pt
- インラインコード: MS ゴシック、赤色 (#C7254E)
- リンク: 青色 (#0563C1)、下線付き

### セル装飾

- 本文シート: 背景色・罫線なし（プレーンテキストのみ）
- 表シート: ヘッダー行グレー背景 (#D9D9D9)、全セル罫線

## プロジェクト構成

```
jtcdocsgen/
├── pyproject.toml
├── docs/
│   └── requirements.md
├── tests/
│   ├── fixtures/
│   │   ├── sample.md
│   │   └── test_image.png
│   ├── test_parser.py
│   └── test_integration.py
└── src/
    └── jtcdocsgen/
        ├── __init__.py
        ├── __main__.py
        ├── cli.py
        ├── parser.py
        ├── models.py
        ├── renderer.py
        ├── config.py
        ├── styles.py
        └── sheets/
            ├── __init__.py
            ├── cover.py
            ├── revision.py
            ├── content.py
            └── table_image.py
```

## データフロー

```
Markdown (.md)
  → python-frontmatter → メタデータ dict + Markdown本文
  → mistune (AST mode) → ASTトークンリスト
  → models.Document にまとめる
  → renderer.ExcelRenderer
      → sheets/cover.py       → 表紙シート
      → sheets/revision.py    → 改訂履歴シート
      → sheets/content.py     → 本文シート
      → sheets/table_image.py → 表画像生成 (Pillow)
  → .xlsx ファイル出力
```

## テスト

- `test_parser.py`: Markdownパース (8テスト)
  - フロントマター解析、AST構造の検証
- `test_integration.py`: エンドツーエンド生成 (11テスト)
  - 表紙・改訂履歴・本文の各シート検証
  - テーブル別シート生成、画像埋め込み、番号自動記述

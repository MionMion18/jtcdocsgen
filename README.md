# jtcdocsgen

Markdown (.md) を JTC風（日本の大企業風）Excel 設計書 (.xlsx) に変換する CLI ツール。

## インストール

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .
```

## 使い方

```bash
python -m jtcdocsgen input.md -o output.xlsx
```

## 入力形式

YAMLフロントマター付きのMarkdownファイル:

```markdown
---
title: "サンプルシステム 基本設計書"
doc_number: "DOC-2026-001"
version: "1.0"
date: "2026-01-01"
author: "山田太郎"
revisions:
  - version: "1.0"
    date: "2026-01-01"
    author: "山田太郎"
    description: "初版作成"
---

# システム概要

本文書は...
```

### サポートするMarkdown要素

見出し (H1-H6) / 段落 / 箇条書き・番号付きリスト (ネスト対応) / テーブル / コードブロック / インラインコード / 太字・斜体・取り消し線 / リンク / 画像 / 水平線 / ブロック引用

## 出力

3シート + テーブルシートの Excel ファイルを生成:

| シート | 内容 |
|--------|------|
| 表紙 | タイトル、文書番号、版数、日付、作成者 |
| 改訂履歴 | 版数・日付・作成者・変更内容の一覧 |
| 本文 | Markdownの本文（章番号・表番号・図番号を自動採番） |
| 表N | テーブルごとの別シート（本文には画像として挿入） |

## 技術スタック

- Python 3.10+
- [openpyxl](https://openpyxl.readthedocs.io/) - Excel生成
- [python-frontmatter](https://python-frontmatter.readthedocs.io/) - YAMLメタデータ解析
- [mistune](https://mistune.readthedocs.io/) 3.x - Markdown → AST変換
- [Pillow](https://pillow.readthedocs.io/) - 表画像レンダリング・画像リサイズ

## テスト

```bash
pip install pytest
pytest
```

## ライセンス

MIT

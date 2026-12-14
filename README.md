# HandyConvert（仮称）

HTML・Word・Excel・PowerPoint・PDF などの文書を、**Markdown に変換する** Handy シリーズ第 6 弾（開発中。名称は未定）。

## 方針

- **落としたもの・推測したものを、黙って通さない。** 変換結果と一緒に「注意」を必ず出す。
- **文字を作らない。** 原文にある文字だけを並べる（見た目が同じ別の文字コード＝康熙部首だけは、同じ形の漢字に直し、数を知らせる）。
- **空の結果を成功扱いにしない。** 文字の層が無い PDF（スキャン）は、OCR が必要と言って止まる。
- **OCR は入れない。** OCR で文字を埋め込んだ PDF を受け取る（外付けのツールで前処理する）。

## 対応（第 1 段階）

| 形式 | 拡張子 |
| --- | --- |
| HTML | .html .htm .xhtml |
| Word | .docx |
| Excel | .xlsx .xlsm |
| PowerPoint | .pptx |
| PDF（文字の層があるもの） | .pdf |
| 表・JSON・Jupyter・テキスト | .csv .tsv .json .ipynb .txt .md |

## 使い方（コマンドライン）

```
python convert_cli.py 報告書.docx 議事.pdf -o 出力フォルダ
```

出力は `<名前>.md` と、画像があれば `<名前>_images\`。同名があれば上書きしない（`--force`）。

## 試験

```
python -m pytest -q
```

## 既知の限界

- PDF の表は復元しない（文字が読む順に並ぶ。表らしい並びのあるページは知らせる）。
- PDF の見出し・段落は、文字の大きさと位置からの推測。
- Excel のグラフ・PowerPoint のグラフは変換しない（数を知らせる）。

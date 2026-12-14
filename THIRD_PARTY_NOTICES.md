# 使っている部品とライセンス

Handy Convert は、次の部品を使っています。いずれも、配布・同梱が認められた条件のものです。

| 部品 | 用途 | ライセンス |
| --- | --- | --- |
| Python / pywebview | 実行環境・画面 | PSF / BSD-3-Clause |
| Handy Core | 共通部品（ダイアログ・設定など） | MIT |
| Beautiful Soup 4 | HTML の読み取り | MIT |
| lxml | HTML の解析 | BSD-3-Clause |
| markdownify | HTML → Markdown | MIT |
| mammoth | Word（.docx）→ HTML | BSD-2-Clause |
| openpyxl | Excel（.xlsx）の読み取り | MIT |
| python-pptx | PowerPoint（.pptx）の読み取り | MIT |
| pdfminer.six | PDF の文字と罫線の読み取り | MIT |
| chardet | 文字コードの推定 | 0BSD |
| olefile | Outlook のメール（.msg）の読み取り | BSD-2-Clause |
| Pillow | 画像の扱い（python-pptx が使う） | MIT-CMYK（HPND） |

同梱しないもの（任意）: **LibreOffice**（MPL-2.0 ほか）。旧 Office（.doc .xls .ppt）を読むときだけ、利用者が別に用意した LibreOffice Portable を、外部のプログラムとして呼び出します。このアプリには含めていません。

各部品のライセンス全文は、それぞれの配布元にあります。

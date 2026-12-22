# Handy Convert — 文書を Markdown に変換する Windows アプリ

Windows 11 向けの、**文書を Markdown に変換する**アプリです。HTML・Word・Excel・PowerPoint・PDF などの文書と、AI チャットなどでコピーした文章を、Markdown にします。変換で落としたもの・推測したもの・崩れそうな箇所は、**「注意」として必ず知らせます**。

Python と pywebview で作り（Microsoft Edge の WebView2 の中で動きます）、ふだんはネットワークに接続しません。

![Handy Convert の画面（PDF の表を Markdown に変換）](docs/images/HandyConvert-result.png)

姉妹アプリ: [Handy Markdown Editor](https://github.com/prismpepe/handy-markdown-editor)・[Handy Markdown Viewer](https://github.com/prismpepe/handy-markdown-viewer)・[Handy Chart](https://github.com/prismpepe/handy-chart)・[Handy Diagram](https://github.com/prismpepe/handy-diagram)・[Handy Math](https://github.com/prismpepe/handy-math)。

## 方針

- **落としたもの・推測したものを、黙って通さない。** 変換結果と一緒に「注意」を必ず出す。
- **文字を作らない。** 原文にある文字だけを並べる（見た目が同じ別の文字コード＝康熙部首だけは、同じ形の漢字に直し、数を知らせる）。
- **空の結果を成功扱いにしない。** 文字の層が無い PDF（スキャン）は、OCR が必要と言って止まる。
- **OCR は入れない。** OCR で文字を埋め込んだ PDF を受け取る（外付けのツールで前処理する）。
- **元のファイルは書き換えない。** 同名の出力は、既定で別の名前にする。**クリップボードも、操作なしに書き換えない。**

## 主な機能

上のタブで、2 つの画面を切り替えます。

### ファイル・フォルダー／ドロップ

文書を、複数のファイルでも、フォルダーでも、まとめて変換します。「ファイル・フォルダー」タブでは、選んだもの（元の場所が分かるので、原本へのリンクが付きます）を、「ドロップ」タブでは、Outlook のメールなどをドロップして（リンクは付きません）、変換します。

| 形式 | 拡張子 |
| --- | --- |
| HTML | .html .htm .xhtml |
| MHTML（ブラウザーの「単一ファイルで保存」） | .mhtml .mht |
| Word | .docx |
| Excel | .xlsx .xlsm |
| PowerPoint | .pptx |
| メール | .eml .msg（添付ファイルは原本を取り出してリンク。設定で、添付も Markdown に。Outlook からのドロップも可） |
| zip | .zip（中の文書を順に Markdown にし、最上位の .md は目次。入れ子は 2 段まで（1〜3 段）） |
| 旧 Office（LibreOffice Portable で新形式へ変換してから読む） | .doc .xls .ppt |
| PDF（文字の層があるもの） | .pdf |
| 表・JSON・Jupyter・テキスト | .csv .tsv .json .ipynb .txt .md |

- 保存先は「元のファイルと同じ場所」か、指定のフォルダー。同じ名前があるときは「別の名前で保存する（既定）」「上書きする」「飛ばす」から選べます。**既定では、既存のファイルを上書きしません。**
- 変換した文書を一覧から選ぶと、Markdown と**注意**が出ます。「Markdown をコピー」「Markdown を開く」「場所を開く」で、そのまま使えます。
- 画像だけのスキャン PDF は、理由を示して失敗にします（OCR で文字を埋め込んだ PDF にしてから開く）。1 件の失敗で、全体は止まりません。

![スキャン PDF は、理由を示して失敗にする](docs/images/HandyConvert-ocr.png)

- `.md` `.txt` は、箇条書きの記号（`*` `+` `・` `•` `●`）を `-` にそろえられます（既定でオン。コードブロックの中は触りません）。

![箇条書きの記号をそろえた例](docs/images/HandyConvert-bullets.png)

- メール（`.eml` / Outlook の `.msg`）は、件名・差出人・宛先・日時と本文（書式つきの HTML があればそれ）を Markdown にします。添付ファイルは変換せず、原本を「名前_attachments」へ取り出してリンクします。実行形式は取り出さず、外部の画像は取りに行きません。

![メールを Markdown に変換した例](docs/images/HandyConvert-mail.png)

- **zip** も変換できます。最上位の `.md` は、中身の**目次**（場所・種類・変換結果・状態）で、中の文書の変換結果は「名前_files」に、zip の中の構成のまま置きます。変換できなかったもの（スキャン PDF・対象外の形式）は、原本を置いてリンクし、実行できる形式（`.exe` など）は取り出しません。zip の中の zip は、既定で 2 段まで（1〜3 段）開きます。メールの添付も、設定で Markdown にできます（zip の中も）。
- **注意**（落とした・推測した・崩れうるところ）は、画面だけでなく、変換後の Markdown に HTML のコメントとして残ります（表示されず、検索の対象にもなりません）。メールは添付の一覧の直下、zip は目次の表の直下、単独の文書は最初の見出しの直後です。
- **出典**（元の名前・フルパス・種類・変換の日時。メール・zip の中は入れ物の名前も）は、変換後の Markdown の**先頭**に、HTML のコメントで書きます（表示されません）。Handy Index が、元の文書へ戻るのに使います。元のフルパスに利用者名などが入るので、「出典に、元のフルパスを書かない」で、省けます。

![zip を目次にした例](docs/images/HandyConvert-zip.png)

### クリップボードから変換

AI チャットなどでコピーした内容を、**Ctrl+V** で貼り付けて、Markdown に整えます（ファイルにしなくても使えます）。

![クリップボードから変換](docs/images/HandyConvert-clipboard-result.png)

- テキストが Markdown に見えるときは、**箇条書きの記号を `-` にそろえる**だけです（コードブロックの中は触りません）。
- 範囲選択でコピーした Web ページ（AI チャットの画面など）は、HTML から Markdown を作ります（見出し・箇条書き・表・太字）。判定が外れたときは「貼り付けの扱い」で切り替えられます。
- 表題（先頭に `# 表題`）とファイル名を指定して、`.md` に保存できます。保存したファイルは、アプリから開けます。
- 「Markdown をコピー」を押したときだけ、クリップボードに入れます。「自動でコピーする」は、選んだときだけ働きます（既定はオフ）。

### 旧 Office 形式について

直接読める部品が無いので、LibreOffice Portable で .docx / .xlsx / .pptx に変換してから読みます（元のファイルは書き換えません）。LibreOffice は同梱していません。`<ドライブ>:\LibreOfficePortable\App\libreoffice\program\soffice.exe` を、変換するファイルのドライブ → カレント → アプリのあるドライブ → C: → 残りの全ドライブの順に探します（PATH は使いません。環境変数 `HANDY_SOFFICE` で直接指定も可）。見つからないときは、置き場所と「新形式で保存し直す」案内を出して失敗にします。変換した旨は「注意」に出ます。

![旧形式の Excel](docs/images/HandyConvert-legacy.png)

## 使う

実行ファイル（`HandyConvert.exe`）を起動します。インストールは不要です。動作環境は、Windows 11 と Microsoft Edge WebView2 ランタイム（Windows 11 には標準で入っています）です。

> 初めて起動するとき（版を入れ替えたあとも）は、画面が出るまで 10 秒ほどかかることがあります。新しい実行ファイルを、Windows のセキュリティ機能が検査するためで、2 回目からは 2 秒ほどで開きます。

使い方は[取扱説明書](docs/取扱説明書.md)、仕様は[簡易仕様書](docs/簡易仕様書.md)、変更点は[更新履歴](docs/更新履歴.md)を見てください。

コマンドラインでも使えます（ソースから）。

```
python convert_cli.py 報告書.docx 議事.pdf -o 出力フォルダ
```

出力は `<名前>.md` と、画像があれば `<名前>_images\`。同名があれば上書きしない（`--force`）。

## 既知の限界

- **PDF の表は、罫線がベクターで描かれているものだけ**復元する（Word や Web ページから作った PDF の多く）。罫線を格子に組み、マスに文字を入れる。結合したマスは、左上に文字を入れて残りを空欄にし、知らせる。ページをまたぐ表は、ページごとの表になる。
- **罫線のない表（OCR で文字を埋め込んだ PDF を含む）は、文字の位置と空白からの推測**で組む。2 字以上の空白や、離れて並ぶ文字をセルの区切りとし、列は文字の位置の投影で決める。**自信のないものは表にしない**（位置がそろわない・空欄だらけ・段組の文章に見えるもの）。組んだ数は注意に出す。OCR の文字の層そのものの並びが乱れていると、表にならない、または行のずれた表になりうる。元の PDF と見比べること。
- 画像の罫線（スキャンの表の線）は読まない。
- PDF の見出し・段落は、文字の大きさと位置からの推測。
- **PDF の変換には限界がある（スキャンした PDF だけでなく、文字のある PDF も）。** PDF には、見出し・段落・表・読む順が書かれていないので、文字の大きさと位置からの推測になる。構造のしっかりした PDF（Word などから書き出したもの）を用意するのがよい。元の Word などがあれば、そちらを変換する。
- **PDF の文字の並びは、作り方に左右される。** ブロックの順がばらばらに保存された PDF などは、読む順と合わないことがある（画像からブロックの構造を読み取って並べ直すことはしない。文字は落とさない）。重ね打ち（疑似太字・影つき）の文字は 1 つにし、重ね打ちのあるページに限って、行を上から下に並べ直す。直したことは、注意に出す。
- Excel のグラフ・PowerPoint のグラフは変換しない（数を知らせる）。
- 貼り付けた内容の画像は、文字だけの Markdown にできないので省く（注意に出す）。

## 作る（開発者向け）

共通部品の [Handy Core](https://github.com/prismpepe/handy-core) を、このフォルダーの隣（`..\HandyCore`）に置きます。

```powershell
.\build.cmd                                              # dist\HandyConvert.exe
.\.venv\Scripts\python -m pytest -q                      # 変換の試験
.\.venv\Scripts\python tests\gui_check.py                # 実際の画面での確認
.\.venv\Scripts\python tools\make_release.py             # 配布用 zip
```

- `converter.py`: 中核（画面に依存しない）。`conv_*.py`: 形式ごとの変換。`conv_paste.py`: 貼り付けの整形。
- `handy_convert.py`: アプリ本体（ウィンドウ・ファイル一覧・設定）。`ui.html`: 画面。

## ライセンス

MIT。同梱するライブラリは `THIRD_PARTY_NOTICES.md` を見てください。

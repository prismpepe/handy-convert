# Handy Convert — いろいろな文書を Markdown にする

Windows 11 用のアプリです。Word・Excel・PowerPoint・PDF・メールなどの文書や、コピーした文章を、Markdown にします。
うまく変換できなかったところは、「注意」として知らせます。

- ふだんはインターネットに接続しません。
- 元の文書は書き換えません。

![Handy Convert の画面](docs/images/HandyConvert-result.png)

## できること

- 文書を、まとめて、フォルダーごと変換する（目次も作れます）
- メールと添付ファイル、zip も変換する
- 変換した文書から、元のファイルを開くリンクを付ける
- AI チャットなどでコピーした文章を、貼り付けて整える

![クリップボードから変換](docs/images/HandyConvert-clipboard-result.png)

**PDF は、完全には変換できません。** 紙をスキャンした PDF は、先に文字認識（OCR）をしてください。

## 使い方

1. [Releases](https://github.com/prismpepe/handy-convert/releases) から `HandyConvert.exe` を取得して開きます（インストール不要）。
2. 文書を選んで、「変換する」を押します。

くわしくは [使い方の説明書](docs/取扱説明書.md) を見てください。変更点は [更新履歴](docs/更新履歴.md)、仕様は [簡易仕様書](docs/簡易仕様書.md) です。

アンインストールは、`HandyConvert.exe` と `%APPDATA%\HandyConvert` フォルダーを削除するだけです。

## 姉妹アプリ

[Handy Index](https://github.com/prismpepe/handy-index)（変換した文書を、まとめて検索する）・[Handy Markdown Viewer](https://github.com/prismpepe/handy-markdown-viewer)・[Handy Markdown Editor](https://github.com/prismpepe/handy-markdown-editor)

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

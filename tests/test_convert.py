"""形式ごとの変換。試験用の文書は、その場で作る。"""
import io
import json
import os

import pytest

import conftest
from converter import ConvertError, NeedsOcr, Unsupported, convert, SUPPORTED


def write(tmp_path, name, data):
    p = tmp_path / name
    p.write_bytes(data if isinstance(data, bytes) else data.encode("utf-8"))
    return str(p)


# ---------- 共通 ----------

def test_対応外の形式は断る(tmp_path):
    with pytest.raises(Unsupported) as e:
        convert(write(tmp_path, "a.xyz", "x"))
    assert ".xyz" in str(e.value)


def test_無いファイルは断る(tmp_path):
    with pytest.raises(ConvertError):
        convert(str(tmp_path / "nai.docx"))


def test_壊れたファイルは読めなかったと分かる文面で断る(tmp_path):
    with pytest.raises(ConvertError) as e:
        convert(write(tmp_path, "a.docx", b"PK this is not a zip"))
    assert "読み取れませんでした" in str(e.value)


# ---------- テキスト・表・JSON ----------

def test_CSVはCP932でも読め_表になる_縦棒と改行は壊さない(tmp_path):
    csv_text = '名前,備考\n山田,"a|b\n2行目"\n'
    r = convert(write(tmp_path, "a.csv", csv_text.encode("cp932")), notes=False)
    lines = r.markdown.splitlines()
    assert lines[0] == "| 名前 | 備考 |"
    assert lines[1] == "| --- | --- |"
    assert lines[2] == "| 山田 | a\\|b<br>2行目 |"


def test_TSVは区切りがタブ(tmp_path):
    r = convert(write(tmp_path, "a.tsv", "a\tb\n1\t2\n"))
    assert "| a | b |" in r.markdown and "| 1 | 2 |" in r.markdown


def test_JSONは整形して囲む_日本語は読める形のまま(tmp_path):
    r = convert(write(tmp_path, "a.json", '{"名前":"山田"}'))
    assert r.markdown.startswith("```json") and '"名前": "山田"' in r.markdown


def test_壊れたJSONは行と桁を示す(tmp_path):
    with pytest.raises(ConvertError) as e:
        convert(write(tmp_path, "a.json", '{"a": }'))
    assert "1 行" in str(e.value)


def test_本文に囲みの記号があっても壊れない(tmp_path):
    r = convert(write(tmp_path, "a.json", json.dumps({"x": "```"})))
    assert r.markdown.startswith("````json")


def test_ipynbはセルと出力と画像(tmp_path):
    import base64
    nb = {"cells": [
        {"cell_type": "markdown", "source": ["# 題"]},
        {"cell_type": "code", "source": ["print(1)"], "outputs": [
            {"output_type": "stream", "text": ["1\n"]},
            {"output_type": "display_data", "data": {"image/png": base64.b64encode(conftest.png_bytes()).decode()}}]},
    ], "metadata": {"language_info": {"name": "python"}}}
    r = convert(write(tmp_path, "n.ipynb", json.dumps(nb)))
    assert "# 題" in r.markdown and "```python\nprint(1)\n```" in r.markdown
    assert list(r.images) == ["n_images/image-001.png"]
    assert "![出力画像](n_images/image-001.png)" in r.markdown


# ---------- HTML ----------

HTML = """<html><head><meta charset="utf-8"><title>t</title><style>p{}</style>
<script>alert(1)</script></head><body>
<nav>メニュー</nav><main><h1>見出し</h1><p>本文<b>太</b>です。<a href="https://e.com/">リンク</a></p>
<ul><li>一</li><li>二</li></ul>
<table><tr><th>列A</th><th>列B</th></tr><tr><td>1</td><td>a|b</td></tr></table>
<img src="https://e.com/x.png"></main><footer>著作権</footer></body></html>"""


def test_HTMLは見出し_リンク_箇条書き_表になり_scriptは捨てる(tmp_path):
    r = convert(write(tmp_path, "a.html", HTML))
    md = r.markdown
    assert "# 見出し" in md and "**太**" in md and "[リンク](https://e.com/)" in md
    assert "- 一" in md and "| 列A | 列B |" in md and "a|b" in md
    assert "alert" not in md and "p{}" not in md


def test_HTMLは全体を変換したと知らせ_本文だけも選べる(tmp_path):
    p = write(tmp_path, "a.html", HTML)
    full = convert(p)
    assert "メニュー" in full.markdown and any("nav" in w for w in full.warnings)
    main = convert(p, main_only=True)
    assert "メニュー" not in main.markdown and "著作権" not in main.markdown and "見出し" in main.markdown


def test_HTMLの外部画像はURLのまま_知らせる(tmp_path):
    r = convert(write(tmp_path, "a.html", HTML))
    assert "![画像](https://e.com/x.png)" in r.markdown
    assert any("外部の画像 1 点" in w for w in r.warnings)


def test_HTMLの埋め込み画像は取り出して相対パスにする(tmp_path):
    import base64
    b64 = base64.b64encode(conftest.png_bytes()).decode()
    r = convert(write(tmp_path, "a.html", '<p>x</p><img src="data:image/png;base64,%s" alt="図">' % b64))
    assert "![図](a_images/image-001.png)" in r.markdown
    assert r.images["a_images/image-001.png"] == conftest.png_bytes()


def test_HTMLの結合したマスは崩れうると知らせる(tmp_path):
    r = convert(write(tmp_path, "a.html", '<table><tr><td colspan="2">x</td></tr></table>'))
    assert any("結合" in w for w in r.warnings)


def test_HTMLはmetaの文字コードに従う(tmp_path):
    data = '<meta charset="shift_jis"><p>日本語の本文です</p>'.encode("cp932")
    assert "日本語の本文です" in convert(write(tmp_path, "a.html", data)).markdown


# ---------- Word ----------

def test_Wordは見出し_太字_箇条書き_表_画像(tmp_path, png):
    import docx
    d = docx.Document()
    d.add_heading("第1章", 1)
    d.add_heading("節", 2)
    p = d.add_paragraph("本文の")
    p.add_run("強調").bold = True
    d.add_paragraph("項目A", style="List Bullet")
    t = d.add_table(rows=2, cols=2)
    for i, v in enumerate(["見出し1", "見出し2", "x", "y"]):
        t.cell(i // 2, i % 2).text = v
    d.add_picture(png)
    path = str(tmp_path / "w.docx")
    d.save(path)
    r = convert(path)
    md = r.markdown
    assert "# 第1章" in md and "## 節" in md and "**強調**" in md and "- 項目A" in md
    assert "| 見出し1 | 見出し2 |" in md and "| x | y |" in md
    assert list(r.images) == ["w_images/image-001.png"] and "w_images/image-001.png" in md


def test_Wordで本文が無ければ知らせる(tmp_path):
    import docx
    path = str(tmp_path / "e.docx")
    docx.Document().save(path)
    assert any("本文が見つかりません" in w for w in convert(path).warnings)


# ---------- Excel ----------

def test_Excelはシートごとに見出しと表_日付と整数を読める形に(tmp_path):
    import datetime
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "売上"
    ws.append(["日付", "金額", "備考"])
    ws.append([datetime.date(2026, 12, 14), 1500.0, "a|b"])
    ws.append([None, None, None])
    wb.create_sheet("隠し").sheet_state = "hidden"
    wb.create_sheet("空")
    path = str(tmp_path / "x.xlsx")
    wb.save(path)
    r = convert(path, notes=False)
    assert "## 売上" in r.markdown and "| 2026-12-14 | 1500 | a\\|b |" in r.markdown
    assert "（空のシートです）" in r.markdown
    assert "隠し" not in r.markdown and any("隠し" in w for w in r.warnings)


def test_Excelの結合セルと未計算の数式を知らせる(tmp_path):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "a", "b"
    ws["A2"] = "=1+1"          # 保存しただけでは計算結果が入らない
    ws.merge_cells("A3:B3")
    path = str(tmp_path / "x.xlsx")
    wb.save(path)
    r = convert(path)
    assert any("結合" in w for w in r.warnings)
    assert any("計算結果が保存されていない数式が 1 か所" in w for w in r.warnings)


# ---------- PowerPoint ----------

def test_PowerPointはスライドごとにタイトル_箇条書き_表_メモ(tmp_path, png):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "概要"
    tf = s.placeholders[1].text_frame
    tf.text = "一つ目"
    p = tf.add_paragraph()
    p.text = "入れ子"
    p.level = 1
    s.notes_slide.notes_text_frame.text = "ここで話す"
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = "表と画像"
    tbl = s2.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(4), Inches(1)).table
    for i, v in enumerate(["A", "B", "1", "2"]):
        tbl.cell(i // 2, i % 2).text = v
    s2.shapes.add_picture(png, Inches(1), Inches(4))
    path = str(tmp_path / "p.pptx")
    prs.save(path)
    r = convert(path)
    md = r.markdown
    assert "## 1. 概要" in md and "- 一つ目" in md and "  - 入れ子" in md
    assert "> 発表者メモ:\n> ここで話す" in md
    assert "## 2. 表と画像" in md and "| A | B |" in md
    assert list(r.images) == ["p_images/image-001.png"]


# ---------- PDF ----------

def make_pdf(path, pages, image=None):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfgen import canvas
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
    c = canvas.Canvas(path, pagesize=A4)
    w, h = A4
    for i, lines in enumerate(pages):
        if image:
            c.drawImage(image, 100, 400)
        for size, y, text in lines:
            c.setFont("HeiseiKakuGo-W5", size)
            c.drawString(60, y, text)
        c.showPage()
    c.save()


def test_PDFは大きい字を見出しにし_行を段落にまとめ_ページ印を入れる(tmp_path):
    path = str(tmp_path / "t.pdf")
    make_pdf(path, [[(20, 780, "第一章 はじめに"),
                     (11, 740, "これは本文の一行目です。"),
                     (11, 726, "二行目は同じ段落に続きます。"),
                     (11, 690, "・箇条書きの項目")]])
    md = convert(path).markdown
    assert "<!-- ページ 1 -->" in md
    assert "# 第一章 はじめに" in md
    assert "これは本文の一行目です。二行目は同じ段落に続きます。" in md
    assert "- 箇条書きの項目" in md


def test_PDFで全ページに繰り返す上下の行は省き_数を知らせる(tmp_path):
    path = str(tmp_path / "t.pdf")
    pages = [[(9, 30, "- %d -" % (i + 1)), (11, 700, "本文その%d" % (i + 1))] for i in range(4)]
    make_pdf(path, pages)
    r = convert(path)
    assert "本文その1" in r.markdown and "本文その4" in r.markdown and "- 1 -" not in r.markdown
    assert any("4 行を省きました" in w for w in r.warnings)


def test_スキャンPDFは空の結果にせずOCRが要ると止める(tmp_path, png):
    path = str(tmp_path / "scan.pdf")
    make_pdf(path, [[]], image=png)
    with pytest.raises(NeedsOcr) as e:
        convert(path)
    assert "OCR" in str(e.value)


def test_一部のページだけ文字が無ければ知らせる(tmp_path):
    path = str(tmp_path / "t.pdf")
    make_pdf(path, [[(11, 700, "一ページ目の本文")], [], [(11, 700, "三ページ目の本文")]])
    r = convert(path)
    assert any("2 ページ" in w for w in r.warnings)
    assert "<!-- ページ 2（文字なし） -->" in r.markdown


def test_PDFの康熙部首は通常の漢字へ直し_数を知らせる(tmp_path):
    from conv_pdf import fix_radicals
    assert fix_radicals("⾨⽇⽅⼈") == ("門日方人", 4)
    # 全角英数・㈱ などは、部首ではないので変えない
    assert fix_radicals("ＡＢ㈱") == ("ＡＢ㈱", 0)
    path = str(tmp_path / "t.pdf")
    make_pdf(path, [[(11, 700, "本\u2f2f文")]])        # ⼯ ではなく U+2F2F（⼯の隣の部首）
    r = convert(path)
    assert "\u2f2f" not in r.markdown


def test_PDFは行間が広くても同じ段落の行をつなぎ_番号つきの項目で切る(tmp_path):
    path = str(tmp_path / "t.pdf")
    make_pdf(path, [[(11, 760, "1. 一つ目の項目は長くて、"), (11, 738, "次の行へ続きます。"),
                     (11, 716, "2. 二つ目の項目です。"),
                     (11, 660, "別の段落の本文です。")]])      # 22pt 間隔が「典型的な行間」、44pt は段落の切れ目
    md = convert(path).markdown
    assert "1. 一つ目の項目は長くて、次の行へ続きます。\n2. 二つ目の項目です。" in md
    assert "\n\n別の段落の本文です。" in md


def test_PDFで文字の大きさが何種類もばらつくときは見出しを作らず知らせる(tmp_path):
    path = str(tmp_path / "t.pdf")
    # OCR で文字を埋めた PDF のように、行ごとに大きさが違う
    lines = [(9 + i * 0.7, 780 - i * 24, "行%d の文字列です" % i) for i in range(20)]
    make_pdf(path, [lines])
    r = convert(path)
    assert not any(ln.startswith("#") for ln in r.markdown.splitlines())
    assert any("見出しは作りませんでした" in w for w in r.warnings)


# ---------- PDF の罫線のある表 ----------

def make_table_pdf(path, build):
    """build(c) で自由に描く。日本語のフォントを使う。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfgen import canvas
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
    c = canvas.Canvas(path, pagesize=A4)
    c.setFont("HeiseiKakuGo-W5", 11)
    build(c)
    c.showPage()
    c.save()


def grid(c, xs, ys):
    for y in ys:
        c.line(xs[0], y, xs[-1], y)
    for x in xs:
        c.line(x, ys[0], x, ys[-1])


def test_PDFの罫線のある表はMarkdownの表になり_前後の文は読む順に残る(tmp_path):
    def build(c):
        c.drawString(60, 790, "表の前の文です。")
        xs, ys = [60, 200, 340], [760, 730, 700, 670]
        grid(c, xs, ys)
        for r, row in enumerate([["区分", "内容"], ["本則", "第1条"], ["細則", "第2条"]]):
            for k, t in enumerate(row):
                c.drawString(xs[k] + 6, ys[r] - 20, t)
        c.drawString(60, 640, "表のあとの文です。")
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    r = convert(path)
    md = r.markdown
    assert "| 区分 | 内容 |\n| --- | --- |\n| 本則 | 第1条 |\n| 細則 | 第2条 |" in md
    assert md.index("表の前の文です。") < md.index("| 区分 |") < md.index("表のあとの文です。")
    assert any("罫線のある表 1 個" in w for w in r.warnings)
    assert not any("罫線のない表" in w for w in r.warnings)


def test_PDFの結合したマスは左上に文字を入れ_知らせる(tmp_path):
    def build(c):
        xs, ys = [60, 200, 340], [760, 730, 700, 670]
        for y in ys:
            c.line(xs[0], y, xs[-1], y)
        c.line(60, 760, 60, 670)
        c.line(340, 760, 340, 670)
        c.line(200, 730, 200, 670)         # 1 行目は、中央の縦線が無い＝2 列にまたがる
        c.drawString(70, 740, "全体の見出し")
        for k, t in enumerate(["左", "右"]):
            c.drawString(xs[k] + 6, 710, t)
            c.drawString(xs[k] + 6, 680, t + "2")
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    r = convert(path)
    assert "| 全体の見出し |  |" in r.markdown
    assert "| 左 | 右 |" in r.markdown
    assert any("結合したマスが 1 か所" in w for w in r.warnings)


def test_PDFの1ページの2つの表は別々の表になる_枠が1つだけのものは表にしない(tmp_path):
    def build(c):
        grid(c, [60, 160, 260], [780, 750, 720])
        c.drawString(66, 760, "A1"); c.drawString(166, 760, "B1")
        c.drawString(66, 730, "A2"); c.drawString(166, 730, "B2")
        grid(c, [60, 160, 260], [600, 570, 540])
        c.drawString(66, 580, "C1"); c.drawString(166, 580, "D1")
        c.drawString(66, 550, "C2"); c.drawString(166, 550, "D2")
        c.rect(60, 400, 200, 40)                 # 枠 1 つ＝表ではない
        c.drawString(70, 415, "囲みの中の文")
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    r = convert(path)
    assert "| A1 | B1 |" in r.markdown and "| C1 | D1 |" in r.markdown
    assert "罫線のある表 2 個" in " ".join(r.warnings)
    assert "囲みの中の文" in r.markdown and "| 囲みの中の文" not in r.markdown


def test_PDFの表に入れた文字は1字も落ちない(tmp_path):
    cells = [["項目", "金額(円)"], ["修繕費", "1,234,567"], ["予備費", "0"]]

    def build(c):
        xs, ys = [60, 200, 340], [760, 730, 700, 670]
        grid(c, xs, ys)
        for r, row in enumerate(cells):
            for k, t in enumerate(row):
                c.drawString(xs[k] + 6, ys[r] - 20, t)
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    md = convert(path).markdown
    for row in cells:
        for t in row:
            assert t.replace("|", "\\|") in md


# ---------- 罫線のない表（文字の位置と空白からの推測） ----------

def test_罫線のない表_全角空白で区切ったOCR風の行を表にする(tmp_path):
    rows = ["項目　　　　　　予算額　　　　決算額",
            "管理費収入　　　　1,000　　　　1,100",
            "雑収入　　　　　　200　　　　　250",
            "合計　　　　　　　1,200　　　　1,350"]

    def build(c):
        c.drawString(60, 790, "収支の報告です。")
        for i, t in enumerate(rows):
            c.drawString(60, 740 - i * 18, t)
        c.drawString(60, 640, "以上のとおりです。")
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    r = convert(path)
    md = r.markdown
    assert "| 項目 | 予算額 | 決算額 |" in md
    assert "| 管理費収入 | 1,000 | 1,100 |" in md and "| 合計 | 1,200 | 1,350 |" in md
    assert md.index("収支の報告です。") < md.index("| 項目 |") < md.index("以上のとおりです。")
    assert any("推測で、表にしました" in w for w in r.warnings)


def test_罫線のない表_空白がなくても離れて並ぶ文字は列になる(tmp_path):
    def build(c):
        for i, (a, b, d) in enumerate([("名前", "役職", "部屋"), ("山田", "理事長", "101"),
                                       ("鈴木", "会計", "202"), ("佐藤", "書記", "303")]):
            for x, t in ((60, a), (180, b), (300, d)):
                c.drawString(x, 740 - i * 20, t)
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    md = convert(path).markdown
    assert "| 山田 | 理事長 | 101 |" in md and "| 佐藤 | 書記 | 303 |" in md


def test_罫線のない表_段組の文章と普通の段落は表にしない(tmp_path):
    def build(c):
        # 2 段組の文章（左右の行がそれぞれ長い文）
        for i in range(5):
            c.drawString(50, 740 - i * 16, "左の段の文章がここに続いていて、とても長い一行です%d" % i)
            c.drawString(310, 740 - i * 16, "右の段の文章がここに続いていて、とても長い一行です%d" % i)
        # 普通の段落
        for i in range(3):
            c.drawString(60, 600 - i * 16, "ふつうの段落の行です。二つ並べて書いたものではありません%d" % i)
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    r = convert(path)
    assert "|" not in r.markdown
    assert not any("推測で、表にしました" in w for w in r.warnings)


def test_罫線のない表_位置がそろわない並びは表にしない(tmp_path):
    def build(c):
        # 各行の 2 つ目の文字の位置がばらばら（OCR の並びが乱れた状態）
        for i, x in enumerate([130, 160, 100, 190, 140]):
            c.drawString(60, 740 - i * 20, "項目%d" % i)
            c.drawString(x, 740 - i * 20, "あ" if i % 2 else "100")
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    assert "| --- |" not in convert(path).markdown


def test_罫線のない表_表にしても文字は落ちない(tmp_path):
    rows = ["項目　　　　　　予算額　　　　決算額",
            "管理費収入　　　　1,000　　　　1,100",
            "雑収入　　　　　　200　　　　　250",
            "合計　　　　　　　1,200　　　　1,350"]

    def build(c):
        for i, t in enumerate(rows):
            c.drawString(60, 740 - i * 18, t)
    path = str(tmp_path / "t.pdf")
    make_table_pdf(path, build)
    md = convert(path).markdown
    flat = md.replace("|", "").replace("-", "").replace(" ", "")
    for ch in "項目予算額決算管理費収入雑合計1,0235":
        assert ch in flat
    for token in ("1,000", "1,100", "1,200", "1,350", "200", "250"):
        assert token in md


# ---- 旧 Office 形式（LibreOffice 経由） ----

def test_legacy_without_libreoffice(tmp_path, monkeypatch):
    import conv_legacy
    monkeypatch.setattr(conv_legacy, "find_soffice", lambda near=(): None)
    f = tmp_path / "旧.doc"
    f.write_bytes(b"dummy")
    with pytest.raises(ConvertError) as e:
        convert(str(f))
    assert "LibreOffice" in str(e.value) and ".docx" in str(e.value)


def test_legacy_kinds_are_supported():
    for ext in (".doc", ".xls", ".ppt"):
        assert ext in SUPPORTED


@pytest.mark.skipif(not __import__("conv_legacy").find_soffice(), reason="LibreOffice Portable が無い")
def test_legacy_doc_via_libreoffice(tmp_path):
    import subprocess, conv_legacy
    from docx import Document
    d = Document(); d.add_heading("旧形式の見出し", 1); d.add_paragraph("本文です。")
    src = tmp_path / "s.docx"; d.save(str(src))
    subprocess.run([conv_legacy.find_soffice(), "--headless", "--norestore",
                    "-env:UserInstallation=file:///" + str(tmp_path / "p").replace("\\", "/"),
                    "--convert-to", "doc", "--outdir", str(tmp_path), str(src)],
                   capture_output=True, timeout=180)
    r = convert(str(tmp_path / "s.doc"))
    assert "旧形式の見出し" in r.markdown and "本文です。" in r.markdown
    assert any("LibreOffice" in w for w in r.warnings)


# ---- MHTML ----

def _mhtml(tmp_path, png_data):
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText
    from email.mime.image import MIMEImage
    m = MIMEMultipart("related")
    html = ("<html><head><meta charset='utf-8'></head><body><h1>保存したページ</h1>"
            "<p>本文です。</p><img src='pic.png' alt='図'><img src='cid:abc'>"
            "<img src='gone.png'></body></html>")
    h = MIMEText(html, "html", "utf-8"); h["Content-Location"] = "https://example.com/dir/page.html"
    m.attach(h)
    a = MIMEImage(png_data, "png"); a["Content-Location"] = "https://example.com/dir/pic.png"; m.attach(a)
    b = MIMEImage(png_data, "png"); b["Content-ID"] = "<abc>"; m.attach(b)
    f = tmp_path / "保存.mhtml"; f.write_bytes(m.as_bytes())
    return str(f)


def test_mhtml(tmp_path):
    r = convert(_mhtml(tmp_path, conftest.png_bytes()))
    assert "# 保存したページ" in r.markdown and "本文です。" in r.markdown
    assert len(r.images) == 2                       # Content-Location と cid の2点
    assert "data:image" not in r.markdown
    assert any("実体が見つからない画像が 1 点" in w for w in r.warnings)
    assert r.markdown.startswith("<!-- 元のページ: https://example.com/dir/page.html -->")


def test_mhtml_broken(tmp_path):
    f = tmp_path / "x.mht"; f.write_bytes("ただのテキスト".encode("utf-8"))
    with pytest.raises(ConvertError):
        convert(str(f))


def test_soffice_search_covers_other_drives(monkeypatch):
    """exe の起動場所が C: でも、ファイルのある別ドライブ（や全ドライブ）を探す。"""
    import conv_legacy
    monkeypatch.setattr(os, "getcwd", lambda: "C:\\Users\\x")
    monkeypatch.setattr(conv_legacy.sys, "argv", ["C:\\Users\\x\\Downloads\\HandyConvert.exe"])
    roots = conv_legacy._drives(extra=("F:\\docs\\a.xls",))
    assert roots[0] == "F:\\" and roots[1] == "C:\\"
    assert "Z:\\" in roots and len(roots) == len(set(roots))


# ---- 箇条書きの記号をそろえる ----

def test_bullets_normalized(tmp_path):
    src = ("* 一つ目\n+ 二つ目\n・全角の中黒\n  ・ 入れ子の中黒\n    * 入れ子の星\n"
           "**太字** は触らない\n*強調*も触らない\n* * *\n- すでにハイフン\n"
           "```\n* コードの中\n・そのまま\n```\n・コードの後\n")
    f = tmp_path / "a.md"; f.write_bytes(src.encode("utf-8"))
    r = convert(str(f), bullets=True, notes=False)
    assert r.markdown == ("- 一つ目\n- 二つ目\n- 全角の中黒\n  - 入れ子の中黒\n    - 入れ子の星\n"
                          "**太字** は触らない\n*強調*も触らない\n* * *\n- すでにハイフン\n"
                          "```\n* コードの中\n・そのまま\n```\n- コードの後\n")
    assert any("6 行" in w for w in r.warnings)


def test_bullets_off_leaves_text(tmp_path):
    f = tmp_path / "a.md"; f.write_bytes("* 一つ目\n・二つ目\n".encode("utf-8"))
    assert convert(str(f)).markdown == "* 一つ目\n・二つ目\n"
    assert not convert(str(f)).warnings


def test_bullets_keep_crlf(tmp_path):
    f = tmp_path / "c.md"; f.write_bytes("* 一\r\n・二\r\n* * *\r\n".encode("utf-8"))
    assert convert(str(f), bullets=True, notes=False).markdown == "- 一\r\n- 二\r\n* * *\n"


# ---- 貼り付け ----

def test_paste_markdown_text_is_normalized():
    import conv_paste
    r, used = conv_paste.paste_to_markdown("## 見出し\r\n* 一\r\n・二\r\n", "<div><span>## 見出し</span></div>")
    assert used == "text" and r.markdown == "## 見出し\n- 一\n- 二\n"


def test_paste_rendered_html_becomes_markdown():
    import conv_paste
    html = ("Version:0.9\r\nStartHTML:0\r\n<html><body><!--StartFragment--><h2>手順</h2>"
            "<ul><li>一つ目</li><li>二つ目</li></ul><p><b>注意</b>です</p><!--EndFragment--></body></html>")
    r, used = conv_paste.paste_to_markdown("手順\n一つ目\n二つ目\n注意です", html)
    assert used == "html"
    assert r.markdown == "## 手順\n\n- 一つ目\n- 二つ目\n\n**注意**です\n"


def test_paste_modes_and_empty():
    import conv_paste
    r, used = conv_paste.paste_to_markdown("* a", "<ul><li>b</li></ul>", mode="html")
    assert used == "html" and "- b" in r.markdown
    r, used = conv_paste.paste_to_markdown("* a", "<ul><li>b</li></ul>", mode="text")
    assert used == "text" and r.markdown == "- a\n"
    r, used = conv_paste.paste_to_markdown("", "<p>だけHTML</p>", mode="text")   # テキストが無ければ HTML
    assert used == "html"
    with pytest.raises(ConvertError):
        conv_paste.paste_to_markdown("  ", "")


def test_paste_images_are_dropped_with_notice(png):
    import base64, conv_paste
    b64 = base64.b64encode(open(png, "rb").read()).decode()
    r, _ = conv_paste.paste_to_markdown("", "<p>文</p><img src='data:image/png;base64,%s'>" % b64)
    assert "image" not in r.markdown and "貼り付け_images" not in r.markdown
    assert any("画像 1 点" in w for w in r.warnings)


def test_save_markdown(tmp_path):
    import conv_paste
    p = conv_paste.save_markdown(str(tmp_path / "出力"), "## 見出し\n- 一\n")
    assert p.endswith("出力.md")
    assert open(p, "rb").read() == "## 見出し\n- 一\n".encode("utf-8")        # BOM なし・LF のまま


def test_paste_title_and_filename():
    import conv_paste
    r, _ = conv_paste.paste_to_markdown("* 一\n", "", title="  理事会  メモ ")
    assert r.markdown == "# 理事会 メモ\n\n- 一\n"
    r, _ = conv_paste.paste_to_markdown("# 理事会 メモ\n* 一\n", "", title="理事会 メモ")
    assert r.markdown.count("# 理事会 メモ") == 1            # 同じ見出しは重ねない
    assert conv_paste.safe_filename('理事会: 議事/メモ?.md') == "理事会 議事メモ"
    assert conv_paste.safe_filename("CON") == "貼り付け" and conv_paste.safe_filename("  ..  ") == "貼り付け"


# ---- メール（.eml）----

def _mail(**hdr):
    from email.message import EmailMessage
    m = EmailMessage()
    m["From"] = hdr.get("frm", "山田 太郎 <yamada@example.com>")
    m["To"] = hdr.get("to", "鈴木 花子 <suzuki@example.com>, sato@example.com")
    if hdr.get("cc"):
        m["Cc"] = hdr["cc"]
    m["Subject"] = hdr.get("subject", "会議のお知らせ")
    m["Date"] = "Mon, 14 Dec 2026 10:00:00 +0900"
    return m


def _save(tmp_path, m, name="メール.eml"):
    f = tmp_path / name
    f.write_bytes(m.as_bytes())
    return str(f)


def test_eml_本文と見出し(tmp_path):
    m = _mail(cc="部長 <boss@example.com>")
    m.set_content("来週の会議について。\n\n- 日時: 12月20日\n- 場所: 会議室A\n")
    r = convert(_save(tmp_path, m))
    md = r.markdown
    assert md.startswith("# 会議のお知らせ\n")
    assert "- **差出人**: 山田 太郎 (yamada@example.com)" in md
    assert "- **宛先**: 鈴木 花子 (suzuki@example.com), sato@example.com" in md
    assert "- **Cc**: 部長 (boss@example.com)" in md
    assert "- **日時**: 2026-12-14 10:00:00+09:00" in md
    assert "---\n\n来週の会議について。" in md and "- 場所: 会議室A" in md
    assert "添付" not in md and r.images == {}


@pytest.mark.parametrize("charset", ["iso-2022-jp", "shift_jis", "euc-jp", "utf-8"])
def test_eml_日本語の文字コード(tmp_path, charset):
    m = _mail(subject="表題です")
    m.set_content("本文です。普通の日本語で、漢字とひらがなとカタカナ（カッコ）。", charset=charset)
    r = convert(_save(tmp_path, m))
    assert "普通の日本語で、漢字とひらがなとカタカナ（カッコ）。" in r.markdown and "\ufffd" not in r.markdown


def test_eml_機種依存文字(tmp_path):
    # 「Shift_JIS」と名乗って、実際は CP932 の文字（丸数字・㈱）を送るメールは多い
    raw = (b"From: a@example.com\nSubject: s\nMIME-Version: 1.0\nContent-Type: text/plain; charset=Shift_JIS\n"
           b"Content-Transfer-Encoding: 8bit\n\n" + "①②㈱ ～ ―".encode("cp932") + b"\n")
    r = convert(write(tmp_path, "k.eml", raw))
    assert "①②㈱" in r.markdown and not r.warnings


def test_eml_件名の符号化(tmp_path):
    from email.header import Header
    word = Header("【重要】見積のご連絡", "iso-2022-jp").encode()          # =?iso-2022-jp?b?...?=
    raw = ("From: a@example.com\nTo: b@example.com\nSubject: %s\nMIME-Version: 1.0\n"
           "Content-Type: text/plain; charset=us-ascii\n\nbody\n" % word).encode("ascii")
    assert convert(write(tmp_path, "s.eml", raw)).markdown.startswith("# 【重要】見積のご連絡\n")


def test_eml_添付は原本を取り出してリンクする(tmp_path):
    m = _mail()
    m.set_content("資料を送ります。")
    m.add_attachment(b"%PDF-1.4 scan", maintype="application", subtype="pdf", filename="見積書 (確定).pdf")
    m.add_attachment(conftest.png_bytes(), maintype="image", subtype="png", filename="図.png")
    r = convert(_save(tmp_path, m), stem="メール")
    assert r.images["メール_attachments/見積書 (確定).pdf"] == b"%PDF-1.4 scan"
    assert "メール_attachments/図.png" in r.images
    assert "- **添付ファイル（2 件）**:" in r.markdown
    assert "[見積書 (確定).pdf](<メール_attachments/見積書 (確定).pdf>)" in r.markdown     # 空白・かっこは <> で囲む
    assert "[図.png](メール_attachments/図.png)" in r.markdown


def test_eml_添付を取り出さない選択(tmp_path):
    m = _mail(); m.set_content("本文")
    m.add_attachment(b"x", maintype="application", subtype="pdf", filename="a.pdf")
    r = convert(_save(tmp_path, m), attachments=False)
    assert r.images == {} and "| a.pdf | 1 B | 取り出していません |" in r.markdown
    assert any("設定により取り出していません" in w for w in r.warnings)


def test_eml_実行できる形式は取り出さない(tmp_path):
    m = _mail(); m.set_content("本文")
    m.add_attachment(b"MZ", maintype="application", subtype="octet-stream", filename="請求書.pdf.exe")
    m.add_attachment(b"x", maintype="application", subtype="pdf", filename="ok.pdf")
    r = convert(_save(tmp_path, m), stem="m")
    assert list(r.images) == ["m_attachments/ok.pdf"]
    assert "| 請求書.pdf.exe | 2 B | 危険な形式のため取り出していません |" in r.markdown
    assert any("実行できる形式" in w and "請求書.pdf.exe" in w for w in r.warnings)


def test_eml_添付の名前の安全(tmp_path):
    m = _mail(); m.set_content("本文")
    m.add_attachment(b"1", maintype="application", subtype="pdf", filename="../../evil:name?.pdf")
    m.add_attachment(b"2", maintype="application", subtype="pdf", filename="a.pdf")
    m.add_attachment(b"3", maintype="application", subtype="pdf", filename="a.pdf")
    m.add_attachment(b"4", maintype="application", subtype="pdf", filename="CON.pdf")
    r = convert(_save(tmp_path, m), stem="m")
    names = sorted(r.images)
    assert all(n.startswith("m_attachments/") and n.count("/") == 1 and "\\" not in n and ":" not in n and "?" not in n
               for n in names), names                              # 保存先のフォルダーの外へ出ない・使えない文字を含まない
    assert "m_attachments/a.pdf" in names and "m_attachments/a (2).pdf" in names     # 同名は上書きしない
    assert "m_attachments/_CON.pdf" in names


def test_eml_htmlだけのメール_外部画像は書かない(tmp_path):
    m = _mail()
    m.set_content("<html><body><h2>お知らせ</h2><p>本文は<b>太字</b>です。</p>"
                  "<ul><li>一つ目</li><li>二つ目</li></ul>"
                  "<img src='https://tracker.example.com/p.gif'></body></html>", subtype="html")
    r = convert(_save(tmp_path, m))
    assert "## お知らせ" in r.markdown and "**太字**" in r.markdown and "- 一つ目" in r.markdown
    assert "tracker.example.com" not in r.markdown
    assert any("外部の画像 1 点は、取りに行かず" in w for w in r.warnings)
    assert any("HTML 版を変換" in w for w in r.warnings)


def test_eml_本文中の画像は書き出す(tmp_path):
    m = _mail()
    m.set_content("<html><body><p>図です</p><img src='cid:fig1'></body></html>", subtype="html")
    m.add_related(conftest.png_bytes(), maintype="image", subtype="png", cid="<fig1>", filename="fig.png")
    r = convert(_save(tmp_path, m), stem="m")
    assert any(k.startswith("m_images/") for k in r.images)
    assert "m_attachments" not in r.markdown and "添付" not in r.markdown    # 本文の画像は、添付一覧に重ねない
    assert "data:image" not in r.markdown


def test_eml_転送で識別子の前半が付け替えられても_末尾が同じ添付を本文の画像にする(tmp_path):
    m = _mail()
    m.set_content("<html><body><p>図です</p><img src='cid:ii_19fca24f04332d8049c1'><img src='cid:ii_none00000000000000'></body></html>", subtype="html")
    m.add_related(conftest.png_bytes(), maintype="image", subtype="png", cid="<ii_19fd5e5fdcf32d8049c1>", filename="IMG_4057.png")
    r = convert(_save(tmp_path, m), stem="m")
    assert any(k.startswith("m_images/") for k in r.images) and "cid:" not in r.markdown
    assert any("識別子の末尾が同じ添付を、その画像として使いました" in w for w in r.warnings)       # 推測は、注意に出す
    assert any("対応する添付が見つからず、書けませんでした" in w for w in r.warnings)               # 結びつかない画像は、壊れた画像のまま残さない


def test_eml_テキスト版を優先_htmlの表は注意(tmp_path):
    m = _mail()
    m.set_content("テキスト版の本文です。")
    m.add_alternative("<html><body><table><tr><td>A</td></tr></table><p>HTML 版</p></body></html>", subtype="html")
    r = convert(_save(tmp_path, m), mail_html=False, notes=False)                  # テキスト版を使う設定
    assert "テキスト版の本文です。" in r.markdown and "HTML 版" not in r.markdown
    assert any("HTML 版にある表・画像は反映していません" in w for w in r.warnings)


def test_eml_テキスト版が空ならhtml版(tmp_path):
    m = _mail()
    m.set_content("  \n")
    m.add_alternative("<html><body><p>HTML 版だけに本文があります</p></body></html>", subtype="html")
    assert "HTML 版だけに本文があります" in convert(_save(tmp_path, m)).markdown


def test_eml_転送されたメールは添付として取り出す(tmp_path):
    inner = _mail(subject="元のメール"); inner.set_content("元の本文")
    m = _mail(); m.set_content("転送します。")
    m.add_attachment(inner)
    r = convert(_save(tmp_path, m), stem="m")
    assert "m_attachments/元のメール.eml" in r.images
    from email import message_from_bytes, policy
    back = message_from_bytes(r.images["m_attachments/元のメール.eml"], policy=policy.default)
    assert back["Subject"] == "元のメール" and "元の本文" in back.get_content()     # 取り出した原本が、メールとして読める


def test_eml_箇条書きの記号をそろえる(tmp_path):
    m = _mail(); m.set_content("・一つ目\n・二つ目\n")
    r = convert(_save(tmp_path, m), bullets=True)
    assert "- 一つ目\n- 二つ目" in r.markdown.replace("  \n", "\n") and any("箇条書きの記号 2 行" in w for w in r.warnings)


def test_eml_添付だけのメールは成功(tmp_path):
    m = _mail(); m.set_content("")
    m.add_attachment(b"x", maintype="application", subtype="pdf", filename="a.pdf")
    r = convert(_save(tmp_path, m))
    assert any("添付ファイルだけのメール" in w for w in r.warnings)


def test_eml_メールではないファイルは断る(tmp_path):
    with pytest.raises(ConvertError):
        convert(write(tmp_path, "x.eml", "ただのテキストです。\nメールではありません。\n"))


def test_eml_暗号化は断る(tmp_path):
    raw = (b"From: a@example.com\nSubject: s\nMIME-Version: 1.0\n"
           b"Content-Type: application/pkcs7-mime; smime-type=enveloped-data\n"
           b"Content-Transfer-Encoding: base64\n\nAAAA\n")
    with pytest.raises(ConvertError) as e:
        convert(write(tmp_path, "enc.eml", raw))
    assert "暗号化" in str(e.value)


def test_eml_テキストの改行を保つ(tmp_path):
    m = _mail(); m.set_content("田中様\nお世話になっております。\n\n山田 太郎\n株式会社サンプル\n")
    md = convert(_save(tmp_path, m)).markdown
    assert "田中様  \nお世話になっております。\n\n山田 太郎  \n株式会社サンプル" in md     # 段落の最後の行には付けない


# ---- メール（.msg）。実物は私的なので、試験用に組み立てた .msg を使う（tests/msgbuilder.py）----

def _msg(tmp_path, name="メール.msg", **kw):
    import msgbuilder
    return write(tmp_path, name, msgbuilder.make_msg(**kw))


def test_msg_件名と差出人と宛先と日時と本文(tmp_path):
    ft = (1607900400 + 11644473600) * 10_000_000            # 2020-12-13 23:00:00 UTC（日本時間 12-14 08:00）
    r = convert(_msg(tmp_path, subject="会議のお知らせ", cc=(("部長", "boss@example.com"),), filetime=ft,
                     body="来週の会議について。\r\n\r\n署名\r\n株式会社サンプル\r\n"))
    md = r.markdown
    assert md.startswith("# 会議のお知らせ\n")
    assert "- **差出人**: 山田 太郎 (yamada@example.com)" in md
    assert "- **宛先**: 鈴木 花子 (suzuki@example.com)" in md and "- **Cc**: 部長 (boss@example.com)" in md
    assert "- **日時**: 2020-12-1" in md
    assert "---\n\n来週の会議について。" in md and "署名  \n株式会社サンプル" in md
    assert r.images == {} and r.warnings == []


def test_msg_名前が引用符つきのアドレスなら_アドレスだけ(tmp_path):
    r = convert(_msg(tmp_path, to=(("", "a@example.com"), ("", "b@example.com"))))
    assert "- **宛先**: a@example.com, b@example.com" in r.markdown


def test_msg_ansiの文字列と日本語のコードページ(tmp_path):
    r = convert(_msg(tmp_path, subject="見積書①", body="丸数字①と㈱を含む本文。", ansi=True, codepage=932))
    assert r.markdown.startswith("# 見積書①\n") and "丸数字①と㈱を含む本文。" in r.markdown and r.warnings == []


def test_msg_添付は原本を取り出す(tmp_path):
    pdf = b"%PDF-1.4 " + bytes(range(256)) * 40                # 4096 バイトを超える（ミニストリームの外）
    r = convert(_msg(tmp_path, attachments=[{"name": "見積書 (確定).pdf", "data": pdf, "ctype": "application/pdf"},
                                            {"name": "小さい.zip", "data": b"PK\x03\x04abc"}]), stem="m")
    assert r.images["m_attachments/見積書 (確定).pdf"] == pdf and r.images["m_attachments/小さい.zip"] == b"PK\x03\x04abc"
    assert "- **添付ファイル（2 件）**:" in r.markdown and "[見積書 (確定).pdf](<m_attachments/見積書 (確定).pdf>)" in r.markdown


def test_msg_実行形式とhtmlは取り出さない_取り出さない選択(tmp_path):
    kw = dict(attachments=[{"name": "setup.exe", "data": b"MZ"}, {"name": "請求書.html", "data": b"<script>"},
                           {"name": "ok.pdf", "data": b"%PDF"}])
    r = convert(_msg(tmp_path, **kw), stem="m")
    assert list(r.images) == ["m_attachments/ok.pdf"]
    assert any("実行できる形式" in w and "setup.exe" in w and "請求書.html" in w for w in r.warnings)
    r = convert(_msg(tmp_path, **kw), stem="m", attachments=False)
    assert r.images == {} and any("設定により取り出していません" in w for w in r.warnings)


def test_msg_埋め込みメールは名前だけ_取り出せないと知らせる(tmp_path):
    r = convert(_msg(tmp_path, attachments=[{"name": "転送元.msg", "method": 5}]))
    assert r.images == {} and "転送元.msg" in r.markdown and any("取り出せない添付が 1 件" in w for w in r.warnings)


def test_msg_本文中の画像はhtml版のとき書き出す(tmp_path):
    import conftest
    r = convert(_msg(tmp_path, body="", html="<html><body><p>図です</p><img src='cid:fig1'></body></html>",
                     attachments=[{"name": "fig.png", "data": conftest.png_bytes(), "ctype": "image/png", "cid": "fig1"}]), stem="m")
    assert any(k.startswith("m_images/") for k in r.images) and "添付" not in r.markdown
    assert any("HTML 版を変換" in w for w in r.warnings)


def test_msg_メールではないものは断る(tmp_path):
    with pytest.raises(ConvertError):
        convert(write(tmp_path, "x.msg", "ただのテキスト"))
    with pytest.raises(ConvertError):
        convert(write(tmp_path, "y.msg", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 600))


def test_msg_メール以外の種類は注意(tmp_path):
    r = convert(_msg(tmp_path, msg_class="IPM.Appointment"))
    assert any("IPM.Appointment" in w for w in r.warnings)


def test_rtf_圧縮の展開(tmp_path):
    import conv_msg, struct
    plain = b"{\\rtf1\\ansi hello}"
    data = struct.pack("<III", len(plain) + 12, len(plain), 0x414C454D) + b"\x00" * 4 + plain          # 圧縮なし（MELA）
    assert conv_msg.decompress_rtf(data) == plain
    assert conv_msg.decompress_rtf(b"short") is None


def test_eml_書式つき本文を既定で使う(tmp_path):
    m = _mail(); m.set_content("テキスト版です。")
    m.add_alternative("<html><body><p>HTML 版の<b>太字</b>と<a href='https://example.com/'>リンク</a></p>"
                      "<table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table></body></html>", subtype="html")
    r = convert(_save(tmp_path, m))
    assert "**太字**" in r.markdown and "[リンク](https://example.com/)" in r.markdown and "| A | B |" in r.markdown
    assert "テキスト版です。" not in r.markdown and r.warnings == []


def test_msg_書式つき本文を取り出して使う(tmp_path):
    def esc(t):
        return "".join("\\'%02x" % b for b in t.encode("cp932"))
    rtf = (b"{\\rtf1\\ansi\\ansicpg932\\fromhtml1 \\deff0{\\fonttbl{\\f0 MS PGothic;}}{\\*\\generator Test;}"
           b"\\htmlrtf {\\htmlrtf0 {\\*\\htmltag64 <html><body>}{\\*\\htmltag96 <p>}"
           + esc("こんにちは").encode() + b"{\\*\\htmltag84 <b>}\\htmlrtf {\\b \\htmlrtf0 " + esc("太字").encode()
           + b"\\htmlrtf }\\htmlrtf0 {\\*\\htmltag92 </b>}\\u-10179?\\u-8704?"           # U+1F600
           b"{\\*\\htmltag104 </p>}{\\*\\htmltag64 <table><tr><td>}A{\\*\\htmltag64 </td><td>}B{\\*\\htmltag64 </td></tr></table>}"
           b"{\\*\\htmltag64 </body></html>}}")
    r = convert(_msg(tmp_path, body="テキスト版です。", rtf=rtf))
    md = r.markdown
    assert "こんにちは**太字**\U0001F600" in md and "| A | B |" in md        # 日本語・太字・絵文字（2 つの \\u）・表
    assert "MS PGothic" not in md and "Test;" not in md and "テキスト版です。" not in md and r.warnings == []
    t = convert(_msg(tmp_path, body="テキスト版です。", rtf=rtf), mail_html=False)
    assert "テキスト版です。" in t.markdown and "**太字**" not in t.markdown
    assert any("HTML 版にある表・画像は反映していません" in w for w in t.warnings)


def test_msg_書式のないrtfは_html版なし(tmp_path):
    import conv_msg
    assert conv_msg.extract_html(b"{\\rtf1\\ansi plain only}") is None


# ---- 画像・添付のリンクは、名前に空白・かっこがあっても、リンクとして読める ----

def test_md_link(tmp_path):
    from converter import md_link
    assert md_link("a_images/image-001.png") == "a_images/image-001.png"
    assert md_link("Re  Review (1)_images/image-001.png") == "<Re  Review (1)_images/image-001.png>"
    assert md_link("100%_#1?/x.png") == "100%25_%231%3F/x.png"


def test_画像のリンク_名前に空白とかっこ(tmp_path):
    import base64
    b64 = base64.b64encode(conftest.png_bytes()).decode()
    f = write(tmp_path, "my report (1).html", "<html><body><p>図</p><img src='data:image/png;base64,%s' alt='図'></body></html>" % b64)
    r = convert(f, stem="my report (1)")
    assert "![図](<my report (1)_images/image-001.png>)" in r.markdown
    assert list(r.images) == ["my report (1)_images/image-001.png"]          # 書き出す名前は、そのまま


def test_メールの画像と添付のリンク_名前に空白とかっこ(tmp_path):
    m = _mail(subject="s"); m.set_content("本文")
    m.add_alternative("<html><body><p>図です</p><img src='cid:f1'></body></html>", subtype="html")
    m.get_payload()[1].add_related(conftest.png_bytes(), maintype="image", subtype="png", cid="<f1>", filename="f.png")
    m.add_attachment(b"%PDF", maintype="application", subtype="pdf", filename="a b.pdf")
    r = convert(_save(tmp_path, m), stem="Re  メール (1)")
    assert "![" in r.markdown and "](<Re  メール (1)_images/image-001.png>)" in r.markdown
    assert "[a b.pdf](<Re  メール (1)_attachments/a b.pdf>)" in r.markdown


def test_ドロップの実パス_名前が食い違っても順に当てる():
    """Outlook からのドロップ: 画面側の名前と、一時フォルダーの実ファイルの名前（…(2).msg）が違う。"""
    from webview.dom import _dnd_state
    import handy_convert as hc
    _dnd_state["paths"][:] = [("古い.msg", "C:\\tmp\\old.msg"), ("質問%20(2).msg", "C:\\tmp\\%E8%B3%AA%E5%95%8F(2).msg")]
    ev = {"dataTransfer": {"files": [{"name": "質問.msg"}]}}
    assert hc.dropped_paths_robust(ev) == ["C:\\tmp\\質問(2).msg"]
    assert _dnd_state["paths"] == []          # 済んだ受け取りは捨てる
    # 名前が合うものは、pywebview が付けた値をそのまま使う
    ev = {"dataTransfer": {"files": [{"name": "a.msg", "pywebviewFullPath": "C:\\x\\a.msg"}]}}
    assert hc.dropped_paths_robust(ev) == ["C:\\x\\a.msg"]
    # 受け取りが無ければ、場所なし（空）
    assert hc.dropped_paths_robust({"dataTransfer": {"files": [{"name": "b.msg"}]}}) == []


def _偽のダイアログ(monkeypatch, 書き込む):
    """「ファイルを選ぶ」の Windows ダイアログを、決まった結果を書き込む偽物に差し替える（利用者の画面に何も出さない）。"""
    import ctypes
    import handy_convert

    def fake(ofn_ref):
        ofn = ofn_ref._obj
        n = len(書き込む)
        addr = ctypes.c_void_p.from_buffer(ofn, type(ofn).lpstrFile.offset).value        # lpstrFile は、文字列に化けずに、番地で取る
        ctypes.memmove(addr, 書き込む.encode("utf-16-le"), n * 2)
        return 1

    class FakeComdlg:
        GetOpenFileNameW = staticmethod(fake)

    monkeypatch.setattr(handy_convert.dialogs, "comdlg32", FakeComdlg)
    return handy_convert


def test_ファイルを選ぶ_複数選択の結果を読める(monkeypatch):
    h = _偽のダイアログ(monkeypatch, "C:\\資料\0見積.docx\0表.xlsx\0\0")
    assert h.pick_documents(None) == ["C:\\資料\\見積.docx", "C:\\資料\\表.xlsx"]


def test_ファイルを選ぶ_1つだけ選ぶとフルパス(monkeypatch):
    h = _偽のダイアログ(monkeypatch, "C:\\資料\\見積.docx\0\0")
    assert h.pick_documents(None) == ["C:\\資料\\見積.docx"]


# ---- zip と、メールの添付の Markdown 化 ----

def _docx_bytes(text):
    import docx
    d = docx.Document()
    d.add_paragraph(text)
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def _zip_bytes(files, flag_cp932=False):
    import zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


def _zip_file(tmp_path, files, name="資料.zip"):
    p = tmp_path / name
    p.write_bytes(_zip_bytes(files))
    return str(p)


def test_zip_目次と中身の変換(tmp_path):
    z = _zip_file(tmp_path, {"見積/見積書.docx": _docx_bytes("見積の本文です"), "メモ.txt": "メモの内容".encode("utf-8"),
                             "図面.dwg": b"DWG", "run.exe": b"MZ"})
    r = convert(z, stem="資料")
    md = r.markdown
    assert md.startswith("# 資料.zip")
    assert "変換: 2 件 ／ 変換できなかった 1 件 ／ 取り出さなかった 1 件" in md
    assert "資料_files/見積/見積書.docx.md" in r.images and "見積の本文です" in r.images["資料_files/見積/見積書.docx.md"].decode("utf-8")
    assert "[見積書.docx.md](資料_files/見積/見積書.docx.md)" in md
    assert "原本: [図面.dwg](資料_files/図面.dwg)" in md and "変換の対象外の形式です" in md      # 変換できなかったものは、原本を残してリンク
    assert "資料_files/run.exe" not in r.images and "実行できる形式のため、取り出していません" in md
    assert "見積の本文です" not in md                                                      # 目次に、本文は連結しない
    assert "資料_files/見積/見積書.docx" not in r.images                                    # 変換できたものの原本は、既定では置かない
    assert any("取り出していないファイルが 1 件" in w and "run.exe" in w for w in r.warnings)          # 目次だけでなく、注意にも出す
    assert any("変換の対象外の形式のファイルが 1 件" in w and "図面.dwg" in w for w in r.warnings)


def test_zip_原本も置く選択(tmp_path):
    z = _zip_file(tmp_path, {"a.txt": b"hello"})
    r = convert(z, stem="z", archive_originals=True)
    assert r.images["z_files/a.txt"] == b"hello" and "z_files/a.txt.md" in r.images


def test_zip_入れ子は既定で2段まで(tmp_path):
    inner2 = _zip_bytes({"deep.txt": b"deep"})
    inner1 = _zip_bytes({"mid.txt": b"mid", "二段目.zip": inner2})
    z = _zip_file(tmp_path, {"一段目.zip": inner1, "top.txt": b"top"})
    r = convert(z, stem="z")
    assert "z_files/top.txt.md" in r.images
    assert "z_files/一段目.zip_files/mid.txt.md" in r.images                              # 2 段目（zip の中の zip）の中身
    assert "z_files/一段目.zip_files/二段目.zip" in r.images                              # 3 段目の zip は、開かず、原本を残す
    assert not any(k.endswith("deep.txt.md") for k in r.images)
    assert any("入れ子が 2 段を超える" in w for w in r.warnings)
    r3 = convert(z, stem="z", archive_depth=3)
    assert any(k.endswith("deep.txt.md") for k in r3.images)
    r1 = convert(z, stem="z", archive_depth=1)
    assert "z_files/一段目.zip_files/mid.txt.md" not in r1.images


def test_zip_危険なパスは書かない(tmp_path):
    z = _zip_file(tmp_path, {"../evil.txt": b"x", "/abs.txt": b"x", "C:/drive.txt": b"x", "ok.txt": b"ok"})
    r = convert(z, stem="z")
    assert "z_files/ok.txt.md" in r.images
    assert not any(".." in k.split("/") or k.startswith("/") or ":" in k for k in r.images)
    assert r.markdown.count("安全でないパスのため、取り出していません") == 3


def test_zip_パスワード付きと壊れたzip(tmp_path):
    import zipfile
    # パスワード付き（暗号化の印だけ立てた zip）
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("a.txt", b"x")
    raw = bytearray(buf.getvalue())
    raw[raw.index(b"PK\x01\x02") + 8] |= 1
    raw[raw.index(b"PK\x03\x04") + 6] |= 1
    p = tmp_path / "pw.zip"; p.write_bytes(bytes(raw))
    r = convert(str(p), stem="pw")
    assert "パスワード付き" in r.markdown
    bad = tmp_path / "bad.zip"; bad.write_bytes(b"PK\x03\x04 not really")
    with pytest.raises(ConvertError):
        convert(str(bad))


def test_zip_日本語の名前_cp932(tmp_path):
    import zipfile
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("ABCDEFGHIJ", "中身".encode("utf-8"))                       # 名前は、同じ長さの仮の名前
    raw = buf.getvalue().replace(b"ABCDEFGHIJ", "日本語.txt".encode("cp932"))     # UTF-8 の印の無い名前（日本語 Windows の作り方）に差し替える
    assert raw.count("日本語.txt".encode("cp932")) == 2
    p = tmp_path / "jp.zip"; p.write_bytes(raw)
    r = convert(str(p), stem="jp")
    assert "jp_files/日本語.txt.md" in r.images


def test_zip_変換できない文書は原本を残して注意に出す(tmp_path):
    z = _zip_file(tmp_path, {"壊れ.docx": b"PK not a docx", "ok.txt": b"ok"})
    r = convert(z, stem="z")
    assert "z_files/壊れ.docx" in r.images                                                   # 原本を残す
    assert "読み取れません" in r.markdown and any("壊れ.docx" in w for w in r.warnings)


def test_zip_展開の上限(tmp_path, monkeypatch):
    import conv_embed
    monkeypatch.setattr(conv_embed, "MAX_MEMBERS", 3)
    z = _zip_file(tmp_path, {"f%d.txt" % i: b"x" for i in range(6)})
    r = convert(z, stem="z")
    assert any("3 件を超える" in w for w in r.warnings)
    assert sum(1 for k in r.images if k.endswith(".txt.md")) == 3


def test_メール_添付をMarkdownにする(tmp_path):
    m = _mail(); m.set_content("資料を送ります。")
    m.add_attachment(_docx_bytes("添付の本文"), maintype="application", subtype="vnd.openxmlformats-officedocument.wordprocessingml.document", filename="見積書.docx")
    m.add_attachment(_zip_bytes({"中.txt": "zip の中".encode("utf-8")}), maintype="application", subtype="zip", filename="一式.zip")
    m.add_attachment(b"MZ", maintype="application", subtype="octet-stream", filename="x.exe")
    r = convert(_save(tmp_path, m), stem="メール", mail_attach_md=True)
    assert "添付の本文" in r.images["メール_attachments/見積書.docx.md"].decode("utf-8")
    assert "[見積書.docx.md](<メール_attachments/見積書.docx.md>)" in r.markdown or "[見積書.docx.md](メール_attachments/見積書.docx.md)" in r.markdown
    assert "メール_attachments/見積書.docx" in r.images and "メール_attachments/一式.zip" in r.images        # 原本も、これまでどおり取り出す
    assert "zip の中" in r.images["メール_attachments/一式.zip_files/中.txt.md"].decode("utf-8")
    assert "メール_attachments/一式.zip.md" in r.images
    assert "メール_attachments/x.exe" not in r.images
    off = convert(_save(tmp_path, m, "別.eml"), stem="別")
    assert not any(k.endswith(".md") for k in off.images)                                    # 既定では、Markdown にしない


def test_メール_添付のメールも順に開く(tmp_path):
    inner = _mail(subject="内側のメール"); inner.set_content("内側の本文")
    inner.add_attachment(_zip_bytes({"a.txt": b"x"}), maintype="application", subtype="zip", filename="深い.zip")
    outer = _mail(); outer.set_content("外側")
    outer.add_attachment(inner, filename="転送.eml")
    r = convert(_save(tmp_path, outer), stem="m", mail_attach_md=True)
    assert "内側の本文" in r.images["m_attachments/転送.eml.md"].decode("utf-8")
    # 外側のメール（0 段）→ 添付のメール（1 段）→ その添付の zip（2 段）まで開く
    assert "m_attachments/転送.eml_attachments/深い.zip_files/a.txt.md" in r.images
    r1 = convert(_save(tmp_path, outer, "n.eml"), stem="n", mail_attach_md=True, archive_depth=1)
    assert "n_attachments/転送.eml_attachments/深い.zip_files/a.txt.md" not in r1.images


def test_zip_変換結果の名前は元の名前に_md_を1つ足す(tmp_path):
    z = _zip_file(tmp_path, {"メモ.md": "- 項目\n".encode("utf-8"), "メモ.md.md": b"x", "計画.markdown": b"# k\n", "a.txt": b"t"})
    r = convert(z, stem="z")
    assert "z_files/メモ.md.md" in r.images and "z_files/メモ.md.md.md" in r.images        # 元が .md.md なら、.md.md.md
    assert "z_files/計画.markdown.md" in r.images and "z_files/a.txt.md" in r.images
    assert "[メモ.md.md](z_files/メモ.md.md)" in r.markdown
    r2 = convert(_zip_file(tmp_path, {"メモ.md": "- 項目\n".encode("utf-8")}, "b.zip"), stem="b", archive_originals=True)
    assert r2.images["b_files/メモ.md"] == "- 項目\n".encode("utf-8") and "b_files/メモ.md.md" in r2.images     # 原本と変換結果は、衝突しない
    assert not any("(2)" in k for k in r2.images)


def test_zip_拡張子の無い文字のファイルは変換する(tmp_path):
    lic = "MIT License\n\nCopyright (c) 2026\n".encode("utf-8")
    sjis = "ライセンス表記です。".encode("cp932")
    z = _zip_file(tmp_path, {"LICENSE": lic, "README": sjis, "bin": b"\x00\x01\x02binary", "空": b""})
    r = convert(z, stem="z")
    assert r.images["z_files/LICENSE.md"].decode("utf-8").startswith("MIT License")
    assert "ライセンス表記です" in r.images["z_files/README.md"].decode("utf-8")
    assert "z_files/bin" in r.images and "z_files/bin.md" not in r.images          # バイナリは、対象外のまま（原本を残す）
    assert "z_files/空.md" not in r.images
    assert "| LICENSE | テキスト | [LICENSE.md](z_files/LICENSE.md) |" in r.markdown


def test_注意は_zip_の目次の表の直下にコメントで残る(tmp_path):
    z = _zip_file(tmp_path, {"図面.dwg": b"x", "ok.txt": b"ok"})
    r = convert(z, stem="z")
    table_end = r.markdown.index("<!--")
    assert r.markdown[:table_end].rstrip().endswith("|")                           # 表の直下（末尾ではない位置が、表のすぐ後）
    assert r.markdown.count("<!--") == 1 and "- 変換の対象外の形式のファイルが 1 件あります" in r.markdown
    assert "<!--" not in convert(z, stem="z", notes=False).markdown
    assert "<!--" not in convert(_zip_file(tmp_path, {"ok.txt": b"ok"}, "c.zip"), stem="c").markdown      # 注意が無ければ、付けない


def test_注意は単独の文書では先頭_最初の見出しの直後にコメントで残る(tmp_path):
    f = tmp_path / "a.md"
    f.write_text("# 題\n\n* 一\n* 二\n", encoding="utf-8")
    r = convert(str(f), bullets=True)
    lines = r.markdown.replace("\r\n", "\n").split("\n")
    assert "\n" not in r.markdown.rstrip().replace("\r\n", "")                         # 途中の改行は、元（CRLF）にそろう
    assert lines[0] == "# 題" and lines[2] == "<!--" and "箇条書きの記号" in r.markdown.split("<!--")[1]
    assert r.markdown.rstrip().endswith("- 二")                                  # 末尾には付けない
    assert "<!--" not in convert(str(f), bullets=True, notes=False).markdown
    g = tmp_path / "b.md"
    g.write_text("* 見出しなし\n", encoding="utf-8")
    assert convert(str(g), bullets=True).markdown.replace("\r\n", "\n").startswith("<!--\n変換の注意")        # 見出しが無ければ、ファイルの最初
    h = tmp_path / "c.md"
    h.write_text("```\n# コードの中\n```\n\n* 一\n", encoding="utf-8")
    assert convert(str(h), bullets=True).markdown.replace("\r\n", "\n").startswith("<!--\n変換の注意")        # コードブロックの中の # は、見出しにしない


def test_注意のコメントは_を壊さない():
    from converter import notes_comment
    c = notes_comment(["危険な -- 並び --> と、改行\nを含む"])
    assert c.count("-->") == 1 and c.endswith("-->\n") and "危険な - - 並び - ->" in c


def test_注意の見出し_欠落を優先する():
    import conv_embed
    ws = ["「a.pdf」: 各シートの 1 行目を見出しにしました。", "「a.pdf」: 文字のないページがあります（3、4、5 ページ）。画像だけのページは、OCR が必要です。"]
    assert conv_embed.headline(ws) == "文字のないページがあります"
    assert conv_embed.headline(["表を推測しました。"]) == "表を推測しました"
    assert conv_embed.headline([]) == ""


def test_メール_注意は添付の一覧の直下にコメントで残る(tmp_path):
    m = _mail(); m.set_content("本文")
    m.add_attachment(b"x", maintype="application", subtype="octet-stream", filename="図面.dwg")
    m.add_attachment(_zip_bytes({"図.dwg": b"y"}), maintype="application", subtype="zip", filename="一式.zip")
    m.add_attachment("* 一\n* 二\n".encode("utf-8"), maintype="text", subtype="markdown", filename="メモ.md")
    r = convert(_save(tmp_path, m), stem="m", mail_attach_md=True, bullets=True)
    head = r.markdown.split("\n---\n")[0]
    assert "注意 1 件（変換の対象外の形式のファイルが 1 件あります）" in head            # zip の行に、何の注意かが出る
    assert "Markdown にしていません: 変換の対象外の形式です" in head
    assert head.rstrip().endswith("-->") and head.index("添付ファイル（3 件）") < head.index("<!--")   # ヘッダーの、添付の一覧の直下
    assert "箇条書きの記号" in head.split("<!--")[1]                                          # 添付 .md の注意も、親のコメントに入る
    assert "<!--" not in r.images["m_attachments/メモ.md.md"].decode("utf-8")           # 添付の変換結果の末尾には、付けない（親に書く）
    assert "<!--" in r.images["m_attachments/一式.zip.md"].decode("utf-8")              # 入れ子の zip の目次には、表の直下に付く


def test_元が_md_のときは_md_md_で書き_元のファイルを上書きしない(tmp_path):
    import convert_cli
    src = tmp_path / "メモ.md"
    src.write_text("# 題\n\n* 一\n", encoding="utf-8")
    assert convert_cli.default_stem(str(src)) == "メモ.md"
    assert convert_cli.default_stem(str(tmp_path / "議事録.docx")) == "議事録"      # .md 以外は、これまでどおり
    assert convert_cli.default_stem(str(tmp_path / "a.txt")) == "a"
    r = convert(str(src), bullets=True)
    out = convert_cli.write_result(r, str(src), str(tmp_path), force=True)           # 「上書きする」でも
    assert os.path.basename(out) == "メモ.md.md"
    assert src.read_text(encoding="utf-8") == "# 題\n\n* 一\n"                        # 元は、そのまま
    # 安全策: 万一、出力が元と同じ名前になるときは、書かない
    with pytest.raises(ConvertError):
        convert_cli.write_result(r, str(src), str(tmp_path), force=True, stem="メモ")
    assert src.read_text(encoding="utf-8") == "# 題\n\n* 一\n"


def _make_fake_bold_pdf(path, offsets):
    """同じ行を、少しずつずらして何度も描く（疑似太字・影つき）PDF。"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.cidfonts import UnicodeCIDFont
    from reportlab.pdfgen import canvas
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiKakuGo-W5"))
    c = canvas.Canvas(path, pagesize=A4)
    for dx, dy in offsets:
        c.setFont("HeiseiKakuGo-W5", 14)
        c.drawString(60 + dx, 780 + dy, "１２月度理事会報告")
        c.setFont("HeiseiKakuGo-W5", 11)
        c.drawString(60 + dx, 740 + dy, "あああ 11月分の報告です。")
    c.save()


def test_PDFの重ね打ちの文字は_1つにし_文字が混ざらない(tmp_path):
    path = str(tmp_path / "bold.pdf")
    _make_fake_bold_pdf(path, [(0, 0), (0.3, 0), (0, 0.3), (0.3, 0.3)])
    r = convert(path, notes=False)
    assert "１２月度理事会報告" in r.markdown and "あああ 11月分の報告です。" in r.markdown     # 同じ字が並ぶ「あああ」「11」は、残る
    assert r.markdown.count("理事会報告") == 1
    assert any("重ねて描かれた文字" in w for w in r.warnings)
    path2 = str(tmp_path / "plain.pdf")
    _make_fake_bold_pdf(path2, [(0, 0)])
    assert not any("重ねて" in w for w in convert(path2).warnings)                          # 重ねていなければ、何も言わない


def test_PDFの行の並びが_読む順とかけ離れていても_上から下に並べ直す():
    import conv_pdf
    L = conv_pdf._Line
    # 実物（OCR で文字を重ねた PDF）の並び: 「以上」が先頭、番号「４」と項目名が別の行
    lines = [L("以上", 10.5, 500, 100, 110, 1, x1=520), L("報告の題", 10.5, 60, 700, 711, 2, x1=110),
             L("４", 10.5, 36, 640, 650, 3, x1=46), L("本文の一行目", 10.5, 60, 600, 611, 4, x1=130),
             L("．管理員報告事項", 10.5, 47, 640, 664, 5, x1=140), L("二つ目の項目", 10.5, 60, 500, 511, 6, x1=130)]
    conv_pdf._reordered[0] = 0
    out = [l.text for l in conv_pdf._reorder(lines, 595.0)]
    assert out == ["報告の題", "４．管理員報告事項", "本文の一行目", "二つ目の項目", "以上"]
    assert conv_pdf._reordered[0] == 1
    # 順が合っているもの・段組のものは、触らない
    ok = [L("一", 10.5, 60, 700, 711, 1, x1=70), L("二", 10.5, 60, 600, 611, 2, x1=70), L("三", 10.5, 60, 500, 511, 3, x1=70)]
    assert conv_pdf._reorder(ok, 595.0) is ok
    cols = [L("右の段", 10.5, 320, 700, 711, 1, x1=400), L("左の段 1", 10.5, 40, 700, 711, 2, x1=120), L("左の段 2", 10.5, 40, 600, 611, 3, x1=120),
            L("右の段 2", 10.5, 320, 500, 511, 4, x1=400), L("左の段 3", 10.5, 40, 400, 411, 5, x1=120)]
    assert conv_pdf._reorder(cols, 595.0) is cols


def test_PDFで_右端よりかなり手前で終わる行は_そこで段落を分ける(tmp_path):
    path = str(tmp_path / "short.pdf")
    long1 = "これは本文の長い行で、右の端まで文字が続いていますので、次の行へ折り返されています。" * 1
    lines = [(11, 780, long1), (11, 766, long1), (11, 752, long1),              # 折り返された段落（右端まで届く）
             (11, 738, "ここで段落が終わります。"),                               # 短い行＝段落の終わり
             (11, 724, "（２）修繕・事故関係"), (11, 710, "特にございませんでした。"),   # 短い行どうしは、つなげない
             (11, 696, long1), (11, 682, long1), (11, 668, long1)]
    make_pdf(path, [lines])
    md = convert(path, notes=False).markdown
    assert "ここで段落が終わります。\n\n（２）修繕・事故関係\n\n特にございませんでした。" in md
    assert (long1 * 2) in md.replace("\n", "")                                     # 折り返された行は、つながる


def test_PDFの_項目が続く行は_強制改行で_プレビューでも行のまま見える(tmp_path):
    path = str(tmp_path / "items.pdf")
    make_pdf(path, [[(11, 780, "①植栽維持管理　11月10日"), (11, 766, "②駐車場保守点検　11月11日"), (11, 752, "③排水管清掃　11月24日")]])
    md = convert(path, notes=False).markdown
    assert "①植栽維持管理　11月10日  \n②駐車場保守点検　11月11日  \n③排水管清掃　11月24日" in md      # 行末の空白 2 つ＝強制改行


def test_PDFの_短い項目ばかりのページでも_行を分け_箇条書きの後の番号は段落を分ける(tmp_path):
    path = str(tmp_path / "agenda.pdf")
    make_pdf(path, [[(18, 800, "第 16 期 第 2 回理事会議案"),
                     (11, 760, "１．管理員報告、大京アステージ報告"), (11, 746, "２． 分掌報告"),
                     (11, 732, "・会計・管理業務理事：月次収支報告"), (11, 718, "・防災・防犯担当理事：委員会報告"),
                     (11, 704, "・ゴミ対策担当理事：ゴミ出しマナーについての状況報告"),
                     (11, 690, "３．その他"),
                     (11, 676, "・駐車場車両規格の件"), (11, 662, "・鳩対策の件")]])
    md = convert(path, notes=False).markdown
    assert "１．管理員報告、大京アステージ報告" in md and "\n２． 分掌報告" in md.replace("  \n", "\n").replace("\n\n", "\n")
    assert "１．管理員報告、大京アステージ報告 ２．" not in md                            # 1 行につながらない
    assert "報告\n\n３．その他" in md                                                  # 箇条書きの直後の番号は、空行で分ける（箇条書きの続きにしない）
    assert "３．その他\n\n- 駐車場車両規格の件" in md or "３．その他  \n- 駐車場車両規格の件" in md or "３．その他\n- 駐車場車両規格の件" in md


# ---------------- 出典（Markdown の先頭の HTML コメント）----------------

def test_出典_単独のファイルは_名前_フルパス_種類_日時を先頭のコメントに書く(tmp_path):
    import origin
    f = tmp_path / "見積--書.txt"
    f.write_text("本文\n", encoding="utf-8")
    md = convert(str(f), source_info=True).markdown
    assert md.startswith("<!-- Handy Convert 出典\n") and md.index("-->") < md.index("本文")
    o = origin.parse(md)
    assert o["source"] == "見積- -書.txt" and o["path"] == str(f.resolve()).replace("--", "- -") and o["type"] == "テキスト" and "converted" in o   # -- は、コメントを壊すので - - にする
    assert "container" not in o
    o2 = origin.parse(convert(str(f), source_info=True, source_path=False).markdown)
    assert "path" not in o2 and o2["source"]                                   # パスを書かない設定
    assert "<!--" not in convert(str(f)).markdown                              # 指定しなければ、付けない（ライブラリの既定）


def test_出典_zipの中_入れ子_は_入れ物の名前を_で_つなぐ(tmp_path):
    import origin
    inner = _zip_bytes({"奥/メモ.txt": b"x"})
    outer = tmp_path / "資料.zip"
    outer.write_bytes(_zip_bytes({"会計/表.txt": b"a", "内.zip": inner}))
    r = convert(str(outer), source_info=True)
    top = origin.parse(r.markdown)
    assert top["source"] == "資料.zip" and top["type"] == "zip" and "container" not in top
    a = origin.parse(r.images["資料_files/会計/表.txt.md"].decode("utf-8"))
    assert a["source"] == "会計/表.txt" and a["container"] == "資料.zip" and a["path"] == str(outer.resolve())
    z = origin.parse(r.images["資料_files/内.zip.md"].decode("utf-8"))
    assert z["source"] == "内.zip" and z["container"] == "資料.zip" and z["type"] == "zip"
    d = origin.parse(r.images["資料_files/内.zip_files/奥/メモ.txt.md"].decode("utf-8"))
    assert d["source"] == "奥/メモ.txt" and d["container"] == "資料.zip › 内.zip" and d["path"] == str(outer.resolve())


def test_出典_メールの添付は_メールの名前を入れ物にする(tmp_path):
    import origin
    m = _mail(); m.set_content("本文")
    m.add_attachment("* 一\n".encode("utf-8"), maintype="text", subtype="markdown", filename="メモ.md")
    path = _save(tmp_path, m, "見積依頼.eml")
    r = convert(path, source_info=True, mail_attach_md=True)
    top = origin.parse(r.markdown)
    assert top["source"] == "見積依頼.eml" and top["type"] == "メール"
    a = origin.parse(r.images["見積依頼_attachments/メモ.md.md"].decode("utf-8"))
    assert a["source"] == "メモ.md" and a["container"] == "見積依頼.eml" and a["path"].endswith("見積依頼.eml")
    assert "<!--" in r.markdown and r.markdown.index("出典") < r.markdown.index("# ")       # 出典は、いちばん先頭


def test_出典_注意のコメントは_出典の後ろ_最初の見出しの直後(tmp_path):
    f = tmp_path / "a.md"
    f.write_text("# 題\n\n* 一\n", encoding="utf-8")
    md = convert(str(f), source_info=True, bullets=True).markdown
    assert md.index("Handy Convert 出典") < md.index("# 題") < md.index("変換の注意")


def test_出典_貼り付けを保存するときだけ_クリップボードの出典を付ける(tmp_path):
    import conv_paste, origin
    r, used = conv_paste.paste_to_markdown("点検\n* 一\n", "", "auto", bullets=True)
    assert "<!--" not in r.markdown                                            # 画面・コピーには付けない
    html = "Version:0.9\r\nSourceURL:https://example.com/a--b\r\n<html>"
    md = conv_paste.with_origin(r.markdown, "共用部の点検", used, html)
    o = origin.parse(md)
    assert o["source"] == "クリップボード" and o["type"] == "テキスト" and o["title"] == "共用部の点検" and o["url"] == "https://example.com/a- -b"
    assert conv_paste.with_origin(md, "x", used) == md                          # 付いていれば、重ねない
    assert "url" not in origin.parse(conv_paste.with_origin("本文\n", "", "text", "<p>x</p>"))   # 取れなければ書かない


# ---------- 取り出したファイルの差し替えを反映する（refresh。差し替えを見つけるのは Handy Index）----------

def _scan_mail(tmp_path, png):
    scan = tmp_path / "scan.pdf"
    make_pdf(str(scan), [[]], image=png)
    m = _mail(); m.set_content("契約書を送ります。")
    m.add_attachment(scan.read_bytes(), maintype="application", subtype="pdf", filename="契約書.pdf")
    m.add_attachment(_docx_bytes("見積の本文"), maintype="application", subtype="vnd.openxmlformats-officedocument.wordprocessingml.document", filename="見積書.docx")
    return _save(tmp_path, m)


def _write_out(tmp_path, src, stem="メール"):
    import convert_cli
    out = tmp_path / "out"
    r = convert(src, stem=stem, mail_attach_md=True, source_info=True)
    md = convert_cli.write_result(r, src, str(out), stem=stem)
    return out, md


def test_差し替え_管理ファイルは作らない(tmp_path, png):
    out, md = _write_out(tmp_path, _scan_mail(tmp_path, png))
    assert not [p for p in out.rglob("*") if p.name.startswith(".handy")]


def test_差し替え_メールの添付を差し替えるとMarkdownと親の表と注意が更新される(tmp_path, png):
    import refresh
    out, md = _write_out(tmp_path, _scan_mail(tmp_path, png))
    folder = out / "メール_attachments"
    text = open(md, encoding="utf-8").read()
    assert "OCR が必要" in text and not (folder / "契約書.pdf.md").exists()
    make_pdf(str(folder / "契約書.pdf"), [[(20, 780, "業務委託契約書"), (11, 740, "第1条 目的を定める。")]])      # 操作者が、OCR 済みの PDF に差し替える
    res = refresh.apply_one(md, "メール_attachments/契約書.pdf", "メール_attachments/契約書.pdf")
    assert res["state"] == "ok"
    assert "業務委託契約書" in (folder / "契約書.pdf.md").read_text(encoding="utf-8")
    text = open(md, encoding="utf-8").read()
    assert "[契約書.pdf.md]" in text and "OCR が必要" not in text and "[見積書.docx.md]" in text      # 別の添付の行は、そのまま
    from origin import parse
    o = parse((folder / "契約書.pdf.md").read_text(encoding="utf-8"))
    assert o["source"] == "契約書.pdf" and o["container"] == "メール.eml" and o["type"] == "PDF"      # 出典は、親のメールを指す


def test_差し替え_名前と拡張子が変わった場合も_指定されれば反映する(tmp_path, png):
    import refresh
    out, md = _write_out(tmp_path, _scan_mail(tmp_path, png))
    folder = out / "メール_attachments"
    os.remove(folder / "契約書.pdf")
    make_pdf(str(folder / "契約書_ocr.pdf"), [[(11, 740, "改名した OCR 結果の本文")]])
    refresh.apply_one(md, "メール_attachments/契約書.pdf", "メール_attachments/契約書_ocr.pdf")
    text = open(md, encoding="utf-8").read()
    assert "契約書_ocr.pdf" in text and "契約書.pdf)" not in text and (folder / "契約書_ocr.pdf.md").exists()
    assert "改名した OCR 結果の本文" in (folder / "契約書_ocr.pdf.md").read_text(encoding="utf-8")


def test_差し替え_同じ表題のメール_指定した親だけが変わる(tmp_path, png):
    import refresh, convert_cli
    src = _scan_mail(tmp_path, png)
    out = tmp_path / "out"
    for stem in ("メール", "メール (1)"):
        r = convert(src, stem=stem, mail_attach_md=True, source_info=True)
        convert_cli.write_result(r, src, str(out), stem=stem)
    make_pdf(str(out / "メール (1)_attachments" / "契約書.pdf"), [[(11, 740, "改訂版の本文")]])
    refresh.apply_one(str(out / "メール (1).md"), "メール (1)_attachments/契約書.pdf", "メール (1)_attachments/契約書.pdf")
    assert "OCR が必要" in (out / "メール.md").read_text(encoding="utf-8")                   # 通番なしのほうは、変わらない
    assert "OCR が必要" not in (out / "メール (1).md").read_text(encoding="utf-8")


def test_差し替え_zipの目次と数え直し(tmp_path, png):
    import refresh, convert_cli
    scan = tmp_path / "s.pdf"
    make_pdf(str(scan), [[]], image=png)
    z = _zip_file(tmp_path, {"資料/ok.txt": b"ok", "資料/スキャン.pdf": scan.read_bytes()})
    out = tmp_path / "out"
    r = convert(z, stem="z", source_info=True)
    md = convert_cli.write_result(r, z, str(out), stem="z")
    assert "変換できなかった 1 件" in open(md, encoding="utf-8").read()
    make_pdf(str(out / "z_files" / "資料" / "スキャン.pdf"), [[(11, 740, "OCR 済みの本文です")]])
    res = refresh.apply_one(md, "z_files/資料/スキャン.pdf", "z_files/資料/スキャン.pdf")
    assert res["state"] == "ok"
    text = open(md, encoding="utf-8").read()
    assert "変換: 2 件 ／ 変換できなかった 0 件" in text and "原本:" not in text.split("## 内容")[1]
    assert "OCR 済みの本文です" in (out / "z_files" / "資料" / "スキャン.pdf.md").read_text(encoding="utf-8")


def test_差し替え_行が見つからなければ_何も壊さず知らせる(tmp_path, png):
    import refresh
    out, md = _write_out(tmp_path, _scan_mail(tmp_path, png))
    before = open(md, encoding="utf-8").read()
    res = refresh.apply_one(md, "メール_attachments/無い.pdf", "メール_attachments/無い.pdf")
    assert res["state"] == "ng" and open(md, encoding="utf-8").read() == before


def test_msg_RTFの中に符号化できないバイトがあっても_日本語は化けない():
    import conv_msg
    rtf = (b"{\\rtf1\\ansi\\ansicpg932\\fromhtml1 {\\fonttbl{\\f0 MS PGothic;}}\\uc1\\pard\\plain "
           b"{\\*\\htmltag64 <p>}\\htmlrtf {\\htmlrtf0 \\'88\\'a4\\'90\\'7b\\'82\\'b3\\'82\\'f1 "
           b"{\\*\\htmltag84 <span style='font-family:Wingdings'>}\\htmlrtf {\\htmlrtf0 \\'e0"
           b"{\\*\\htmltag92 </span>}\\htmlrtf }\\htmlrtf0 \\'82\\'b1\\'82\\'f1\\'82\\'c9\\'82\\'bf\\'82\\'cd}")
    html = conv_msg.extract_html(rtf)
    assert "愛須さん" in html and "こんにちは" in html                  # 1 か所の変換できないバイトで、全体が cp1252 で読まれない


def test_msg_RTFのフォントごとの文字集合で読む_簡体字フォントの引用はGBK():
    import conv_msg
    gbk = "⑴過去25年間に".encode("gbk")
    esc = b"".join(b"\\'%02x" % c for c in gbk)
    rtf = (b"{\\rtf1\\ansi\\ansicpg932\\fromhtml1 {\\fonttbl{\\f0\\fswiss\\fcharset128 MS PGothic;}"
           b"{\\f6\\fswiss\\fcharset134 Simsun;}}\\uc1\\pard\\plain\\f0 "
           b"{\\*\\htmltag64 <div>}\\htmlrtf {\\htmlrtf0 \\'82\\'b1\\'82\\'f1\\'82\\'c9\\'82\\'bf\\'82\\'cd"
           b"{\\*\\htmltag64 <div>}\\htmlrtf {\\htmlrtf0 \\htmlrtf{\\f6\\htmlrtf0 " + esc + b"\\htmlrtf\\f0}\\htmlrtf0 "
           b"{\\*\\htmltag72 </div>}\\htmlrtf }\\htmlrtf0 \\'82\\'b1\\'82\\'f1}")
    html = conv_msg.extract_html(rtf)
    assert "こんにちは" in html and "⑴過去25年間に" in html and html.rstrip().endswith("こん")


def test_html_場所の空の画像は_壊れた画像のアイコンにせず_書かない(tmp_path):
    p = tmp_path / "a.html"
    p.write_text("<html><body><p>本文です</p><img alt='画像' src=''><img alt='画像'></body></html>", encoding="utf-8")
    r = convert(str(p))
    assert "![" not in r.markdown and "本文です" in r.markdown
    assert any("画像の場所（src）が空の画像が 2 点あります" in w for w in r.warnings)

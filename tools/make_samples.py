"""画面の写真用に、見本の文書を作る。    python tools/make_samples.py <出力フォルダー>"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "tests"))
from test_convert import grid, make_pdf, make_table_pdf   # noqa: E402
import conftest                                            # noqa: E402

d = sys.argv[1]
os.makedirs(d, exist_ok=True)
with open(os.path.join(d, "お知らせ.html"), "w", encoding="utf-8") as f:
    f.write("<html><body><nav>ホーム | 案内</nav><main><h1>共用部の点検のお知らせ</h1><p>下記のとおり点検を行います。</p>"
            "<table><tr><th>日付</th><th>内容</th></tr><tr><td>9月6日</td><td>電気設備</td></tr></table></main></body></html>")
import docx
doc = docx.Document(); doc.add_heading("理事会議事録", 1); doc.add_paragraph("第5回理事会の議事です。")
doc.add_heading("議題1", 2); doc.add_paragraph("修繕計画について審議した。", style="List Bullet"); doc.save(os.path.join(d, "議事録.docx"))
import openpyxl
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "収支"
for r in [["科目", "予算", "決算"], ["管理費", 1000, 1100], ["修繕費", 500, 840]]:
    ws.append(r)
wb.save(os.path.join(d, "収支計算書.xlsx"))
from pptx import Presentation
p = Presentation(); s = p.slides.add_slide(p.slide_layouts[1]); s.shapes.title.text = "総会のご案内"
s.placeholders[1].text_frame.text = "日時: 5月10日"; p.save(os.path.join(d, "総会資料.pptx"))


def build(c):
    c.drawString(60, 790, "号室ごとの負担額です。")
    xs, ys = [60, 200, 340], [760, 730, 700, 670]
    grid(c, xs, ys)
    for r, row in enumerate([["号室", "月額"], ["101", "10,100"], ["102", "20,900"]]):
        for k, t in enumerate(row):
            c.drawString(xs[k] + 6, ys[r] - 20, t)


make_table_pdf(os.path.join(d, "負担額.pdf"), build)
png = os.path.join(d, "_x.png"); open(png, "wb").write(conftest.png_bytes())
make_pdf(os.path.join(d, "スキャン.pdf"), [[]], image=png)
os.remove(png)
# AI チャットの回答を保存したような Markdown（箇条書きの記号がばらばら）
with open(os.path.join(d, "AIの回答.md"), "w", encoding="utf-8") as f:
    f.write("## 点検の手順\n\n* 事前に住民へ周知する\n・当日は立ち会う\n+ 結果を掲示する\n")
# ブラウザーの「ページを保存（単一ファイル）」に似た MHTML
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.image import MIMEImage
m = MIMEMultipart("related")
h = MIMEText("<html><head><meta charset='utf-8'></head><body><h1>管理規約の改正について</h1>"
             "<p>理事会で<b>承認</b>されました。</p><img src='p.png' alt='図'></body></html>", "html", "utf-8")
h["Content-Location"] = "https://example.com/news/kiyaku.html"; m.attach(h)
im = MIMEImage(conftest.png_bytes(), "png"); im["Content-Location"] = "https://example.com/news/p.png"; m.attach(im)
with open(os.path.join(d, "規約の改正.mhtml"), "wb") as f:
    f.write(m.as_bytes())
# 添付つきのメール（スキャン PDF の原本を、リンクで残す）
from email.message import EmailMessage
mm = EmailMessage()
mm["From"] = "山田 太郎 <yamada@example.com>"; mm["To"] = "鈴木 花子 <suzuki@example.com>"
mm["Subject"] = "12月の定例会議について"; mm["Date"] = "Mon, 14 Dec 2026 10:00:00 +0900"
mm.set_content("お疲れ様です。山田です。\n日程を以下にまとめました。\n\n・12/20 10:00 会議室A\n・12/27 14:00 オンライン\n\n資料は添付のとおりです。\n\n山田 太郎\n株式会社サンプル\n")
with open(os.path.join(d, "スキャン.pdf"), "rb") as f:
    mm.add_attachment(f.read(), maintype="application", subtype="pdf", filename="議事録（スキャン）.pdf")
with open(os.path.join(d, "定例会議のお知らせ.eml"), "wb") as f:
    f.write(mm.as_bytes())
# Outlook の .msg（組み立てた見本。実物は私的なので使わない）
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "tests"))
import msgbuilder   # noqa: E402
with open(os.path.join(d, "見積の依頼.msg"), "wb") as f:
    f.write(msgbuilder.make_msg(subject="見積の依頼", body="お世話になっております。\r\n見積書をお送りください。\r\n\r\n山田 太郎\r\n株式会社サンプル\r\n",
                                attachments=[{"name": "仕様書.pdf", "data": open(os.path.join(d, "スキャン.pdf"), "rb").read(), "ctype": "application/pdf"}]))
# 旧 Office（LibreOffice Portable があるときだけ）
import conv_legacy, subprocess, tempfile   # noqa: E402
so = conv_legacy.find_soffice()
if so:
    tmp = tempfile.mkdtemp()
    subprocess.run([so, "--headless", "--norestore", "-env:UserInstallation=file:///" + tmp.replace("\\", "/") + "/p",
                    "--convert-to", "xls", "--outdir", d, os.path.join(d, "収支計算書.xlsx")], capture_output=True, timeout=180)
    os.replace(os.path.join(d, "収支計算書.xls"), os.path.join(d, "旧形式の収支表.xls"))
# zip（目次の見本。変換できるもの・できないもの・取り出さないものを、1 つずつ入れる）
import zipfile   # noqa: E402
with zipfile.ZipFile(os.path.join(d, "管理組合の資料.zip"), "w", zipfile.ZIP_DEFLATED) as z:
    z.write(os.path.join(d, "議事録.docx"), "総会/議事録.docx")
    z.write(os.path.join(d, "収支計算書.xlsx"), "会計/収支計算書.xlsx")
    z.write(os.path.join(d, "スキャン.pdf"), "会計/領収書のスキャン.pdf")
    z.writestr("LICENSE", "利用規約（見本）\n".encode("utf-8"))
    z.writestr("図面/配置図.dwg", b"DWG")
    z.writestr("setup.exe", b"MZ")
print(d)

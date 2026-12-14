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
print(d)

"""フォルダーを、目次つきで、階層を保って変換する（conv_folder）。"""
import os
import re

import pytest

import convert_cli
import origin
from converter import convert


def tree(tmp_path):
    root = tmp_path / "入出金 v1.2"
    for rel, txt in [("請求書/2025/12/a.txt", "請求A"), ("請求書/2025/12/明細 (1).txt", "明細1"), ("明細書/2026/01/明細 (1).txt", "明細2"),
                     ("明細書/b.html", "<h1>見出しB</h1><p>本文B</p>"), ("直下.txt", "直下"), ("画像/x.png", "x"), ("~$lock.docx", "x"), ("Thumbs.db", "x")]:
        p = root / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(txt, encoding="utf-8")
    return str(root)


def write(tmp_path, r, root):
    out = tmp_path / "out"
    md = convert_cli.write_result(r, root, str(out), True, stem=convert_cli.default_stem(root))
    return out, md


def rels(out):
    return sorted(os.path.relpath(os.path.join(d, f), out).replace("\\", "/") for d, _, fs in os.walk(out) for f in fs)


def test_階層ごとに目次ができ_同名のファイルが連番にならない(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    out, md = write(tmp_path, r, root)
    got = rels(out)
    assert os.path.basename(md) == "入出金 v1.2.md"                       # 名前の「.2」を、拡張子として落とさない
    for want in ["入出金 v1.2_files/請求書.md", "入出金 v1.2_files/2025.md", "入出金 v1.2_files/12.md",
                 "入出金 v1.2_files/明細 (1) (12).txt.md", "入出金 v1.2_files/明細 (1) (01).txt.md",
                 "入出金 v1.2_files/直下.txt.md", "入出金 v1.2_files/b.html.md"]:
        assert want in got, want
    assert not any("(2)" in g for g in got)                              # 同じ名前は、場所で区別する（連番にしない）
    assert not any("_files/" in g.split("入出金 v1.2_files/", 1)[-1] for g in got if g.startswith("入出金 v1.2_files/"))   # 平ら（階層の入れ子の置き場は作らない）
    assert not any(g.endswith(".png") or "lock" in g or "Thumbs" in g for g in got)   # 原本は、コピーしない。管理用のファイルは、変換しない


def test_目次は直下だけ_原本のリンクがあり_管理用のファイルの件数を言う(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    top = r.markdown
    assert "| 場所 | 種類 | 変換結果 | 状態 | 原本 |" in top
    assert "| 請求書/ | フォルダー | [請求書.md](<入出金 v1.2_files/請求書.md>) | 変換 1 件 |" in top
    assert "2025" not in top and "12/" not in top                         # 直下だけ（中のフォルダーの中身は、そのフォルダーの目次）
    assert "file:///" in top and "直下.txt" in top
    assert "管理用のファイル" in top and "2 件" in top
    assert "原本は、元の場所にあります" in " ".join(r.warnings)


def test_出典の_path_は_そのファイル自身で_container_は階層(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    out, _ = write(tmp_path, r, root)
    f = out / "入出金 v1.2_files" / "a.txt.md"
    o = origin.parse(f.read_text(encoding="utf-8"))
    assert o["source"] == "a.txt" and o["path"] == os.path.join(root, "請求書", "2025", "12", "a.txt")
    assert o["container"] == "入出金 v1.2 › 請求書 › 2025 › 12" and o["type"] == "テキスト"
    sub = origin.parse((out / "入出金 v1.2_files" / "請求書.md").read_text(encoding="utf-8"))
    assert sub["type"] == "フォルダー" and sub["path"].endswith("請求書")


def test_HTML_も変換できる_原本は取り出さないので(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    out, _ = write(tmp_path, r, root)
    assert "見出しB" in (out / "入出金 v1.2_files" / "b.html.md").read_text(encoding="utf-8")


def test_元のパスを書かない設定では_出典のパスも_原本の列も出さない(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True, source_path=False)
    assert "file:///" not in r.markdown and "原本 |" not in r.markdown
    out, _ = write(tmp_path, r, root)
    for d, _, fs in os.walk(out):
        for f in fs:
            assert "path:" not in (open(os.path.join(d, f), encoding="utf-8").read().split("-->")[0])


def test_変換できないものは_目次に残り_黙って落とさない(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    out, _ = write(tmp_path, r, root)
    sub = (out / "入出金 v1.2_files" / "画像.md").read_text(encoding="utf-8")
    assert "x.png" in sub and "変換の対象外" in sub and "file:///" in sub
    assert any("x.png" in w for w in r.warnings)


def test_zip_を含むフォルダー(tmp_path):
    import zipfile
    root = tmp_path / "資料"
    root.mkdir()
    with zipfile.ZipFile(root / "中.zip", "w") as z:
        z.writestr("z.txt", "ジップの中")
    r = convert(str(root), source_info=True)
    out, _ = write(tmp_path, r, str(root))
    got = rels(out)
    assert "資料_files/中.zip.md" in got and "資料_files/中.zip_files/z.txt.md" in got
    o = origin.parse((out / "資料_files" / "中.zip_files" / "z.txt.md").read_text(encoding="utf-8"))
    assert o["path"] == str(root / "中.zip") and o["container"] == "資料 › 中.zip"


def test_画面の裏側_フォルダーは_設定に従って_1つの項目か_中のファイルか(tmp_path, monkeypatch):
    import handy_convert as hc
    monkeypatch.setenv("APPDATA", str(tmp_path / "ad"))
    root = tree(tmp_path)
    a = hc.Api()
    r = a.add_paths([root], "index")
    assert r["added"] == 1 and a._items[0]["kind"] == "フォルダー" and a._items[0]["name"] == "入出金 v1.2"
    b = hc.Api()
    r = b.add_paths([root], "each")
    assert r["added"] >= 5 and all(i["kind"] != "フォルダー" for i in b._items)
    assert a.add_paths([root], "index")["added"] == 0                      # 同じフォルダーは、二重に足さない


def test_出典に_フォルダーの中身の目印_via_が付く(tmp_path):
    root = tree(tmp_path)
    r = convert(root, source_info=True)
    out, _ = write(tmp_path, r, root)
    f = out / "入出金 v1.2_files" / "a.txt.md"
    assert origin.parse(f.read_text(encoding="utf-8"))["via"] == "フォルダー"
    assert origin.parse((out / "入出金 v1.2_files" / "請求書.md").read_text(encoding="utf-8"))["via"] == "フォルダー"
    assert "via" not in origin.parse(r.markdown)                          # 最上位の目次は、ふつうの文書と同じ場所にある


def test_同じ名前は_場所で区別し_名前が長ければ短くする_階層は出典に残る(tmp_path):
    root = tmp_path / "管理"
    for rel in ["明細/2025/10/入出金明細書.txt", "明細/2025/11/入出金明細書.txt", "明細/2026/10/入出金明細書.txt", "長い/" + "あ" * 120 + ".txt"]:
        p = root / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text("残高 " + rel, encoding="utf-8")
    r = convert(str(root), source_info=True)
    out, md = write(tmp_path, r, str(root))
    got = rels(out)
    docs = [g for g in got if "入出金明細書" in g]
    assert len(docs) == 3 and len(set(docs)) == 3
    assert all("(" in g for g in docs)                                    # 同じ名前は、場所を足して区別する
    assert not any("(2)" in g for g in got)
    assert all(g.count("/") <= 1 for g in got)                           # 平ら（置き場は 1 段）
    cont = sorted(origin.parse((out / g).read_text(encoding="utf-8"))["container"] for g in docs)
    assert cont == ["管理 › 明細 › 2025 › 10", "管理 › 明細 › 2025 › 11", "管理 › 明細 › 2026 › 10"] or [c.split(" › ", 1)[-1] for c in cont] == ["明細 › 2025 › 10", "明細 › 2025 › 11", "明細 › 2026 › 10"]
    assert len([g for g in got if g.startswith(os.path.basename(md)[:-3]) and "10" in os.path.basename(g) and "入出金" not in g]) == 2   # フォルダー「10」の目次も、2 つ区別される
    assert all(len(os.path.basename(g)) < 100 for g in got)                # 長い名前は短くなる
    assert "短くした" in " ".join(r.warnings)


def test_原本へのリンクの行が_文書の先頭に入り_設定で切れる_zipの中には入らない(tmp_path):
    import zipfile
    root = tmp_path / "資料"
    (root / "明細").mkdir(parents=True)
    (root / "明細" / "請求 書.txt").write_text("本文です", encoding="utf-8")
    with zipfile.ZipFile(root / "明細" / "中.zip", "w") as z:
        z.writestr("z.txt", "zip の中")
    r = convert(str(root), source_info=True)
    out, md = write(tmp_path, r, str(root))
    doc = (out / "資料_files" / "請求 書.txt.md").read_text(encoding="utf-8")
    body = doc.split("-->", 1)[1].strip().split("\n")
    assert body[0].startswith("原本: [請求 書.txt](<file:///") and body[0].endswith("請求 書.txt>)")      # 出力先が分からないとき（API）は、絶対パス     # 見出しの無い文書は、先頭
    (root / "明細" / "見出し.html").write_text("<h1>題です</h1><p>本文</p>", encoding="utf-8")
    h = convert(str(root / "明細" / "見出し.html"), source_info=True).markdown.split("-->", 1)[1].strip().split("\n")
    assert h[0] == "# 題です" and h[2].startswith("原本: [見出し.html]")           # 見出しのある文書は、最初の見出しの下
    inner = (out / "資料_files" / "中.zip_files" / "z.txt.md").read_text(encoding="utf-8")
    assert "原本:" not in inner                                            # zip の中には、ファイルとしての原本が無い
    assert "原本:" not in (out / "資料_files" / "明細.md").read_text(encoding="utf-8").split("-->", 1)[1].split("\n## ")[0]    # フォルダーの目次にも、入れない
    r2 = convert(str(root), source_info=True, source_link=False)
    out2 = tmp_path / "o2"
    convert_cli.write_result(r2, str(root), str(out2), True, stem="資料")
    assert "原本:" not in (out2 / "資料_files" / "請求 書.txt.md").read_text(encoding="utf-8")
    r3 = convert(str(root), source_info=True, source_path=False)
    out3 = tmp_path / "o3"
    convert_cli.write_result(r3, str(root), str(out3), True, stem="資料")
    assert "原本:" not in (out3 / "資料_files" / "請求 書.txt.md").read_text(encoding="utf-8")     # パスを書かない設定のときは、リンクも書かない
    single = convert(str(root / "明細" / "請求 書.txt"), source_info=True)
    assert "原本: [請求 書.txt](<file:///" in single.markdown


def test_原本へのリンクは_同じドライブなら相対パス_出力先が違うドライブなら絶対パスで警告(tmp_path):
    root = tmp_path / "資料"
    (root / "明細").mkdir(parents=True)
    (root / "明細" / "請求 書.txt").write_text("本文です", encoding="utf-8")
    out = tmp_path / "出力"
    r = convert(str(root), source_info=True, out_dir=str(out))
    convert_cli.write_result(r, str(root), str(out), True, stem="資料")
    body = (out / "資料_files" / "請求 書.txt.md").read_text(encoding="utf-8").split("-->", 1)[1].strip().split("\n")[0]
    assert body == "原本: [請求 書.txt](<../../資料/明細/請求 書.txt>)"      # 文書の置き場（出力/資料_files）から見た位置。利用者名などは入らない
    assert str(tmp_path).replace("\\", "/") not in body and not any("絶対パス" in w for w in r.warnings)
    # 同じ場所に書く単独の変換
    f = root / "明細" / "請求 書.txt"
    s = convert(str(f), source_info=True, out_dir=str(f.parent))
    assert "原本: [請求 書.txt](<請求 書.txt>)" in s.markdown
    # ドライブが違う（relpath が ValueError になる）ときは、絶対パスにして、警告を出す
    import os, origin
    real = os.path.relpath
    def other_drive(*a, **k):
        raise ValueError("path is on mount 'D:', start on mount 'C:'")
    os.path.relpath = other_drive
    try:
        d = convert(str(f), source_info=True, out_dir=str(f.parent))
    finally:
        os.path.relpath = real
    assert "(<file:///" in d.markdown and any("絶対パス" in w for w in d.warnings)


def test_パスが260文字を超える深い階層の文書も_変換できる(tmp_path):
    import os, sys
    if os.name != "nt":
        return
    root = str(tmp_path / "資料")
    d = root
    for i in range(14):
        d = os.path.join(d, "第%d階層のとても長いフォルダー名です" % i)
    assert len(d) > 280
    os.makedirs("\\\\?\\" + d)
    with open("\\\\?\\" + os.path.join(d, "最深の文書.txt"), "w", encoding="utf-8") as f:
        f.write("本文です")
    out = str(tmp_path / "出力")
    r = convert(root, source_info=True, out_dir=out)
    convert_cli.write_result(r, root, out, True, stem="資料")
    assert not any("読めませんでした" in w for w in r.warnings)
    doc = (tmp_path / "出力" / "資料_files" / "最深の文書.txt.md").read_text(encoding="utf-8")
    assert "本文です" in doc and "\\\\?\\" not in doc               # 読むときだけ使う接頭辞が、出典やリンクに入らない
    assert "container: 資料 › 第0階層のとても長いフォルダー名です" in doc


def test_出力先が深くて260文字を超えても_書ける(tmp_path):
    import os
    if os.name != "nt":
        return
    root = tmp_path / "資料"
    root.mkdir()
    (root / ("あ" * 150 + ".txt")).write_text("本文", encoding="utf-8")
    out = str(tmp_path)
    while len(out) < 230:
        out = os.path.join(out, "出力先の深いフォルダー")
    r = convert(str(root), source_info=True, out_dir=out)
    convert_cli.write_result(r, str(root), out, True, stem="資料")
    names = os.listdir("\\\\?\\" + os.path.join(out, "資料_files"))
    assert len(names) == 1 and names[0].endswith(".txt.md") and "~" in names[0]       # 長い名前は、短くして、識別用の文字を付ける


def test_出典は_空白が2つ続く名前も_元のまま書き_読み戻せる(tmp_path):
    import origin
    root = tmp_path / "資料"
    root.mkdir()
    (root / "Re  次期 役員--案内.txt").write_text("本文です", encoding="utf-8")
    r = convert(str(root), source_info=True, out_dir=str(tmp_path / "o"))
    convert_cli.write_result(r, str(root), str(tmp_path / "o"), True, stem="資料")
    doc = (tmp_path / "o" / "資料_files" / "Re  次期 役員--案内.txt.md").read_text(encoding="utf-8")
    o = origin.parse(doc)
    assert o["source"] == "Re  次期 役員--案内.txt" and o["path"] == str(root / "Re  次期 役員--案内.txt")
    assert os.path.exists(o["path"]) and doc.count("-->") == 1


def test_ドロップのタブで足したものは_原本リンクも出典の元のパスも書かず_保存先が必要(tmp_path):
    import handy_convert
    f = tmp_path / "メール.txt"
    f.write_text("本文", encoding="utf-8")
    a = handy_convert.Api()
    assert a.add_paths([str(f)], "each", "drop")["added"] == 1
    assert a.add_paths([str(f)], "each", "pick")["added"] == 1                    # 同じファイルでも、タブが違えば、別の項目（リンクの有無が違う）
    assert "保存先" in a.start({"out_dir": ""}, "drop")["error"]                  # ドロップは、元の場所が分からないので、保存先が必要
    out = tmp_path / "出力"
    assert a.start({"out_dir": str(out), "exists": "overwrite"}, "drop")["started"] == 1       # 変換するのは、そのタブの分だけ
    import time
    while a._running():
        time.sleep(0.1)
    d = (out / "メール.md").read_text(encoding="utf-8")
    assert "原本:" not in d and "path: " not in d.split("-->")[0] and "source: メール.txt" in d
    assert a.start({"out_dir": str(tmp_path / "出力2"), "exists": "overwrite"}, "pick")["started"] == 1
    while a._running():
        time.sleep(0.1)
    p = (tmp_path / "出力2" / "メール.md").read_text(encoding="utf-8")
    assert "原本: [メール.txt](" in p and "path: " in p.split("-->")[0]                    # 選んだものには、リンクが付く
    a.clear_items("drop")
    assert [i["via"] for i in a.poll()["items"]] == ["pick"]

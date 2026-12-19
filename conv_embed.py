"""文書の中に入っているファイル（メールの添付・zip の中身）を取り出し、順に Markdown にする共通部品。

使い手: conv_mail（添付の変換。選択式）、conv_archive（zip を入力にしたとき）。

方針（Handy 共通。CLAUDE.md の設計方針と同じ）:
- 変換できなかったもの・取り出さなかったものを、黙って通さない。目次の「状態」と、注意（warnings）に書く。
- 変換できなかった文書は、原本を残してリンクする（スキャン PDF などを失わない）。
- 実行できる形式（.exe .js など）と、ブラウザーで開くと動く形式（.html など）は、取り出さない。
- zip の入れ子は、段数を制限する（既定 2 段、1〜3 を選べる）。合計サイズ・件数・圧縮率にも歯止めを掛ける。
- 展開先は、決まったフォルダーの中だけ（`..`・絶対パス・ドライブ名のあるパスは拒否）。

出力の形:
    <folder>/<場所>/<名前>.md              … 変換結果（画像は <名前>_images/ 、メールの添付は <名前>_attachments/）
    <folder>/<場所>/<名前>.zip.md          … 入れ子の zip の目次（中身は <名前>.zip_files/ 以下）
    原本は、変換できなかったものだけ置く（options["archive_originals"] が真なら、変換できたものも置く）
"""
import io
import os
import posixpath
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass

from converter import ConvertError, NeedsOcr, convert, kind_of, md_link

# 取り出すと危険な形式（開くと実行される・実行を仕込める）。リンクを貼らず、名前だけ書く
DANGEROUS = {
    ".exe", ".com", ".scr", ".pif", ".bat", ".cmd", ".msi", ".msp", ".dll", ".cpl", ".jar",
    ".js", ".jse", ".vbs", ".vbe", ".wsf", ".wsh", ".ps1", ".psm1", ".lnk", ".hta", ".reg",
    ".inf", ".gadget", ".application", ".appref-ms", ".chm", ".iso", ".img", ".vhd",
    ".html", ".htm", ".xhtml", ".mht", ".mhtml", ".svg",          # ブラウザーで開くと、スクリプトが動く（フィッシングの定番）
}
_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {"COM%d" % i for i in range(1, 10)} | {"LPT%d" % i for i in range(1, 10)}

DEFAULT_DEPTH = 2                      # zip（とメールの添付のメール）の入れ子を、何段まで開くか
MAX_DEPTH = 3
MAX_TOTAL = 200 * 1024 * 1024          # 1 回の変換で展開する合計（バイト）
MAX_MEMBER = 100 * 1024 * 1024         # 1 ファイルの大きさ
MAX_MEMBERS = 200                      # 1 つの zip から出すファイルの数
MAX_DOCS = 1000                        # 1 回の変換で、変換する文書の数
MAX_RATIO = 1000                       # 圧縮率（これを超え、かつ大きいものは、展開しない）

_LOSSY = ("文字のない", "文字が無く", "残っています", "省きました", "落とし", "取り出していません", "読めません", "展開していません")


def headline(warnings):
    """注意の見出し（短い 1 句）。内容が欠けるものを優先する（「注意 3 件」だけでは、欠落に気付けない）。"""
    if not warnings:
        return ""
    w = next((x for x in warnings if any(k in x for k in _LOSSY)), warnings[0])
    w = w.split("：", 1)[-1] if w.startswith("「") else w          # 「ファイル名」: の部分は、一覧では要らない
    w = w.split(": ", 1)[-1] if w.startswith("「") else w
    for sep in ("（", "。"):
        w = w.split(sep, 1)[0]
    return w if len(w) <= 36 else w[:36] + "…"


_KIND_LABEL = {"html": "HTML", "mhtml": "MHTML", "mail": "メール", "docx": "Word", "xlsx": "Excel", "pptx": "PowerPoint",
               "pdf": "PDF", "legacy": "旧Office", "table": "表", "json": "JSON", "ipynb": "Jupyter", "text": "テキスト",
               "archive": "zip"}


def safe_name(name, fallback):
    """ファイル名として安全な形にする（禁止文字・予約名・長すぎる名前）。"""
    name = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", (name or "").strip()).strip(" .")
    if not name:
        name = fallback
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    if stem.upper() in _RESERVED:
        stem = "_" + stem
    if len(stem) > 100:
        stem = stem[:100]
    return stem + ("." + ext if ext else "")


def human_size(n):
    if n < 1024:
        return "%d B" % n
    if n < 1024 * 1024:
        return "%.0f KB" % (n / 1024)
    return "%.1f MB" % (n / 1024 / 1024)


def max_depth(options):
    try:
        d = int(options.get("archive_depth") or DEFAULT_DEPTH)
    except (TypeError, ValueError):
        d = DEFAULT_DEPTH
    return max(1, min(MAX_DEPTH, d))


class Budget:
    """1 回の変換（最上位の 1 ファイル）の中で、展開した量と、変換した数を数える。"""

    def __init__(self):
        self.bytes = 0
        self.docs = 0
        self.max_docs = MAX_DOCS
        self.notified = False


@dataclass
class Member:
    path: str            # 場所（zip の中のパス、またはメールの添付の名前）。区切りは /
    data: bytes = None   # None なら、取り出せなかった（note に理由）
    note: str = ""
    orig: str = None     # すでに原本を置いてあるときの、書き出す相対パス（メールの添付）
    src: str = None      # 元の場所にある原本のパス（フォルダーの変換）。原本は、コピーせず、目次からこのパスへリンクする
    out_name: str = None # 書き出す名前（フォルダーの変換: 同じ名前を区別するため、原本の名前に、場所を足したもの）。無ければ path の最後


def looks_text(data):
    """拡張子の無いファイルが、文字だけのファイル（LICENSE・README など）か。先頭を見て、制御文字（NUL）が無く、
    UTF-8（BOM つき可）か cp932 として読めれば、文字とみなす。空のファイルは、文字とみなさない。"""
    head = data[:8192]
    if not head.strip() or b"\0" in head:
        return False
    for enc in ("utf-8-sig", "cp932"):
        try:
            head.decode(enc) if len(data) <= 8192 else _decode_partial(head, enc)
            return True
        except UnicodeDecodeError:
            continue
    return False


def _decode_partial(head, enc):
    import codecs
    codecs.getincrementaldecoder(enc)("strict").decode(head, final=False)      # 末尾が、文字の途中で切れていてもよい


def _clean_path(name):
    """zip の中のパスを、安全な相対パスの部品に分ける。危険なら None。"""
    name = (name or "").replace("\\", "/")
    parts = [p for p in name.split("/") if p not in ("", ".")]
    if not parts or any(p == ".." for p in parts) or re.match(r"^[A-Za-z]:", parts[0]) or name.startswith("/"):
        return None
    return [safe_name(p, "名前なし") for p in parts]


def _decode_name(info):
    """zip の名前。UTF-8 の印が無い名前は、日本語 Windows が作った cp932 のことが多いので、読み替える。"""
    name = info.filename
    if not (info.flag_bits & 0x800):
        try:
            return name.encode("cp437").decode("cp932")
        except (UnicodeEncodeError, UnicodeDecodeError):
            return name
    return name


def read_zip(source, budget):
    """zip（パス、または BytesIO）の中身を [Member] にする。(members, 注意の文言の一覧) を返す。壊れていれば ConvertError。"""
    try:
        zf = zipfile.ZipFile(source)
    except zipfile.BadZipFile:
        raise ConvertError("zip を読み取れませんでした（壊れているか、zip ではありません）。")
    members, warns = [], []
    with zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            name = _decode_name(info)
            base = posixpath.basename(name.replace("\\", "/"))
            if name.startswith("__MACOSX/") or base in (".DS_Store", "Thumbs.db", "desktop.ini") or base.startswith("~$"):
                continue                                              # OS やアプリが勝手に作った付属物。文書ではない
            if len(members) >= MAX_MEMBERS:
                warns.append("zip の中のファイルが %d 件を超えるため、残りは展開していません。" % MAX_MEMBERS)
                break
            if info.flag_bits & 1:
                members.append(Member(name, None, "パスワード付きのため、展開できません"))
            elif info.file_size > MAX_MEMBER:
                members.append(Member(name, None, "大きすぎるため（%s）、展開していません" % human_size(info.file_size)))
            elif budget.bytes + info.file_size > MAX_TOTAL:
                members.append(Member(name, None, "展開する合計の上限（%s）を超えるため、展開していません" % human_size(MAX_TOTAL)))
            elif info.compress_size and info.file_size > 10 * 1024 * 1024 and info.file_size / info.compress_size > MAX_RATIO:
                members.append(Member(name, None, "圧縮率が異常に高いため、展開していません"))
            else:
                try:
                    data = zf.read(info)
                except (RuntimeError, zipfile.BadZipFile, NotImplementedError, OSError, EOFError) as e:
                    members.append(Member(name, None, "展開できませんでした（%s）" % (type(e).__name__,)))
                    continue
                budget.bytes += len(data)
                members.append(Member(name, data))
    return members, warns


def _put(images, rel, data):
    """書き出す先に、同じ名前があれば (2) を付けて、置く。置いた相対パスを返す。"""
    stem, dot, ext = rel.rpartition(".")
    if not dot or "/" in ext:
        stem, ext = rel, ""
    out, n = rel, 1
    while out in images:
        n += 1
        out = "%s (%d)%s" % (stem, n, "." + ext if ext else "")
    images[out] = data
    return out


def _short(msg, limit=80):
    line = str(msg).strip().splitlines()[0] if str(msg).strip() else ""
    return line if len(line) <= limit else line[:limit] + "…"


def convert_members(members, folder, sink, result, options, nest, budget):
    """[Member] を取り出して Markdown にし、sink.images へ置く。行の一覧 [dict] を返す。

    folder: 置き先の相対フォルダー（例: 資料_files / 見積_attachments）
    nest:   いま、何段目の入れ子の中にいるか（最上位のファイルは 0。zip を開くたび、添付のメールを開くたびに 1 増える）
    行: {"path", "label", "md", "orig", "note", "nwarn", "state"}  state: ok（変換した）/ ng（変換できず原本を残した）/ skip（取り出していない）
    """
    rows = []
    maxd = max_depth(options)
    keep_orig = bool(options.get("archive_originals"))
    images = sink.images
    for m in members:
        row = {"path": m.path, "label": "", "md": None, "orig": m.orig, "note": "", "nwarn": 0, "state": "skip", "data_missing": m.data is None, "head": ""}
        rows.append(row)
        parts = _clean_path(m.path)
        if parts is None:
            row["note"] = "安全でないパスのため、取り出していません"
            continue
        name = m.out_name or parts[-1]
        out_dir = "/".join([folder] + parts[:-1])
        ext = posixpath.splitext(name)[1].lower()
        kind = "archive" if ext == ".zip" else kind_of(name)
        sniffed = False
        if kind is None and ext == "" and m.data is not None and looks_text(m.data):
            kind, sniffed = "text", True               # LICENSE・README など、拡張子の無い文字のファイル
        row["label"] = _KIND_LABEL.get(kind) or (ext.lstrip(".").upper() if ext else "")
        if m.data is None:
            row["note"] = m.note or "取り出せません"
            continue
        if ext in DANGEROUS and not (m.src and kind in ("html", "mhtml")):          # 元の場所にあるもの（フォルダー）は、取り出さない（コピーしない）ので、HTML も変換できる。実行形式は、対象外になる
            row["note"] = "実行できる形式のため、取り出していません"
            continue

        def keep_original():
            if row["orig"] is None and not m.src:         # 元の場所に原本があるもの（フォルダー）は、コピーしない
                row["orig"] = _put(images, "%s/%s" % (out_dir, name), m.data)

        if kind is None:
            keep_original()
            row.update(state="ng", note="変換の対象外の形式です")
            continue
        if budget.docs >= budget.max_docs:
            keep_original()
            row.update(state="ng", note="1 回に変換できる数（%d 件）を超えるため、変換していません" % budget.max_docs)
            continue
        budget.docs += 1
        entering = kind in ("archive", "mail")          # 中に、さらにファイルが入っているもの
        if entering and nest + 1 > maxd:
            keep_original()
            row.update(state="ng", note="入れ子が %d 段を超えるため、中を開いていません" % maxd)
            result.warnings.append("「%s」: 入れ子が %d 段を超えるため、中を開いていません（原本のまま残しました）。" % (m.path, maxd))
            continue
        try:
            if kind == "archive":
                _do_archive(m, name, out_dir, row, sink, result, options, nest, budget)
            else:
                _do_document(m, name, out_dir, row, sink, result, options, nest, budget, sniffed)
        except NeedsOcr:
            keep_original()
            row.update(state="ng", note="文字が無く、変換できません（OCR が必要です）")
            result.warnings.append("「%s」: 文字が無く、変換できませんでした（スキャンされた画像の PDF です。原本のまま残しました）。" % m.path)
            continue
        except ConvertError as e:
            keep_original()
            note = "読み取れません（壊れているか、パスワード付きの可能性）" if "読み取れませんでした" in str(e) else "変換できません: " + _short(e)
            row.update(state="ng", note=note)
            result.warnings.append("「%s」を変換できませんでした: %s" % (m.path, _short(e, 200)))
            continue
        except Exception as e:                          # 想定外でも、1 件の失敗で全体を止めない
            keep_original()
            row.update(state="ng", note="変換できません（%s）" % type(e).__name__)
            result.warnings.append("「%s」を変換できませんでした（%s: %s）。" % (m.path, type(e).__name__, _short(e, 120)))
            continue
        if keep_orig and row["md"]:
            keep_original()
    # 取り出さなかったもの・対象外のものを、まとめて注意に出す（目次の「状態」を見ない人にも、黙って通さない）
    blocked = [r["path"] for r in rows if r["note"].startswith(("実行できる形式", "安全でないパス"))]
    if blocked:
        result.warnings.append("取り出していないファイルが %d 件あります（実行できる形式、または安全でないパス: %s）。" % (len(blocked), "、".join(blocked[:5]) + (" ほか" if len(blocked) > 5 else "")))
    other = [r["path"] for r in rows if r["note"] == "変換の対象外の形式です"]
    if other:
        result.warnings.append("変換の対象外の形式のファイルが %d 件あります（%s: %s）。" % (len(other), "原本は、元の場所にあります" if any(m.src for m in members) else "原本のまま残しました", "、".join(other[:5]) + (" ほか" if len(other) > 5 else "")))
    held = [r["path"] for r in rows if r["state"] == "skip" and r["data_missing"]]
    if held:
        result.warnings.append("展開できなかったファイルが %d 件あります（パスワード付き・上限超過など: %s）。" % (len(held), "、".join(held[:5]) + (" ほか" if len(held) > 5 else "")))
    return rows


def _sub_options(options, nest):
    o = dict(options)
    o["_nest"] = nest
    return o


def _do_document(m, name, out_dir, row, sink, result, options, nest, budget, sniffed=False):
    images = sink.images
    # 変換結果の名前は、いつも、元の名前に .md を 1 つ足す（a.txt → a.txt.md、a.md → a.md.md）。規則が 1 つで、原本・ほかの変換結果と衝突しない
    uname, n = name, 1
    while "%s/%s.md" % (out_dir, uname) in images:
        n += 1
        uname = "%s (%d)" % (name, n)
    tmp = tempfile.mkdtemp(prefix="handy_embed_")
    try:
        path = os.path.join(tmp, name + (".txt" if sniffed else ""))     # 拡張子の無い文字のファイルは、.txt として読む
        with open(path, "wb") as f:
            f.write(m.data)
        opts = _sub_options(options, nest + 1)
        opts["_budget"] = budget
        if options.get("out_dir"):
            opts["out_dir"] = os.path.join(options["out_dir"], *out_dir.split("/"))      # この文書を書く場所（原本への相対リンクの基準）
        opts["_nested"] = True                 # 注意は、親の目次・添付の一覧の直下に書く（子の末尾には付けない）
        import origin
        opts["_origin"] = origin.for_member(options, m.path)      # 出典: 元の名前（zip の中のパス）・入れ物・いちばん外側のファイル
        if m.src:
            opts["_origin"]["via"] = "フォルダー"
            if opts["_origin"].get("path"):
                opts["_origin"]["path"] = m.src                   # フォルダーの中の文書は、そのファイル自身のパス
        r = convert(path, stem=uname, **opts)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    for rel, data in r.images.items():
        images["%s/%s" % (out_dir, rel)] = data
    row["md"] = "%s/%s.md" % (out_dir, uname)
    images[row["md"]] = r.markdown.encode("utf-8")
    row.update(state="ok", nwarn=len(r.warnings), head=headline(r.warnings))
    for w in r.warnings:
        result.warnings.append("「%s」: %s" % (m.path, w))


def _do_archive(m, name, out_dir, row, sink, result, options, nest, budget):
    images = sink.images
    members, warns = read_zip(io.BytesIO(m.data), budget)
    start = len(result.warnings)
    for w in warns:
        result.warnings.append("「%s」: %s" % (m.path, w))
    idx = _put(images, "%s/%s.md" % (out_dir, name), b"")
    child_folder = idx[:-3] + "_files"
    import origin
    org = origin.for_member(options, m.path, "zip")
    if m.src:
        org["via"] = "フォルダー"
        if org.get("path"):
            org["path"] = m.src
    head = origin.build(**org) + "\n" if options.get("source_info") else ""    # この zip の目次の出典
    sub = dict(options, _chain=list(options.get("_chain") or []) + [name])                                    # 中身の入れ物の名前に、この zip を足す
    if m.src:
        sub["_toppath"] = m.src                                                                                # フォルダーの中の zip: 中身の出典の path は、この zip
    rows = convert_members(members, child_folder, sink, result, sub, nest + 1, budget)
    images[idx] = (head + build_index("%s" % name, rows, posixpath.dirname(idx), ["元のファイル: %s（%s、ファイル %d 件）" % (name, human_size(len(m.data)), len(members))],
                              result.warnings[start:], options.get("notes", True) is not False)).encode("utf-8")
    row["md"] = idx
    row["state"] = "ok"
    row["note"] = _summary(rows)
    nested = result.warnings[start:]
    row.update(nwarn=len(nested), head=headline(nested))          # 中の注意の件数と見出しを、親の一覧に出す


def _summary(rows):
    ok = sum(1 for r in rows if r["state"] == "ok")
    ng = sum(1 for r in rows if r["state"] == "ng")
    sk = sum(1 for r in rows if r["state"] == "skip")
    parts = ["変換 %d 件" % ok]
    if ng:
        parts.append("変換できず %d 件" % ng)
    if sk:
        parts.append("取り出さず %d 件" % sk)
    return "、".join(parts)


def file_link(path):
    """元の場所にある原本へのリンク（絶対パスの file:///）。名前に、空白・かっこ・# % ? があっても、リンクとして読まれる。"""
    if not path:
        return ""
    p = path.replace("\\", "/")
    for a, b in (("%", "%25"), ("#", "%23"), ("?", "%3F"), ("<", "%3C"), (">", "%3E")):
        p = p.replace(a, b)
    return "[%s](<file:///%s>)" % (_cell(posixpath.basename(p.rstrip("/")) or p), p)


def _cell(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def build_index(title, rows, base_dir, info_lines, notes=None, with_notes=True):
    """目次（zip の中身の一覧）を Markdown にする。リンクは、この目次を置くフォルダー（base_dir）からの相対にする。"""
    def link(rel):
        return md_link(posixpath.relpath(rel, base_dir) if base_dir else rel)

    ok = sum(1 for r in rows if r["state"] == "ok")
    ng = sum(1 for r in rows if r["state"] == "ng")
    sk = sum(1 for r in rows if r["state"] == "skip")
    lines = ["# %s" % title, ""]
    lines += ["- %s" % s for s in info_lines]
    lines.append("- 変換: %d 件 ／ 変換できなかった %d 件 ／ 取り出さなかった %d 件" % (ok, ng, sk))
    lines += ["", "## 内容", ""]
    has_src = any(r.get("src") for r in rows)                       # フォルダーの変換: 元の場所にある原本へのリンクの列を足す
    if not rows:
        lines.append("（取り出せるファイルがありません）")
    else:
        lines += ["| 場所 | 種類 | 変換結果 | 状態 |" + (" 原本 |" if has_src else ""), "| --- | --- | --- | --- |" + (" --- |" if has_src else "")]
        for r in sorted(rows, key=lambda r: r["path"].lower()):
            if r["md"]:
                res = "[%s](%s)" % (_cell(posixpath.basename(r["md"])), link(r["md"]))
            elif r["orig"]:
                res = "原本: [%s](%s)" % (_cell(posixpath.basename(r["orig"])), link(r["orig"]))
            else:
                res = ""
            status = r["note"]
            if r["nwarn"]:
                status = (status + "、" if status else "") + "注意 %d 件" % r["nwarn"] + ("（%s）" % r["head"] if r.get("head") else "")
            lines.append("| %s | %s | %s | %s |" % (_cell(r["path"]), _cell(r["label"]), res, _cell(status)) + ((" %s |" % file_link(r["src"])) if has_src else ""))
    if notes and with_notes:
        from converter import notes_comment
        lines += ["", notes_comment(notes).rstrip("\n")]                  # 表の直下に、注意の全文（コメント。表示されず、検索の対象にもしない）
    return "\n".join(lines) + "\n"

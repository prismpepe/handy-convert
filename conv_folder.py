"""フォルダーを入力にしたときの変換。階層は、フォルダーの目次と、各文書の出典（container）に持たせ、文書は、平らに置く。

    入出金/                       ← 入力のフォルダー
      請求書/2025/a.pdf
      明細書/b.pdf
    ↓
    入出金.md                     ← このフォルダーの目次（表: 場所・種類・変換結果・状態・原本）
    入出金_files/                 ← 文書も、フォルダーの目次も、ここに平らに置く
      請求書.md                   ← 「請求書」フォルダーの目次（直下の一覧）
      2025.md                     ← 「2025」フォルダーの目次
      a.pdf.md  b.pdf.md          ← 文書の変換結果（名前に .md を足す）

同じ名前が複数あるときだけ、区別できるいちばん短い場所（親フォルダー）を、名前に足す（a (2025_10).pdf.md）。
どの階層にあったかは、各文書の出典（先頭のコメントの container）と、フォルダーの目次に残る。管理用のファイルは作らない。
目次は、フォルダーごと（その直下だけ）。原本は、元の場所にあるので、コピーせず、目次の「原本」列から、リンクする。
変換結果の出典の path は、そのファイル自身のパス。詳しい扱い（変換・歯止め・入れ子）は conv_embed を見る。
"""
import hashlib
import os
import posixpath

import conv_embed
import origin

MAX_FOLDER_DOCS = 10000                     # 1 回の変換で、変換する文書の数（zip は 1000）
MAX_NAME_STEM = 80                          # 書き出す名前の長さの上限（パス全体の長さの制限に、触れにくくする）
_JUNK = {"thumbs.db", "desktop.ini", ".ds_store"}


def _is_junk(name):
    return name.lower() in _JUNK or name.startswith("~$")          # Office のロックファイル・OS の管理ファイル


class _Count:
    def __init__(self):
        self.files = 0
        self.dirs = 0
        self.junk = 0
        self.renamed = 0                    # 同じ名前を区別するために、場所を足した数
        self.cut = 0                        # 長すぎて、短くした数


class _Node:
    def __init__(self, entry, chain):
        self.entry = entry                  # このフォルダー（最上位は None）
        self.chain = chain                  # このフォルダーの場所（container に書く名前の並び）
        self.files = []
        self.dirs = []
        self.out = None                     # このフォルダーの目次の名前（.md の前）


def _long(p):
    """Windows の 260 文字の上限を超える深い場所も読めるように、長いパスは \\\\?\\ を付ける（読むときだけ。書く名前には使わない）。"""
    if os.name == "nt" and len(p) >= 200 and not p.startswith("\\\\") and os.path.isabs(p):
        return "\\\\?\\" + p
    return p


def _plain(p):
    return p[4:] if p.startswith("\\\\?\\") and not p.startswith("\\\\?\\UNC") else p


def _scan(dirpath, chain, node, result, count):
    try:
        entries = sorted(os.scandir(_long(dirpath)), key=lambda e: e.name.lower())
    except OSError as e:
        result.warnings.append("フォルダー「%s」を読めませんでした（%s）。" % (os.path.basename(dirpath), type(e).__name__))
        return
    count.junk += sum(1 for e in entries if e.is_file() and _is_junk(e.name))
    node.files = [e for e in entries if e.is_file() and not _is_junk(e.name)]
    count.files += len(node.files)
    for e in entries:
        if e.is_dir(follow_symlinks=False):
            count.dirs += 1
            child = _Node(e, node.chain + [e.name])
            node.dirs.append(child)
            _scan(_plain(e.path), child.chain, child, result, count)


def _walk(node):
    yield node
    for d in node.dirs:
        yield from _walk(d)


def _cap(name, count):
    """名前（拡張子つき）の、拡張子の前が長すぎれば、短くして、識別子（元の名前のハッシュ）を付ける。"""
    stem, ext = os.path.splitext(name)
    if len(stem) <= MAX_NAME_STEM:
        return name
    count.cut += 1
    return "%s~%s%s" % (stem[:MAX_NAME_STEM - 7], hashlib.sha1(name.encode("utf-8")).hexdigest()[:6], ext)


def _assign_names(root, count):
    """文書と、フォルダーの目次に、同じフォルダーの中で重ならない名前を付ける。
    同じ名前が複数あるときだけ、区別できるいちばん短い場所を、名前に足す。決めるのは名前と場所だけなので、順番によらず、毎回同じになる。"""
    items = []                              # (種類, 元の名前, 場所, 結果の入れ先)
    for n in _walk(root):
        for e in n.files:
            items.append(("f", e.name, n.chain, e))
        for d in n.dirs:
            items.append(("d", d.entry.name, n.chain, d))
    safe = lambda nm: conv_embed.safe_name(nm, "名前なし")
    groups = {}
    for it in items:
        groups.setdefault((safe(it[1]) + ".md").lower(), []).append(it)
    names = {}
    for g in groups.values():
        if len(g) == 1:
            names[id(g[0][3])] = safe(g[0][1])
            continue
        k = 1
        while k < 30 and len({tuple(it[2][-k:]) for it in g}) < len(g) and any(len(it[2]) > k for it in g):
            k += 1
        for it in g:
            where = "_".join(safe(x) for x in it[2][-k:]) if it[2] else ""
            stem, ext = os.path.splitext(safe(it[1])) if it[0] == "f" else (safe(it[1]), "")
            names[id(it[3])] = "%s (%s)%s" % (stem, where, ext) if where else safe(it[1])
            count.renamed += 1
    used, final = set(), {}
    for it in items:                        # それでも重なるものは、連番にする
        nm = _cap(names[id(it[3])], count)
        base, n = nm, 1
        while (nm + ".md").lower() in used:
            n += 1
            stem, ext = os.path.splitext(base) if it[0] == "f" else (base, "")
            nm = "%s (%d)%s" % (stem, n, ext)
        used.add((nm + ".md").lower())
        final[id(it[3])] = nm
    return final


def _members(node, names, keep_src):
    out = []
    for e in node.files:
        src = _plain(e.path)
        nm = names[id(e)]
        try:
            size = e.stat().st_size
            if size > conv_embed.MAX_MEMBER:
                out.append(conv_embed.Member(path=e.name, data=None, note="大きすぎるため、変換していません（%s）" % conv_embed.human_size(size), src=src, out_name=nm))
                continue
            with open(_long(src), "rb") as f:
                out.append(conv_embed.Member(path=e.name, data=f.read(), src=src, out_name=nm))
        except OSError as ex:
            out.append(conv_embed.Member(path=e.name, data=None, note="読めません（%s）" % type(ex).__name__, src=src, out_name=nm))
    return out


def _rows(node, flat, names, sink, result, options, budget, keep_src):
    """node の直下を変換して、目次の行を返す。中のフォルダーは、それぞれの目次（名前.md）を、同じ置き場（flat）に作って、再帰する。"""
    members = _members(node, names, keep_src)
    sub = dict(options, _chain=list(node.chain))
    rows = conv_embed.convert_members(members, flat, sink, result, sub, 0, budget)
    for r, m in zip(rows, members):
        r["src"] = m.src if keep_src else None
    for d in node.dirs:
        idx = "%s/%s.md" % (flat, names[id(d)])
        sink.images[idx] = b""
        start = len(result.warnings)
        srows = _rows(d, flat, names, sink, result, options, budget, keep_src)
        head = origin.build(source=d.entry.name, path=(_plain(d.entry.path) if keep_src else None), container=origin.SEP.join(node.chain) or None, type="フォルダー", via="フォルダー") + "\n" if options.get("source_info") else ""
        nested = result.warnings[start:]
        sink.images[idx] = (head + conv_embed.build_index(d.entry.name, srows, flat, ["元のフォルダー: %s" % d.entry.name], nested, options.get("notes", True) is not False)).encode("utf-8")
        rows.append({"path": d.entry.name + "/", "label": "フォルダー", "md": idx, "orig": None, "note": conv_embed._summary(srows), "nwarn": len(nested),
                     "state": "ok", "data_missing": False, "head": conv_embed.headline(nested), "src": _plain(d.entry.path) if keep_src else None})
    return rows


def convert(path, kind, sink, result, **options):
    budget = conv_embed.Budget()
    budget.max_docs = MAX_FOLDER_DOCS
    flat = sink.folder[:-len("_images")] + "_files"
    sub = dict(options, _budget=budget, _abs_links=[])
    count = _Count()
    root = _Node(None, list(options.get("_chain") or []))
    _scan(path, root.chain, root, result, count)
    names = _assign_names(root, count)
    keep_src = options.get("source_path", True) is not False        # 出典に元のパスを書かない設定のときは、原本のリンクも、書かない
    rows = _rows(root, flat, names, sink, result, sub, budget, keep_src)
    name = os.path.basename(os.path.normpath(path))
    info = ["元のフォルダー: %s（ファイル %d 件、フォルダー %d 個）" % (name, count.files, count.dirs)]
    if count.junk:
        info.append("管理用のファイル（~$… のロックファイル、Thumbs.db など）%d 件は、変換していません。" % count.junk)
    if count.renamed:
        info.append("同じ名前が複数あったため、名前に場所（フォルダー名）を足したものが %d 件あります。どのフォルダーにあったかは、各文書の出典（container）と、フォルダーの目次に残っています。" % count.renamed)
    if sub["_abs_links"]:
        result.warnings.append("原本へのリンクが、絶対パスになった文書が %d 件あります（原本と出力先のドライブが違うため、相対パスで書けません）。パスに利用者名などが入るので、公開する文書では、設定でリンクを切ってください。" % len(sub["_abs_links"]))
    if count.cut:
        result.warnings.append("名前が長いため、短くしたものが %d 件あります（名前の終わりに、識別用の文字が付いています。元の名前は、出典の source にあります）。" % count.cut)
    if not rows:
        result.warnings.append("フォルダーの中に、変換できるファイルがありません。")
    elif not any(r["state"] == "ok" for r in rows):
        result.warnings.append("フォルダーの中に、変換できたファイルがありません（目次だけを作りました）。")
    result.markdown = conv_embed.build_index(name, rows, "", info, result.warnings, options.get("notes", True) is not False)

"""取り出した添付（…_attachments）・zip の中身（…_files）の、差し替えを反映する。

メール・zip を変換して取り出したフォルダーには、管理ファイル（.handy-convert.json）を置く。
操作者が、フォルダーの中のファイル（スキャン PDF・パスワード付き Word など）を、OCR 済み・パスワード解除済みのものに差し替えたら、
このモジュールが、差し替えを見つけ、そのファイルを Markdown にして、親の Markdown（添付の表・zip の目次）の行と注意を書き換える。
元のメール・zip は使わない。どの文書かは、操作者がフォルダーの中に置いた場所で決まる。

対応づけの規則（推測しない）:
- 同じ名前で、中身が変わった → 差し替え。
- 管理ファイルにあって無くなったもの 1 つと、管理ファイルに無い新しいもの 1 つ → その 2 つを、差し替えとみなす。
- 同じフォルダーで、拡張子を除いた名前が同じもの → 差し替えとみなす（拡張子が変わった場合: 解除・OCR で .doc → .docx など）。
- それ以外で決まらないものは、何もせず、「決められないもの」として返す。
"""
import hashlib
import json
import os
import posixpath
import re

MANIFEST = ".handy-convert.json"
_ATT_SUFFIX = ("_attachments", "_files")


def _sha(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def _tracked(rel):
    """管理の対象（原本のファイル）か。Markdown（変換結果）と、画像のフォルダー（…_images）の中は、対象にしない。"""
    parts = rel.split("/")
    return not rel.lower().endswith(".md") and not any(p.endswith("_images") for p in parts[:-1]) and parts[-1] != MANIFEST


def _stat(path):
    st = os.stat(path)
    return {"size": st.st_size, "mtime_ns": st.st_mtime_ns}


def write_manifests(out_dir, rels, md_path):
    """書き出した相対パス rels の中から、取り出しのフォルダー（…_attachments / …_files）ごとに、管理ファイルを書く。"""
    tops = {r.split("/")[0] for r in rels if "/" in r and r.split("/")[0].endswith(_ATT_SUFFIX)}
    for top in tops:
        files = {}
        for r in rels:
            if r.startswith(top + "/") and _tracked(r[len(top) + 1:]):
                p = os.path.join(out_dir, *r.split("/"))
                files[r[len(top) + 1:]] = dict(_stat(p), sha256=_sha(p))
        _save(os.path.join(out_dir, top), {"version": 1, "parent": os.path.basename(md_path), "files": files})


def _save(folder, man):
    with open(os.path.join(folder, MANIFEST), "w", encoding="utf-8", newline="\n") as f:
        json.dump(man, f, ensure_ascii=False, indent=1)


def load(folder):
    try:
        with open(os.path.join(folder, MANIFEST), encoding="utf-8") as f:
            m = json.load(f)
        return m if isinstance(m, dict) and isinstance(m.get("files"), dict) else None
    except (OSError, ValueError):
        return None


def _current(folder):
    cur = {}
    for dp, dn, fn in os.walk(folder):
        for f in fn:
            rel = os.path.relpath(os.path.join(dp, f), folder).replace("\\", "/")
            if _tracked(rel):
                cur[rel] = os.path.join(dp, f)
    return cur


def detect(folder):
    """{"pairs": [(旧, 新)], "undecided": [説明]}。旧・新は、folder からの相対パス。"""
    man = load(folder)
    if man is None:
        return {"pairs": [], "undecided": []}
    cur = _current(folder)
    pairs = []
    for rel, info in man["files"].items():
        p = cur.get(rel)
        if p is None:
            continue
        st = _stat(p)
        if st["size"] != info.get("size") or st["mtime_ns"] != info.get("mtime_ns"):
            if _sha(p) != info.get("sha256"):
                pairs.append((rel, rel))
    missing = sorted(r for r in man["files"] if r not in cur)
    new = sorted(r for r in cur if r not in man["files"])
    undecided = []
    if len(missing) == 1 and len(new) == 1:
        pairs.append((missing[0], new[0]))
    else:
        by_stem = {}
        for n in new:
            by_stem.setdefault((posixpath.dirname(n), posixpath.splitext(posixpath.basename(n))[0].lower()), []).append(n)
        for m in missing:
            cand = by_stem.get((posixpath.dirname(m), posixpath.splitext(posixpath.basename(m))[0].lower()), [])
            if len(cand) == 1:
                pairs.append((m, cand[0]))
                new.remove(cand[0])
            else:
                undecided.append("「%s」が無くなっています。どのファイルに差し替えたのか、決められません（同じ名前で置くか、拡張子以外を同じ名前にしてください）。" % m)
        undecided += ["「%s」は、どの添付の差し替えか、決められません。" % n for n in new]
    return {"pairs": pairs, "undecided": undecided}


# ---- 親の Markdown の書き換え ----
_CELL_SPLIT = re.compile(r"(?<!\\)\|")


def _cells(line):
    return [c.strip() for c in _CELL_SPLIT.split(line.strip())[1:-1]]


def _row(cells):
    return "| " + " | ".join(cells) + " |"


def _find_index_md(folder, old_rel):
    """旧ファイルへのリンクを持つ Markdown（親のメール、または zip の目次）と、その行番号を探す。"""
    from converter import md_link
    cands = []
    man = load(folder)
    if man and man.get("parent"):
        cands.append(os.path.join(os.path.dirname(os.path.abspath(folder)), man["parent"]))
    for dp, dn, fn in os.walk(folder):
        cands += [os.path.join(dp, f) for f in fn if f.lower().endswith(".md")]
    absold = os.path.join(folder, *old_rel.split("/"))
    for md in cands:
        if not os.path.isfile(md):
            continue
        link = md_link(os.path.relpath(absold, os.path.dirname(md)).replace("\\", "/"))
        with open(md, encoding="utf-8") as f:
            text = f.read()
        lines = text.split("\n")
        for i, l in enumerate(lines):
            if l.startswith("|") and ("(" + link + ")") in l:
                return md, lines, i
    return None, None, None


def _table_header(lines, i):
    j = i
    while j > 0 and lines[j].startswith("|"):
        j -= 1
    return _cells(lines[j + 1]) if lines[j + 1].startswith("|") else []


def _table_end(lines, i):
    while i + 1 < len(lines) and lines[i + 1].startswith("|"):
        i += 1
    return i


_NOTE_RE = re.compile(r"<!--\n変換の注意（Handy Convert[^\n]*\n(.*?)\n-->\n?", re.S)


def _update_notes(text, lines_idx, display_old, new_warnings, display_new):
    """注意のコメントから、旧ファイルの注意を除き、新ファイルの注意を足す。コメントが無ければ、表の直下に作る。"""
    import converter
    lines = text.split("\n")
    m = _NOTE_RE.search(text)
    items = []
    if m:
        items = [l[2:] for l in m.group(1).split("\n") if l.startswith("- ")]
    keep = [w for w in items if not w.startswith("「%s」" % display_old)]
    keep += ["「%s」: %s" % (display_new, w) for w in new_warnings]
    block = converter.notes_comment(keep) if keep else ""
    if m:
        return text[:m.start()] + block + text[m.end():]
    if not block:
        return text
    end = _table_end(lines, lines_idx)
    lines[end + 1:end + 1] = ["", block.rstrip("\n")]
    return "\n".join(lines)


def _origin_for(index_md, new_name_rel_to_container, label):
    import origin
    try:
        with open(index_md, encoding="utf-8") as f:
            o = origin.parse(f.read())
    except OSError:
        o = {}
    container = (o.get("container") + origin.SEP if o.get("container") else "") + o["source"] if o.get("source") else None
    return {"source": new_name_rel_to_container, "path": o.get("path"), "container": container, "type": label}


def apply_one(folder, old_rel, new_rel, options=None):
    """差し替え 1 件を反映する。{"name", "state": "ok"|"ng", "note", "parent"} を返す。"""
    import conv_embed
    import converter
    from converter import ConvertError, NeedsOcr, convert, kind_of, md_link
    options = dict(options or {})
    new_abs = os.path.join(folder, *new_rel.split("/"))
    name = posixpath.basename(new_rel)
    out_dir = os.path.dirname(new_abs)
    index_md, lines, li = _find_index_md(folder, old_rel)
    display_old = posixpath.basename(old_rel) if index_md is None or _is_mail_table(lines, li) else old_rel
    kind = "archive" if name.lower().endswith(".zip") else kind_of(name)
    label = conv_embed._KIND_LABEL.get(kind) or (posixpath.splitext(name)[1].lstrip(".").upper())
    state, note, warns, md_abs = "ng", "", [], None
    opts = {"notes": True, "source_info": True, "source_path": True, "_nested": True, "_nest": 1, "mail_attach_md": True,
            "archive_depth": 2, "archive_originals": True, "bullets": False}
    opts.update({k: v for k, v in options.items() if k in opts})
    if index_md:
        container_label = _container_chain(folder, new_rel)
        opts["_origin"] = _origin_for(index_md, container_label, label)
    try:
        if kind is None:
            note = "変換の対象外の形式です"
        else:
            r = convert(new_abs, stem=name, **opts)
            for rel, data in r.images.items():
                p = os.path.join(out_dir, *rel.split("/"))
                os.makedirs(os.path.dirname(p), exist_ok=True)
                with open(p, "wb") as f:
                    f.write(data)
            md_abs = os.path.join(out_dir, name + ".md")
            with open(md_abs, "w", encoding="utf-8", newline="\n") as f:
                f.write(r.markdown)
            state, warns = "ok", list(r.warnings)
    except NeedsOcr:
        note, warns = "文字が無く、変換できません（OCR が必要です）", ["文字が無く、変換できませんでした（スキャンされた画像の PDF です。原本のまま残しました）。"]
    except ConvertError as e:
        s = str(e).strip().splitlines()[0] if str(e).strip() else ""
        note = "読み取れません（壊れているか、パスワード付きの可能性）" if "読み取れませんでした" in str(e) else "変換できません: " + s[:80]
        warns = ["変換できませんでした: %s" % s[:200]]
    # 旧ファイルの変換結果（名前が変わったとき）を片づける
    if old_rel != new_rel:
        old_abs = os.path.join(folder, *old_rel.split("/"))
        for stale in (old_abs + ".md",):
            if os.path.isfile(stale):
                os.remove(stale)
        import shutil
        shutil.rmtree(old_abs + "_images", ignore_errors=True)
    if state == "ng" and old_rel == new_rel and os.path.isfile(new_abs + ".md"):
        os.remove(new_abs + ".md")                 # 前の変換結果（差し替え前のもの）を、残さない
    parent = None
    if index_md:
        _rewrite_row(index_md, folder, old_rel, new_rel, lines, li, state, note, warns, md_abs, label, display_old, name)
        parent = index_md
    return {"name": new_rel, "state": state, "note": note, "parent": parent}


def _is_mail_table(lines, i):
    return bool(lines) and "添付ファイル" in " ".join(_table_header(lines, i)[:1])


def _container_chain(folder, new_rel):
    """出典の source に書く名前。zip の中なら、その zip の中のパス（…_files からの相対）、メールの添付なら、名前だけ。"""
    parts = new_rel.split("/")
    for k in range(len(parts) - 1, -1, -1):
        if parts[k].endswith("_files"):
            return "/".join(parts[k + 1:])
    return parts[-1]


def _rewrite_row(index_md, folder, old_rel, new_rel, lines, li, state, note, warns, md_abs, label, display_old, name):
    import conv_embed
    from converter import md_link
    base = os.path.dirname(index_md)
    link = lambda p: md_link(os.path.relpath(p, base).replace("\\", "/"))
    new_abs = os.path.join(folder, *new_rel.split("/"))
    header = _table_header(lines, li)
    cells = _cells(lines[li])
    status = []
    if state == "ok":
        if warns:
            status.append("注意 %d 件%s" % (len(warns), "（%s）" % conv_embed.headline(warns) if conv_embed.headline(warns) else ""))
    else:
        status.append(note)
    if header and header[0] == "添付ファイル":
        size = os.path.getsize(new_abs)
        with_md = "Markdown" in header
        new = ["[%s](%s)" % (conv_embed._cell(name), link(new_abs)), conv_embed.human_size(size)]
        if with_md:
            new.append("[%s](%s)" % (conv_embed._cell(name + ".md"), link(md_abs)) if md_abs else "")
            if state != "ok":
                status = ["Markdown にしていません: " + note] if note else []
        new.append(conv_embed._cell("、".join(status)))
        lines[li] = _row(new)
        display_new = name
    else:                                                          # zip の目次: 場所 | 種類 | 変換結果 | 状態
        path_cell = cells[0]
        newpath = posixpath.join(posixpath.dirname(path_cell.replace("\\|", "|")), name) if "/" in path_cell else name
        if md_abs:
            res = "[%s](%s)" % (conv_embed._cell(name + ".md"), link(md_abs))
        else:
            res = "原本: [%s](%s)" % (conv_embed._cell(name), link(new_abs))
        lines[li] = _row([conv_embed._cell(newpath), conv_embed._cell(label), res, conv_embed._cell("、".join(status))])
        display_new = newpath
        for k, l in enumerate(lines):                              # 「変換: N 件 ／ …」の数を数え直す
            if l.startswith("- 変換: "):
                ok = ng = sk = 0
                for r in lines[li - 0:li + 0]:
                    pass
                j = li
                while j > 0 and lines[j - 1].startswith("|"):
                    j -= 1
                for row in lines[j + 2:_table_end(lines, li) + 1]:
                    c = _cells(row)
                    if len(c) >= 4:
                        if c[2].startswith("["):
                            ok += 1
                        elif c[2].startswith("原本:"):
                            ng += 1
                        else:
                            sk += 1
                lines[k] = "- 変換: %d 件 ／ 変換できなかった %d 件 ／ 取り出さなかった %d 件" % (ok, ng, sk)
                break
    text = _update_notes("\n".join(lines), li, display_old, warns, display_new)
    with open(index_md, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)


def refresh_folder(folder, options=None):
    """フォルダーの差し替えを、すべて反映する。{"applied": [...], "undecided": [...]}"""
    d = detect(folder)
    applied = []
    man = load(folder)
    for old, new in d["pairs"]:
        res = apply_one(folder, old, new, options)
        applied.append(res)
        # 管理ファイルを更新（次は、差し替えとして数えない）
        if man is not None:
            man["files"].pop(old, None)
            p = os.path.join(folder, *new.split("/"))
            man["files"][new] = dict(_stat(p), sha256=_sha(p))
            _save(folder, man)
    return {"applied": applied, "undecided": d["undecided"]}

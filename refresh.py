"""取り出した添付（…_attachments）・zip の中身（…_files）の、差し替えを反映する。

操作者が、取り出したフォルダーの中のファイル（スキャン PDF・パスワード付き Word など）を、OCR 済み・パスワード解除済みのものに
差し替えたとき、そのファイルを Markdown にして、親の Markdown（メールの添付の表・zip の目次）の行と注意を書き換える。
元のメール・zip は使わない。管理ファイルも作らない（差し替えを見つけるのは Handy Search。ここは、言われた 1 件を反映するだけ）。

apply_one(index_md, old_rel, new_rel): index_md の表にある old_rel（index_md のあるフォルダーからの相対）を、new_rel のファイルに差し替えたものとして反映する。
"""
import os
import posixpath
import re

# ---- 親の Markdown の書き換え ----
_CELL_SPLIT = re.compile(r"(?<!\\)\|")


def _cells(line):
    return [c.strip() for c in _CELL_SPLIT.split(line.strip())[1:-1]]


def _row(cells):
    return "| " + " | ".join(cells) + " |"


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


def apply_one(index_md, old_rel, new_rel, options=None):
    """差し替え 1 件を反映する。{"name", "state": "ok"|"ng", "note", "parent"} を返す。
    old_rel・new_rel は、index_md のあるフォルダーからの相対パス（/ 区切り）。"""
    import conv_embed
    from converter import ConvertError, NeedsOcr, convert, kind_of, md_link
    options = dict(options or {})
    base = os.path.dirname(os.path.abspath(index_md))
    new_abs = os.path.join(base, *new_rel.split("/"))
    name = posixpath.basename(new_rel)
    out_dir = os.path.dirname(new_abs)
    li, lines = _find_row(index_md, old_rel)
    if li is None:
        return {"name": new_rel, "state": "ng", "note": "親の Markdown に、差し替え前のファイルの行が見つかりません", "parent": None}
    display_old = _container_chain(old_rel)
    kind = "archive" if name.lower().endswith(".zip") else kind_of(name)
    label = conv_embed._KIND_LABEL.get(kind) or (posixpath.splitext(name)[1].lstrip(".").upper())
    state, note, warns, md_abs = "ng", "", [], None
    opts = {"notes": True, "source_info": True, "source_path": True, "_nested": True, "_nest": 1, "mail_attach_md": True,
            "archive_depth": 2, "archive_originals": True, "bullets": False}
    opts.update({k: v for k, v in options.items() if k in opts})
    opts["_origin"] = _origin_for(index_md, _container_chain(new_rel), label)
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
    # 旧ファイルの変換結果（名前が変わったとき）、または失敗したときの前の変換結果を片づける
    import shutil
    old_abs = os.path.join(base, *old_rel.split("/"))
    if old_rel != new_rel:
        if os.path.isfile(old_abs + ".md"):
            os.remove(old_abs + ".md")
        shutil.rmtree(old_abs + "_images", ignore_errors=True)
    elif state == "ng" and os.path.isfile(new_abs + ".md"):
        os.remove(new_abs + ".md")
    _rewrite_row(index_md, new_abs, lines, li, state, note, warns, md_abs, label, display_old, name)
    return {"name": new_rel, "state": state, "note": note, "parent": index_md}


def _find_row(index_md, old_rel):
    """old_rel（または、その変換結果 old_rel.md）へのリンクを持つ表の行を探す。(行番号, 行の一覧) を返す。"""
    from converter import md_link
    with open(index_md, encoding="utf-8") as f:
        lines = f.read().split("\n")
    targets = ["(%s)" % md_link(old_rel), "(%s)" % md_link(old_rel + ".md")]
    for i, l in enumerate(lines):
        if l.startswith("|") and any(t in l for t in targets):
            return i, lines
    return None, lines


def _is_mail_table(lines, i):
    return bool(lines) and "添付ファイル" in " ".join(_table_header(lines, i)[:1])


def _container_chain(new_rel):
    """出典の source に書く名前。zip の中なら、その zip の中のパス（…_files からの相対）、メールの添付なら、名前だけ。"""
    parts = new_rel.split("/")
    for k in range(len(parts) - 1, -1, -1):
        if parts[k].endswith("_files"):
            return "/".join(parts[k + 1:])
    return parts[-1]


def _rewrite_row(index_md, new_abs, lines, li, state, note, warns, md_abs, label, display_old, name):
    import conv_embed
    from converter import md_link
    base = os.path.dirname(index_md)
    link = lambda p: md_link(os.path.relpath(p, base).replace("\\", "/"))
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


def run_jobs(jobs, options=None):
    """[{"index_md", "old", "new"}] を順に反映する。{"applied": [...], "failed": [...]} を返す。1 件の失敗で止めない。"""
    applied, failed = [], []
    for j in jobs:
        try:
            applied.append(apply_one(j["index_md"], j["old"], j["new"], options))
        except Exception as e:
            failed.append({"name": j.get("new"), "error": "%s: %s" % (type(e).__name__, e)})
    return {"applied": applied, "failed": failed}

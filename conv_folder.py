"""フォルダーを入力にしたときの変換。zip と同じように、目次つきで、階層を保って Markdown にする。

    入出金/                       ← 入力のフォルダー
      請求書/2025/a.pdf
      明細書/b.pdf
    ↓
    入出金.md                     ← このフォルダーの目次（表: 場所・種類・変換結果・状態・原本）
    入出金_files/
      請求書.md                   ← 「請求書」フォルダーの目次
      請求書_files/2025.md …      ← 階層ごとに、目次（名前.md）と、中身の置き場（名前_files/）
      明細書_files/b.pdf.md       ← 文書の変換結果（名前に .md を足す）

目次は、フォルダーごと（その直下だけ）。原本は、元の場所にあるので、コピーせず、目次の「原本」列から、リンクする。
変換結果の出典（先頭のコメント）の path は、そのファイル自身のパス。詳しい扱い（変換・歯止め・入れ子）は conv_embed を見る。
"""
import os
import posixpath

import conv_embed
import origin
from converter import ConvertError

MAX_FOLDER_DOCS = 10000                     # 1 回の変換で、変換する文書の数（zip は 1000）
_JUNK = {"thumbs.db", "desktop.ini", ".ds_store"}


def _is_junk(name):
    return name.lower() in _JUNK or name.startswith("~$")          # Office のロックファイル・OS の管理ファイル


class _Count:
    def __init__(self):
        self.files = 0
        self.dirs = 0
        self.junk = 0


def _members(dirpath, files, count):
    out = []
    for e in files:
        src = e.path
        try:
            size = e.stat().st_size
            if size > conv_embed.MAX_MEMBER:
                out.append(conv_embed.Member(path=e.name, data=None, note="大きすぎるため、変換していません（%s）" % conv_embed.human_size(size), src=src))
                continue
            with open(src, "rb") as f:
                out.append(conv_embed.Member(path=e.name, data=f.read(), src=src))
        except OSError as ex:
            out.append(conv_embed.Member(path=e.name, data=None, note="読めません（%s）" % type(ex).__name__, src=src))
    return out


def _dir_rows(dirpath, child_folder, sink, result, options, budget, count):
    """dirpath の直下を変換して、目次の行を返す。中のフォルダーは、それぞれの目次（名前.md）を作って、再帰する。"""
    try:
        entries = sorted(os.scandir(dirpath), key=lambda e: e.name.lower())
    except OSError as e:
        result.warnings.append("フォルダー「%s」を読めませんでした（%s）。" % (os.path.basename(dirpath), type(e).__name__))
        return []
    files = [e for e in entries if e.is_file() and not _is_junk(e.name)]
    count.junk += sum(1 for e in entries if e.is_file() and _is_junk(e.name))
    dirs = [e for e in entries if e.is_dir(follow_symlinks=False)]
    count.files += len(files)
    members = _members(dirpath, files, count)
    keep_src = options.get("source_path", True) is not False        # 出典に元のパスを書かない設定のときは、原本のリンクも、書かない
    rows = conv_embed.convert_members(members, child_folder, sink, result, options, 0, budget)
    for r, m in zip(rows, members):
        r["src"] = m.src if keep_src else None
    chain = list(options.get("_chain") or [])
    for d in dirs:
        count.dirs += 1
        idx = "%s/%s.md" % (child_folder, conv_embed.safe_name(d.name, "フォルダー"))
        n = 1
        while idx in sink.images:
            n += 1
            idx = "%s/%s (%d).md" % (child_folder, conv_embed.safe_name(d.name, "フォルダー"), n)
        sink.images[idx] = b""
        start = len(result.warnings)
        sub = dict(options, _chain=chain + [d.name])
        srows = _dir_rows(d.path, idx[:-3] + "_files", sink, result, sub, budget, count)
        head = origin.build(source=d.name, path=(d.path if keep_src else None), container=origin.SEP.join(chain) or None, type="フォルダー", via="フォルダー") + "\n" if options.get("source_info") else ""
        nested = result.warnings[start:]
        sink.images[idx] = (head + conv_embed.build_index(d.name, srows, posixpath.dirname(idx), ["元のフォルダー: %s" % d.name], nested, options.get("notes", True) is not False)).encode("utf-8")
        rows.append({"path": d.name + "/", "label": "フォルダー", "md": idx, "orig": None, "note": conv_embed._summary(srows), "nwarn": len(nested),
                     "state": "ok", "data_missing": False, "head": conv_embed.headline(nested), "src": d.path if keep_src else None})
    return rows


def convert(path, kind, sink, result, **options):
    budget = conv_embed.Budget()
    budget.max_docs = MAX_FOLDER_DOCS
    folder = sink.folder[:-len("_images")] + "_files"
    sub = dict(options, _budget=budget)
    count = _Count()
    rows = _dir_rows(path, folder, sink, result, sub, budget, count)
    name = os.path.basename(os.path.normpath(path))
    info = ["元のフォルダー: %s（ファイル %d 件、フォルダー %d 個）" % (name, count.files, count.dirs)]
    if count.junk:
        info.append("管理用のファイル（~$… のロックファイル、Thumbs.db など）%d 件は、変換していません。" % count.junk)
    if not rows:
        result.warnings.append("フォルダーの中に、変換できるファイルがありません。")
    elif not any(r["state"] == "ok" for r in rows):
        result.warnings.append("フォルダーの中に、変換できたファイルがありません（目次だけを作りました）。")
    result.markdown = conv_embed.build_index(name, rows, "", info, result.warnings, options.get("notes", True) is not False)

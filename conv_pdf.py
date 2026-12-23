"""PDF（文字の層があるもの）→ Markdown。

PDF は「文字の座標」の集まりで、見出し・段落・表の構造を持たない。ここでやるのは推測:
- 本文より明らかに大きい短い行を見出しにする（文字の大きさの順に # の数を決める）
- 同じ箱の行を段落にまとめる。日本語の行末に空白は入れず、英語には入れる
- 全ページに繰り返される上下の行（ヘッダ・フッタ・ページ番号）を省く。省いた数は知らせる
- 表は復元しない。表らしい並びのあるページを知らせる

文字の層が無い PDF（スキャン）は NeedsOcr で止める。OCR は、このアプリには入れない。
"""
import bisect
import re
import statistics
from collections import Counter

from pdfminer.converter import PDFPageAggregator
from pdfminer.pdfinterp import PDFPageInterpreter, PDFResourceManager
from pdfminer.pdfpage import PDFPage
from pdfminer.layout import LAParams, LTChar, LTCurve, LTLine, LTRect, LTTextContainer, LTTextLine

from conv_text import md_table
from converter import ConvertError, NeedsOcr

_BULLET = re.compile(r"^\s*[・•·●○▪■□◆◇▶‣◦]\s*")
_NUMBERED = re.compile(r"^\s*(?:\d{1,3}[.．)）]\s*|[（(]\d{1,3}[)）]\s*|[①-⑳]\s*)")
_CID = re.compile(r"\(cid:\d+\)")
_CJK = re.compile(r"[　-鿿＀-￯]")


def fix_radicals(text):
    """康熙部首（⾨ ⽇ ⽅ など U+2E80〜2FDF）を、同じ形の通常の漢字へ直す。
    見た目が同じで別の文字なので、直さないと検索も照合も外れる。NFKC を全体に使うと
    全角英数や ㈱ まで変えてしまうため、部首の範囲だけに当てる。"""
    import unicodedata
    out, n = [], 0
    for ch in text:
        if "\u2e80" <= ch <= "\u2fdf":
            fixed = unicodedata.normalize("NFKC", ch)
            if fixed != ch:
                out.append(fixed)
                n += 1
                continue
        out.append(ch)
    return "".join(out), n


class _Line:
    __slots__ = ("text", "size", "x0", "x1", "y0", "y1", "box", "md", "chars")

    def __init__(self, text, size, x0, y0, y1, box, x1=None, md=None):
        self.text, self.size, self.x0, self.y0, self.y1, self.box = text, size, x0, y0, y1, box
        self.x1 = x0 if x1 is None else x1
        self.md = md          # 表の印（表の Markdown。ふつうの行は None）
        self.chars = []       # 1 文字ずつの (文字, x0, y0, x1, y1, 大きさ)。表のマスを組み立て直すのに使う


_radicals = [0]      # 直した部首の数（変換 1 回ごとにリセット）


def _lines_of(page):
    out = []
    boxes = 0
    for el in page:
        if not isinstance(el, LTTextContainer):
            continue
        boxes += 1
        for ln in el:
            if not isinstance(ln, LTTextLine):
                continue
            text = ln.get_text().replace("\n", "").strip()
            if not text:
                continue
            text, fixed = fix_radicals(text)
            _radicals[0] += fixed
            sizes = [c.size for c in ln if isinstance(c, LTChar)]
            size = round(statistics.median(sizes), 1) if sizes else 0.0
            line = _Line(text, size, ln.x0, ln.y0, ln.y1, boxes, x1=ln.x1)
            line.chars = [(fix_radicals(c.get_text())[0], c.x0, c.y0, c.x1, c.y1, c.size)
                          for c in ln if isinstance(c, LTChar)]
            out.append(line)
    return out



_reordered = [0]


def _reorder(lines, page_width):
    """（重ね打ちのあるページだけで呼ぶ）PDF の中の描かれた順が、読む順とかけ離れている 1 段組のページだけ、上から下・左から右に並べ直す。
    OCR で文字を重ねた PDF などは、「以上」が先頭に来たり、番号（「３」）と項目名（「．各種工事…」）が別の行になる。
    段組のページ（同じ高さに、大きく離れた 2 つの行がある）と、順が合っているページは、触らない。"""
    if len(lines) < 3 or page_width <= 0:
        return lines
    ymid = lambda l: l.y0           # 行の下端（字の底）。重なった文字などで、行の高さが伸びていても、同じ行は同じ値になる
    # 順が合っているか: 次の行が、前の行よりかなり上にある（＝ページの上へ戻る）箇所の数
    jumps = sum(1 for a, b in zip(lines, lines[1:]) if ymid(b) - ymid(a) > 2 * max(a.size, b.size, 1))
    if jumps < 2:
        return lines
    # 1 段組か: 同じ高さにある 2 つの行の間が、ページの幅の 2 割より離れていない
    for i, a in enumerate(lines):
        for b in lines[i + 1:]:
            if abs(ymid(a) - ymid(b)) < 0.5 * max(a.size, b.size, 1):
                left, right = (a, b) if a.x0 <= b.x0 else (b, a)
                if right.x0 - left.x1 > 0.2 * page_width:
                    return lines
    rows, cur = [], []
    for l in sorted(lines, key=lambda l: -ymid(l)):
        if cur and ymid(cur[0]) - ymid(l) > 0.5 * max(l.size, cur[0].size, 1):
            rows.append(cur)
            cur = []
        cur.append(l)
    if cur:
        rows.append(cur)
    out = []
    for row in rows:
        row.sort(key=lambda l: l.x0)
        merged = row[0]
        for l in row[1:]:
            gap = l.x0 - merged.x1
            if gap < 2 * max(merged.size, l.size, 1):                  # 同じ行の断片（番号と項目名など）は、1 行にする
                sep = " " if gap > 0.5 * max(merged.size, l.size, 1) else ""
                joined = _Line(merged.text + sep + l.text, max(merged.size, l.size), merged.x0, min(merged.y0, l.y0), max(merged.y1, l.y1),
                               merged.box, x1=max(merged.x1, l.x1))
                joined.chars = merged.chars + l.chars
                merged = joined
            else:
                out.append(merged)
                merged = l
        out.append(merged)
    _reordered[0] += 1
    return out


# ---------------- 罫線のある表 ----------------

_THIN = 2.5      # この太さ（pt）以下の四角は、罫線とみなす（デジタル作成の PDF は罫線を細い四角で描く）


def _segments(page):
    """罫線を ("h", y, x0, x1) と ("v", x, y0, y1) の形で集める。"""
    segs = []
    for el in page:
        if not isinstance(el, (LTRect, LTLine, LTCurve)):
            continue
        w, h = el.x1 - el.x0, el.y1 - el.y0
        if w <= _THIN < h:
            segs.append(("v", (el.x0 + el.x1) / 2, el.y0, el.y1))
        elif h <= _THIN < w:
            segs.append(("h", (el.y0 + el.y1) / 2, el.x0, el.x1))
        elif w > _THIN and h > _THIN and isinstance(el, LTRect) and el.stroke and not el.fill:
            # 枠だけの四角（Word の表など）は、4 辺を罫線として数える
            segs += [("h", el.y0, el.x0, el.x1), ("h", el.y1, el.x0, el.x1),
                     ("v", el.x0, el.y0, el.y1), ("v", el.x1, el.y0, el.y1)]
    return segs


def _cluster(values, tol=2.0):
    """近い値をひとまとめにして、代表の値を昇順で返す。"""
    out = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(g) / len(g) for g in out]


def _components(segs, tol=2.0):
    """つながっている（触れている）罫線ごとに分ける。1 ページに複数の表があるため。"""
    def box(sg):
        k, c, a, b = sg
        return (a, c, b, c) if k == "h" else (c, a, c, b)

    boxes = [box(sg) for sg in segs]
    parent = list(range(len(segs)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for i in range(len(segs)):
        ax0, ay0, ax1, ay1 = boxes[i]
        for j in range(i + 1, len(segs)):
            bx0, by0, bx1, by1 = boxes[j]
            if ax0 - tol <= bx1 and bx0 - tol <= ax1 and ay0 - tol <= by1 and by0 - tol <= ay1:
                parent[find(i)] = find(j)
    groups = {}
    for i, sg in enumerate(segs):
        groups.setdefault(find(i), []).append(sg)
    return list(groups.values())


class _Table:
    def __init__(self, group):
        self.hs = [s for s in group if s[0] == "h"]
        self.vs = [s for s in group if s[0] == "v"]
        self.xs = _cluster([s[1] for s in self.vs])
        self.ys = sorted(_cluster([s[1] for s in self.hs]), reverse=True)     # 上から下
        self.ncol, self.nrow = len(self.xs) - 1, len(self.ys) - 1
        self.merged = 0
        self._join = list(range(self.ncol * self.nrow))
        if self.ncol >= 1 and self.nrow >= 1:
            self._find_merges()

    def ok(self):
        return self.ncol >= 2 and self.nrow >= 2

    def bbox(self):
        return self.xs[0], self.ys[-1], self.xs[-1], self.ys[0]

    def _root(self, i):
        while self._join[i] != i:
            self._join[i] = self._join[self._join[i]]
            i = self._join[i]
        return i

    def _union(self, a, b):
        ra, rb = self._root(a), self._root(b)
        if ra != rb:
            self._join[max(ra, rb)] = min(ra, rb)       # 左上を代表にする
            self.merged += 1

    def _covered(self, kind, pos, lo, hi):
        """その位置の罫線が、区間 [lo, hi] の 8 割以上を覆っているか。"""
        got = 0.0
        for k, c, a, b in (self.vs if kind == "v" else self.hs):
            if abs(c - pos) <= 2.5:
                got += max(0.0, min(b, hi) - max(a, lo))
        return got >= (hi - lo) * 0.8

    def _find_merges(self):
        for r in range(self.nrow):
            top, bot = self.ys[r], self.ys[r + 1]
            for c in range(1, self.ncol):                          # 行 r の、内側の縦の罫線
                if not self._covered("v", self.xs[c], bot, top):
                    self._union(r * self.ncol + c - 1, r * self.ncol + c)
        for c in range(self.ncol):
            left, right = self.xs[c], self.xs[c + 1]
            for r in range(1, self.nrow):                          # 列 c の、内側の横の罫線
                if not self._covered("h", self.ys[r], left, right):
                    self._union((r - 1) * self.ncol + c, r * self.ncol + c)

    def contains(self, ln):
        x0, y0, x1, y1 = self.bbox()
        cx, cy = (ln.x0 + ln.x1) / 2, (ln.y0 + ln.y1) / 2
        return x0 - 2 <= cx <= x1 + 2 and y0 - 2 <= cy <= y1 + 2

    def cell_at(self, cx, cy):
        c = min(max(bisect.bisect_right(self.xs, cx) - 1, 0), self.ncol - 1)
        r = min(max(sum(1 for y in self.ys[1:] if cy < y), 0), self.nrow - 1)    # 下へ数える
        return self._root(r * self.ncol + c)

    def markdown(self, lines):
        # 行ではなく 1 文字ずつの位置でマスに入れる。pdfminer は、縦に並んだ 1 文字のマス（○ ×）を
        # 縦書きの 1 行にまとめてしまうことがあり、行のまま扱うと、別のマスの文字が混ざる。
        cells = {}
        for ln in lines:
            for ch in ln.chars:
                cells.setdefault(self.cell_at((ch[1] + ch[3]) / 2, (ch[2] + ch[4]) / 2), []).append(ch)
        rows = []
        for r in range(self.nrow):
            row = []
            for c in range(self.ncol):
                i = r * self.ncol + c
                row.append(_cell_text(_chars_to_lines(cells.get(i, []))) if self._root(i) == i else "")
            rows.append(row)
        return md_table(rows)


def _chars_to_lines(chars):
    """1 文字ずつの集まりを、高さの近いものごとの行（左から右）にする。"""
    rows = []
    for ch in sorted(chars, key=lambda c: -(c[2] + c[4]) / 2):
        cy = (ch[2] + ch[4]) / 2
        if rows and abs(rows[-1]["cy"] - cy) <= max(ch[5], 1) * 0.5:
            rows[-1]["chars"].append(ch)
        else:
            rows.append({"cy": cy, "chars": [ch]})
    out = []
    for row in rows:
        cs = sorted(row["chars"], key=lambda c: c[1])
        text = cs[0][0]
        for a, b in zip(cs, cs[1:]):
            if b[1] - a[3] > max(b[5], 1) * 0.25 and not (_CJK.search(a[0]) and _CJK.search(b[0])):
                text += " "                      # 英数字の単語の区切り
            text += b[0]
        text = text.strip()
        if text:
            out.append(_Line(text, max(c[5] for c in cs), cs[0][1], min(c[2] for c in cs), max(c[4] for c in cs), -1))
    return out


def _cell_text(lines):
    """マスの中の行をつなぐ。すきまが開いた行は改行（<br>）、続く行は 1 つにつなぐ。"""
    lines = sorted(lines, key=lambda l: (-round(l.y1), l.x0))
    text, prev = "", None
    for ln in lines:
        if prev is None:
            text = ln.text
        elif prev.y0 - ln.y1 > ln.size * 0.7:
            text += "<br>" + ln.text
        elif abs(prev.y0 - ln.y0) < ln.size * 0.5:       # 同じ高さの行は左から右へ
            text = _join(text, ln.text)
        else:
            text = _join(text, ln.text)
        prev = ln
    return text


def _apply_tables(lines, segs, result):
    """罫線のある表を見つけ、表の中の行を 1 つの印（表の Markdown）に置き換える。"""
    if len(segs) < 4:
        return lines
    tables = [t for t in (_Table(g) for g in _components(segs)) if t.ok()]
    if not tables:
        return lines
    out, inside, placed = [], {id(t): [] for t in tables}, set()
    for ln in lines:
        owner = next((t for t in tables if t.contains(ln)), None)
        if owner is None:
            out.append(ln)
            continue
        inside[id(owner)].append(ln)
        if id(owner) not in placed:            # 表の最初の行がある位置（読む順）に、表を置く
            placed.add(id(owner))
            x0, y0, x1, y1 = owner.bbox()
            out.append(_Line("", 0.0, x0, y0, y1, -1, x1=x1, md=owner))
    for ln in out:
        if isinstance(ln.md, _Table):
            t = ln.md
            ln.md = t.markdown(inside[id(t)])
            result.tables = getattr(result, "tables", 0) + 1
            result.table_merged = getattr(result, "table_merged", 0) + t.merged
    return out


# ---------------- 罫線のない表（文字の位置からの推測） ----------------
# OCR で文字を埋め込んだ PDF には罫線が無い。ただし、列の区切りは、文字の層に残っている:
#  - 1 行の中の「2 字以上の空白」（全角空白の連続）
#  - 同じ高さに、横に離れて並ぶ文字
# 同じ高さのセルを行にし、列の区切りは、文字の位置を横へ投影して、どの行にもかからない縦の帯で決める。
# 罫線のある表と違い、あくまで推測なので、組んだ数を知らせる。

_MAX_CELL = 40          # これより長いセルは、文章の行とみなす（表の行ではない）
_MEDIAN_CELL = 20       # セルの長さの中央値がこれを超えるときは、段組の文章と見分けがつかないので表にしない
_MIN_ROWS = 3


def _cells_of(ln):
    """行を、列の区切り（2 字以上の空白、または大きなすきま）でセルに分ける。[(文字, x0, x1)]。
    1 字だけの空白は、セルの中の文字として残す（「第　3期」のような字間）。"""
    cells, cur, pend = [], [], []

    def flush():
        nonlocal cur
        if cur:
            cells.append(("".join(c[0] for c in cur), cur[0][1], cur[-1][3]))
        cur = []

    prev = None
    for ch in ln.chars:
        if ch[0].isspace():
            pend.append(ch)
            continue
        wide_gap = prev is not None and ch[1] - prev[3] > max(ch[5], 1) * 1.5 and not pend
        if cur and (len(pend) >= 2 or wide_gap):
            flush()
        elif cur and pend:
            cur.extend(pend)
        pend, prev = [], ch
        cur.append(ch)
    flush()
    return cells or [(ln.text, ln.x0, ln.x1)]


def _visual_rows(lines):
    """同じ高さのセルをまとめて行にする。[{"yc", "size", "cells": [(文字, x0, x1)]}]（上から下）"""
    items = []
    for ln in lines:
        yc = (ln.y0 + ln.y1) / 2
        for text, x0, x1 in _cells_of(ln):
            items.append((yc, ln.size, text, x0, x1, ln))
    items.sort(key=lambda t: -t[0])
    rows = []
    for yc, size, text, x0, x1, ln in items:
        if rows and abs(rows[-1]["yc"] - yc) <= max(size, 1) * 0.5:
            rows[-1]["cells"].append((text, x0, x1))
            rows[-1]["lines"].add(id(ln))
        else:
            rows.append({"yc": yc, "size": size, "cells": [(text, x0, x1)], "lines": {id(ln)}})
    for r in rows:
        r["cells"].sort(key=lambda c: c[1])
    return rows


def _columns(rows):
    """行の中のセルの位置を横へ投影し、どの行にもかからない縦の帯で列を分ける。[(x0, x1)]"""
    size = statistics.median(r["size"] for r in rows)
    spans = sorted((c[1], c[2]) for r in rows for c in r["cells"])
    cols = [list(spans[0])]
    for x0, x1 in spans[1:]:
        if x0 - cols[-1][1] >= max(size, 1) * 1.2:       # 帯（どのセルにもかからない）
            cols.append([x0, x1])
        else:
            cols[-1][1] = max(cols[-1][1], x1)
    return [tuple(c) for c in cols]


def _build_guess_table(rows):
    """行の並びから、表の Markdown を作る。表と認められなければ None。
    表にすると「この行のこの値」という主張になる。自信のないものは表にせず、文章のまま残す。"""
    cols = _columns(rows)
    if len(cols) < 2:
        return None
    grid, spread, conflicts, blanks = [], 0, 0, 0
    for r in rows:
        cells = [""] * len(cols)
        used = set()
        for text, x0, x1 in r["cells"]:
            cx = (x0 + x1) / 2
            k = next((i for i, (a, b) in enumerate(cols) if a - 1 <= cx <= b + 1), None)
            if k is None:
                return None
            if cells[k]:
                conflicts += 1                  # 同じ列に 2 つ入った＝位置がそろっていない
                cells[k] += " " + text
            else:
                cells[k] = text
            used.add(k)
        spread += len(used) >= 2
        blanks += len(cols) - len(used)
        grid.append(cells)
    n = len(rows)
    if spread < n * 0.8:                        # 2 列以上に文字がある行が、ほとんどでなければ、表ではない
        return None
    if conflicts > n * 0.1:                     # 位置がそろわない行が多い（OCR の並びが乱れている）
        return None
    if blanks > n * len(cols) * 0.35:           # 空欄だらけは、列がそろっていない
        return None
    return md_table(grid)


def _guess_tables(lines, result):
    """罫線のない表らしい並びを見つけ、その行を、表の印（Markdown）に置き換える。"""
    flow = [ln for ln in lines if ln.md is None and ln.chars]
    if len(flow) < _MIN_ROWS:
        return lines
    rows = _visual_rows(flow)

    def qualifies(r):
        return len(r["cells"]) >= 2 and all(len(c[0]) <= _MAX_CELL for c in r["cells"])

    runs, cur = [], []
    for r in rows:
        if qualifies(r):
            cur.append(r)
        else:
            if len(cur) >= _MIN_ROWS:
                runs.append(cur)
            cur = []
    if len(cur) >= _MIN_ROWS:
        runs.append(cur)

    marks = {}                     # 表にした行の id → 表の印（最初の行の位置にだけ置く）
    taken = set()
    for run in runs:
        lens = [len(c[0]) for r in run for c in r["cells"]]
        if statistics.median(lens) > _MEDIAN_CELL:
            continue
        md = _build_guess_table(run)
        if md is None:
            continue
        ids = set().union(*(r["lines"] for r in run))
        if ids & taken:
            continue
        taken |= ids
        x0 = min(c[1] for r in run for c in r["cells"])
        x1 = max(c[2] for r in run for c in r["cells"])
        mark = _Line("", 0.0, x0, run[-1]["yc"], run[0]["yc"], -1, x1=x1, md=md)
        marks[ids_first(lines, ids)] = mark
        result.guess_tables += 1
    if not taken:
        return lines
    out = []
    for i, ln in enumerate(lines):
        if i in marks:
            out.append(marks[i])
        if id(ln) not in taken:
            out.append(ln)
    return out


def ids_first(lines, ids):
    """表にした行のうち、読む順で最初の行の位置。"""
    return next(i for i, ln in enumerate(lines) if id(ln) in ids)


def _join(a, b):
    """行をつなぐ。日本語どうしは空白なし、英数字が絡むときは空白 1 つ。"""
    if not a:
        return b
    if _CJK.search(a[-1]) or _CJK.search(b[0]):
        return a + b
    return a + " " + b


def _drop_repeated(pages, heights, result):
    """全ページに繰り返される上下の行を省く。3 ページ未満では判定しない。"""
    if len(pages) < 3:
        return 0

    def key(ln, h):
        pos = ln.y1 / h
        if 0.08 < pos < 0.92:
            return None
        return (re.sub(r"\d+", "#", ln.text), "上" if pos >= 0.92 else "下")

    counts = Counter()
    for lines, h in zip(pages, heights):
        for k in {key(ln, h) for ln in lines if ln.md is None} - {None}:
            counts[k] += 1
    need = max(3, int(len(pages) * 0.6))
    repeated = {k for k, n in counts.items() if n >= need}
    dropped = 0
    for i, (lines, h) in enumerate(zip(pages, heights)):
        keep = []
        for ln in lines:
            if ln.md is None and key(ln, h) in repeated:
                dropped += 1
            else:
                keep.append(ln)
        pages[i] = keep
    if dropped:
        result.warnings.append("全ページに繰り返される上下の行（ヘッダ・フッタ・ページ番号らしいもの）%d 行を省きました。" % dropped)
    return dropped


def _heading_levels(pages):
    sizes = Counter()
    for lines in pages:
        for ln in lines:
            sizes[ln.size] += len(ln.text)
    if not sizes:
        return None, {}
    body = sizes.most_common(1)[0][0]
    total = sum(sizes.values())
    # 文字の大きさが何種類にもばらつく PDF（OCR で文字を埋めたもの）では、大きさは見出しの手がかりにならない。
    # 実測: デジタル作成は 1% 以上を占める大きさが 3〜5 種類、OCR 済みは 10 種類以上。
    if sum(1 for v in sizes.values() if v >= total * 0.01) > 8:
        return body, None
    bigger = sorted({s for s in sizes if s >= body * 1.2 and s > 0}, reverse=True)[:4]
    return body, {s: i + 1 for i, s in enumerate(bigger)}


def _continues(prev, ln):
    """大きさが同じで、下にあり、字下げが大きくずれていない（段落の続きになりうる）。"""
    return (prev is not None and abs(prev.size - ln.size) <= 0.6
            and ln.y0 <= prev.y0 and abs(ln.x0 - prev.x0) <= ln.size * 2.5)


def _leading(pages):
    """行と行のすきまの、文書全体での典型値。行間は文書ごとに違う（詰まった論文も、広い資料もある）。"""
    gaps = []
    for lines in pages:
        for prev, ln in zip(lines, lines[1:]):
            if _continues(prev, ln):
                gaps.append(prev.y0 - ln.y1)
    if not gaps:
        return 0.0
    gaps.sort()
    return gaps[len(gaps) // 2]


def _right_edge(lines):
    """そのページの本文の右端。長い行（25 字以上。折り返された行）の右端の、上位の値。長い行が少ないページは None。"""
    xs = sorted(l.x1 for l in lines if l.md is None and len(l.text) >= 25)
    if len(xs) >= 3:
        return xs[int(len(xs) * 0.85)]
    # 長い行がない（項目の短い行ばかりの）ページは、いちばん右まで届く行を基準にする。折り返された段落は、ほぼ無いとみなす
    allx = [l.x1 for l in lines if l.md is None]
    return max(allx) if len(allx) >= 3 else None


def _same_paragraph(prev, ln, leading, right=None):
    """直前の行の続きか。すきまが典型的な行間より大きく開けば、新しい段落。
    PDF の「箱」は 1 行ずつに割れていることが多いので、箱の区切りは当てにしない。"""
    if not _continues(prev, ln):
        return False
    if right is not None and prev.x1 < right - 6 * max(prev.size, 1):
        return False                      # 前の行が、右端よりかなり手前で終わっている＝そこで段落（項目）が終わっている
    return (prev.y0 - ln.y1) <= max(leading, 0) + ln.size * 0.35


def _page_md(lines, body, levels, leading):
    out = []
    right = _right_edge(lines)
    para = ""
    prev = None

    def flush():
        nonlocal para
        if para:
            out.append(para)
        para = ""

    for ln in lines:
        if ln.md is not None:
            flush()
            out.append(ln.md)
            prev = None
            continue
        level = levels.get(ln.size)
        if level and len(ln.text) <= 80:
            flush()
            out.append("#" * level + " " + ln.text)
            prev = None
            continue
        m = _BULLET.match(ln.text)
        if m:
            flush()
            para = "- " + ln.text[m.end():]
        elif _NUMBERED.match(ln.text):
            flush()
            para = ln.text
        elif _same_paragraph(prev, ln, leading, right):
            para = _join(para, ln.text)
        else:
            flush()
            para = ln.text
        prev = ln
    flush()
    # 続く箇条書き・番号つきの項目は、空行を挟まず 1 つのリストにする
    text = ""
    for item in out:
        if text:
            listy = lambda t: t.startswith("- ") or bool(_NUMBERED.match(t))
            last = text.rsplit("\n", 1)[-1]
            if listy(item) and listy(last) and item.startswith("- ") == last.startswith("- "):
                # 続く項目は、空行を挟まない。ただし、Markdown では、行末の改行 1 つは空白になる（プレビューで 1 行につながる）ので、
                # 「①」「（１）」「３．」のような項目の前には、行末に空白 2 つ（強制改行）を付けて、PDF の行のまま見えるようにする。Markdown の箇条書き（「- 」「1. 」）は、そのままでよい
                text += "\n" if (item.startswith("- ") or re.match(r"\d+[.)] ", item)) else "  \n"
            else:
                text += "\n\n"
        text += item
    return text


_dups = [0]


class _DedupAggregator(PDFPageAggregator):
    """同じ文字を、ほぼ同じ位置に重ねて描いたもの（疑似太字・影つき・二重描画）を、1 つにする。
    重なったまま読むと、文字が交互に混ざって（「１１１１２２２２月度」）、行も段落も壊れるため。
    同じ文字で、字の幅の 4 割より近い（縦も、字の高さの 4 割より近い）ものだけを重なりとみなす。
    隣り合う同じ文字（「ああ」「１１」）は、字の幅だけ離れているので、残る。"""

    def begin_page(self, page, ctm):
        super().begin_page(page, ctm)
        self._seen = {}
        self._page_dups = 0

    def render_char(self, matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate):
        before = len(self.cur_item._objs)
        adv = super().render_char(matrix, font, fontsize, scaling, rise, cid, ncs, graphicstate)
        objs = self.cur_item._objs
        if len(objs) > before and isinstance(objs[-1], LTChar):
            c = objs[-1]
            t = c.get_text()
            if t.strip() and c.width > 0 and c.height > 0:
                lst = self._seen.setdefault(t, [])
                for x0, y0, w, h in lst:
                    if abs(c.x0 - x0) < 0.4 * min(w, c.width) and abs(c.y0 - y0) < 0.4 * min(h, c.height):
                        objs.pop()
                        _dups[0] += 1
                        self._page_dups += 1
                        break
                else:
                    lst.append((c.x0, c.y0, c.width, c.height))
        return adv


def _extract_pages(path, laparams):
    """pdfminer の extract_pages と同じ。重ね打ちの文字だけ、読み込みの時点で除く。"""
    with open(path, "rb") as fp:
        rm = PDFResourceManager()
        dev = _DedupAggregator(rm, laparams=laparams)
        interp = PDFPageInterpreter(rm, dev)
        for page in PDFPage.get_pages(fp):
            interp.process_page(page)
            res = dev.get_result()
            res.overlaid = dev._page_dups          # このページで 1 つにした重ね打ちの文字数
            yield res


def convert(path, kind, sink, result, **options):
    _radicals[0] = 0
    _dups[0] = 0
    _reordered[0] = 0
    result.tables = result.table_merged = result.guess_tables = 0
    laparams = LAParams(detect_vertical=True, boxes_flow=0.5)
    pages, segs, heights = [], [], []
    for page in _extract_pages(path, laparams):
        lines = _lines_of(page)
        pages.append(_reorder(lines, float(page.width)) if getattr(page, "overlaid", 0) else lines)   # 重ね打ちのあるページ（OCR で文字を重ねた PDF）だけ
        segs.append(_segments(page))
        heights.append(float(page.height) or 1.0)
    if not pages:
        raise ConvertError("ページがありません。")

    total = sum(len(ln.text) for ls in pages for ln in ls)
    if total == 0:
        raise NeedsOcr("この PDF には文字の層がありません（画像だけのスキャンです）。\n"
                       "OCR で文字を埋め込んでから、もう一度開いてください。")
    cid = sum(len(m) for ls in pages for ln in ls for m in _CID.findall(ln.text))
    if cid * 7 > total:     # (cid:123) は 1 つで 7 文字以上。割合ではなく、文字としては読めていない量で見る
        raise NeedsOcr("この PDF は、文字を取り出せない形式で埋め込まれています（フォントに文字の対応表がありません）。\n"
                       "OCR で文字を埋め込み直してから、もう一度開いてください。")

    empty = [i + 1 for i, ls in enumerate(pages) if not ls]
    if empty:
        shown = "、".join(str(n) for n in empty[:15]) + (" ほか" if len(empty) > 15 else "")
        result.warnings.append("文字のないページがあります（%s ページ）。画像だけのページは、OCR が必要です。" % shown)

    if _dups[0]:
        result.warnings.append("同じ位置に重ねて描かれた文字 %d 字を、1 つにしました（疑似太字・影つきの文字。重ねたままだと、文字が混ざるため）。" % _dups[0])
    if _reordered[0]:
        result.warnings.append("文字の並び順が、読む順とかけ離れたページ %d 枚を、上から下・左から右の順に並べ直しました。順序が合っているか、元の PDF と見比べてください。" % _reordered[0])
    if _radicals[0]:
        result.warnings.append("康熙部首（見た目は漢字で、別の文字コード）%d 字を、同じ形の通常の漢字に直しました。" % _radicals[0])
    # 文字の有無の判定は、表に置き換える前の行で済ませた（文字がすべて表の中の PDF を、画像だけと誤らないため）
    pages = [_guess_tables(_apply_tables(ls, sg, result), result) for ls, sg in zip(pages, segs)]
    _drop_repeated(pages, heights, result)
    body, levels = _heading_levels(pages)
    first = None          # 文書全体では見出しを作れないときの、1 ページ目だけの見出しの大きさ
    if levels is None:
        levels = {}
        # 表題は、たいてい 1 ページ目にある。資料を束ねた PDF は、後ろのページで大きさの種類が増えるだけなので、
        # 1 ページ目だけで判定し直す（1 ページ目も大きさがばらつくもの＝OCR などは、作らない）
        first_body, first = _heading_levels(pages[:1])
        if first:
            body = first_body
            result.warnings.append("文字の大きさが一定でない PDF なので、見出しは 1 ページ目だけに作りました。")
        else:
            result.warnings.append("文字の大きさが一定でない PDF（OCR で文字を埋め込んだものに多い）なので、見出しは作りませんでした。")
    leading = _leading(pages)

    table_like = []
    for i, ls in enumerate(pages):
        ls = [ln for ln in ls if ln.md is None]
        short = sum(1 for ln in ls if len(ln.text) <= 8)
        if short >= 12 and short * 2 > len(ls):
            table_like.append(i + 1)
    if table_like:
        result.warnings.append("表らしい並びが残っています（%s ページ）。表にできなかったので、文字が読む順に並びます。"
                               % "、".join(str(n) for n in table_like[:15]))
    if result.guess_tables:
        result.warnings.append("罫線のない表らしい並び %d 個を、文字の位置と空白からの推測で、表にしました。"
                               "列の区切りや行のずれがないか、元の PDF と見比べて確認してください。" % result.guess_tables)
    if result.tables:
        msg = "罫線のある表 %d 個を、Markdown の表にしました（1 行目を見出し行として扱っています）。" % result.tables
        if result.table_merged:
            msg += "結合したマスが %d か所あり、文字は結合の左上に入れ、残りは空欄です。" % result.table_merged
        result.warnings.append(msg)

    parts = []
    for i, ls in enumerate(pages):
        body_md = _page_md(ls, body, first if (first and i == 0) else levels, leading)
        parts.append("<!-- ページ %d -->\n\n%s" % (i + 1, body_md) if body_md else "<!-- ページ %d（文字なし） -->" % (i + 1))
    result.markdown = "\n\n".join(parts)
    result.warnings.append("PDF の見出し・段落・箇条書きは、文字の大きさと位置からの推測です。段をまたぐ段落は、ページの切れ目で分かれます。")

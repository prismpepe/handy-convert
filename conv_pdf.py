"""PDF（文字の層があるもの）→ Markdown。

PDF は「文字の座標」の集まりで、見出し・段落・表の構造を持たない。ここでやるのは推測:
- 本文より明らかに大きい短い行を見出しにする（文字の大きさの順に # の数を決める）
- 同じ箱の行を段落にまとめる。日本語の行末に空白は入れず、英語には入れる
- 全ページに繰り返される上下の行（ヘッダ・フッタ・ページ番号）を省く。省いた数は知らせる
- 表は復元しない。表らしい並びのあるページを知らせる

文字の層が無い PDF（スキャン）は NeedsOcr で止める。OCR は、このアプリには入れない。
"""
import re
import statistics
from collections import Counter

from pdfminer.high_level import extract_pages
from pdfminer.layout import LAParams, LTChar, LTTextContainer, LTTextLine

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
    __slots__ = ("text", "size", "x0", "y0", "y1", "box")

    def __init__(self, text, size, x0, y0, y1, box):
        self.text, self.size, self.x0, self.y0, self.y1, self.box = text, size, x0, y0, y1, box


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
            out.append(_Line(text, size, ln.x0, ln.y0, ln.y1, boxes))
    return out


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
        for k in {key(ln, h) for ln in lines} - {None}:
            counts[k] += 1
    need = max(3, int(len(pages) * 0.6))
    repeated = {k for k, n in counts.items() if n >= need}
    dropped = 0
    for i, (lines, h) in enumerate(zip(pages, heights)):
        keep = []
        for ln in lines:
            if key(ln, h) in repeated:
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


def _same_paragraph(prev, ln, leading):
    """直前の行の続きか。すきまが典型的な行間より大きく開けば、新しい段落。
    PDF の「箱」は 1 行ずつに割れていることが多いので、箱の区切りは当てにしない。"""
    if not _continues(prev, ln):
        return False
    return (prev.y0 - ln.y1) <= max(leading, 0) + ln.size * 0.35


def _page_md(lines, body, levels, leading):
    out = []
    para = ""
    prev = None

    def flush():
        nonlocal para
        if para:
            out.append(para)
        para = ""

    for ln in lines:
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
        elif _same_paragraph(prev, ln, leading):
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
            text += ("\n" if listy(item) and listy(text.rsplit("\n", 1)[-1]) else "\n\n")
        text += item
    return text


def convert(path, kind, sink, result, **options):
    _radicals[0] = 0
    laparams = LAParams(detect_vertical=True, boxes_flow=0.5)
    pages, heights = [], []
    for page in extract_pages(path, laparams=laparams):
        pages.append(_lines_of(page))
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

    if _radicals[0]:
        result.warnings.append("康熙部首（見た目は漢字で、別の文字コード）%d 字を、同じ形の通常の漢字に直しました。" % _radicals[0])
    _drop_repeated(pages, heights, result)
    body, levels = _heading_levels(pages)
    if levels is None:
        levels = {}
        result.warnings.append("文字の大きさが一定でない PDF（OCR で文字を埋め込んだものに多い）なので、見出しは作りませんでした。")
    leading = _leading(pages)

    table_like = []
    for i, ls in enumerate(pages):
        short = sum(1 for ln in ls if len(ln.text) <= 8)
        if short >= 12 and short * 2 > len(ls):
            table_like.append(i + 1)
    if table_like:
        result.warnings.append("表らしい並びがあります（%s ページ）。PDF の表は復元しないので、文字が読む順に並びます。"
                               % "、".join(str(n) for n in table_like[:15]))

    parts = []
    for i, ls in enumerate(pages):
        body_md = _page_md(ls, body, levels, leading)
        parts.append("<!-- ページ %d -->\n\n%s" % (i + 1, body_md) if body_md else "<!-- ページ %d（文字なし） -->" % (i + 1))
    result.markdown = "\n\n".join(parts)
    result.warnings.append("PDF の見出し・段落・箇条書きは、文字の大きさと位置からの推測です。段をまたぐ段落は、ページの切れ目で分かれます。")

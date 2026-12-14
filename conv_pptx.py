"""PowerPoint（.pptx）→ Markdown。スライドごとに見出しをつけ、読む順（上→下、左→右）に並べる。"""
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from conv_text import md_table


def _walk(shapes):
    """グループの中まで、図形を平らに取り出す。"""
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _walk(sh.shapes)
        else:
            yield sh


def _order(sh):
    return (sh.top if sh.top is not None else 0, sh.left if sh.left is not None else 0)


def _paragraphs(tf):
    lines = []
    for p in tf.paragraphs:
        text = "".join(r.text for r in p.runs).strip()
        if not text:
            continue
        lines.append(("  " * min(p.level, 6)) + "- " + text)
    return lines


def convert(path, kind, sink, result, **options):
    prs = Presentation(path)
    parts = []
    skipped = {"グラフ": 0, "図形の中のスマートアート等": 0}
    for n, slide in enumerate(prs.slides, 1):
        title_shape = slide.shapes.title
        title = (title_shape.text_frame.text.strip() if title_shape is not None and title_shape.has_text_frame else "")
        out = ["## %d. %s" % (n, title or "（タイトルなし）")]
        for sh in sorted(_walk(slide.shapes), key=_order):
            if title_shape is not None and sh.shape_id == title_shape.shape_id:
                continue
            if sh.has_text_frame if hasattr(sh, "has_text_frame") else False:
                lines = _paragraphs(sh.text_frame)
                if lines:
                    # 1 行だけの文は箇条書きにしない（キャプション・本文のことが多い）
                    out.append(lines[0][2:] if len(lines) == 1 and not lines[0].startswith(" ") else "\n".join(lines))
            elif getattr(sh, "has_table", False) and sh.has_table:
                out.append(md_table([[c.text for c in r.cells] for r in sh.table.rows]))
            elif sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                img = sh.image
                out.append("![画像](%s)" % sink.add(img.blob, img.ext))
            elif getattr(sh, "has_chart", False) and sh.has_chart:
                skipped["グラフ"] += 1
        if slide.has_notes_slide:
            note = slide.notes_slide.notes_text_frame.text.strip() if slide.notes_slide.notes_text_frame else ""
            if note:
                out.append("\n".join("> " + ln for ln in ["発表者メモ:"] + note.splitlines()))
        parts.append("\n\n".join(out))
    if skipped["グラフ"]:
        result.warnings.append("グラフ %d 点は変換していません（数値は取り出せますが、未対応です）。" % skipped["グラフ"])
    result.markdown = "\n\n".join(parts)

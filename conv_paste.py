"""貼り付けられた内容（クリップボード）を Markdown に整える。

AI チャットの回答をコピーしたとき、クリップボードには次の 2 つが入っていることが多い:
  ・テキスト: 回答の Markdown（コピーボタン）か、見た目どおりの文字（範囲選択）
  ・HTML    : 範囲選択でコピーしたときの、描画された見た目
Markdown の文字列に見えるときはテキストを整え（箇条書きの記号をそろえる）、
そうでなければ HTML を Markdown に変換する。「自動」が外れたときは、呼び出し側が
mode で "text" / "html" を指定できる。

注意: エディターからコピーした Markdown のソースにも HTML が付くことがある（色付けの span など）。
そのため、テキストが Markdown らしければ HTML は使わない。
"""
import re

from converter import ConvertError, ImageSink, Result

_MD_HINT = re.compile(r"^\s*(#{1,6}\s|[-*+]\s|\d+[.)]\s|```|~~~|\|.*\||>\s)", re.M)


def looks_markdown(text):
    return bool(_MD_HINT.search(text or "")) or "**" in (text or "")


def paste_to_markdown(text="", html="", mode="auto", bullets=True, title=""):
    """(Result, 使った方法 "text"|"html") を返す。空なら ConvertError。"""
    text, html = text or "", html or ""
    if not text.strip() and not html.strip():
        raise ConvertError("貼り付けるものがありません。コピーしてから Ctrl+V で貼り付けてください。")
    if mode not in ("auto", "text", "html"):
        mode = "auto"
    use = mode
    if use == "auto":
        use = "html" if (html.strip() and not looks_markdown(text)) else "text"
    if use == "html" and not html.strip():
        use = "text"                       # HTML が付いていなければ、選べるのはテキストだけ
    if use == "text" and not text.strip():
        use = "html"

    result = Result()
    if use == "text":
        from conv_text import normalize_bullets
        md = text.replace("\r\n", "\n")
        if bullets:
            md, n = normalize_bullets(md)
            if n:
                result.warnings.append("箇条書きの記号 %d 行を「-」にそろえました。" % n)
    else:
        from conv_html import html_to_markdown
        # HTML の断片（Windows のクリップボード形式の見出し行 Version: / StartFragment など）を除く
        frag = re.search(r"<!--StartFragment-->(.*)<!--EndFragment-->", html, re.S)
        sink = ImageSink("貼り付け")
        md = html_to_markdown(frag.group(1) if frag else html, sink, result, base_note=False)
        if sink.images:
            md = re.sub(r"!\[[^\]]*\]\(貼り付け_images/[^)]*\)\n?", "", md)
            result.warnings.append("貼り付けに含まれる画像 %d 点は、文字だけの Markdown にできないので省きました。"
                                   "画像が必要なときは、ファイルにして変換してください。" % len(sink.images))
        if not md.strip():
            raise ConvertError("HTML から文字を取り出せませんでした。「テキストとして」を試してください。")
    md = md.strip("\n") + "\n"
    title = " ".join((title or "").split())
    if title:
        first = next((l for l in md.split("\n") if l.strip()), "")
        if first.strip() == "# " + title:
            pass                               # 同じ見出しが既にあるときは重ねない
        else:
            md = "# %s\n\n%s" % (title, md)
    result.markdown = md
    return result, use


def with_origin(markdown, title="", used="", html=""):
    """ファイルに保存する Markdown の先頭に、出典のコメントを付ける。元のファイルが無いので、「クリップボード」と日時・種類を書く。
    HTML に出典の URL（Windows のクリップボード形式の SourceURL）が付いていれば、それも書く。"""
    import origin
    if markdown.lstrip().startswith("<!-- " + origin.HEADER):
        return markdown                    # すでに付いている（保存を繰り返したとき）
    m = re.search(r"SourceURL:\s*(\S+)", html or "")
    kind = {"text": "テキスト", "html": "HTML"}.get(used, "貼り付け")
    return origin.build("クリップボード", type=kind, url=m.group(1) if m else None, title=" ".join((title or "").split()) or None) + "\n" + markdown


def save_markdown(path, markdown):
    """整えた Markdown をファイルに書く（UTF-8・BOM なし）。拡張子が無ければ .md を付ける。書いたパスを返す。"""
    import os
    if not os.path.splitext(path)[1]:
        path += ".md"
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(markdown)
    return path


_BAD = re.compile(r'[\\/:*?"<>|\x00-\x1f]')
_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {"COM%d" % i for i in range(1, 10)} | {"LPT%d" % i for i in range(1, 10)}


def safe_filename(name, default="貼り付け"):
    """Windows のファイル名に使えない文字を除く（全角の記号に置き換えず、取り除く）。拡張子 .md は付けない。"""
    name = _BAD.sub("", name or "").strip().rstrip(". ")
    if name.lower().endswith(".md"):
        name = name[:-3].rstrip(". ")
    if not name or name.upper() in _RESERVED:
        name = default
    return name[:120]

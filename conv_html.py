"""HTML → Markdown。Word（mammoth の出力）もここを通る。"""
import base64
import re

from bs4 import BeautifulSoup, Comment
from markdownify import MarkdownConverter

from conv_text import decode_text

_DROP = ("script", "style", "noscript", "template", "iframe", "object", "embed", "canvas")
_DATA_URI = re.compile(r"^data:image/([a-zA-Z0-9.+-]+);base64,(.*)$", re.S)


class _Conv(MarkdownConverter):
    """表の 1 マスの改行を <br> にする（Markdown の表を壊さないため）。"""

    def convert_td(self, el, text, parent_tags=None):
        return super().convert_td(el, text.replace("\n", "<br>").strip(), parent_tags)

    convert_th = convert_td


def html_to_markdown(html, sink, result, *, main_only=False, base_note=True):
    """HTML の文字列を Markdown へ。落としたものは result.warnings に書く。"""
    soup = BeautifulSoup(html, "lxml")
    for tag in soup.find_all(_DROP):
        tag.decompose()
    for c in soup.find_all(string=lambda s: isinstance(s, Comment)):
        c.extract()

    root = soup.body or soup
    if main_only:
        main = soup.find("main") or soup.find("article")
        if main is not None:
            root = main
        else:
            result.warnings.append("「本文だけ」を指定しましたが、main / article が見つからないため、全体を変換しました。")

    _images(root, sink, result)
    _check_tables(root, result)
    if not main_only:
        side = [t for t in ("nav", "aside", "footer", "header") if root.find(t)]
        if side and base_note:
            result.warnings.append("ページ全体を変換しました（%s を含みます）。本文だけにしたいときは「本文だけ」を選んでください。"
                                   % "・".join(side))

    md = _Conv(heading_style="ATX", bullets="-", strip=["span"]).convert_soup(root)
    md = re.sub(r"\n{3,}", "\n\n", md)
    return md.strip()


def _images(root, sink, result):
    remote = empty = 0
    for img in root.find_all("img"):
        src = (img.get("src") or "").strip()
        if not src:                                       # リンク先のない画像（落ちた画像など）。壊れた画像のアイコンになるので、書かない
            empty += 1
            img.decompose()
            continue
        m = _DATA_URI.match(src)
        if m:
            try:
                img["src"] = sink.add(base64.b64decode(m.group(2)), m.group(1))
            except Exception:
                result.warnings.append("画像の埋め込みデータを読めませんでした。")
        elif re.match(r"^(https?:)?//", src):
            remote += 1
        if not (img.get("alt") or "").strip():
            img["alt"] = "画像"
    if empty:
        result.warnings.append("画像の場所（src）が空の画像が %d 点あります（元のメールやページで、画像が落ちているものです）。書きませんでした。" % empty)
    if remote:
        result.warnings.append("外部の画像 %d 点は、URL のまま書きました（元のページが消えると表示されません）。" % remote)


def _check_tables(root, result):
    n = 0
    for cell in root.find_all(["td", "th"]):
        for a in ("colspan", "rowspan"):
            try:
                if int(cell.get(a, 1)) > 1:
                    n += 1
            except ValueError:
                pass
    if n:
        result.warnings.append("結合したマスのある表があります（%d マス）。Markdown の表は結合を表せないので、位置がずれる可能性があります。" % n)
    nested = [t for t in root.find_all("table") if t.find_parent("table")]
    if nested:
        result.warnings.append("表の中の表があります（%d 個）。Markdown では崩れます。" % len(nested))


def convert(path, kind, sink, result, **options):
    with open(path, "rb") as f:
        data = f.read()
    # meta charset を見る前に decode_text で当たることが多い。外れたら chardet
    text, enc = decode_text(data)
    m = re.search(rb'charset=["\']?([A-Za-z0-9_-]+)', data[:4096], re.I)
    if m:
        try:
            text = data.decode(m.group(1).decode("ascii"))
        except (LookupError, UnicodeDecodeError):
            pass
    elif "（推定）" in enc:
        result.warnings.append("文字コードを %s と推定しました。文字化けがないか確認してください。" % enc)
    result.markdown = html_to_markdown(text, sink, result, main_only=bool(options.get("main_only")))

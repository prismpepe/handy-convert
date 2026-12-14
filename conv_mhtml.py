"""MHTML（.mhtml / .mht）の変換。

ブラウザーの「ページを保存（単一ファイル）」が作る形式。MIME の multipart で、
HTML 本体と、画像などの部品（Content-Location / Content-ID で指される）が入っている。
HTML 本体の画像参照を部品の実体（data URI）に置き換えてから、通常の HTML 変換に渡す。
"""
import base64
import re
from email import message_from_binary_file, policy
from urllib.parse import urljoin

from bs4 import BeautifulSoup

from conv_html import html_to_markdown
from conv_text import decode_text
from converter import ConvertError


def _decode(part):
    data = part.get_payload(decode=True) or b""
    cs = part.get_content_charset()
    if cs:
        try:
            return data.decode(cs)
        except (LookupError, UnicodeDecodeError):
            pass
    return decode_text(data)[0]


def _norm(url):
    return (url or "").strip().split("#")[0]


def convert(path, kind, sink, result, **options):
    with open(path, "rb") as f:
        msg = message_from_binary_file(f, policy=policy.default)
    if not msg.is_multipart() and msg.get_content_type() != "text/html":
        raise ConvertError("MHTML として読めませんでした（MIME の形式ではありません）。")

    page, base = None, ""
    images = {}      # URL または cid: → data URI
    for part in msg.walk():
        if part.is_multipart():
            continue
        ctype = part.get_content_type()
        loc = _norm(part.get("Content-Location"))
        if ctype == "text/html" and page is None:
            page, base = _decode(part), loc
        elif ctype.startswith("image/"):
            data = part.get_payload(decode=True)
            if not data:
                continue
            uri = "data:%s;base64,%s" % (ctype, base64.b64encode(data).decode("ascii"))
            if loc:
                images[loc] = uri
            cid = (part.get("Content-ID") or "").strip().strip("<>")
            if cid:
                images["cid:" + cid] = uri
    if page is None:
        raise ConvertError("MHTML の中に HTML 本体が見つかりませんでした。")

    soup = BeautifulSoup(page, "lxml")
    missing = 0
    for img in soup.find_all("img"):
        src = _norm(img.get("src"))
        if not src or src.startswith("data:"):
            continue
        uri = images.get(src) or images.get(_norm(urljoin(base, src)))
        if uri:
            img["src"] = uri
        elif not re.match(r"^(https?:)?//", src):
            missing += 1
    if missing:
        result.warnings.append("MHTML の中に実体が見つからない画像が %d 点ありました（画像として書き出せていません）。" % missing)
    md = html_to_markdown(str(soup), sink, result, main_only=bool(options.get("main_only")))
    if base:   # 出どころは注意ではないので、警告にはせず冒頭のコメントに残す
        md = "<!-- 元のページ: %s -->\n\n%s" % (base.replace("--", "- -"), md)
    result.markdown = md

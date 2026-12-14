"""メール（.eml）の変換。

出力の形:
    # 件名
    - **差出人**: …  - **宛先**: …  - **Cc**: …  - **日時**: …
    - **添付ファイル（N 件）**: 取り出した原本へのリンク
    ---
    本文

- 本文は、テキスト版があればそれを使い、空のときだけ HTML 版を変換する。
- 添付ファイルは Markdown にしない。原本を「<名前>_attachments\\」へ取り出し、リンクだけ貼る
  （スキャン PDF など、変換で中身が落ちるものを失わないため）。取り出しは選択式（options["attachments"]）。
  実行できる形式（.exe .js .lnk など）は、取り出さない。
- 外部の画像は取りに行かず、書かない（開封の追跡に使われるため）。本文に埋め込まれた画像は書き出す。
"""
import base64
import mimetypes
import re
from email import message_from_binary_file, policy

from bs4 import BeautifulSoup

from conv_html import html_to_markdown
from conv_text import decode_text, normalize_bullets
from converter import ConvertError

# 取り出すと危険な形式（開くと実行される・実行を仕込める）。リンクを貼らず、名前だけ書く
_DANGEROUS = {
    ".exe", ".com", ".scr", ".pif", ".bat", ".cmd", ".msi", ".msp", ".dll", ".cpl", ".jar",
    ".js", ".jse", ".vbs", ".vbe", ".wsf", ".wsh", ".ps1", ".psm1", ".lnk", ".hta", ".reg",
    ".inf", ".gadget", ".application", ".appref-ms", ".chm", ".iso", ".img", ".vhd",
}
_RESERVED = {"CON", "PRN", "AUX", "NUL"} | {"COM%d" % i for i in range(1, 10)} | {"LPT%d" % i for i in range(1, 10)}

# メールの文字コードの呼び名 → Python の符号化（機種依存文字を含む実際の運用に合わせる）
_CHARSETS = {
    "shift_jis": ["cp932"], "shift-jis": ["cp932"], "sjis": ["cp932"], "x-sjis": ["cp932"], "ms932": ["cp932"],
    "windows-31j": ["cp932"], "iso-2022-jp": ["iso2022_jp_ext", "iso2022_jp"], "iso-2022-jp-2": ["iso2022_jp_2"],
    "euc-jp": ["euc_jp", "euc_jisx0213"], "x-euc-jp": ["euc_jp"], "ujis": ["euc_jp"],
}


def _decode_bytes(data, charset, result, what):
    cs = (charset or "").strip().lower()
    for enc in _CHARSETS.get(cs) or ([cs] if cs and cs not in ("us-ascii", "ascii", "unknown-8bit") else []):
        try:
            return data.decode(enc)
        except (LookupError, UnicodeDecodeError):
            continue
    if data.isascii():
        return data.decode("ascii")
    text, enc = decode_text(data)
    result.warnings.append("%sの文字コード（%s）で読めなかったため、%s で読みました。文字化けがないか確認してください。"
                           % (what, charset or "指定なし", enc.replace("（推定）", "と推定")))
    return text


def _text_of(part, result, what):
    data = part.get_payload(decode=True) or b""
    return _decode_bytes(data, part.get_content_charset(), result, what)


def _hdr(msg, name):
    try:
        v = msg[name]
        return " ".join(str(v).split()) if v is not None else ""
    except Exception:
        try:
            return " ".join(str(msg.get(name, "") or "").split())   # 壊れた見出しは、生の文字で
        except Exception:
            return ""


def _addresses(msg, name):
    """「名前 (アドレス)」のコンマ区切り。読めなければ、見出しの文字をそのまま。"""
    try:
        v = msg[name]
        if v is None:
            return ""
        out = []
        for a in v.addresses:
            addr = a.addr_spec
            if a.display_name and addr:
                out.append("%s (%s)" % (a.display_name, addr))
            else:
                out.append(a.display_name or addr or "")
        got = ", ".join(x for x in out if x)
        return got or _hdr(msg, name)
    except Exception:
        return _hdr(msg, name)


def _date(msg):
    try:
        v = msg["Date"]
        if v is None:
            return ""
        dt = v.datetime
        return dt.replace(microsecond=0).isoformat(sep=" ")
    except Exception:
        return _hdr(msg, "Date")


def _safe_name(name, fallback):
    name = re.sub(r'[\x00-\x1f<>:"/\\|?*]', "_", (name or "").strip()).strip(" .")
    if not name:
        name = fallback
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    if stem.upper() in _RESERVED:
        stem = "_" + stem
    if len(stem) > 100:
        stem = stem[:100]
    return stem + ("." + ext if ext else "")


def _size(n):
    if n < 1024:
        return "%d B" % n
    if n < 1024 * 1024:
        return "%.0f KB" % (n / 1024)
    return "%.1f MB" % (n / 1024 / 1024)


def _link(path):
    """Markdown のリンク先。空白・かっこがあるときは <> で囲む。"""
    return "<%s>" % path if re.search(r"[\s()]", path) else path


def _leaves(part, parent=""):
    """メールの部品を、末端（本文・添付）まで順に出す。転送で添付されたメール（message/rfc822）は 1 つの部品として扱う。"""
    ct = part.get_content_type()
    if ct != "message/rfc822" and part.is_multipart():
        for p in part.iter_parts():
            yield from _leaves(p, ct)
    else:
        yield part, parent


def _keep_line_breaks(text):
    """テキストのメールは、改行に意味がある（署名・宛名・箇条書き）。Markdown は単なる改行を 1 行につなげるので、
    次の行が続く行の末尾に、行内改行の印（空白 2 つ）を付ける。コードブロックの中は触らない。"""
    out, fence = [], None
    lines = text.split("\n")
    for i, line in enumerate(lines):
        m = re.match(r"^\s*(```|~~~)", line)
        if m:
            fence = None if fence == m.group(1) else (fence or m.group(1))
        nxt = lines[i + 1] if i + 1 < len(lines) else ""
        if fence is None and not m and line.strip() and nxt.strip() and not line.endswith("  "):
            line = line.rstrip(" ") + "  "
        out.append(line)
    return "\n".join(out)


def _is_textual_body(part):
    if part.get_content_type() not in ("text/plain", "text/html"):
        return False
    return part.get_content_disposition() != "attachment" and not part.get_filename()


def convert(path, kind, sink, result, **options):
    with open(path, "rb") as f:
        msg = message_from_binary_file(f, policy=policy.default)
    if not (_hdr(msg, "From") or _hdr(msg, "Subject") or _hdr(msg, "Date") or _hdr(msg, "To")):
        raise ConvertError("メール（.eml）として読めませんでした（From・Subject などの見出しがありません）。")
    if msg.get_content_type() in ("application/pkcs7-mime", "application/x-pkcs7-mime"):
        raise ConvertError("暗号化（S/MIME）されたメールなので、本文を読めません。復号してから開いてください。")

    leaves = list(_leaves(msg))

    # ---- 本文を選ぶ（テキスト版を優先。空のときだけ HTML 版）----
    plain = html = None
    for part, _ in leaves:
        if _is_textual_body(part):
            if part.get_content_type() == "text/plain" and plain is None:
                plain = part
            elif part.get_content_type() == "text/html" and html is None:
                html = part
    ptext = ""
    if plain is not None:
        ptext = _text_of(plain, result, "本文").replace("\r\n", "\n").replace("\r", "\n")
    use_html = html is not None and not ptext.strip()
    used = set()
    if plain is not None and not use_html:
        used.add(id(plain))
    if use_html:
        used.add(id(html))
        if plain is not None:
            used.add(id(plain))            # 空のテキスト版は、添付として扱わない

    # ---- 本文中の画像（cid で指される）----
    cid_data = {}
    for part, _ in leaves:
        cid = (part.get("Content-ID") or "").strip().strip("<>")
        if cid and part.get_content_maintype() == "image":
            data = part.get_payload(decode=True)
            if data:
                cid_data[cid] = (part, "data:%s;base64,%s" % (part.get_content_type(), base64.b64encode(data).decode("ascii")))
    embedded = set()

    # ---- 本文を Markdown に ----
    if use_html:
        htext = _text_of(html, result, "本文（HTML）")
        soup = BeautifulSoup(htext, "lxml")
        remote = 0
        for img in soup.find_all("img"):
            src = (img.get("src") or "").strip()
            if src.lower().startswith("cid:") and src[4:].strip("<>") in cid_data:
                part, uri = cid_data[src[4:].strip("<>")]
                img["src"] = uri
                embedded.add(id(part))
            elif re.match(r"^(https?:)?//", src, re.I):
                remote += 1
                img.decompose()
        if remote:
            result.warnings.append("外部の画像 %d 点は、取りに行かず、書きませんでした（メールの開封を知らせる仕掛けに使われることがあるため）。" % remote)
        body = html_to_markdown(str(soup), sink, result, base_note=False)
        result.warnings.append("テキスト版の本文が空だったため、HTML 版を変換しました。")
    else:
        body = ptext
        if options.get("bullets"):
            body, n = normalize_bullets(body)
            if n:
                result.warnings.append("箇条書きの記号 %d 行を「-」にそろえました（* + ・ • ● を置き換え）。" % n)
        body = _keep_line_breaks(body)
        if html is not None and plain is not None:
            low = _text_of(html, result, "本文（HTML）").lower()
            if "<table" in low or "<img" in low:
                result.warnings.append("テキスト版の本文を使いました。HTML 版にある表・画像は反映していません（必要なら、HTML 版を保存して変換してください）。")
    body = body.strip("\n")
    if not body.strip():
        result.warnings.append("本文がありません（添付ファイルだけのメールです）。" if any(not _is_textual_body(p) for p, _ in leaves)
                               else "本文がありません。")

    # ---- 添付ファイル（Markdown にはせず、原本を取り出す）----
    extract = options.get("attachments", True) is not False
    items, blocked, tnef, n_extra = [], [], 0, 0
    for part, parent in leaves:
        if id(part) in used or id(part) in embedded:
            continue
        ct = part.get_content_type()
        if _is_textual_body(part) and parent == "multipart/alternative":
            continue                      # 使わなかった、もう一方の版
        if ct == "message/rfc822":
            inner = part.get_payload()
            inner = inner[0] if inner else None
            data = inner.as_bytes() if inner is not None else b""
            subj = _hdr(inner, "Subject") if inner is not None else ""
            name = (part.get_filename() or "") or ((subj or "転送されたメール") + ".eml")
        else:
            data = part.get_payload(decode=True) or b""
            try:
                name = part.get_filename() or ""
            except Exception:
                name = ""
            if not name:
                if _is_textual_body(part):
                    n_extra += 1
                    name = "本文の続き-%d%s" % (n_extra, mimetypes.guess_extension(ct) or ".txt")
                else:
                    name = "添付-%d%s" % (len(items) + 1, mimetypes.guess_extension(ct) or ".bin")
        name = _safe_name(name, "添付-%d" % (len(items) + 1))
        ext = "." + name.rpartition(".")[2].lower() if "." in name else ""
        if ct in ("application/ms-tnef", "application/vnd.ms-tnef") or name.lower() == "winmail.dat":
            tnef += 1
        if ext in _DANGEROUS:
            blocked.append(name)
            items.append((name, len(data), None, "危険な形式のため取り出していません"))
        elif not extract:
            items.append((name, len(data), None, "取り出していません"))
        else:
            items.append((name, len(data), sink.add_file(data, name), ""))
    if blocked:
        result.warnings.append("実行できる形式の添付ファイル %d 件は、取り出していません（%s）。" % (len(blocked), "、".join(blocked)))
    if items and not extract:
        result.warnings.append("添付ファイル %d 件は、設定により取り出していません。" % len(items))
    if tnef:
        result.warnings.append("winmail.dat（TNEF 形式）の添付があります。中身（本文の書式・添付）は展開していません。")

    # ---- 組み立て ----
    subject = _hdr(msg, "Subject") or "（件名なし）"
    lines = ["# %s" % subject, ""]
    for label, value in (("差出人", _addresses(msg, "From")), ("宛先", _addresses(msg, "To")), ("Cc", _addresses(msg, "Cc")),
                         ("Bcc", _addresses(msg, "Bcc")), ("日時", _date(msg))):
        if value:
            lines.append("- **%s**: %s" % (label, value))
    if items:
        lines.append("- **添付ファイル（%d 件）**:" % len(items))
        for name, size, rel, note in items:
            if rel:
                lines.append("  - [%s](%s)（%s）" % (name, _link(rel), _size(size)))
            else:
                lines.append("  - %s（%s。%s）" % (name, _size(size), note))
    lines += ["", "---", "", body]
    result.markdown = "\n".join(lines)

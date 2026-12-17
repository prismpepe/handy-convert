"""メール（.eml）の変換。

出力の形:
    # 件名
    - **差出人**: …  - **宛先**: …  - **Cc**: …  - **日時**: …
    - **添付ファイル（N 件）**: 取り出した原本へのリンクの表（Markdown にしたときは、その列と、注意の見出しも）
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
from conv_embed import DANGEROUS as _DANGEROUS, human_size as _size, safe_name as _safe_name
from converter import ConvertError, md_link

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


def _leaves(part, chain=()):
    """メールの部品を、末端（本文・添付）まで順に出す。(部品, 外側の入れ物の種類の並び)。
    転送で添付されたメール（message/rfc822）は 1 つの部品として扱う。"""
    ct = part.get_content_type()
    if ct != "message/rfc822" and part.is_multipart():
        for p in part.iter_parts():
            yield from _leaves(p, chain + (ct,))
    else:
        yield part, chain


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


def _common_tail(x, y):
    """2 つの文字列の、末尾から数えた、同じ文字の長さ。"""
    n = 0
    while n < min(len(x), len(y)) and x[-1 - n].lower() == y[-1 - n].lower():
        n += 1
    return n


class _Att:
    """添付（または本文中の画像）1 件。data が None のものは、取り出せない（note に理由）。"""

    def __init__(self, name, data, ctype="", cid="", note=""):
        self.name, self.data, self.ctype, self.cid, self.note = name or "", data, ctype or "", cid or "", note


class _Mail:
    """.eml と .msg の読み込み結果。描画（_render）は、この形だけを見る。"""

    def __init__(self):
        self.subject = self.frm = self.to = self.cc = self.bcc = self.date = ""
        self.plain = None          # テキスト版の本文（文字列）。無ければ None
        self.html = None           # HTML 版の本文（文字列）。無ければ None
        self.atts = []             # [_Att]
        self.tnef = 0


def _read_eml(path, result):
    with open(path, "rb") as f:
        msg = message_from_binary_file(f, policy=policy.default)
    if not (_hdr(msg, "From") or _hdr(msg, "Subject") or _hdr(msg, "Date") or _hdr(msg, "To")):
        raise ConvertError("メール（.eml）として読めませんでした（From・Subject などの見出しがありません）。")
    if msg.get_content_type() in ("application/pkcs7-mime", "application/x-pkcs7-mime"):
        raise ConvertError("暗号化（S/MIME）されたメールなので、本文を読めません。復号してから開いてください。")
    m = _Mail()
    m.subject, m.frm = _hdr(msg, "Subject"), _addresses(msg, "From")
    m.to, m.cc, m.bcc, m.date = _addresses(msg, "To"), _addresses(msg, "Cc"), _addresses(msg, "Bcc"), _date(msg)

    leaves = list(_leaves(msg))
    plain = html = None
    for part, parent in leaves:
        if _is_textual_body(part):
            if part.get_content_type() == "text/plain" and plain is None:
                plain = (part, parent)
            elif part.get_content_type() == "text/html" and html is None:
                html = (part, parent)
    ptext = ""
    if plain is not None:
        ptext = _text_of(plain[0], result, "本文").replace("\r\n", "\n").replace("\r", "\n")
        m.plain = ptext
    used = set()
    if plain is not None:
        used.add(id(plain[0]))                # 空のテキスト版も、添付として扱わない
    if html is not None and (not ptext.strip() or "multipart/alternative" in html[1]):
        used.add(id(html[0]))                 # もう一方の版（alternative）か、テキスト版が空のときの本文
        m.html = _text_of(html[0], result, "本文（HTML）")

    n_extra = 0
    for part, parent in leaves:
        if id(part) in used:
            continue
        ct = part.get_content_type()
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
            if not name and _is_textual_body(part):
                n_extra += 1
                name = "本文の続き-%d%s" % (n_extra, mimetypes.guess_extension(ct) or ".txt")
        cid = (part.get("Content-ID") or "").strip().strip("<>")
        m.atts.append(_Att(name, data, ct, cid if part.get_content_maintype() == "image" else ""))
    return m


def _render(m, sink, result, options):
    """_Mail を Markdown にする。本文はテキスト版を優先（空のときだけ HTML）。添付は原本を取り出してリンクする。"""
    ptext = (m.plain or "")
    has_html = bool((m.html or "").strip())
    # 書式つき（HTML）の本文を使うかどうか。既定は使う（options["mail_html"]）。テキスト版が空のときは、どちらにせよ HTML を使う
    use_html = has_html and (options.get("mail_html", True) is not False or not ptext.strip())

    cid_map = {a.cid: a for a in m.atts if a.cid and a.data}
    embedded = set()

    if use_html:
        soup = BeautifulSoup(m.html, "lxml")
        remote = guessed = unresolved = 0
        imgs = soup.find_all("img")
        keys = [(i.get("src") or "").strip()[4:].strip("<>") for i in imgs if (i.get("src") or "").strip().lower().startswith("cid:")]
        spare = [c for c in cid_map if c not in set(keys)]          # どの画像からも、そのままでは指されていない添付（識別子が付け替えられたものの候補）
        for img in imgs:
            src = (img.get("src") or "").strip()
            key = src[4:].strip("<>") if src.lower().startswith("cid:") else None
            a = cid_map.get(key) if key is not None else None
            if key is not None and a is None:
                near = [c for c in spare if _common_tail(c, key) >= 8]       # 転送で識別子の前半が付け替えられても、末尾は同じことがある
                if len(near) == 1:
                    a = cid_map[near[0]]
                    spare.remove(near[0])
                    guessed += 1
            if a is not None:
                img["src"] = "data:%s;base64,%s" % (a.ctype or "image/png", base64.b64encode(a.data).decode("ascii"))
                embedded.add(id(a))
            elif key is not None:
                unresolved += 1
                img.decompose()
            elif re.match(r"^(https?:)?//", src, re.I):
                remote += 1
                img.decompose()
        if guessed:
            result.warnings.append("本文の画像 %d 点は、画像の識別子（Content-ID）が添付と一致しませんでした（転送で付け替えられたとき）。識別子の末尾が同じ添付を、その画像として使いました。" % guessed)
        if unresolved:
            result.warnings.append("本文の画像 %d 点は、対応する添付が見つからず、書けませんでした。" % unresolved)
        if remote:
            result.warnings.append("外部の画像 %d 点は、取りに行かず、書きませんでした（メールの開封を知らせる仕掛けに使われることがあるため）。" % remote)
        body = html_to_markdown(str(soup), sink, result, base_note=False)
        if not ptext.strip():
            result.warnings.append("テキスト版の本文が空だったため、HTML 版を変換しました。")
    else:
        body = ptext
        if options.get("bullets"):
            body, n = normalize_bullets(body)
            if n:
                result.warnings.append("箇条書きの記号 %d 行を「-」にそろえました（* + ・ • ● を置き換え）。" % n)
        body = _keep_line_breaks(body)
        if has_html and m.plain is not None:
            low = m.html.lower()
            if "<table" in low or "<img" in low:
                result.warnings.append("テキスト版の本文を使いました。HTML 版にある表・画像は反映していません（必要なら、HTML 版を保存して変換してください）。")
    body = body.strip("\n")
    real_atts = [a for a in m.atts if id(a) not in embedded]
    if not body.strip():
        result.warnings.append("本文がありません（添付ファイルだけのメールです）。" if real_atts else "本文がありません。")

    # ---- 添付ファイル（Markdown にはせず、原本を取り出す）----
    extract = options.get("attachments", True) is not False
    items, blocked, tnef = [], [], m.tnef
    att_data = {}                       # 添付の番号 → バイト列（添付を Markdown にするときに使う）
    for a in real_atts:
        name = a.name
        if not name:
            name = "添付-%d%s" % (len(items) + 1, mimetypes.guess_extension(a.ctype) or ".bin")
        name = _safe_name(name, "添付-%d" % (len(items) + 1))
        ext = "." + name.rpartition(".")[2].lower() if "." in name else ""
        if a.ctype in ("application/ms-tnef", "application/vnd.ms-tnef") or name.lower() == "winmail.dat":
            tnef += 1
        size = len(a.data) if a.data is not None else 0
        att_data[len(items)] = a.data if (a.data is not None and ext not in _DANGEROUS) else None
        if a.data is None:
            items.append((name, size, None, a.note or "取り出せません"))
        elif ext in _DANGEROUS:
            blocked.append(name)
            items.append((name, size, None, "危険な形式のため取り出していません"))
        elif not extract:
            items.append((name, size, None, "取り出していません"))
        else:
            items.append((name, size, sink.add_file(a.data, name), ""))
    # ---- 添付の Markdown 化（選択式。zip の中も。conv_embed が受け持つ）----
    md_of = {}
    if options.get("mail_attach_md") and items:
        import posixpath
        import conv_embed
        folder = sink.folder[:-len("_images")] + "_attachments"
        budget = options.get("_budget") or conv_embed.Budget()
        members = []
        for k, (name, size, rel, note) in enumerate(items):
            data = att_data.get(k)
            if data is None:
                continue
            members.append((k, conv_embed.Member(posixpath.basename(rel) if rel else name, data, "", rel)))
        nest = int(options.get("_nest") or 0)
        sub = dict(options)
        sub["_budget"] = budget
        rows = conv_embed.convert_members([m for _, m in members], folder, sink, result, sub, nest, budget)
        for (k, _), row in zip(members, rows):
            md_of[k] = row
    if blocked:
        result.warnings.append("実行できる形式の添付ファイル %d 件は、取り出していません（%s）。" % (len(blocked), "、".join(blocked)))
    noext = [n for n, _, rel, note in items if rel is None and note not in ("取り出していません", "危険な形式のため取り出していません")]
    if noext:
        result.warnings.append("取り出せない添付が %d 件あります（%s）。" % (len(noext), "、".join(noext)))
    if items and not extract:
        result.warnings.append("添付ファイル %d 件は、設定により取り出していません。" % len(items))
    if tnef:
        result.warnings.append("winmail.dat（TNEF 形式）の添付があります。中身（本文の書式・添付）は展開していません。")

    # ---- 組み立て ----
    lines = ["# %s" % (m.subject or "（件名なし）"), ""]
    for label, value in (("差出人", m.frm), ("宛先", m.to), ("Cc", m.cc), ("Bcc", m.bcc), ("日時", m.date)):
        if value:
            lines.append("- **%s**: %s" % (label, value))
    if items:
        from conv_embed import _cell
        with_md = bool(md_of)                         # 添付を Markdown にしたときだけ、「Markdown」の列を付ける
        lines.append("- **添付ファイル（%d 件）**:" % len(items))
        lines += ["", "| 添付ファイル | サイズ |" + (" Markdown |" if with_md else "") + " 状態 |",
                  "| --- | --- |" + (" --- |" if with_md else "") + " --- |"]
        for k, (name, size, rel, note) in enumerate(items):
            first = "[%s](%s)" % (_cell(name), md_link(rel)) if rel else _cell(name)
            status = [] if rel else [note]
            md_cell = ""
            row = md_of.get(k)
            if row:
                if row["md"]:
                    md_cell = "[%s](%s)" % (_cell(row["md"].rpartition("/")[2]), md_link(row["md"]))
                    if row["nwarn"]:
                        status.append("注意 %d 件%s" % (row["nwarn"], "（%s）" % row["head"] if row.get("head") else ""))
                elif row["note"]:
                    status.append("Markdown にしていません: %s" % row["note"])
            lines.append("| %s | %s |%s %s |" % (first, _size(size) if size else "", (" %s |" % md_cell) if with_md else "", _cell("、".join(x for x in status if x))))
    if result.warnings and options.get("notes", True) is not False and not options.get("_nested"):
        from converter import notes_comment
        lines += ["", notes_comment(result.warnings).rstrip("\n")]      # 添付の一覧の直下に、注意の全文（コメント。表示されず、検索の対象にもしない）
    lines += ["", "---", "", body]
    result.markdown = "\n".join(lines)


def convert(path, kind, sink, result, **options):
    if path.lower().endswith(".msg"):
        import conv_msg
        mail = conv_msg.read_msg(path, result, _Mail, _Att, _decode_bytes)
    else:
        mail = _read_eml(path, result)
    _render(mail, sink, result, options)

"""Outlook のメール（.msg）の読み込み。

.msg は、Microsoft の複合ファイル（OLE）に、MAPI の項目（件名・本文・宛先・添付…）を入れた形式（MS-OXMSG）。
標準の部品では読めないので、olefile（BSD）で自分で読む。
読むもの: 件名・差出人・宛先 / Cc / Bcc・日時・本文（テキスト版・HTML 版）・添付ファイル（原本のバイト列）。
読まないもの: RTF だけの本文（テキスト版が空で HTML も無いときは、注意に出す）・埋め込みメール（名前だけ）。
描画（Markdown にする処理）は conv_mail 側にあり、ここは _Mail を作るだけ。
"""
import datetime
import re
import struct

from converter import ConvertError

# 項目の番号（PidTag）
P_SUBJECT, P_CLASS, P_BODY, P_HTML, P_RTF = 0x0037, 0x001A, 0x1000, 0x1013, 0x1009
P_SENDER_NAME, P_SENDER_ADDR_TYPE, P_SENDER_ADDR, P_SENDER_SMTP = 0x0C1A, 0x0C1E, 0x0C1F, 0x5D01
P_REP_NAME, P_REP_SMTP = 0x0042, 0x5D02
P_SUBMIT, P_DELIVERY = 0x0039, 0x0E06
P_DISPLAY_TO, P_DISPLAY_CC, P_DISPLAY_BCC = 0x0E04, 0x0E03, 0x0E02
P_CODEPAGE, P_INET_CODEPAGE = 0x3FFD, 0x3FDE
P_RECIP_TYPE = 0x0C15
P_DISPLAY_NAME, P_ADDR_TYPE, P_EMAIL, P_SMTP = 0x3001, 0x3002, 0x3003, 0x39FE
P_ATT_DATA, P_ATT_LONGNAME, P_ATT_SHORTNAME, P_ATT_EXT, P_ATT_METHOD = 0x3701, 0x3707, 0x3704, 0x3703, 0x3705
P_ATT_MIME, P_ATT_CID = 0x370E, 0x3712

ATT_BY_VALUE, ATT_EMBEDDED, ATT_OLE = 1, 5, 6

_FILETIME_EPOCH = datetime.datetime(1601, 1, 1, tzinfo=datetime.timezone.utc)


def _codepage_name(cp):
    """Windows のコードページ番号 → Python の符号化。"""
    if not cp:
        return None
    if cp == 65001:
        return "utf-8"
    if cp in (50220, 50221, 50222):
        return "iso2022_jp_ext"
    if cp == 20932:
        return "euc_jp"
    return "cp%d" % cp


class _Msg:
    def __init__(self, ole, result, decode_bytes):
        self.ole, self.result, self._decode_bytes = ole, result, decode_bytes
        self.props = self._props("", 32)
        self.cp = self._long(self.props, P_CODEPAGE)

    # ---- 低い層 ----
    def _props(self, base, header):
        path = base + "__properties_version1.0"
        out = {}
        if not self.ole.exists(path):
            return out
        data = self.ole.openstream(path).read()
        for off in range(header, len(data) - 15, 16):
            tag, _flags, val = struct.unpack_from("<II8s", data, off)
            out[tag >> 16] = (tag & 0xFFFF, val)
        return out

    @staticmethod
    def _long(props, pid):
        v = props.get(pid)
        return struct.unpack("<i", v[1][:4])[0] if v and v[0] in (0x0003, 0x000B) else None

    @staticmethod
    def _time(props, pid):
        v = props.get(pid)
        if not v or v[0] != 0x0040:
            return None
        ft = struct.unpack("<Q", v[1])[0]
        if not ft:
            return None
        try:
            return _FILETIME_EPOCH + datetime.timedelta(microseconds=ft // 10)
        except OverflowError:
            return None

    def _ansi(self, data, what):
        enc = _codepage_name(self.cp)
        if enc:
            try:
                return data.decode(enc)
            except (LookupError, UnicodeDecodeError):
                pass
        return self._decode_bytes(data, "", self.result, what)

    def _text(self, base, pid, what="項目"):
        """文字列の項目。Unicode（001F）を優先し、無ければ ANSI（001E）。"""
        for suf in ("001F", "001E"):
            path = "%s__substg1.0_%04X%s" % (base, pid, suf)
            if self.ole.exists(path):
                data = self.ole.openstream(path).read()
                if suf == "001F":
                    return data.decode("utf-16-le", errors="replace").rstrip("\x00")
                return self._ansi(data, what).rstrip("\x00")
        return None

    def _bytes(self, base, pid):
        path = "%s__substg1.0_%04X0102" % (base, pid)
        return self.ole.openstream(path).read() if self.ole.exists(path) else None

    def _html(self):
        raw = self._bytes("", P_HTML)
        if raw is None:
            return self._text("", P_HTML, "本文（HTML）")
        enc = _codepage_name(self._long(self.props, P_INET_CODEPAGE))
        if enc:
            try:
                return raw.decode(enc)
            except (LookupError, UnicodeDecodeError):
                pass
        m = re.search(rb'charset=["\']?([A-Za-z0-9_-]+)', raw[:4096], re.I)
        return self._decode_bytes(raw, m.group(1).decode("ascii") if m else "", self.result, "本文（HTML）")

    # ---- 宛先 ----
    def _recipients(self):
        out = {1: [], 2: [], 3: []}
        for entry in self.ole.listdir(streams=False, storages=True):
            if len(entry) != 1 or not entry[0].startswith("__recip_version1.0_#"):
                continue
            base = entry[0] + "/"
            props = self._props(base, 8)
            kind = self._long(props, P_RECIP_TYPE) or 1
            name = self._text(base, P_DISPLAY_NAME, "宛先") or ""
            addr = self._text(base, P_SMTP, "宛先")
            if not addr and (self._text(base, P_ADDR_TYPE) or "").upper() == "SMTP":
                addr = self._text(base, P_EMAIL, "宛先")
            out.setdefault(kind, []).append(_person(name, addr))
        return out

    # ---- 添付 ----
    def _attachments(self, Att):
        atts = []
        for entry in sorted(e for e in self.ole.listdir(streams=False, storages=True)
                            if len(e) == 1 and e[0].startswith("__attach_version1.0_#")):
            base = entry[0] + "/"
            props = self._props(base, 8)
            name = (self._text(base, P_ATT_LONGNAME) or self._text(base, P_ATT_SHORTNAME)
                    or self._text(base, P_DISPLAY_NAME) or "")
            ext = self._text(base, P_ATT_EXT) or ""
            if name and ext and "." not in name:
                name += ext
            ctype = self._text(base, P_ATT_MIME) or ""
            cid = (self._text(base, P_ATT_CID) or "").strip("<>")
            method = self._long(props, P_ATT_METHOD)
            if method == ATT_BY_VALUE or (method is None and self.ole.exists("%s__substg1.0_%04X0102" % (base, P_ATT_DATA))):
                data = self._bytes(base, P_ATT_DATA)
                if data is None:
                    atts.append(Att(name, None, ctype, cid, "中身を読めませんでした"))
                else:
                    atts.append(Att(name, data, ctype, cid))
            elif method == ATT_EMBEDDED:
                atts.append(Att(name or "埋め込みメール", None, ctype, "", "メールの中のメール（埋め込み）は、取り出せません"))
            elif method == ATT_OLE:
                atts.append(Att(name or "埋め込みオブジェクト", None, ctype, "", "埋め込みオブジェクト（OLE）は、取り出せません"))
            else:
                atts.append(Att(name or "添付", None, ctype, "", "ファイルの実体がありません（リンクの添付など）"))
        return atts


def _person(name, addr):
    name = (name or "").strip()
    addr = (addr or "").strip()
    if name.strip("'\" ").lower() == addr.lower():       # 名前が「'アドレス'」のとき（Outlook の宛先に多い）は、アドレスだけ
        name = ""
    if name and addr:
        return "%s (%s)" % (name, addr)
    return addr or name


# Outlook が RTF を圧縮するときの辞書の初期値（MS-OXRTFCP）
_LZFU_INIT = (b"{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript "
              b"\\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par "
              b"\\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx")


def decompress_rtf(data):
    """圧縮 RTF（LZFu）を展開する。展開後の大きさがヘッダーと合わなければ None。"""
    if len(data) < 16:
        return None
    comp, raw, magic = struct.unpack_from("<III", data, 0)
    body = data[16:]
    if magic == 0x414C454D:                                   # 'MELA'：圧縮なし
        return body[:raw]
    if magic != 0x75465A4C:                                   # 'LZFu'
        return None
    d = bytearray(_LZFU_INIT) + bytearray(4096 - len(_LZFU_INIT))
    wpos, out, i = len(_LZFU_INIT), bytearray(), 0
    try:
        while i < len(body) and len(out) < raw:
            ctrl = body[i]; i += 1
            for bit in range(8):
                if ctrl & (1 << bit):
                    ref = (body[i] << 8) | body[i + 1]; i += 2
                    off, ln = ref >> 4, (ref & 0xF) + 2
                    if off == wpos:
                        return bytes(out) if len(out) == raw else None
                    for _ in range(ln):
                        c = d[off]; off = (off + 1) & 4095
                        out.append(c); d[wpos] = c; wpos = (wpos + 1) & 4095
                else:
                    if i >= len(body):
                        break
                    c = body[i]; i += 1
                    out.append(c); d[wpos] = c; wpos = (wpos + 1) & 4095
    except IndexError:
        return None
    return bytes(out) if len(out) == raw else None


def read_msg(path, result, Mail, Att, decode_bytes):
    import olefile
    try:
        if not olefile.isOleFile(path):
            raise ConvertError("Outlook のメール（.msg）として読めませんでした（複合ファイルの形式ではありません）。")
        ole = olefile.OleFileIO(path)
    except ConvertError:
        raise
    except Exception as e:
        raise ConvertError("Outlook のメール（.msg）として読めませんでした（%s: %s）。" % (type(e).__name__, e))
    try:
        if not ole.exists("__properties_version1.0"):
            raise ConvertError("Outlook のメール（.msg）として読めませんでした（メッセージの項目がありません）。")
        msg = _Msg(ole, result, decode_bytes)
        m = Mail()
        m.subject = " ".join(re.sub(r"[\x00-\x1f]", "", msg._text("", P_SUBJECT, "件名") or "").split())

        sender = msg._text("", P_SENDER_NAME, "差出人")
        addr = msg._text("", P_SENDER_SMTP, "差出人")
        if not addr and (msg._text("", P_SENDER_ADDR_TYPE) or "").upper() == "SMTP":
            addr = msg._text("", P_SENDER_ADDR, "差出人")
        if not sender and not addr:                      # 代理送信などで、送信者の項目が空のとき
            sender, addr = msg._text("", P_REP_NAME, "差出人"), msg._text("", P_REP_SMTP, "差出人")
        m.frm = _person(sender, addr)

        rec = msg._recipients()
        join = lambda kind, pid: ", ".join(x for x in rec.get(kind, []) if x) or (msg._text("", pid, "宛先") or "").strip()
        m.to, m.cc, m.bcc = join(1, P_DISPLAY_TO), join(2, P_DISPLAY_CC), join(3, P_DISPLAY_BCC)

        when = msg._time(msg.props, P_SUBMIT) or msg._time(msg.props, P_DELIVERY)
        if when:
            m.date = when.astimezone().replace(microsecond=0).isoformat(sep=" ")

        body = msg._text("", P_BODY, "本文")
        m.plain = body.replace("\r\n", "\n").replace("\r", "\n") if body is not None else None
        m.html = msg._html()
        rtf = msg._bytes("", P_RTF)
        if (not (m.plain or "").strip() and not (m.html or "").strip()) and rtf:
            result.warnings.append("本文は RTF 形式だけで、テキスト版・HTML 版がありません。このアプリは RTF の本文を読めないため、本文は空です。")
        elif m.html is None and rtf and (m.plain or "").strip():
            raw = decompress_rtf(rtf)                    # Outlook の書式つき本文（HTML を RTF に包んだもの）に、表・画像があるかを調べる
            low = (raw or b"").lower()
            if b"<table" in low or b"<img" in low:
                result.warnings.append("テキスト版の本文を使いました。Outlook の書式つき本文（RTF）にある表・画像は反映していません。")
        m.atts = msg._attachments(Att)

        cls = msg._text("", P_CLASS) or ""
        if cls and not cls.upper().startswith("IPM.NOTE"):
            result.warnings.append("メッセージの種類が「%s」です（通常のメールではありません）。件名・本文・添付だけを変換しました。" % cls)
        elif "SMIME" in cls.upper():
            result.warnings.append("S/MIME で署名・暗号化されたメールです。本文や添付が読めていない可能性があります。")
        return m
    finally:
        ole.close()

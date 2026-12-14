"""試験用に、Outlook の .msg（複合ファイル + MAPI の項目）を組み立てる。実物の .msg は私的なので、リポジトリに入れられない。

複合ファイルは v3（512 バイトのセクター）。4096 バイト未満のストリームは、ミニストリームに入れる。
ディレクトリの木は、右の枝だけでつないだ鎖にする（読む側は色を見ない）。
"""
import struct

SECT, MINI, CUTOFF = 512, 64, 4096
FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD


def _pad(b, n):
    return b + b"\x00" * (-len(b) % n)


class _Node:
    def __init__(self, name, kind, data=b""):
        self.name, self.kind, self.data = name, kind, data      # kind: 1 = 格納庫, 2 = ストリーム, 5 = ルート
        self.kids, self.start, self.size = [], END, 0


def build_cfb(tree):
    """tree: {"名前": bytes（ストリーム） | dict（格納庫）}。複合ファイルのバイト列を返す。"""
    root = _Node("Root Entry", 5)
    nodes = [root]

    def add(parent, items):
        for name, v in items.items():
            n = _Node(name, 1 if isinstance(v, dict) else 2, b"" if isinstance(v, dict) else v)
            nodes.append(n); parent.kids.append(n)
            if isinstance(v, dict):
                add(n, v)
    add(root, tree)

    mini_data, mini_fat, big = bytearray(), [], []
    for n in nodes:
        if n.kind != 2:
            continue
        n.size = len(n.data)
        if n.size == 0:
            continue
        if n.size < CUTOFF:
            n.start = len(mini_fat)
            cnt = -(-n.size // MINI)
            mini_fat += [n.start + i + 1 for i in range(cnt - 1)] + [END]
            mini_data += _pad(n.data, MINI)
        else:
            big.append(n)
    root.size = len(mini_data)

    # 通常のセクターの配置: ディレクトリ → ミニ FAT → ミニストリーム → 大きいストリーム → FAT
    n_dir = -(-len(nodes) // 4)
    mf_bytes = _pad(b"".join(struct.pack("<I", x) for x in mini_fat), SECT)
    n_mf = len(mf_bytes) // SECT
    ms_bytes = _pad(bytes(mini_data), SECT)
    n_ms = len(ms_bytes) // SECT
    big_counts = [-(-n.size // SECT) for n in big]
    body = n_dir + n_mf + n_ms + sum(big_counts)
    n_fat = 1
    while n_fat * 128 < body + n_fat:
        n_fat += 1
    fat = [FREE] * (n_fat * 128)

    def chain(first, count):
        for i in range(count):
            fat[first + i] = first + i + 1 if i < count - 1 else END
    pos = 0
    dir_start = pos; chain(pos, n_dir); pos += n_dir
    mf_start = pos if n_mf else END
    if n_mf:
        chain(pos, n_mf); pos += n_mf
    if n_ms:
        root.start = pos; chain(pos, n_ms); pos += n_ms
    big_bytes = b""
    for n, c in zip(big, big_counts):
        n.start = pos; chain(pos, c); pos += c
        big_bytes += _pad(n.data, SECT)
    fat_start = pos
    for i in range(n_fat):
        fat[fat_start + i] = FATSECT

    def link(n):                                   # 兄弟は右の枝の鎖、子は先頭の 1 つ
        for a, b in zip(n.kids, n.kids[1:]):
            a.right = nodes.index(b)
        for k in n.kids:
            link(k)
    for n in nodes:
        n.right = 0xFFFFFFFF
    link(root)

    def entry(name, kind, left, right, child, start, size):
        nm = name.encode("utf-16-le") + b"\x00\x00" if name else b""
        return (nm.ljust(64, b"\x00")[:64] + struct.pack("<HBB", len(nm), kind, 1) + struct.pack("<III", left, right, child)
                + b"\x00" * 16 + struct.pack("<I", 0) + b"\x00" * 16 + struct.pack("<IQ", start, size))
    raw = bytearray()
    for n in nodes:
        child = nodes.index(n.kids[0]) if n.kids else FREE
        raw += entry(n.name, n.kind, FREE, n.right, child, n.start if n.size else END, n.size)
    for _ in range(n_dir * 4 - len(nodes)):             # 余りの項目は、空き
        raw += entry("", 0, FREE, FREE, FREE, 0, 0)

    hdr = bytearray(512)
    hdr[0:8] = bytes.fromhex("D0CF11E0A1B11AE1")
    struct.pack_into("<HHHHH6x", hdr, 24, 0x3E, 3, 0xFFFE, 9, 6)
    struct.pack_into("<IIIIIIIII", hdr, 40, 0, n_fat, dir_start, 0, CUTOFF, mf_start, n_mf, END, 0)
    for i in range(109):
        struct.pack_into("<I", hdr, 76 + 4 * i, fat_start + i if i < n_fat else FREE)
    fat_bytes = b"".join(struct.pack("<I", x) for x in fat)
    return bytes(hdr) + bytes(raw) + mf_bytes + ms_bytes + big_bytes + fat_bytes


# ---- MAPI の項目 ----
def u(pid, text):
    return ("__substg1.0_%04X001F" % pid, text.encode("utf-16-le") + b"\x00\x00")


def a(pid, data):
    return ("__substg1.0_%04X001E" % pid, data + b"\x00")


def b(pid, data):
    return ("__substg1.0_%04X0102" % pid, data)


def props(header, **long_or_time):
    """項目の一覧（__properties_version1.0）。long_or_time: {pid: int} は整数、{pid: ('t', FILETIME)} は日時。"""
    out = b"\x00" * header
    for pid, v in long_or_time.items():
        pid = int(pid[1:], 16)
        if isinstance(v, tuple):
            out += struct.pack("<IIQ", (pid << 16) | 0x0040, 6, v[1])
        else:
            out += struct.pack("<IIi4x", (pid << 16) | 0x0003, 6, v)
    return out


def make_msg(subject="件名", sender=("山田 太郎", "yamada@example.com"), to=(("鈴木 花子", "suzuki@example.com"),),
             cc=(), body="本文です。", html=None, attachments=(), codepage=None, filetime=None, msg_class="IPM.Note", ansi=False, rtf=None):
    t = {}
    items = []
    enc = (lambda s: s.encode("cp932")) if ansi else None
    S = (lambda pid, s: a(pid, enc(s))) if ansi else u
    items += [S(0x0037, subject), S(0x001A, msg_class), S(0x0C1A, sender[0]), S(0x0C1E, "SMTP"), S(0x0C1F, sender[1])]
    if body is not None:
        items.append(S(0x1000, body))
    if html is not None:
        items.append(b(0x1013, html.encode("utf-8")))
    if rtf is not None:                                # 圧縮なしの RTF（MELA）として入れる
        items.append(b(0x1009, struct.pack("<III", len(rtf) + 12, len(rtf), 0x414C454D) + b"\x00" * 4 + rtf))
    top = {}
    if codepage:
        top["p3FFD"] = codepage
    if html is not None:
        top["p3FDE"] = 65001
    if filetime:
        top["p0039"] = ("t", filetime)
    t["__properties_version1.0"] = props(32, **top)
    for k, v in items:
        t[k] = v
    i = 0
    for kind, people in ((1, to), (2, cc)):
        for name, addr in people:
            t["__recip_version1.0_#%08X" % i] = {"__properties_version1.0": props(8, p0C15=kind),
                                                  **dict([S(0x3001, "'%s'" % addr if not name else name), S(0x3002, "SMTP"), S(0x3003, addr)])}
            i += 1
    for j, att in enumerate(attachments):
        d = {"__properties_version1.0": props(8, p3705=att.get("method", 1))}
        d.update(dict([S(0x3707, att["name"]), S(0x370E, att.get("ctype", "application/octet-stream"))]))
        if att.get("cid"):
            d.update(dict([S(0x3712, att["cid"])]))
        if att.get("data") is not None:
            d.update(dict([b(0x3701, att["data"])]))
        t["__attach_version1.0_#%08X" % j] = d
    return build_cfb(t)

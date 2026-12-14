"""テキスト・CSV/TSV・JSON・Jupyter（.ipynb）の変換。"""
import csv
import io
import json
import os
import re
import base64


def decode_text(data):
    """バイト列を文字へ。BOM → UTF-8 → CP932 → 推定 の順。成功した方式を一緒に返す。"""
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8"), "UTF-8"
    for enc in ("utf-8", "cp932"):
        try:
            return data.decode(enc), enc
        except UnicodeDecodeError:
            pass
    import chardet
    guess = chardet.detect(data[:200000])
    enc = guess.get("encoding") or "latin-1"
    return data.decode(enc, errors="replace"), "%s（推定）" % enc


def md_cell(v):
    """表の 1 マス。縦棒と改行は、Markdown の表を壊すので置き換える。"""
    s = "" if v is None else str(v)
    return s.replace("\\", "\\\\").replace("|", "\\|").replace("\r\n", "<br>").replace("\n", "<br>").replace("\r", "<br>")


def md_table(rows):
    """二次元の配列を Markdown の表へ。1 行目を見出しとして扱う（Markdown の表は見出しが要る）。"""
    rows = [list(r) for r in rows]
    if not rows:
        return ""
    width = max(len(r) for r in rows)
    rows = [r + [""] * (width - len(r)) for r in rows]
    out = ["| " + " | ".join(md_cell(c) for c in rows[0]) + " |",
           "| " + " | ".join("---" for _ in range(width)) + " |"]
    for r in rows[1:]:
        out.append("| " + " | ".join(md_cell(c) for c in r) + " |")
    return "\n".join(out)


def fence(text, lang=""):
    """本文に ``` が含まれていても壊れない囲み。"""
    n = 3
    while "`" * n in text:
        n += 1
    f = "`" * n
    return "%s%s\n%s\n%s" % (f, lang, text.rstrip("\n"), f)


_BULLET_SYM = re.compile(r"^(\s*)[・•●]\s*(?=\S)")
_BULLET_STAR = re.compile(r"^(\s*)[*+]\s+(?=\S)")
_HRULE = re.compile(r"^\s*([*+])(\s*\1){2,}\s*$")     # * * * は水平線であって箇条書きではない
_FENCE = re.compile(r"^\s*(```|~~~)")


def normalize_bullets(text):
    """箇条書きの記号（* + ・ • ●）を「- 」にそろえる。(結果, 置き換えた行数)。
    コードブロックの中は触らない。字下げ（入れ子）はそのまま。"""
    out, n, fence = [], 0, None
    for line in text.split("\n"):
        m = _FENCE.match(line)
        if m:
            fence = None if fence == m.group(1) else (fence or m.group(1))
        elif fence is None and not _HRULE.match(line):
            new = _BULLET_SYM.sub(r"\1- ", line, count=1)
            if new == line:
                new = _BULLET_STAR.sub(r"\1- ", line, count=1)
            if new != line:
                n += 1
                line = new
        out.append(line)
    return "\n".join(out), n


def convert(path, kind, sink, result, **options):
    with open(path, "rb") as f:
        data = f.read()
    text, enc = decode_text(data)
    if "（推定）" in enc:
        result.warnings.append("文字コードを %s と推定しました。文字化けがないか確認してください。" % enc)
    if kind == "text":
        if options.get("bullets") and os.path.splitext(path)[1].lower() != ".log":
            text, n = normalize_bullets(text)
            if n:
                result.warnings.append("箇条書きの記号 %d 行を「-」にそろえました（* + ・ • ● を置き換え。コードブロックの中は触っていません）。" % n)
        result.markdown = text
    elif kind == "table":
        result.markdown = _table(path, text, result)
    elif kind == "json":
        result.markdown = _json(text)
    elif kind == "ipynb":
        result.markdown = _ipynb(text, sink, result)


def _table(path, text, result):
    delim = "\t" if path.lower().endswith(".tsv") else None
    if delim is None:
        try:
            delim = csv.Sniffer().sniff(text[:4096], delimiters=",;\t").delimiter
        except csv.Error:
            delim = ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    while rows and not any(c.strip() for c in rows[-1]):
        rows.pop()
    if not rows:
        result.warnings.append("表に行がありません。")
        return ""
    result.warnings.append("1 行目を表の見出しとして扱いました。") if len(rows) > 1 else None
    return md_table(rows)


def _json(text):
    try:
        obj = json.loads(text)
    except json.JSONDecodeError as e:
        from converter import ConvertError
        raise ConvertError("JSON として読めません（%d 行 %d 文字目: %s）" % (e.lineno, e.colno, e.msg))
    return fence(json.dumps(obj, ensure_ascii=False, indent=2), "json")


def _src(v):
    return "".join(v) if isinstance(v, list) else (v or "")


def _ipynb(text, sink, result):
    nb = json.loads(text)
    lang = (nb.get("metadata", {}).get("language_info", {}) or {}).get("name", "python")
    parts = []
    for cell in nb.get("cells", []):
        kind = cell.get("cell_type")
        src = _src(cell.get("source"))
        if kind == "markdown":
            parts.append(src)
        elif kind == "code":
            if src.strip():
                parts.append(fence(src, lang))
            for out in cell.get("outputs", []):
                parts.append(_ipynb_output(out, sink, result))
        elif kind == "raw" and src.strip():
            parts.append(fence(src))
    return "\n\n".join(p for p in parts if p and p.strip())


def _ipynb_output(out, sink, result):
    t = out.get("output_type")
    if t == "stream":
        return fence(_src(out.get("text")), "text")
    if t == "error":
        return fence("\n".join(out.get("traceback", [])) or out.get("ename", ""), "text")
    data = out.get("data", {})
    for mime, ext in (("image/png", "png"), ("image/jpeg", "jpg")):
        if mime in data:
            name = sink.add(base64.b64decode(_src(data[mime])), ext)
            return "![出力画像](%s)" % name
    if "text/plain" in data:
        return fence(_src(data["text/plain"]), "text")
    result.warnings.append("対応していない種類の出力を省きました（%s）。" % ", ".join(data) if data else "空の出力を省きました。")
    return ""

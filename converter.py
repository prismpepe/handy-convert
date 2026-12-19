"""文書を Markdown に変換する中核（画面に依存しない）。

    from converter import convert
    result = convert("報告書.docx")
    result.markdown   # 変換結果
    result.images     # {"報告書_images/image-001.png": バイト列}
    result.warnings   # 落とした・推測した・崩れうる箇所の知らせ

方針（Handy 共通）:
- 変換で落としたもの・推測したものを、黙って通さない。必ず warnings に書く。
- 文字を作らない。原文にある文字だけを並べる。
- 中身が空の結果を、成功扱いにしない（文字の無い PDF は NeedsOcr で止める）。
"""
import os
import re
from dataclasses import dataclass, field


class ConvertError(Exception):
    """変換できなかった。メッセージは、そのまま利用者に見せてよい文面にする。"""


class NeedsOcr(ConvertError):
    """文字の層が無い PDF（画像だけ）。文字を埋め込んでから開き直してもらう。"""


class Unsupported(ConvertError):
    """対応していない形式。"""


@dataclass
class Result:
    markdown: str = ""
    images: dict = field(default_factory=dict)      # 書き出す相対パス → バイト列
    warnings: list = field(default_factory=list)


def md_link(path):
    """Markdown のリンク先（画像・添付）の書き方。空白・かっこを含むときは <> で囲む（そのままだと、リンクとして読まれない）。
    # ? % は、ファイルの名前の一部として読まれるよう、% で書く。"""
    p = path.replace("%", "%25").replace("#", "%23").replace("?", "%3F")
    return "<%s>" % p if re.search(r"[\s()<>]", p) else p


class ImageSink:
    """文書の中の画像を集め、Markdown から指す相対パスを割り当てる。"""

    def __init__(self, stem):
        self.folder = "%s_images" % stem
        self.images = {}

    def add(self, data, ext):
        ext = (ext or "png").lower().lstrip(".")
        if ext == "jpeg":
            ext = "jpg"
        if ext.startswith("svg"):
            ext = "svg"
        name = "%s/image-%03d.%s" % (self.folder, len(self.images) + 1, ext)
        self.images[name] = data
        return md_link(name)

    def add_file(self, data, filename):
        """メールの添付など、原本のまま取り出すファイル。画像とは別のフォルダー（…_attachments）へ。同名は (2) を付ける。"""
        folder = self.folder[:-len("_images")] + "_attachments"
        stem, dot, ext = filename.rpartition(".")
        if not dot:
            stem, ext = filename, ""
        name, n = filename, 1
        while "%s/%s" % (folder, name) in self.images:
            n += 1
            name = "%s (%d)%s" % (stem, n, "." + ext if ext else "")
        rel = "%s/%s" % (folder, name)
        self.images[rel] = data
        return rel         # 呼び出し側が md_link で書く


# 拡張子 → 変換の関数名（読み込みは遅らせる。使わない形式の部品を読まないため）
_KINDS = {
    ".html": "html", ".htm": "html", ".xhtml": "html",
    ".mhtml": "mhtml", ".mht": "mhtml",
    ".eml": "mail", ".msg": "mail",
    ".zip": "archive",
    ".docx": "docx",
    ".xlsx": "xlsx", ".xlsm": "xlsx",
    ".pptx": "pptx",
    ".pdf": "pdf",
    ".csv": "table", ".tsv": "table",
    ".json": "json",
    ".ipynb": "ipynb",
    ".txt": "text", ".text": "text", ".log": "text",
    ".md": "text", ".markdown": "text",
}

# 旧 Office 形式。LibreOffice で新形式へ変換してから読む（conv_legacy）
_LEGACY = (".doc", ".xls", ".ppt")

_KIND_LABEL = {"html": "HTML", "mhtml": "MHTML", "mail": "メール", "docx": "Word", "xlsx": "Excel", "pptx": "PowerPoint",
               "pdf": "PDF", "legacy": "旧Office", "table": "表", "json": "JSON", "ipynb": "Jupyter", "text": "テキスト", "archive": "zip", "folder": "フォルダー"}
SUPPORTED = sorted(list(_KINDS) + list(_LEGACY))


def kind_of(path):
    ext = os.path.splitext(path)[1].lower()
    return _KINDS.get(ext) or ("legacy" if ext in _LEGACY else None)


def notes_comment(warnings):
    """注意の全文を、Markdown の末尾に付ける HTML コメントにする（画面には出ず、検索の対象にもしない）。
    あとから、変換後の Markdown だけを見て、何が欠けているかを確かめられるようにする。"""
    body = "\n".join("- " + str(w).replace("\n", " ").replace("--", "- -") for w in warnings)
    return "<!--\n変換の注意（Handy Convert。このコメントは、表示されません。検索の対象にしないでください）\n%s\n-->\n" % body


def finalize_notes(result, options, kind=None):
    """注意があれば、その全文を、先頭（最初の見出しの直後。見出しがなければ、ファイルの最初）に、コメントとして付ける
    （options["notes"] が偽なら付けない。既定は付ける）。末尾だと、長い文書で気付かれないため。
    メールと zip は、自分で、添付の一覧・目次の表の直下に入れる。zip・添付の中の文書は、親の側に書く。"""
    if kind in ("mail", "archive", "folder") or options.get("_nested"):
        return
    if result.warnings and options.get("notes", True) is not False:
        result.markdown = insert_after_title(result.markdown, notes_comment(result.warnings))


def insert_after_title(markdown, block):
    """Markdown の最初の見出し行（# …。コードブロックより前にあるもの）の直後に block を入れる。無ければ、先頭に入れる。
    改行は、元の Markdown に合わせる（CRLF の文書に、LF を混ぜない）。"""
    nl = "\r\n" if "\r\n" in markdown else "\n"
    blk = block.rstrip("\n").replace("\n", nl)
    lines = markdown.split("\n")
    for i, line in enumerate(lines):
        if re.match(r"^\s*(```|~~~)", line):
            break                                                  # コードブロックの中は、見出しとみなさない
        if re.match(r"^#{1,6}\s", line):
            rest = "\n".join(lines[i + 1:]).lstrip("\r\n")
            return "\n".join(lines[:i + 1]).rstrip("\r") .rstrip("\n") + nl * 2 + blk + nl * 2 + rest
    return blk + nl * 2 + markdown.lstrip("\r\n")


def _convert_legacy(path, stem, options):
    import shutil
    import conv_legacy
    ext = os.path.splitext(path)[1].lower()
    modern, work = conv_legacy.to_modern(path, ext)
    try:
        result = convert(modern, stem=stem, **dict(options, notes=False, source_info=False))      # 注意のコメントは、旧形式の注意を足してから付ける。出典は、最後に付ける
    finally:
        shutil.rmtree(work, ignore_errors=True)
    result.warnings.insert(0, "旧形式（%s）のため、LibreOffice で .%s に変換してから読みました。"
                           "変換で書式が変わっている可能性があります。"
                           % (ext, conv_legacy.TARGETS[ext]))
    finalize_notes(result, options)
    if options.get("source_info"):
        import origin
        o = options["_origin"]
        result.markdown = origin.build(**o) + "\n" + origin.with_link(result.markdown, o, options, result.warnings)
    return result


def convert(path, **options):
    """ファイルを Markdown に変換する。対応外・壊れたファイルは ConvertError。"""
    if os.path.isdir(path):
        path = os.path.normpath(path)
        kind = "folder"                       # フォルダーは、zip と同じように、目次つきで変換する（conv_folder）
    elif not os.path.isfile(path):
        raise ConvertError("ファイルが見つかりません: %s" % path)
    else:
        kind = kind_of(path)
    if kind is None:
        ext = os.path.splitext(path)[1] or "（拡張子なし）"
        raise Unsupported("対応していない形式です: %s\n対応: %s" % (ext, " ".join(SUPPORTED)))
    # 出力の名前（画像のフォルダー名にも使う）。同名の出力を避けて別名にするとき、呼び出し側が指定する
    _name = os.path.basename(os.path.normpath(path))
    stem = options.pop("stem", None) or (_name if (kind == "folder" or os.path.splitext(_name)[1].lower() == ".md") else os.path.splitext(_name)[0])   # convert_cli.default_stem と同じ規則
    import origin
    org = options.get("_origin") or origin.for_file(path, options, None)
    org = dict(org, type=org.get("type") or _KIND_LABEL.get(kind) or os.path.splitext(path)[1].lstrip(".").upper())
    if kind in ("mail", "archive", "folder"):        # 中身の出典に、この入れ物の名前を足す（最上位なら、これが先頭）
        options = dict(options, _chain=list(options.get("_chain") or []) + [_name])
        options.setdefault("_toppath", os.path.abspath(path))
    if kind == "legacy":
        return _convert_legacy(path, stem, dict(options, _origin=org))
    sink = ImageSink(stem)
    result = Result()
    try:
        if kind == "html":
            import conv_html as m
        elif kind == "mhtml":
            import conv_mhtml as m
        elif kind == "mail":
            import conv_mail as m
        elif kind == "docx":
            import conv_docx as m
        elif kind == "xlsx":
            import conv_xlsx as m
        elif kind == "pptx":
            import conv_pptx as m
        elif kind == "pdf":
            import conv_pdf as m
        elif kind == "folder":
            import conv_folder as m
        elif kind == "archive":
            import conv_archive as m
        else:
            import conv_text as m
        m.convert(path, kind, sink, result, **options)
    except ConvertError:
        raise
    except Exception as e:   # 壊れたファイル・暗号化など。部品の生のメッセージだけでは分からない
        raise ConvertError("%s を読み取れませんでした（%s: %s）。ファイルが壊れているか、"
                           "パスワードで保護されている可能性があります。"
                           % (os.path.basename(path), type(e).__name__, e))
    result.images.update(sink.images)
    result.markdown = result.markdown.rstrip() + "\n"
    finalize_notes(result, options, kind)
    if options.get("source_info"):
        result.markdown = origin.build(**org) + "\n" + origin.with_link(result.markdown, org, options, result.warnings)
    return result

"""出典（どの文書から作った Markdown か）を、Markdown の先頭の HTML コメントに書く。

Handy Index などが、元の文書へ戻るために読む。表示には出ない（Viewer / Editor は YAML の見出しを解釈しないため、コメントにした）。
複数行の「key: value」。値の「--」は、コメントを壊さないよう「- -」にする。
キー: source（元の名前）/ path（元のフルパス。設定で省ける）/ container（入れ物。メール・zip の名前。入れ子は › でつなぐ）/
      via（フォルダーの変換で、フォルダーの中にあった文書・目次のとき「フォルダー」。原本は、元の場所にある）/
      type（種類）/ url（貼り付けの出典の URL。取れたときだけ）/ title（貼り付けの表題）/ converted（変換の日時）/ converter
"""
import os
import re
import time

HEADER = "Handy Convert 出典"
SEP = " › "


def _val(v):
    """コメントに書く値。改行だけを空白にして、空白の連続は残す（ファイル名の「Re  件名」のように、空白が 2 つ続く名前を、つぶさない）。
    HTML のコメントには「--」が書けないので、「-&#45;」にして書く（読むときに、元に戻す）。"""
    return re.sub(r"[\r\n\t\v\f]+", " ", str(v)).strip().replace("--", "-&#45;")


def build(source, path=None, container=None, type=None, url=None, title=None, via=None):
    rows = [("source", source), ("path", path), ("container", container), ("via", via), ("type", type), ("url", url), ("title", title),
            ("converted", time.strftime("%Y-%m-%dT%H:%M:%S")), ("converter", "Handy Convert")]
    body = "\n".join("%s: %s" % (k, _val(v)) for k, v in rows if v)
    return "<!-- %s\n%s\n-->\n" % (HEADER, body)


def parse(markdown):
    """先頭の出典コメントを、辞書で返す（無ければ空）。Search の試験・Convert の確認用。"""
    head = markdown.lstrip("﻿")
    if not head.startswith("<!-- " + HEADER):
        return {}
    block = head.split("-->", 1)[0].split("\n")[1:]
    out = {}
    for line in block:
        k, sep, v = line.partition(": ")
        if sep:
            out[k.strip()] = v.strip().replace("&#45;", "-")
    return out


def link_line(org, base=None):
    """文書の先頭に足す、原本へのリンク（見える 1 行）。原本が、元の場所のファイルとして、あるときだけ。
    単独の入力と、フォルダーの中の文書が対象（zip・メールの中の文書は、原本がファイルとして無いので、足さない）。"""
    path = org.get("path")
    if not path or org.get("type") == "フォルダー" or (org.get("container") and org.get("via") != "フォルダー"):
        return None
    name = os.path.basename(path.rstrip("\\/")) or path
    absolute = False
    if base:
        try:
            p = os.path.relpath(path, base).replace("\\", "/")           # 出力先と同じドライブなら、相対パス（利用者名などの絶対パスを、本文に残さない）
        except ValueError:
            absolute = True                                                 # ドライブが違うと、相対では書けない
    else:
        absolute = True
    if absolute:
        p = path.replace("\\", "/")
    for a, b in (("%", "%25"), ("#", "%23"), ("?", "%3F"), ("<", "%3C"), (">", "%3E")):
        p = p.replace(a, b)
    name = name.replace("[", "\\[").replace("]", "\\]")
    return "原本: [%s](<%s%s>)" % (name, "file:///" if absolute else "", p), (absolute and bool(base))


def with_link(markdown, org, options, warnings=None):
    """変換結果に、原本へのリンクの行を足す（最初の見出しの直後。見出しが無ければ、先頭）。設定 source_link（既定オン）で切れる。"""
    if options.get("source_link", True) is False:
        return markdown
    r = link_line(org, options.get("out_dir"))
    if not r:
        return markdown
    line, forced = r
    if forced and isinstance(options.get("_abs_links"), list):
        options["_abs_links"].append(1)                  # フォルダーのときは、文書ごとに注意を出さず、最後に 1 つにまとめる
    elif forced and warnings is not None:
        warnings.append("原本へのリンクが、絶対パスになりました（原本と出力先のドライブが違うため、相対パスで書けません）。パスに利用者名などが入るので、公開する文書では、設定でリンクを切ってください。")
    lines = markdown.split("\n")
    for i, l in enumerate(lines):
        if l.strip():
            if l.startswith("# "):
                return "\n".join(lines[:i + 1] + ["", line] + lines[i + 1:])
            break
    return line + "\n\n" + markdown


def for_file(path, options, label):
    """単独（最上位）の入力。path は元のファイル。"""
    return {"source": os.path.basename(path),
            "path": os.path.abspath(path) if options.get("source_path", True) is not False else None,
            "type": label}


def for_member(options, member_path, label=None):
    """zip・メールの中の文書。container は、入れ物の名前（入れ子は › でつなぐ）、path は、いちばん外側のファイル。"""
    chain = options.get("_chain") or []
    top = options.get("_toppath")
    return {"source": member_path,
            "path": top if (top and options.get("source_path", True) is not False) else None,
            "container": SEP.join(chain) or None,
            "type": label}

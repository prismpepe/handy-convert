"""出典（どの文書から作った Markdown か）を、Markdown の先頭の HTML コメントに書く。

Handy Index などが、元の文書へ戻るために読む。表示には出ない（Viewer / Editor は YAML の見出しを解釈しないため、コメントにした）。
複数行の「key: value」。値の「--」は、コメントを壊さないよう「- -」にする。
キー: source（元の名前）/ path（元のフルパス。設定で省ける）/ container（入れ物。メール・zip の名前。入れ子は › でつなぐ）/
      via（フォルダーの変換で、フォルダーの中にあった文書・目次のとき「フォルダー」。原本は、元の場所にある）/
      type（種類）/ url（貼り付けの出典の URL。取れたときだけ）/ title（貼り付けの表題）/ converted（変換の日時）/ converter
"""
import os
import time

HEADER = "Handy Convert 出典"
SEP = " › "


def _val(v):
    return " ".join(str(v).split()).replace("--", "- -")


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
            out[k.strip()] = v.strip()
    return out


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

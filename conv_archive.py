"""zip を入力にしたときの変換。中のファイルを順に Markdown にし、最上位の .md は「目次」にする。

    # 資料一式.zip
    - 元のファイル: 資料一式.zip（12.0 MB、ファイル 14 件）
    - 変換: 11 件 ／ 変換できなかった 2 件 ／ 取り出さなかった 1 件
    ## 内容
    | 場所 | 種類 | 変換結果 | 状態 |

本文は連結しない（目次と本文で、検索の結果が重複しないように）。各ファイルの変換結果は <名前>_files/ に、
zip の中のフォルダー構成のまま置く。変換できなかったものは、原本を置いてリンクする。
詳しい扱い（歯止め・入れ子・実行形式の除外）は conv_embed を見る。
"""
import os

import conv_embed
from converter import ConvertError


def convert(path, kind, sink, result, **options):
    nest = int(options.get("_nest") or 0)
    budget = options.get("_budget") or conv_embed.Budget()
    if nest + 1 > conv_embed.max_depth(options):
        raise ConvertError("zip の入れ子が %d 段を超えるため、開きません。" % conv_embed.max_depth(options))
    members, warns = conv_embed.read_zip(path, budget)
    result.warnings.extend(warns)
    folder = sink.folder[:-len("_images")] + "_files"
    sub = dict(options)
    sub["_budget"] = budget
    rows = conv_embed.convert_members(members, folder, sink, result, sub, nest + 1, budget)
    name = os.path.basename(path)
    title = "%s" % name
    info = ["元のファイル: %s（%s、ファイル %d 件）" % (name, conv_embed.human_size(os.path.getsize(path)), len(members))]
    if not members:
        result.warnings.append("zip の中に、取り出せるファイルがありません。")
    elif not any(r["state"] == "ok" for r in rows):
        result.warnings.append("zip の中に、変換できたファイルがありません（目次だけを作りました）。")
    result.markdown = conv_embed.build_index(title, rows, "", info, result.warnings, options.get("notes", True) is not False)   # 注意は、表の直下に

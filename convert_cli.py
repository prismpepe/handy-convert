"""コマンドラインから変換する。

    python convert_cli.py 報告書.docx 議事.pdf [-o 出力フォルダ] [--force] [--main-only]

出力は <名前>.md と、画像があれば <名前>_images\\。元のファイルは変更しない。
同名の出力があるときは上書きしない（--force で上書き）。
"""
import argparse
import os
import sys

from converter import ConvertError, convert, SUPPORTED


def default_stem(src):
    """出力の名前（.md を付ける前）。元が .md のときだけ、名前ごと使う（メモ.md → メモ.md.md）。
    そうしないと、元と同じ場所に書くとき、元のファイルと同じ名前になるため。"""
    name = os.path.basename(os.path.normpath(src))
    if os.path.isdir(src):
        return name                          # フォルダーは、名前の「.」以降を拡張子として落とさない（v1.2 など）
    return name if os.path.splitext(name)[1].lower() == ".md" else os.path.splitext(name)[0]


def free_stem(out_dir, stem):
    """同名の出力（.md と、画像のフォルダー）が無い名前を返す。あれば「名前 (2)」「名前 (3)」…。"""
    n, name = 1, stem
    while os.path.exists(os.path.join(out_dir, name + ".md")) or os.path.exists(os.path.join(out_dir, name + "_images")) \
            or os.path.exists(os.path.join(out_dir, name + "_attachments")) or os.path.exists(os.path.join(out_dir, name + "_files")):
        n += 1
        name = "%s (%d)" % (stem, n)
    return name


def write_result(result, src, out_dir, force=False, stem=None):
    """変換結果を書き出す。書いた .md のパスを返す。既存を黙って上書きしない。
    stem を指定したときは、その名前で書く（convert にも同じ stem を渡しておくこと。画像の相対パスが合わなくなる）。"""
    stem = stem or default_stem(src)
    from conv_folder import _long                      # 出力先が深くて、260 文字を超えても、書けるように
    os.makedirs(_long(os.path.abspath(out_dir)), exist_ok=True)
    md_path = os.path.join(out_dir, stem + ".md")
    if os.path.exists(md_path) and os.path.exists(src) and os.path.samefile(md_path, src):
        raise ConvertError("元のファイルと同じ名前なので、書きません（元のファイルは上書きしません）: %s" % md_path)
    if os.path.exists(md_path) and not force:
        raise ConvertError("すでにあります: %s（上書きするには --force）" % md_path)
    for rel, data in result.images.items():
        p = _long(os.path.abspath(os.path.join(out_dir, *rel.split("/"))))
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "wb") as f:
            f.write(data)
    with open(_long(os.path.abspath(md_path)), "w", encoding="utf-8", newline="\n") as f:
        f.write(result.markdown)
    return md_path


def run_replace(job_file, report=None):
    """差し替えの反映（Handy Index が呼ぶ。画面は出さない）。job_file: [{"index_md", "old", "new"}] の JSON。結果は --report の JSON へ。"""
    import json
    import refresh
    with open(job_file, encoding="utf-8") as f:
        jobs = json.load(f)
    out = refresh.run_jobs(jobs)
    for a in out["applied"]:
        print("反映しました: %s（%s）%s" % (a["name"], "変換" if a["state"] == "ok" else "変換できず", a["note"]))
    for x in out["failed"]:
        print("失敗: %s: %s" % (x["name"], x["error"]), file=sys.stderr)
    if report:
        with open(report, "w", encoding="utf-8") as f:
            json.dump(out, f, ensure_ascii=False)
    return 1 if out["failed"] else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="文書を Markdown に変換する（対応: %s）" % " ".join(SUPPORTED))
    ap.add_argument("files", nargs="*")
    ap.add_argument("--each", action="store_true", help="フォルダーを指定したとき、中のファイルを 1 つずつ変換する（既定は、フォルダーごとの目次つきで、階層を保って変換する）")
    ap.add_argument("--replace-job", metavar="FILE", help="差し替えの反映（Handy Index が使う）: [{index_md, old, new}] の JSON。取り出したファイルを差し替えたものとして、Markdown と親の表を書き換える")
    ap.add_argument("--report", metavar="FILE", help="--replace-job の結果を、JSON で書き出す先")
    ap.add_argument("-o", "--out", help="出力フォルダ（省略すると、元のファイルと同じ場所）")
    ap.add_argument("--force", action="store_true", help="同名の出力を上書きする")
    ap.add_argument("--main-only", action="store_true", help="HTML は main / article の本文だけにする")
    ap.add_argument("--bullets", action="store_true", help="Markdown / テキストの箇条書きの記号（* + ・ • ●）を - にそろえる")
    ap.add_argument("--no-attachments", action="store_true", help="メール（.eml）の添付ファイルを取り出さない（既定は取り出す）")
    ap.add_argument("--mail-text", action="store_true", help="メール（.eml / .msg）は、書式つき（HTML）ではなく、テキスト版の本文を使う")
    ap.add_argument("--attach-md", action="store_true", help="メールの添付ファイル（zip の中も）を、Markdown にする（既定は、原本を取り出すだけ）")
    ap.add_argument("--depth", type=int, default=2, help="zip などの入れ子を、何段まで開くか（1〜3。既定 2）")
    ap.add_argument("--keep-originals", action="store_true", help="zip の中のファイルは、変換できたものの原本も置く（既定は、変換できなかったものだけ）")
    ap.add_argument("--no-source", action="store_true", help="出典（元のファイル名・パス・日時）を、Markdown の先頭のコメントに書かない（既定は書く）")
    ap.add_argument("--no-source-link", action="store_true", help="文書の先頭に、原本へのリンクの行を書かない")
    ap.add_argument("--no-source-path", action="store_true", help="出典に、元のフルパスを書かない（ファイル名は書く）")
    ap.add_argument("--no-notes", action="store_true", help="注意（変換で欠けたもの・推測したもの）を、Markdown の末尾にコメントで残さない（既定は残す）")
    args = ap.parse_args(argv)
    if args.replace_job:
        return run_replace(args.replace_job, args.report)
    if not args.files:
        ap.error("変換するファイルを指定してください")
    failed = 0
    srcs = args.files
    if args.each:
        from handy_convert import expand_paths
        srcs = expand_paths(args.files)["files"]
    for src in srcs:
        try:
            r = convert(src, main_only=args.main_only, bullets=args.bullets, attachments=not args.no_attachments, mail_html=not args.mail_text,
                        mail_attach_md=args.attach_md, archive_depth=args.depth, archive_originals=args.keep_originals, notes=not args.no_notes,
                        source_info=not args.no_source, source_path=not args.no_source_path, source_link=not args.no_source_link,
                        out_dir=args.out or os.path.dirname(os.path.abspath(src)))
            out = write_result(r, src, args.out or os.path.dirname(os.path.abspath(src)), args.force)
            print("変換しました: %s（画像・添付 %d 点）" % (out, len(r.images)))
            for w in r.warnings:
                print("  注意: %s" % w)
        except ConvertError as e:
            failed += 1
            print("失敗: %s\n  %s" % (src, e), file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

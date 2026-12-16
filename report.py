"""変換レポート。1 回の変換（「変換する」を押してから終わるまで）の結果と「注意」を、Markdown の 1 ファイルに残す。

画面の「注意」は、別の文書を選ぶ・アプリを閉じると見えなくなるので、あとから参照できるように書き出す。
置き場所: <設定フォルダー>\\reports\\変換レポート_日時.md（新しい 30 件だけ残す）。文書の本文は書かない
（ファイル名・出力先・注意の文面のみ。注意の文面に、zip の中のファイル名が入ることがある）。
"""
import os
import time

KEEP = 30
_STATUS = {"ok": "完了", "ng": "失敗", "skip": "飛ばした", "wait": "未処理", "run": "中断"}


def _cell(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def build(items, started, ended, opt=None):
    """items: 画面の一覧の項目（path, name, kind, status, message, out, warnings, images, files, chars）。"""
    opt = opt or {}
    ok = sum(1 for i in items if i["status"] == "ok")
    ng = sum(1 for i in items if i["status"] == "ng")
    sk = sum(1 for i in items if i["status"] == "skip")
    warn = sum(1 for i in items if i["status"] == "ok" and i["warnings"])
    lines = ["# 変換レポート", "",
             "- 日時: %s 〜 %s" % (time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(started)), time.strftime("%H:%M:%S", time.localtime(ended))),
             "- 結果: 完了 %d 件（うち注意あり %d 件）／ 失敗 %d 件 ／ 飛ばした %d 件" % (ok, warn, ng, sk)]
    if opt.get("out_dir"):
        lines.append("- 保存先: %s" % opt["out_dir"])
    else:
        lines.append("- 保存先: 元のファイルと同じ場所")
    flags = []
    if opt.get("mail_attach_md"):
        flags.append("メールの添付も Markdown にする")
    if opt.get("archive_depth") and opt.get("archive_depth") != 2:
        flags.append("入れ子 %d 段" % opt["archive_depth"])
    if opt.get("archive_originals"):
        flags.append("zip の中の原本も置く")
    if flags:
        lines.append("- 設定: %s" % "、".join(flags))
    lines += ["", "## 一覧", "", "| ファイル | 結果 | 注意 | 出力 |", "| --- | --- | --- | --- |"]
    for i in items:
        lines.append("| %s | %s | %s | %s |" % (_cell(i["name"]), _STATUS.get(i["status"], i["status"]),
                                                  "%d 件" % len(i["warnings"]) if i["warnings"] else "", _cell(i.get("out") or "")))
    notable = [i for i in items if i["status"] in ("ng", "skip") or i["warnings"]]
    if notable:
        lines += ["", "## 失敗と注意の内容", ""]
        for i in notable:
            lines.append("### %s（%s）" % (i["name"], _STATUS.get(i["status"], i["status"])))
            lines.append("")
            lines.append("- 元のファイル: %s" % i["path"])
            if i.get("out"):
                lines.append("- 出力: %s" % i["out"])
            if i.get("message"):
                lines.append("- 理由: %s" % str(i["message"]).replace("\n", " "))
            for w in i["warnings"]:
                lines.append("- 注意: %s" % str(w).replace("\n", " "))
            lines.append("")
    else:
        lines += ["", "失敗も注意もありませんでした。"]
    return "\n".join(lines).rstrip() + "\n"


def write(folder, items, started, ended, opt=None):
    """レポートを書いて、そのパスを返す。書けなければ None（変換そのものは止めない）。古いものは消す。"""
    try:
        os.makedirs(folder, exist_ok=True)
        base = "変換レポート_" + time.strftime("%Y%m%d_%H%M%S", time.localtime(started))
        path, n = os.path.join(folder, base + ".md"), 1
        while os.path.exists(path):
            n += 1
            path = os.path.join(folder, "%s (%d).md" % (base, n))
        with open(path, "w", encoding="utf-8", newline="\n") as f:
            f.write(build(items, started, ended, opt))
        olds = sorted((f for f in os.listdir(folder) if f.startswith("変換レポート_") and f.endswith(".md")), reverse=True)
        for f in olds[KEEP:]:
            try:
                os.remove(os.path.join(folder, f))
            except OSError:
                pass
        return path
    except OSError:
        return None


def latest(folder):
    try:
        fs = sorted((f for f in os.listdir(folder) if f.startswith("変換レポート_") and f.endswith(".md")), reverse=True)
    except OSError:
        return None
    return os.path.join(folder, fs[0]) if fs else None

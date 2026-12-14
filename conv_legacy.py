"""旧 Office 文書（.doc / .xls / .ppt）の変換。

旧形式を直接読む、ライセンス上使える部品が無いので、LibreOffice（Portable 版）で
新形式（.docx / .xlsx / .pptx）へ変換してから、通常の変換に渡す。

LibreOffice の探し方（汎用ファイルビューアと同じ固定パス方式。PATH は使わない）:
    <ドライブ>:\\LibreOfficePortable\\App\\libreoffice\\program\\soffice.exe
を、変換するファイルのドライブ → カレント → アプリのあるドライブ → C: → 残りの全ドライブの順に探す。
環境変数 HANDY_SOFFICE で、soffice.exe を直接指定することもできる。

元のファイルは書き換えない（一時フォルダーへコピーして変換する）。
"""
import os
import shutil
import subprocess
import sys
import tempfile

from converter import ConvertError

# 旧形式 → 変換先の新形式
TARGETS = {".doc": "docx", ".xls": "xlsx", ".ppt": "pptx"}
LABELS = {".doc": "Word", ".xls": "Excel", ".ppt": "PowerPoint"}

REL_PATH = os.path.join("LibreOfficePortable", "App", "libreoffice", "program", "soffice.exe")
TIMEOUT = 180   # 秒。大きな文書でも、これで終わらないなら固まっている


def _drives(extra=()):
    """探すドライブのルート。変換するファイルのあるドライブ → カレント → アプリのあるドライブ →
    C: → 残りの全ドライブ（A〜Z）の順（重複なし）。
    exe の起動場所と LibreOffice のあるドライブが違うことは普通にあるので、最後は全部探す。"""
    roots = []

    def add(base):
        drive = os.path.splitdrive(base)[0]
        if drive:
            root = drive.upper() + "\\"
            if root not in roots:
                roots.append(root)

    for base in list(extra) + [os.getcwd(), os.path.abspath(sys.argv[0] or "."), "C:\\"]:
        add(base)
    for letter in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
        add(letter + ":\\")
    return roots


def find_soffice(near=()):
    """soffice.exe のパス。見つからなければ None。near は、優先して探すドライブを決める手がかりのパス。"""
    env = os.environ.get("HANDY_SOFFICE")
    if env and os.path.isfile(env):
        return env
    for root in _drives(near):
        p = os.path.join(root, REL_PATH)
        try:
            if os.path.isfile(p):
                return p
        except OSError:
            continue
    return None


def _not_found(ext):
    new = TARGETS[ext]
    return ConvertError(
        "%s の旧形式（%s）は、LibreOffice で変換してから読みます。LibreOffice Portable が見つかりません。\n"
        "次のどちらかで対応してください。\n"
        "  ・ドライブのルートに LibreOfficePortable フォルダーを置く（%s）\n"
        "  ・Office で .%s として保存し直してから開く"
        % (LABELS[ext], ext, REL_PATH, new))


def to_modern(path, ext):
    """旧形式を一時フォルダーで新形式へ変換する。(新形式のパス, 一時フォルダー) を返す。
    一時フォルダーは、呼び出し側が使い終えてから消す。"""
    soffice = find_soffice(near=(path,))
    if not soffice:
        raise _not_found(ext)
    new = TARGETS[ext]
    work = tempfile.mkdtemp(prefix="handyconvert_")
    try:
        # 日本語のパス・長いパスを避けるため、英数字の名前でコピーして渡す
        src = os.path.join(work, "src" + ext)
        shutil.copyfile(path, src)
        out = os.path.join(work, "out")
        os.makedirs(out)
        # 利用者の LibreOffice が起動中でも衝突しないよう、専用のプロファイルを使う
        profile = os.path.join(work, "profile").replace("\\", "/")
        cmd = [soffice, "--headless", "--norestore", "--nolockcheck", "--nologo",
               "-env:UserInstallation=file:///" + profile,
               "--convert-to", new, "--outdir", out, src]
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        try:
            proc = subprocess.run(cmd, capture_output=True, timeout=TIMEOUT, creationflags=flags)
        except subprocess.TimeoutExpired:
            raise ConvertError("LibreOffice の変換が %d 秒で終わりませんでした。ファイルが大きすぎるか、"
                               "パスワードで保護されている可能性があります。" % TIMEOUT)
        except OSError as e:
            raise ConvertError("LibreOffice を起動できませんでした（%s）: %s" % (e, soffice))
        dst = os.path.join(out, "src." + new)
        if not os.path.isfile(dst) or os.path.getsize(dst) == 0:
            detail = (proc.stderr or proc.stdout or b"").decode("utf-8", "replace").strip()
            raise ConvertError("LibreOffice で .%s へ変換できませんでした。ファイルが壊れているか、"
                               "パスワードで保護されている可能性があります。%s"
                               % (new, ("\n" + detail[:300]) if detail else ""))
        return dst, work
    except BaseException:
        shutil.rmtree(work, ignore_errors=True)
        raise

"""Handy Convert（Windows）: HTML・Word・Excel・PowerPoint・PDF などを、Markdown に変換する。

使い方:
    HandyConvert.exe

画面は Edge の WebView2。変換の中核は converter.py（画面に依存しない）。共通部品は handy_core（Handy Core）。
画面の「変換」は別スレッドで動かし、進み具合は画面が poll() で取りに来る。
（ワーカーから画面の部品を触らない。pywebview の evaluate_js も、変換の途中では呼ばない。）
"""
import ctypes
import json
import urllib.parse
import os
import subprocess
import sys
import threading
from ctypes import wintypes

from handy_core import clipboard, dialogs, runtime

import applog
import convert_cli
import winplace
from converter import ConvertError, NeedsOcr, SUPPORTED, convert, kind_of

APP_NAME = "Handy Convert"
APP_VERSION = "0.5.0"
try:
    from hc_build import BUILD_DATE          # build.cmd が、ビルドのときに書く
except ImportError:
    BUILD_DATE = "開発中"
APP_TITLE = "%s v%s" % (APP_NAME, APP_VERSION)
APP_DIR = "HandyConvert"
REPO_URL = "https://github.com/prismpepe/handy-convert"
MAX_PREVIEW = 400_000          # 画面に出す Markdown の最大文字数（書き出すファイルは全部）
MAX_FILES = 5000               # フォルダーのドロップ・選択で、一度に取り込む最大数（メールは、数百件を一度に落とすため）

settings = runtime.Settings(APP_DIR)
applog.configure(os.path.join(os.path.dirname(settings.path()), "HandyConvert.log"), True)
_PREFS_LOCK = threading.Lock()

KIND_LABEL = {"html": "HTML", "mhtml": "MHTML", "mail": "メール", "docx": "Word", "xlsx": "Excel", "pptx": "PowerPoint", "pdf": "PDF",
              "legacy": "旧Office", "table": "表", "json": "JSON", "ipynb": "Jupyter", "text": "テキスト"}


_TYPE_OF_KIND = {"mail": "mail", "archive": "zip", "html": "html", "mhtml": "html"}


def types_of(path, limit=20000):
    """設定の出し分け用: 項目に含まれる種類の数 {"mail": n, "zip": n, "html": n}。ファイルは自分自身、フォルダーは、中を拡張子だけで数える（開かない。limit 個まで）。"""
    out = {}
    if os.path.isdir(path):
        seen = 0
        for root, dirs, names in os.walk(path):
            for n in names:
                t = _TYPE_OF_KIND.get(kind_of(n))
                if t:
                    out[t] = out.get(t, 0) + 1
                seen += 1
                if seen >= limit:
                    return out
    else:
        t = _TYPE_OF_KIND.get(kind_of(path))
        if t:
            out[t] = 1
    return out


def resource_path(name):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


def _depth(v):
    """zip などの入れ子を開く段数（1〜3。既定 2）。"""
    try:
        return max(1, min(3, int(v)))
    except (TypeError, ValueError):
        return 2


def expand_paths(paths):
    """ファイルとフォルダーの一覧から、変換できるファイルを集める。[(パス, 理由)] ではなく、
    {"files": [...], "skipped": [(パス, 理由)]}。フォルダーは中まで探す（MAX_FILES まで）。"""
    files, skipped, seen = [], [], set()

    def add(p):
        key = os.path.normcase(os.path.abspath(p))
        if key in seen:
            return
        seen.add(key)
        if kind_of(p) is None:
            skipped.append((p, "対応していない形式です"))
        elif len(files) >= MAX_FILES:
            skipped.append((p, "一度に取り込めるのは %d 件までです" % MAX_FILES))
        else:
            files.append(p)

    for p in paths:
        if os.path.isdir(p):
            for root, dirs, names in os.walk(p):
                dirs.sort()
                for n in sorted(names):
                    if kind_of(n) is not None:         # フォルダーの中の対応外は、数えない（一覧が埋まるため）
                        add(os.path.join(root, n))
        elif os.path.isfile(p):
            add(p)
        else:
            skipped.append((p, "見つかりません"))
    return {"files": files, "skipped": skipped}


def pick_documents(initial_dir=None):
    """変換するファイルを、まとめて選ぶ。"""
    exts = ";".join("*" + e for e in SUPPORTED)
    buf = ctypes.create_unicode_buffer(65536)
    filt = ctypes.create_unicode_buffer("文書 (%s)\0%s\0All files (*.*)\0*.*\0\0" % (exts, exts), 1024)
    ofn = dialogs.OPENFILENAMEW()
    ofn.lStructSize = ctypes.sizeof(dialogs.OPENFILENAMEW)
    ofn.hwndOwner = dialogs.user32.GetForegroundWindow()
    ofn.lpstrFilter = ctypes.cast(filt, wintypes.LPCWSTR)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = ctypes.cast(buf, wintypes.LPWSTR)
    ofn.nMaxFile = len(buf)
    ofn.lpstrInitialDir = initial_dir
    ofn.lpstrTitle = "変換する文書を選ぶ（複数選べます）"
    ofn.Flags = (dialogs.OFN_FILEMUSTEXIST | dialogs.OFN_PATHMUSTEXIST | dialogs.OFN_EXPLORER
                 | dialogs.OFN_NOCHANGEDIR | 0x200)          # 0x200 = OFN_ALLOWMULTISELECT
    if not dialogs.comdlg32.GetOpenFileNameW(ctypes.byref(ofn)):
        return []
    return parse_multiselect(buf[:])            # buf は文字（wchar）の配列。bytes の .raw は無い


def parse_multiselect(raw):
    """複数選択の結果（フォルダー\\0名前1\\0名前2\\0\\0。1 つだけなら、フルパス）を、パスの一覧にする。"""
    parts = raw.split("\0")
    while parts and parts[-1] == "":
        parts.pop()
    if len(parts) <= 1:
        return parts
    return [os.path.join(parts[0], n) for n in parts[1:]]


class Api:
    def __init__(self):
        self._window = None
        self._lock = threading.Lock()
        self._items = []          # [{path, name, kind, status, message, out, warnings, images, chars, ocr}]
        self._md = {}             # 添字 → プレビュー用の Markdown
        self._rev = 0             # 項目が変わるたびに増える番号（poll が、変わった項目だけを返すため）
        self._revs = []           # 項目ごとの、最後に変わったときの番号
        self._struct = 0          # 項目の並び（数・順）が変わるたびに増える番号
        self._thread = None
        self._cancel = False

    # ----- 基本 -----
    def get_info(self):
        return {"name": APP_NAME, "version": APP_VERSION, "build": BUILD_DATE, "repo": REPO_URL, "kinds": SUPPORTED}

    def get_notices(self):
        try:
            with open(resource_path("THIRD_PARTY_NOTICES.md"), encoding="utf-8") as f:
                return f.read()
        except OSError:
            return "THIRD_PARTY_NOTICES.md を読めませんでした。"

    def get_prefs(self):
        return settings.load().get("prefs", {})

    def set_prefs(self, prefs):
        if isinstance(prefs, dict):
            with _PREFS_LOCK:
                data = settings.load()
                merged = dict(data.get("prefs", {}))
                merged.update({k: v for k, v in prefs.items() if isinstance(k, str) and isinstance(v, (str, int, bool))})
                data["prefs"] = merged
                settings.save(data)
            if "log" in prefs:
                applog.set_enabled(prefs["log"])
        return True

    def log(self, msg):
        applog.log("画面: %s" % str(msg)[:300])
        return True

    def log_info(self):
        return {"path": applog.path(), "on": applog.enabled()}

    def open_log_folder(self):
        p = applog.path()
        if p and os.path.isdir(os.path.dirname(p)):
            os.startfile(os.path.dirname(p))
            return True
        return False

    def open_external(self, url):
        return runtime.open_external(url)

    def copy_text(self, text):
        try:
            clipboard.set_text(str(text))
            return True
        except Exception:
            return False

    # ----- ファイルの取り込み -----
    def pick_files(self):
        return self.add_paths(pick_documents(None))

    def pick_input_folders(self):
        """変換するフォルダーを、複数まとめて選ぶ（保存先を選ぶ pick_folder とは別）。"""
        return {"paths": dialogs.pick_folders(None, "変換するフォルダーを選んでください（Ctrl キーや Shift キーで、複数選べます）") or []}

    def pick_folder(self):
        return {"path": dialogs.pick_folder(None) or ""}

    def add_paths(self, paths, folder_mode=None, via="pick"):
        """ファイル・フォルダーを一覧へ足す。実行中は足さない。足したものと、取り込めなかったものを返す。
        via: pick（「ファイル・フォルダー」タブで選んだもの。原本へのリンクが付く）／ drop（「ドロップ」タブ。リンクは付かない）。"""
        via = "drop" if via == "drop" else "pick"
        with self._lock:
            if self._running():
                return {"error": "変換中は、ファイルを足せません。"}
            mode = folder_mode if folder_mode in ("index", "each") else (settings.load().get("prefs", {}).get("folder_mode") or "index")
            paths = [str(p) for p in (paths or [])]
            dirs = [p for p in paths if mode == "index" and os.path.isdir(p)]          # フォルダーは、1 つの項目（zip と同じ。目次つきで、階層を保って変換する）
            found = expand_paths([p for p in paths if p not in dirs])
            have = {os.path.normcase(os.path.abspath(i["path"])) for i in self._items if i.get("via", "pick") == via}
            added = 0
            for p in dirs:
                if os.path.normcase(os.path.abspath(p)) in have:
                    continue
                self._items.append({"path": os.path.normpath(p), "name": os.path.basename(os.path.normpath(p)), "kind": "フォルダー",
                                    "via": via, "types": types_of(p), "status": "wait", "message": "", "out": "", "warnings": [], "images": 0, "files": 0, "chars": 0, "ocr": False})
                added += 1
            for p in found["files"]:
                if os.path.normcase(os.path.abspath(p)) in have:
                    continue
                self._items.append({"path": p, "name": os.path.basename(p), "kind": KIND_LABEL.get(kind_of(p), ""),
                                    "via": via, "types": types_of(p), "status": "wait", "message": "", "out": "", "warnings": [], "images": 0, "files": 0,
                                    "chars": 0, "ocr": False})
                added += 1
            self._sync_revs(structure=bool(added))
            return {"added": added, "skipped": [{"path": p, "reason": r} for p, r in found["skipped"]],
                    "total": len(self._items)}

    def remove_item(self, index):
        with self._lock:
            if self._running() or not (0 <= index < len(self._items)):
                return False
            del self._items[index]
            self._sync_revs(structure=True)
            self._md = {(k if k < index else k - 1): v for k, v in self._md.items() if k != index}   # 添字を詰める
            return True

    def clear_items(self, via=None):
        """一覧を空にする。via（pick / drop）を渡すと、そのタブの分だけ。"""
        with self._lock:
            if self._running():
                return False
            if via in ("pick", "drop"):
                keep = [(i, it) for i, it in enumerate(self._items) if it.get("via", "pick") != via]
                self._md = {n: self._md[i] for n, (i, it) in enumerate(keep) if i in self._md}
                self._items = [it for i, it in keep]
            else:
                self._items, self._md = [], {}
            self._sync_revs(structure=True)
            return True

    # ----- 変換 -----
    def _running(self):
        return self._thread is not None and self._thread.is_alive()

    def start(self, options, via="pick"):
        """一覧の、まだ変換していないものを変換する。options: out_dir（空なら元の場所）・exists・main_only・bullets・attachments・mail_html。"""
        with self._lock:
            if self._running():
                return {"error": "変換中です。"}
            via = "drop" if via == "drop" else "pick"
            todo = [i for i, it in enumerate(self._items) if it["status"] in ("wait", "ng", "skip") and it.get("via", "pick") == via]
            if not todo:
                return {"error": "変換するファイルがありません。"}
            if via == "drop" and not str((options or {}).get("out_dir") or ""):
                return {"error": "ドロップしたものは、保存先のフォルダーを指定してください（元の場所が分からないため）。"}
            opt = {"out_dir": str((options or {}).get("out_dir") or ""),
                   "exists": (options or {}).get("exists") if (options or {}).get("exists") in ("rename", "overwrite", "skip") else "rename",
                   "main_only": bool((options or {}).get("main_only")),
                   "bullets": (options or {}).get("bullets") is not False,
                   "attachments": (options or {}).get("attachments") is not False,
                   "mail_html": (options or {}).get("mail_html") is not False,
                   "mail_attach_md": bool((options or {}).get("mail_attach_md")),
                   "archive_depth": _depth((options or {}).get("archive_depth")),
                   "archive_originals": bool((options or {}).get("archive_originals")),
                   "notes": (options or {}).get("notes") is not False,
                   "source_path": (options or {}).get("source_path") is not False,
                   "source_link": (options or {}).get("source_link") is not False}
            if opt["out_dir"] and not os.path.isdir(opt["out_dir"]):
                try:
                    os.makedirs(opt["out_dir"], exist_ok=True)
                except OSError as e:
                    return {"error": "保存先のフォルダーを作れませんでした: %s" % e}
            for i in todo:
                self._items[i].update(status="wait", message="", out="", warnings=[], images=0, files=0, chars=0, ocr=False)
                self._rev += 1
                self._revs[i] = self._rev
                self._md.pop(i, None)
            self._cancel = False
            self._thread = threading.Thread(target=self._work, args=(todo, opt), daemon=True)
            self._thread.start()
            applog.log("変換を開始: %d 件" % len(todo))
            return {"started": len(todo)}

    def cancel(self):
        self._cancel = True
        return True

    def _sync_revs(self, structure=False):
        """項目の並びが変わったとき（呼ぶ側が、_lock を持っている）。番号の表を、項目の数に合わせて、全部を「変わった」ことにする。"""
        self._rev += 1
        self._revs = [self._rev] * len(self._items)
        if structure:
            self._struct += 1

    def _set(self, i, **kw):
        with self._lock:
            self._items[i].update(kw)
            self._rev += 1
            self._revs[i] = self._rev

    def _work(self, todo, opt):
        for i in todo:
            if self._cancel:
                for j in todo:
                    if self._items[j]["status"] == "wait":
                        self._set(j, status="skip", message="中止しました")
                break
            self._set(i, status="run")
            try:
                self._convert_one(i, opt)
            except Exception as e:      # 想定外でも、1 件の失敗で全体を止めない
                applog.log("想定外の失敗: %s: %s" % (type(e).__name__, e))
                self._set(i, status="ng", message="想定外のエラー: %s: %s" % (type(e).__name__, e))
        applog.log("変換を終了")

    def _convert_one(self, i, opt):
        src = self._items[i]["path"]
        dropped = self._items[i].get("via") == "drop"       # ドロップしたものには、原本へのリンクも、出典の元のパスも、書かない
        out_dir = opt["out_dir"] or os.path.dirname(os.path.abspath(src))
        base = convert_cli.default_stem(src)
        if opt["exists"] == "skip" and os.path.exists(os.path.join(out_dir, base + ".md")):
            self._set(i, status="skip", message="同名の .md がすでにあるので、飛ばしました")
            return
        stem = convert_cli.free_stem(out_dir, base) if opt["exists"] == "rename" else base
        try:
            r = convert(src, stem=stem, main_only=opt["main_only"], bullets=opt["bullets"], attachments=opt["attachments"], mail_html=opt["mail_html"],
                        mail_attach_md=opt["mail_attach_md"], archive_depth=opt["archive_depth"], archive_originals=opt["archive_originals"], notes=opt["notes"],
                        source_info=True, source_path=opt["source_path"] and not dropped, source_link=opt["source_link"] and not dropped, out_dir=out_dir)
            out = convert_cli.write_result(r, src, out_dir, force=True, stem=stem)
        except NeedsOcr as e:
            self._set(i, status="ng", message=str(e), ocr=True)
            return
        except ConvertError as e:
            self._set(i, status="ng", message=str(e))
            return
        except OSError as e:
            self._set(i, status="ng", message="書き出せませんでした: %s" % e)
            return
        with self._lock:
            self._md[i] = r.markdown
        files = sum(1 for k in r.images if "_attachments/" in k or "_files/" in k)      # メールの添付・zip の中身。画像とは数えない
        ws = list(r.warnings)
        self._set(i, status="ok", out=out, warnings=ws, images=len(r.images) - files, files=files, chars=len(r.markdown))

    def poll(self, since=-1, struct=-1):
        """いまの状況。since・struct に、前回の poll の rev・struct を渡すと、並びが同じなら、変わった項目だけを返す（数千件のとき、毎回、全件を送らない）。"""
        with self._lock:
            done = sum(1 for it in self._items if it["status"] in ("ok", "ng", "skip"))
            r = {"running": self._running(), "done": done, "total": len(self._items), "rev": self._rev, "struct": self._struct}
            if since is None or since < 0 or struct != self._struct:
                r.update(full=True, items=[dict(it) for it in self._items])
            else:
                r.update(full=False, changed={str(i): dict(it) for i, it in enumerate(self._items) if self._revs[i] > since})
            return r

    def save_pasted(self, markdown, filename="", title="", used="", html=""):
        """貼り付けから整えた Markdown を、名前を付けて保存する。ファイルの先頭には、出典（クリップボード・日時・種類。取れれば URL・表題）を、コメントで書く。
        画面の出力・コピーには、出典を付けない（ほかの文書へ貼るとき、邪魔になるため）。"""
        import conv_paste
        import time
        if not str(markdown or "").strip():
            return {"error": "保存するものがありません。"}
        out_dir = settings.load().get("prefs", {}).get("out_dir") or None
        if out_dir and not os.path.isdir(out_dir):
            out_dir = None
        base = conv_paste.safe_filename(filename, "貼り付け_%s" % time.strftime("%Y%m%d_%H%M%S"))
        name = base + ".md"
        path = dialogs.pick_save(out_dir, name, "md")
        if not path:
            return {"cancel": True}
        try:
            path = conv_paste.save_markdown(path, conv_paste.with_origin(str(markdown), str(title or ""), str(used or ""), str(html or "")))
        except OSError as e:
            return {"error": "保存できませんでした: %s" % e}
        applog.log("貼り付けを保存: %s" % path)
        return {"path": path}

    def convert_pasted(self, text, html, mode, bullets, title="", autocopy=False):
        """貼り付けた内容を Markdown に整える。クリップボードへ入れるのは、autocopy が真のときだけ（利用者の選択）。"""
        import conv_paste
        try:
            r, used = conv_paste.paste_to_markdown(str(text or ""), str(html or ""), str(mode or "auto"),
                                                   bullets=bullets is not False, title=str(title or ""))
        except ConvertError as e:
            return {"error": str(e)}
        except Exception as e:
            applog.log("貼り付けの変換に失敗: %r" % (e,))
            return {"error": "貼り付けた内容を変換できませんでした（%s: %s）" % (type(e).__name__, e)}
        copied = bool(self.copy_text(r.markdown)) if autocopy is True else None   # None = コピーしていない
        return {"markdown": r.markdown, "warnings": r.warnings, "used": used, "copied": copied,
                "has_html": bool(str(html or "").strip()), "has_text": bool(str(text or "").strip())}

    def get_markdown(self, index):
        with self._lock:
            text = self._md.get(index)
        if text is None:
            return {"text": "", "truncated": False}
        if len(text) > MAX_PREVIEW:
            return {"text": text[:MAX_PREVIEW], "truncated": True, "length": len(text)}
        return {"text": text, "truncated": False}

    def get_full_markdown(self, index):
        with self._lock:
            return self._md.get(index) or ""

    # ----- 結果を開く -----
    def reveal(self, path):
        """エクスプローラーで、そのファイルを選んだ状態で開く。"""
        p = os.path.normpath(str(path))
        if not os.path.exists(p):
            return False
        subprocess.Popen(["explorer", "/select,", p])
        return True

    def open_path(self, path):
        p = str(path)
        if not os.path.exists(p):
            return False
        os.startfile(p)
        return True


def build_html():
    with open(resource_path("ui.html"), encoding="utf-8") as f:
        return f.read().replace("__APP_VERSION__", APP_VERSION).replace("__APP_NAME__", APP_NAME)


def dropped_paths_robust(event):
    """ドロップされたファイルの実パスを集める。

    pywebview は「画面側のファイル名」と「受け取った実ファイルの名前」を突き合わせて実パスを付ける。
    Outlook からメールを落とすと、実ファイルは一時フォルダーへ作られ、同名があれば「…(2).msg」の
    ような別名になる。名前が食い違って実パスを取れず、使われない受け取りが溜まっていた。
    そこで、名前で付かなかった分は、直近の受け取りを順に当てる。済んだ受け取りは捨てる
    （古いものが次のドロップに紛れ込まないように）。"""
    from webview.dom import _dnd_state
    from handy_core import filedrop
    try:
        files = event["dataTransfer"].get("files", [])
    except (KeyError, TypeError, AttributeError):
        files = []
    lost = [f for f in files if isinstance(f, dict) and not f.get("pywebviewFullPath")]
    pending = list(_dnd_state["paths"])
    if lost and pending:
        for f, item in zip(lost, pending[-len(lost):]):
            f["pywebviewFullPath"] = urllib.parse.unquote(item[1])
    _dnd_state["paths"].clear()
    return filedrop.dropped_paths(event)


def install_drop(window):
    """ウィンドウへのドロップを受ける。複数のファイル・フォルダーを、画面の handleDrop(paths) へ渡す。
    受けないと、WebView2 がファイルをブラウザーで開こうとする。dragover の既定動作は画面側（ui.html）で止める。"""
    from webview.dom import DOMEventHandler
    from handy_core import filedrop

    def on_drop(event):
        # 失敗を黙って捨てない（スレッドの例外は誰にも見えない）。記録し、画面にも出す。
        try:
            paths = dropped_paths_robust(event)
            try:
                n = len(event["dataTransfer"].get("files", []))
            except Exception:
                n = 0
            try:   # 切り分け用: 何が届いたか（Outlook など、実ファイルでないドロップの調査）
                from webview.dom import _dnd_state
                files = event["dataTransfer"].get("files", [])
                applog.log("ドロップ: ファイル %d 件 / 場所 %d 件 / 名前 %s / 型 %s / 未使用の受け取り %d 件" % (
                    n, len(paths), [f.get("name") for f in files if isinstance(f, dict)][:5],
                    [f.get("type") for f in files if isinstance(f, dict)][:5], len(_dnd_state["paths"])))
            except Exception:
                pass
            if paths:
                window.evaluate_js("handleDrop(%s)" % json.dumps(paths))
            else:
                applog.log("ドロップ: 場所を取れませんでした（ファイル %d 件）" % n)
                window.evaluate_js("setStatus(%s, true)" % json.dumps(
                    "ドロップされたファイルの場所を取れませんでした。「ファイルを選ぶ...」から入れてください。"))
        except Exception as e:
            applog.log("ドロップの処理で例外: %s: %s" % (type(e).__name__, e))

    window.dom.document.events.drop += DOMEventHandler(on_drop, prevent_default=True, stop_propagation=True)


def main():
    if "--replace-job" in sys.argv[1:]:                  # 画面なし: 取り出したファイルの差し替えを反映する（Handy Index が呼ぶ）。--report FILE に結果（JSON）
        sys.exit(convert_cli.main(sys.argv[1:]))
    runtime.set_dpi_mode()
    import webview
    geo = settings.load().get("window") or {}
    place = winplace.initial_placement(geo)
    applog.configure(applog.path(), settings.load().get("prefs", {}).get("log", True) is not False)
    applog.log("起動: %s / Python %s / %s" % (APP_TITLE, sys.version.split()[0], sys.platform))
    sys.excepthook = lambda t, v, tb: applog.log("未処理の例外: %s: %s" % (t.__name__, v))
    api = Api()
    window = webview.create_window(APP_TITLE, html=build_html(), js_api=api, min_size=(860, 580), **place)
    api._window = window

    def on_loaded():
        applog.log("画面を読み込みました")
        winplace.restore(window, geo)
        try:
            install_drop(window)
        except Exception as e:
            applog.log("ドロップの受け口を付けられませんでした: %s" % e)

    window.events.loaded += on_loaded
    window.events.closing += lambda: (applog.log("終了します"), winplace.save(window, settings))
    try:
        webview.start()
    except Exception as e:
        applog.log("webview.start が失敗: %s: %s" % (type(e).__name__, e))
        raise


if __name__ == "__main__":
    main()

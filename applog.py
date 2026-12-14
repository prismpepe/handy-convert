"""動作の記録（ログ）。起動が不安定なときの手がかりを残す。設定でオン・オフできる（既定はオン）。

置き場所: %APPDATA%\\HandyConvert\\HandyConvert.log（512KB を超えたら HandyConvert.old.log へ移して、新しく書く）。
記録するのは、起動・終了・エラーなどの動作だけ。表やグラフの中身（入力したデータ）は、書かない。
"""
import datetime
import os
import threading

MAX_BYTES = 512 * 1024
_lock = threading.Lock()
_state = {"on": True, "path": None}


def configure(path, on=True):
    _state["path"] = path
    _state["on"] = bool(on)


def set_enabled(on):
    _state["on"] = bool(on)


def enabled():
    return _state["on"]


def path():
    return _state["path"]


def log(msg):
    """1 行を追記する。書けなくても（権限・ディスク）、アプリは止めない。"""
    p = _state["path"]
    if not _state["on"] or not p:
        return
    line = "%s  %s\n" % (datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S.%f")[:-3], str(msg).replace("\r", " ").replace("\n", " ⏎ ")[:2000])
    try:
        with _lock:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            if os.path.exists(p) and os.path.getsize(p) > MAX_BYTES:
                old = p[:-4] + ".old.log" if p.endswith(".log") else p + ".old"
                os.replace(p, old)
            with open(p, "a", encoding="utf-8") as f:
                f.write(line)
    except OSError:
        pass

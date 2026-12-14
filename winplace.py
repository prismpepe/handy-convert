"""ウィンドウの位置と大きさを、閉じたときの状態へ戻す（モニターごとの拡大率が違っても、大きさが変わらないように）。

- 位置は、画面全体の座標（実際の画素）で保存する。
- 大きさは、そのウィンドウがあったモニターの拡大率で割った「論理の大きさ」で保存する（150% のモニターで 1500 画素なら、1000）。
  拡大率の違うモニターへ移したあとに閉じても、次に開くとき、同じ見た目の大きさになる。
- 戻すときは、保存した位置のモニターの拡大率を掛けて、実際の画素にする。そのモニターの作業領域（タスクバーを除いた範囲）からはみ出すなら、収める。
- 保存した位置が、いまの画面の外（外したモニター）なら使わず、中央に開く。
どこかで失敗しても、位置を直さないだけで、アプリの動作には影響しない。
"""
import os


def fit_into(rect, work):
    """rect=(左, 上, 幅, 高さ) を、work=(左, 上, 右, 下) の中に収める。大きすぎれば縮め、はみ出せばずらす。
    戻り値は (左, 上, 幅, 高さ)。"""
    x, y, w, h = rect
    wl, wt, wr, wb = work
    w, h = min(w, wr - wl), min(h, wb - wt)
    x = min(max(x, wl), wr - w)
    y = min(max(y, wt), wb - h)
    return (x, y, w, h)


def visible_enough(rect, screen, need_w=120, need_h=60):
    """保存した位置のウィンドウが、画面（すべてのモニターを含む範囲 (左, 上, 右, 下)）の中に、十分見えるか。
    モニターを外したあとなどに、画面の外へ出てしまうのを防ぐ。"""
    if screen is None:
        return False
    x, y, w, h = rect
    sl, st, sr, sb = screen
    return min(x + w, sr) - max(x, sl) >= min(need_w, w) and min(y + h, sb) - max(y, st) >= min(need_h, h)


def virtual_screen():
    """すべてのモニターを含む範囲 (左, 上, 右, 下)。分からなければ None。"""
    if os.name != "nt":
        return None
    try:
        import ctypes
        u = ctypes.windll.user32
        l, t, w, h = u.GetSystemMetrics(76), u.GetSystemMetrics(77), u.GetSystemMetrics(78), u.GetSystemMetrics(79)
        return (l, t, l + w, t + h)
    except Exception:
        return None


def _user32():
    import ctypes
    from ctypes import wintypes
    u = ctypes.windll.user32
    u.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
    u.MonitorFromWindow.argtypes = [wintypes.HWND, wintypes.DWORD]
    u.MonitorFromWindow.restype = wintypes.HANDLE
    u.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
    u.SetWindowPos.argtypes = [wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, wintypes.UINT]
    return u, wintypes


def window_rect(hwnd):
    """(左, 上, 幅, 高さ)。取れなければ None。"""
    try:
        import ctypes
        u, wt = _user32()
        r = wt.RECT()
        if not u.GetWindowRect(hwnd, ctypes.byref(r)):
            return None
        return (r.left, r.top, r.right - r.left, r.bottom - r.top)
    except Exception:
        return None


def work_area(hwnd):
    """ウィンドウのあるモニターの作業領域 (左, 上, 右, 下)。取れなければ None。"""
    try:
        import ctypes
        u, wt = _user32()

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wt.DWORD), ("rcMonitor", wt.RECT), ("rcWork", wt.RECT), ("dwFlags", wt.DWORD)]

        mon = u.MonitorFromWindow(hwnd, 2)                  # MONITOR_DEFAULTTONEAREST
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        if not mon or not u.GetMonitorInfoW(mon, ctypes.byref(info)):
            return None
        r = info.rcWork
        return (r.left, r.top, r.right, r.bottom)
    except Exception:
        return None


def set_rect(hwnd, rect):
    try:
        u, _ = _user32()
        x, y, w, h = rect
        return bool(u.SetWindowPos(hwnd, None, int(x), int(y), int(w), int(h), 0x0004 | 0x0010))      # Z 順を変えない・活性化しない
    except Exception:
        return False


def to_logical(px, dpi):
    return int(round(px * 96.0 / dpi))


def to_physical(logical, dpi):
    return int(round(logical * dpi / 96.0))


def window_dpi(hwnd):
    """ウィンドウがいるモニターの DPI（96 が 100%）。取れなければ 96。"""
    try:
        import ctypes
        d = ctypes.windll.user32.GetDpiForWindow(hwnd)
        return d if d >= 48 else 96
    except Exception:
        return 96


def monitor_at(x, y):
    """画面の点 (x, y) にあるモニターの (作業領域 (左, 上, 右, 下), DPI)。取れなければ (None, 96)。点がどのモニターにも無ければ、最も近いモニター。"""
    try:
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT), ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]

        u.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        u.MonitorFromPoint.restype = wintypes.HANDLE
        u.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.c_void_p]
        mon = u.MonitorFromPoint(wintypes.POINT(int(x), int(y)), 2)
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        if not mon or not u.GetMonitorInfoW(mon, ctypes.byref(info)):
            return None, 96
        r = info.rcWork
        dx, dy = ctypes.c_uint(), ctypes.c_uint()
        dpi = 96
        if ctypes.windll.shcore.GetDpiForMonitor(mon, 0, ctypes.byref(dx), ctypes.byref(dy)) == 0 and dx.value >= 48:
            dpi = dx.value
        return (r.left, r.top, r.right, r.bottom), dpi
    except Exception:
        return None, 96


def system_dpi():
    """最初のモニター（プロセスの起動時の画面）の DPI。pywebview は、この倍率で、初めの大きさと位置を実際の画素にする。"""
    try:
        import ctypes
        d = ctypes.windll.user32.GetDpiForSystem()
        return d if d >= 48 else 96
    except Exception:
        return 96


def initial_placement(geo):
    """ウィンドウを作るときに渡す位置と大きさ（create_window の引数）。保存した位置が画面の中なら、最初からそこへ作る
    （表示してから動かすと、別の場所に一瞬出て、見苦しい）。pywebview は、渡した値に最初のモニターの倍率を掛けるので、先に割っておく。
    戻り値は {width, height, x?, y?}。位置が使えないときは、位置を含まない。"""
    ints = [geo.get(k) for k in ("x", "y", "width", "height")]
    lw = geo.get("width") if isinstance(geo.get("width"), int) and not isinstance(geo.get("width"), bool) else 1280
    lh = geo.get("height") if isinstance(geo.get("height"), int) and not isinstance(geo.get("height"), bool) else 820
    lw, lh = min(4000, max(800, lw)), min(3000, max(500, lh))
    out = {"width": lw, "height": lh}
    if all(isinstance(v, int) and not isinstance(v, bool) for v in ints):
        x, y = geo["x"], geo["y"]
        work, dpi = monitor_at(x + 40, y + 40)
        want = (x, y, to_physical(lw, dpi), to_physical(lh, dpi))
        if visible_enough(want, virtual_screen()):
            if work:
                want = fit_into(want, work)
            s0 = system_dpi() / 96.0
            out.update(x=int(round(want[0] / s0)), y=int(round(want[1] / s0)),
                       width=int(round(want[2] / s0)), height=int(round(want[3] / s0)))
    return out


def snapshot(window):
    """閉じるときに保存する値。{x, y, width, height, maximized}。位置は画面全体の座標、大きさは論理の大きさ。取れなければ None（最小化中など）。"""
    native = getattr(window, "native", None)
    if native is None:
        return None
    try:
        state = int(native.WindowState)                  # 0 通常, 1 最小化, 2 最大化
    except Exception:
        state = {"Normal": 0, "Minimized": 1, "Maximized": 2}.get(str(native.WindowState), 0)
    if state == 1:
        return None
    hwnd = native.Handle.ToInt32()
    if state == 2:                                       # 最大化の前の、元の位置と大きさを残す
        r = native.RestoreBounds
        x, y, w, h = r.X, r.Y, r.Width, r.Height
    else:
        cur = window_rect(hwnd)
        if not cur:
            return None
        x, y, w, h = cur
    dpi = window_dpi(hwnd)
    return {"x": int(x), "y": int(y), "width": to_logical(w, dpi), "height": to_logical(h, dpi), "maximized": state == 2}


def save(window, settings):
    try:
        snap = snapshot(window)
        if snap:
            data = settings.load()
            data["window"] = snap
            settings.save(data)
    except Exception:
        pass


def restore(window, geo):
    """表示できた時点で呼ぶ。geo は保存してあった値（{x, y, width, height, maximized}）。
    保存した位置が画面の中なら、そこへ、そのモニターの拡大率で換算した大きさで置く。画面の外なら、いまの場所で、作業領域に収める。"""
    try:
        hwnd = window.native.Handle.ToInt32()
    except Exception:
        return
    cur = window_rect(hwnd)
    if not cur:
        return
    ints = [geo.get(k) for k in ("x", "y", "width", "height")]
    if all(isinstance(v, int) and not isinstance(v, bool) for v in ints):
        x, y, lw, lh = ints
        lw, lh = min(4000, max(800, lw)), min(3000, max(500, lh))
        work, dpi = monitor_at(x + 40, y + 40)
        want = (x, y, to_physical(lw, dpi), to_physical(lh, dpi))
        if visible_enough(want, virtual_screen()):
            if work:
                want = fit_into(want, work)
            # 拡大率の違うモニターへ動かすと、Windows が大きさを換算し直すことがある。収まるまで、2 回まで置き直す
            for _ in range(3):
                set_rect(hwnd, want)
                cur = window_rect(hwnd) or want
                if cur == want:
                    break
        else:
            _fit_current(hwnd, cur)
    else:
        _fit_current(hwnd, cur)
    if geo.get("maximized") is True:
        try:
            window.maximize()
        except Exception:
            pass


def _fit_current(hwnd, cur):
    work = work_area(hwnd)
    if work:
        fit = fit_into(cur, work)
        if fit != cur:
            set_rect(hwnd, fit)

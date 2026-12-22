"""フォルダーのドロップ → 目次つきの変換を、実際の画面（Edge WebView2）で確かめる。

    .venv\\Scripts\\python tests\\gui_check_folder.py
"""
import json as _json
import os
import sys
import tempfile
import threading
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)
os.environ['APPDATA'] = tempfile.mkdtemp(prefix='hc_appdata_')
import webview
import handy_convert as app
import handy_core.nodialog  # noqa: F401

work = tempfile.mkdtemp(prefix='hc_folder_')
root = os.path.join(work, '入出金')
for rel, txt in [('請求書/2025/12/a.txt', 'A'), ('請求書/2025/12/明細.txt', 'B'), ('明細書/2026/01/明細.txt', 'C'), ('直下.txt', 'D')]:
    p = os.path.join(root, *rel.split('/')); os.makedirs(os.path.dirname(p), exist_ok=True)
    open(p, 'w', encoding='utf-8').write(txt)
api = app.Api()
w = webview.create_window('t', html=app.build_html(), js_api=api, width=1200, height=800, x=20, y=20)
api._window = w
results = []
js = lambda c: w.evaluate_js(c)


def check(name, got, want):
    ok = got == want
    results.append(ok)
    print(('OK ' if ok else 'NG ') + name + ('' if ok else '\n    実際: %r\n    期待: %r' % (got, want)), flush=True)


def wait(cond, sec=30):
    t = time.time()
    while time.time() - t < sec:
        if js(cond):
            return True
        time.sleep(0.2)
    return False


def run():
    try:
        time.sleep(1)
        wait("window.pywebview && window.pywebview.api && typeof handleDrop === 'function'", 40)
        time.sleep(.5)
        out = os.path.join(work, 'out')
        js("document.getElementById('outdir').value = %s; document.querySelector('input[name=out][value=dir]').checked = true; null" % _json.dumps(out))
        check('「フォルダーのとき」の設定が、既定で「目次をつけて」', js("document.getElementById('folderMode').value"), 'index')
        js("(async () => { await api.add_paths(%s, null, 'pick'); await refresh(); })(); null" % _json.dumps([root])); time.sleep(1)
        check('フォルダーは、1 つの項目になる（種類: フォルダー）', js("Array.from(document.querySelectorAll('#list .row')).map(r => r.querySelector('.nm').textContent)"), ['入出金'])
        js("document.getElementById('btnGo').click(); null")
        check('変換が終わる', wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60), True)
        got = sorted(os.path.relpath(os.path.join(d, f), out).replace('\\', '/') for d, _, fs in os.walk(out) for f in fs)
        check('文書は平らに置かれ、同名のファイルは、場所で区別される（連番にならない）',
              [g for g in got if g.startswith('入出金_files/明細 (') and g.endswith('.txt.md')], ['入出金_files/明細 (01).txt.md', '入出金_files/明細 (12).txt.md'])
        check('最上位の目次がある', os.path.isfile(os.path.join(out, '入出金.md')) and os.path.isfile(os.path.join(out, '入出金_files', '請求書.md')), True)
        js("document.querySelector('#list .row').click(); null"); time.sleep(.8)
        check('結果の表示に、目次の内容（原本の列）が出る', js("document.body.innerText.includes('原本')"), True)
        # 「フォルダーを選ぶ...」: 複数のフォルダー（文書の種別ごと）を、まとめて選ぶ。選択画面だけを差し替える
        sub = [os.path.join(root, '請求書'), os.path.join(root, '明細書')]
        app.dialogs.pick_folders = lambda *a, **k: sub
        js("(async () => { await api.clear_items(); })(); null"); time.sleep(.5)
        js("document.getElementById('btnPickDir').click(); null"); time.sleep(1.2)
        check('複数のフォルダーを選ぶと、それぞれが、項目になる（親のフォルダーの目次は、作られない）', js("Array.from(document.querySelectorAll('#list .row .nm')).map(e => e.textContent)"), ['請求書', '明細書'])
        js("document.getElementById('btnGo').click(); null")
        check('それぞれの目次ができる', wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60), True)
        check('出力は、選んだフォルダーごと（親の目次は、ない）', (os.path.isfile(os.path.join(out, '請求書.md')), os.path.isfile(os.path.join(out, '明細書.md')), os.path.isfile(os.path.join(out, '入出金 (2).md'))), (True, True, False))
        # 設定を「1 つずつ」にすると、フォルダーの中のファイルが、個別の項目になる
        js("(async () => { await api.clear_items(); document.getElementById('folderMode').value = 'each'; document.getElementById('folderMode').dispatchEvent(new Event('change')); })(); null"); time.sleep(.8)
        js("(async () => { await api.add_paths(%s, 'each', 'pick'); await refresh(); })(); null" % _json.dumps([root])); time.sleep(1)
        check('「1 つずつ」では、中のファイルが、個別の項目になる', js("document.querySelectorAll('#list .row').length"), 4)
        check('設定が、覚えられる', api.get_prefs().get('folder_mode'), 'each')
        print('RESULT', sum(results), '/', len(results), flush=True)
    except Exception:
        import traceback; traceback.print_exc()
    os._exit(0)


threading.Thread(target=run, daemon=True).start()
webview.start()

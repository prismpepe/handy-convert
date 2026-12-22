"""実際の画面（Edge WebView2）で、文書の取り込み・変換・結果の表示を確かめる。

    .venv\Scripts\python tests\gui_check.py

設定の置き場所は一時フォルダーへ向ける（利用者の設定を書き換えない）。OS のダイアログは出さない。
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
import handy_core.nodialog  # noqa: F401  OS のダイアログを出さない
from test_convert import make_pdf, make_table_pdf, grid
import conftest

work = tempfile.mkdtemp(prefix='hc_work_')
api = app.Api()
w = webview.create_window('t', html=app.build_html(), js_api=api, width=1200, height=800, x=20, y=20)
api._window = w
results = []


def js(code):
    return w.evaluate_js(code)


def check(name, got, want):
    ok = got == want
    results.append(ok)
    print(('OK ' if ok else 'NG ') + name + ('' if ok else '\n    実際: %r\n    期待: %r' % (got, want)), flush=True)


def wait(code, timeout=60):
    t = time.time()
    while time.time() - t < timeout:
        try:
            if js(code):
                return True
        except Exception:
            pass
        time.sleep(.2)
    return False


def make_samples():
    d = os.path.join(work, 'src')
    os.makedirs(d)
    with open(os.path.join(d, 'a.html'), 'w', encoding='utf-8') as f:
        f.write('<html><body><nav>メニュー</nav><main><h1>見出し</h1><p>本文</p></main></body></html>')
    with open(os.path.join(d, 'b.csv'), 'w', encoding='utf-8') as f:
        f.write('名前,値\nあ,1\n')
    # 文字のある PDF（罫線のある表つき）と、画像だけの PDF
    def build(c):
        c.drawString(60, 790, "表の前の文です。")
        xs, ys = [60, 200, 340], [760, 730, 700]
        grid(c, xs, ys)
        for r, row in enumerate([["区分", "内容"], ["本則", "第1条"]]):
            for k, t in enumerate(row):
                c.drawString(xs[k] + 6, ys[r] - 20, t)
    make_table_pdf(os.path.join(d, 'c.pdf'), build)
    png = os.path.join(work, 'x.png')
    open(png, 'wb').write(conftest.png_bytes())
    make_pdf(os.path.join(d, 'scan.pdf'), [[]], image=png)
    with open(os.path.join(d, 'memo.xyz'), 'w') as f:
        f.write('x')
    # 添付つきのメール（スキャン PDF と、実行形式）
    from email.message import EmailMessage
    m = EmailMessage()
    m['From'] = '山田 太郎 <yamada@example.com>'; m['To'] = 'team@example.com'
    m['Subject'] = '見積書をお送りします'; m['Date'] = 'Mon, 14 Dec 2026 10:00:00 +0900'
    m.set_content('お世話になっております。\n見積書を添付します。\n')
    m.add_attachment(open(os.path.join(d, 'scan.pdf'), 'rb').read(), maintype='application', subtype='pdf', filename='見積書(スキャン).pdf')
    m.add_attachment(b'MZ', maintype='application', subtype='octet-stream', filename='setup.exe')
    os.makedirs(os.path.join(work, 'mail'))              # 他の検査の件数に混ざらないよう、別の場所に置く
    with open(os.path.join(work, 'mail', 'mail.eml'), 'wb') as f:
        f.write(m.as_bytes())
    import msgbuilder                                    # Outlook の .msg（組み立てた見本）
    with open(os.path.join(work, 'mail', 'outlook.msg'), 'wb') as f:
        f.write(msgbuilder.make_msg(subject='日程の調整', body='ご都合をお知らせください。\r\n',
                                    attachments=[{'name': '候補日.xlsx', 'data': b'PK\x03\x04xlsx', 'ctype': 'application/vnd.ms-excel'},
                                                 {'name': 'run.exe', 'data': b'MZ'}]))
    return d


def run():
    time.sleep(1)
    if not wait("window.pywebview && window.pywebview.api && document.getElementById('list') && typeof handleDrop === 'function'", 40):
        print('画面が起動しませんでした')
        results.append(False)
        w.destroy()
        return
    time.sleep(.5)
    src = make_samples()

    # ---- 起動直後 ----
    check('起動直後: 使い方が出ていて、変換ボタンは押せない',
          (js("!document.getElementById('welcome').hidden"), js("document.getElementById('btnGo').disabled")), (True, True))
    check('対応形式が、画面に出ている', js("document.getElementById('kinds').textContent.includes('.pdf')"), True)

    # ---- ドロップ（フォルダーごと）。対応外は取り込まず、知らせる ----
    js("document.getElementById('tabDrop').click(); null"); time.sleep(.3)             # ドロップは「ドロップ」タブで受ける
    js("document.getElementById('folderMode').value = 'each'; null")       # 「中のファイルを 1 つずつ」の設定で（フォルダーを目次つきで変換する動きは、gui_check_folder.py）
    js("handleDrop(%s); null" % _json.dumps([src]))
    time.sleep(.8)
    names = js("Array.from(document.querySelectorAll('#list .row .nm')).map(e => e.textContent)")
    check('フォルダーのドロップで、対応する文書だけが並ぶ（対応外の .xyz は入らない）',
          sorted(names), ['a.html', 'b.csv', 'c.pdf', 'scan.pdf'])
    check('変換ボタンが押せるようになる', js("document.getElementById('btnGo').disabled"), False)
    # 同じものをもう一度ドロップしても、二重に入らない
    js("handleDrop(%s); null" % _json.dumps([os.path.join(src, 'a.html')]))
    time.sleep(.5)
    check('同じファイルをもう一度ドロップしても、重複しない', js("document.querySelectorAll('#list .row').length"), 4)
    # 対応外のファイルだけをドロップすると、知らせる
    js("handleDrop(%s); null" % _json.dumps([os.path.join(src, 'memo.xyz')]))
    time.sleep(.5)
    check('対応外だけのドロップは、取り込めなかったと知らせる', js("document.getElementById('status').textContent.includes('取り込めなかった')"), True)
    check('　その知らせは警告の色', js("document.getElementById('status').className"), 'warn')

    # ---- 保存先を指定して変換 ----
    out = os.path.join(work, 'out')
    js("document.getElementById('outdir').value = %s; document.querySelector('input[name=out][value=dir]').checked = true; null" % _json.dumps(out))
    js("document.getElementById('btnGo').click(); null")
    ok = wait("document.getElementById('status').textContent.includes('変換が終わりました')", 90)
    check('変換が終わった', ok, True)
    st = js("Array.from(document.querySelectorAll('#list .row')).map(r => r.querySelector('.nm').textContent + ':' + r.querySelector('.st').textContent)")
    check('各文書の状態（PDF は表つきで完了・注意、スキャン PDF は失敗）', sorted(st),
          sorted(['a.html:完了・注意', 'b.csv:完了・注意', 'c.pdf:完了・注意', 'scan.pdf:失敗']))
    check('終わりの知らせに、失敗の件数が出て、警告の色になる',
          (js("document.getElementById('status').textContent.includes('失敗 1 件')"), js("document.getElementById('status').className")), (True, 'warn'))
    check('書き出されたファイル', sorted(os.listdir(out)), ['a.md', 'b.md', 'c.md'])
    check('本文は、元の文書どおり', open(os.path.join(out, 'c.md'), encoding='utf-8').read().count('| 区分 | 内容 |'), 1)

    # ---- 結果の表示 ----
    def select(name):
        js("Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === %r).click(); null" % name)
        time.sleep(.6)
    select('c.pdf')
    check('PDF を選ぶと、Markdown が出る', js("document.getElementById('preview').value.includes('| 区分 | 内容 |')"), True)
    check('注意が、件数つきで出る', js("document.querySelector('#notes .note.warn h3').textContent.startsWith('注意 ')"), True)
    check('注意に、表の復元の知らせが入る', js("document.getElementById('notes').textContent.includes('罫線のある表 1 個')"), True)
    check('出力先が出る', js("document.getElementById('outpath').textContent.includes('c.md')"), True)
    select('scan.pdf')
    check('スキャン PDF は、失敗の理由を出し、OCR が要ると分かる',
          js("document.querySelector('#notes .note.err').textContent.includes('OCR')"), True)
    check('　失敗のときは、コピー・開くボタンが押せない', js("document.getElementById('btnCopy').disabled && document.getElementById('btnOpen').disabled"), True)
    check('　プレビューは空', js("document.getElementById('preview').value"), '')
    select('a.html')
    check('HTML: 全体を変換した知らせ（本文だけの案内つき）', js("document.getElementById('notes').textContent.includes('本文だけ')"), True)
    check('HTML: nav も入っている（本文だけにしていない）', js("document.getElementById('preview').value.includes('メニュー')"), True)

    js("document.getElementById('tabFiles').click(); document.querySelector('input[name=out][value=dir]').checked = true; null"); time.sleep(.3)      # ここから先は「ファイル・フォルダー」タブ（選んだものには、原本リンクが付く）
    # ---- 同名があるとき: 別名で保存 → 上書き → 飛ばす ----
    def rerun(exists, main_only=False):
        js("document.getElementById('exists').value = %r; document.getElementById('mainOnly').checked = %s; null" % (exists, 'true' if main_only else 'false'))
        js("(async () => { await api.clear_items(); await api.add_paths(%s); await refresh(); document.getElementById('btnGo').click(); })(); null" % _json.dumps([os.path.join(src, 'a.html'), os.path.join(src, 'c.pdf')]))
        wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60)
        time.sleep(.5)
    js("document.getElementById('status').textContent = ''; null")
    rerun('rename')
    check('別名で保存: 「名前 (2)」になり、元は消えない',
          sorted(f for f in os.listdir(out) if f.endswith('.md')), ['a (2).md', 'a.md', 'b.md', 'c (2).md', 'c.md'])
    js("document.getElementById('status').textContent = ''; null")
    rerun('skip')
    check('飛ばす: 増えない・状態が「飛ばした」',
          (len([f for f in os.listdir(out) if f.endswith('.md')]), js("Array.from(document.querySelectorAll('#list .st')).map(e => e.textContent).join()")),
          (5, '飛ばした,飛ばした'))
    js("document.getElementById('status').textContent = ''; null")
    rerun('overwrite', main_only=True)
    check('上書き＋本文だけ: 件数は増えず、nav が消える',
          (len([f for f in os.listdir(out) if f.endswith('.md')]), 'メニュー' in open(os.path.join(out, 'a.md'), encoding='utf-8').read()), (5, False))

    head = open(os.path.join(out, 'a.md'), encoding='utf-8').read()[:400]
    check('出典: 変換した Markdown の先頭に、出典（元の名前・フルパス・種類）のコメントがある',
          (head.startswith('<!-- Handy Convert 出典'), 'source: a.html' in head, 'path: ' in head, 'type: HTML' in head), (True, True, True, True))
    check('出典: 「元のフルパスを書かない」は、既定ではオフ', js("document.getElementById('srcNoPath').checked"), False)
    # 「ドロップ」タブで足したものには、原本リンクも出典の元のパスも書かない
    n_pick = js("document.querySelectorAll('#list .row').length")
    js("document.getElementById('tabDrop').click(); null"); time.sleep(.4)
    check('「ドロップ」タブ: 保存先は指定のフォルダーだけで、リンクの設定は隠れる', (js("document.getElementById('outSameLbl').hidden"), js("Array.from(document.querySelectorAll('.pickonly')).every(e => e.hidden)")), (True, True))
    check('「ドロップ」タブにも、「一覧を空にする」ボタンが見える', js("document.getElementById('btnClear').offsetParent !== null"), True)
    js("document.getElementById('btnClear').click(); null"); time.sleep(.3)
    js("(async () => { await api.add_paths(%s, 'each', 'drop'); await refresh(); })(); null" % _json.dumps([os.path.join(src, 'a.html')])); time.sleep(.6)
    js("document.getElementById('btnGo').click(); null"); wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60); time.sleep(.5)
    head2 = open(os.path.join(out, 'a.md'), encoding='utf-8').read()[:400]
    check('ドロップのタブ: 出典に元のパスを書かず、原本リンクも付けない', ('source: a.html' in head2, 'path: ' in head2, '原本:' in head2), (True, False, False))
    js("document.getElementById('tabFiles').click(); null"); time.sleep(.3)
    check('「ファイル・フォルダー」タブに戻ると、ドロップの分は並ばない', js("document.querySelectorAll('#list .row').length"), n_pick)
    js("handleDrop(%s); null" % _json.dumps([os.path.join(src, 'a.html')])); time.sleep(.4)
    check('「ファイル・フォルダー」タブでのドロップは、受け付けず、案内が出る', (js("document.querySelectorAll('#list .row').length"), js("document.getElementById('status').textContent.includes('「ドロップ」タブ')")), (n_pick, True))

    # ---- 元が .md: 元と同じ場所に「上書きする」でも、元は壊さず「名前.md.md」に書く ----
    same = os.path.join(work, 'same'); os.makedirs(same, exist_ok=True)
    orig_md = os.path.join(same, 'メモ.md'); open(orig_md, 'w', encoding='utf-8', newline='').write('# 題\n\n* 一\n')
    js("document.querySelector('input[name=out][value=same]').checked = true; document.getElementById('exists').value = 'overwrite'; null")
    js("(async () => { await api.clear_items(); await api.add_paths(%s); await refresh(); document.getElementById('btnGo').click(); })(); null" % _json.dumps([orig_md]))
    wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60)
    time.sleep(.5)
    check('元が .md（元の場所・上書き）: 元はそのまま、「メモ.md.md」ができる',
          (open(orig_md, encoding='utf-8', newline='').read(), os.path.exists(orig_md + '.md')), ('# 題\n\n* 一\n', True))
    js("document.querySelector('input[name=out][value=dir]').checked = true; null")

    # ---- メール（.eml）: 添付の原本を取り出す／取り出さない ----
    def mail_run(extract, name='mail.eml'):
        js("document.getElementById('attachments').checked = %s; null" % ('true' if extract else 'false'))
        js("(async () => { await api.clear_items(); await api.add_paths(%s); await refresh(); document.getElementById('btnGo').click(); })(); null" % _json.dumps([os.path.join(work, 'mail', name)]))
        wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60)
        time.sleep(.5)
    js("document.getElementById('status').textContent = ''; null")
    mail_run(True)
    att = os.path.join(out, 'mail_attachments')
    check('メール: 添付の原本が取り出され、実行形式は取り出されない',
          (sorted(os.listdir(att)) if os.path.isdir(att) else None), ['見積書(スキャン).pdf'])
    md = open(os.path.join(out, 'mail.md'), encoding='utf-8').read()
    check('メール: Markdown に件名・差出人・添付のリンク・本文が入る',
          ('# 見積書をお送りします' in md, '山田 太郎 (yamada@example.com)' in md, '[見積書(スキャン).pdf](<mail_attachments/見積書(スキャン).pdf>)' in md, '見積書を添付します。' in md),
          (True, True, True, True))
    check('メール: 画面に、種類と添付の件数・実行形式の注意が出る',
          (js("document.querySelector('#list .row').textContent.includes('メール')"), js("document.getElementById('outpath').textContent.includes('添付・zip の中身 1 件')"),
           js("document.getElementById('notes').textContent.includes('setup.exe')")), (True, True, True))
    js("document.getElementById('status').textContent = ''; null")
    import shutil
    shutil.rmtree(att)                                   # 前回の取り出し結果を消してから比べる
    mail_run(False)
    check('メール: 「取り出す」を外すと、取り出さず、一覧に名前だけ残る',
          (os.path.isdir(att), '取り出していません' in open(os.path.join(out, 'mail.md'), encoding='utf-8').read()), (False, True))
    js("document.getElementById('status').textContent = ''; null")
    mail_run(True, 'outlook.msg')
    att2 = os.path.join(out, 'outlook_attachments')
    check('メール(.msg): 添付の原本が取り出され、実行形式は取り出されない',
          (sorted(os.listdir(att2)) if os.path.isdir(att2) else None), ['候補日.xlsx'])
    md2 = open(os.path.join(out, 'outlook.md'), encoding='utf-8').read()
    check('メール(.msg): 件名・差出人・添付・本文が Markdown に入り、画面に「メール」と出る',
          ('# 日程の調整' in md2, '山田 太郎 (yamada@example.com)' in md2, '候補日.xlsx' in md2, 'ご都合をお知らせください。' in md2,
           js("document.querySelector('#list .row').textContent.includes('メール')")), (True,) * 5)
    check('メール: 「書式つき（HTML）の本文を使う」は、既定でオン', js("document.getElementById('mailHtml').checked"), True)
    check('添付・zip: 既定は「添付は Markdown にしない」「2 段」「原本は変換できなかったものだけ」',
          (js("document.getElementById('mailAttachMd').checked"), js("document.getElementById('archiveDepth').value"), js("document.getElementById('archiveOriginals').checked")), (False, '2', False))

    # ---- zip を入力にする／メールの添付を Markdown にする ----
    import zipfile
    zp = os.path.join(work, '資料一式.zip')
    with zipfile.ZipFile(zp, 'w') as zf:
        zf.writestr('議事/メモ.txt', '会議のメモです。'.encode('utf-8'))
        zf.writestr('図面.dwg', b'DWG')
        zf.writestr('setup.exe', b'MZ')
    js("document.getElementById('status').textContent = ''; null")
    js("(async () => { await api.clear_items(); await api.add_paths(%s); await refresh(); document.getElementById('btnGo').click(); })(); null" % _json.dumps([zp]))
    wait("document.getElementById('status').textContent.includes('変換が終わりました')", 60)
    time.sleep(.5)
    zmd = open(os.path.join(out, '資料一式.md'), encoding='utf-8').read()
    check('zip: 目次の .md ができ、中身の変換結果が「…_files」に入る',
          ('# 資料一式.zip' in zmd, '資料一式_files/議事/メモ.txt.md' in zmd, os.path.isfile(os.path.join(out, '資料一式_files', '議事', 'メモ.txt.md')),
           os.path.isfile(os.path.join(out, '資料一式_files', '図面.dwg')), os.path.exists(os.path.join(out, '資料一式_files', 'setup.exe'))), (True, True, True, True, False))
    check('zip: 画面に「zip」と、取り出した件数が出る', (js("document.querySelector('#list .row').textContent.includes('zip')"),
          js("document.getElementById('outpath').textContent.includes('_files')")), (True, True))
    js("document.getElementById('status').textContent = ''; null")
    js("document.getElementById('mailAttachMd').checked = true; document.getElementById('mailAttachMd').dispatchEvent(new Event('change')); null")
    mail_run(True)
    check('メール: 「添付も Markdown にする」を入れると、添付の変換結果（または原本のまま残した注意）が出る',
          ('Markdown' in open(os.path.join(out, 'mail.md'), encoding='utf-8').read() or '変換できません' in open(os.path.join(out, 'mail.md'), encoding='utf-8').read()), True)
    js("document.getElementById('mailAttachMd').checked = false; document.getElementById('mailAttachMd').dispatchEvent(new Event('change')); null")
    js("document.getElementById('attachments').checked = true; null")
    js("(async () => { await api.clear_items(); await api.add_paths(%s); await refresh(); })(); null" % _json.dumps([os.path.join(src, 'a.html'), os.path.join(src, 'c.pdf')]))
    time.sleep(.5)                                       # 次の検査のために、一覧を元の 2 件に戻す

    # ---- 項目を外す・一覧を空にする ----
    js("document.querySelector('#list .row .x').click(); null")
    time.sleep(.6)
    check('✕ で、その文書だけが外れる', js("document.querySelectorAll('#list .row').length"), 1)
    js("document.getElementById('btnClear').click(); null")
    time.sleep(.5)
    check('一覧を空にすると、使い方に戻る', (js("document.querySelectorAll('#list .row').length"), js("document.getElementById('welcome').hidden")), (0, False))

    # ---- 数千件を一度に（メールの大量ドロップ）。一覧の表示と、変換中の更新が、重くならない ----
    big = os.path.join(work, 'big'); os.makedirs(big)
    for k in range(3000):
        with open(os.path.join(big, 'メール%04d.txt' % k), 'w', encoding='utf-8') as f:
            f.write('本文 %d\n' % k)
    js("document.getElementById('tabDrop').click(); document.getElementById('btnClear').click(); document.getElementById('folderMode').value = 'each'; null"); time.sleep(.5)
    t0 = time.time()
    js("handleDrop(%s); null" % _json.dumps([big]))
    wait("document.querySelectorAll('#list .row').length >= 3000", 60)
    check('3000 件のフォルダーを落とすと、3000 件が並ぶ（%.1f 秒）' % (time.time() - t0), js("document.querySelectorAll('#list .row').length"), 3000)
    check('その時間は 10 秒以内', time.time() - t0 < 10, True)
    js("document.querySelector('input[name=out][value=dir]').checked = true; document.getElementById('outdir').value = %s; null" % _json.dumps(os.path.join(work, 'bigout')))
    t0 = time.time()
    js("document.getElementById('btnGo').click(); null")
    wait("document.getElementById('status').textContent.includes('変換が終わりました')", 120)
    check('3000 件の変換が終わる（%.1f 秒）' % (time.time() - t0), js("document.getElementById('status').textContent.includes('完了 3000 件')"), True)
    check('3000 件の変換が 60 秒以内', time.time() - t0 < 60, True)
    js("document.getElementById('btnClear').click(); document.getElementById('tabFiles').click(); null"); time.sleep(.5)

    # ---- 設定の出し分け（一覧にある種類の設定だけを出す）----
    def groups():
        return js("Array.from(document.querySelectorAll('.grp')).filter(g => !g.hidden).map(g => g.dataset.g).sort().join(',')")
    js("document.getElementById('tabFiles').click(); document.getElementById('btnClear').click(); document.getElementById('mainOnly').checked = false; null"); time.sleep(.5)
    check('一覧が空: 種類別の設定は隠れ、開くリンクだけが出る', (groups(), js("!document.getElementById('gToggle').hidden")), ('', True))
    js("document.getElementById('gToggleLink').click(); null"); time.sleep(.2)
    check('開くと、すべての種類の設定が出る', groups(), 'folder,html,mail,zip')
    js("document.getElementById('gToggleLink').click(); null"); time.sleep(.2)
    mix = os.path.join(work, 'mix'); os.makedirs(os.path.join(mix, 'sub'), exist_ok=True)
    for n in ('x.eml', os.path.join('sub', 'y.msg'), 'z.zip'):
        open(os.path.join(mix, n), 'wb').write(b'x')
    js("(async () => { await api.add_paths(%s, 'index', 'pick'); await refresh(); })(); null" % _json.dumps([mix])); time.sleep(.8)
    check('メールと zip の入ったフォルダー: フォルダー・メール・zip の設定が出る（HTML は出ない）', groups(), 'folder,mail,zip')
    check('　見出しに件数が付く', js("document.querySelector('#gMail .gn').textContent"), '（2 件）')
    js("document.getElementById('mainOnly').checked = true; document.getElementById('mainOnly').dispatchEvent(new Event('change')); null"); time.sleep(.3)
    check('隠れている HTML の設定が初期値と違うと、薄い 1 行で知らせる', js("!document.getElementById('gHidden').hidden && document.getElementById('gHiddenLink').textContent.includes('HTML＝本文だけにする')"), True)
    js("document.getElementById('mainOnly').checked = false; document.getElementById('mainOnly').dispatchEvent(new Event('change')); document.getElementById('btnClear').click(); null"); time.sleep(.4)
    js("document.getElementById('folderMode').value = 'index'; document.getElementById('folderMode').dispatchEvent(new Event('change')); null"); time.sleep(.3)      # 前の試験が「1 つずつ」にしたままなので、初期値に戻す
    check('初期値のままなら、知らせは出ない', js("document.getElementById('gHidden').hidden"), True)
    js("document.getElementById('mainOnly').checked = true; document.getElementById('mainOnly').dispatchEvent(new Event('change')); null"); time.sleep(.3)      # 後の「設定の保存」の確認のために、元に戻して保存する

    # ---- 設定の保存 ----
    prefs = api.get_prefs()
    check('設定が保存される（保存先・同名の扱い・本文だけ）', (prefs.get('exists'), prefs.get('main_only'), prefs.get('out_mode')), ('overwrite', True, 'dir'))

    # ---- クリップボードから変換（別の画面。Ctrl+V はその画面でだけ受ける）----
    PASTE_HTML = """(() => { const dt = new DataTransfer();
        dt.setData('text/plain', '手順\\n一つ目\\n二つ目');
        dt.setData('text/html', '<h2>手順</h2><ul><li>一つ目</li><li>二つ目</li></ul>');
        document.body.dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true})); })(); null"""
    check('画面: 起動時は「ファイルから変換」だけが見える',
          (js("document.getElementById('main').hidden"), js("document.getElementById('mainPaste').hidden"),
           js("document.getElementById('tabFiles').classList.contains('sel')")), (False, True, True))
    js(PASTE_HTML); time.sleep(.8)
    check('画面: ファイル変換の画面では、Ctrl+V しても何も起きない',
          (js("document.getElementById('pasteOut').value"), js("document.getElementById('mainPaste').hidden")), ('', True))
    js("document.getElementById('tabPaste').click(); null")
    check('画面: 「クリップボードから変換」へ切り替わる（選択中は色で分かる）',
          (js("document.getElementById('main').hidden"), js("document.getElementById('mainPaste').hidden"),
           js("document.getElementById('tabPaste').classList.contains('sel')"),
           js("document.getElementById('tabFiles').classList.contains('sel')")), (True, False, True, False))
    js(PASTE_HTML)
    wait("document.getElementById('pasteOut').value.length > 0", 15)
    check('貼り付け: 画面のどこでも Ctrl+V → HTML から Markdown（既定ではクリップボードを書き換えない）',
          (js("document.getElementById('pasteOut').value"),
           js("document.getElementById('pasteInfo').textContent.includes('書き換えていません')")),
          ('## 手順\n\n- 一つ目\n- 二つ目\n', True))
    js("""(() => { const dt = new DataTransfer();
        dt.setData('text/plain', '* 一\\n・二\\n');
        dt.setData('text/html', '<div><span>* 一</span></div>');
        document.getElementById('pasteIn').dispatchEvent(new ClipboardEvent('paste', {clipboardData: dt, bubbles: true, cancelable: true})); })(); null""")
    wait("document.getElementById('pasteOut').value.startsWith('- 一')", 15)
    check('貼り付け: Markdown の文字は記号をそろえる（枠への貼り付け）',
          js("document.getElementById('pasteOut').value"), '- 一\n- 二\n')
    check('貼り付け: 結果が出たら「保存」「コピー」が押せる（OS のダイアログは開かない）',
          (js("document.getElementById('btnPasteSave').disabled"), js("document.getElementById('btnPasteCopy').disabled"),
           js("document.getElementById('btnPasteCopy').textContent")), (False, False, 'Markdown をコピー'))
    check('貼り付け: 保存前は「開く」が押せず、保存後に押せ、内容を作り直すとまた押せない',
          (js("document.getElementById('btnPasteOpen').disabled"),
           js("setSaved('C:/x/a.md'); !document.getElementById('btnPasteOpen').disabled && !document.getElementById('btnPasteReveal').disabled"),
           (js("runPaste(); null"), time.sleep(1.5), js("document.getElementById('btnPasteOpen').disabled"))[2]),
          (True, True, True))
    js("(() => { const t = document.getElementById('pasteTitle'); t.value = '理事会メモ'; t.dispatchEvent(new Event('input')); })(); null")
    wait("document.getElementById('pasteOut').value.startsWith('# 理事会メモ')", 15)
    check('貼り付け: 表題を入れると先頭に見出しが付く',
          js("document.getElementById('pasteOut').value"), '# 理事会メモ\n\n- 一\n- 二\n')
    js("document.getElementById('pasteTitle').value = ''; null")
    js("(() => { const c = document.getElementById('pasteAuto'); c.checked = true; c.dispatchEvent(new Event('change')); runPaste(); })(); null")
    wait("document.getElementById('pasteInfo').textContent.includes('コピーしました')", 15)
    check('貼り付け: 自動コピーを選んだときだけコピーする', js("document.getElementById('pasteInfo').textContent.includes('クリップボードにコピーしました')"), True)
    js("(() => { const c = document.getElementById('pasteAuto'); c.checked = false; c.dispatchEvent(new Event('change')); })(); null")
    js("document.getElementById('pasteTitle').value = '消える表題'; document.getElementById('btnPasteClear').click(); null")
    check('貼り付け: 「クリア」で結果・表題が空になり、ボタンも押せなくなる（設定は残る）',
          (js("document.getElementById('pasteOut').value"), js("document.getElementById('pasteTitle').value"),
           js("document.getElementById('btnPasteCopy').disabled && document.getElementById('btnPasteSave').disabled"),
           js("document.getElementById('pasteBullets').checked")), ('', '', True, True))
    js(PASTE_HTML); wait("document.getElementById('pasteOut').value.length > 0", 15)
    check('貼り付け: クリア後にもう一度貼り付けられる', js("document.getElementById('pasteOut').value.startsWith('## 手順')"), True)
    js("document.getElementById('tabFiles').click(); null")

    # ---- このアプリについて ----
    js("document.getElementById('btnAbout').click(); null")
    time.sleep(.6)
    check('このアプリについて: バージョンとライセンスの一覧', (js("document.getElementById('aboutTitle').textContent.includes('v0.5.0')"),
          js("document.getElementById('notices').textContent.length > 50")), (True, True))
    check('このアプリについて: ビルドの日付が出る', js("/ビルド: (開発中|\\d{4}-\\d{2}-\\d{2} \\d{2}:\\d{2})/.test(document.getElementById('aboutTitle').textContent)"), True)
    # ---- ログのオン・オフ（「このアプリについて」の中）----
    def ask(expr):
        """Promise を返す API を呼んで、結果を取る（evaluate_js は Promise を待たない）。"""
        js("window.__r = undefined; (%s).then(r => { window.__r = r; }); null" % expr)
        wait("window.__r !== undefined", 10)
        return js("window.__r")

    check('ログ: 既定はオンで、チェックに出ている', js("document.getElementById('logOn').checked"), True)
    js("(() => { const c = document.getElementById('logOn'); c.checked = false; c.dispatchEvent(new Event('change')); })(); null")
    wait("document.getElementById('status').textContent.includes('オフにしました')", 10)
    check('ログ: オフにすると、動作の記録が止まり、設定にも保存される',
          (ask("api.log_info().then(r => r.on)"), ask("api.get_prefs().then(r => r.log)")), (False, False))
    js("(() => { const c = document.getElementById('logOn'); c.checked = true; c.dispatchEvent(new Event('change')); })(); null")
    wait("document.getElementById('status').textContent.includes('オンにしました')", 10)
    check('ログ: オンに戻すと、動作の記録が再開する', ask("api.log_info().then(r => r.on)"), True)
    w.destroy()


t = threading.Thread(target=run, daemon=True)
t.start()
webview.start()
print('\nRESULT %d / %d' % (sum(results), len(results)))
sys.exit(0 if results and all(results) else 1)

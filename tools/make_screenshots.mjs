// README 用の画面写真を撮る（python handy_convert.py を、一時の設定フォルダーで動かす）。
//   node tools/make_screenshots.mjs        → docs/images/HandyConvert-*.png
// WebView2 の遠隔デバッグ（CDP）で操作する。利用者自身の設定（%APPDATA%）には触れない。終わったら、子プロセスごと止める。
import { spawn, execSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, mkdirSync, rmSync, existsSync, readdirSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const root = 'F:/@develop_by_AI/Claude/HandyConvert';
const PORT = 9374;
const tmp = mkdtempSync(join(tmpdir(), 'hcshot_'));
const samples = 'F:/Handy Convert 見本'; const outDir = 'F:/Handy Convert 変換結果';   // 画面に写るので、利用者名の入るパスにしない
if (existsSync(samples) || existsSync(outDir)) throw new Error('見本か出力のフォルダーが、すでにあります');
execSync(`"${root}/.venv/Scripts/python.exe" "${root}/tools/make_samples.py" "${samples}"`, { stdio: 'inherit' });
const out = join(root, 'docs', 'images'); mkdirSync(out, { recursive: true });
const env = { ...process.env, APPDATA: tmp, PYTHONIOENCODING: 'utf-8', WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS: `--remote-debugging-port=${PORT}` };
const proc = spawn(`${root}/.venv/Scripts/python.exe`, ['handy_convert.py'], { cwd: root, env, stdio: 'ignore' });
const sleep = ms => new Promise(r => setTimeout(r, ms));
const stop = () => { try { execSync(`taskkill /PID ${proc.pid} /T /F`, { stdio: 'ignore' }); } catch { } };
let page = null;
for (let i = 0; i < 60 && !page; i++) { await sleep(500); try { page = (await (await fetch(`http://127.0.0.1:${PORT}/json`)).json()).find(p => p.type === 'page'); } catch { } }
if (!page) { stop(); throw new Error('アプリに接続できません'); }
const ws = new WebSocket(page.webSocketDebuggerUrl);
await new Promise(r => ws.addEventListener('open', r));
let id = 0; const wait = new Map();
ws.addEventListener('message', e => { const m = JSON.parse(e.data); if (m.id && wait.has(m.id)) { wait.get(m.id)(m); wait.delete(m.id); } });
const send = (method, params = {}) => new Promise(r => { const i = ++id; wait.set(i, r); ws.send(JSON.stringify({ id: i, method, params })); });
const ev = async expr => (await send('Runtime.evaluate', { expression: expr, returnByValue: true, awaitPromise: true })).result.result.value;
const until = async (expr, s = 30) => { for (let i = 0; i < s * 4; i++) { if (await ev(expr)) return true; await sleep(250); } return false; };
const shot = async name => { const r = await send('Page.captureScreenshot', { format: 'png' }); writeFileSync(join(out, `HandyConvert-${name}.png`), Buffer.from(r.result.data, 'base64')); console.log('撮影:', name); };
try {
  await send('Emulation.setDeviceMetricsOverride', { width: 1200, height: 760, deviceScaleFactor: 1, mobile: false });
  if (!await until(`!!(window.pywebview && window.pywebview.api && document.getElementById('list'))`)) throw new Error('画面が起動しません');
  await sleep(500);
  const pick = async name => { if (!await ev(`!!Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === ${JSON.stringify(name)})`)) throw new Error('一覧にありません: ' + name); await ev(`Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === ${JSON.stringify(name)}).click()`); await sleep(700); await ev(`(document.querySelector('#list .row.sel') || document.body).scrollIntoView({ block: 'nearest' })`); await sleep(250); };
  // ---- ファイルから変換 ----
  await shot('start');
  await ev(`(async () => { await api.add_paths(${JSON.stringify(readdirSync(samples).map(n => join(samples, n)).filter(p => statSync(p).isFile()))}); await refresh(); document.getElementById('outdir').value = ${JSON.stringify(outDir)}; document.querySelector('input[name=out][value=dir]').checked = true; })()`);
  await sleep(300);
  await ev(`document.getElementById('btnGo').click()`);
  if (!await until(`document.getElementById('status').textContent.includes('変換が終わりました')`, 120)) throw new Error('変換が終わりません');
  await sleep(500);
  await pick('負担額.pdf'); await shot('result');
  await pick('議事録.docx'); await shot('docx');
  await pick('AIの回答.md'); await shot('bullets');
  if (await ev(`!!Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === '旧形式の収支表.xls')`)) { await pick('旧形式の収支表.xls'); await shot('legacy'); }
  await pick('見積の依頼.msg'); await shot('mail');
  await pick('管理組合の資料.zip'); await shot('zip');
  await pick('スキャン.pdf'); await shot('ocr');
  // ---- クリップボードから変換 ----
  await ev(`document.getElementById('tabPaste').click()`); await sleep(400);
  await ev(`document.activeElement && document.activeElement.blur()`); await sleep(200);
  await shot('clipboard-start');
  await ev(`(() => { const dt = new DataTransfer();
    dt.setData('text/plain', '点検の手順\\n事前に住民へ周知する\\n当日は立ち会う\\n結果を掲示する');
    dt.setData('text/html', '<h2>点検の手順</h2><ul><li>事前に住民へ周知する</li><li>当日は立ち会う</li><li><b>結果</b>を掲示する</li></ul>');
    document.getElementById('pasteTitle').value = '共用部の点検';
    document.body.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); })()`);
  await until(`document.getElementById('pasteOut').value.length > 0`, 15); await sleep(600);
  await ev(`document.activeElement && document.activeElement.blur()`); await sleep(200);
  await shot('clipboard-result');
} finally { stop(); if (outDir.startsWith('F:/Handy Convert') && existsSync(outDir)) rmSync(outDir, { recursive: true, force: true }); await sleep(500); rmSync(samples, { recursive: true, force: true }); }

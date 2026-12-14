// README 用の画面写真を撮る（python handy_convert.py を、一時の設定フォルダーで動かす）。
//   node tools/make_screenshots.mjs        → docs/images/HandyConvert-*.png
// WebView2 の遠隔デバッグ（CDP）で操作する。利用者自身の設定（%APPDATA%）には触れない。終わったら、子プロセスごと止める。
import { spawn, execSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, mkdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const root = 'F:/@develop_by_AI/Claude/HandyConvert';
const PORT = 9374;
const tmp = mkdtempSync(join(tmpdir(), 'hcshot_'));
const samples = join(tmp, '見本'); const outDir = join(tmp, '出力');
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
  await shot('start');
  await ev(`(async () => { await api.add_paths(${JSON.stringify([samples])}); await refresh(); document.getElementById('outdir').value = ${JSON.stringify(outDir)}; document.querySelector('input[name=out][value=dir]').checked = true; })()`);
  await sleep(300);
  await ev(`document.getElementById('btnGo').click()`);
  if (!await until(`document.getElementById('status').textContent.includes('変換が終わりました')`, 90)) throw new Error('変換が終わりません');
  await sleep(500);
  await ev(`Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === '負担額.pdf').click()`);
  await sleep(700);
  await shot('result');
  await ev(`Array.from(document.querySelectorAll('#list .row')).find(r => r.querySelector('.nm').textContent === 'スキャン.pdf').click()`);
  await sleep(700);
  await shot('ocr');
} finally { stop(); }

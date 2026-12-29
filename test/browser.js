// Opens the real pane in headless Chrome, with a stand-in for Office.js. No package needed: Node speaks
// to Chrome over a WebSocket. `run` takes the place of Claude, so a test decides which steps arrive.
// With `url`, the pane comes from a server that already runs.
import { createServer } from 'node:http';
import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { makeHandler } from '../src/server.js';

export const chromePath = [
  process.env.CHROME_PATH,
  '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  '/usr/bin/google-chrome',
  '/usr/bin/chromium',
].find((p) => p && existsSync(p));

const fake = ['./fake-powerpoint.js', './fake-word.js'].map((f) => readFileSync(new URL(f, import.meta.url), 'utf8')).join('\n');

export async function openPane({ url, run, host = 'PowerPoint', files = [], version = 10, setup = '', width = 340, height = 720, dark = false, render }) {
  const profile = mkdtempSync(join(tmpdir(), 'pane-'));
  const server = createServer();
  if (!url) {
    await new Promise((r) => server.listen(0, '127.0.0.1', r));
    const { port } = server.address();
    server.on('request', makeHandler({ port, run, chats: join(profile, 'chats') }));
    url = `http://localhost:${port}/`;
  }

  const chrome = spawn(chromePath, ['--headless=new', '--remote-debugging-port=0', '--no-first-run', '--disable-gpu', '--ignore-certificate-errors', `--user-data-dir=${profile}`, 'about:blank'], { stdio: ['ignore', 'ignore', 'pipe'] });
  const gone = new Promise((r) => chrome.once('exit', r));
  const debugPort = await new Promise((resolve, reject) => {
    let out = '';
    chrome.stderr.on('data', (d) => { out += d; const m = out.match(/127\.0\.0\.1:(\d+)/); if (m) resolve(m[1]); });
    chrome.once('exit', () => reject(new Error(`Chrome did not start: ${out.slice(0, 500)}`)));
  });
  const page = (await (await fetch(`http://127.0.0.1:${debugPort}/json`)).json()).find((t) => t.type === 'page');
  const socket = new WebSocket(page.webSocketDebuggerUrl);
  await new Promise((r) => { socket.onopen = r; });

  let n = 0;
  const waiting = new Map();
  const problems = []; // uncaught errors and blocked requests
  const cdp = (method, params = {}) => new Promise((r) => { waiting.set(++n, r); socket.send(JSON.stringify({ id: n, method, params })); });
  const office = `${fake}
    window.Office = { onReady: (f) => addEventListener('load', () => f({ host: ${JSON.stringify(host)} })) };
    window.deck = fakePowerPoint({ loadAsync: (...a) => window.JSZip.loadAsync(...a) }, ${JSON.stringify(files)}, { version: ${version} });
    // For tests: what a user or the pane does, without the pane's own functions, which nothing outside can reach.
    window.dropFiles = (files) => { const dataTransfer = new DataTransfer(); for (const f of files) dataTransfer.items.add(f); document.body.dispatchEvent(new DragEvent('drop', { dataTransfer, bubbles: true, cancelable: true })); };
    window.savedChat = (file) => fetch('/api/saved-chat', { method: 'POST', body: JSON.stringify({ file }), headers: { 'Content-Type': 'application/json', 'X-Pane-Token': document.querySelector('meta[name=pane-token]').content } }).then((r) => r.json());
    ${render ? `const waitingFor = new Map();
    window.drawn = (id, picture) => { waitingFor.get(id)(picture); waitingFor.delete(id); };
    deck.render = (file) => new Promise((done) => { const id = Math.random(); waitingFor.set(id, done); renderSlide(JSON.stringify({ id, file })); });` : ''}
    ${setup}`;
  socket.onmessage = ({ data }) => {
    const m = JSON.parse(data);
    if (m.id) return waiting.get(m.id)?.(m.result ?? { error: m.error });
    if (m.method === 'Fetch.requestPaused') cdp('Fetch.fulfillRequest', { requestId: m.params.requestId, responseCode: 200, responseHeaders: [{ name: 'Content-Type', value: 'text/javascript' }], body: Buffer.from(office).toString('base64') });
    if (m.method === 'Runtime.bindingCalled') {
      const { id, file } = JSON.parse(m.params.payload);
      render(file).then((picture) => cdp('Runtime.evaluate', { expression: `drawn(${id}, ${JSON.stringify(picture)})` }));
    }
    if (m.method === 'Runtime.exceptionThrown') problems.push(m.params.exceptionDetails.exception?.description || m.params.exceptionDetails.text);
    if (m.method === 'Log.entryAdded' && m.params.entry.level === 'error') problems.push(m.params.entry.text);
  };
  const ev = async (expression) => {
    const r = await cdp('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
    if (r.exceptionDetails) throw new Error(r.exceptionDetails.exception?.description || r.exceptionDetails.text);
    return r.result?.value;
  };
  const until = async (expression, ms = 15000) => {
    for (const end = Date.now() + ms; ;) {
      if (await ev(expression)) return;
      if (Date.now() > end) throw new Error(`Still not true after ${ms} ms: ${expression}\n${problems.join('\n')}\n${await ev('document.body.innerText')}`);
      await new Promise((r) => setTimeout(r, 30));
    }
  };

  await cdp('Runtime.enable');
  if (render) await cdp('Runtime.addBinding', { name: 'renderSlide' }); // real pictures of slides, for runs with real Claude
  await cdp('Log.enable');
  await cdp('Page.enable');
  await cdp('Fetch.enable', { patterns: [{ urlPattern: '*appsforoffice*' }] });
  await cdp('Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: 2, mobile: false });
  if (dark) await cdp('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: 'dark' }] });
  const load = async () => {
    await cdp('Page.navigate', { url });
    await until("document.getElementById('send')?.disabled === false");
  };
  await load();

  return {
    cdp, ev, until, problems, reload: load,
    say: (text) => ev(`document.getElementById('input').value = ${JSON.stringify(text)}; document.getElementById('form').requestSubmit()`),
    idle: (ms) => until("!document.body.classList.contains('running')", ms),
    log: () => ev("document.getElementById('log').innerText"),
    shot: async (file) => writeFileSync(file, Buffer.from((await cdp('Page.captureScreenshot')).data, 'base64')),
    async close() {
      cdp('Browser.close'); // lets the helper processes finish too
      const late = setTimeout(() => chrome.kill('SIGKILL'), 5000);
      await gone;
      clearTimeout(late);
      socket.close();
      server.closeAllConnections();
      server.close();
      // A helper process may still be writing for a moment, so try again when the folder is not empty.
      await rm(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
    },
  };
}

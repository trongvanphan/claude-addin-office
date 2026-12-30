import { createServer } from 'node:https';
import { existsSync, readFileSync } from 'node:fs';
import { randomBytes, timingSafeEqual } from 'node:crypto';
import { extname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { runTurn } from './agent.js';
import { makeHistory } from './history.js';
import { isStarted, workspace } from './home.js';

export const PORT = Number(process.env.CLAUDE_OFFICE_PORT) || 52391; // also written in manifest.xml
const root = new URL('../', import.meta.url);
const at = (p) => fileURLToPath(new URL(p, root));

// Fixed list, so no request path ever reaches the file system.
const FILES = {
  '/': 'public/index.html',
  '/index.html': 'public/index.html',
  '/app.js': 'public/app.js',
  '/risk.js': 'public/risk.js',
  '/runner.js': 'public/runner.js',
  '/slides.js': 'public/slides.js',
  '/tracking.js': 'public/tracking.js',
  '/diagram.js': 'public/diagram.js',
  '/files.js': 'public/files.js',
  '/style.css': 'public/style.css',
  '/icon-16.png': 'public/icon-16.png',
  '/icon-32.png': 'public/icon-32.png',
  '/icon-64.png': 'public/icon-64.png',
  '/icon-80.png': 'public/icon-80.png',
  '/vendor/marked.js': 'node_modules/marked/lib/marked.umd.js',
  '/vendor/purify.js': 'node_modules/dompurify/dist/purify.min.js',
  '/vendor/jszip.js': 'node_modules/jszip/dist/jszip.min.js',
  '/vendor/pptxgen.js': 'node_modules/pptxgenjs/dist/pptxgen.bundle.js',
};
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.png': 'image/png' };

// Claude's code runs in the pane (hence unsafe-eval). The rest of the policy stops that
// code from sending document content anywhere with fetch, images or forms.
const CSP = [
  "default-src 'none'",
  "script-src 'self' 'unsafe-eval' https://appsforoffice.microsoft.com https://ajax.aspnetcdn.com",
  "connect-src 'self'",
  "img-src 'self' data: blob:",
  "style-src 'self' 'unsafe-inline'",
  "form-action 'none'",
  "base-uri 'none'",
].join('; ');

const HOSTS = new Set(['Word', 'Excel', 'PowerPoint']);
const DEFAULT_MODEL = 'claude-sonnet-5-6';
const MODELS = new Set(['claude-opus-5-6', DEFAULT_MODEL, 'claude-haiku-5-5']); // also written in public/index.html
const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const MAX_BODY = 30 * 1024 * 1024;

const PICTURES = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp']);

const fail = (status, message) => Object.assign(new Error(message), { status });

// The address of the open document. It only selects a saved chat and is never opened.
function checkFile(file) {
  if (file == null || file === '') return '';
  if (typeof file !== 'string' || file.length > 5000) throw fail(400, 'Bad file');
  return file;
}

// Rebuilds the list from known fields only, so nothing else can reach the request to Claude.
function checkAttachments(list = []) {
  if (!Array.isArray(list) || list.length > 20) throw fail(400, 'Attach at most 20 files');
  return list.map((a) => {
    if (typeof a?.data !== 'string' || !a.data || typeof a.name !== 'string') throw fail(400, 'Bad attachment');
    const name = a.name.replace(/[\u0000-\u001f"<>]/g, ' ').slice(0, 200);
    if (a.kind === 'text') return { kind: 'text', name, data: a.data };
    if (!/^[A-Za-z0-9+/]+={0,2}$/.test(a.data)) throw fail(400, 'Bad attachment');
    if (a.kind === 'pdf') return { kind: 'pdf', name, data: a.data };
    if (a.kind === 'image' && PICTURES.has(a.mediaType)) return { kind: 'image', name, mediaType: a.mediaType, data: a.data };
    throw fail(400, 'Bad attachment');
  });
}

async function readJson(req) {
  const chunks = [];
  let size = 0;
  for await (const c of req) {
    size += c.length;
    if (size > MAX_BODY) throw fail(413, 'These files are too large together. Attach fewer or smaller files.');
    chunks.push(c);
  }
  try {
    return JSON.parse(Buffer.concat(chunks).toString('utf8'));
  } catch {
    throw fail(400, 'Bad JSON');
  }
}

export function makeHandler({ port = PORT, run = runTurn, chats = join(workspace(), 'chats') } = {}) {
  const history = makeHistory(chats);
  // Other websites cannot read our page, so they cannot learn this and use the user's Claude account.
  const token = randomBytes(32).toString('hex');
  const pending = new Map(); // tool call id -> resolve
  const turns = new Map(); // session -> the request that uses it now, as a promise
  const okHosts = new Set([`localhost:${port}`, `127.0.0.1:${port}`]);

  const authorised = (req) => {
    const given = Buffer.from(String(req.headers['x-pane-token'] || ''));
    return given.length === token.length && timingSafeEqual(given, Buffer.from(token));
  };

  async function chat(req, res) {
    const b = await readJson(req);
    if (typeof b.text !== 'string' || !b.text.trim()) throw fail(400, 'Empty message');
    const attachments = checkAttachments(b.attachments);
    if (!HOSTS.has(b.host)) throw fail(400, 'Unknown host');
    if (b.model && !MODELS.has(b.model)) throw fail(400, 'Unknown model');
    if (b.sessionId && !UUID.test(b.sessionId)) throw fail(400, 'Bad session');
    if (b.news && typeof b.news !== 'string') throw fail(400, 'Bad news');
    const file = checkFile(b.file);
    let record; // from when it is our turn

    res.writeHead(200, { 'Content-Type': 'application/x-ndjson; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff' });
    let finish;
    const turn = new Promise((r) => { finish = r; });
    const send = (e) => {
      record?.add(e);
      if (e.type === 'session') turns.set(e.sessionId, turn);
      if (!res.writableEnded && !res.destroyed) res.write(JSON.stringify(e) + '\n');
    };
    // Web views drop a connection that stays silent for about a minute.
    const ping = setInterval(() => send({ type: 'ping' }), 15000);
    const abortController = new AbortController();
    const mine = new Set();
    const release = () => {
      for (const id of mine) pending.get(id)?.({ ok: false, error: 'Stopped by the user' });
    };
    res.on('close', () => { abortController.abort(); record?.end({ stopped: true }); release(); });

    const callPane = (call) => new Promise((resolve) => {
      if (abortController.signal.aborted) return resolve({ ok: false, error: 'Stopped by the user' });
      mine.add(call.id);
      pending.set(call.id, (r) => { pending.delete(call.id); mine.delete(call.id); record.result(call.id, r.ok); resolve(r); });
      send({ type: 'tool', ...call });
    });

    try {
      // Two answers at once in one chat would mix, also for Claude Code. This happens with two panes on one
      // file, and right after Stop, because Claude Code needs a few seconds to end.
      const stopped = new Promise((r) => { abortController.signal.addEventListener('abort', r, { once: true }); });
      while (turns.has(b.sessionId)) {
        send({ type: 'waiting', text: 'This chat is still busy with another answer. Waiting for it to end.' });
        await Promise.race([turns.get(b.sessionId), stopped]);
        if (abortController.signal.aborted) return;
      }
      if (b.sessionId) turns.set(b.sessionId, turn);
      record = history.record({ file, sessionId: b.sessionId, text: b.text, files: attachments.map((a) => a.name) });
      await run({
        host: b.host,
        apis: String(b.apis || 'unknown').slice(0, 500),
        text: b.news ? `${b.text}\n\n${b.news}` : b.text,
        earlier: record.earlier,
        fork: record.fork,
        attachments,
        track: b.track === true,
        model: b.model || DEFAULT_MODEL,
        sessionId: b.sessionId || undefined,
        abortController, send, callPane,
      });
    } catch (e) {
      if (!abortController.signal.aborted) {
        console.error(e);
        send({ type: 'error', message: e.message });
      }
    } finally {
      clearInterval(ping);
      record?.end();
      for (const [id, t] of turns) if (t === turn) turns.delete(id);
      finish();
      send({ type: 'done' });
      res.end();
    }
  }

  async function toolResult(req, res) {
    const b = await readJson(req);
    const resolve = pending.get(b.id);
    if (!resolve) throw fail(404, 'No such call');
    const str = (v) => (typeof v === 'string' ? v : undefined);
    const images = Array.isArray(b.images) ? b.images.filter((v) => typeof v === 'string').slice(0, 10) : [];
    resolve({ ok: b.ok === true, text: str(b.text), note: str(b.note), images, error: str(b.error) });
    res.writeHead(204).end();
  }

  async function savedChat(req, res) {
    const chat = history.load(checkFile((await readJson(req)).file));
    res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' }).end(JSON.stringify(chat));
  }

  async function forget(req, res) {
    const file = checkFile((await readJson(req)).file);
    if (file) history.forget(file);
    res.writeHead(204).end();
  }

  const API = { '/api/chat': chat, '/api/tool-result': toolResult, '/api/saved-chat': savedChat, '/api/forget': forget };

  return async (req, res) => {
    try {
      // Blocks DNS rebinding: a hostile domain pointed at 127.0.0.1 still sends its own name.
      if (!okHosts.has(req.headers.host)) throw fail(403, 'Forbidden');
      const path = req.url.split('?')[0];

      if (req.method === 'POST' && Object.hasOwn(API, path)) {
        if (!authorised(req)) throw fail(403, 'Forbidden');
        return await API[path](req, res);
      }
      const file = Object.hasOwn(FILES, path) ? FILES[path] : null;
      if (req.method !== 'GET' || !file) throw fail(404, 'Not found');

      let body = readFileSync(at(file));
      const headers = { 'Content-Type': TYPES[extname(file)], 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff' };
      if (file.endsWith('.html')) {
        body = body.toString().replace('__TOKEN__', token);
        headers['Content-Security-Policy'] = CSP;
      }
      res.writeHead(200, headers).end(body);
    } catch (e) {
      if (!e.status) console.error(e);
      if (res.headersSent) res.end();
      else res.writeHead(e.status || 500, { 'Content-Type': 'text/plain' }).end(e.status ? e.message : 'Server error');
    }
  };
}

if (isStarted(import.meta.url)) {
  const key = at('certs/key.pem');
  const cert = at('certs/cert.pem');
  if (!existsSync(key) || !existsSync(cert)) {
    console.error('No certificate yet. Run: npm run setup');
    process.exit(1);
  }
  createServer({ key: readFileSync(key), cert: readFileSync(cert) }, makeHandler())
    .on('error', (e) => {
      console.error(e.code === 'EADDRINUSE' ? `Port ${PORT} is in use. Is the add-in server already running?` : e.message);
      process.exit(1);
    })
    .listen(PORT, '127.0.0.1', () => console.log(`Ready on https://localhost:${PORT}. Keep this window open while you use Office.`));
}

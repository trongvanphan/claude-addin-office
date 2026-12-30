import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { createServer, request } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { makeHandler } from '../src/server.js';

async function start(run, chats) {
  const server = createServer();
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  const { port } = server.address();
  server.on('request', makeHandler({ port, run, chats }));
  const base = `http://127.0.0.1:${port}`;
  const html = await (await fetch(`${base}/`)).text();
  const token = html.match(/pane-token" content="([0-9a-f]{64})"/)[1];
  const post = (path, body, headers = { 'x-pane-token': token }, signal) =>
    fetch(base + path, { method: 'POST', headers, body: JSON.stringify(body), signal });
  return { base, port, post, close: () => { server.closeAllConnections(); server.close(); } };
}
const msg = { text: 'hi', host: 'Excel' };

test('chat needs the page token', async () => {
  let ran = false;
  const s = await start(async () => { ran = true; });
  assert.equal((await s.post('/api/chat', msg, {})).status, 403);
  assert.equal((await s.post('/api/chat', msg, { 'x-pane-token': 'x'.repeat(64) })).status, 403);
  assert.equal(ran, false);
  s.close();
});

test('a foreign Host header is refused', async () => {
  const s = await start();
  const status = await new Promise((r) => request({ port: s.port, host: '127.0.0.1', path: '/', headers: { host: 'evil.example' } }, (res) => { res.resume(); r(res.statusCode); }).end());
  assert.equal(status, 403);
  s.close();
});

test('only listed files are served', async () => {
  const s = await start();
  for (const p of ['/certs/key.pem', '/..%2fpackage.json', '/constructor']) assert.equal((await fetch(s.base + p)).status, 404);
  for (const p of ['/app.js', '/runner.js', '/style.css', '/icon-16.png', '/icon-32.png', '/icon-64.png', '/icon-80.png', '/vendor/marked.js', '/vendor/purify.js', '/vendor/pptxgen.js']) {
    const r = await fetch(s.base + p);
    assert.equal(r.status, 200, p);
    await r.arrayBuffer();
  }
  s.close();
});

test('bad input is refused', async () => {
  const s = await start(async () => {});
  for (const b of [{ ...msg, text: ' ' }, { ...msg, host: 'Outlook' }, { ...msg, model: '--x' }, { ...msg, sessionId: '../x' },
    { ...msg, attachments: 'x' }, { ...msg, attachments: [{ kind: 'exe', name: 'a', data: 'AA' }] }, { ...msg, attachments: [{ kind: 'pdf', name: 'a', data: 'not base64!' }] },
    { ...msg, attachments: [{ kind: 'image', name: 'a', mediaType: 'image/svg+xml', data: 'AA' }] }]) {
    assert.equal((await s.post('/api/chat', b)).status, 400);
  }
  s.close();
});

test('every model in the menu is accepted, and Sonnet 5.6 is the default', async (t) => {
  const used = [];
  const s = await start(async ({ model }) => { used.push(model); });
  t.after(() => s.close());
  const html = await (await fetch(s.base)).text();
  const menu = html.match(/<select id="model"[^]*?<\/select>/)[0];
  const models = [...menu.matchAll(/value="([^"]*)"/g)].map((m) => m[1]);
  assert.deepEqual(models, ['claude-opus-5-6', 'claude-sonnet-5-6', 'claude-haiku-5-5']);
  for (const model of [...models, undefined]) {
    const res = await s.post('/api/chat', { ...msg, model });
    assert.equal(res.status, 200, model);
    await res.text();
  }
  assert.deepEqual(used, [...models, 'claude-sonnet-5-6']);
});

test('a tool call goes to the pane and its result comes back', async () => {
  const s = await start(async ({ send, callPane }) => {
    const r = await callPane({ id: 'a1', summary: 's', code: 'return 1' });
    send({ type: 'text', text: `got ${r.text}` });
  });
  const res = await s.post('/api/chat', msg);
  const events = [];
  const decoder = new TextDecoder();
  for await (const chunk of res.body) {
    for (const line of decoder.decode(chunk).split('\n').filter(Boolean)) {
      const e = JSON.parse(line);
      events.push(e);
      if (e.type === 'tool') assert.equal((await s.post('/api/tool-result', { id: e.id, ok: true, text: '42' })).status, 204);
    }
  }
  assert.deepEqual(events.map((e) => e.type), ['tool', 'text', 'done']);
  assert.equal(events[1].text, 'got 42');
  assert.equal((await s.post('/api/tool-result', { id: 'a1', ok: true })).status, 404);
  s.close();
});

test('closing the pane stops the turn and frees a waiting tool call', async () => {
  let ended;
  const result = new Promise((r) => { ended = r; });
  const s = await start(async ({ callPane, abortController }) => {
    const r = await callPane({ id: 'b1', summary: 's', code: '' });
    ended({ r, aborted: abortController.signal.aborted });
  });
  const c = new AbortController();
  const res = await s.post('/api/chat', msg, undefined, c.signal);
  await res.body.getReader().read();
  c.abort();
  const { r, aborted } = await result;
  assert.equal(r.ok, false);
  assert.equal(aborted, true);
  s.close();
});

test('two panes on one chat answer one after the other, and Stop also works while waiting', async (t) => {
  const ID = '11111111-2222-4333-8444-555555555555', file = 'https://x/Plan.pptx';
  const chats = mkdtempSync(join(tmpdir(), 'turns-'));
  t.after(() => rmSync(chats, { recursive: true, force: true }));
  const running = new Set();
  const s = await start(async ({ text, send }) => {
    assert.equal(running.size, 0);
    running.add(text);
    send({ type: 'session', sessionId: ID });
    send({ type: 'text_start' });
    for (const part of ['a', 'b', 'c']) { send({ type: 'text', text: text + part }); await new Promise((r) => setTimeout(r, 20)); }
    running.delete(text);
  }, chats);
  t.after(() => s.close());
  const say = (text, more) => s.post('/api/chat', { text, host: 'PowerPoint', file, ...more });
  await (await say('0')).text();
  const both = await Promise.all(['1', '2'].map(async (text) => (await say(text, { sessionId: ID })).text()));
  assert.equal(both.filter((out) => /"waiting","text":"This chat is still busy/.test(out)).length, 1);
  assert.doesNotMatch(both.join(), /"error"/);

  const first = say('3', { sessionId: ID });
  const gone = new AbortController();
  await s.post('/api/chat', { text: 'never', host: 'PowerPoint', file, sessionId: ID }, undefined, gone.signal);
  gone.abort();
  await (await first).text();
  await (await say('4', { sessionId: ID })).text();
  const saved = (await (await s.post('/api/saved-chat', { file })).json()).entries.map((e) => e.text);
  assert.deepEqual([...saved.slice(0, 2), ...saved.slice(2, 6).sort(), ...saved.slice(6)], ['0', '0a0b0c', '1', '1a1b1c', '2', '2a2b2c', '3', '3a3b3c', '4', '4a4b4c']);
});

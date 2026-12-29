import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, readFileSync, rmSync, statSync, utimesSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { makeHistory } from '../src/history.js';
import { makeHandler } from '../src/server.js';
import { runTurn } from '../src/agent.js';
import { chromePath, openPane } from './browser.js';

process.env.CLAUDE_OFFICE_HOME = join(tmpdir(), 'claude-office-test'); // keep tests out of the real folder
const ID = '11111111-2222-4333-8444-555555555555';
const DECK = 'https://contoso.sharepoint.com/sites/x/Plan.pptx';

function folder(t) {
  const dir = mkdtempSync(join(tmpdir(), 'chats-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return join(dir, 'chats');
}

// One request with one step and one answer.
function ask(history, options, answer = 'Done.', session = ID) {
  const r = history.record({ files: [], ...options });
  r.add({ type: 'session', sessionId: session });
  r.add({ type: 'tool', id: 'a', summary: 'Reading', code: 'return 1' });
  r.result('a', true);
  r.add({ type: 'text_start' });
  for (const text of answer) r.add({ type: 'text', text });
  r.end();
  return r;
}

test('a chat is kept per document and goes on in the same session', (t) => {
  const dir = folder(t);
  ask(makeHistory(dir), { file: DECK, text: 'one', files: ['a.pdf'] });
  const history = makeHistory(dir); // the server restarted
  const second = ask(history, { file: DECK, sessionId: ID, text: 'two' });
  assert.match(second.earlier, /^User: one \(attached: a\.pdf\)\n\n\(Your steps: Reading\)\n\nYou: Done\.$/);
  assert.deepEqual(history.load(DECK), {
    sessionId: ID,
    entries: [
      { kind: 'user', text: 'one', files: ['a.pdf'] }, { kind: 'steps', items: [{ summary: 'Reading', code: 'return 1', ok: true }] }, { kind: 'bot', text: 'Done.' },
      { kind: 'user', text: 'two', files: [] }, { kind: 'steps', items: [{ summary: 'Reading', code: 'return 1', ok: true }] }, { kind: 'bot', text: 'Done.' },
    ],
  });
  assert.equal(history.load(`${DECK}?other`), null);
  history.forget(DECK);
  assert.equal(history.load(DECK), null);
  history.forget(DECK); // twice is fine
});

test('a new chat replaces the old one, and a foreign session does not take it over', (t) => {
  const history = makeHistory(folder(t));
  ask(history, { file: DECK, text: 'one' });
  const other = '99999999-2222-4333-8444-555555555555';
  assert.equal(ask(history, { file: DECK, text: 'new' }, 'Hi', other).earlier, '');
  assert.deepEqual(history.load(DECK).entries.map((e) => e.text).filter(Boolean), ['new', 'Hi']);
  assert.equal(history.load(DECK).sessionId, other);
});

test('a document that gets its address later keeps the whole chat', (t) => {
  const history = makeHistory(folder(t));
  ask(history, { file: '', text: 'before saving' });
  ask(history, { file: DECK, sessionId: ID, text: 'after saving' });
  assert.deepEqual(history.load(DECK).entries.filter((e) => e.kind === 'user').map((e) => e.text), ['before saving', 'after saving']);
});

test('a request that never reached Claude is not kept, a stopped one is', (t) => {
  const history = makeHistory(folder(t));
  const lost = history.record({ file: DECK, text: 'x', files: [] });
  lost.add({ type: 'error', message: 'Not signed in' });
  lost.end();
  assert.equal(history.load(DECK), null);
  const stopped = history.record({ file: DECK, text: 'y', files: [] });
  stopped.add({ type: 'session', sessionId: ID });
  stopped.add({ type: 'tool', id: 'b', summary: 'Working', code: '' });
  stopped.end({ stopped: true });
  assert.deepEqual(history.load(DECK).entries.map((e) => e.kind), ['user', 'steps', 'note']);
  assert.equal(history.load(DECK).entries[1].items[0].ok, false);
});

test('old chats make room, names stay private, and a damaged file is only a new chat', (t) => {
  const dir = folder(t);
  const history = makeHistory(dir, { maxFiles: 3 });
  for (let i = 0; i < 5; i++) {
    ask(history, { file: `/Users/x/Secret ${i}.pptx`, text: `t${i}` });
    for (const name of readdirSync(dir)) { // make the ones so far older
      const at = statSync(join(dir, name)).mtimeMs / 1000 - 60;
      utimesSync(join(dir, name), at, at);
    }
    if (i === 0) writeFileSync(join(dir, 'notes.json'), 'not ours');
  }
  assert.deepEqual([0, 1, 2, 3, 4].map((i) => Boolean(history.load(`/Users/x/Secret ${i}.pptx`))), [false, false, true, true, true]);
  assert.equal(readFileSync(join(dir, 'notes.json'), 'utf8'), 'not ours');
  assert.ok(readdirSync(dir).every((name) => !name.includes('Secret')));
  assert.equal(readdirSync(dir).filter((name) => name.endsWith('.tmp')).length, 0);
  const [mine] = readdirSync(dir).filter((name) => name !== 'notes.json');
  if (process.platform !== 'win32') assert.equal(statSync(join(dir, mine)).mode & 0o777, 0o600);
  for (const name of readdirSync(dir)) writeFileSync(join(dir, name), '{"sess');
  assert.equal(history.load('/Users/x/Secret 4.pptx'), null);
});

test('after "Save as" the two documents share the past, but nothing after it', (t) => {
  const history = makeHistory(folder(t));
  const other = '99999999-2222-4333-8444-555555555555', copy = 'https://contoso.sharepoint.com/sites/x/Copy.pptx';
  assert.equal(ask(history, { file: DECK, text: 'both' }).fork, false);
  assert.equal(ask(history, { file: DECK, sessionId: ID, text: 'still both' }).fork, false);
  assert.equal(ask(history, { file: copy, sessionId: ID, text: 'secret of the copy' }, 'Hi', other).fork, true);
  assert.equal(ask(history, { file: copy, sessionId: other, text: 'more' }, 'Hi', other).fork, false);
  const said = (file) => history.load(file).entries.filter((e) => e.kind === 'user').map((e) => e.text);
  assert.deepEqual([said(DECK), history.load(DECK).sessionId], [['both', 'still both'], ID]);
  assert.deepEqual([said(copy), history.load(copy).sessionId], [['both', 'still both', 'secret of the copy', 'more'], other]);
  ask(history, { file: DECK, sessionId: ID, text: 'back in the first' });
  assert.deepEqual(said(DECK), ['both', 'still both', 'back in the first']);
  assert.equal(said(copy).length, 4);
  history.forget(copy);
  assert.equal(said(DECK).length, 3);
});

test('a stopped request cannot bring back a chat that was deleted meanwhile', (t) => {
  const history = makeHistory(folder(t));
  const r = history.record({ file: DECK, text: 'x', files: [] });
  r.add({ type: 'session', sessionId: ID });
  r.add({ type: 'tool', id: 'a', summary: 'Slow', code: '' });
  r.end({ stopped: true });
  assert.equal(history.load(DECK).entries.at(-1).text, 'Stopped.');
  history.forget(DECK);
  r.result('a', false); // Claude Code takes a moment to end
  r.add({ type: 'text', text: 'late' });
  r.end();
  assert.equal(history.load(DECK), null);

  const second = history.record({ file: DECK, text: 'y', files: [] });
  second.add({ type: 'session', sessionId: ID });
  history.forget(DECK); // even before the server noticed the stop
  second.end({ stopped: true });
  assert.equal(history.load(DECK), null);
});

test('a very long chat keeps its newest part', (t) => {
  const history = makeHistory(folder(t));
  for (let i = 0; i < 130; i++) ask(history, { file: DECK, sessionId: i ? ID : undefined, text: `t${i}` }, 'x'.repeat(300));
  const { entries } = history.load(DECK);
  assert.equal(entries.length, 300);
  assert.equal(entries.at(-3).text, 't129');
  assert.ok(history.record({ file: DECK, sessionId: ID, text: 'z', files: [] }).earlier.length <= 20000);
});

test('the saved chat needs the page token and a sensible address', async (t) => {
  const server = createServer();
  await new Promise((r) => server.listen(0, '127.0.0.1', r));
  t.after(() => { server.closeAllConnections(); server.close(); });
  const { port } = server.address();
  server.on('request', makeHandler({ port, chats: folder(t), run: async ({ send }) => send({ type: 'session', sessionId: ID }) }));
  const base = `http://127.0.0.1:${port}`;
  const token = (await (await fetch(base)).text()).match(/pane-token" content="(\w+)"/)[1];
  const post = (path, body, key = token) => fetch(base + path, { method: 'POST', headers: { 'x-pane-token': key }, body: JSON.stringify(body) });
  await (await post('/api/chat', { text: 'hi', host: 'Word', file: DECK })).text();
  assert.equal((await (await post('/api/saved-chat', { file: DECK })).json()).sessionId, ID);
  assert.equal(await (await post('/api/saved-chat', { file: '' })).json(), null);
  for (const path of ['/api/saved-chat', '/api/forget']) {
    assert.equal((await post(path, { file: DECK }, 'x'.repeat(64))).status, 403);
    assert.equal((await post(path, { file: ['a'] })).status, 400);
    assert.equal((await fetch(base + path)).status, 404);
  }
  assert.equal((await post('/api/forget', { file: DECK })).status, 204);
  assert.equal(await (await post('/api/saved-chat', { file: DECK })).json(), null);
});

test('when Claude Code no longer has the chat, Claude gets it as text and starts again', async () => {
  const calls = [], events = [];
  const run = ({ prompt, options }) => (async function* () {
    calls.push([options.resume, prompt, options.forkSession]);
    if (options.resume) {
      yield { type: 'result', is_error: true, errors: [`No conversation found with session ID: ${options.resume}`] };
      throw new Error('Claude Code returned an error result');
    }
    yield { type: 'system', subtype: 'init', session_id: ID };
  })();
  const base = { host: 'Word', apis: '', text: 'And now?', earlier: 'User: one', abortController: new AbortController(), send: (e) => events.push(e), run };
  await runTurn({ ...base, sessionId: 'old', fork: true });
  assert.equal(calls.length, 2);
  assert.deepEqual(calls.map((c) => c[2]), [true, false]);
  assert.equal(calls[1][0], undefined);
  assert.match(calls[1][1], /User: one[\s\S]*And now\?$/);
  assert.deepEqual(events, [{ type: 'session', sessionId: ID }]);

  // Any other error is reported once, in the words of the result.
  const failing = () => (async function* () { yield { type: 'result', is_error: true, result: 'Usage limit reached' }; throw new Error('longer text'); })();
  await assert.rejects(runTurn({ ...base, sessionId: 'old', run: failing }), { message: 'Usage limit reached' });
});

test('Claude that does not start is given up, and Stop still reaches it', async () => {
  let given;
  const stuck = ({ options }) => (async function* () {
    given = options;
    await new Promise((_, reject) => options.abortController.signal.addEventListener('abort', () => reject(new Error('aborted'))));
  })();
  const base = { host: 'Word', apis: '', text: 'hi', send() {}, run: stuck };
  await assert.rejects(runTurn({ ...base, abortController: new AbortController(), startLimit: 20 }), /did not start/);
  assert.ok('disable-slash-commands' in given.extraArgs, 'the user\'s skills and agents are not even scanned');
  const user = new AbortController();
  setTimeout(() => user.abort(), 20);
  await assert.rejects(runTurn({ ...base, abortController: user }), { message: 'aborted' });
});

const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 60000 };

test('the user learns why Claude does not answer yet', async () => {
  const sent = [];
  const retry = { type: 'system', subtype: 'api_retry', attempt: 2, max_retries: 10, retry_delay_ms: 1 };
  async function* run() {
    yield { ...retry, error_status: null };
    yield { ...retry, error_status: 529 };
    yield { ...retry, error_status: 429, usage_limit: { resets_at: new Date(2030, 0, 7, 14, 30).getTime() / 1000 } };
    yield { type: 'result', is_error: true, result: 'Not logged in · Please run /login' };
  }
  await assert.rejects(runTurn({ host: 'Word', apis: 'x', text: 'hi', abortController: new AbortController(), send: (e) => sent.push(e), callPane() {}, run }), /Open Terminal/);
  assert.deepEqual(sent.map((e) => e.text), [
    'No connection to Claude. Trying again (2 of 10).',
    'Claude has a problem. Trying again (2 of 10).',
    'Your Claude usage limit is reached until Mon 02:30 PM. Waiting. Press Stop to give up.',
  ]);
});

test('the pane asks Office for the address each time, because it changes with "Save as"', options, async (t) => {
  const asked = [];
  const pane = await openPane({
    host: 'Word',
    setup: "window.doc = fakeWord(['Hello']); Object.assign(Office.context.document, { url: 'https://x/a.docx', getFilePropertiesAsync: (done) => done({ value: { url: window.now || 'https://x/a.docx' } }) });",
    async run({ text, sessionId, fork, send }) {
      asked.push([text, sessionId, fork]);
      send({ type: 'session', sessionId: fork ? ID.replace('1111', '9999') : ID });
      send({ type: 'text', text: 'ok' });
    },
  });
  t.after(() => pane.close());
  const said = async (text, n) => { await pane.say(text); await pane.until(`document.querySelectorAll('.bot').length === ${n}`); await pane.idle(); };
  await said('one', 1);
  await pane.ev("window.now = 'https://x/b.docx'");
  await said('two', 2);
  assert.deepEqual(asked, [['one', undefined, false], ['two', ID, true]]);
  const saved = (url) => pane.ev(`post('/api/saved-chat', { file: '${url}' }).then((r) => r.json()).then((c) => c.entries.filter((e) => e.kind === 'user').map((e) => e.text))`);
  assert.deepEqual([await saved('https://x/a.docx'), await saved('https://x/b.docx')], [['one'], ['one', 'two']]);
});

test('a slow answer from Office after "Save as" does not mix two files', { ...options, timeout: 60000 }, async (t) => {
  const pane = await openPane({
    host: 'Word',
    setup: "window.doc = fakeWord(['Hello']); window.now = 'https://x/a.docx'; window.wait = 0; Object.assign(Office.context.document, { url: 'https://x/a.docx', getFilePropertiesAsync: (done) => setTimeout(() => done({ value: { url: window.now } }), window.wait) });",
    async run({ sessionId, fork, send }) {
      send({ type: 'session', sessionId: fork || !sessionId ? ID.replace('1111', fork ? '9999' : '1111') : sessionId });
      send({ type: 'text', text: 'ok' });
    },
  });
  t.after(() => pane.close());
  const said = async (text, n) => { await pane.say(text); await pane.until(`document.querySelectorAll('.bot').length === ${n}`); await pane.idle(); };
  const saved = (url) => pane.ev(`post('/api/saved-chat', { file: '${url}' }).then((r) => r.json()).then((c) => c && c.entries.filter((e) => e.kind === 'user').map((e) => e.text))`);
  await said('one in a', 1);
  await pane.ev("window.now = 'https://x/b.docx'");
  await said('two in b', 2);
  await pane.ev('window.wait = 1e6');
  await said('three in b', 3);
  assert.deepEqual([await saved('https://x/a.docx'), await saved('https://x/b.docx')], [['one in a'], ['one in a', 'two in b', 'three in b']]);
  await pane.ev("document.getElementById('new').click()");
  await pane.until("post('/api/saved-chat', { file: 'https://x/b.docx' }).then((r) => r.json()).then((c) => c === null)");
  assert.deepEqual(await saved('https://x/a.docx'), ['one in a'], 'the + in b leaves the chat of a alone');
});

test('a reopened pane shows the chat of this file and goes on with it', options, async (t) => {
  const asked = [];
  const pane = await openPane({
    host: 'Word', setup: `window.doc = fakeWord(['Hello']); Office.context.document.url = sessionStorage.getItem('url') || '${DECK}';`,
    async run({ text, sessionId, attachments, send, callPane }) {
      asked.push([text, sessionId]);
      send({ type: 'session', sessionId: ID });
      if (attachments.length) await callPane({ id: `s${asked.length}`, summary: 'Reading', edits: false, code: 'return 1' });
      send({ type: 'text_start' });
      send({ type: 'text', text: '**Hello** <img src=x onerror=alert(1)>' });
    },
  });
  t.after(() => pane.close());
  const said = async (text, n) => { await pane.say(text); await pane.until(`document.querySelectorAll('.bot').length === ${n}`); await pane.idle(); };
  await pane.ev("attach([new File(['x'], 'notes.txt')])");
  await pane.until("document.querySelector('#files .file')");
  await said('first', 1);
  const before = await pane.log();

  await pane.reload();
  assert.equal(await pane.log(), `${before}\n\nEarlier chat in this file. Press + to start a new one.`.trim());
  assert.equal(await pane.ev("document.getElementById('welcome').hidden && document.querySelectorAll('.step.ok').length === 1 && document.querySelectorAll('.bot img').length === 0"), true);
  await said('second', 2);
  assert.match(asked[1][0], /^second\n\n\[Note from the pane.*reopened/);
  assert.equal(asked[1][1], ID);
  await said('third', 3);
  assert.deepEqual(asked[2], ['third', ID], 'the note is sent once');

  await pane.ev("sessionStorage.setItem('url', 'https://contoso.sharepoint.com/Other.docx')");
  await pane.reload();
  assert.equal(await pane.ev("document.querySelectorAll('.user, .bot, .note').length"), 0, 'another file has its own chat');
  await pane.ev("sessionStorage.removeItem('url')");
  await pane.reload();
  assert.equal(await pane.ev("document.querySelectorAll('.user').length"), 3);
  assert.doesNotMatch(await pane.log(), /Note from the pane/);

  await pane.ev("document.getElementById('new').click()");
  await pane.until(`post('/api/saved-chat', { file: '${DECK}' }).then((r) => r.json()).then((c) => c === null)`);
  await pane.reload();
  assert.equal(await pane.ev("document.getElementById('welcome').hidden"), false);
  await said('fresh', 1);
  assert.deepEqual(asked[3], ['fresh', undefined]);
  assert.deepEqual(pane.problems, []);
});

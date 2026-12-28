import test from 'node:test';
import assert from 'node:assert/strict';
import '../public/tracking.js';
import './fake-word.js';
import { chromePath, openPane } from './browser.js';

const { makeTracker } = globalThis.tracking;
const write = (text) => globalThis.Word.run(async (c) => { c.document.body.insertParagraph(text); });
async function request(tracker, ...texts) {
  for (const t of texts) { await tracker.before(); await write(t); await tracker.after(); }
}

test('edits are tracked, and the setting of the user comes back', async () => {
  const doc = globalThis.fakeWord(['Hello', 'World']);
  await request(makeTracker(globalThis.Word), 'one', 'two');
  assert.deepEqual(doc.edits, [['one', 'TrackAll'], ['two', 'TrackAll']]);
  assert.equal(doc.mode, 'Off');
});

test('a user who already tracks changes keeps their own mode', async () => {
  const doc = globalThis.fakeWord(['Hello'], { mode: 'TrackMineOnly' });
  await request(makeTracker(globalThis.Word), 'one');
  assert.deepEqual(doc.edits, [['one', 'TrackMineOnly']]);
  assert.equal(doc.mode, 'TrackMineOnly');
});

test('an empty document is filled without marks, but the next request is tracked', async () => {
  const doc = globalThis.fakeWord(['  ']);
  await request(makeTracker(globalThis.Word), 'one', 'two');
  await request(makeTracker(globalThis.Word), 'three');
  assert.deepEqual(doc.edits.map((e) => e[1]), ['Off', 'Off', 'TrackAll']);
});

const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 60000 };
const insert = (text) => `await Word.run(async (c) => { c.document.body.insertParagraph('${text}'); await c.sync(); })`;

test('the pane tracks writing steps, also when one fails, and nothing runs if tracking fails', options, async (t) => {
  const got = [];
  const pane = await openPane({
    host: 'Word', setup: "window.doc = fakeWord(['Hello', 'World']);",
    async run({ text, track, send, callPane }) {
      if (text === 'write') {
        await callPane({ id: '1', summary: 'Read', edits: false, code: "return await Word.run(async (c) => { c.document.load('changeTrackingMode'); await c.sync(); return c.document.changeTrackingMode; })" }).then((r) => got.push(r.text));
        await callPane({ id: '2', summary: 'Write', edits: true, code: insert('a') });
        await callPane({ id: '3', summary: 'Fail', edits: true, code: `${insert('b')}; throw new Error('oops')` });
      } else await callPane({ id: text, summary: 'Write', edits: true, code: insert(text) }).then((r) => got.push(track, r.error));
      send({ type: 'text_start' });
      send({ type: 'text', text: 'ok' });
    },
  });
  t.after(() => pane.close());
  let n = 0;
  const say = async (text) => { await pane.say(text); n++; await pane.until(`document.querySelectorAll('.bot').length === ${n}`); await pane.idle(); };

  await say('write');
  assert.deepEqual(got, ['Off'], 'a reading step leaves the setting alone');
  assert.deepEqual(await pane.ev('doc.edits'), [['a', 'TrackAll'], ['b', 'TrackAll']]);
  assert.equal(await pane.ev('doc.mode'), 'Off');

  await pane.ev('doc.locked = true');
  await say('c');
  assert.match(got[2], /Track Changes could not be turned on: AccessDenied/);
  assert.equal(await pane.ev('doc.edits.length'), 2);

  await pane.ev("document.getElementById('track').click()"); // off
  await say('d');
  assert.deepEqual(got.slice(3), [false, undefined]);
  assert.deepEqual(await pane.ev('doc.edits.at(-1)'), ['d', 'Off']);
  assert.deepEqual(pane.problems, []);
});

test('a failure while tracking is turned off does not leave Claude waiting or tracking on', options, async (t) => {
  const results = [];
  const pane = await openPane({
    host: 'Word', setup: "window.doc = fakeWord(['Hello', 'World']);",
    run: async ({ callPane }) => { results.push(await callPane({ id: `s${results.length}`, summary: 'Write', edits: true, code: `${insert('a')}; doc.locked = ${!results.length}; return 'ok'` })); },
  });
  t.after(() => pane.close());
  await pane.say('one');
  await pane.idle(5000);
  assert.equal(results[0].ok, true);
  assert.equal(await pane.ev('doc.mode'), 'TrackAll', 'the document is locked');
  await pane.ev('doc.locked = false');
  await pane.say('two');
  await pane.idle(5000);
  await pane.until("doc.mode === 'Off'");
  assert.deepEqual(await pane.ev('doc.edits.map((e) => e[1])'), ['TrackAll', 'TrackAll']);
});

test('a pane closed during a step turns tracking off when it opens again, but never the choice of the user', options, async (t) => {
  const pane = await openPane({
    host: 'Word',
    setup: `Office.context.document.url = sessionStorage.getItem('url') || 'https://x/a.docx';
      window.doc = fakeWord(['Hello', 'World'], { mode: sessionStorage.getItem('mode') || 'Off' });
      // Word keeps its state, and hears nothing more from a closed pane.
      addEventListener('pagehide', () => { sessionStorage.setItem('mode', doc.mode); doc.locked = true; });`,
    run: ({ callPane }) => callPane({ id: 'x', summary: 'Slow', edits: true, code: `${insert('a')}; await new Promise(() => {})` }),
  });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.until("doc.mode === 'TrackAll' && doc.edits.length === 1");
  await pane.reload();
  assert.equal(await pane.ev("sessionStorage.getItem('mode')"), 'TrackAll');
  assert.equal(await pane.ev('doc.mode'), 'Off');

  await pane.ev("doc.mode = 'TrackAll'"); // now by the user
  await pane.reload();
  assert.equal(await pane.ev('doc.mode'), 'TrackAll');
});

test('the option shows only in Word', options, async (t) => {
  const pane = await openPane({ host: 'Excel', run() {} });
  t.after(() => pane.close());
  assert.equal(await pane.ev("document.getElementById('track-option').hidden"), true);
});

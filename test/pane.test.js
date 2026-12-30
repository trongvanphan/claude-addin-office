// The whole pane in a real browser: page, security policy, steps and drawing. Only Claude and Office are stand-ins.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { chromePath, openPane } from './browser.js';
import { slideFile } from './deck.js';

// On a computer without Chrome these tests are skipped. In CI that would hide a problem, so there they fail.
const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 60000 };

test('a diagram step draws on the slide, and nothing can be sent elsewhere', options, async (t) => {
  let answer;
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    async run({ text, send, callPane }) {
      assert.equal(text, 'draw it');
      answer = await callPane({ id: 'step-1', summary: 'Drawing', edits: ['257#'], code: "return await drawDiagram({ onSlide: '257#', type: 'flow', nodes: [{ id: 1, label: 'A' }, { id: 2, label: 'B' }], links: [{ from: 1, to: 2 }] })" });
      send({ type: 'text_start' });
      send({ type: 'text', text: 'Done. **Two boxes** <img src=x onerror=alert(1)>' });
    },
  });
  t.after(() => pane.close());
  assert.equal(await pane.ev("fetch('https://example.com').then(() => 'sent', () => 'blocked')"), 'blocked');
  pane.problems.length = 0; // the blocked request above is reported as an error

  await pane.say('draw it');
  await pane.until("document.querySelector('.bot')");
  await pane.idle();
  assert.equal(answer.ok, true, answer.error);
  assert.deepEqual(await pane.ev('deck.slides.map((s) => s.id)'), ['256#', JSON.parse(answer.text).slideId]);
  assert.match(await pane.ev('deck.xml(1)'), /<a:stCxn/);
  assert.deepEqual(answer.images, [await pane.ev('deck.picture')]); // Claude sees the slide after the change
  assert.equal(await pane.ev("document.querySelectorAll('.step.ok').length"), 1);
  assert.equal(await pane.ev("document.querySelector('.bot strong').textContent"), 'Two boxes');
  assert.equal(await pane.ev("document.querySelectorAll('.bot img').length"), 0);
  assert.deepEqual(pane.problems, []);
});

const TITLES = "Promise.all(deck.slides.map(async (_, n) => (await deck.xml(n)).match(/<a:t>([^<]*)/)?.[1] || ''))";
const setTitle = (id, value) => `await PowerPoint.run(async (c) => { const s = c.presentation.slides.getItem('${id}').shapes; s.load('items'); await c.sync(); s.items[0].textFrame.textRange.text = '${value}'; await c.sync(); })`;

test('Restore puts the slides back, and Claude is told with the next message', options, async (t) => {
  const asked = [];
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    async run({ text, send, callPane }) {
      asked.push(text);
      const id = `s${asked.length}`;
      if (text === 'change') {
        await callPane({ id, summary: 'Changing', edits: ['256#'], code: setTitle('256#', 'New') });
        await callPane({ id: `${id}b`, summary: 'Failing after a change', edits: ['257#'], code: `${setTitle('257#', 'Half')}; throw new Error('oops')` });
      } else await callPane({ id, summary: 'Reading', code: 'return 1' });
      send({ type: 'text_start' });
      send({ type: 'text', text: 'Done.' });
    },
  });
  t.after(() => pane.close());
  await pane.say('read');
  await pane.until("document.querySelectorAll('.bot').length === 1");
  await pane.idle();
  assert.equal(await pane.ev("document.querySelectorAll('.restore').length"), 0, 'nothing changed, nothing to restore');

  await pane.say('change');
  await pane.until("document.querySelector('.restore button')");
  assert.deepEqual(await pane.ev(TITLES), ['New', 'Half']);
  await pane.ev("document.querySelector('.restore button').click()");
  await pane.until("document.querySelector('.restore').textContent === 'Slides restored: 1, 2.'");
  assert.deepEqual(await pane.ev(TITLES), ['One', 'Two']);

  for (const n of [4, 5]) {
    await pane.say('read');
    await pane.until(`document.querySelectorAll('.user').length === ${n - 1} && document.querySelectorAll('.bot').length === ${n - 1}`);
    await pane.idle();
  }
  assert.match(asked[2], /^read\n\n\[Note from the pane.*restored the slides/);
  assert.equal(asked[3], 'read');
  assert.equal(await pane.ev("[...document.querySelectorAll('.user')].some((x) => /Note from/.test(x.textContent))"), false);
  assert.deepEqual(pane.problems, []);
});

test('Stop in the middle of a change still offers Restore', options, async (t) => {
  const pane = await openPane({
    files: [await slideFile('One')],
    run: ({ callPane }) => callPane({ id: 'x', summary: 'Slow', edits: ['256#'], code: `${setTitle('256#', 'Half')}; await new Promise(() => {})` }),
  });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.until(`${TITLES}.then((x) => x[0] === 'Half')`);
  await pane.ev("document.getElementById('send').click()");
  await pane.until("document.querySelector('.restore button')");
  await pane.ev("document.querySelector('.restore button').click()");
  await pane.until(`${TITLES}.then((x) => x[0] === 'One')`);
});

// Lets a test press Stop at a chosen moment: the PowerPoint.run() call whose code contains `hold` waits a little.
const HOLD = "window.hold = ''; const run = PowerPoint.run; PowerPoint.run = async (f) => { if (hold && String(f).includes(hold)) { hold = ''; window.held = true; await new Promise((r) => setTimeout(r, 400)); held = false; } return run(f); };";
const COPYING = 'exportAsBase64', STARTING = 'originals.get'; // the copy before a step, and the first call of the step itself
const stopWhile = async (pane, moment, text) => {
  await pane.ev(`hold = '${moment}'`);
  await pane.say(text);
  await pane.until('window.held');
  await pane.ev("document.getElementById('send').click()");
  await pane.until('!held');
  await pane.idle();
  await pane.until("!document.querySelector('.step:not(.ok, .fail)')"); // the stopped step has really ended
};

for (const [when, moment] of [['a slide is being copied', COPYING], ['a step is about to start', STARTING]]) {
  test(`Stop while ${when} keeps Restore for the change before`, options, async (t) => {
    const pane = await openPane({
      files: [await slideFile('One')], setup: HOLD,
      run: ({ text, callPane }) => callPane({ id: text, summary: text, edits: ['256#'], code: setTitle('256#', text) }),
    });
    t.after(() => pane.close());
    await pane.say('First');
    await pane.until("document.querySelector('.restore button')");
    await pane.idle();
    await stopWhile(pane, moment, 'Second');
    assert.deepEqual(await pane.ev(TITLES), ['First'], 'the stopped step did not run');
    assert.equal(await pane.ev("document.querySelectorAll('.restore').length"), 1);
    await pane.ev("document.querySelector('.restore button').click()");
    await pane.until("/Slides restored/.test(document.getElementById('log').innerText)");
    assert.deepEqual(await pane.ev(TITLES), ['One']);
  });
}

test('Stop while a slide cannot be copied leaves no question behind that blocks the next request', options, async (t) => {
  const wipe = "await PowerPoint.run(async (c) => { const s = c.presentation.slides.getItem('256#').shapes; s.load('items'); await c.sync(); s.items.forEach((shape) => shape.delete()); })";
  let read;
  const pane = await openPane({
    files: [await slideFile('One')], setup: `${HOLD} deck.noExport = ['256#'];`,
    async run({ text, callPane }) {
      if (text === 'wipe') await callPane({ id: '1', summary: 'Emptying', edits: ['256#'], code: wipe });
      else read = await callPane({ id: '2', summary: 'Reading', code: 'return 1' });
    },
  });
  t.after(() => pane.close());
  await stopWhile(pane, COPYING, 'wipe');
  await pane.say('read');
  await pane.until("document.querySelectorAll('.step').length === 2", 5000);
  await pane.idle();
  assert.equal(read.text, '1');
  assert.equal(await pane.ev("document.querySelectorAll('.ask').length"), 0);
  assert.doesNotMatch(await pane.log(), /could not be copied/, 'nothing was changed, so there is nothing to warn about');
  assert.deepEqual(await pane.ev(TITLES), ['One']);
});

const drop = (pane, list) => pane.ev(`dropFiles(${JSON.stringify(list)}.map(([content, name]) => new File([content], name)))`);

test('pictures can be pasted and files dropped; Claude and its code both get them', options, async (t) => {
  let got, size;
  const pane = await openPane({
    files: [await slideFile('One')],
    async run({ text, attachments, send, callPane }) {
      got = { text, attachments };
      size = await callPane({ id: 'x', summary: 'Look', code: 'return attachments.map((a) => [a.name, a.width, a.height, a.dataUrl.slice(0, 22), a.base64.length > 100])' });
      send({ type: 'text_start' });
      send({ type: 'text', text: 'ok' });
    },
  });
  t.after(() => pane.close());
  await pane.ev(`(async () => {
    const canvas = new OffscreenCanvas(3000, 1500);
    canvas.getContext('2d').fillRect(0, 0, 500, 500);
    const data = new DataTransfer();
    data.items.add(new File([await canvas.convertToBlob()], 'big.png', { type: 'image/png' }));
    document.getElementById('input').dispatchEvent(new ClipboardEvent('paste', { clipboardData: data, bubbles: true, cancelable: true }));
  })()`);
  await pane.until("document.querySelectorAll('#files .file').length === 1");
  await drop(pane, [['%PDF-1.4 test', 'plan.pdf'], ['a,b', 'data.csv'], ['x', 'old.doc'], ['no', 'extra.txt']]);
  await pane.until("document.querySelectorAll('#files .file').length === 4");
  assert.match(await pane.log(), /Cannot read \.doc files/);
  await pane.ev("document.querySelector('#files .file:last-child button').click()"); // take one out again

  await pane.say('');
  await pane.until("document.querySelector('.bot')");
  await pane.idle();
  assert.equal(got.text, 'See the attached files.');
  assert.deepEqual(got.attachments.map((a) => [a.kind, a.name, a.mediaType]), [['image', 'big.png', 'image/jpeg'], ['pdf', 'plan.pdf', undefined], ['text', 'data.csv', undefined]]);
  assert.equal(Buffer.from(got.attachments[1].data, 'base64').toString(), '%PDF-1.4 test');
  const jpeg = await pane.ev(`createImageBitmap(new Blob([Uint8Array.from(atob('${got.attachments[0].data}'), (c) => c.charCodeAt(0))])).then((b) => [b.width, b.height])`);
  assert.deepEqual(jpeg, [2000, 1000]);
  assert.deepEqual(JSON.parse(size.text), [['big.png', 3000, 1500, 'data:image/jpeg;base64', true]]);
  assert.equal(await pane.ev("document.querySelectorAll('.user .file').length"), 3);
  assert.equal(await pane.ev("document.getElementById('files').hidden"), true);
  assert.deepEqual(pane.problems, []);
});

test('a message that could not be sent comes back with its files', options, async (t) => {
  const pane = await openPane({ files: [await slideFile('One')], run() {} });
  t.after(() => pane.close());
  await drop(pane, [['hello', 'a.txt']]);
  await pane.until("document.querySelector('#files .file')");
  await pane.ev('window.fetch = () => Promise.reject(new TypeError("offline"))');
  await pane.say('read this');
  await pane.idle();
  assert.match(await pane.log(), /Cannot reach the server/);
  assert.equal(await pane.ev("document.getElementById('input').value"), 'read this');
  assert.equal(await pane.ev("document.querySelectorAll('#files .file').length"), 1);
});

test('files come along with a message that is sent while they are being read or while the user types on', options, async (t) => {
  const got = [];
  const pane = await openPane({ files: [await slideFile('One')], run({ text, attachments, send }) { got.push([text, attachments.map((a) => [a.name, a.mediaType])]); send({ type: 'text_start' }); send({ type: 'text', text: 'ok' }); } });
  t.after(() => pane.close());
  await pane.ev(`(() => { const real = createImageBitmap; window.createImageBitmap = async (f) => { await new Promise((r) => setTimeout(r, 300)); return real(f); };
    const c = new OffscreenCanvas(9, 9); c.getContext('2d').fillRect(0, 0, 5, 5); return c.convertToBlob({ type: 'image/webp' }).then((b) => { dropFiles([new File([b], 'a.webp', { type: 'image/webp' })]); }); })()`);
  await pane.say('what is this?');
  await pane.until("document.querySelector('.bot')");
  await pane.idle();
  assert.deepEqual(got, [['what is this?', [['a.webp', 'image/png']]]], 'Office takes no WebP, so it became a PNG');

  await drop(pane, [['x', 'old.doc']]); // cannot be used
  await drop(pane, [['hello', 'b.txt']]);
  await pane.ev("window.fetch = () => new Promise((_, no) => { window.fail = () => no(new TypeError('offline')); })");
  await pane.say('second');
  await pane.until('window.fail');
  await pane.ev("document.getElementById('input').value = 'typing on'; fail()");
  await pane.idle();
  assert.deepEqual(await pane.ev("[document.getElementById('input').value, document.querySelectorAll('#files .file').length]"), ['typing on', 1]);
});

test('an answer cannot pose as a part of the pane, and its links open outside', options, async (t) => {
  const pane = await openPane({ host: 'Word', setup: "window.doc = fakeWord(['Hello']);", run({ send }) { send({ type: 'text_start' }); send({ type: 'text', text: '[docs](https://example.com/x) <div id="send" class="ask" style="position:fixed;inset:0">x</div>' }); } });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.until("document.querySelector('.bot')");
  await pane.idle();
  assert.equal(await pane.ev("document.querySelector('.bot').querySelectorAll('[id], [class], [style]').length"), 0);
  assert.deepEqual(await pane.ev("(({ target, rel, href }) => [target, rel, href])(document.querySelector('.bot a'))"), ['_blank', 'noopener noreferrer', 'https://example.com/x']);
});

test('a slide that cannot be copied is asked about before it is emptied, and the user hears about it', options, async (t) => {
  let result;
  const wipe = "await PowerPoint.run(async (c) => { const s = c.presentation.slides.getItem('256#').shapes; s.load('items'); await c.sync(); s.items.forEach((shape) => shape.delete()); await c.sync(); })";
  const pane = await openPane({ files: [await slideFile('One')], setup: "deck.noExport = ['256#'];", async run({ text, callPane }) { result = await callPane({ id: text, summary: 'Empty the slide', edits: ['256#'], code: wipe }); } });
  t.after(() => pane.close());
  const answer = async (text, button) => {
    await pane.say(text);
    await pane.until("document.querySelector('.ask')");
    await pane.ev(`[...document.querySelectorAll('.ask button')].find((b) => b.textContent === '${button}').click()`);
    await pane.idle();
  };
  await answer('1', 'Skip');
  assert.match(result.error, /declined/);
  assert.deepEqual(await pane.ev(TITLES), ['One']);
  assert.doesNotMatch(await pane.log(), /could not be copied/, 'nothing was changed');
  await answer('2', 'Allow');
  assert.equal(result.ok, true, result.error);
  await pane.until("/1 changed slide could not be copied/.test(document.getElementById('log').innerText)");
});

test('Restore waits while Claude works, so two changes never mix', options, async (t) => {
  let go;
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    async run({ text, callPane }) {
      if (text === 'first') return callPane({ id: '1', summary: 'Changing', edits: ['256#'], code: setTitle('256#', 'New') });
      await new Promise((ok) => { go = ok; }); // Claude is thinking
      await callPane({ id: '2', summary: 'Reading', edits: [], code: 'return 1' });
    },
  });
  t.after(() => pane.close());
  await pane.say('first');
  await pane.until("document.querySelector('.restore button')");
  await pane.say('second');
  assert.equal(await pane.ev("document.querySelector('.restore button').disabled"), true);
  await pane.ev("document.querySelector('.restore button').onclick()");
  assert.deepEqual(await pane.ev(TITLES), ['New', 'Two']);
  go();
  await pane.idle();
  assert.equal(await pane.ev("document.querySelector('.restore button').disabled"), false, 'the second request changed nothing, so the first can still be restored');
  await pane.ev("document.querySelector('.restore button').click()");
  await pane.until(`${TITLES}.then((x) => x[0] === 'One')`);
  assert.deepEqual(pane.problems, []);
});

test('an Office error around a step reaches Claude instead of leaving it waiting', options, async (t) => {
  const results = [];
  const pane = await openPane({
    files: [await slideFile('One')],
    setup: "const run = PowerPoint.run; window.broken = false; PowerPoint.run = (...a) => (broken ? Promise.reject(new Error('GeneralException')) : run(...a));",
    async run({ callPane }) {
      results.push(await callPane({ id: '1', summary: 'Changing', edits: ['256#'], code: `${setTitle('256#', 'New')}; broken = true; return 'ok'` }));
      results.push(await callPane({ id: '2', summary: 'Again', edits: ['256#'], code: 'return 1' }));
    },
  });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.idle(5000);
  assert.equal(results[0].ok, true);
  assert.deepEqual([results[1].ok, results[1].error], [false, 'Not run: GeneralException']);
  assert.deepEqual(await pane.ev("[...document.querySelectorAll('.step')].map((s) => s.className)"), ['step ok', 'step fail']);
});

test('a step gets the document and not the pane, and nothing can lead the pane to another site', options, async (t) => {
  const visits = [];
  const other = createServer((req, res) => { visits.push(req.url); res.end('another site'); });
  await new Promise((r) => other.listen(0, '127.0.0.1', r));
  t.after(() => other.close());
  const results = [];
  const pane = await openPane({
    host: 'Word', setup: "window.doc = fakeWord(['Hello']); localStorage.setItem('approve', '\"never\"');",
    async run({ callPane }) {
      for (const code of [
        // The page, its settings (also by the id of an element), its key and its own code
        'return [typeof window, typeof globalThis, typeof document, typeof location, typeof localStorage, typeof fetch, typeof approve, typeof risk, typeof token, typeof (function () { return this; })()].join()',
        'return await new Promise((done) => setTimeout(function () { done(typeof this); }, 1))',
        'const document = 1, top = 2, input = 3; return document + top + input', // own names are fine
        "return await Word.run(async (c) => { const p = c.document.body.paragraphs.getFirst(); p.load('text'); await c.sync(); return p.text; })",
      ]) results.push(await callPane({ id: String(results.length), summary: 'Step', code }));
    },
  });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.idle();
  assert.deepEqual(results.map((r) => r.text ?? r.error), [Array(10).fill('undefined').join(), 'undefined', '6', 'Hello']);

  // Code that gets hold of the page in a way nobody thought of
  await pane.ev(`location.href = 'http://127.0.0.1:${other.address().port}/?text=secret'`);
  await new Promise((r) => setTimeout(r, 500));
  assert.deepEqual(visits, []);
  assert.match(await pane.log(), /go/);
});

test('Enter that ends a word in an input method does not send, also in Safari', options, async (t) => {
  const pane = await openPane({ host: 'Word', setup: "window.doc = fakeWord(['Hello']);", run() {} });
  t.after(() => pane.close());
  const enter = (more) => pane.ev(`document.getElementById('input').value = 'xin chào'; document.getElementById('input').dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true, ${more} })); document.querySelectorAll('.user').length`);
  assert.equal(await enter('isComposing: true'), 0);
  assert.equal(await enter('keyCode: 229'), 0, 'Safari ends the word before it reports the key');
  assert.equal(await enter('keyCode: 13'), 1);
});

test('a new chat says so when the server could not forget the old one', options, async (t) => {
  const pane = await openPane({ host: 'Word', setup: "window.doc = fakeWord(['Hello']);", run() {} });
  t.after(() => pane.close());
  await pane.ev("window.fetch = async () => new Response('Forbidden', { status: 403 }); document.getElementById('new').click()");
  await pane.until("/The server restarted/.test(document.getElementById('log').innerText)");
});

test('before Restore, the user hears what it cannot bring back', options, async (t) => {
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    run: ({ text, callPane }) => callPane(text.startsWith('add')
      ? { id: '2', summary: 'Adding', edits: [], code: 'await PowerPoint.run(async (c) => { c.presentation.slides.add({}); await c.sync(); })' }
      : { id: '1', summary: 'Changing', edits: ['257#'], code: setTitle('257#', 'New') }),
  });
  t.after(() => pane.close());
  await pane.say('go');
  await pane.until("document.querySelector('.restore button')");
  assert.match(await pane.ev("document.querySelector('.restore').innerText"), /Comments on these slides will be lost/);
  await pane.ev("document.querySelector('.restore button').click()");
  await pane.until("document.querySelector('.restore').textContent === 'Slides restored: 2.'");
  await pane.idle();

  await pane.say('add');
  await pane.until("document.querySelector('.restore button')");
  assert.equal(await pane.ev("document.querySelector('.restore:last-child').innerText.trim()"), 'Restore slides', 'a new slide has no comments to lose');
});

test('the model menu starts on Sonnet 5.6 and keeps a choice saved by an older version', options, async () => {
  for (const [saved, shown] of [[null, 'Sonnet 5.6'], ['""', 'Sonnet 5.6'], ['"opus"', 'Opus 5.6'], ['"sonnet"', 'Sonnet 5.6'], ['"haiku"', 'Haiku 5.5'], ['"claude-opus-5-6"', 'Opus 5.6'], ['"claude-gone-1"', 'Sonnet 5.6']]) {
    const pane = await openPane({ setup: saved === null ? '' : `localStorage.setItem('model', ${JSON.stringify(saved)});` });
    try {
      assert.equal(await pane.ev("document.getElementById('model').selectedOptions[0]?.text"), shown, String(saved));
    } finally { await pane.close(); }
  }
});

test('the model in the menu is the one that answers', options, async (t) => {
  const used = [];
  const pane = await openPane({ run: async ({ model }) => { used.push(model); } });
  t.after(() => pane.close());
  for (const model of ['claude-sonnet-5-6', 'claude-opus-5-6', 'claude-haiku-5-5']) {
    if (used.length) await pane.ev(`document.getElementById('model').value = '${model}'`); // the first message goes with the default
    await pane.say('hi');
    await pane.idle();
    assert.equal(used.at(-1), model);
  }
  assert.equal(used.length, 3);
});

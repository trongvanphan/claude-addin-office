// The whole pane in a real browser: page, security policy, steps and drawing. Only Claude and Office are stand-ins.
import test from 'node:test';
import assert from 'node:assert/strict';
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
  await pane.until("document.querySelector('.restore').textContent === 'Slides restored.'");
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

test('Restore waits while Claude works, so two changes never mix', options, async (t) => {
  let go;
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    async run({ text, callPane }) {
      if (text === 'first') return callPane({ id: '1', summary: 'Changing', edits: ['256#'], code: setTitle('256#', 'New') });
      await new Promise((ok) => { go = ok; }); // Claude is thinking
      await callPane({ id: '2', summary: 'Reading', code: 'return 1' });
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

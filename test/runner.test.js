import test from 'node:test';
import assert from 'node:assert/strict';
import '../public/slides.js';
import '../public/runner.js';

const { runCode } = globalThis.runner;

// A small stand-in for PowerPoint. Reading text from a picture placeholder fails the whole batch, as in Office.
function fakeDeck(slideCount, shapesPerSlide) {
  const state = { syncs: 0, bad: false };
  const collection = (items) => ({ items, load() {} });
  const shape = (s, k) => {
    const type = k === 1 ? 'Table' : k === 2 ? 'Group' : 'TextBox';
    const bad = s === 3 && k === 4;
    const range = (text) => ({ text, load() { if (bad) state.bad = true; } });
    return {
      id: `${s}-${k}`, name: `n${k}`, type, left: 1.4, top: 2, width: 3, height: 4,
      textFrame: { textRange: range(`text ${s}-${k}`) },
      getTable: () => ({ values: [['a', 'b']], load() {} }),
      group: { shapes: collection([{ id: 'g', name: 'g', type: 'TextBox', textFrame: { textRange: range('inside') } }]) },
    };
  };
  const slides = collection(Array.from({ length: slideCount }, (_, s) => ({ id: `${s}#`, shapes: collection(Array.from({ length: shapesPerSlide }, (_, k) => shape(s, k))) })));
  globalThis.PowerPoint = {
    Kind: 'enum',
    run: (batch) => batch({
      presentation: { slides },
      sync: async () => {
        state.syncs++;
        await new Promise((r) => setTimeout(r, 1));
        if (state.bad) { state.bad = false; throw new Error('InvalidArgument'); }
      },
    }),
  };
  return state;
}
const opts = { hostName: 'PowerPoint' };

test('readSlides reads a 49-slide deck in few round trips and survives a bad shape', async () => {
  const state = fakeDeck(49, 10);
  const r = await runCode('return await readSlides(1, 49)', opts);
  assert.equal(r.ok, true, r.error);
  const { totalSlides, slides } = JSON.parse(r.text);
  assert.equal(totalSlides, 49);
  assert.equal(slides.length, 49);
  assert.equal(slides[48].shapes[9].text, 'text 48-9');
  assert.deepEqual(slides[0].shapes[1].table, [['a', 'b']]);
  assert.equal(slides[0].shapes[2].items[0].text, 'inside');
  assert.equal(slides[3].shapes[4].unreadable, true);
  assert.equal(slides[3].shapes[5].text, 'text 3-5');
  assert.ok(state.syncs < 80, `${state.syncs} round trips for 490 shapes`);
});

test('a step that never ends is stopped and cannot touch the document afterwards', async () => {
  const state = fakeDeck(1, 1);
  const r = await runCode('return await PowerPoint.run(async (c) => { for (;;) await c.sync(); })', { ...opts, limit: 50 });
  assert.equal(r.ok, false);
  assert.match(r.error, /Stopped after/);
  await new Promise((done) => setTimeout(done, 10));
  const { syncs } = state;
  await new Promise((done) => setTimeout(done, 30));
  assert.equal(state.syncs, syncs);
});

test('Stop ends a waiting step at once', async () => {
  fakeDeck(1, 1);
  const c = new AbortController();
  setTimeout(() => c.abort(), 20);
  const r = await runCode('await new Promise(() => {})', { ...opts, signal: c.signal });
  assert.deepEqual(r, { ok: false, error: 'Stopped by the user' });
});

test('values, errors, images and enums come back', async () => {
  fakeDeck(1, 1);
  assert.equal((await runCode('return { a: 1, k: PowerPoint.Kind }', opts)).text, '{"a":1,"k":"enum"}');
  assert.equal((await runCode('return 1 +', opts)).ok, false);
  assert.equal((await runCode("return await new Promise((done) => setTimeout(done, 1, 'later'))", opts)).text, 'later');
  assert.deepEqual((await runCode('return { image: "data:image/png;base64,QUJD" }', opts)).images, ['QUJD']);
  assert.deepEqual((await runCode('return { image: "data:image/jpeg;base64,QUJD" }', opts)).images, ['QUJD']);
  assert.deepEqual(await runCode('return { image: "QUJD", size: 2 }', opts), { ok: true, text: '{"size":2}', images: ['QUJD'] });
});

test('a context that is reused still works in the next step', async () => {
  let syncs = 0;
  const context = { sync: async () => { syncs++; } };
  globalThis.PowerPoint = { run: (batch) => batch(context) };
  const code = 'return await PowerPoint.run(async (c) => { await c.sync(); return "ok"; })';
  assert.equal((await runCode(code, opts)).text, 'ok');
  assert.equal((await runCode(code, opts)).text, 'ok');
  assert.equal(syncs, 2);
});

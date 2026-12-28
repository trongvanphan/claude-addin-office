import test from 'node:test';
import assert from 'node:assert/strict';
import { deckOf, runStep } from './deck.js';
import { toolContent } from '../src/agent.js';

const { findProblems } = globalThis.slideTools;
const setText = (id, value) => `await PowerPoint.run(async (c) => { const s = c.presentation.slides.getItem('${id}').shapes; s.load('items'); await c.sync(); s.items[0].textFrame.textRange.text = ${JSON.stringify(value)}; await c.sync(); }); return 'ok'`;

test('findProblems reports shapes off the slide and text on text, but not text on a card', () => {
  const shape = (name, box, text) => ({ name, box, text, type: 'GeometricShape' });
  const size = { width: 960, height: 540 };
  const card = shape('Card', [100, 100, 300, 200], 'Card title');
  assert.deepEqual(findProblems([card, shape('Inside', [120, 150, 200, 50], 'text')], size), []);
  assert.deepEqual(findProblems([card, shape('Next', [402, 100, 300, 200], 'text')], size), []);
  assert.match(findProblems([card, shape('Half', [300, 150, 300, 50], 'text')], size)[0], /"Card" \(Card title\) overlaps "Half"/);
  assert.match(findProblems([shape('Wide', [900, 10, 100, 50])], size)[0], /"Wide" goes past the edge/);
  assert.deepEqual(findProblems([shape('Wide', [900, 10, 100, 50])], null), []);
});

test('a step that changes slides returns a picture of each one', async () => {
  const deck = await deckOf(['One', 'Two', 'Three']);
  deck.render = async (base64) => (await globalThis.JSZip.loadAsync(base64, { base64: true })).file('ppt/slides/slide1.xml').async('string').then((x) => x.match(/<a:t>([^<]*)/)?.[1] || 'empty');
  const r = await runStep(setText('257#', 'Changed'), ['257#']);
  assert.equal(r.text, 'ok');
  assert.deepEqual(r.images, ['Changed']);
  assert.match(r.note, /Slide 2 \(id 257#\)/);

  // New slides are found without being named.
  const added = await runStep("await PowerPoint.run(async (c) => { c.presentation.slides.add({}); await c.sync(); })", []);
  assert.equal(added.images.length, 1);
  assert.match(added.note, /Slide 4/);

  const all = await runStep(setText('256#', 'x'), ['256#', '257#', '258#', '259#', '256#']);
  assert.equal(all.images.length, 4);
});

test('the problems in the note match the slide after the change', async () => {
  const deck = await deckOf(['One']);
  const move = (left) => `await PowerPoint.run(async (c) => { const s = c.presentation.slides.getItem('256#').shapes; s.load('items'); await c.sync(); s.items[0].left = ${left}; await c.sync(); })`;
  assert.match((await runStep(move(500), ['256#'])).note, /goes past the edge of the slide/);
  assert.doesNotMatch((await runStep(move(20), ['256#'])).note, /possible problems/);
  assert.match(await deck.xml(0), /<a:off x="254000"/);
});

test('a step that changes slides without saying which is not run', async () => {
  const deck = await deckOf(['One']);
  const r = await runStep(setText('256#', 'Changed'));
  assert.equal(r.ok, false);
  assert.match(r.error, /"edits"/);
  assert.match(await deck.xml(0), /One/);
  assert.equal((await runStep('return (await readSlides(1, 1)).slides[0].shapes[0].text')).text, 'One');
  assert.equal((await runStep('const a = [1].filter((x) => x.text === 1 || x.size >= 2); return a')).ok, true);
});

test('missing pictures do not turn a finished step into a failure', async () => {
  const deck = await deckOf(['One']);
  deck.render = async () => { throw new Error('GeneralException'); };
  const r = await runStep(setText('256#', 'Changed'), ['256#']);
  assert.equal(r.ok, true);
  assert.match(r.note, /could not be shown: GeneralException/);

  deck.render = () => new Promise(() => {});
  const { look } = globalThis.slideTools;
  assert.match((await look(globalThis.PowerPoint, ['256#'], ['256#'], 30)).note, /took too long/);

  await deckOf(['One'], { version: 5 });
  const old = await runStep(setText('256#', 'Changed'), ['256#']);
  assert.equal(old.images, undefined);
  assert.match(old.note, /cannot take them/);
});

test('Claude gets the text, the note and the pictures together', () => {
  assert.deepEqual(toolContent({ ok: true, text: 'done', note: 'Slide 2', images: ['AA'] }).content, [
    { type: 'text', text: 'done\n\nSlide 2' },
    { type: 'image', data: 'AA', mimeType: 'image/png' },
  ]);
  assert.deepEqual(toolContent({ ok: true, images: ['AA'] }).content.map((c) => c.type), ['image']);
  assert.deepEqual(toolContent({ ok: true }).content, [{ type: 'text', text: 'undefined' }]);
  assert.equal(toolContent({ ok: false, error: 'No' }).isError, true);
});

// ---------- Restore ----------
const titles = async (deck) => Promise.all(deck.slides.map(async (_, n) => (await deck.xml(n)).match(/<a:t>([^<]*)/)?.[1] || ''));
const DRAW = (id) => `return await drawDiagram({ onSlide: '${id}', replaces: ['2'], type: 'flow', nodes: [{ id: 1, label: 'Drawn' }] })`;
const DELETE = (...list) => `await PowerPoint.run(async (c) => { ${list.map((id) => `c.presentation.slides.getItem('${id}').delete();`).join(' ')} await c.sync(); })`;
const ADD = "await PowerPoint.run(async (c) => { c.presentation.slides.add({}); await c.sync(); })";

async function turn(steps, { between } = {}) {
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  for (const [code, edits] of steps) {
    await undo.before(edits);
    const r = await runStep(code, edits);
    await undo.after();
    assert.equal(r.ok, true, r.error);
    await between?.();
  }
  return undo;
}

test('restore puts changed, replaced and deleted slides back in place and removes added ones', async () => {
  const deck = await deckOf(['A', 'B', 'C', 'D', 'E']);
  const original = await Promise.all(deck.slides.map((_, n) => deck.xml(n)));
  const undo = await turn([
    [setText('256#', 'A2'), ['256#']],
    [DRAW('257#'), ['257#']],
    [DELETE('258#', '259#'), ['258#', '259#']],
    [ADD, []],
  ]);
  assert.deepEqual(await titles(deck), ['A2', 'Drawn', 'E', '']);
  assert.equal(undo.any, true);
  assert.equal(await undo.restore(), 4);
  assert.deepEqual(await Promise.all(deck.slides.map((_, n) => deck.xml(n))), original);
  assert.equal(undo.any, false);
});

test('restore covers a slide that was changed twice and the first slide of the deck', async () => {
  const deck = await deckOf(['A', 'B']);
  const undo = await turn([[setText('256#', 'A2'), ['256#']], [DELETE('256#'), ['256#']]]);
  assert.deepEqual(await titles(deck), ['B']);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B']);
});

test('restore keeps slides that the user added or changed meanwhile', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  let once = true;
  const undo = await turn([[DRAW('257#'), ['257#']], [setText('256#', 'A2'), ['256#']]], {
    between: async () => { if (once) { once = false; await runStep(ADD, []); await runStep(setText('258#', 'mine'), ['258#']); } },
  });
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B', 'mine', '']);
});

test('restore says when there is no copy', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  const undo = await turn([[DELETE('257#'), []]]); // Claude did not name the slide
  assert.equal(undo.lost, 1);
  assert.equal(undo.any, false);

  // Drawing on a slide without naming it is refused, because it replaces the slide.
  assert.match((await runStep(DRAW('256#'), [])).error, /onSlide in "edits"/);
  assert.deepEqual(await titles(deck), ['A', 'C']);

  await deckOf(['A'], { version: 5 });
  assert.equal((await turn([[setText('256#', 'x'), ['256#']]])).any, false);
});

test('restore can be tried again when it stops halfway', async () => {
  const deck = await deckOf(['A', 'B']);
  const undo = await turn([[setText('256#', 'A2'), ['256#']], [setText('257#', 'B2'), ['257#']]]);
  deck.failInsert = 2;
  await assert.rejects(undo.restore(), /GeneralException/);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B']);
});

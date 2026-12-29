import test from 'node:test';
import assert from 'node:assert/strict';
import { deckOf, runStep, slideFile } from './deck.js';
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
    await undo.before(edits, code);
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
  assert.deepEqual(await undo.restore(), [1, 2, 3, 4], 'the numbers of the restored slides');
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
  const undo = await turn([[DELETE('257#'), ['256#']]]); // Claude named the wrong slide
  assert.equal(undo.lost, 1);

  // A step that names no slide although it changes one is refused, because nobody could restore that slide.
  for (const code of [DELETE('256#'), setText('256#', 'x'), "slide.shapes.addTextBox('x')", `const seen = new Set(); seen.add(1); ${setText('256#', 'x')}`]) assert.match((await runStep(code, [])).error, /changes slides that exist/);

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

test('restore keeps a slide that the user adds while a step runs', async () => {
  const deck = await deckOf(['A', 'B']);
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  const code = setText('256#', 'A2');
  await undo.before(['256#'], code);
  await runStep(code, ['256#']);
  await runStep(ADD, []); // the user, not Claude
  await runStep(setText('258#', 'mine'), ['258#']);
  await undo.after();
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B', 'mine']);
});

test('restore puts a moved slide back, and slides stay in place when nothing was moved', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  const move = (id, to) => `await PowerPoint.run(async (c) => { c.presentation.slides.getItem('${id}').moveTo(${to}); await c.sync(); })`;
  const undo = await turn([[move('258#', 0), ['258#']]]);
  assert.deepEqual(await titles(deck), ['C', 'A', 'B']);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B', 'C']);
});

test('restore keeps the theme of a moved slide in a deck with several themes', async () => {
  const move = "await PowerPoint.run(async (c) => { c.presentation.slides.getItem('258#').moveTo(0); await c.sync(); })";
  for (const [masters, step, formatting] of [[2, move, 'KeepSourceFormatting'], [2, setText('258#', 'x'), 'UseDestinationTheme'], [1, move, 'UseDestinationTheme']]) {
    const deck = await deckOf(['A', 'B', 'C']);
    deck.masters = masters;
    const undo = await turn([[step, ['258#']]]);
    await undo.restore();
    assert.equal(deck.formatting, formatting);
  }
});

test('restore keeps the order when slides were deleted or moved in several steps', async () => {
  const move = (id, to) => `await PowerPoint.run(async (c) => { c.presentation.slides.getItem('${id}').moveTo(${to}); await c.sync(); })`;
  const one = (code, id) => [code, [id]];
  for (const [name, steps, failInsert] of [
    ['B, then C', [one(DELETE('257#'), '257#'), one(DELETE('258#'), '258#')]],
    ['C, then B', [one(DELETE('258#'), '258#'), one(DELETE('257#'), '257#')]],
    ['A, then a new slide, then B', [one(DELETE('256#'), '256#'), [ADD, []], one(DELETE('257#'), '257#')]],
    ['A moved to the end, then B changed', [one(move('256#', 4), '256#'), one(setText('257#', 'B2'), '257#')]],
    ['E moved to the front, then A changed', [one(move('260#', 0), '260#'), one(setText('256#', 'A2'), '256#')]],
    ['B and C, and the first try to restore fails', [[DELETE('257#', '258#'), ['257#', '258#']]], 2],
  ]) {
    const deck = await deckOf(['A', 'B', 'C', 'D', 'E']);
    const undo = await turn(steps);
    if (failInsert) { deck.failInsert = failInsert; await assert.rejects(undo.restore()); }
    await undo.restore();
    assert.deepEqual(await titles(deck), ['A', 'B', 'C', 'D', 'E'], name);
  }
});

test('restore keeps the order when Claude moves a slide it added', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  globalThis.agenda = await slideFile('Agenda');
  const undo = await turn([
    ['await PowerPoint.run(async (c) => { c.presentation.insertSlidesFromBase64(agenda, {}); })', []], // lands at the start
    ["await PowerPoint.run(async (c) => { c.presentation.slides.getItem('259#').moveTo(3); })", ['259#']],
    [setText('256#', 'A2'), ['256#']],
  ]);
  assert.deepEqual(await titles(deck), ['A2', 'B', 'C', 'Agenda']);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'B', 'C']);
});

test('a step that never ran leaves nothing to restore', async () => {
  const deck = await deckOf(['A', 'B']);
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  await undo.before(['256#'], ''); // the user stops or skips the step here
  assert.equal(undo.any, false);
  deck.slides[0].base64 = await slideFile('Mine');
  await undo.before(['257#'], '');
  await runStep(setText('257#', 'B2'), ['257#']);
  await undo.after();
  await undo.restore();
  assert.deepEqual(await titles(deck), ['Mine', 'B']);
});

test('restore never removes the only version of a slide that has no copy', async () => {
  const deck = await deckOf(['A', 'Important', 'C']);
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  deck.noExport = ['257#'];
  assert.deepEqual(await undo.before(['256#', '257#'], DRAW('257#')), ['257#']);
  deck.noExport = [];
  const r = await runStep(DRAW('257#').replace("replaces: ['2'], ", ''), ['256#', '257#']); // puts a new slide in place of the old one
  assert.equal(r.ok, true, r.error);
  await undo.after();
  assert.equal(undo.lost, 1);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'Important', 'C']);
});

test('restore keeps a slide that Claude rebuilt in several steps when the old one has no copy', async () => {
  const INSERT = ['await PowerPoint.run(async (c) => { c.presentation.insertSlidesFromBase64(redesign, { targetSlideId: "256#" }); })', []];
  const REMOVE = [DELETE('257#'), ['257#']];
  globalThis.redesign = await slideFile('Redesign');
  for (const [name, steps] of [['new, then old', [INSERT, REMOVE]], ['old, then new', [REMOVE, INSERT]]]) {
    const deck = await deckOf(['A', 'Important', 'C']);
    deck.noExport = ['257#'];
    const undo = await turn([...steps, [setText('258#', 'C2'), ['258#']]]);
    assert.equal(undo.lost, 1, name);
    await undo.restore();
    assert.deepEqual(await titles(deck), ['A', 'Redesign', 'C'], name);
  }

  // After Stop the last delete can reach the deck a moment later than the pane looks.
  const deck = await deckOf(['A', 'Important']);
  deck.noExport = ['257#'];
  const undo = await turn([[INSERT[0], ['257#']]]);
  await runStep(...REMOVE);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'Redesign']);
});

test('one slide that cannot be copied does not take the others along', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  deck.noExport = ['257#'];
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  const ids = ['256#', '257#', '258#'];
  assert.deepEqual(await undo.before(ids, ''), ['257#']);
  assert.equal(undo.lost, 0, 'nothing is lost until the step has run');
  for (const id of ids) await runStep(setText(id, 'new'), [id]);
  await undo.after();
  deck.noExport = [];
  assert.deepEqual(await undo.before(ids, ''), [], 'a later copy would hold the change');
  assert.equal(undo.lost, 1);
  await undo.restore();
  assert.deepEqual(await titles(deck), ['A', 'new', 'C']);
});

test('a slide id that is not in the deck stops the step, because it could not be restored', async () => {
  await deckOf(['A']);
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint);
  await assert.rejects(undo.before(['256'], ''), /no slide with id 256\b.*[Rr]ead the slides again/);
  assert.equal(undo.any, false);
});

test('a copy that comes too late is not taken for the original', async () => {
  const deck = await deckOf(Array.from({ length: 12 }, (_, i) => `S${i}`));
  const ids = deck.slides.map((s) => s.id);
  const run = globalThis.PowerPoint.run;
  let slow = true;
  globalThis.PowerPoint.run = async (batch) => { const r = await run(batch); if (slow) await new Promise((ok) => setTimeout(ok, 40)); return r; };
  const undo = globalThis.slideTools.makeUndo(globalThis.PowerPoint, 60);
  const first = (await undo.before(ids, '')).length; // time runs out during the copies
  slow = false;
  for (const [i, id] of ids.entries()) await runStep(setText(id, `new ${i}`), [id]);
  await new Promise((ok) => setTimeout(ok, 120));
  await undo.after();
  assert.ok(first > 0);
  assert.equal(undo.lost, first);
  if (undo.any) await undo.restore();
  const after = await titles(deck);
  assert.equal(after.filter((t) => t.startsWith('new')).length, first, 'slides without a copy are left alone, not replaced by a wrong one');
});

test('after Stop nothing more reaches the document, also from code without its own sync', async () => {
  const deck = await deckOf(['A', 'B', 'C']);
  const stop = new AbortController();
  globalThis.pause = () => new Promise((ok) => setTimeout(ok, 30));
  const code = "for (const id of ['256#', '257#', '258#']) { await PowerPoint.run(async (c) => { await pause(); c.presentation.slides.getItem(id).delete(); }); }";
  setTimeout(() => stop.abort(), 45);
  const r = await runStep(code, ['256#', '257#', '258#'], { signal: stop.signal });
  assert.equal(r.ok, false);
  const left = deck.slides.length;
  await new Promise((ok) => setTimeout(ok, 120));
  assert.equal(deck.slides.length, left);
  assert.ok(left >= 2, `${left} left`);
});

test('work that the code does not wait for is finished before the step ends, or never', async () => {
  const each = (wait) => `await PowerPoint.run(async (c) => { ['256#', '257#'].forEach(async (id) => { try { const s = c.presentation.slides.getItem(id); s.load('id'); await c.sync(); ${wait} s.delete(); await c.sync(); } catch (e) { refused.push(e.message); } }); })`;
  globalThis.refused = [];
  let deck = await deckOf(['A', 'B', 'C']);
  assert.equal((await runStep(each(''), ['256#', '257#'])).ok, true);
  assert.deepEqual(await titles(deck), ['C'], 'done when the step ends');

  deck = await deckOf(['A', 'B', 'C']);
  globalThis.pause = () => new Promise((ok) => setTimeout(ok, 60));
  await runStep(each('await pause();'), ['256#', '257#']);
  await new Promise((ok) => setTimeout(ok, 150));
  assert.deepEqual(await titles(deck), ['A', 'B', 'C'], 'nothing changes after the step');
  assert.deepEqual(globalThis.refused, ['Step was stopped', 'Step was stopped']);
});

test('a run that the code forgets to wait for is finished before the step ends', async () => {
  const deck = await deckOf(['A', 'B']);
  globalThis.pause = () => new Promise((ok) => setTimeout(ok, 30));
  const r = await runStep("PowerPoint.run(async (c) => { await pause(); c.presentation.slides.getItem('256#').delete(); await c.sync(); })", ['256#']);
  assert.equal(r.ok, true, r.error);
  assert.deepEqual(await titles(deck), ['B']);
});

test('changes with += or Object.assign also have to name the slide', async () => {
  await deckOf(['A']);
  for (const change of ['shape.left += 20', 'shape.rotation = 90', 'shape.visible = false', 'shape.font = {}; shape.font.name = "Arial"', 'shape.italic = true', 'shape.fill?.setImage("")', 'Object.assign(shape, { left: 5 })']) {
    assert.match((await runStep(`const shape = {}; ${change}`)).error, /looks like it changes slides/, change);
  }
  assert.equal((await runStep('const all = Object.assign({}, { a: 1 }); return all.a')).text, '1');
});

test('pictures keep their type', () => {
  const types = toolContent({ ok: true, images: ['iVBORw0KGgo=', '/9j/4AAQ', 'R0lGODlh', 'UklGRg=='] }).content.map((c) => c.mimeType);
  assert.deepEqual(types, ['image/png', 'image/jpeg', 'image/gif', 'image/webp']);
});

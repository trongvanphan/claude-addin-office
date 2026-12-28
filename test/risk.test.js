import test from 'node:test';
import assert from 'node:assert/strict';
import '../public/risk.js';
import { chromePath, openPane } from './browser.js';

const { findRisk } = globalThis.risk;
const excel = { host: 'Excel', undoable: false };
const word = { host: 'Word', undoable: true };
const deck = { host: 'PowerPoint', undoable: true };

test('reading and ordinary edits need no question', () => {
  for (const code of [
    'const r = c.workbook.getSelectedRange(); r.load("values"); await c.sync(); return r.values',
    "r.values = [[1, 2]]; r.format.font.bold = true; r.numberFormat = [['0%']]",
    'items.map((x) => x.name).filter((n) => !["a"].includes(n))',
    "ws.getRange('A1').values = [['Deleted items']]",
  ]) assert.equal(findRisk({ code }, excel), null, code);
});

test('deletes are asked about, unless they can be taken back', () => {
  for (const code of ["ws.getRange('A1:B9').clear()", 'ws.delete()', 'r.delete("Up")', 't.convertToRange()', 'const { delete: d } = r; d.call(r)', 'r?.delete()', 'r.removeDuplicates([0], true)']) {
    assert.match(findRisk({ code }, excel), /deletes or clears/, code);
  }
  assert.equal(findRisk({ code: 'p.delete()' }, word), null);
  assert.ok(findRisk({ code: 'p.delete()' }, { ...word, undoable: false }));
  assert.equal(findRisk({ code: "shape.delete(); shapes.getItem('3').delete()" }, deck), null);
  for (const code of ["c.presentation.slides.getItem('256#').delete()", 'slide.delete()', 'slides.items[3].delete()', 'slides.getItemAt(2).delete()', 'slide2.delete()']) {
    assert.match(findRisk({ code }, deck), /deletes a slide/, code);
  }
  assert.ok(findRisk({ code: 'shape.delete()' }, { ...deck, undoable: false }));
});

test('hidden calls and warnings from Claude always count', () => {
  for (const code of ["r['del' + 'ete']()", 'r[name](1)', 'eval("x")', 'new Function("x")', '(()=>{}).constructor("x")()']) assert.match(findRisk({ code }, word), /cannot be checked/, code);
  assert.equal(findRisk({ code: 'r.values = v', warning: ' Replaces column B ' }, excel), 'Replaces column B');
  assert.equal(findRisk({ code: 'r.values = v', warning: ' ' }, excel), null);
});

const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 60000 };

test('the pane asks only when it should, in all three modes', options, async (t) => {
  let results;
  const pane = await openPane({
    host: 'Excel', setup: "window.Excel = { run: (f) => f({ sync: async () => {} }) }; localStorage.getItem('approve') || localStorage.setItem('ask', 'true');",
    async run({ send, callPane }) {
      results = [];
      for (const step of [{ code: 'return 1' }, { code: 'const r = { clear() {} }; r.clear(); return 2' }, { code: 'return 3', warning: 'Overwrites column B' }]) {
        results.push(await callPane({ id: `s${results.length}`, summary: 'Step', ...step }));
      }
      send({ type: 'text_start' });
      send({ type: 'text', text: 'ok' });
    },
  });
  t.after(() => pane.close());
  assert.equal(await pane.ev("document.getElementById('approve').value"), 'all', 'the old "Approve steps" setting still counts');

  // Answers every question with the given button and returns the questions.
  async function answer(mode, button) {
    await pane.ev(`document.getElementById('approve').value = '${mode}'; document.getElementById('approve').dispatchEvent(new Event('change')); document.querySelectorAll('.bot').forEach((b) => b.remove())`);
    await pane.say('go');
    const asked = [];
    for (;;) {
      await pane.until("document.querySelector('.ask') || document.querySelector('.bot')");
      if (!(await pane.ev("!!document.querySelector('.ask')"))) return asked;
      asked.push(await pane.ev("document.querySelector('.ask p')?.textContent ?? null"));
      await pane.ev(`[...document.querySelectorAll('.ask button')].find((b) => b.textContent === '${button}').click()`);
    }
  }
  const risky = ['This step deletes or clears something.', 'Overwrites column B'];
  assert.deepEqual(await answer('risky', 'Allow'), risky);
  assert.deepEqual(results.map((r) => r.text), ['1', '2', '3']);
  await pane.idle();
  assert.deepEqual(await answer('risky', 'Skip'), risky);
  assert.deepEqual(results.map((r) => r.ok), [true, false, false]);
  assert.match(results[1].error, /declined/);
  await pane.idle();
  assert.deepEqual(await answer('all', 'Allow'), [null, ...risky]);
  await pane.idle();
  assert.deepEqual(await answer('never', 'Allow'), []);
  await pane.reload();
  assert.equal(await pane.ev("document.getElementById('approve').value"), 'never');
  assert.deepEqual(pane.problems, []);
});

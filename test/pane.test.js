// The whole pane in a real browser: page, security policy, steps and drawing. Only Claude and Office are stand-ins.
import test from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { chromePath, openPane } from './browser.js';

const PptxGenJS = createRequire(import.meta.url)('pptxgenjs');
export async function slideFile(title) {
  const p = new PptxGenJS();
  p.layout = 'LAYOUT_WIDE';
  p.addSlide().addText(title, { x: 0.5, y: 0.4, w: 12, h: 0.8 });
  return p.write({ outputType: 'base64' });
}
// On a computer without Chrome these tests are skipped. In CI that would hide a problem, so there they fail.
const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 60000 };

test('a diagram step draws on the slide, and nothing can be sent elsewhere', options, async (t) => {
  let answer;
  const pane = await openPane({
    files: [await slideFile('One'), await slideFile('Two')],
    async run({ text, send, callPane }) {
      assert.equal(text, 'draw it');
      answer = await callPane({ id: 'step-1', summary: 'Drawing', code: "return await drawDiagram({ onSlide: '257#', type: 'flow', nodes: [{ id: 1, label: 'A' }, { id: 2, label: 'B' }], links: [{ from: 1, to: 2 }] })" });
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
  assert.equal(await pane.ev("document.querySelectorAll('.step.ok').length"), 1);
  assert.equal(await pane.ev("document.querySelector('.bot strong').textContent"), 'Two boxes');
  assert.equal(await pane.ev("document.querySelectorAll('.bot img').length"), 0);
  assert.deepEqual(pane.problems, []);
});

import test from 'node:test';
import assert from 'node:assert/strict';
import '../public/diagram.js';
import '../public/slides.js';
import '../public/runner.js';
import { deckOf, runStep } from './deck.js';

const { layout, toXml } = globalThis.diagram;
const area = { left: 36, top: 100, width: 888, height: 410 };

const overlap = (a, b, slack = 0.5) => a.x + slack < b.x + b.w && b.x + slack < a.x + a.w && a.y + slack < b.y + b.h && b.y + slack < a.y + a.h;

// Reads the arrows back out of the XML, using the formulas Office has for these shapes,
// so the checks below look at what PowerPoint will draw and not at what was planned.
function readArrows(xml) {
  return [...xml.matchAll(/<p:cxnSp>.*?<\/p:cxnSp>/g)].map(([part]) => {
    const [, attrs, x, y, w, h] = part.match(/<a:xfrm([^>]*)><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/);
    const box = [x, y, w, h].map((v) => v / 12700);
    const adj = [...part.matchAll(/fmla="val (-?\d+)"/g)].map((m) => m[1] / 100000);
    const shape = part.match(/prst="(\w+)"/)[1];
    const unit = {
      straightConnector1: () => [[0, 0], [1, 1]],
      bentConnector3: () => [[0, 0], [adj[0], 0], [adj[0], 1], [1, 1]],
      bentConnector5: () => [[0, 0], [adj[0], 0], [adj[0], adj[1]], [adj[2], adj[1]], [adj[2], 1], [1, 1]],
    }[shape]();
    const cx = box[0] + box[2] / 2, cy = box[1] + box[3] / 2;
    return unit.map(([u, v]) => {
      const dx = (u - 0.5) * box[2] * (attrs.includes('flipH="1"') ? -1 : 1), dy = (v - 0.5) * box[3] * (attrs.includes('flipV="1"') ? -1 : 1);
      return attrs.includes('rot="5400000"') ? [cx - dy, cy + dx] : [cx + dx, cy + dy];
    });
  });
}

// What makes a diagram look right, checked on every example.
function check(planned, where = area) {
  const arrows = readArrows(toXml(planned, 2));
  assert.equal(arrows.length, planned.connectors.length);
  const drawing = { ...planned, connectors: planned.connectors.map((c, i) => ({ ...c, points: arrows[i] })) };
  const problems = [];
  const boxes = drawing.nodes;
  for (const s of drawing.shapes) {
    if (s.x < where.left - 1 || s.y < where.top - 1 || s.x + s.w > where.left + where.width + 1 || s.y + s.h > where.top + where.height + 1) problems.push(`outside the area: ${s.name}`);
  }
  boxes.forEach((a, i) => boxes.slice(i + 1).forEach((b) => { if (overlap(a, b)) problems.push(`boxes overlap: ${a.name} / ${b.name}`); }));
  drawing.labels.forEach((l, i) => {
    for (const b of boxes) if (overlap(l, b)) problems.push(`label on box: ${l.name} / ${b.name}`);
    for (const o of drawing.labels.slice(i + 1)) if (overlap(l, o)) problems.push(`labels overlap: ${l.name} / ${o.name}`);
  });
  for (const c of drawing.connectors) {
    c.points.slice(1).forEach((q, i) => {
      const p = c.points[i];
      if (c.points.length > 2 && Math.abs(p[0] - q[0]) > 1.1 && Math.abs(p[1] - q[1]) > 1.1) problems.push(`slanted: ${c.name}`);
      const line = { x: Math.min(p[0], q[0]), y: Math.min(p[1], q[1]), w: Math.abs(p[0] - q[0]), h: Math.abs(p[1] - q[1]) };
      for (const b of boxes) if (overlap({ ...line, w: line.w || 0.6, h: line.h || 0.6 }, { x: b.x + 1, y: b.y + 1, w: b.w - 2, h: b.h - 2 }, 0)) problems.push(`arrow crosses a box: ${c.name} / ${b.name}`);
    });
    // Each end must touch the box it belongs to.
    for (const [id, [x, y]] of [[c.from, c.points[0]], [c.to, c.points.at(-1)]]) {
      const b = boxes.find((n) => n.key === id);
      const dx = Math.max(b.x - x, 0, x - b.x - b.w), dy = Math.max(b.y - y, 0, y - b.y - b.h);
      if (dx > 1.1 || dy > 1.1) problems.push(`loose end: ${c.name}`);
    }
  }
  return problems;
}

const names = (list) => list.map((label, id) => ({ id, label }));
const pairs = (list) => list.map(([from, to, label]) => ({ from, to, label }));
const FLOWS = {
  'one box': { nodes: names(['Only']) },
  'two boxes, both ways': { nodes: names(['A', 'B']), links: pairs([[0, 1, 'ask'], [1, 0, 'reply']]) },
  'branch and return': { nodes: [{ id: 0, label: 'Request' }, { id: 1, label: 'Check the documents' }, { id: 2, label: 'Complete?', shape: 'decision' }, { id: 3, label: 'Approve' }, { id: 4, label: 'Ask for more', shape: 'pill' }], links: pairs([[0, 1], [1, 2], [2, 3, 'Yes'], [2, 4, 'No'], [4, 1, 'resend']]) },
  'many links': { nodes: names(['Client', 'CDN', 'Gateway', 'Orders', 'Payments', 'Catalog', 'Queue', 'Worker', 'Postgres', 'Redis']), links: pairs([[0, 1], [0, 2], [1, 2], [2, 3], [2, 4], [2, 5], [3, 6], [4, 6], [6, 7], [3, 8], [4, 8], [5, 8], [5, 9], [7, 8], [2, 9], [7, 3]]) },
  'separate parts': { nodes: names(['A', 'B', 'C', 'D']), links: pairs([[0, 1], [2, 3]]) },
  'tree': { nodes: names(['CEO', 'CTO', 'CFO', 'COO', 'Platform', 'Mobile', 'Data', 'Accounting', 'Support', 'Logistics']), links: pairs([[0, 1], [0, 2], [0, 3], [1, 4], [1, 5], [1, 6], [2, 7], [3, 8], [3, 9]]) },
  'long chain': { nodes: names(['Brief', 'Research', 'Draft outline', 'Design review', 'Build first version', 'Test with users', 'Fix feedback', 'Launch', 'Measure results']), links: pairs(Array.from({ length: 8 }, (_, i) => [i, i + 1])) },
  'loop of three': { nodes: names(['Plan', 'Do', 'Check']), links: pairs([[0, 1], [1, 2], [2, 0]]) },
};
for (const [name, spec] of Object.entries(FLOWS)) {
  for (const direction of [undefined, 'right', 'down']) {
    test(`flow: ${name}, direction ${direction || 'auto'}`, () => {
      const d = layout({ type: 'flow', direction, ...spec }, area);
      assert.deepEqual(check(d), []);
      assert.equal(d.connectors.length, (spec.links || []).length);
    });
  }
}

// Random graphs find cases nobody thought of. The seed makes a failure repeatable.
test('flow: 300 random graphs keep boxes, labels and arrows apart', () => {
  let seed = 7;
  const random = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return seed % n; };
  const words = ['API', 'Đơn hàng', 'Payment service', 'Queue', 'Kiểm tra hồ sơ', 'Data warehouse', 'User'];
  let drawn = 0;
  for (let run = 0; run < 300; run++) {
    const n = 2 + random(8);
    const nodes = Array.from({ length: n }, (_, id) => ({ id, label: words[random(words.length)], shape: ['box', 'box', 'decision', 'database', 'pill'][random(5)] }));
    const links = Array.from({ length: random(n * 2) }, () => ({ from: random(n), to: random(n) }));
    let d;
    try { d = layout({ type: 'flow', nodes, links, direction: [undefined, 'right', 'down'][run % 3] }, area); } catch (e) { assert.match(e.message, /too much for one slide/); continue; }
    drawn++;
    assert.deepEqual(check(d), [], `run ${run}: ${JSON.stringify({ nodes, links })}`);
  }
  assert.ok(drawn > 200, `only ${drawn} of 300 fitted`);
});

test('flow: labels of 300 random trees stay inside the area and cover nothing', () => {
  let seed = 5;
  const random = (n) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor((seed / 2147483648) * n); };
  const words = ['API', 'Đơn hàng', 'Payment service', 'Kiểm tra hồ sơ', 'Customer portal'], labels = [undefined, 'Yes', 'gửi lại', 'publish event', 'đồng bộ dữ liệu'];
  for (let run = 0; run < 300; run++) {
    const n = 3 + random(5);
    const nodes = Array.from({ length: n }, (_, id) => ({ id, label: words[random(5)], shape: ['box', 'box', 'decision', 'database', 'pill'][random(5)] }));
    const links = Array.from({ length: n - 1 }, (_, i) => ({ from: random(i + 1), to: i + 1, label: labels[random(5)] }));
    if (random(2)) links.push({ from: n - 1, to: random(n - 1), label: 'retry' });
    let d;
    try { d = layout({ type: 'flow', nodes, links, direction: [undefined, 'right', 'down'][run % 3] }, area); } catch (e) { assert.match(e.message, /too much for one slide/); continue; }
    assert.deepEqual(check(d).filter((p) => /label/i.test(p)), [], `run ${run}: ${JSON.stringify({ nodes, links })}`);
  }
});

test('layers, timeline and compare keep everything apart', () => {
  const rows = [{ title: 'Clients', nodes: [{ id: 'web', label: 'Web' }, { id: 'ios', label: 'iOS' }] }, { title: 'API', nodes: [{ id: 'gw', label: 'Gateway' }] }, { title: 'Services', nodes: ['Orders', 'Payments', 'Catalog', 'Email'].map((label) => ({ id: label, label })) }, { title: 'Data', nodes: [{ id: 'pg', label: 'Postgres', shape: 'database' }, { id: 'rd', label: 'Redis', shape: 'database' }] }];
  const links = pairs([['web', 'gw'], ['ios', 'gw'], ['gw', 'Orders'], ['gw', 'Payments'], ['gw', 'Catalog'], ['gw', 'Email'], ['Orders', 'pg'], ['Catalog', 'rd'], ['gw', 'rd']]);
  assert.deepEqual(check(layout({ type: 'layers', rows, links }, area)), []);
  for (const n of [2, 4, 5, 6, 8, 11]) {
    const events = Array.from({ length: n }, (_, i) => ({ date: `Month ${i + 1}`, title: 'Delivery', detail: 'A short note' }));
    assert.deepEqual(check(layout({ type: 'timeline', events }, area)), [], `${n} events`);
  }
  for (const n of [2, 3, 4]) {
    const columns = Array.from({ length: n }, (_, i) => ({ title: `Option ${i + 1}`, items: ['Built by hand', 'Three days per month'] }));
    assert.deepEqual(check(layout({ type: 'compare', columns, arrow: n === 2 }, area)), [], `${n} columns`);
  }
});

test('bad input gets a message that says how to fix it', () => {
  const flow = (spec) => () => layout({ type: 'flow', ...spec }, area);
  assert.throws(() => layout({ type: 'pie' }, area), /Unknown diagram type "pie"/);
  assert.throws(flow({ nodes: [] }), /at least one node/);
  assert.throws(flow({ nodes: [{ id: 1, label: 'A' }, { id: 1, label: 'B' }] }), /share the id "1"/);
  assert.throws(flow({ nodes: names(['A']), links: pairs([[0, 9]]) }), /id "9"/);
  assert.throws(flow({ nodes: names(Array(40).fill('A fairly long label here')), links: pairs(Array.from({ length: 39 }, (_, i) => [0, i + 1])) }), /too much for one slide/);
  assert.throws(() => layout({ type: 'layers', rows: [{ title: 'A', nodes: names(['x', 'y']) }], links: pairs([[0, 1]]) }, area), /Use type "flow"/);
});

test('XML: arrows are attached to boxes, ids are unique and text is escaped', () => {
  const d = layout({ type: 'flow', nodes: [{ id: 'a', label: 'R&D <team>' }, { id: 'b', label: 'Kho dữ liệu', shape: 'database' }], links: pairs([['a', 'b']]) }, area);
  const xml = toXml(d, 50);
  const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)" name="([^"]*)"/g)];
  assert.equal(new Set(ids.map((m) => m[1])).size, ids.length);
  assert.ok(ids.every((m) => Number(m[1]) >= 50));
  const id = (name) => ids.find((m) => m[2] === name)[1];
  assert.ok(xml.includes(`<a:stCxn id="${id('Diagram: R&amp;D &lt;team&gt;')}" idx="3"/>`)); // right side of a box
  assert.ok(xml.includes(`<a:endCxn id="${id('Diagram: Kho dữ liệu')}" idx="2"/>`)); // left side of a cylinder
  assert.ok(xml.includes('<a:tailEnd type="triangle"'));
  assert.ok(!/<team>/.test(xml));
  assert.doesNotMatch(xml, /NaN|undefined|Infinity/);
});

// ---------- Into a deck ----------
const run = (code) => runStep(code, code.match(/onSlide: '([^']+)'/)?.slice(1) || []);
const SPEC = "type: 'flow', nodes: [{ id: 'a', label: 'Start' }, { id: 'b', label: 'End' }], links: [{ from: 'a', to: 'b' }]";

test('drawDiagram replaces the slide in place and keeps what was on it', async () => {
  const deck = await deckOf(['One', 'Two', 'Three']);
  const r = await run(`return await drawDiagram({ onSlide: '257#', ${SPEC} })`);
  assert.equal(r.ok, true, r.error);
  const { slideId } = JSON.parse(r.text);
  assert.deepEqual(deck.slides.map((s) => s.id), ['256#', slideId, '258#']);
  assert.deepEqual(deck.selected, [slideId]);
  const xml = await deck.xml(1);
  assert.match(xml, /<a:t>Two<\/a:t>/);
  assert.equal(xml.match(/<p:cxnSp>/g).length, 1);
  const ids = [...xml.matchAll(/<p:cNvPr[^>]*? id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length, 'shape ids on a slide must be unique');
  // Claude can read the result back with the helper it already knows.
  const { slides } = JSON.parse((await run('return await readSlides(2, 2)')).text);
  assert.deepEqual(slides[0].shapes.map((s) => s.type), ['GeometricShape', 'GeometricShape', 'GeometricShape', 'Line']);
  assert.ok(slides[0].shapes[1].box[1] >= 540 * 0.22 - 1, 'the diagram starts below the title');
});

test('drawDiagram leaves the deck alone when the diagram cannot be drawn', async () => {
  const deck = await deckOf(['One']);
  const r = await run("return await drawDiagram({ onSlide: '256#', type: 'flow', nodes: [{ id: 1, label: 'A' }], links: [{ from: 1, to: 2 }] })");
  assert.match(r.error, /id "2"/);
  assert.deepEqual(deck.log, []);
  assert.match((await run(`return await drawDiagram({ ${SPEC} })`)).error, /onSlide or afterSlide/);
});

test('drawDiagram adds a slide on older versions, and says so when it cannot draw on one', async () => {
  const deck = await deckOf(['One', 'Two'], { version: 4 });
  assert.match((await run(`return await drawDiagram({ onSlide: '256#', ${SPEC} })`)).error, /needs PowerPointApi 1\.8/);
  const r = await run(`return await drawDiagram({ afterSlide: '256#', title: 'How it works', ${SPEC} })`);
  assert.equal(r.ok, true, r.error);
  assert.equal(deck.slides.length, 3);
  assert.equal(deck.slides[1].id, JSON.parse(r.text).slideId);
  assert.match(await deck.xml(1), /How it works/);
});

test('replaces removes the old text in the same step, and only that', async () => {
  const deck = await deckOf(['Title']);
  await run("await PowerPoint.run(async (c) => { c.presentation.insertSlidesFromBase64((await (async () => { const p = new PptxGenJS(); p.layout = 'LAYOUT_WIDE'; const s = p.addSlide(); s.addText('Title', { x: 1, y: 0.3, w: 5, h: 1 }); s.addText('Old text', { x: 1, y: 2, w: 5, h: 1 }); s.addTable([[{ text: 'cell' }]], { x: 1, y: 4, w: 3 }); return p.write({ outputType: 'base64' }); })())); await c.sync(); })");
  const id = deck.slides[0].id;
  const { slides } = JSON.parse((await run('return await readSlides(1, 1)')).text);
  const old = slides[0].shapes.find((s) => s.text === 'Old text');
  const r = await run(`return await drawDiagram({ onSlide: '${id}', replaces: ['${old.id}'], ${SPEC} })`);
  assert.equal(r.ok, true, r.error);
  const xml = await deck.xml(0);
  assert.doesNotMatch(xml, /Old text/);
  assert.match(xml, /<a:t>Title<\/a:t>/);
  assert.match(xml, /<a:t>cell<\/a:t>/);
  const before = deck.slides[0].id;
  assert.match((await run(`return await drawDiagram({ onSlide: '${before}', replaces: ['999'], ${SPEC} })`)).error, /no such shape/);
  assert.equal(deck.slides[0].id, before);
});

test('slideShapes finds only top-level shapes, including groups', () => {
  const sp = (id, name) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}" descr="a > b"/></p:nvSpPr><p:spPr/></p:sp>`;
  const xml = `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:grpSpPr/>${sp(2, 'A')}<p:grpSp><p:nvGrpSpPr><p:cNvPr id="3" name="G"/></p:nvGrpSpPr><p:grpSpPr/>${sp(4, 'inside')}</p:grpSp>${sp(5, 'B')}<p:extLst><p:ext uri="x"/></p:extLst></p:spTree></p:cSld>`;
  const found = globalThis.diagram.slideShapes(xml);
  assert.deepEqual(found.map((s) => [s.id, s.name]), [['2', 'A'], ['3', 'G'], ['5', 'B']]);
  assert.equal(xml.slice(found[0].start, found[0].end), sp(2, 'A'));
});

test('a new slide uses the title layout of the deck, or a plain title when there is none', async () => {
  const code = `return await drawDiagram({ afterSlide: '256#', title: 'R&D <plan>', ${SPEC} })`;
  const deck = await deckOf(['One', 'Two']);
  const r = await run(code);
  assert.equal(r.ok, true, r.error);
  assert.deepEqual(deck.slides.map((s) => s.id), ['256#', JSON.parse(r.text).slideId, '257#'], 'the helper slide is gone again');
  assert.match(await deck.xml(1), /<p:ph type="title"\/>.*R&amp;D &lt;plan&gt;.*<p:cxnSp>/s);

  for (const layouts of [[], null]) { // no such layout, or Office cannot read it
    const other = await deckOf(['One']);
    other.layouts = layouts;
    assert.equal((await run(code)).ok, true);
    assert.equal(other.slides.length, 2);
    assert.match(await other.xml(1), /R&amp;D &lt;plan&gt;/);
  }
});

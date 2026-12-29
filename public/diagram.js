// Turns a description of a diagram into slide shapes. Claude says what the boxes and links are;
// this file decides where they go, so nothing overlaps and arrows never cross a box.
// All positions are in points. Colours are theme colours, so a diagram matches its deck.
(() => {
  const MAX_FONT = 18, MIN_FONT = 10;
  const PAD = 8; // space around text inside a box
  const TOO_MUCH = `This is too much for one slide, even with ${MIN_FONT}-point text. Shorten the labels, or split it into two diagrams.`;

  // ---------- Text ----------
  const NARROW = /[iljtfrI1.,:;'|!()[\] ]/, WIDE = /[mwMW@%]/, FULL = /[\u1100-\u11ff\u2e80-\ud7af\uf900-\ufaff\uff00-\uff60]|\p{Extended_Pictographic}/u;
  function textWidth(text, size, bold = false) {
    let em = 0;
    for (const ch of String(text).normalize('NFC')) {
      if (/\p{M}/u.test(ch)) continue;
      em += FULL.test(ch) ? 1.05 : NARROW.test(ch) ? 0.34 : WIDE.test(ch) ? 0.88 : /\p{Lu}/u.test(ch) ? 0.69 : 0.56;
    }
    return em * size * (bold ? 1.06 : 1);
  }
  function wrap(text, width, size, bold) {
    const lines = [];
    for (const part of String(text).split('\n')) {
      let line = '';
      for (const word of part.split(/\s+/).filter(Boolean)) {
        const next = line ? `${line} ${word}` : word;
        if (line && textWidth(next, size, bold) > width) { lines.push(line); line = word; } else line = next;
      }
      lines.push(line);
    }
    return lines;
  }
  // Same number of lines, but as even in length as possible: "Check the / form", not "Check the form / now".
  function wrapEvenly(text, width, size, bold) {
    const lines = wrap(text, width, size, bold);
    if (lines.length < 2) return lines;
    let best = lines;
    for (let w = width - size / 2; w > size * 2; w -= size / 2) {
      const next = wrap(text, w, size, bold);
      if (next.length > lines.length) break;
      best = next;
    }
    return best;
  }
  const widestWord = (text, size, bold) => Math.max(0, ...String(text).split(/\s+/).map((w) => textWidth(w, size, bold)));
  const lineHeight = (size) => size * 1.22;
  const detailSize = (size) => Math.max(MIN_FONT - 1, size - 3);

  // ---------- Colours ----------
  const accent = (n) => `accent${Math.min(6, Math.max(1, Math.round(Number(n)) || 1))}`;
  const tint = (n) => [accent(n), { lumMod: 20000, lumOff: 80000 }];
  const deep = (n) => [accent(n), { lumMod: 50000 }];
  const WHITE = ['FFFFFF'];
  // tx1 is whatever the deck uses for text, so this shows on light and dark slides alike.
  const ink = (dark) => (dark ? WHITE : ['tx1', { lumMod: 65000, lumOff: 35000 }]);
  const strongInk = (dark) => (dark ? WHITE : ['tx1']);

  // ---------- Boxes ----------
  const PRESET = { box: 'roundRect', decision: 'diamond', database: 'can', pill: 'flowChartTerminator' };
  // Connection points of each preset shape, as numbered by Office.
  const SITE = {
    roundRect: { top: 0, left: 1, bottom: 2, right: 3 },
    diamond: { top: 0, left: 1, bottom: 2, right: 3 },
    flowChartTerminator: { top: 0, left: 1, bottom: 2, right: 3 },
    can: { top: 1, left: 2, bottom: 3, right: 4 },
  };

  function boxSize(node, size, maxEm) {
    const small = detailSize(size);
    const prst = PRESET[node.shape] || PRESET.box;
    // A diamond only has room for text in its middle.
    const inner = Math.max(maxEm * size * (prst === 'diamond' ? 0.8 : 1), widestWord(node.label, size, true), node.detail ? widestWord(node.detail, small) : 0);
    const label = wrapEvenly(node.label, inner, size, true);
    const detail = node.detail ? wrapEvenly(node.detail, inner, small) : [];
    const textW = Math.max(...label.map((l) => textWidth(l, size, true)), ...detail.map((l) => textWidth(l, small)));
    const textH = label.length * lineHeight(size) + detail.length * lineHeight(small);
    if (prst === 'diamond') return { prst, w: textW * 1.75 + PAD * 2, h: textH * 1.9 + PAD * 2 };
    if (prst === 'can') return { prst, w: textW + PAD * 2, h: textH * 1.35 + PAD * 2 + 8 };
    if (prst === 'flowChartTerminator') return { prst, w: textW + PAD * 4, h: textH + PAD * 2 };
    return { prst, w: textW + PAD * 2, h: textH + PAD * 2 };
  }

  // ---------- Graph ----------
  function checkGraph(nodes, links) {
    if (!Array.isArray(nodes) || !nodes.length) throw new Error('The diagram needs at least one node.');
    const ids = new Set();
    for (const n of nodes) {
      if (n.id === undefined || !String(n.label ?? '').trim()) throw new Error('Every node needs an id and a label.');
      if (ids.has(n.id)) throw new Error(`Two nodes share the id "${n.id}".`);
      ids.add(n.id);
    }
    const seen = new Set();
    return (links || []).filter((l) => {
      for (const end of [l.from, l.to]) if (!ids.has(end)) throw new Error(`A link uses the id "${end}", but no node has it.`);
      const key = JSON.stringify([l.from, l.to]);
      if (l.from === l.to || seen.has(key)) return false;
      return seen.add(key);
    });
  }

  // Splits nodes into layers so that links point forward. Links that close a loop are marked `back`.
  function findLayers(nodes, links) {
    const out = new Map(nodes.map((n) => [n.id, []]));
    for (const l of links) out.get(l.from).push(l);
    const state = new Map(), order = [];
    const visit = (id) => {
      state.set(id, 1);
      for (const l of out.get(id)) {
        if (state.get(l.to) === 1) l.back = true;
        else if (!state.has(l.to)) visit(l.to);
      }
      state.set(id, 2);
      order.unshift(id);
    };
    const targets = new Set(links.map((l) => l.to));
    for (const n of nodes) if (!targets.has(n.id) && !state.has(n.id)) visit(n.id);
    for (const n of nodes) if (!state.has(n.id)) visit(n.id);

    const layer = new Map(nodes.map((n) => [n.id, 0]));
    const forward = links.filter((l) => !l.back);
    for (const id of order) for (const l of out.get(id)) if (!l.back) layer.set(l.to, Math.max(layer.get(l.to), layer.get(id) + 1));
    // Move a starting node next to what it feeds, which keeps its arrow short.
    for (const n of nodes) {
      const next = forward.filter((l) => l.from === n.id).map((l) => layer.get(l.to));
      if (next.length && !forward.some((l) => l.to === n.id)) layer.set(n.id, Math.min(...next) - 1);
    }
    const layers = [];
    for (const n of nodes) (layers[layer.get(n.id)] ||= []).push(n.id);
    return Array.from(layers, (l) => l || []).filter((l) => l.length);
  }

  const mean = (list) => list.reduce((a, b) => a + b, 0) / list.length;

  // Orders each layer by the average position of its neighbours, which removes most crossings.
  function untangle(layers, links) {
    const near = (id, other) => links.flatMap((l) => (l.from === id ? [l.to] : l.to === id ? [l.from] : [])).map((x) => other.indexOf(x)).filter((i) => i >= 0);
    const crossings = (ls) => {
      let count = 0;
      for (let i = 1; i < ls.length; i++) {
        const pairs = links.map((l) => [ls[i - 1].indexOf(l.from), ls[i].indexOf(l.to)]).filter(([a, b]) => a >= 0 && b >= 0);
        for (let a = 0; a < pairs.length; a++) for (let b = a + 1; b < pairs.length; b++) if ((pairs[a][0] - pairs[b][0]) * (pairs[a][1] - pairs[b][1]) < 0) count++;
      }
      return count;
    };
    let best = layers.map((l) => [...l]), bestCount = crossings(best);
    const work = best.map((l) => [...l]);
    for (let round = 0; round < 8 && bestCount; round++) {
      const down = round % 2 === 0;
      for (let k = 1; k < work.length; k++) {
        const i = down ? k : work.length - 1 - k;
        const other = work[down ? i - 1 : i + 1];
        const rank = new Map(work[i].map((id, at) => { const n = near(id, other); return [id, n.length ? mean(n) : at]; }));
        work[i].sort((a, b) => rank.get(a) - rank.get(b));
      }
      const count = crossings(work);
      if (count < bestCount) { bestCount = count; best = work.map((l) => [...l]); }
    }
    return best;
  }

  // Places items as close as possible to where they want to be, in order and without overlap.
  function settle(wanted, sizes, gap) {
    const offset = [];
    sizes.forEach((s, i) => offset.push(i ? offset[i - 1] + (sizes[i - 1] + s) / 2 + gap : 0));
    const blocks = [];
    wanted.forEach((w, i) => {
      blocks.push({ sum: w - offset[i], n: 1 });
      while (blocks.length > 1) {
        const b = blocks.at(-1), a = blocks.at(-2);
        if (a.sum / a.n <= b.sum / b.n) break;
        blocks.splice(-2, 2, { sum: a.sum + b.sum, n: a.n + b.n });
      }
    });
    return blocks.flatMap((b) => Array(b.n).fill(b.sum / b.n)).map((x, i) => x + offset[i]);
  }

  /**
   * Lays out layers of boxes. "main" runs along the arrows and "cross" runs across them, so
   * the same code draws left-to-right and top-to-bottom.
   */
  function layGraph({ nodes, links, layers, right, size, maxEm, crossGap, bandPad = 0, spread = 0 }) {
    const box = new Map();
    for (const n of nodes) box.set(n.id, { node: n, ...boxSize(n, size, maxEm) });
    // Same-size boxes look calmer, so plain boxes share one width and each layer shares one height.
    const plain = [...box.values()].filter((b) => b.prst !== 'diamond');
    const w = Math.max(0, ...plain.map((b) => b.w));
    const h = Math.max(0, ...plain.map((b) => b.h));
    for (const b of plain) { b.w = Math.max(w, 60); b.h = h; }
    for (const b of box.values()) { b.main = right ? b.w : b.h; b.cross = right ? b.h : b.w; }

    layers.forEach((ids, i) => ids.forEach((id) => { box.get(id).layer = i; }));
    const at = (id) => box.get(id);
    const ends = (id) => links.filter((l) => !l.back).flatMap((l) => (l.from === id ? [l.to] : l.to === id ? [l.from] : []));

    // Cross positions: start evenly spaced, then pull each box towards its neighbours.
    for (const ids of layers) {
      const sizes = ids.map((id) => at(id).cross);
      const total = sizes.reduce((a, b) => a + b, 0) + crossGap * (ids.length - 1);
      const extra = spread > total ? (spread - total) / ids.length : 0;
      let x = -(total + extra * (ids.length - 1)) / 2;
      ids.forEach((id, i) => { at(id).c = x + sizes[i] / 2; x += sizes[i] + crossGap + extra; });
    }
    if (!spread) {
      // Short links are good and straight ones are better, so a bend costs extra.
      const bends = () => links.reduce((sum, l) => { const d = l.back ? 0 : Math.abs(at(l.from).c - at(l.to).c); return sum + d + (d > 1 ? 40 : 0); }, 0);
      let best = Infinity, kept;
      for (let round = 0; round < 12; round++) {
        const down = round % 2 === 1;
        for (let k = 0; k < layers.length; k++) {
          const ids = layers[down ? k : layers.length - 1 - k];
          const wanted = ids.map((id) => {
            const l = at(id).layer;
            const side = ends(id).filter((o) => (down ? at(o).layer < l : at(o).layer > l)).map((o) => at(o).c);
            return side.length ? mean(side) : at(id).c;
          });
          settle(wanted, ids.map((id) => at(id).cross), crossGap).forEach((c, i) => { at(ids[i]).c = c; });
        }
        if (bends() < best - 0.5) { best = bends(); kept = new Map([...box].map(([id, b]) => [id, b.c])); }
      }
      for (const [id, c] of kept || []) at(id).c = c;
    }

    // Lanes: a link that skips layers needs a free line to run along, past the boxes between.
    const blocked = layers.map((ids) => ids.map((id) => [at(id).c - at(id).cross / 2 - 9, at(id).c + at(id).cross / 2 + 9]));
    const reserve = (lane, from, to) => { for (let i = from; i <= to; i++) blocked[i].push([lane - 9, lane + 9]); return lane; };
    const freeLane = (from, to, want) => {
      const walls = blocked.slice(from, to + 1).flat();
      const free = (c) => walls.every(([a, b]) => c <= a || c >= b);
      return [want, ...walls.flat()].filter(free).sort((a, b) => Math.abs(a - want) - Math.abs(b - want))[0];
    };
    // A link may leave and enter through the sides of its boxes when nothing in their layers is in the way.
    const sideLane = (a, b) => {
      const from = Math.min(a.layer, b.layer), to = Math.max(a.layer, b.layer);
      const walls = blocked.slice(from, to + 1).flat();
      const options = [];
      for (const dir of [1, -1]) {
        if ([a, b].some((x) => layers[x.layer].some((id) => (at(id).c - x.c) * dir > 0.5))) continue;
        const lane = dir > 0 ? Math.max(...walls.map((x) => x[1])) : Math.min(...walls.map((x) => x[0]));
        options.push({ lane, dir, cost: Math.abs(lane - a.c) + Math.abs(lane - b.c) });
      }
      return options.sort((x, y) => x.cost - y.cost)[0];
    };
    for (const l of links) {
      const a = at(l.from), b = at(l.to);
      const from = Math.min(a.layer, b.layer), to = Math.max(a.layer, b.layer);
      if (!l.back && to - from < 2) continue;
      const inner = l.back ? [] : blocked.slice(from + 1, to).flat();
      const clear = (c) => inner.every(([x, y]) => c <= x || c >= y);
      if (!l.back && (clear(b.c) || clear(a.c))) { l.lane = clear(b.c) ? b.c : a.c; continue; }
      const side = l.back || Math.abs(a.c - b.c) < 1 ? sideLane(a, b) : null;
      if (side) { l.lane = reserve(side.lane, from, to); l.side = side.dir; }
      else if (l.back) l.lane = reserve(Math.max(...blocked.slice(from, to + 1).flat().map((x) => x[1])), from, to);
      else l.lane = reserve(freeLane(from + 1, to - 1, (a.c + b.c) / 2), from + 1, to - 1);
    }

    // Tracks: links turn in the gap between layers. Turns that would overlap get separate tracks.
    const gaps = Array.from({ length: layers.length + 1 }, () => []); // gap i lies before layer i
    const turn = (gap, key, c1, c2) => {
      const lo = Math.min(c1, c2), hi = Math.max(c1, c2);
      const same = gaps[gap].find((t) => t.key === key);
      if (same) { same.lo = Math.min(same.lo, lo); same.hi = Math.max(same.hi, hi); return same; }
      const t = { key, lo, hi };
      gaps[gap].push(t);
      return t;
    };
    const outs = (id) => links.filter((l) => l.from === id && !l.side).length;
    for (const l of links) {
      const a = at(l.from), b = at(l.to);
      if (l.side) continue;
      if (l.back) { l.t1 = turn(a.layer + 1, l, a.c, l.lane); l.t2 = turn(b.layer, l, l.lane, b.c); }
      else {
        const lane = l.lane ?? b.c;
        if (Math.abs(lane - a.c) > 0.5) l.t1 = turn(a.layer + 1, outs(l.from) > 1 || l.lane !== undefined ? `from ${l.from}` : `to ${l.to}`, a.c, lane);
        if (Math.abs(lane - b.c) > 0.5) l.t2 = turn(b.layer, l, lane, b.c);
      }
    }
    const labelRoom = gaps.map(() => 0);
    for (const l of links) {
      if (!l.label || l.side) continue;
      const g = l.back ? at(l.from).layer + 1 : at(l.to).layer;
      const need = right ? textWidth(l.label, detailSize(size)) + 14 : lineHeight(detailSize(size)) + 6;
      labelRoom[g] = Math.max(labelRoom[g], Math.min(need, right ? 110 : 40));
    }
    const gapSize = gaps.map((turns, i) => {
      turns.sort((a, b) => a.lo - b.lo);
      const tracks = [];
      for (const t of turns) {
        let k = tracks.findIndex((end) => end + 4 < t.lo);
        if (k < 0) k = tracks.push(0) - 1;
        tracks[k] = t.hi;
        t.track = k;
      }
      const edge = i === 0 || i === layers.length;
      if (edge) return tracks.length ? 10 + tracks.length * 10 : 0;
      return Math.max(right ? 34 : 28, 12 + tracks.length * 10 + Math.max(16, labelRoom[i])) + bandPad * 2;
    });

    // Main positions.
    let m = gapSize[0];
    const starts = [];
    layers.forEach((ids, i) => {
      const depth = Math.max(...ids.map((id) => at(id).main));
      starts.push({ start: m, depth });
      for (const id of ids) at(id).m = m + depth / 2;
      m += depth + gapSize[i + 1];
    });
    const trackAt = (gap, t) => (gap === 0 ? gapSize[0] - 10 - t.track * 10 : starts[gap - 1].start + starts[gap - 1].depth + bandPad + 11 + t.track * 10);

    for (const l of links) {
      const a = at(l.from), b = at(l.to);
      if (l.side) {
        l.points = [[a.m, a.c + (l.side * a.cross) / 2], [a.m, l.lane], [b.m, l.lane], [b.m, b.c + (l.side * b.cross) / 2]];
        continue;
      }
      const S = [a.m + a.main / 2, a.c], E = [b.m - b.main / 2, b.c];
      const points = [S];
      const m1 = l.t1 && trackAt(a.layer + 1, l.t1), m2 = l.t2 && trackAt(b.layer, l.t2);
      const lane = l.lane ?? b.c;
      if (l.t1) points.push([m1, a.c], [m1, lane]);
      if (l.t2) points.push([m2, lane], [m2, b.c]);
      points.push(E);
      l.points = points;
    }
    const lanes = links.filter((l) => l.lane !== undefined).map((l) => l.lane);
    const cs = [...box.values()];
    const lo = Math.min(...cs.map((b) => b.c - b.cross / 2), ...lanes.map((x) => x - 4));
    const hi = Math.max(...cs.map((b) => b.c + b.cross / 2), ...lanes.map((x) => x + 4));
    return { box, links, starts, main: m, lo, hi, size, right };
  }

  const copy = (links) => links.map((l) => ({ from: l.from, to: l.to, label: l.label, dashed: l.dashed, back: l.back }));

  // Tries large text first and shrinks until the diagram fits.
  function bestFit(area, attempts) {
    for (let size = MAX_FONT; size >= MIN_FONT; size--) {
      for (const attempt of attempts) {
        for (const maxEm of [10, 8, 6.5]) {
          const g = attempt(size, maxEm);
          const width = g.right ? g.main : g.hi - g.lo, height = g.right ? g.hi - g.lo : g.main;
          if (width <= g.maxWidth && height <= area.height) return g;
        }
      }
    }
    throw new Error(TOO_MUCH);
  }

  function nodeShape(b, x, y, size) {
    const { node } = b;
    const solid = Boolean(node.emphasis);
    const color = solid ? WHITE : deep(node.color);
    // A no-break space keeps the last word from ending up alone on its own line.
    const words = String(node.label).split(' ');
    const tail = words.slice(-2).join(' ');
    const alone = words.length > 2 && textWidth(node.label, size, true) > b.w - PAD * 2 && textWidth(tail, size, true) < b.w - PAD * 2;
    const label = alone ? [...words.slice(0, -2), tail.replace(' ', '\u00a0')].join(' ') : node.label;
    const paras = [{ text: label, size, bold: true, color }];
    if (node.detail) paras.push({ text: node.detail, size: detailSize(size), color });
    return { key: node.id, name: `Diagram: ${node.label}`, prst: b.prst, x: x - b.w / 2, y: y - b.h / 2, w: b.w, h: b.h, fill: solid ? deep(node.color) : tint(node.color), line: [accent(node.color)], paras };
  }

  const hits = (a, b, pad = 0) => a.x < b.x + b.w + pad && b.x < a.x + a.w + pad && a.y < b.y + b.h + pad && b.y < a.y + a.h + pad;

  // Puts each link label beside its own line, inside the area, where it covers no box, label or other line.
  function placeLabels(links, nodes, size, right, dark, area) {
    const small = detailSize(size), labels = [];
    const strips = links.flatMap((l) => l.points.slice(1).map((p, i) => {
      const q = l.points[i];
      return { l, x: Math.min(p[0], q[0]) - 1, y: Math.min(p[1], q[1]) - 1, w: Math.abs(p[0] - q[0]) + 2, h: Math.abs(p[1] - q[1]) + 2 };
    }));
    for (const l of links) {
      if (!l.label) continue;
      const w = textWidth(l.label, small) + 6, h = lineHeight(small);
      const spots = [];
      const segments = l.points.slice(1).map((p, i) => [l.points[i], p]).reverse();
      for (const [p, q] of segments) {
        const mx = (p[0] + q[0]) / 2, my = (p[1] + q[1]) / 2;
        if (Math.abs(p[1] - q[1]) < 1) spots.push([mx - w / 2, my - h - 2], [mx - w / 2, my + 3]);
        else spots.push([mx + 4, my - h / 2], [mx - w - 4, my - h / 2]);
      }
      if (right) spots.push([l.points.at(-1)[0] - w - 8, l.points.at(-1)[1] - h - 2]);
      const inside = ([x, y]) => [Math.max(area.left, Math.min(x, area.left + area.width - w)), Math.max(area.top, Math.min(y, area.top + area.height - h))];
      const cost = ([x, y]) => {
        const r = { x, y, w, h };
        return nodes.filter((n) => hits(r, n)).length * 10 + labels.filter((n) => hits(r, n)).length * 10 + strips.filter((s) => hits(r, s)).length;
      };
      const [x, y] = spots.map(inside).map((s) => [cost(s), s]).sort((a, b) => a[0] - b[0])[0][1];
      labels.push({ name: `Diagram label: ${l.label}`, prst: 'rect', label: true, x, y, w, h, inset: 0, paras: [{ text: l.label, size: small, color: ink(dark) }] });
    }
    return labels;
  }

  function finishGraph(g, area, dark, { left = area.left, width = area.width } = {}) {
    // Put unused space into the gaps between layers, then centre the result.
    const room = g.right ? width : area.height;
    const stretch = g.starts.length > 1 ? Math.min(26, (room - g.main) / (g.starts.length - 1)) : 0;
    const main = g.main + stretch * (g.starts.length - 1);
// A bend stays the same distance after the layer before it.
    const grow = (m) => m + stretch * Math.max(0, g.starts.filter((s) => s.start + s.depth < m).length - 1);
    const m0 = (g.right ? left : area.top) + (room - main) / 2;
    const crossRoom = g.right ? area.height : width;
    const wide = g.stretchCross ? Math.max(1, Math.min(1.45, crossRoom / (g.hi - g.lo))) : 1;
    const c0 = (g.right ? area.top : left) + crossRoom / 2 - ((g.hi + g.lo) / 2) * wide;
    const xy = (m, c) => (g.right ? [m0 + m, c0 + c * wide] : [c0 + c * wide, m0 + m]);

    const shift = new Map(g.starts.map((s, i) => [i, stretch * i]));
    const nodes = [...g.box.values()].map((b) => nodeShape(b, ...xy(b.m + shift.get(b.layer), b.c), g.size));
    for (const l of g.links) {
      const last = l.points.length - 1;
      const a = g.box.get(l.from), b = g.box.get(l.to);
      if (l.side) {
        // The ends sit on the box edge, which does not move away from the box centre.
        const edge = (x) => xy(x.m + shift.get(x.layer), x.c).map((v, k) => v + (k === (g.right ? 1 : 0) ? (l.side * x.cross) / 2 : 0));
        l.points = [edge(a), xy(a.m + shift.get(a.layer), l.lane), xy(b.m + shift.get(b.layer), l.lane), edge(b)];
        continue;
      }
      l.points = l.points.map(([m, c], i) => {
        if (i === 0) return xy(m + shift.get(g.box.get(l.from).layer), c);
        if (i === last) return xy(m + shift.get(g.box.get(l.to).layer), c);
        return xy(grow(m), c);
      });
    }
    const labels = placeLabels(g.links, nodes, g.size, g.right, dark, area);
    const connectors = g.links.map((l) => ({
      from: l.from, to: l.to, dashed: Boolean(l.dashed), points: l.points, color: ink(dark),
      right: l.side ? !g.right : g.right, // whether the first leg is horizontal
      sides: g.right ? [['right', 'left'], ['bottom', 'bottom'], ['top', 'top']].at(l.side || 0) : [['bottom', 'top'], ['right', 'right'], ['left', 'left']].at(l.side || 0),
      name: `Diagram arrow: ${g.box.get(l.from).node.label} to ${g.box.get(l.to).node.label}`,
    }));
    return { nodes, labels, connectors, m0, shift };
  }

  // ---------- Diagram types ----------
  function flow(spec, area) {
    const { nodes } = spec;
    const links = checkGraph(nodes, spec.links);
    const layers = untangle(findLayers(nodes, links), links);
    const attempt = (right) => (size, maxEm) => ({
      ...layGraph({ nodes, links: copy(links), layers, right, size, maxEm, crossGap: right ? 22 : 26 }), maxWidth: area.width, stretchCross: true,
    });
    const tryFit = (...directions) => { try { return bestFit(area, directions.map(attempt)); } catch { return null; } };
    // A direction is a wish: a diagram that turns the other way is better than none.
    const one = spec.direction === 'down' ? tryFit(false) || tryFit(true) : spec.direction === 'right' ? tryFit(true) || tryFit(false) : tryFit(true, false);

    // A long chain in one row needs tiny text. Folding it into rows keeps it readable.
    const chain = layers.length > 4 && layers.every((l) => l.length === 1) && links.length === layers.length - 1 && !links.some((l) => l.back);
    const folded = chain && !(one?.size >= 14) ? foldChain(spec, area, layers.flat(), links) : null;
    if (folded && (!one || folded.size > one.size)) return folded;
    if (!one) throw new Error(TOO_MUCH);
    return pack(finishGraph(one, area, spec.dark));
  }

  function foldChain(spec, area, order, links) {
    const byId = new Map(spec.nodes.map((n) => [n.id, n]));
    for (let size = MAX_FONT; size >= MIN_FONT; size--) {
      for (const maxEm of [10, 8, 6.5]) {
        const boxes = order.map((id) => ({ node: byId.get(id), ...boxSize(byId.get(id), size, maxEm) }));
        const w = Math.max(...boxes.map((b) => b.w), 60), h = Math.max(...boxes.map((b) => b.h));
        const labelW = Math.max(0, ...links.map((l) => (l.label ? textWidth(l.label, detailSize(size)) + 16 : 0)));
        const gapX = Math.max(36, labelW), gapY = 34;
        const columns = Math.min(order.length, Math.floor((area.width + gapX) / (w + gapX)));
        if (columns < 2) continue;
        for (let rows = Math.ceil(order.length / columns); rows <= order.length / 2; rows++) {
          const cols = Math.ceil(order.length / rows);
          const height = rows * h + (rows - 1) * gapY;
          if (height > area.height) break;
          const gx = Math.min(gapX + 30, cols > 1 ? (area.width - cols * w) / (cols - 1) : gapX);
          const gy = Math.min(gapY + 26, rows > 1 ? (area.height - rows * h) / (rows - 1) : gapY);
          const x0 = area.left + (area.width - cols * w - (cols - 1) * gx) / 2, y0 = area.top + (area.height - rows * h - (rows - 1) * gy) / 2;
          // Rows alternate direction, so every arrow is one short straight line.
          const nodes = boxes.map((b, i) => {
            const row = Math.floor(i / cols), k = i % cols, col = row % 2 ? cols - 1 - k : k;
            return { ...nodeShape({ ...b, w: b.prst === 'diamond' ? b.w : w, h: b.prst === 'diamond' ? b.h : h }, x0 + col * (w + gx) + w / 2, y0 + row * (h + gy) + h / 2, size), row };
          });
          const connectors = links.map((l) => {
            const a = nodes[order.indexOf(l.from)], b = nodes[order.indexOf(l.to)];
            const side = a.row !== b.row ? ['bottom', 'top'] : a.x < b.x ? ['right', 'left'] : ['left', 'right'];
            const pt = (n, s) => [s === 'left' ? n.x : s === 'right' ? n.x + n.w : n.x + n.w / 2, s === 'top' ? n.y : s === 'bottom' ? n.y + n.h : n.y + n.h / 2];
            return { from: l.from, to: l.to, label: l.label, dashed: Boolean(l.dashed), sides: side, points: [pt(a, side[0]), pt(b, side[1])], right: a.row === b.row, color: ink(spec.dark), name: `Diagram arrow: ${byId.get(l.from).label} to ${byId.get(l.to).label}` };
          });
          return pack({ nodes, connectors, labels: placeLabels(connectors, nodes, size, false, spec.dark, area) });
        }
      }
    }
    return null;
  }

  function layers(spec, area) {
    const { rows } = spec;
    if (!Array.isArray(rows) || !rows.length || rows.some((r) => !r.nodes?.length)) throw new Error('Type "layers" needs rows, each with a title and nodes.');
    const nodes = rows.flatMap((r, i) => r.nodes.map((n) => ({ color: (i % 6) + 1, ...n })));
    const links = checkGraph(nodes, spec.links);
    const rowOf = new Map(rows.flatMap((r, i) => r.nodes.map((n) => [n.id, i])));
    for (const l of links) {
      if (rowOf.get(l.from) === rowOf.get(l.to)) throw new Error('In type "layers", links must join different rows. Use type "flow" for links inside a row.');
      l.back = rowOf.get(l.from) > rowOf.get(l.to);
    }
    const bandPad = 9;
    const g = bestFit(area, [(size, maxEm) => {
      const titleW = Math.min(130, Math.max(...rows.map((r) => widestWord(r.title || '', size, true)), 60) + 14);
      const maxWidth = area.width - titleW - 24;
      return { ...layGraph({ nodes, links: copy(links), layers: rows.map((r) => r.nodes.map((n) => n.id)), right: false, size, maxEm, crossGap: 18, bandPad, spread: maxWidth * 0.92 }), maxWidth, titleW };
    }]);
    // Bands need room above the first row and below the last one.
    const inner = { ...area, top: area.top + bandPad, height: area.height - bandPad * 2 };
    const done = finishGraph(g, inner, spec.dark, { left: area.left + g.titleW + 12, width: g.maxWidth });
    const bands = rows.map((r, i) => {
      const y = done.m0 + g.starts[i].start + done.shift.get(i) - bandPad, h = g.starts[i].depth + bandPad * 2;
      const color = strongInk(spec.dark);
      return [
        { name: `Diagram band: ${r.title || i + 1}`, prst: 'roundRect', round: 6000, x: area.left, y, w: area.width, h, fill: [spec.dark ? 'FFFFFF' : 'tx1', { alpha: 6000 }], paras: [] },
        { name: `Diagram row: ${r.title || i + 1}`, prst: 'rect', x: area.left + 10, y, w: g.titleW, h, align: 'l', inset: 2, paras: [{ text: r.title || '', size: g.size, bold: true, color }] },
      ];
    });
    return pack({ ...done, bands: bands.flat() });
  }

  function timeline(spec, area) {
    const { events } = spec;
    if (!Array.isArray(events) || events.length < 2) throw new Error('Type "timeline" needs at least two events.');
    const n = events.length, both = n > 5;
    for (let size = MAX_FONT; size >= MIN_FONT; size--) {
      // With cards on both sides, a card may be almost two steps wide.
      const small = detailSize(size), step = both ? (area.width + 12) / (n + 1) : area.width / n;
      const w = both ? step * 2 - 12 : step - 14, inner = w - PAD * 2;
      const x0 = both ? area.left + w / 2 : area.left + step / 2;
      if (events.some((e) => widestWord(e.title, size, true) > inner || widestWord(e.detail || '', small) > inner || textWidth(e.date || '', small, true) > step - 4)) continue;
      const cardH = Math.max(...events.map((e) => wrap(e.title, inner, size, true).length * lineHeight(size) + (e.detail ? wrap(e.detail, inner, small).length * lineHeight(small) : 0))) + PAD * 2;
      const dateH = lineHeight(small) + 2, stem = both ? dateH + 18 : 18;
      const above = both ? cardH + stem : dateH + 8, below = cardH + stem;
      if (above + below > area.height) continue;
      const axis = area.top + (area.height - above - below) / 2 + above;
      const nodes = [], labels = [], extra = [];
      extra.push({ name: 'Diagram axis', prst: 'rect', x: area.left, y: axis - 1.5, w: area.width, h: 3, fill: ink(spec.dark), paras: [] });
      events.forEach((e, i) => {
        const cx = x0 + step * i, up = both && i % 2 === 1;
        const y = up ? axis - stem - cardH : axis + stem;
        const color = e.color || 1;
        extra.push({ name: 'Diagram stem', prst: 'rect', x: cx - 0.75, y: up ? axis - stem : axis, w: 1.5, h: stem, fill: [accent(color)], paras: [] });
        extra.push({ name: `Diagram point: ${e.date || e.title}`, prst: 'ellipse', x: cx - 6, y: axis - 6, w: 12, h: 12, fill: deep(color), line: WHITE, paras: [] });
        labels.push({ name: `Diagram date: ${e.date || ''}`, prst: 'rect', label: true, x: cx - step / 2 + 2, y: up ? axis + 8 : axis - 8 - dateH, w: step - 4, h: dateH, inset: 0, paras: [{ text: e.date || '', size: small, bold: true, color: strongInk(spec.dark) }] });
        nodes.push(nodeShape({ node: { id: i, label: e.title, detail: e.detail, color, emphasis: e.emphasis }, prst: 'roundRect', w, h: cardH }, cx, y + cardH / 2, size));
      });
      return pack({ bands: extra, nodes, labels: labels.filter((l) => l.paras[0].text), connectors: [] });
    }
    throw new Error('This timeline is too much for one slide. Shorten the text or use fewer events.');
  }

  function compare(spec, area) {
    const { columns } = spec;
    if (!Array.isArray(columns) || columns.length < 2 || columns.length > 4) throw new Error('Type "compare" needs two to four columns.');
    const gap = spec.arrow ? 46 : 20;
    const w = (area.width - gap * (columns.length - 1)) / columns.length, inner = w - PAD * 4;
    for (let size = MAX_FONT; size >= MIN_FONT + 1; size--) {
      const headH = lineHeight(size + 1) * Math.max(...columns.map((c) => wrap(c.title, inner, size + 1, true).length)) + PAD * 2;
      const itemH = (t) => wrap(t, inner - size, size).length * lineHeight(size) + size * 0.5;
      const bodyH = Math.max(...columns.map((c) => (c.items || []).reduce((a, t) => a + itemH(t), 0))) + PAD * 3;
      if (headH + bodyH > area.height || columns.some((c) => widestWord(c.title, size + 1, true) > inner || (c.items || []).some((t) => widestWord(t, size) > inner - size))) continue;
      const h = Math.min(area.height, Math.max(headH + bodyH, Math.min(area.height, 170))), y = area.top + (area.height - h) / 2;
      const nodes = [], bands = [];
      columns.forEach((c, i) => {
        const x = area.left + i * (w + gap), color = c.color || i + 1;
        nodes.push({ key: `body${i}`, name: `Diagram: ${c.title} points`, prst: 'rect', x, y: y + headH, w, h: h - headH, fill: tint(color), align: 'l', anchor: 't', inset: PAD * 1.5, paras: (c.items || []).map((text) => ({ text, size, color: deep(color), bullet: true })) });
        nodes.push({ key: `head${i}`, name: `Diagram: ${c.title}`, prst: 'rect', x, y, w, h: headH, fill: deep(color), paras: [{ text: c.title, size: size + 1, bold: true, color: WHITE }] });
        if (spec.arrow && i) bands.push({ name: 'Diagram arrow', prst: 'rightArrow', x: x - gap + 8, y: y + h / 2 - 15, w: gap - 16, h: 30, fill: ink(spec.dark), paras: [] });
      });
      return pack({ nodes, bands, labels: [], connectors: [] });
    }
    throw new Error('This comparison is too much for one slide. Shorten the points or use fewer.');
  }

  const pack = ({ bands = [], nodes, labels, connectors }) => ({
    shapes: [...bands, ...nodes, ...labels], nodes, labels, connectors,
    size: Math.max(...nodes.flatMap((n) => n.paras.map((p) => p.size))),
  });

  const TYPES = { flow, layers, timeline, compare };
  function layout(spec, area) {
    const make = Object.hasOwn(TYPES, spec?.type) && TYPES[spec.type];
    if (!make) throw new Error(`Unknown diagram type "${spec?.type}". Use ${Object.keys(TYPES).join(', ')}.`);
    if (!(area?.width > 100 && area?.height > 60)) throw new Error('The area for the diagram is too small.');
    return make(spec, area);
  }

  // ---------- Slide XML ----------
  const emu = (pt) => Math.round(pt * 12700);
  const esc = (s) => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '').replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
  function fillXml(color) {
    if (!color) return '<a:noFill/>';
    const [name, mods = {}] = color;
    const inside = Object.entries(mods).map(([k, v]) => `<a:${k} val="${v}"/>`).join('');
    const tag = /^[0-9A-F]{6}$/.test(name) ? 'srgbClr' : 'schemeClr';
    return `<a:solidFill><a:${tag} val="${name}">${inside}</a:${tag}></a:solidFill>`;
  }
  function shapeXml(s, id) {
    const inset = emu(s.inset ?? 4);
    const paras = s.paras.length ? s.paras : [{ text: '', size: 10 }];
    const body = paras.map((p) => {
      const bullet = p.bullet ? `<a:pPr marL="${emu(p.size)}" indent="${-emu(p.size)}" algn="l"><a:spcAft><a:spcPts val="${Math.round(p.size * 50)}"/></a:spcAft><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>` : `<a:pPr algn="${s.align || 'ctr'}"/>`;
      const font = `lang="en-US" sz="${Math.round(p.size * 100)}" b="${p.bold ? 1 : 0}" dirty="0"`;
      if (!p.text) return `<a:p>${bullet}<a:endParaRPr ${font}/></a:p>`;
      const runs = String(p.text).split('\n').map((t) => `<a:r><a:rPr ${font}>${fillXml(p.color)}</a:rPr><a:t>${esc(t)}</a:t></a:r>`);
      return `<a:p>${bullet}${runs.join('<a:br/>')}</a:p>`;
    }).join('');
    const geometry = s.prst === 'roundRect' ? `<a:avLst><a:gd name="adj" fmla="val ${s.round ?? 12000}"/></a:avLst>` : '<a:avLst/>';
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(s.name)}"/><p:cNvSpPr${s.fill ? '' : ' txBox="1"'}/><p:nvPr/></p:nvSpPr>`
      + `<p:spPr><a:xfrm><a:off x="${emu(s.x)}" y="${emu(s.y)}"/><a:ext cx="${emu(s.w)}" cy="${emu(s.h)}"/></a:xfrm><a:prstGeom prst="${s.prst}">${geometry}</a:prstGeom>${fillXml(s.fill)}`
      + `<a:ln${s.line ? ' w="15875"' : ''}>${fillXml(s.line)}</a:ln></p:spPr>`
      + `<p:txBody><a:bodyPr wrap="${s.label ? 'none' : 'square'}" lIns="${inset}" tIns="${inset}" rIns="${inset}" bIns="${inset}" rtlCol="0" anchor="${s.anchor || 'ctr'}"><a:noAutofit/></a:bodyPr><a:lstStyle/>${body}</p:txBody></p:sp>`;
  }
  function connectorXml(c, id, ids, presets) {
    const S = c.points[0], E = [...c.points.at(-1)];
    const along = c.right ? 0 : 1, across = 1 - along;
    let prst = 'straightConnector1', guides = '';
    if (c.points.length > 2) {
      // Bends are stored as a share of the width and height, so neither may be zero.
      for (const k of [0, 1]) if (Math.abs(E[k] - S[k]) < 1) E[k] = S[k] + 1;
      const share = (v, k) => Math.round(((v - S[k]) / (E[k] - S[k])) * 100000);
      const five = c.points.length > 4;
      prst = five ? 'bentConnector5' : 'bentConnector3';
      const values = five ? [share(c.points[1][along], along), share(c.points[2][across], across), share(c.points[3][along], along)] : [share(c.points[1][along], along)];
      guides = values.map((v, i) => `<a:gd name="adj${i + 1}" fmla="val ${v}"/>`).join('');
    }
    const dx = E[0] - S[0], dy = E[1] - S[1];
    let frame, attrs = '';
    if (prst !== 'straightConnector1' && !c.right) {
      // A connector that leaves downwards is a sideways one turned by 90 degrees.
      const w = Math.abs(dy), h = Math.abs(dx);
      frame = [(S[0] + E[0] - w) / 2, (S[1] + E[1] - h) / 2, w, h];
      attrs = ` rot="5400000"${dy < 0 ? ' flipH="1"' : ''}${dx > 0 ? ' flipV="1"' : ''}`;
    } else {
      frame = [Math.min(S[0], E[0]), Math.min(S[1], E[1]), Math.abs(dx), Math.abs(dy)];
      attrs = `${dx < 0 ? ' flipH="1"' : ''}${dy < 0 ? ' flipV="1"' : ''}`;
    }
    const [from, to] = c.sides;
    const [x, y, w, h] = frame.map(emu);
    return `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="${esc(c.name)}"/><p:cNvCxnSpPr><a:stCxn id="${ids.get(c.from)}" idx="${SITE[presets.get(c.from)][from]}"/><a:endCxn id="${ids.get(c.to)}" idx="${SITE[presets.get(c.to)][to]}"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>`
      + `<p:spPr><a:xfrm${attrs}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/></a:xfrm><a:prstGeom prst="${prst}"><a:avLst>${guides}</a:avLst></a:prstGeom>`
      + `<a:ln w="19050">${fillXml(c.color)}<a:prstDash val="${c.dashed ? 'dash' : 'solid'}"/><a:round/><a:tailEnd type="triangle" w="med" len="med"/></a:ln></p:spPr></p:cxnSp>`;
  }
  function toXml(drawing, firstId) {
    let id = firstId;
    const ids = new Map(), presets = new Map();
    const shapes = drawing.shapes.map((s) => {
      if (s.key !== undefined) { ids.set(s.key, id); presets.set(s.key, s.prst); }
      return shapeXml(s, id++);
    });
    return shapes.join('') + drawing.connectors.map((c) => connectorXml(c, id++, ids, presets)).join('');
  }

  // Lists the shapes that sit directly on the slide, with their place in the XML.
  function slideShapes(xml) {
    const shapes = [];
    let depth = 0, open;
    const from = xml.indexOf('<p:spTree>');
    for (const m of xml.slice(from).matchAll(/<(\/?)([\w:]+)((?:"[^"]*"|'[^']*'|[^>"'])*?)(\/?)>/g)) {
      const [all, closing, tag, attributes, empty] = m;
      if (closing) {
        depth--;
        if (depth === 1 && open) { shapes.push({ ...open, end: from + m.index + all.length }); open = null; }
        if (depth === 0) break;
        continue;
      }
      if (depth === 1 && !empty && !/^p:(nvGrpSpPr|grpSpPr|extLst)$/.test(tag)) open = { start: from + m.index };
      if (tag === 'p:cNvPr' && open && open.id === undefined) {
        open.id = attributes.match(/ id="(\d+)"/)?.[1];
        open.name = attributes.match(/ name="([^"]*)"/)?.[1];
      }
      if (!empty) depth++;
    }
    return shapes;
  }

  // Takes out the shapes that a diagram replaces. `gone` holds { id, name } as Office reports them.
  function removeShapes(xml, gone) {
    const found = gone.map(({ id, name }) => {
      let match = slideShapes(xml).filter((s) => s.name === esc(name));
      if (match.length > 1) match = match.filter((s) => s.id === String(id));
      if (match.length !== 1) throw new Error(`Cannot find the shape "${name}" in the slide file. Draw without "replaces" and delete that shape yourself.`);
      if (new RegExp(`spid="${match[0].id}"`).test(xml)) throw new Error(`The shape "${name}" is animated. Draw without "replaces" and delete that shape yourself.`);
      return match[0];
    });
    for (const s of found.sort((a, b) => b.start - a.start)) xml = xml.slice(0, s.start) + xml.slice(s.end);
    return xml;
  }

  // Adds the drawing to the one slide inside an exported presentation file.
  async function addToFile(JSZip, base64, draw, gone = []) {
    const zip = await JSZip.loadAsync(base64, { base64: true });
    const slides = Object.keys(zip.files).filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f));
    if (slides.length !== 1) throw new Error(`Expected one slide in the file, found ${slides.length}.`);
    const size = (await zip.file('ppt/presentation.xml').async('string')).match(/<p:sldSz[^>]*?cx="(\d+)"[^>]*?cy="(\d+)"/);
    const drawing = draw(size ? { width: size[1] / 12700, height: size[2] / 12700 } : { width: 960, height: 540 });
    const xml = removeShapes(await zip.file(slides[0]).async('string'), gone);
    const top = Math.max(1, ...[...xml.matchAll(/<p:cNvPr[^>]*? id="(\d+)"/g)].map((m) => Number(m[1])));
    let end = xml.lastIndexOf('</p:spTree>');
    if (end < 0) throw new Error('Cannot read this slide.');
    // An extension list must stay last inside the shape tree.
    if (xml.slice(0, end).trimEnd().endsWith('</p:extLst>')) end = xml.lastIndexOf('<p:extLst', end);
    zip.file(slides[0], xml.slice(0, end) + toXml(drawing, top + 1) + xml.slice(end));
    return { base64: await zip.generateAsync({ type: 'base64', compression: 'DEFLATE' }), drawing };
  }

  // ---------- Into the open deck ----------
  const supports = (version) => Office.context.requirements.isSetSupported('PowerPointApi', version);

  async function slideIds(context) {
    const { slides } = context.presentation;
    slides.load('items/id');
    await context.sync();
    return slides.items.map((s) => s.id);
  }

  // Runs `add`, then returns the ids of the slides that appeared.
  async function newSlides(context, add) {
    const before = await slideIds(context);
    add();
    await context.sync();
    return (await slideIds(context)).filter((id) => !before.includes(id));
  }

  // The file of a new slide that uses the deck's own title-only layout, or null if there is none.
  async function titleOnlyFile(context, neighbour, title) {
    const { slides } = context.presentation;
    const master = slides.getItem(neighbour).slideMaster;
    master.load('id');
    master.layouts.load('items/id,items/type');
    await context.sync();
    const layoutId = master.layouts.items.find((l) => l.type === 'TitleOnly')?.id;
    if (!layoutId) return null;
    const [id] = await newSlides(context, () => slides.add({ layoutId, slideMasterId: master.id }));
    const slide = slides.getItem(id);
    try {
      slide.shapes.load('items/id,items/type');
      await context.sync();
      const holders = slide.shapes.items.filter((s) => s.type === 'Placeholder');
      for (const s of holders) s.placeholderFormat.load('type');
      await context.sync();
      const holder = holders.find((s) => /Title$/.test(s.placeholderFormat.type));
      if (!holder) return null;
      holder.textFrame.textRange.text = title;
      await context.sync();
      const exported = slide.exportAsBase64();
      await context.sync();
      return exported.value;
    } finally {
      slide.delete();
      await context.sync();
    }
  }

  // A plain slide, for Office versions and templates where the way above does not work.
  async function plainFile(title, size, dark) {
    const p = new PptxGenJS();
    p.defineLayout({ name: 'deck', width: size.width / 72, height: size.height / 72 });
    p.layout = 'deck';
    const s = p.addSlide();
    const [w, h] = [size.width / 72, size.height / 72];
    if (title) s.addText(title, { x: w * 0.05, y: h * 0.06, w: w * 0.9, h: h * 0.12, fontSize: 28, bold: true, fontFace: '+mj-lt', color: dark ? 'FFFFFF' : 'tx1', valign: 'middle' });
    return p.write({ outputType: 'base64' });
  }

  /**
   * Draws on a slide (onSlide) or on a new slide behind another one (afterSlide).
   * Office.js cannot attach arrows to boxes, but a slide file can. So the slide is exported,
   * the shapes are written into the file, and the result takes the place of the original.
   */
  async function draw(api, { onSlide, afterSlide, title, area, replaces = [], slideSize, ...spec }) {
    const target = onSlide || afterSlide;
    if (!target || (onSlide && afterSlide)) throw new Error('Give either onSlide or afterSlide, with a slide id.');
    if (onSlide && !supports('1.8')) throw new Error('Drawing on an existing slide needs PowerPointApi 1.8. Use afterSlide, which adds a new slide.');
    if (replaces.length && !onSlide) throw new Error('"replaces" works only together with onSlide.');
    const plan = ({ width, height }) => layout(spec, area || { left: width * 0.05, top: height * 0.22, width: width * 0.9, height: height * 0.7 });
    // Try the layout first, so a diagram that cannot be drawn leaves the deck untouched.
    if (afterSlide) plan(slideSize || { width: 960, height: 540 });

    let file, gone = [];
    if (onSlide) {
      await api.run(async (context) => {
        const slide = context.presentation.slides.getItem(onSlide);
        const exported = slide.exportAsBase64();
        slide.shapes.load('items/id,items/name');
        await context.sync();
        file = exported.value;
        gone = replaces.map((id) => {
          const shape = slide.shapes.items.find((s) => s.id === String(id));
          if (!shape) throw new Error(`"replaces" has the shape id "${id}", but the slide has no such shape.`);
          return { id: shape.id, name: shape.name };
        });
      });
    } else {
      try {
        if (title && supports('1.8')) file = await api.run((context) => titleOnlyFile(context, afterSlide, title));
      } catch (e) {
        if (e.message === 'Step was stopped') throw e; // otherwise go on: some slides have no readable layout
      }
      file ||= await plainFile(title, slideSize || { width: 960, height: 540 }, spec.dark);
    }
    const { base64, drawing } = await addToFile(JSZip, file, plan, gone);

    return api.run(async (context) => {
      const { presentation } = context;
      const added = await newSlides(context, () => presentation.insertSlidesFromBase64(base64, { formatting: 'UseDestinationTheme', targetSlideId: target }));
      if (added.length !== 1) throw new Error(`Expected one new slide, found ${added.length}. Check the deck before trying again.`);
      if (onSlide) presentation.slides.getItem(onSlide).delete();
      if (supports('1.5')) presentation.setSelectedSlides(added);
      await context.sync();
      return { slideId: added[0], fontSize: drawing.size, note: onSlide ? 'The slide was replaced, so its old id is gone. Use this slideId.' : 'A new slide was added.' };
    });
  }

  globalThis.diagram = { layout, toXml, addToFile, slideShapes, draw };
})();

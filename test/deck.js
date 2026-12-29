// Test helpers: slide files, decks built from them, and running a step the way the pane does.
import { createRequire } from 'node:module';
import '../public/slides.js';
import '../public/diagram.js';
import '../public/runner.js';
import './fake-powerpoint.js';

const require = createRequire(import.meta.url);
globalThis.JSZip = require('jszip');
globalThis.PptxGenJS = require('pptxgenjs');

// A slide with a title, or with whatever `draw` puts on it.
export function slideFile(title, draw) {
  const p = new globalThis.PptxGenJS();
  p.layout = 'LAYOUT_WIDE';
  const s = p.addSlide();
  s.addText(title, { x: 0.5, y: 0.4, w: 12, h: 0.8 });
  draw?.(s);
  return p.write({ outputType: 'base64' });
}
export async function deckOf(titles, options) {
  return globalThis.fakePowerPoint(globalThis.JSZip, await Promise.all(titles.map((t) => slideFile(t))), options);
}
export const runStep = (code, edits, more) => globalThis.runner.runCode(code, { hostName: 'PowerPoint', edits, ...more });

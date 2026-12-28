// Runs the code Claude writes, with a time limit and a way to stop it.
(() => {
  const MAX_RESULT = 60000;
  const AsyncFunction = (async () => {}).constructor;

  // JavaScript cannot be killed from outside. But useful code has to call context.sync(),
  // so once a step is over its sync() calls fail and the code cannot touch the document again.
  function guard(api, isOver) {
    const run = (...args) => {
      const batch = args.pop();
      return api.run(...args, async (context) => {
        const original = context.sync;
        context.sync = (value) => (isOver() ? Promise.reject(new Error('Step was stopped')) : original.call(context, value));
        // Put it back, because a context can be reused by a later step.
        try { return await batch(context); } finally { context.sync = original; }
      });
    };
    return Object.create(api, { run: { value: run } });
  }

  const HAS_TEXT = new Set(['GeometricShape', 'TextBox', 'Placeholder']);

  // Reads many slides in a few round trips. One bad shape fails a whole batch, so a failed
  // batch is retried slide by slide, then shape by shape.
  async function readSlides(api, from = 1, to = from + 19) {
    return api.run(async (context) => {
      const { slides } = context.presentation;
      slides.load('items/id');
      await context.sync();
      const picked = slides.items.slice(from - 1, to);
      const FIELDS = 'items/id,items/name,items/type,items/left,items/top,items/width,items/height';
      for (const s of picked) s.shapes.load(FIELDS);
      await context.sync();

      const out = picked.map((s, i) => ({
        slide: from + i,
        id: s.id,
        shapes: s.shapes.items.map((h) => ({ id: h.id, name: h.name, type: h.type, box: [h.left, h.top, h.width, h.height].map(Math.round) })),
      }));

      const fill = async (jobs, split) => {
        try {
          for (const j of jobs) j.load();
          await context.sync();
          for (const j of jobs) j.save();
        } catch (e) {
          if (e.message === 'Step was stopped') throw e;
          if (jobs.length > 1) for (const part of split(jobs)) await fill(part, (p) => p.map((j) => [j]));
          else if (jobs[0]) jobs[0].note.unreadable = true;
        }
      };
      const bySlide = (jobs) => [...new Set(jobs.map((j) => j.slide))].map((n) => jobs.filter((j) => j.slide === n));

      const textJob = (slide, shape, note) => {
        let range;
        return { slide, note, load() { range = shape.textFrame.textRange; range.load('text'); }, save() { if (range.text) note.text = range.text; } };
      };
      const first = [], second = [];
      picked.forEach((s, i) => s.shapes.items.forEach((shape, k) => {
        const note = out[i].shapes[k];
        let part;
        if (HAS_TEXT.has(shape.type)) first.push(textJob(i, shape, note));
        else if (shape.type === 'Table') first.push({ slide: i, note, load() { part = shape.getTable(); part.load('values'); }, save() { note.table = part.values; } });
        else if (shape.type === 'Group') {
          first.push({
            slide: i, note,
            load() { part = shape.group.shapes; part.load('items/id,items/name,items/type'); },
            save() {
              note.items = part.items.map((h) => ({ id: h.id, name: h.name, type: h.type }));
              part.items.forEach((h, n) => { if (HAS_TEXT.has(h.type)) second.push(textJob(i, h, note.items[n])); });
            },
          });
        }
      }));
      await fill(first, bySlide);
      await fill(second, bySlide);
      return { totalSlides: slides.items.length, slides: out };
    });
  }

  function describe(value) {
    if (typeof value?.image === 'string') return { ok: true, image: value.image.replace(/^data:image\/png;base64,/, '') };
    let text = (typeof value === 'string' ? value : JSON.stringify(value)) ?? 'undefined';
    if (text.length > MAX_RESULT) text = `${text.slice(0, MAX_RESULT)}\n[cut: ${text.length} characters in total]`;
    return { ok: true, text };
  }

  async function runCode(code, { hostName, signal, limit = 180000 }) {
    let over = false, timer;
    const api = guard(globalThis[hostName], () => over);
    const stopped = new Promise((resolve) => {
      const end = (error) => { over = true; resolve({ ok: false, error }); };
      timer = setTimeout(() => end(`Stopped after ${limit / 1000} seconds. It may have been partly applied, so check first. Then do less per step, and never call context.sync() inside a loop.`), limit);
      if (signal?.aborted) end('Stopped by the user');
      signal?.addEventListener('abort', () => end('Stopped by the user'), { once: true });
    });
    const work = (async () => {
      try {
        if (over) return { ok: false, error: 'Stopped by the user' };
        // Helpers that Claude's code can call by name.
        const helpers = {
          readSlides: (from, to) => readSlides(api, from, to),
          drawDiagram: (spec) => globalThis.diagram.draw(api, spec),
        };
        return describe(await new AsyncFunction(hostName, ...Object.keys(helpers), code)(api, ...Object.values(helpers)));
      } catch (e) {
        // Office errors name the failing statement in debugInfo.
        const info = e?.debugInfo ? ` ${JSON.stringify(e.debugInfo).slice(0, 1500)}` : '';
        return { ok: false, error: `${e?.name || 'Error'}: ${e?.message || e}${info}` };
      }
    })();
    try {
      return await Promise.race([work, stopped]);
    } finally {
      clearTimeout(timer);
      over = true;
    }
  }

  globalThis.runner = { runCode, readSlides };
})();

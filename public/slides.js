// Reads slides, and looks at them again after a change. PowerPoint only.
(() => {
  const supports = (version) => Office.context.requirements.isSetSupported('PowerPointApi', version);

  const HAS_TEXT = new Set(['GeometricShape', 'TextBox', 'Placeholder']);

  // Reads many slides in a few round trips. One bad shape fails a whole batch, so a failed
  // batch is retried slide by slide, then shape by shape.
  async function read(api, from = 1, to = from + 19) {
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

  const ids = (api) => api.run(async (context) => {
    const { slides } = context.presentation;
    slides.load('items/id');
    await context.sync();
    return slides.items.map((s) => s.id);
  });

  // Finds what is likely wrong from the shape boxes alone. The picture shows the rest.
  function findProblems(shapes, size) {
    const problems = [];
    const label = (s) => `"${s.name}"${s.text ? ` (${s.text.slice(0, 30)})` : ''}`;
    if (size) {
      for (const s of shapes) {
        const [x, y, w, h] = s.box;
        if (x < -1 || y < -1 || x + w > size.width + 1 || y + h > size.height + 1) problems.push(`${label(s)} goes past the edge of the slide`);
      }
    }
    const texts = shapes.filter((s) => s.text?.trim() && s.type !== 'Line');
    texts.forEach((a, i) => {
      for (const b of texts.slice(i + 1)) {
        const [ax, ay, aw, ah] = a.box, [bx, by, bw, bh] = b.box;
        const w = Math.min(ax + aw, bx + bw) - Math.max(ax, bx), h = Math.min(ay + ah, by + bh) - Math.max(ay, by);
        if (w <= 0 || h <= 0) continue;
        const smaller = Math.min(aw * ah, bw * bh);
        // Text placed fully inside a card is a normal design, not a mistake.
        if (w * h > smaller * 0.1 && w * h < smaller * 0.98) problems.push(`${label(a)} overlaps ${label(b)}`);
      }
    });
    return problems.slice(0, 12);
  }

  const MAX_PICTURES = 4;

  async function within(patience, work) {
    let timer;
    const late = new Promise((_, reject) => { timer = setTimeout(() => reject(new Error('it took too long')), patience); });
    try { return await Promise.race([work(), late]); } finally { clearTimeout(timer); }
  }

  // Pictures and likely problems of the slides that a step changed or added.
  async function look(api, before, edits, patience = 30000) {
    if (!supports('1.8')) return { note: 'No pictures: this PowerPoint version cannot take them. Read the slides back to check.' };
    const work = async () => {
      const now = await ids(api);
      const changed = now.filter((id) => edits.includes(id) || !before.includes(id));
      const shown = changed.slice(0, MAX_PICTURES);
      if (!shown.length) return {};
      const { pictures, size } = await api.run(async (context) => {
        const { presentation } = context;
        const jobs = shown.map((id) => presentation.slides.getItem(id).getImageAsBase64({ width: 960 }));
        const page = supports('1.10') ? presentation.pageSetup : null;
        page?.load('slideWidth,slideHeight');
        await context.sync();
        return { pictures: jobs.map((j) => j.value), size: page && { width: page.slideWidth, height: page.slideHeight } };
      });
      const lines = [];
      for (const id of shown) {
        const n = now.indexOf(id) + 1;
        const [slide] = (await read(api, n, n)).slides;
        const problems = findProblems(slide.shapes, size);
        lines.push(`Slide ${n} (id ${id})${problems.length ? `, possible problems:\n- ${problems.join('\n- ')}` : ''}`);
      }
      if (changed.length > shown.length) lines.push(`${changed.length - shown.length} more changed slides are not shown. Look at them before you finish.`);
      return { images: pictures, note: `Pictures of the slides after this step, in this order:\n${lines.join('\n')}` };
    };
    // The step itself worked, so a missing picture must not turn it into a failure.
    try {
      return await within(patience, work);
    } catch (e) {
      return { note: `The step ran, but its slides could not be shown: ${e.message}` };
    }
  }

  const canUndo = () => supports('1.8');

  /**
   * Remembers how slides were before Claude changed them, for one user request.
   * Call before() and after() around every step that changes slides. Without after(), the step did not run.
   */
  function makeUndo(api, patience = 60000) {
    const saved = new Map(); // slide id -> its copy
    const added = new Set(); // slides that Claude added
    const lost = new Set(); // changed or deleted without a copy
    const order = []; // every slide seen, in the order of the deck before the first step
    const newId = new Map(); // slide id -> id of the restored slide
    let start = [], copies = new Map(), uncopied = [], adds = false, moved = false;
    // When a slide without a copy is gone, a new one may be all that is left of it, so Restore must not remove any.
    const spareNew = (now) => { if ([...lost].some((id) => !now.includes(id))) added.clear(); };

    return {
      get any() { return canUndo() && saved.size + added.size > 0; },
      get copied() { return saved.size; },
      get lost() { return lost.size; },

      /** Returns the ids of slides that could not be copied. Throws when the step must not run. */
      async before(edits, code) {
        uncopied = [];
        const taken = copies = new Map();
        start = await within(patience, () => ids(api));
        start.forEach((id, i) => { if (!order.includes(id)) order.splice(i ? order.indexOf(start[i - 1]) + 1 : 0, 0, id); });
        const unknown = edits.filter((id) => !start.includes(id));
        if (unknown.length) throw new Error(`there is no slide with id ${unknown.join(', ')} in "edits". Read the slides again and use their exact ids.`);
        // A step without such a call adds nothing, so a slide that appears meanwhile is the user's.
        adds = /drawDiagram|insertSlidesFromBase64|\.add\(/.test(code);
        if (!canUndo()) return [];
        let late = false;
        const copy = async (some) => {
          const files = await api.run(async (context) => {
            const jobs = some.map((id) => context.presentation.slides.getItem(id).exportAsBase64());
            await context.sync();
            return jobs.map((j) => j.value);
          });
          // Once it is late the step runs, so this copy may already hold its changes.
          if (!late) some.forEach((id, i) => taken.set(id, files[i]));
        };
        const need = [...new Set(edits)].filter((id) => !saved.has(id) && !added.has(id) && !lost.has(id));
        try {
          await within(patience, async () => {
            for (let i = 0; i < need.length && !late; i += 10) {
              const some = need.slice(i, i + 10);
              // One bad slide fails all ten, so then copy them one by one.
              await copy(some).catch(async () => { for (const id of some) if (!late) await copy([id]).catch(() => {}); });
            }
          });
        } catch { late = true; }
        return uncopied = need.filter((id) => !taken.has(id));
      },

      async after() {
        for (const [id, file] of copies) saved.set(id, file);
        for (const id of uncopied) lost.add(id);
        const now = await within(patience, () => ids(api));
        for (const id of start) if (!now.includes(id) && !saved.has(id) && !added.has(id)) lost.add(id);
        if (adds) for (const id of now) if (!start.includes(id)) added.add(id);
        spareNew(now);
        const kept = now.filter((id) => start.includes(id));
        if (start.filter((id) => now.includes(id)).some((id, i) => id !== kept[i])) moved = true;
      },

      // Puts the saved slides back where they were and removes the ones Claude added. Returns the numbers of the restored slides.
      restore: () => api.run(async (context) => {
        const { presentation } = context;
        const list = async () => { presentation.slides.load('items/id'); await context.sync(); return presentation.slides.items.map((s) => s.id); };
        presentation.slideMasters.load('items/id');
        let now = await list();
        const oneTheme = presentation.slideMasters.items.length === 1;
        for (const [id, file] of [...saved].sort((a, b) => order.indexOf(a[0]) - order.indexOf(b[0]))) {
          const ahead = order.slice(0, order.indexOf(id)).reverse();
          const here = now.includes(id);
          const target = here && !moved ? id : ahead.map((a) => newId.get(a) || a).find((a) => now.includes(a) && !added.has(a)); // Claude may have moved the ones it added
          // Keeping the source formatting would copy the theme into the deck, so do it only when themes can differ.
          presentation.insertSlidesFromBase64(file, { formatting: (here && !moved) || oneTheme ? 'UseDestinationTheme' : 'KeepSourceFormatting', targetSlideId: target });
          await context.sync();
          const next = await list();
          const fresh = next.filter((x) => !now.includes(x));
          if (fresh.length !== 1) throw new Error(`Expected one restored slide, found ${fresh.length}. Check the deck.`);
          newId.set(id, fresh[0]);
          saved.delete(id); // if a later slide fails, a second try goes on from there
          if (here) presentation.slides.getItem(id).delete();
          now = await list();
        }
        spareNew(now);
        for (const id of added) if (now.includes(id)) presentation.slides.getItem(id).delete();
        await context.sync();
        added.clear();
        moved = false;
        if (newId.size && supports('1.5')) { presentation.setSelectedSlides([newId.values().next().value]); await context.sync(); }
        now = await list();
        return [...newId.values()].filter((id) => now.includes(id)).map((id) => now.indexOf(id) + 1).sort((a, b) => a - b);
      }),
    };
  }

  globalThis.slideTools = { read, ids, look, findProblems, makeUndo, canUndo };
})();

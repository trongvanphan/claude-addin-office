// Runs the code Claude writes, with a time limit and a way to stop it.
(() => {
  const MAX_RESULT = 60000;
  const AsyncFunction = (async () => {}).constructor;

  // JavaScript cannot be killed from outside. But useful code has to call context.sync(),
  // so once a step is over its sync() calls fail and the code cannot touch the document again.
  // sync() stays replaced, because code that nobody waited for can still call it later.
  const originals = new WeakMap(); // context -> its own sync, for a context that a later step uses again
  function guard(api, isOver, busy) {
    const track = (work) => {
      busy.add(work);
      const done = () => busy.delete(work);
      work.then(done, done);
      return work;
    };
    const run = (...args) => {
      const batch = args.pop();
      return track(api.run(...args, async (context) => {
        const original = originals.get(context) ?? context.sync;
        originals.set(context, original);
        context.sync = (value) => {
          if (isOver()) return Promise.reject(new Error('Step was stopped'));
          return track(Promise.resolve(original.call(context, value)));
        };
        if (isOver()) throw new Error('Step was stopped');
        const value = await batch(context);
        // Office sends what is still waiting when the batch returns, so a stopped step must not return.
        if (isOver()) throw new Error('Step was stopped');
        return value;
      }));
    };
    return Object.create(api, { run: { value: run } });
  }

  function describe(value) {
    if (typeof value?.image === 'string') {
      const { image, ...rest } = value;
      const images = [image.replace(/^data:image\/[\w.+-]+;base64,/, '')];
      return Object.keys(rest).length ? { ...describe(rest), images } : { ok: true, images };
    }
    let text = (typeof value === 'string' ? value : JSON.stringify(value)) ?? 'undefined';
    if (text.length > MAX_RESULT) text = `${text.slice(0, MAX_RESULT)}\n[cut: ${text.length} characters in total]`;
    return { ok: true, text };
  }

  // What a step must not reach by name: the page with its settings and key, and ways to send something.
  // Elements count too, because a browser makes a variable of every id. Together with strict mode this keeps
  // ordinary code out. Code can still be written to get around it, so files from strangers need more care.
  const HIDDEN = ['window', 'self', 'globalThis', 'top', 'parent', 'frames', 'opener', 'document', 'location', 'navigation', 'history', 'open',
    'localStorage', 'sessionStorage', 'indexedDB', 'fetch', 'XMLHttpRequest', 'WebSocket', 'RTCPeerConnection', 'webkitRTCPeerConnection',
    'setInterval', 'requestAnimationFrame', 'runner', 'risk', 'tracking', 'slideTools', 'diagram', 'files', 'marked', 'DOMPurify'];
  const elements = () => [...(globalThis.document?.querySelectorAll('[id]') ?? [])].map((el) => el.id).filter((id) => /^\w+$/.test(id) && id !== 'new'); // new is a word of the language

  function compile(code, names) {
    const hidden = new Set([...HIDDEN, ...elements()]);
    // The inner block lets the code use a hidden name for a variable of its own.
    return new AsyncFunction(...names, ...[...hidden].filter((name) => !names.includes(name)), `"use strict"; {\n${code}\n}`);
  }

  // Calls that change a deck. A step that has one must say which slides it changes, so they can be shown afterwards.
  const CHANGES = /\bdrawDiagram\(|\bslides\.add\(|\.(insertSlidesFromBase64|delete|clear|moveTo|applyLayout|applyTo|setZOrder|setSolidColor|addTextBox|addGeometricShape|addLine|addTable|addGroup|ungroup|deleteText|setImage)\(|\.(text|left|top|width|height|rotation|visible|bold|italic|underline|size|color|font\.name)\s*[-+*/]?=(?![=>])|\bObject\.assign\((?!\s*\{)/;
  const ADDS = /drawDiagram|insertSlidesFromBase64|\bslides\.add\(/;
  const CHANGES_WORD = /\.(insert\w+|delete|clear|acceptAll\w*|rejectAll\w*)\(/;

  /**
   * Runs one step. `edits` lists the slides a PowerPoint step changes ([] when it only adds slides);
   * after such a step the result also holds pictures of the slides as they are now.
   * `onStart` tells that the code really starts, and `afterCode` runs between the code and the pictures.
   */
  async function runCode(code, { hostName, signal, limit = 180000, edits, attachments = [], onStart, afterCode }) {
    const deck = hostName === 'PowerPoint';
    if (deck && !edits && CHANGES.test(code)) {
      return { ok: false, error: 'Not run: this step looks like it changes slides. Call it again with "edits": the ids of the slides it changes or deletes, or [] if it only adds slides.' };
    }
    if (deck && edits && !edits.length && CHANGES.test(code) && !ADDS.test(code)) {
      return { ok: false, error: 'Not run: this step looks like it changes slides that exist, but "edits" is empty, so the user could not restore them. Call it again with the ids of these slides in "edits". If it changes none, name the slides it works on.' };
    }
    if (hostName === 'Word' && edits === false && CHANGES_WORD.test(code)) {
      return { ok: false, error: 'Not run: this step looks like it changes the document. Call it again with "edits": true.' };
    }
    let over = false, timer;
    const busy = new Set(); // run() and sync() calls that are still running
    const api = guard(globalThis[hostName], () => over, busy);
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
        const common = { attachments, setTimeout: (f, ms, ...values) => setTimeout(() => f(...values), ms) }; // a timer would give the page to `this`
        const helpers = !deck ? common : {
          ...common,
          readSlides: (from, to) => slideTools.read(api, from, to),
          drawDiagram: (spec) => {
            // Without this the slide would have no copy to restore.
            if (spec.onSlide && !edits.includes(spec.onSlide)) throw new Error('Put the id from onSlide in "edits" too.');
            return diagram.draw(api, spec);
          },
        };
        const before = deck && edits ? await slideTools.ids(api) : null;
        onStart?.();
        const value = await compile(code, [hostName, ...Object.keys(helpers)])(api, ...Object.values(helpers));
        // forEach(async ...) and a run() without await return before their work is done. Wait for that work too.
        while (busy.size) { await Promise.allSettled(busy); await new Promise((r) => { setTimeout(r); }); }
        clearTimeout(timer); // the step is done; taking pictures has its own limit
        await afterCode?.();
        return { ...describe(value), ...(before && await slideTools.look(api, before, edits)) };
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

  globalThis.runner = { runCode };
})();

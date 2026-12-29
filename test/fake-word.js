// A stand-in for Word: a list of paragraphs that remembers for each edit whether it was tracked.
(() => {
  globalThis.fakeWord = (paragraphs, { mode = 'Off' } = {}) => {
    const doc = { paragraphs: [...paragraphs], mode, edits: [] };
    globalThis.Word = {
      async run(batch) {
        let jobs = [];
        const loaded = (values) => {
          const o = { load() { jobs.push(() => Object.assign(o, values())); return o; } };
          return o;
        };
        const change = (n, how) => { jobs.push(() => { const text = how(doc.paragraphs[n]); doc.edits.push([doc.paragraphs[n], doc.mode, text]); doc.paragraphs[n] = text; }); };
        const found = (n, words) => Object.assign(loaded(() => ({ text: words, isNullObject: false })), {
          insertText: (text, where) => { if (where !== 'Replace') throw new Error('InvalidArgument'); change(n, (old) => old.replace(words, () => text)); },
          delete: () => change(n, (old) => old.replace(words, '')),
        });
        const search = (ns, words) => { const c = loaded(() => ({ items: ns().filter((n) => doc.paragraphs[n].toLowerCase().includes(words.toLowerCase())).map((n) => found(n, words)) })); return c; };
        const all = () => doc.paragraphs.map((_, n) => n);
        const paragraph = (n) => Object.assign(loaded(() => ({ text: doc.paragraphs[n], isNullObject: n >= doc.paragraphs.length, style: 'Normal', styleBuiltIn: 'Normal' })), {
          getNextOrNullObject: () => paragraph(n + 1),
          search: (words) => search(() => [n], words),
          insertText: (text, where) => { if (where !== 'Replace') throw new Error('InvalidArgument'); change(n, () => text); },
          getReviewedText: () => { const r = {}; jobs.push(() => { r.value = doc.paragraphs[n]; }); return r; },
        });
        const document = loaded(() => { document.seen = doc.mode; return {}; });
        Object.defineProperty(document, 'changeTrackingMode', {
          get() { if (!document.seen) throw new Error('PropertyNotLoaded'); return document.seen; },
          set(value) { jobs.push(() => { if (doc.locked) throw new Error('AccessDenied'); doc.mode = value; }); },
        });
        document.body = Object.assign(loaded(() => ({ text: doc.paragraphs.join('\n') })), {
          paragraphs: Object.assign(loaded(() => ({ items: all().map((n) => { const p = paragraph(n); p.text = doc.paragraphs[n]; return p; }) })), { getFirst: () => paragraph(0) }),
          search: (words) => search(all, words),
          getReviewedText: () => { const r = {}; jobs.push(() => { r.value = doc.paragraphs.join('\n'); }); return r; },
          insertParagraph(text) { jobs.push(() => { doc.paragraphs.push(text); doc.edits.push([text, doc.mode]); }); },
        });
        const context = { document, sync: async () => { const now = jobs; jobs = []; for (const j of now) j(); } };
        const value = await batch(context);
        await context.sync();
        return value;
      },
    };
    return doc;
  };
})();

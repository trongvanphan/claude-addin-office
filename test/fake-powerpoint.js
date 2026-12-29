// A stand-in for PowerPoint that keeps every slide as a real one-slide file. It is strict in the
// same way as Office: a property can be read only after load() and sync(), and calls run at sync().
// It is a classic script, because the pane test also runs it inside a browser.
(() => {
  const text = (xml) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join(' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');

  const escape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const TITLE = '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="609600" y="365125"/><a:ext cx="10972800" cy="838200"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>';

  globalThis.fakePowerPoint = (JSZip, files, { version = 10 } = {}) => {
    let nextId = 256;
    const newSlide = (base64) => ({ id: `${nextId++}#`, base64 });
    const deck = { slides: files.map(newSlide), selected: [], syncs: 0, log: [], picture: 'iVBORw0KGgo=', masters: 1, layouts: [{ id: 'L1', type: 'Title' }, { id: 'L6', type: 'TitleOnly' }] };
    const find = (id) => {
      const at = deck.slides.findIndex((s) => s.id === id);
      if (at < 0) throw new Error('SlideNotFound');
      return at;
    };
    const slideXml = async (base64) => (await JSZip.loadAsync(base64, { base64: true })).file('ppt/slides/slide1.xml').async('string');
    deck.xml = (n) => slideXml(deck.slides[n].base64);
    const edit = async (base64, change) => {
      const zip = await JSZip.loadAsync(base64, { base64: true });
      const name = 'ppt/slides/slide1.xml';
      zip.file(name, change(await zip.file(name).async('string')));
      return zip.generateAsync({ type: 'base64' });
    };
    const SHAPE = /<p:(sp|cxnSp|pic)>(.*?)<\/p:\1>/gs;
    const shapeId = (part) => part.match(/<p:cNvPr[^>]*? id="(\d+)"/)[1];

    function makeContext() {
      let jobs = [];
      const later = (job) => { jobs.push(job); };
      const result = (job) => {
        const r = { ready: false, get value() { if (!r.ready) throw new Error('ValueNotLoaded'); return r.v; } };
        later(async () => { r.v = await job(); r.ready = true; });
        return r;
      };
      // An object whose properties appear only after load() and sync().
      const proxy = (read, extra = {}) => {
        const values = {};
        const target = Object.defineProperties({}, Object.getOwnPropertyDescriptors(extra));
        // For a property that can also be set, which needs a getter of its own.
        target.loaded = new Proxy(values, { get(v, key) { if (key in v) return v[key]; throw new Error(`PropertyNotLoaded: ${key}`); } });
        target.load = (names) => { later(async () => { Object.assign(values, await read(names)); }); return target; };
        return new Proxy(target, {
          get(t, key) {
            if (key in t) return t[key];
            if (key in values) return values[key];
            if (typeof key === 'symbol' || key === 'then' || key === 'toJSON') return undefined;
            throw new Error(`PropertyNotLoaded: ${key}`);
          },
        });
      };

      const change = (id, shape, how) => later(async () => {
        const s = deck.slides[find(id)];
        let hit = false;
        s.base64 = await edit(s.base64, (xml) => xml.replace(SHAPE, (part) => (shapeId(part) === shape ? (hit = true, how(part)) : part)));
        if (!hit) throw new Error('ShapeNotFound');
      });
      const shapeOf = (id, part, tag) => {
        const [, left, top, width, height] = (part.match(/<a:off x="(-?\d+)" y="(-?\d+)"\/>\s*<a:ext cx="(\d+)" cy="(\d+)"/) || [0, 0, 0, 0, 0]).map((v) => v / 12700);
        const [, name] = part.match(/<p:cNvPr[^>]*? name="([^"]*)"/);
        const holder = part.match(/<p:ph type="(\w+)"/)?.[1];
        const me = shapeId(part);
        const range = proxy(async () => ({ text: text(part) }), {
          set text(value) { change(id, me, (p) => p.replace(/<a:p>.*<\/a:p>|<a:p\/>/s, `<a:p><a:r><a:t>${escape(value)}</a:t></a:r></a:p>`)); },
          get text() { return range.loaded.text; },
        });
        // Position and size can be set, one <a:off>/<a:ext> number at a time.
        const box = {};
        for (const [key, value, pattern] of [['left', left, /(<a:off x=")-?\d+/], ['top', top, /(<a:off x="-?\d+" y=")-?\d+/], ['width', width, /(<a:ext cx=")\d+/], ['height', height, /(<a:ext cx="\d+" cy=")\d+/]]) {
          Object.defineProperty(box, key, { enumerable: true, get: () => value, set: (v) => { change(id, me, (p) => p.replace(pattern, (_, start) => start + Math.round(v * 12700))); } });
        }
        return Object.defineProperties({
          id: me, name: text(`<a:t>${name}</a:t>`),
          type: holder ? 'Placeholder' : tag === 'cxnSp' ? 'Line' : tag === 'pic' ? 'Image' : 'GeometricShape',
          load() {},
          textFrame: { load() {}, textRange: range },
          placeholderFormat: proxy(async () => { if (!holder) throw new Error('InvalidArgument'); return { type: 'Title' }; }),
          delete: () => change(id, me, () => ''),
        }, Object.getOwnPropertyDescriptors(box));
      };
      const shapes = (id) => proxy(async () => {
        const xml = await slideXml(deck.slides[find(id)].base64);
        return { items: [...xml.matchAll(SHAPE)].map(([part, tag]) => shapeOf(id, part, tag)) };
      }, { getItem: (shape) => ({ delete: () => change(id, shape, () => '') }) });
      const slide = (id) => proxy(async () => ({ id: deck.slides[find(id)].id, index: find(id) }), {
        shapes: shapes(id),
        slideMaster: proxy(async () => ({ id: 'master' }), { layouts: proxy(async () => { if (!deck.layouts) throw new Error('Slide does not have a Layout'); return { items: deck.layouts }; }) }),
        exportAsBase64: () => result(async () => { if (deck.noExport?.includes(id)) throw new Error('GeneralException'); return deck.slides[find(id)].base64; }),
        getImageAsBase64: () => result(async () => { const s = deck.slides[find(id)]; return deck.render ? deck.render(s.base64) : deck.picture; }),
        delete: () => later(async () => { deck.log.push(`delete ${id}`); deck.slides.splice(find(id), 1); }),
        moveTo: (index) => later(async () => { const [s] = deck.slides.splice(find(id), 1); deck.slides.splice(index, 0, s); }),
      });
      const presentation = {
        slides: proxy(async () => ({ items: deck.slides.map((s) => { const p = slide(s.id); Object.defineProperty(p, 'id', { value: s.id }); return p; }) }), {
          getItem: slide,
          getItemAt: (n) => slide(deck.slides[n].id),
          add: ({ layoutId } = {}) => later(async () => {
            if (layoutId && !deck.layouts.some((l) => l.id === layoutId)) throw new Error('LayoutNotFound');
            deck.slides.push(newSlide(await edit(deck.slides[0].base64, (xml) => xml.replace(/(<\/p:grpSpPr>).*(<\/p:spTree>)/s, `$1${TITLE}$2`))));
          }),
        }),
        slideMasters: proxy(async () => ({ items: Array.from({ length: deck.masters }, (_, i) => ({ id: `m${i}` })) })),
        pageSetup: proxy(async () => ({ slideWidth: 960, slideHeight: 540 })),
        getSelectedSlides: () => proxy(async () => ({ items: deck.selected.map((id) => { const p = slide(id); Object.defineProperty(p, 'id', { value: id }); return p; }) }), { getItemAt: (n) => slide(deck.selected[n]) }),
        setSelectedSlides: (ids) => later(async () => { ids.forEach(find); deck.selected = ids; }),
        insertSlidesFromBase64: (base64, { targetSlideId, formatting } = {}) => later(async () => {
          deck.formatting = formatting;
          await slideXml(base64); // a broken file fails here
          if (deck.failInsert && --deck.failInsert === 0) throw new Error('GeneralException');
          const at = targetSlideId ? find(targetSlideId) + 1 : 0;
          const added = newSlide(base64);
          deck.log.push(`insert ${added.id}`);
          deck.slides.splice(at, 0, added);
        }),
      };
      return {
        presentation,
        sync: async () => {
          deck.syncs++;
          const now = jobs;
          jobs = [];
          for (const job of now) await job();
        },
      };
    }

    globalThis.PowerPoint = { run: async (batch) => { const c = makeContext(); const value = await batch(c); await c.sync(); return value; } };
    globalThis.Office ??= {};
    globalThis.Office.context = { requirements: { isSetSupported: (name, v) => /Api$/.test(name) && Number(v.split('.')[1]) <= version }, document: {} };
    return deck;
  };
})();

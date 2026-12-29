// Turns files the user attaches into something Claude can read: pictures, PDFs or text.
(() => {
  const MAX_TOTAL = 20 * 1024 * 1024; // the server takes 30 MB, and base64 adds a third
  const MAX_TEXT = 200000; // characters for one file
  const MAX_EDGE = 2000; // pixels; Claude gains little from more
  const SMALL = 3e6; // bytes; a picture up to this size goes as it is

  const PICTURES = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp' };
  const OFFICE = new Set(['docx', 'pptx', 'xlsx']);
  const TEXT = new Set(['txt', 'md', 'csv', 'tsv', 'json', 'xml', 'yaml', 'yml', 'html', 'svg', 'log', 'sql', 'js', 'ts', 'py', 'java', 'cs', 'sh', 'css']);
  const ACCEPT = [...Object.keys(PICTURES), 'pdf', ...OFFICE, ...TEXT].map((x) => `.${x}`).join(',');

  // ---------- Text out of Office files ----------
  const NAMED = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const decode = (s) => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (all, e) => {
    if (e[0] !== '#') return NAMED[e] ?? all;
    const code = /^#x/i.test(e) ? parseInt(e.slice(2), 16) : Number(e.slice(1));
    return code <= 0x10ffff ? String.fromCodePoint(code) : all;
  });
  // Walks the text, breaks and ends of paragraphs, cells and rows in document order.
  function flowText(xml, ns) {
    let out = '';
    const cells = []; // where each open table cell starts, because tables can be nested
    xml = xml.replace(new RegExp(`<${ns}:tabs>.*?</${ns}:tabs>`, 'gs'), ''); // tab stops, not tabs
    for (const [, text, tag] of xml.matchAll(new RegExp(`<${ns}:t(?:\\s[^>]*)?>([^<]*)</${ns}:t>|<(/?${ns}:(?:p|tc|tr|tab|br))(?=[\\s/>])[^>]*>`, 'g'))) {
      if (text !== undefined) out += decode(text);
      else if (tag === `${ns}:tab`) out += '\t';
      else if (tag === `${ns}:br` || tag === `/${ns}:p`) out += '\n';
      else if (tag === `${ns}:tc`) cells.push(out.length);
      else if (tag === `/${ns}:tc`) { const at = cells.pop(); out = `${out.slice(0, at)}${out.slice(at).trim().replace(/\n/g, ' / ')}\t`; }
      else if (tag === `/${ns}:tr`) out = `${out.replace(/\t$/, '')}\n`;
    }
    return out.replace(/\n{3,}/g, '\n\n').trim();
  }
  const read = (zip, path) => zip.file(path)?.async('string') ?? '';
  const numbered = (zip, pattern) => Object.keys(zip.files).map((f) => f.match(pattern)).filter(Boolean).sort((a, b) => a[1] - b[1]);

  async function docxText(zip) {
    const notes = [];
    for (const [part, title] of [['footnotes', 'Footnotes'], ['comments', 'Comments']]) {
      const text = flowText(await read(zip, `word/${part}.xml`), 'w');
      if (text) notes.push(`\n\n[${title}]\n${text}`);
    }
    return flowText(await read(zip, 'word/document.xml'), 'w') + notes.join('');
  }

  async function pptxText(zip) {
    const out = [];
    // The order of the slides is in the presentation, not in the file names.
    const links = new Map([...(await read(zip, 'ppt/_rels/presentation.xml.rels')).matchAll(/<Relationship\b[^>]*>/g)].map(([r]) => [r.match(/ Id="([^"]*)"/)?.[1], r.match(/ Target="([^"]*)"/)?.[1]]));
    const order = [...(await read(zip, 'ppt/presentation.xml')).matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map((m) => links.get(m[1])?.split('/').pop());
    for (const [i, file] of order.entries()) {
      const rels = await read(zip, `ppt/slides/_rels/${file}.rels`);
      const notes = rels.match(/notesSlides\/(notesSlide\d+\.xml)/)?.[1];
      out.push(`[Slide ${i + 1}]\n${flowText(await read(zip, `ppt/slides/${file}`), 'a')}`);
      const said = notes && flowText(await read(zip, `ppt/notesSlides/${notes}`), 'a').replace(/\n?(\d+|<number>|‹#›)$/, '').trim(); // ends with the slide number
      if (said) out.push(`[Notes of slide ${i + 1}]\n${said}`);
    }
    return out.join('\n\n');
  }

  const column = (ref) => [...ref.replace(/\d+/, '')].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  async function xlsxText(zip) {
    const strings = [...(await read(zip, 'xl/sharedStrings.xml')).matchAll(/<si>(.*?)<\/si>/gs)]
      .map(([, si]) => [...si.replace(/<rPh.*?<\/rPh>/gs, '').matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => decode(t[1])).join(''));
    const links = new Map([...(await read(zip, 'xl/_rels/workbook.xml.rels')).matchAll(/<Relationship\b[^>]*>/g)].map(([r]) => [r.match(/ Id="([^"]*)"/)?.[1], r.match(/ Target="([^"]*)"/)?.[1]]));
    const out = [];
    for (const [sheet] of (await read(zip, 'xl/workbook.xml')).matchAll(/<sheet\b[^>]*>/g)) {
      const name = decode(sheet.match(/ name="([^"]*)"/)?.[1] || '');
      const path = links.get(sheet.match(/ r:id="([^"]*)"/)?.[1]);
      if (!path) continue;
      const xml = await read(zip, path.startsWith('/') ? path.slice(1) : `xl/${path}`);
      const rows = [...xml.matchAll(/<row\b[^>]*?(?:\/>|>(.*?)<\/row>)/gs)].map(([, row = '']) => {
        const cells = [];
        for (const [, attributes, inner = ''] of row.matchAll(/<c\b([^>]*?)(?:\/>|>(.*?)<\/c>)/gs)) {
          const type = attributes.match(/ t="(\w+)"/)?.[1];
          const value = decode((inner.match(/<v>([^<]*)<\/v>/) || inner.match(/<t(?:\s[^>]*)?>([^<]*)<\/t>/))?.[1] ?? '');
          const at = attributes.match(/ r="([A-Z]+\d+)"/)?.[1];
          cells[at ? column(at) : cells.length] = type === 's' ? strings[value] : type === 'b' ? (value === '1' ? 'TRUE' : 'FALSE') : value;
        }
        return Array.from(cells, (c) => c ?? '').join('\t');
      });
      out.push(`[Sheet ${name}]\n${rows.join('\n').trim()}`);
    }
    return `(Dates may appear as day numbers, counted from 1900.)\n${out.join('\n\n')}`;
  }

  // ---------- Reading one file ----------
  const extension = (name) => name.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1] || '';
  const toBase64 = (blob) => new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result.slice(r.result.indexOf(',') + 1));
    r.onerror = () => reject(new Error('Cannot read this file.'));
    r.readAsDataURL(blob);
  });

  async function readPicture(file, mediaType) {
    let bitmap;
    try { bitmap = await createImageBitmap(file); } catch { throw new Error(`${file.name} is not a picture this browser can open.`); }
    const { width, height } = bitmap;
    const scale = Math.min(1, MAX_EDGE / Math.max(width, height));
    const small = scale === 1 && file.size < SMALL;
    let blob = file;
    if (!small || !/png|jpeg/.test(mediaType)) { // Office takes only PNG and JPEG
      const canvas = new OffscreenCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)));
      const pen = canvas.getContext('2d');
      pen.drawImage(bitmap, 0, 0, canvas.width, canvas.height);
      blob = small && await canvas.convertToBlob({ type: 'image/png' });
      if (!blob || blob.size > SMALL) {
        pen.globalCompositeOperation = 'destination-over';
        pen.fillStyle = '#fff'; // JPEG has no transparency
        pen.fillRect(0, 0, canvas.width, canvas.height);
        blob = await canvas.convertToBlob({ type: 'image/jpeg', quality: 0.88 });
      }
      mediaType = blob.type;
    }
    const data = await toBase64(blob);
    bitmap.close();
    return { kind: 'image', name: file.name, mediaType, data, width, height };
  }

  function decodeText(bytes) {
    const [a, b] = bytes;
    if (a === 0xff && b === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
    if (a === 0xfe && b === 0xff) return new TextDecoder('utf-16be').decode(bytes);
    return new TextDecoder().decode(bytes);
  }

  /** Reads a File. `getZip` loads JSZip when an Office file needs it. */
  async function readFile(file, getZip) {
    if (file.size > MAX_TOTAL) throw new Error(`${file.name} is larger than 20 MB.`);
    if (!file.size) throw new Error(`${file.name} is empty.`);
    const ext = extension(file.name);
    const picture = PICTURES[ext] || (Object.values(PICTURES).includes(file.type) && file.type);
    if (picture) return readPicture(file, picture);
    if (ext === 'pdf') {
      const head = await file.slice(0, 1024).text();
      if (!head.includes('%PDF-')) throw new Error(`${file.name} is not a PDF file.`);
      return { kind: 'pdf', name: file.name, mediaType: 'application/pdf', data: await toBase64(file) };
    }
    let text;
    if (OFFICE.has(ext)) {
      let zip;
      try { zip = await (await getZip()).loadAsync(await file.arrayBuffer()); } catch { throw new Error(`Cannot open ${file.name}. It may be damaged or protected with a password.`); }
      text = await { docx: docxText, pptx: pptxText, xlsx: xlsxText }[ext](zip);
      if (text) text = `(Text only. Pictures, charts and layout in this file are not included.)\n${text}`;
    } else if (TEXT.has(ext) || file.type.startsWith('text/')) text = decodeText(new Uint8Array(await file.arrayBuffer())).trim();
    else if (/^(doc|ppt|xls|xlsm|odt|ods|odp)$/.test(ext)) throw new Error(`Cannot read .${ext} files. Save it as docx, pptx, xlsx or PDF first.`);
    else throw new Error(`Cannot read ${file.name}. Use a picture, PDF, Word, Excel, PowerPoint or text file.`);
    if (!text) throw new Error(`${file.name} has no text to read. If it is a scan, save it as PDF.`);
    if (text.length > MAX_TEXT) text = `${text.slice(0, MAX_TEXT)}\n[cut: ${text.length} characters in total]`;
    return { kind: 'text', name: file.name, data: text };
  }

  globalThis.files = { readFile, ACCEPT, MAX_TOTAL };
})();

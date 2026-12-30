// The security policy does not stop the page from going to another site, which could take text of the document along.
globalThis.navigation?.addEventListener('navigate', (ev) => { if (new URL(ev.destination.url).origin !== location.origin) ev.preventDefault(); });

const $ = (id) => document.getElementById(id);
const token = document.querySelector('meta[name=pane-token]').content;
const log = $('log');

let host, apis = '', sessionId, controller;
let queue = Promise.resolve(); // Claude may ask for several steps at once; they run one at a time
let restoreRow = null; // only the last request that changed slides can be restored
let news = ''; // something Claude has to know with the next message, not shown to the user
let attached = []; // files waiting to go with the next message
let reading = null; // while files are being read: a promise that says whether all of them could be used
let pictures = []; // pictures sent in this chat, for Claude's code to place

const post = (path, body, signal) => fetch(path, {
  method: 'POST', signal, body: JSON.stringify(body),
  headers: { 'Content-Type': 'application/json', 'X-Pane-Token': token },
});

const RESTARTED = 'The server restarted. Close this pane and open it again.';

const IDEAS = {
  PowerPoint: ['Turn this slide into a diagram', 'Shorten the text on this slide', 'Add a summary slide at the end'],
  Word: ['Summarize this document', 'Rewrite the selected text more clearly', 'Find typos and unclear passages'],
  Excel: ['Explain this table', 'Add a total row with formulas', 'Find unusual numbers'],
};
const HINTS = {
  PowerPoint: 'Claude can read and edit the open presentation.',
  Word: 'Claude can read and edit the open document.',
  Excel: 'Claude can read and edit the open workbook.',
};

function make(tag, cls = '', text = '') {
  const el = document.createElement(tag);
  el.className = cls;
  el.textContent = text;
  return el;
}

function icon(name) {
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
  const use = document.createElementNS('http://www.w3.org/2000/svg', 'use');
  use.setAttribute('href', `#i-${name}`);
  svg.append(use);
  return svg;
}

// Runs a change to the log and stays at the bottom, unless the user scrolled up to read.
function keepScroll(change) {
  const stick = log.scrollHeight - log.scrollTop - log.clientHeight < 80;
  const value = change();
  if (stick) log.scrollTop = log.scrollHeight;
  return value;
}

function add(cls, text = '', tag = 'div') {
  const el = make(tag, cls, text);
  keepScroll(() => log.append(el));
  return el;
}

function setButton(running) {
  $('send').replaceChildren(icon(running ? 'stop' : 'send'));
  $('send').title = running ? 'Stop' : 'Send';
  $('send').setAttribute('aria-label', $('send').title);
  $('new').disabled = running;
  if (restoreRow) restoreRow.querySelector('button').disabled = running; // never while Claude may change slides
  document.body.classList.toggle('running', running);
}

function supportedApis() {
  const sets = { Word: ['WordApi', 'WordApiDesktop'], Excel: ['ExcelApi'], PowerPoint: ['PowerPointApi'] }[host];
  return sets.map((name) => {
    let best = null;
    for (let i = 1; i <= 30; i++) if (Office.context.requirements.isSetSupported(name, `1.${i}`)) best = `1.${i}`;
    return best && `${name} ${best}`;
  }).filter(Boolean).join(', ') || 'unknown';
}

// These are large, so only PowerPoint loads them. PptxGenJS brings JSZip along.
const loadScript = (src) => new Promise((resolve, reject) => {
  const s = document.createElement('script');
  s.src = src; s.onload = resolve; s.onerror = () => reject(new Error(`Cannot load ${src}`));
  document.head.append(s);
});

function askUser(step, signal, why) {
  return new Promise((resolve) => {
    const row = make('div', 'ask');
    if (why) row.append(make('p', '', why));
    const finish = (yes) => { row.remove(); resolve(yes); };
    for (const [label, yes] of [['Allow', true], ['Skip', false]]) {
      const b = make('button', '', label);
      b.type = 'button';
      b.onclick = () => finish(yes);
      row.append(b);
    }
    signal.addEventListener('abort', () => finish(false), { once: true });
    step.after(row);
    step.open = !why; // a reason in plain words comes first; the code is one click away
    row.scrollIntoView({ block: 'nearest' });
  });
}

// One collapsible list for a run of steps. It is open while they run and folds when they end.
function addGroup() {
  const el = add('steps', '', 'details');
  el.open = true;
  const label = make('span', '', 'Working through steps');
  const head = make('summary');
  head.append(icon('chevron'), label);
  const list = make('ol');
  el.append(head, list);
  return {
    list,
    finish() {
      el.open = false;
      const n = list.children.length;
      label.textContent = `${n} ${n === 1 ? 'step' : 'steps'}`;
    },
  };
}

// Offers to put the slides back as they were before this request.
function offerRestore(undo) {
  if (undo?.lost && !undo.any) add('note', `${undo.lost} changed ${undo.lost === 1 ? 'slide' : 'slides'} could not be copied before the change, so there is nothing to restore here. If you need it back, use Undo or the version history of the file.`);
  if (!undo?.any) return;
  const row = restoreRow = add('restore');
  const b = make('button', '', 'Restore slides');
  b.type = 'button';
  b.title = 'Put these slides back as they were before this request. Your own later edits to them are lost too.';
  b.prepend(icon('undo'));
  // PowerPoint leaves comments out of a copy, and an add-in cannot see whether there are any.
  const info = make('span', '', [
    undo.copied && 'Comments on these slides will be lost.',
    undo.lost && `${undo.lost} changed ${undo.lost === 1 ? 'slide has' : 'slides have'} no saved copy.`,
  ].filter(Boolean).join(' '));
  b.onclick = async () => {
    if (controller) return;
    b.disabled = $('send').disabled = true;
    info.textContent = 'Restoring…';
    // It is not ended after a time, because a second change at the same time could lose slides.
    const slow = setTimeout(() => { info.textContent = 'Still restoring… If this does not end, close this pane and open it again.'; }, 60000);
    try {
      const done = queue.then(() => undo.restore());
      queue = done.catch(() => {}); // later steps wait for it, also when it fails
      const numbers = await done;
      news = '[Note from the pane, not from the user: the user restored the slides to how they were before your last changes. Slide ids are different now, so read the slides again before you edit.]';
      row.replaceChildren(numbers.length ? `Slides restored: ${numbers.join(', ')}.` : 'Slides restored.');
      restoreRow = null;
    } catch (err) {
      info.textContent = `Could not restore everything: ${err.message}`;
      b.disabled = false;
    }
    clearTimeout(slow);
    $('send').disabled = false;
  };
  row.append(b, info);
  keepScroll(() => log.append(row));
}

function addStep(list, summary, code) {
  const item = make('li', 'step');
  const step = make('details');
  const head = make('summary');
  const pre = make('pre', '', code);
  head.append(make('span', 'spin'), make('span', '', summary));
  step.append(head, pre);
  item.append(step);
  keepScroll(() => list.append(item));
  return {
    step,
    finish(ok, error) {
      step.open = false;
      item.classList.add(ok ? 'ok' : 'fail');
      head.firstChild.replaceWith(icon(ok ? 'ok' : 'fail'));
      if (error) pre.textContent += `\n\n// ${error}`;
    },
  };
}

async function handleTool(e, signal, list, { undo, tracker }) {
  if (signal.aborted) return;
  const { step, finish } = addStep(list, e.summary, e.code);

  let result, asked = false;
  const mode = $('approve').value;
  // Asks at most once whether this step may run.
  const allowed = async (undoable) => {
    const why = mode === 'never' ? null : risk.findRisk(e, { host, undoable });
    if (asked || (mode !== 'all' && !why)) return true;
    asked = true;
    return askUser(step, signal, why);
  };
  const DECLINED = { ok: false, error: 'The user declined this step. Do not try it another way. Ask what they want instead.' };
  // Tracked edits in Word and slides with a saved copy can be taken back.
  if (!(await allowed(Boolean((tracker && e.edits !== false) || (undo && slideTools.canUndo() && !undo.lost))))) result = DECLINED;
  else if (!signal.aborted) {
    const changes = undo && e.edits;
    let started = false, noted;
    // Once, and never in the way of the answer.
    const note = () => (noted ??= undo.after().catch(() => {}).then(() => {
      if (!e.edits.length && !undo.any) return; // nothing changed
      restoreRow?.remove(); // its copies are from before this change
      restoreRow = null;
    }));
    try {
      const uncopied = changes ? await undo.before(e.edits, e.code) : [];
      if (signal.aborted) result = { ok: false, error: 'Stopped by the user' }; // before a question that nobody would answer
      else if (uncopied.length && !(await allowed(false))) result = DECLINED;
      else {
        // A step that only reads needs no tracking. If Claude does not say, assume that it writes.
        if (e.edits !== false) {
          await tracker?.before().catch((err) => { throw new Error(`Track Changes could not be turned on: ${err.message}. Tell the user; they can turn off "Track changes" under the message box.`); });
        }
        result = await runner.runCode(e.code, { hostName: host, signal, edits: e.edits, attachments: pictures, onStart: () => { started = true; }, afterCode: changes && note });
        if (changes && started) await note(); // also when the step failed or was stopped halfway
      }
    } catch (err) {
      result = { ok: false, error: `Not run: ${err.message}` };
    }
    await tracker?.after().catch(() => {}); // if this fails, it is tried again when the request ends
  }
  finish(result?.ok, result?.error);
  if (!signal.aborted) await post('/api/tool-result', { id: e.id, ...result }, signal);
}

async function* lines(body) {
  const reader = body.getReader();
  const decoder = new TextDecoder();
  let buffer = '';
  for (;;) {
    const { done, value } = await reader.read();
    if (done) return;
    buffer += decoder.decode(value, { stream: true });
    const parts = buffer.split('\n');
    buffer = parts.pop();
    for (const p of parts) if (p) yield JSON.parse(p);
  }
}

// ---------- Attached files ----------
let zip;
const getZip = () => (zip ??= globalThis.JSZip ? Promise.resolve(JSZip) : loadScript('/vendor/jszip.js').then(() => JSZip));

function fileChip(a, remove) {
  const chip = make('div', 'file');
  if (a.kind === 'image') {
    const img = make('img');
    img.src = `data:${a.mediaType};base64,${a.data}`;
    img.alt = '';
    chip.append(img);
  }
  chip.append(make('span', '', a.name));
  chip.title = a.name;
  if (remove) {
    const b = make('button');
    b.type = 'button';
    b.setAttribute('aria-label', `Remove ${a.name}`);
    b.append(icon('fail'));
    b.onclick = remove;
    chip.append(b);
  }
  return chip;
}

function setAttached(list) {
  attached = list;
  $('files').replaceChildren(...list.map((a) => fileChip(a, () => setAttached(attached.filter((x) => x !== a)))));
  $('files').hidden = !list.length;
}

// Reads files one after the other, and returns whether all of them could be used.
async function readFiles(list) {
  let all = true;
  for (const file of list) {
    try {
      const a = await files.readFile(file, getZip);
      if (attached.length >= 20) throw new Error('You can attach up to 20 files at a time.');
      if ([...attached, a].reduce((n, x) => n + x.data.length, 0) > (files.MAX_TOTAL * 4) / 3) throw new Error(`${file.name} does not fit. Attached files can be 20 MB together.`);
      setAttached([...attached, a]);
    } catch (e) { all = false; add('error', e.message); }
  }
  input.focus();
  return all;
}
function attach(list) {
  const mine = reading = Promise.all([reading ?? true, readFiles(list)]).then((ok) => { if (reading === mine) reading = null; return !ok.includes(false); });
  return mine;
}

// ---------- The chat ----------
function showUser(text, chips) {
  const bubble = add('user', text);
  if (!chips.length) return;
  const row = make('div', 'files');
  row.append(...chips);
  bubble.prepend(row);
}

function showText(el, md) {
  // Without id, class and style, an answer cannot pose as a part of the pane.
  el.innerHTML = DOMPurify.sanitize(marked.parse(md), { FORBID_TAGS: ['img', 'style', 'form'], FORBID_ATTR: ['id', 'name', 'class', 'style'] });
  for (const a of el.querySelectorAll('a')) { a.target = '_blank'; a.rel = 'noopener noreferrer'; } // or the page takes the place of the pane
}

// The address of the open file, which names its saved chat. Empty for a file that was never saved.
let address; // the last answer from Office
const fileUrl = () => new Promise((resolve) => {
  const doc = Office.context.document;
  const known = address ?? (doc.url || ''); // doc.url is from when the pane was opened, so wrong after "Save as"
  if (!doc.getFilePropertiesAsync) return resolve(known);
  setTimeout(resolve, 5000, known); // never wait long for something this small
  doc.getFilePropertiesAsync((r) => resolve(address = r.value?.url || known));
});

// Goes on with the chat that this file had when the pane was closed.
async function openSavedChat() {
  const file = await fileUrl();
  if (!file) return;
  const res = await post('/api/saved-chat', { file });
  const chat = res.ok ? await res.json() : null;
  if (!chat) return;
  $('welcome').hidden = true;
  for (const e of chat.entries) {
    if (e.kind === 'user') showUser(e.text, e.files.map((name) => fileChip({ name })));
    else if (e.kind === 'bot') showText(add('bot'), e.text);
    else if (e.kind === 'steps') {
      const group = addGroup();
      for (const s of e.items) addStep(group.list, s.summary, s.code).finish(s.ok);
      group.finish();
    } else add(e.kind, e.text);
  }
  add('note', 'Earlier chat in this file. Press + to start a new one.');
  log.scrollTop = log.scrollHeight;
  sessionId = chat.sessionId;
  news = '[Note from the pane, not from the user: the user closed and reopened this pane since the last message. The document may have changed, so read what you need again. Pictures from before are no longer in `attachments`.]';
}

async function send(text) {
  $('welcome').hidden = true;
  const mine = attached;
  setAttached([]);
  showUser(text, mine.map((a) => fileChip(a)));
  log.scrollTop = log.scrollHeight;
  controller = new AbortController();
  const { signal } = controller;
  setButton(true);

  const working = add('working');
  const time = make('span', '', 'Thinking…');
  working.append(make('span', 'spin'), time);
  const began = Date.now();
  let waiting = ''; // why there is no answer yet, if Claude Code said so
  const tick = () => { time.textContent = `${waiting || 'Working…'} ${Math.round((Date.now() - began) / 1000)}s`; };
  const clock = setInterval(tick, 1000);

  const undo = host === 'PowerPoint' ? slideTools.makeUndo(PowerPoint) : null;
  const track = !$('track-option').hidden && $('track').checked;
  const tracker = track ? tracking.makeTracker(Word) : null;
  let bot = null, md = '', group = null, accepted = false, finished = false;
  const endGroup = () => { group?.finish(); group = null; };

  try {
    const res = await post('/api/chat', { text, news, file: await fileUrl(), attachments: mine, track, host, apis, sessionId, model: $('model').value }, signal);
    if (res.status === 403) throw new Error(RESTARTED);
    if (!res.ok) throw new Error(await res.text());
    accepted = true;
    news = '';
    for (const { kind, name, data, mediaType, width, height } of mine) {
      if (kind === 'image') pictures.push({ name, base64: data, dataUrl: `data:${mediaType};base64,${data}`, width, height });
    }

    for await (const e of lines(res.body)) {
      if (e.type === 'waiting') { waiting = e.text; tick(); }
      else if (e.type !== 'ping') waiting = '';
      if (e.type === 'session') sessionId = e.sessionId;
      else if (e.type === 'text_start') { bot = null; md = ''; }
      else if (e.type === 'text') {
        md += e.text;
        keepScroll(() => {
          if (!bot) { endGroup(); bot = add('bot'); }
          showText(bot, md);
          log.append(working);
        });
      } else if (e.type === 'tool') {
        group ||= addGroup();
        // Not awaited, so pings and the end of the stream are still read.
        const { list } = group;
        queue = queue.then(() => handleTool(e, signal, list, { undo, tracker })).catch((err) => { if (!signal.aborted) add('error', err.message); });
        keepScroll(() => log.append(working));
      } else if (e.type === 'error') add('error', e.message);
      else if (e.type === 'done') finished = true;
    }
    if (!finished) throw new Error('Lost the connection to the server. Send your message again.');
  } catch (err) {
    if (!accepted) { // nothing was sent, so give it back
      setAttached([...mine, ...attached]);
      if (!input.value) { input.value = text; fit(); }
    }
    if (signal.aborted) add('note', 'Stopped.');
    else add('error', err instanceof TypeError ? 'Cannot reach the server. Start it in Terminal with "npm run autostart", then try again.' : err.message);
  } finally {
    controller.abort(); // closes any step still waiting for an answer
    controller = null;
    clearInterval(clock);
    endGroup();
    working.remove();
    setButton(false);
    // After the last step has really ended:
    queue = queue.then(() => offerRestore(undo));
    if (host === 'Word') queue = queue.then(() => tracking.release(Word)).catch(() => {});
  }
}

const input = $('input');
const fit = () => { input.style.height = 'auto'; input.style.height = `${input.scrollHeight}px`; };
input.addEventListener('input', fit);

$('form').addEventListener('submit', async (ev) => {
  ev.preventDefault();
  if (controller) return controller.abort();
  if (reading && !$('send').disabled) { // the message is probably about these files
    $('send').disabled = true;
    const ok = await reading;
    $('send').disabled = false;
    if (!ok) return; // the user sees which file it is and can decide
  }
  const text = input.value.trim() || (attached.length ? 'See the attached files.' : '');
  if (!text || $('send').disabled) return;
  input.value = '';
  fit();
  send(text);
});
input.addEventListener('keydown', (ev) => {
  // Enter also confirms a word in Vietnamese input methods. Safari ends the word first and only says 229.
  if (ev.key !== 'Enter' || ev.shiftKey || ev.isComposing || ev.keyCode === 229) return;
  ev.preventDefault();
  if (!controller) $('form').requestSubmit();
});
$('picker').accept = files.ACCEPT;
$('attach').addEventListener('click', () => $('picker').click());
$('picker').addEventListener('change', () => {
  attach([...$('picker').files]);
  $('picker').value = ''; // so the same file can be chosen again
});
input.addEventListener('paste', (ev) => {
  // Copied cells and text come with a picture of themselves; there the text is what the user wants.
  if (!ev.clipboardData.files.length || ev.clipboardData.types.includes('text/plain')) return;
  ev.preventDefault();
  attach([...ev.clipboardData.files]);
});
const hasFiles = (ev) => ev.dataTransfer?.types.includes('Files');
addEventListener('dragover', (ev) => { if (hasFiles(ev)) { ev.preventDefault(); document.body.classList.add('drop'); } });
addEventListener('dragleave', (ev) => { if (!ev.relatedTarget) document.body.classList.remove('drop'); });
addEventListener('drop', (ev) => {
  document.body.classList.remove('drop');
  if (!hasFiles(ev)) return;
  ev.preventDefault();
  attach([...ev.dataTransfer.files]);
});

$('new').addEventListener('click', async () => {
  sessionId = undefined;
  restoreRow = null;
  news = '';
  pictures = [];
  setAttached([]);
  log.replaceChildren($('welcome'));
  $('welcome').hidden = false;
  input.focus();
  const res = await post('/api/forget', { file: await fileUrl() }).catch(() => null); // the next message replaces it anyway
  if (res?.status === 403) add('error', RESTARTED);
});

// Before there were three choices, "ask" was on or off.
try { if (localStorage.getItem('ask') === 'true' && !localStorage.getItem('approve')) localStorage.setItem('approve', '"all"'); } catch { /* no storage */ }
// Before the menu named versions, it saved only the family. "Default" was saved as "" and is Sonnet now.
try {
  const now = { '""': 'claude-sonnet-5-6', '"opus"': 'claude-opus-5-6', '"sonnet"': 'claude-sonnet-5-6', '"haiku"': 'claude-haiku-5-5' }[localStorage.getItem('model')];
  if (now) localStorage.setItem('model', JSON.stringify(now));
} catch { /* no storage */ }
// Remember the settings. Some browsers block storage inside Office on the web.
for (const [id, prop] of [['model', 'value'], ['approve', 'value'], ['track', 'checked']]) {
  try {
    const saved = JSON.parse(localStorage.getItem(id));
    const known = $(id).tagName !== 'SELECT' || [...$(id).options].some((o) => o.value === saved); // a later version may drop a choice
    if (saved !== null && known) $(id)[prop] = saved;
  } catch { /* keep the default */ }
  $(id).addEventListener('change', () => {
    try { localStorage.setItem(id, JSON.stringify($(id)[prop])); } catch { /* not remembered */ }
  });
}

Office.onReady(async (info) => {
  host = info.host;
  if (!IDEAS[host]) return add('error', 'Open this pane from Word, Excel or PowerPoint.');
  $('hint').textContent = HINTS[host];
  for (const idea of IDEAS[host]) {
    const b = make('button', '', idea);
    b.type = 'button';
    b.onclick = () => { if (!$('send').disabled) send(idea); };
    $('ideas').append(b);
  }
  $('welcome').hidden = false;
  try {
    apis = supportedApis();
    $('track-option').hidden = host !== 'Word' || !Office.context.requirements.isSetSupported('WordApi', '1.4');
    if (host === 'Word') await tracking.recover(Word).catch(() => {});
    if (host === 'PowerPoint') await Promise.all(['/vendor/pptxgen.js', '/diagram.js'].map(loadScript));
    await openSavedChat().catch(() => {}); // a new chat works without it
    $('send').disabled = false;
    input.focus();
  } catch (e) { add('error', e.message); }
});

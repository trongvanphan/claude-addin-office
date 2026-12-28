const $ = (id) => document.getElementById(id);
const token = document.querySelector('meta[name=pane-token]').content;
const log = $('log');
const MAX_RESULT = 60000;
const AsyncFunction = (async () => {}).constructor;

let host, apis = '', sessionId, controller;

const post = (path, body, signal) => fetch(path, {
  method: 'POST', signal, body: JSON.stringify(body),
  headers: { 'Content-Type': 'application/json', 'X-Pane-Token': token },
});

const IDEAS = {
  PowerPoint: ['Make the selected slide more visual', 'Shorten the text on this slide', 'Add a summary slide at the end'],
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

// PptxGenJS is large, so only PowerPoint loads it.
const loadScript = (src) => new Promise((resolve, reject) => {
  const s = document.createElement('script');
  s.src = src; s.onload = resolve; s.onerror = () => reject(new Error(`Cannot load ${src}`));
  document.head.append(s);
});

async function runCode(code) {
  try {
    const value = await new AsyncFunction(code)();
    if (typeof value?.image === 'string') return { ok: true, image: value.image.replace(/^data:image\/png;base64,/, '') };
    let text = JSON.stringify(value, null, 1) ?? 'undefined';
    if (text.length > MAX_RESULT) text = `${text.slice(0, MAX_RESULT)}\n[cut: ${text.length} characters in total]`;
    return { ok: true, text };
  } catch (e) {
    // Office errors name the failing statement in debugInfo.
    const info = e?.debugInfo ? ` ${JSON.stringify(e.debugInfo)}` : '';
    return { ok: false, error: `${e?.name || 'Error'}: ${e?.message || e}${info}` };
  }
}

function askUser(step, signal) {
  return new Promise((resolve) => {
    const row = make('div', 'ask');
    const finish = (yes) => { row.remove(); resolve(yes); };
    for (const [label, yes] of [['Allow', true], ['Skip', false]]) {
      const b = make('button', '', label);
      b.type = 'button';
      b.onclick = () => finish(yes);
      row.append(b);
    }
    signal.addEventListener('abort', () => finish(false), { once: true });
    step.append(row);
    step.open = true;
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

async function handleTool(e, signal, list) {
  const item = make('li', 'step');
  const step = make('details');
  const head = make('summary');
  const pre = make('pre', '', e.code);
  head.append(make('span', 'spin'), make('span', '', e.summary));
  step.append(head, pre);
  item.append(step);
  keepScroll(() => list.append(item));

  let result;
  if ($('ask').checked && !(await askUser(step, signal))) {
    result = { ok: false, error: 'The user declined this step. Ask what they want instead.' };
  } else if (!signal.aborted) {
    result = await runCode(e.code);
  }
  step.open = false;
  item.classList.add(result?.ok ? 'ok' : 'fail');
  head.firstChild.replaceWith(icon(result?.ok ? 'ok' : 'fail'));
  if (result && !result.ok) pre.textContent += `\n\n// ${result.error}`;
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

async function send(text) {
  $('welcome').hidden = true;
  add('user', text);
  log.scrollTop = log.scrollHeight;
  controller = new AbortController();
  const { signal } = controller;
  setButton(true);

  const working = add('working');
  const time = make('span', '', 'Thinking…');
  working.append(make('span', 'spin'), time);
  const began = Date.now();
  const clock = setInterval(() => { time.textContent = `Working… ${Math.round((Date.now() - began) / 1000)}s`; }, 1000);

  let bot = null, md = '', group = null, finished = false;
  const endGroup = () => { group?.finish(); group = null; };

  try {
    const res = await post('/api/chat', { text, host, apis, sessionId, model: $('model').value }, signal);
    if (res.status === 403) throw new Error('The server restarted. Close this pane and open it again.');
    if (!res.ok) throw new Error(await res.text());

    for await (const e of lines(res.body)) {
      if (e.type === 'session') sessionId = e.sessionId;
      else if (e.type === 'text_start') { bot = null; md = ''; }
      else if (e.type === 'text') {
        md += e.text;
        keepScroll(() => {
          if (!bot) { endGroup(); bot = add('bot'); }
          bot.innerHTML = DOMPurify.sanitize(marked.parse(md), { FORBID_TAGS: ['img', 'style', 'form'] });
          log.append(working);
        });
      } else if (e.type === 'tool') {
        group ||= addGroup();
        // Not awaited, so pings and the end of the stream are still read.
        handleTool(e, signal, group.list).catch((err) => { if (!signal.aborted) add('error', err.message); });
        keepScroll(() => log.append(working));
      } else if (e.type === 'error') add('error', e.message);
      else if (e.type === 'done') finished = true;
    }
    if (!finished) throw new Error('Lost the connection to the server. Check the window running "npm start".');
  } catch (err) {
    if (signal.aborted) add('note', 'Stopped.');
    else add('error', err instanceof TypeError ? 'Cannot reach the server. Run "npm start" and try again.' : err.message);
  } finally {
    controller.abort(); // closes any step still waiting for an answer
    controller = null;
    clearInterval(clock);
    endGroup();
    working.remove();
    setButton(false);
  }
}

const input = $('input');
const fit = () => { input.style.height = 'auto'; input.style.height = `${input.scrollHeight}px`; };
input.addEventListener('input', fit);

$('form').addEventListener('submit', (ev) => {
  ev.preventDefault();
  if (controller) return controller.abort();
  const text = input.value.trim();
  if (!text || $('send').disabled) return;
  input.value = '';
  fit();
  send(text);
});
input.addEventListener('keydown', (ev) => {
  // isComposing: Enter also confirms a word in Vietnamese input methods.
  if (ev.key !== 'Enter' || ev.shiftKey || ev.isComposing) return;
  ev.preventDefault();
  if (!controller) $('form').requestSubmit();
});
$('new').addEventListener('click', () => {
  sessionId = undefined;
  log.replaceChildren($('welcome'));
  $('welcome').hidden = false;
  input.focus();
});

// Remember the two settings. Some browsers block storage inside Office on the web.
for (const [id, prop] of [['model', 'value'], ['ask', 'checked']]) {
  try {
    const saved = JSON.parse(localStorage.getItem(id));
    if (saved !== null) $(id)[prop] = saved;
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
    if (host === 'PowerPoint') await loadScript('/vendor/pptxgen.js');
    $('send').disabled = false;
    input.focus();
  } catch (e) { add('error', e.message); }
});

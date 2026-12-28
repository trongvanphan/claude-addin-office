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

function add(cls, text = '', tag = 'div') {
  const el = document.createElement(tag);
  el.className = cls;
  el.textContent = text;
  const stick = log.scrollHeight - log.scrollTop - log.clientHeight < 80;
  log.append(el);
  if (stick) log.scrollTop = log.scrollHeight;
  return el;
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
    const row = document.createElement('div');
    row.className = 'ask';
    const finish = (yes) => { row.remove(); resolve(yes); };
    for (const [label, yes] of [['Chạy', true], ['Bỏ qua', false]]) {
      const b = document.createElement('button');
      b.type = 'button'; b.textContent = label; b.onclick = () => finish(yes);
      row.append(b);
    }
    signal.addEventListener('abort', () => finish(false), { once: true });
    step.append(row);
    step.open = true;
    row.scrollIntoView({ block: 'nearest' });
  });
}

async function handleTool(e, signal) {
  const step = add('step', '', 'details');
  const summary = document.createElement('summary');
  const pre = document.createElement('pre');
  pre.textContent = e.code;
  step.append(summary, pre);
  summary.textContent = `… ${e.summary}`;

  let result;
  if ($('ask').checked && !(await askUser(step, signal))) {
    result = { ok: false, error: 'The user declined this step. Ask what they want instead.' };
  } else if (signal.aborted) {
    return;
  } else {
    result = await runCode(e.code);
  }
  step.open = false;
  summary.textContent = `${result.ok ? '✓' : '✗'} ${e.summary}`;
  if (!result.ok) pre.textContent += `\n\n// ${result.error}`;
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
  add('user', text);
  controller = new AbortController();
  const { signal } = controller;
  $('send').textContent = 'Dừng';
  $('new').disabled = true;
  const busy = add('busy', 'Đang xử lý…');
  let bot = null, md = '', finished = false;

  try {
    const res = await post('/api/chat', { text, host, apis, sessionId, model: $('model').value }, signal);
    if (res.status === 403) throw new Error('Server đã khởi động lại. Hãy đóng rồi mở lại khung này.');
    if (!res.ok) throw new Error(await res.text());

    for await (const e of lines(res.body)) {
      if (e.type === 'session') sessionId = e.sessionId;
      else if (e.type === 'text_start') { bot = null; md = ''; }
      else if (e.type === 'text') {
        md += e.text;
        bot ||= add('bot');
        const stick = log.scrollHeight - log.scrollTop - log.clientHeight < 80;
        bot.innerHTML = DOMPurify.sanitize(marked.parse(md), { FORBID_TAGS: ['img', 'style', 'form'] });
        log.append(busy);
        if (stick) log.scrollTop = log.scrollHeight;
      } else if (e.type === 'tool') {
        // Not awaited, so pings and the end of the stream are still read.
        handleTool(e, signal).catch((err) => { if (!signal.aborted) add('error', err.message); });
        log.append(busy);
      } else if (e.type === 'error') add('error', e.message);
      else if (e.type === 'done') finished = true;
    }
    if (!finished) throw new Error('Mất kết nối với server. Hãy kiểm tra cửa sổ đang chạy "npm start".');
  } catch (err) {
    if (signal.aborted) add('busy', 'Đã dừng.');
    else add('error', err instanceof TypeError ? 'Không gọi được server. Hãy chạy "npm start" rồi thử lại.' : err.message);
  } finally {
    controller.abort(); // closes any step still waiting for an answer
    controller = null;
    busy.remove();
    $('send').textContent = 'Gửi';
    $('new').disabled = false;
  }
}

$('form').addEventListener('submit', (ev) => {
  ev.preventDefault();
  if (controller) return controller.abort();
  const text = $('input').value.trim();
  if (!text) return;
  $('input').value = '';
  send(text);
});
$('input').addEventListener('keydown', (ev) => {
  // isComposing: Enter also confirms a word in Vietnamese input methods.
  if (ev.key !== 'Enter' || ev.shiftKey || ev.isComposing) return;
  ev.preventDefault();
  if (!controller) $('form').requestSubmit();
});
$('new').addEventListener('click', () => { sessionId = undefined; log.replaceChildren(); $('input').focus(); });

Office.onReady(async (info) => {
  host = info.host;
  if (!['Word', 'Excel', 'PowerPoint'].includes(host)) return add('error', 'Hãy mở khung này từ Word, Excel hoặc PowerPoint.');
  try {
    apis = supportedApis();
    if (host === 'PowerPoint') await loadScript('/vendor/pptxgen.js');
    $('send').disabled = false;
    $('input').focus();
  } catch (e) { add('error', e.message); }
});

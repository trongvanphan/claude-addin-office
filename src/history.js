// Remembers the chat of each document, so a reopened pane can go on with it.
// This is kept here and not in the browser: code that Claude runs in the pane could read every
// chat from browser storage, and Office on the web sometimes blocks that storage.
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const MAX_FILES = 200; // documents
const MAX_ENTRIES = 300; // per document
const MAX_EARLIER = 20000; // characters

export function makeHistory(dir, { maxFiles = MAX_FILES } = {}) {
  // Named by a hash, so the folder does not list the user's documents.
  const pathOf = (file) => join(dir, `${createHash('sha256').update(file).digest('hex')}.json`);
  // Session -> { file, entries }, so a document without an address yet and "Save as" keep the chat.
  const open = new Map();
  const running = new Set(); // requests that are being recorded

  function load(file) {
    if (!file) return null;
    try {
      return JSON.parse(readFileSync(pathOf(file), 'utf8'));
    } catch {
      return null; // none yet, or not readable: start a new chat
    }
  }

  function save(file, chat) {
    const path = pathOf(file);
    mkdirSync(dir, { recursive: true, mode: 0o700 });
    if (!existsSync(path)) {
      const age = (name) => statSync(join(dir, name)).mtimeMs;
      const old = readdirSync(dir).filter((name) => /^[0-9a-f]{64}\.json$/.test(name)).sort((a, b) => age(b) - age(a));
      for (const name of old.slice(maxFiles - 1)) rmSync(join(dir, name));
    }
    writeFileSync(`${path}.tmp`, JSON.stringify(chat), { mode: 0o600 });
    renameSync(`${path}.tmp`, path); // a crash halfway cannot damage the saved chat
  }

  /** Starts recording one request. `sessionId` is the chat that it goes on with, if any. */
  function record({ file, sessionId, text, files }) {
    const saved = load(file);
    const live = sessionId && open.get(sessionId);
    const known = sessionId && saved?.sessionId === sessionId;
    // One session must never belong to two documents, or each would show Claude the content of the other.
    // So after "Save as" the new document goes on with a copy.
    const fork = Boolean(sessionId && file && !known && !(live && (!live.file || live.file === file)));
    const entries = live ? (fork ? [...live.entries] : live.entries) : known ? saved.entries : [];
    const earlier = tell(entries);
    entries.push({ kind: 'user', text, files });
    const steps = new Map();
    const me = { file, deleted: false };
    running.add(me);
    let session, newText = true, over = false;

    function keep() {
      if (!session) return; // Claude was not reached, so there is nothing to go on with
      entries.splice(0, entries.length - MAX_ENTRIES);
      open.delete(session);
      open.set(session, { file: file || live?.file || '', entries });
      if (open.size > 50) open.delete(open.keys().next().value);
      try {
        if (file && !me.deleted) save(file, { sessionId: session, entries });
      } catch (e) {
        console.error('Could not save the chat:', e.message); // the chat itself goes on
      }
    }

    return {
      earlier,
      fork,
      /** Takes every event that goes to the pane. */
      add(e) {
        if (over) return;
        const last = entries.at(-1);
        if (e.type === 'session') { session = e.sessionId; keep(); }
        else if (e.type === 'text_start') newText = true;
        else if (e.type === 'text') {
          if (newText || last.kind !== 'bot') entries.push({ kind: 'bot', text: e.text });
          else last.text += e.text;
          newText = false;
        } else if (e.type === 'tool') {
          const step = { summary: e.summary, code: e.code, ok: false };
          steps.set(e.id, step);
          if (last.kind === 'steps') last.items.push(step);
          else entries.push({ kind: 'steps', items: [step] });
        } else if (e.type === 'error') entries.push({ kind: 'error', text: e.message });
      },
      result(id, ok) {
        if (over) return;
        if (steps.has(id)) steps.get(id).ok = ok;
        keep();
      },
      /** Ends the recording. What still arrives from a stopped request is ignored, so it cannot bring back a deleted chat. */
      end({ stopped = false } = {}) {
        if (over) return;
        if (stopped) entries.push({ kind: 'note', text: 'Stopped.' });
        keep();
        over = true;
        running.delete(me);
      },
    };
  }

  function forget(file) {
    rmSync(pathOf(file), { force: true });
    for (const r of running) if (r.file === file) r.deleted = true; // a request that is just being stopped must not save it again
  }

  return { load, record, forget };
}

// The chat in plain text, for Claude when its own memory of it is gone.
function tell(entries) {
  const lines = entries.map((e) => ({
    user: () => `User: ${e.text}${e.files?.length ? ` (attached: ${e.files.join(', ')})` : ''}`,
    bot: () => `You: ${e.text}`,
    steps: () => `(Your steps: ${e.items.map((s) => s.summary + (s.ok ? '' : ' - failed')).join('; ')})`,
  })[e.kind]?.()).filter(Boolean);
  return lines.join('\n\n').slice(-MAX_EARLIER);
}

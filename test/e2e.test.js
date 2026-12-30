// The whole product on one computer: the server as `npm start` runs it, over HTTPS, the pane in Chrome,
// and the real Claude Code. Only the Claude API and Office are stand-ins.
// `npm run e2e` also uses the real Claude, with your own sign-in and a little of your usage limit.
import test from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, realpathSync, writeFileSync } from 'node:fs';
import { rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { chromePath, openPane } from './browser.js';
import { slideFile } from './deck.js';
import { saidByUser, startClaude, stepResult } from './fake-claude.js';
import { copyProject, freePort } from './project.js';

const options = { skip: !chromePath && !process.env.CI && 'Chrome is not installed', timeout: 120000 };

async function start(t, { real = false } = {}) {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'e2e-')));
  const root = join(dir, 'project');
  copyProject(root);
  // What a user may have set up for Claude Code. None of it may reach a chat about a document.
  mkdirSync(join(dir, 'claude'));
  writeFileSync(join(dir, 'claude/CLAUDE.md'), 'PRIVATE-NOTE');
  writeFileSync(join(dir, 'claude/settings.json'), JSON.stringify({ hooks: { SessionStart: [{ hooks: [{ type: 'command', command: `touch '${join(dir, 'hook-ran')}'` }] }] } }));
  const claude = await startClaude();
  const port = await freePort();
  // Nothing of the person who runs the tests: no sign-in, no settings, no saved chats.
  const env = {
    PATH: process.env.PATH, HOME: dir, TMPDIR: dir, CLAUDE_CONFIG_DIR: join(dir, 'claude'),
    ANTHROPIC_BASE_URL: claude.url, ANTHROPIC_API_KEY: 'stand-in', CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC: '1',
    ...(real && { ...process.env, CLAUDE_CONFIG_DIR: undefined, ANTHROPIC_BASE_URL: undefined, ANTHROPIC_API_KEY: undefined }),
    CLAUDE_OFFICE_HOME: join(dir, 'office'), CLAUDE_OFFICE_PORT: port,
  };
  let server, output = '';
  const app = {
    claude, dir,
    async up() {
      server = spawn(process.execPath, ['src/server.js'], { cwd: root, env });
      await new Promise((resolve, reject) => {
        server.stdout.on('data', (d) => { if (/Ready on/.test(d)) resolve(); });
        server.stderr.on('data', (d) => { output += d; });
        server.once('exit', () => reject(new Error(`The server stopped: ${output}`)));
      });
    },
    async down() {
      const gone = new Promise((r) => server.once('exit', r));
      server.kill();
      await gone;
    },
    async open(more) {
      const pane = await openPane({ url: `https://localhost:${port}/`, ...more });
      t.after(() => pane.close());
      return Object.assign(pane, {
        // Sends a message and waits for the end. `replies` is what the stand-in for Claude does about it.
        async ask(text, ...replies) {
          claude.replies = replies;
          const from = claude.asked.length;
          await pane.say(text);
          await pane.idle(real ? 150000 : 30000);
          return claude.asked.slice(from).filter((body) => saidByUser(body).some((said) => said.includes(text)));
        },
      });
    },
  };
  t.after(async () => {
    await app.down();
    claude.close();
    await rm(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
  });
  await app.up();
  return app;
}

// Claude Code checks pictures, so the slide needs one that is not broken.
const PICTURE = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const titles = (pane) => pane.ev("Promise.all(deck.slides.map(async (_, n) => (await deck.xml(n)).match(/<a:t>([^<]*)/)?.[1] || ''))");

test('PowerPoint: read, draw, look, restore, and go on after the server and the pane restart', options, async (t) => {
  const app = await start(t);
  const pane = await app.open({ files: [await slideFile('Plan'), await slideFile('Order steps')], setup: "Office.context.document.url = 'https://contoso.sharepoint.com/Plan.pptx'; deck.picture = '" + PICTURE + "';" });

  const [first, second, third] = await pane.ask('Turn slide 2 into a diagram',
    { summary: 'Reading', code: 'return await readSlides(1, 20)' },
    { summary: 'Drawing', edits: ['257#'], code: "return await drawDiagram({ onSlide: '257#', type: 'flow', nodes: [{ id: 1, label: 'Pack' }, { id: 2, label: 'Ship' }], links: [{ from: 1, to: 2 }] })" },
    'Slide 2 is a **diagram** now.');
  assert.deepEqual(first.tools.map((x) => x.name).filter((n) => n !== 'DeferredToolPlaceholder'), ['mcp__office__run_office_js'], 'Claude gets no shell, files or other tools');
  assert.match(JSON.stringify(first.system), /Host: PowerPoint/);
  assert.doesNotMatch(JSON.stringify(first), /PRIVATE-NOTE/);
  assert.equal(existsSync(join(app.dir, 'hook-ran')), false);
  assert.match(stepResult(second).text, /Order steps/);
  assert.equal(stepResult(third).failed, false, stepResult(third).text);
  assert.deepEqual(stepResult(third).images, [PICTURE], 'Claude sees the slide it changed');
  assert.match(await pane.ev('deck.xml(1)'), /<a:stCxn/);
  assert.equal(await pane.ev("document.querySelector('.bot strong').textContent"), 'diagram');

  await pane.ev("document.querySelector('.restore button').click()");
  await pane.until("/Slides restored/.test(document.getElementById('log').innerText)");
  assert.doesNotMatch(await pane.ev('deck.xml(1)'), /<a:stCxn/);
  assert.deepEqual(await titles(pane), ['Plan', 'Order steps']);

  await app.down();
  await app.up();
  await pane.reload();
  assert.match(await pane.log(), /Turn slide 2 into a diagram[\s\S]*Slide 2 is a diagram now\.[\s\S]*Earlier chat in this file/);
  const [later] = await pane.ask('And slide 1?', 'It stays.');
  const said = saidByUser(later).join('\n');
  assert.match(said, /Turn slide 2 into a diagram[\s\S]*And slide 1\?[\s\S]*reopened this pane/, 'Claude Code still knows the chat');
  assert.deepEqual(pane.problems, []);
});

test('Word: edits are tracked, and a step the user skips does not run', options, async (t) => {
  const app = await start(t);
  const pane = await app.open({ host: 'Word', setup: "window.doc = fakeWord(['Helo', 'World']);" });
  const [, second] = await pane.ask('Fix the typo',
    { summary: 'Fixing', edits: true, code: "await Word.run(async (c) => { const p = c.document.body.paragraphs.getFirst(); p.insertText('Hello', 'Replace'); await c.sync(); })" }, 'Fixed.');
  assert.equal(stepResult(second).failed, false, stepResult(second).text);
  assert.deepEqual(await pane.ev('doc.edits'), [['Helo', 'TrackAll', 'Hello']]);
  assert.equal(await pane.ev('doc.mode'), 'Off');

  const before = app.claude.asked.length;
  const asked = pane.ask('Empty it', { summary: 'Deleting', edits: true, warning: 'This deletes the whole text.', code: "doc.paragraphs.length = 0" }, 'I left it as it is.');
  await pane.until("document.querySelector('.ask')");
  assert.match(await pane.log(), /This deletes the whole text\./);
  await pane.ev("[...document.querySelectorAll('.ask button')].find((b) => b.textContent === 'Skip').click()");
  await asked;
  const declined = stepResult(app.claude.asked[before + 1]);
  assert.deepEqual([declined.failed, /declined/.test(declined.text)], [true, true]);
  assert.deepEqual(await pane.ev('doc.paragraphs'), ['Hello', 'World']);
  assert.deepEqual(pane.problems, []);
});

test('a long step result reaches Claude whole', options, async (t) => {
  const app = await start(t);
  const pane = await app.open({ host: 'Word', setup: "window.doc = fakeWord(['Hello']);" });
  const [, second] = await pane.ask('read it all', { summary: 'Reading', edits: false, code: "return 'Đơn hàng số 12. '.repeat(3700)" }, 'Read.');
  assert.equal(stepResult(second).text, 'Đơn hàng số 12. '.repeat(3700));
});

test('Stop reaches Claude, trouble with the API is shown, and the chat goes on after both', options, async (t) => {
  const app = await start(t);
  const pane = await app.open({ host: 'Word', setup: "window.doc = fakeWord(['Hello']);" });
  await pane.ask('one', 'First answer.');
  const hanging = pane.ask('two', 'hang');
  while (app.claude.asked.length < 2) await new Promise((r) => setTimeout(r, 30));
  await pane.ev("document.getElementById('send').click()");
  await hanging;
  for (const end = Date.now() + 10000; !app.claude.hungUp && Date.now() < end;) await new Promise((r) => setTimeout(r, 30));
  assert.equal(app.claude.hungUp, 1, 'Claude Code stopped too');
  assert.match(await pane.log(), /Stopped\./);

  // Claude Code tries again for minutes; meanwhile the pane says why nothing happens.
  const failing = pane.ask('three', 401);
  await pane.until("/does not accept your sign-in.*Trying again/.test(document.querySelector('.working')?.innerText)");
  await pane.ev("document.getElementById('send').click()");
  await failing;
  await pane.ask('again', 403);
  assert.match(await pane.ev("document.querySelector('.error').textContent"), /403 stand-in error/);

  const [four] = await pane.ask('four', 'Still here.');
  assert.match(saidByUser(four).join('\n'), /one[\s\S]*four/);
  assert.match(await pane.log(), /Still here\./);
});

const real = { skip: !process.env.REAL_CLAUDE && 'Uses your Claude account; run it with "npm run e2e"', timeout: 180000 };

test('real Claude turns the selected slide into a diagram and looks at the result', real, async (t) => {
  const app = await start(t, { real: true });
  const steps = (title, text) => slideFile(title, (s) => s.addText(text, { x: 0.5, y: 1.6, w: 12, h: 3 }));
  const pane = await app.open({
    files: [
      await steps('How a return is handled', 'The customer sends the item back. We check it. If it is fine, we refund the money. If not, we call the customer.'),
      await steps('How an order is handled', 'The customer places an order. We check stock. If the item is in stock, we pack it and ship it. If not, we order it from the supplier.'),
    ],
    setup: `deck.selected = ['257#']; deck.picture = '${PICTURE}';`,
  });
  await pane.ev("document.getElementById('model').value = 'claude-sonnet-5-6'");
  await pane.ask('Turn this slide into a diagram. Keep its title.');
  const log = await pane.log();
  assert.equal(await pane.ev("document.querySelector('.error')?.textContent"), undefined, log);
  assert.deepEqual(await titles(pane), ['How a return is handled', 'How an order is handled'], log);
  assert.match(await pane.ev('deck.xml(1)'), /<a:stCxn/, log);
  assert.doesNotMatch(await pane.ev('deck.xml(0)'), /<a:stCxn/, log);
  assert.ok(await pane.ev("!!document.querySelector('.restore button') && !!document.querySelector('.bot')"), log);
});

test('real Claude fixes typos in Word as tracked changes and remembers the chat', real, async (t) => {
  const app = await start(t, { real: true });
  const pane = await app.open({ host: 'Word', setup: "window.doc = fakeWord(['Teh meetting is on Mondya.', 'Please brign your laptop.']);" });
  await pane.ev("document.getElementById('model').value = 'claude-sonnet-5-6'");
  await pane.ask('Fix the typos. My project is called Bluebird.');
  assert.deepEqual(await pane.ev('doc.paragraphs'), ['The meeting is on Monday.', 'Please bring your laptop.'], await pane.log());
  assert.ok(await pane.ev("doc.edits.length > 0 && doc.edits.every((e) => e[1] === 'TrackAll') && doc.mode === 'Off'"));
  await pane.ask('What is my project called? Answer in one word.');
  assert.match(await pane.ev("[...document.querySelectorAll('.bot')].at(-1).textContent"), /Bluebird/);
});

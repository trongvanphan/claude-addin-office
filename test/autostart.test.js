import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { makeAutostart, makePlist, nodePath } from '../scripts/autostart.js';

const repo = fileURLToPath(new URL('../', import.meta.url));
const freePort = () => new Promise((resolve) => { const s = createServer().listen(0, '127.0.0.1', () => { const { port } = s.address(); s.close(() => resolve(port)); }); });

test('the login item is valid and passes on only what the network needs', (t) => {
  const text = makePlist({ label: 'a', node: '/n', app: '/Users/x/A & B', log: '/l', env: { HTTPS_PROXY: 'http://p?a=1&b=<2>', ANTHROPIC_API_KEY: 'secret', PATH: '/x' } });
  assert.match(text, /<string>\/Users\/x\/A &amp; B\/src\/server\.js<\/string>/);
  assert.match(text, /<key>HTTPS_PROXY<\/key><string>http:\/\/p\?a=1&amp;b=&lt;2&gt;<\/string>/);
  assert.doesNotMatch(text, /secret|PATH/);
  if (process.platform !== 'darwin') return;
  const dir = mkdtempSync(join(tmpdir(), 'plist-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  writeFileSync(join(dir, 'a.plist'), text);
  const read = JSON.parse(execFileSync('plutil', ['-convert', 'json', '-o', '-', join(dir, 'a.plist')]));
  assert.deepEqual(read.KeepAlive, { SuccessfulExit: false });
  assert.deepEqual(read.EnvironmentVariables, { HTTPS_PROXY: 'http://p?a=1&b=<2>' });
});

test('a Homebrew update does not break the path to Node', (t) => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'node-')));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  mkdirSync(join(dir, 'Cellar'));
  writeFileSync(join(dir, 'Cellar/node'), '');
  writeFileSync(join(dir, 'other'), '');
  symlinkSync(join(dir, 'Cellar/node'), join(dir, 'link'));
  const links = [join(dir, 'missing'), join(dir, 'other'), join(dir, 'link')];
  assert.equal(nodePath(join(dir, 'Cellar/node'), links), join(dir, 'link'));
  assert.equal(nodePath(join(dir, 'Cellar/node'), links.slice(0, 2)), join(dir, 'Cellar/node'));
});

// A small copy of the project and a stand-in for launchctl that really starts the server from the login item.
async function setup(t) {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'auto-')));
  const root = join(dir, 'Documents/project'), folder = join(dir, 'Application Support/claude-office');
  mkdirSync(join(root, 'certs'), { recursive: true });
  for (const part of ['package.json', 'src', 'public', 'scripts']) cpSync(join(repo, part), join(root, part), { recursive: true });
  symlinkSync(join(repo, 'node_modules'), join(root, 'node_modules'));
  execFileSync('openssl', ['req', '-x509', '-newkey', 'rsa:2048', '-nodes', '-days', '2', '-keyout', join(root, 'certs/key.pem'), '-out', join(root, 'certs/cert.pem'), '-subj', '/CN=localhost', '-addext', 'subjectAltName=DNS:localhost,IP:127.0.0.1'], { stdio: 'ignore' });
  const port = await freePort();
  const calls = [];
  let job = null;
  const launchctl = (what, ...args) => {
    if (what !== 'print') calls.push(what);
    if (what === 'print' && !job) throw new Error('Could not find service');
    if (what === 'bootout') { job.kill(); job = null; }
    if (what === 'bootstrap') {
      const plist = readFileSync(args[1], 'utf8');
      const [node, script] = [...plist.match(/<array>([\s\S]*?)<\/array>/)[1].matchAll(/<string>(.*?)<\/string>/g)].map((m) => m[1]);
      const log = plist.match(/StandardErrorPath<\/key><string>(.*?)</)[1];
      job = spawn(node, [script], { env: { CLAUDE_OFFICE_PORT: port }, stdio: ['ignore', 'ignore', 'pipe'] });
      job.stderr.on('data', (d) => writeFileSync(log, d, { flag: 'a' }));
    }
  };
  t.after(() => { job?.kill(); rmSync(dir, { recursive: true, force: true, maxRetries: 5 }); });
  const options = { root, folder, port, launchctl, label: 'test.claude-office', agents: join(dir, 'LaunchAgents'), log: join(dir, 'log.txt'), env: {}, node: process.execPath, wait: 8000 };
  return { dir, root, folder, port, calls, options, plist: join(dir, 'LaunchAgents/test.claude-office.plist'), autostart: makeAutostart(options) };
}

test('on starts a copy outside the project, again updates it, off removes it but keeps the chats', async (t) => {
  const s = await setup(t);
  await s.autostart.on(); // returns only once the server in the copy answers over HTTPS
  assert.deepEqual(s.calls, ['bootstrap']);
  assert.equal(existsSync(join(s.folder, 'app/scripts')), false);
  assert.equal(statSync(join(s.folder, 'app/certs/key.pem')).mode & 0o077, 0, 'the key stays private');
  assert.equal(statSync(s.plist).mode & 0o777, 0o600);
  mkdirSync(join(s.folder, 'workspace/chats'), { recursive: true });
  writeFileSync(join(s.folder, 'workspace/chats/a.json'), '{}');

  writeFileSync(join(s.root, 'public/new.txt'), 'new version');
  await s.autostart.on();
  assert.deepEqual(s.calls, ['bootstrap', 'bootout', 'bootstrap']);
  assert.ok(existsSync(join(s.folder, 'app/public/new.txt')));
  assert.equal(existsSync(join(s.folder, 'app.new')), false);

  assert.equal(await s.autostart.off(), true);
  assert.equal(existsSync(s.plist) || existsSync(join(s.folder, 'app')) || s.autostart.isOn(), false);
  assert.ok(existsSync(join(s.folder, 'workspace/chats/a.json')));
  assert.equal(await s.autostart.off(), false, 'twice is fine');
});

test('nothing changes when "npm start" still runs or setup is missing', async (t) => {
  const s = await setup(t);
  const other = createServer().listen(s.port, '127.0.0.1');
  await assert.rejects(s.autostart.on(), /Ctrl \+ C/);
  await new Promise((r) => other.close(r));
  rmSync(join(s.root, 'certs'), { recursive: true });
  await assert.rejects(s.autostart.on(), /npm run setup/);
  assert.deepEqual(s.calls, []);
  assert.equal(existsSync(s.folder) || existsSync(s.plist), false);
});

test('a server that cannot start turns autostart off again and says why', async (t) => {
  const s = await setup(t);
  writeFileSync(join(s.root, 'src/agent.js'), '\nthrow new Error("broken build")', { flag: 'a' });
  await assert.rejects(makeAutostart({ ...s.options, wait: 1500 }).on(), /autostart is off again[\s\S]*broken build/);
  assert.equal(existsSync(s.plist) || s.autostart.isOn(), false);
});

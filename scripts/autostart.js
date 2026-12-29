// Starts the server at login on macOS.
//   npm run autostart       turns it on, or updates it after "git pull"
//   npm run autostart off   turns it off
import { execFileSync } from 'node:child_process';
import { constants, cpSync, existsSync, mkdirSync, readFileSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { get } from 'node:https';
import { connect } from 'node:net';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { home } from '../src/home.js';
import { PORT } from '../src/server.js';

const PARTS = ['package.json', 'src', 'public', 'node_modules', 'certs'];
// A login item does not get the settings of your terminal. These are needed to reach Anthropic from some networks.
const PASS_ON = ['HTTPS_PROXY', 'HTTP_PROXY', 'NO_PROXY', 'https_proxy', 'http_proxy', 'no_proxy', 'NODE_EXTRA_CA_CERTS', 'CLAUDE_CONFIG_DIR', 'CLAUDE_OFFICE_HOME', 'CLAUDE_OFFICE_PORT'];

const xml = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

export function makePlist({ label, node, app, log, env = {} }) {
  const set = PASS_ON.filter((name) => env[name]).map((name) => `    <key>${name}</key><string>${xml(env[name])}</string>\n`).join('');
  return `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
  <key>Label</key><string>${xml(label)}</string>
  <key>ProgramArguments</key>
  <array>
    <string>${xml(node)}</string>
    <string>${xml(join(app, 'src/server.js'))}</string>
  </array>
  <key>WorkingDirectory</key><string>${xml(app)}</string>
  <key>EnvironmentVariables</key>
  <dict>
${set}  </dict>
  <key>KeepAlive</key>
  <dict><key>SuccessfulExit</key><false/></dict>
  <key>ProcessType</key><string>Interactive</string>
  <key>Umask</key><integer>63</integer>
  <key>StandardOutPath</key><string>${xml(log)}</string>
  <key>StandardErrorPath</key><string>${xml(log)}</string>
</dict>
</plist>
`;
}

/** Homebrew deletes the folder of the old version on every update, so use its fixed link to the same program. */
export function nodePath(exec = process.execPath, links = ['/opt/homebrew/bin/node', '/usr/local/bin/node']) {
  return links.find((link) => { try { return realpathSync(link) === realpathSync(exec); } catch { return false; } }) ?? exec;
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(check, ms) {
  for (const end = Date.now() + ms; ;) {
    if (await check()) return true;
    if (Date.now() > end) return false;
    await sleep(100);
  }
}
const inUse = (port) => new Promise((resolve) => {
  const socket = connect(port, '127.0.0.1', () => { socket.destroy(); resolve(true); });
  socket.on('error', () => resolve(false));
});
const answers = (port, ca) => new Promise((resolve) => {
  get({ host: '127.0.0.1', port, ca, timeout: 2000 }, (res) => { res.resume(); resolve(res.statusCode === 200); })
    .on('error', () => resolve(false)).on('timeout', function () { this.destroy(); });
});

export function makeAutostart({
  root, folder = home(), port = PORT, env = process.env, node = nodePath(), wait = 15000,
  label = 'io.github.trongvanphan.claude-office',
  agents = join(homedir(), 'Library/LaunchAgents'),
  log = join(homedir(), 'Library/Logs/claude-office.log'),
  launchctl = (...args) => execFileSync('launchctl', args, { stdio: ['ignore', 'pipe', 'pipe'] }),
}) {
  const app = join(folder, 'app');
  const plist = join(agents, `${label}.plist`);
  const domain = `gui/${process.getuid?.()}`;

  const isOn = () => { try { launchctl('print', `${domain}/${label}`); return true; } catch { return false; } };

  async function stop() {
    try { launchctl('bootout', `${domain}/${label}`); } catch { /* it reports "in progress"; what counts is below */ }
    if (!(await until(async () => !isOn() && !(await inUse(port)), 10000))) throw new Error('The running server did not stop. Restart your Mac and try again.');
  }

  async function off() {
    const was = isOn() || existsSync(plist);
    if (isOn()) await stop();
    rmSync(plist, { force: true });
    rmSync(app, { recursive: true, force: true });
    return was;
  }

  async function on() {
    if (!existsSync(join(root, 'node_modules')) || !existsSync(join(root, 'certs/cert.pem'))) throw new Error('Run "npm install" and "npm run setup" first.');
    const running = isOn();
    if (!running && await inUse(port)) throw new Error('The server is already running in another window. Stop it there with Ctrl + C, then run this again.');

    // macOS keeps login items out of Documents, Desktop and Downloads, where this folder often is.
    // So a copy runs. On a Mac disk it takes almost no extra space.
    mkdirSync(folder, { recursive: true, mode: 0o700 });
    rmSync(`${app}.new`, { recursive: true, force: true });
    for (const part of PARTS) cpSync(join(root, part), join(`${app}.new`, part), { recursive: true, mode: constants.COPYFILE_FICLONE, verbatimSymlinks: true });
    if (running) await stop();
    rmSync(app, { recursive: true, force: true });
    renameSync(`${app}.new`, app);

    mkdirSync(agents, { recursive: true });
    writeFileSync(log, '', { mode: 0o600 });
    rmSync(plist, { force: true });
    writeFileSync(plist, makePlist({ label, node, app, log, env }), { mode: 0o600 });
    try {
      launchctl('bootstrap', domain, plist);
    } catch (e) {
      await off();
      throw new Error(`macOS refused to start it: ${String(e.stderr || e.message).trim()}\nCheck System Settings > General > Login Items & Extensions.`);
    }
    if (await until(() => answers(port, readFileSync(join(app, 'certs/cert.pem'))), wait)) return;
    const why = readFileSync(log, 'utf8').trim().split('\n').slice(-15).join('\n');
    await off(); // rather than failing again every ten seconds
    throw new Error(`The server did not start, so autostart is off again.\n${why}`);
  }

  return { on, off, isOn };
}

if (import.meta.url === pathToFileURL(process.argv[1] || '').href) {
  try {
    if (process.platform !== 'darwin') throw new Error('This is for macOS only.');
    const autostart = makeAutostart({ root: fileURLToPath(new URL('../', import.meta.url)) });
    const [what = 'on'] = process.argv.slice(2);
    if (what === 'off') {
      console.log(await autostart.off() ? 'Claude-office no longer starts at login. Your chats are kept. To use it, run "npm start".' : 'Autostart was not on.');
    } else if (what === 'on') {
      await autostart.on();
      console.log('Claude-office is running and will start at every login. You can close this window.');
      console.log('Run this again after an update. To turn it off: npm run autostart off');
      const ignored = Object.keys(process.env).filter((name) => /^(ANTHROPIC_|CLAUDE_CODE_USE_)/.test(name));
      if (ignored.length) console.log(`\nNot used at login, only in this window: ${ignored.join(', ')}`);
    } else throw new Error('Use "npm run autostart" or "npm run autostart off".');
  } catch (e) {
    console.error(e.message);
    process.exit(1);
  }
}

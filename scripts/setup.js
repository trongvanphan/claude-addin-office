// One-time setup on macOS: a private certificate for localhost, and the manifest copied into Office.
import { execFileSync } from 'node:child_process';
import { chmodSync, copyFileSync, existsSync, mkdirSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const certs = join(root, 'certs');
const key = join(certs, 'key.pem');
const cert = join(certs, 'cert.pem');
const run = (cmd, args) => execFileSync(cmd, args, { stdio: ['inherit', 'pipe', 'pipe'] });

if (process.platform !== 'darwin') {
  console.error('This setup script is for macOS only.');
  process.exit(1);
}

mkdirSync(certs, { recursive: true, mode: 0o700 });
// Makes a new one in the last month too, so it does not end in the middle of the work.
const lasts = () => { try { run('openssl', ['x509', '-in', cert, '-noout', '-checkend', String(30 * 86400)]); return true; } catch { return false; } };
if (!existsSync(key) || !lasts()) {
  // CA:FALSE, so the certificate can only ever vouch for localhost. Apple's limit is 825 days.
  run('openssl', ['req', '-x509', '-newkey', 'rsa:2048', '-nodes', '-sha256', '-days', '820',
    '-keyout', key, '-out', cert, '-subj', '/CN=localhost/O=claude-addin-office',
    '-addext', 'subjectAltName=DNS:localhost,IP:127.0.0.1',
    '-addext', 'basicConstraints=critical,CA:FALSE',
    '-addext', 'extendedKeyUsage=serverAuth']);
  chmodSync(key, 0o600);
  console.log('Created a certificate in certs/');
}

const trusted = () => {
  try { run('security', ['verify-cert', '-c', cert, '-p', 'ssl', '-n', 'localhost']); return true; } catch { return false; }
};
if (!process.argv.includes('--no-trust')) {
  if (!trusted()) {
    console.log('macOS will ask for your password to trust the certificate...');
    execFileSync('security', ['add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl',
      '-k', join(homedir(), 'Library/Keychains/login.keychain-db'), cert], { stdio: 'inherit' });
  }
  if (!trusted()) {
    console.error('The certificate is still not trusted, so Office will not load the pane.');
    process.exit(1);
  }
  console.log('Certificate is trusted.');
}

for (const app of ['Word', 'Excel', 'Powerpoint']) {
  const docs = join(homedir(), `Library/Containers/com.microsoft.${app}/Data/Documents`);
  if (!existsSync(docs)) { console.log(`${app}: not found, skipped`); continue; }
  mkdirSync(join(docs, 'wef'), { recursive: true });
  copyFileSync(join(root, 'manifest.xml'), join(docs, 'wef', 'claude-addin-office.xml'));
  console.log(`${app}: add-in installed`);
}
console.log('\nDone. Now run "npm run autostart", then quit and reopen Office.');

// Create the Windows add-in certificate and serve the pane with it.
// The step that would trust the certificate is removed: it needs a person to confirm.
import https from 'node:https';
import { execFile } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import os from 'node:os';
import path from 'node:path';
import { createAddin, startServer, childEnvironment } from '../src/main/powerpoint.js';

const exec = (command, args, env) => new Promise((resolve, reject) => {
  const safe = args.map((a) => a.replace(/^Import-Certificate .*$/m, ''));
  execFile(command, safe, { env: childEnvironment(command, env) }, (error, stdout, stderr) => (error ? reject(new Error(stderr || error.message)) : resolve(stdout)));
});

const dir = await mkdtemp(path.join(os.tmpdir(), 'cc-win-'));
try {
  const addin = createAddin({ dir, platform: 'win32', exec });
  await addin.createCertificate();
  const server = await startServer(fileURLToPath(new URL('../src', import.meta.url)), await addin.credentials(), 0);
  const status = await new Promise((resolve, reject) => {
    https.get({ host: '127.0.0.1', port: server.port, path: '/addin/taskpane.html', rejectUnauthorized: false, headers: { host: `localhost:${server.port}` } }, (res) => { res.resume(); resolve(res.statusCode); }).on('error', reject);
  });
  server.close();
  if (status !== 200) throw new Error(`pane returned ${status}`);
  console.log('pane served over HTTPS');
} finally {
  await rm(dir, { recursive: true, force: true });
}

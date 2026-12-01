// Run the real add-in setup on a throwaway Windows test machine, check that
// Windows itself accepts the certificate, then remove everything again.
// One difference from a user's PC: the certificate goes into the machine store,
// because the per-user store asks a person to click "Yes".
import { execFile } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import os from 'node:os';
import path from 'node:path';
import { createAddin, startServer, childEnvironment, ADDIN_ID } from '../src/main/powerpoint.js';

if (process.platform !== 'win32' || !process.env.CI) {
  console.error('This check changes certificate stores; it only runs on a Windows CI machine.');
  process.exit(2);
}

const run = (command, args, env) => new Promise((resolve, reject) => {
  execFile(command, args, { env: childEnvironment(command, env), timeout: 120000 }, (error, stdout, stderr) => (error ? reject(new Error(`${command}: ${stderr || stdout || error.message}`)) : resolve(stdout)));
});
const exec = (command, args, env) => run(command, command === 'certutil.exe' ? args.filter((a) => a !== '-user') : args, env);
const registered = () => run('reg.exe', ['query', 'HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer', '/v', ADDIN_ID]).then((out) => out, () => '');

const dir = await mkdtemp(path.join(os.tmpdir(), 'cc-win-'));
const addin = createAddin({ dir, platform: 'win32', exec });
let server = null;
try {
  await addin.install();
  if (!(await registered()).includes('manifest.xml')) throw new Error('the add-in was not registered for Office');
  console.log('ok: add-in registered for Office');
  server = await startServer(fileURLToPath(new URL('../src', import.meta.url)), await addin.credentials());
  // no certificate checks are switched off here: Windows has to accept it itself
  const page = await run('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command',
    `[Net.ServicePointManager]::SecurityProtocol = 'Tls12'; (Invoke-WebRequest -UseBasicParsing -Uri 'https://localhost:${server.port}/addin/taskpane.html').StatusCode`]);
  if (page.trim() !== '200') throw new Error(`pane returned ${page}`);
  console.log('ok: Windows trusts the certificate and loads the pane over HTTPS');
} finally {
  server?.close();
  await addin.remove().catch((error) => console.error(error.message));
  await rm(dir, { recursive: true, force: true });
}
if (await registered()) throw new Error('removal left the registration behind');
console.log('ok: add-in removed cleanly');

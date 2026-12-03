// The PowerPoint add-in: a local HTTPS server for the task pane plus one-click
// setup and removal. Nothing leaves this computer.

import https from 'node:https';
import { execFile } from 'node:child_process';
import { readFile, writeFile, mkdir, rm, chmod, stat } from 'node:fs/promises';
import { readFileSync } from 'node:fs';
import { randomBytes, X509Certificate } from 'node:crypto';
import os from 'node:os';
import path from 'node:path';
import { ribbon } from '../addin/commands.js';

export const PORT = 38417;

/** The manifest version follows the app version, so Office notices a changed ribbon. */
const manifestVersion = (() => {
  try {
    const [major = 1, minor = 0, patch = 0] = JSON.parse(readFileSync(new URL('../../package.json', import.meta.url), 'utf8')).version.split('.').map(Number);
    return `${major}.${minor}.${patch}.0`;
  } catch {
    return '1.2.0.0';
  }
})();
export const ADDIN_ID = '6f1d2c9a-4b7e-4c1a-9d53-8e2a7b4c0f19';

const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.svg': 'image/svg+xml' };

const xmlText = (v) => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

export function manifestXml(port = PORT) {
  const base = `https://localhost:${port}`;
  const icon = (name, size) => `${base}/addin/icons/${name}-${size}.png`;
  const iconSet = new Set(['app']);
  const images = (name) => {
    iconSet.add(name);
    return [16, 32, 80].map((s) => `<bt:Image size="${s}" resid="I.${name}.${s}"/>`).join('');
  };
  const short = new Map([['Tab', 'Chart Craft'], ['Start.Title', 'Chart Craft is ready']]);
  const long = new Map([['Start.Text', 'Open the Chart Craft tab to add a chart to this slide.']]);

  const item = (c, iconName) => {
    short.set(`L.${c.id}`, c.label);
    long.set(`D.${c.id}`, c.tip);
    return `<Item id="CC.${c.id}"><Label resid="L.${c.id}"/><Supertip><Title resid="L.${c.id}"/><Description resid="D.${c.id}"/></Supertip><Icon>${images(iconName)}</Icon><Action xsi:type="ExecuteFunction"><FunctionName>${c.id}</FunctionName></Action></Item>`;
  };
  const control = (c) => {
    short.set(`C.${c.id}`, c.label);
    long.set(`T.${c.id}`, c.command?.tip || (c.pane ? 'Open the datasheet and settings for the selected chart.' : `${c.label} options.`));
    const head = `<Label resid="C.${c.id}"/><Supertip><Title resid="C.${c.id}"/><Description resid="T.${c.id}"/></Supertip><Icon>${images(c.icon)}</Icon>`;
    if (c.commands) return `<Control xsi:type="Menu" id="CC.M.${c.id}">${head}<Items>${c.commands.map((x) => item(x, c.icon)).join('')}</Items></Control>`;
    const action = c.pane
      ? '<Action xsi:type="ShowTaskpane"><TaskpaneId>ChartCraft.Pane</TaskpaneId><SourceLocation resid="Pane.Url"/></Action>'
      : `<Action xsi:type="ExecuteFunction"><FunctionName>${c.command.id}</FunctionName></Action>`;
    return `<Control xsi:type="Button" id="CC.B.${c.id}">${head}${action}</Control>`;
  };
  const groups = ribbon().map((g) => {
    short.set(`G.${g.id}`, g.label);
    const controls = g.controls.map(control).join('');
    return `<Group id="CC.G.${g.id}"><Label resid="G.${g.id}"/><Icon>${images('app')}</Icon>${controls}</Group>`;
  }).join('');
  const strings = (map) => [...map].map(([id, v]) => `<bt:String id="${id}" DefaultValue="${xmlText(v)}"/>`).join('');

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>${ADDIN_ID}</Id>
  <Version>${manifestVersion}</Version>
  <ProviderName>Chart Craft</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Chart Craft"/>
  <Description DefaultValue="Waterfall, Mekko, Gantt and more charts drawn on your slides as editable shapes."/>
  <IconUrl DefaultValue="${icon('app', 32)}"/>
  <HighResolutionIconUrl DefaultValue="${icon('app', 80)}"/>
  <SupportUrl DefaultValue="${base}/addin/help.html"/>
  <AppDomains>
    <AppDomain>${base}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Presentation"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.8">
      <Set Name="PowerPointApi" MinVersion="1.8"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="${base}/addin/taskpane.html"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Requirements>
      <bt:Sets DefaultMinVersion="1.1">
        <bt:Set Name="SharedRuntime"/>
      </bt:Sets>
    </Requirements>
    <Hosts>
      <Host xsi:type="Presentation">
        <Runtimes>
          <Runtime resid="Pane.Url" lifetime="long"/>
        </Runtimes>
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="Start.Title"/>
            <Description resid="Start.Text"/>
            <LearnMoreUrl resid="Help.Url"/>
          </GetStarted>
          <FunctionFile resid="Pane.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <CustomTab id="ChartCraft.Tab">
              ${groups}
              <Label resid="Tab"/>
            </CustomTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>${[...iconSet].flatMap((n) => [16, 32, 80].map((sz) => `<bt:Image id="I.${n}.${sz}" DefaultValue="${icon(n, sz)}"/>`)).join('')}</bt:Images>
      <bt:Urls>
        <bt:Url id="Pane.Url" DefaultValue="${base}/addin/taskpane.html"/>
        <bt:Url id="Help.Url" DefaultValue="${base}/addin/help.html"/>
      </bt:Urls>
      <bt:ShortStrings>${strings(short)}</bt:ShortStrings>
      <bt:LongStrings>${strings(long)}</bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
}

/** Static files for the task pane, reachable only from this computer. */
export async function startServer(root, credentials, port = PORT, services = {}) {
  const handler = async (request, response) => {
    const reply = (code, body = '', type = 'text/plain') => {
      response.writeHead(code, { 'content-type': type, 'cache-control': 'no-store', 'x-content-type-options': 'nosniff' });
      response.end(request.method === 'HEAD' ? undefined : body);
    };
    // refusing other host names blocks DNS-rebinding requests from web pages
    if (!/^localhost(:\d+)?$/i.test(request.headers.host || '')) return reply(403, 'Forbidden');
    let pathname;
    let query;
    try {
      const url = new URL(request.url, 'https://localhost');
      pathname = decodeURIComponent(url.pathname);
      query = url.searchParams;
    } catch {
      return reply(400, 'Bad request');
    }
    if (pathname.startsWith('/api/excel/') && services.excel) {
      // a custom header cannot be sent by a plain cross-site form or image request
      if (request.headers['x-chartcraft'] !== '1') return reply(403, 'Forbidden');
      const json = (code, value) => reply(code, JSON.stringify(value), 'application/json');
      try {
        if (pathname === '/api/excel/start' && request.method === 'POST') {
          const chunks = [];
          let size = 0;
          for await (const chunk of request) {
            size += chunk.length;
            if (size > 2e6) return reply(413, 'Too large');
            chunks.push(chunk);
          }
          return json(200, await services.excel.start(JSON.parse(Buffer.concat(chunks).toString('utf8'))));
        }
        if (pathname === '/api/excel/poll' && request.method === 'GET') return json(200, await services.excel.poll(query.get('id') || ''));
      } catch (error) {
        return json(400, { error: error.message });
      }
      return reply(404, 'Not found');
    }
    if (!['GET', 'HEAD'].includes(request.method)) return reply(405, 'Method not allowed');
    const file = path.normalize(path.join(root, pathname));
    const allowed = ['addin', 'core', 'renderer'].some((dir) => file.startsWith(path.join(root, dir) + path.sep));
    if (!allowed || !TYPES[path.extname(file)]) return reply(404, 'Not found');
    try {
      return reply(200, await readFile(file), TYPES[path.extname(file)]);
    } catch {
      return reply(404, 'Not found');
    }
  };
  const servers = [];
  for (const address of ['127.0.0.1', '::1']) {
    const server = https.createServer(credentials, handler);
    try {
      await new Promise((resolve, reject) => {
        server.once('error', reject);
        server.listen(port, address, resolve);
      });
      servers.push(server);
    } catch (error) {
      if (address === '127.0.0.1' || error.code === 'EADDRINUSE') {
        servers.forEach((s) => s.close());
        throw error;
      }
    }
  }
  return { port: servers[0].address().port, close: () => servers.forEach((s) => s.close()) };
}

/**
 * Windows PowerShell started from PowerShell 7 inherits a module path that hides
 * its own certificate tools, so let it build its default one.
 */
export function childEnvironment(command, extra = {}, base = process.env) {
  const env = { ...base, ...extra };
  if (/powershell(\.exe)?$/i.test(command)) {
    for (const key of Object.keys(env)) if (key.toLowerCase() === 'psmodulepath') delete env[key];
  }
  return env;
}

/** Windows tools by absolute path, so a changed PATH cannot swap them. */
const system32 = (name) => path.join(process.env.SystemRoot || 'C:\\Windows', 'System32', name);
const windowsTool = (name) => (process.platform === 'win32' ? (name === 'powershell.exe' ? system32('WindowsPowerShell\\v1.0\\powershell.exe') : system32(name)) : name);

const explain = (command, text) => {
  if (/cancel|0x800704c7|1223/i.test(text)) return 'The security confirmation was cancelled, so nothing was trusted.';
  if (/access is denied|0x80070005|blocked by|group policy|administrator/i.test(text)) return 'Windows policy on this computer blocked the change. Ask your IT team to allow Chart Craft’s add-in setup.';
  return text;
};

const run = (command, args, env) => new Promise((resolve, reject) => {
  const tool = windowsTool(command);
  execFile(tool, args, { env: childEnvironment(command, env), windowsHide: true }, (error, stdout, stderr) => {
    // certutil reports its reason on stdout, not stderr
    if (error) reject(new Error(`${path.basename(command)} failed: ${explain(command, (stderr || stdout || error.message).trim())}`));
    else resolve(stdout);
  });
});

const OPENSSL_CONFIG = `[req]
distinguished_name = name
x509_extensions = ext
prompt = no
[name]
CN = localhost
O = Chart Craft (this computer only)
[ext]
subjectAltName = DNS:localhost,IP:127.0.0.1
basicConstraints = critical,CA:FALSE
keyUsage = critical,digitalSignature,keyEncipherment
extendedKeyUsage = serverAuth
`;

const WINDOWS_CREATE = `$ErrorActionPreference = 'Stop'
Import-Module Microsoft.PowerShell.Security
$c = New-SelfSignedCertificate -DnsName 'localhost' -CertStoreLocation 'Cert:\\CurrentUser\\My' -FriendlyName 'Chart Craft localhost' -NotAfter (Get-Date).AddDays(825) -TextExtension @('2.5.29.37={text}1.3.6.1.5.5.7.3.1','2.5.29.19={text}')
$p = ConvertTo-SecureString -String $env:CC_PASS -AsPlainText -Force
Export-PfxCertificate -Cert $c -FilePath $env:CC_PFX -Password $p | Out-Null
Export-Certificate -Cert $c -FilePath $env:CC_CER | Out-Null
Remove-Item "Cert:\\CurrentUser\\My\\$($c.Thumbprint)"
Write-Output $c.Thumbprint`;

const REGISTRY = 'HKCU\\Software\\Microsoft\\Office\\16.0\\WEF\\Developer';

/**
 * @param {{dir: string, platform?: string, home?: string, exec?: Function}} config
 * dir holds the certificate and manifest; exec is replaceable for tests.
 */
export function createAddin({ dir, platform = process.platform, home = os.homedir(), exec = run }) {
  const file = (name) => path.join(dir, name);
  const keychain = path.join(home, 'Library/Keychains/login.keychain-db');
  const container = path.join(home, 'Library/Containers/com.microsoft.Powerpoint');
  const sideload = path.join(container, 'Data/Documents/wef/chart-craft.xml');
  const exists = (p) => stat(p).then(() => true, () => false);

  async function credentials() {
    if (platform === 'win32') {
      if (!(await exists(file('cert.pfx'))) || !(await exists(file('pass')))) return null;
      return { pfx: await readFile(file('cert.pfx')), passphrase: (await readFile(file('pass'), 'utf8')).trim() };
    }
    if (!(await exists(file('cert.pem')))) return null;
    return { cert: await readFile(file('cert.pem')), key: await readFile(file('key.pem')) };
  }

  /** Days until the localhost certificate expires; null when unknown. */
  async function daysLeft(now = Date.now()) {
    try {
      const der = await readFile(file(platform === 'win32' ? 'cert.cer' : 'cert.pem'));
      return Math.floor((new X509Certificate(der).validToDate.getTime() - now) / 86400000);
    } catch {
      return null;
    }
  }

  async function createCertificate() {
    await mkdir(dir, { recursive: true });
    if (platform === 'win32') {
      const passphrase = randomBytes(24).toString('hex');
      const thumbprint = (await exec('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', WINDOWS_CREATE], {
        CC_PASS: passphrase, CC_PFX: file('cert.pfx'), CC_CER: file('cert.cer'),
      })).trim().split(/\s+/).pop();
      if (!/^[0-9a-f]{40}$/i.test(thumbprint || '')) throw new Error('Windows did not create the certificate.');
      await writeFile(file('pass'), passphrase, { mode: 0o600 });
      await writeFile(file('thumbprint'), thumbprint || '');
      return;
    }
    await writeFile(file('openssl.cnf'), OPENSSL_CONFIG);
    await exec('/usr/bin/openssl', ['req', '-x509', '-newkey', 'rsa:2048', '-sha256', '-nodes', '-days', '825',
      '-keyout', file('key.pem'), '-out', file('cert.pem'), '-config', file('openssl.cnf')]);
    await chmod(file('key.pem'), 0o600);
  }

  return {
    sideload,
    credentials,
    createCertificate,
    daysLeft,

    /**
     * Make a new certificate before the old one runs out, and trust it. If anything fails
     * (for example the user cancels the confirmation) the old files are put back.
     */
    async renewCertificate() {
      const names = ['cert.pfx', 'cert.cer', 'cert.pem', 'key.pem', 'pass', 'thumbprint'];
      const saved = {};
      for (const name of names) saved[name] = await readFile(file(name)).catch(() => null);
      const oldThumbprint = saved.thumbprint?.toString('utf8') || '';
      try {
        for (const name of names) await rm(file(name), { force: true });
        await this.install();
      } catch (error) {
        // a certificate that was trusted before the failure must not be left behind
        const fresh = (await readFile(file('thumbprint'), 'utf8').catch(() => '')).trim();
        if (platform === 'win32' && /^[0-9a-f]{40}$/i.test(fresh) && fresh !== oldThumbprint.trim()) await exec('certutil.exe', ['-user', '-delstore', 'Root', fresh]).catch(() => {});
        for (const name of names) {
          if (saved[name]) await writeFile(file(name), saved[name]);
          else await rm(file(name), { force: true });
        }
        throw error;
      }
      // the new certificate is trusted: only now drop the old one
      if (platform === 'win32' && /^[0-9a-f]{40}$/i.test(oldThumbprint)) await exec('certutil.exe', ['-user', '-delstore', 'Root', oldThumbprint]).catch(() => {});
    },

    async isInstalled() {
      return Boolean(await credentials()) && exists(file('manifest.xml'));
    },

    async install() {
      if (platform !== 'darwin' && platform !== 'win32') throw new Error('PowerPoint add-ins are supported on macOS and Windows.');
      if (platform === 'darwin' && !(await exists(container))) throw new Error('Open Microsoft PowerPoint once, then try again.');
      if (!(await credentials())) await createCertificate();
      await writeFile(file('manifest.xml'), manifestXml());
      if (platform === 'darwin') {
        // macOS asks for the user's password or Touch ID before trusting it
        await exec('/usr/bin/security', ['add-trusted-cert', '-r', 'trustRoot', '-p', 'ssl', '-k', keychain, file('cert.pem')]);
        await mkdir(path.dirname(sideload), { recursive: true });
        await writeFile(sideload, manifestXml());
      } else {
        // certutil shows Windows' own confirmation; PowerShell's importer refuses to
        // show it when it runs without a console
        await exec('certutil.exe', ['-user', '-f', '-addstore', 'Root', file('cert.cer')]);
        await exec('reg.exe', ['add', REGISTRY, '/v', ADDIN_ID, '/t', 'REG_SZ', '/d', file('manifest.xml'), '/f']);
      }
    },

    /**
     * After an app update, rewrite the add-in file the user already installed.
     * Changes no certificates or trust settings. Returns true if it changed.
     */
    async refresh() {
      if (!(await exists(file('manifest.xml')))) return false;
      const xml = manifestXml();
      if (await readFile(file('manifest.xml'), 'utf8') === xml && (platform !== 'darwin' || !(await exists(sideload)) || await readFile(sideload, 'utf8') === xml)) return false;
      await writeFile(file('manifest.xml'), xml);
      if (platform === 'darwin' && await exists(sideload)) await writeFile(sideload, xml);
      return true;
    },

    /** Undo everything install() did. Missing pieces are ignored. */
    async remove() {
      const quietly = (p) => p.catch(() => {});
      if (platform === 'darwin') {
        if (await exists(file('cert.pem'))) {
          const hash = new X509Certificate(await readFile(file('cert.pem'))).fingerprint.replace(/:/g, '');
          await quietly(exec('/usr/bin/security', ['remove-trusted-cert', file('cert.pem')]));
          await quietly(exec('/usr/bin/security', ['delete-certificate', '-Z', hash, keychain]));
        }
        await rm(sideload, { force: true });
      } else if (platform === 'win32') {
        await quietly(exec('reg.exe', ['delete', REGISTRY, '/v', ADDIN_ID, '/f']));
        const thumbprint = await readFile(file('thumbprint'), 'utf8').catch(() => '');
        if (/^[0-9a-f]{40}$/i.test(thumbprint)) {
          try {
            await exec('certutil.exe', ['-user', '-delstore', 'Root', thumbprint]);
          } catch (error) {
            // keep the record of the certificate, so removing it can be tried again
            throw new Error(`The add-in was unregistered, but Windows would not remove its certificate (${error.message}). Run Remove Add-in again, or delete “Chart Craft localhost” in certmgr.msc.`);
          }
        }
      }
      await rm(dir, { recursive: true, force: true });
    },
  };
}

/**
 * First launch: offer to set up PowerPoint once, so installing the app is the only step a person takes.
 * Never while building or testing, never twice, never when it is already set up.
 */
export function shouldOfferSetup({ installed, offered, env = {}, smoke = false }) {
  return !installed && !offered && !smoke && !env.CI && !env.CHARTCRAFT_NO_PROMPT;
}

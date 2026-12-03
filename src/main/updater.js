// Keeps installed copies current. Once a day it asks GitHub for the newest release. On Windows (the
// normal installer) it downloads the new installer, then on "Restart and update" runs it silently and
// reopens Chart Craft. On a Mac or the portable EXE it offers the download page, because an unsigned Mac
// app cannot replace itself and the portable copy has nothing to install over.

export const RELEASES_API = 'https://api.github.com/repos/hamzaziada4422/chart-craft/releases/latest';
export const RELEASES_PAGE = 'https://github.com/hamzaziada4422/chart-craft/releases/latest';
const DAY = 24 * 60 * 60 * 1000;

/** 1 when a is newer than b, -1 when older, 0 when the same ("v1.4.1" and "1.4.1" are equal). */
export function compareVersions(a, b) {
  const parts = (v) => String(v).replace(/^v/i, '').split(/[.+-]/).slice(0, 3).map((n) => Number.parseInt(n, 10) || 0);
  const [x, y] = [parts(a), parts(b)];
  for (let i = 0; i < 3; i++) if (x[i] !== y[i]) return x[i] > y[i] ? 1 : -1;
  return 0;
}

/** What to offer for this release on this machine, or null when nothing is newer. */
export function pickUpdate(release, { current, platform, portable }) {
  if (!release?.tag_name || release.draft || release.prerelease) return null;
  if (compareVersions(release.tag_name, current) <= 0) return null;
  const version = release.tag_name.replace(/^v/i, '');
  if (platform === 'win32' && !portable) {
    const asset = (release.assets || []).find((a) => a.name === 'Chart-Craft-Setup.exe')
      || (release.assets || []).find((a) => /-win-x64-setup\.exe$/.test(a.name));
    if (asset?.browser_download_url?.startsWith('https://github.com/')) {
      return { version, kind: 'install', url: asset.browser_download_url, size: asset.size, name: asset.name };
    }
  }
  return { version, kind: 'page', url: release.html_url?.startsWith('https://github.com/') ? release.html_url : RELEASES_PAGE };
}

/**
 * The command that runs the downloaded installer silently and opens Chart Craft again when it is done.
 * cmd.exe needs the whole thing wrapped in one more pair of quotes when it starts with a quoted path.
 */
export function relaunchCommand(installer, exe) {
  return ['/d', '/s', '/c', `""${installer}" /S & start "" "${exe}""`];
}

export function createUpdater({ app, net, dialog, shell, spawn, writeFile, tmpdir, path, env = process.env, notify = () => {} }) {
  let timer = null;
  let ready = null; // { version, file } once an installer has been downloaded
  let asking = false;
  const off = () => env.CI || env.CHARTCRAFT_NO_UPDATE || !app.isPackaged;

  async function check({ quiet = true } = {}) {
    if (off() && quiet) return null;
    const response = await net.fetch(RELEASES_API, { headers: { Accept: 'application/vnd.github+json', 'User-Agent': 'Chart-Craft-updater' } });
    if (!response.ok) throw new Error(`GitHub answered ${response.status}`);
    const update = pickUpdate(await response.json(), {
      current: app.getVersion(), platform: process.platform, portable: Boolean(env.PORTABLE_EXECUTABLE_DIR),
    });
    if (!update) {
      if (!quiet) await dialog.showMessageBox({ type: 'info', message: 'Chart Craft is up to date', detail: `You have version ${app.getVersion()}.` });
      return null;
    }
    if (update.kind === 'install') {
      if (ready?.version !== update.version) {
        const data = Buffer.from(await (await net.fetch(update.url)).arrayBuffer());
        if (update.size && data.length !== update.size) throw new Error('The downloaded update was incomplete.');
        const file = path.join(tmpdir(), `Chart-Craft-Setup-${update.version}.exe`);
        await writeFile(file, data);
        ready = { version: update.version, file };
      }
      notify(`Chart Craft ${update.version} is ready to install.`);
      await offerRestart();
    } else if (!asking) {
      asking = true;
      const answer = await dialog.showMessageBox({
        type: 'info', buttons: ['Download', 'Later'], defaultId: 0, cancelId: 1,
        message: `Chart Craft ${update.version} is available`,
        detail: `You have ${app.getVersion()}. Download the new version and install it over this one; your charts and settings stay.`,
      });
      asking = false;
      if (answer.response === 0) await shell.openExternal(update.url);
    }
    return update;
  }

  async function offerRestart() {
    if (!ready || asking) return;
    asking = true;
    const answer = await dialog.showMessageBox({
      type: 'info', buttons: ['Restart and update', 'Later'], defaultId: 0, cancelId: 1,
      message: `Chart Craft ${ready.version} is ready`,
      detail: 'Restart now to update. It takes a few seconds, and Chart Craft opens again by itself. If you choose Later, it updates the next time you quit.',
    });
    asking = false;
    if (answer.response === 0) installNow();
  }

  function installNow() {
    if (!ready) return;
    spawn('cmd.exe', relaunchCommand(ready.file, process.execPath), { detached: true, stdio: 'ignore', windowsVerbatimArguments: true, windowsHide: true }).unref();
    app.exit(0);
  }

  return {
    check,
    /** First check a little after start, then once a day while the app keeps running in the tray. */
    start() {
      if (off()) return;
      const run = () => check().catch(() => {});
      setTimeout(run, 15000);
      timer = setInterval(run, DAY);
    },
    stop() { clearInterval(timer); },
    /** Quitting with an update waiting installs it, without reopening the app. */
    installOnQuit() {
      if (!ready || process.platform !== 'win32') return false;
      spawn(ready.file, ['/S'], { detached: true, stdio: 'ignore' }).unref();
      return true;
    },
  };
}

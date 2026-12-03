import test from 'node:test';
import assert from 'node:assert/strict';
import { compareVersions, pickUpdate, relaunchCommand } from '../src/main/updater.js';

const release = {
  tag_name: 'v1.4.1', html_url: 'https://github.com/hamzaziada4422/chart-craft/releases/tag/v1.4.1',
  assets: [
    { name: 'Chart-Craft-1.4.1-win-x64-setup.exe', size: 10, browser_download_url: 'https://github.com/hamzaziada4422/chart-craft/releases/download/v1.4.1/Chart-Craft-1.4.1-win-x64-setup.exe' },
    { name: 'Chart-Craft-Setup.exe', size: 10, browser_download_url: 'https://github.com/hamzaziada4422/chart-craft/releases/download/v1.4.1/Chart-Craft-Setup.exe' },
  ],
};

test('versions compare numerically, with or without a v', () => {
  assert.equal(compareVersions('v1.4.1', '1.4.0'), 1);
  assert.equal(compareVersions('1.10.0', '1.9.9'), 1);
  assert.equal(compareVersions('v1.4.0', '1.4.0'), 0);
  assert.equal(compareVersions('1.3.3', '1.4.0'), -1);
});

test('installed Windows copies get the installer; Macs and the portable copy get the download page', () => {
  const win = pickUpdate(release, { current: '1.4.0', platform: 'win32', portable: false });
  assert.deepEqual([win.kind, win.version, win.name], ['install', '1.4.1', 'Chart-Craft-Setup.exe']);
  assert.equal(pickUpdate(release, { current: '1.4.0', platform: 'darwin' }).kind, 'page');
  assert.equal(pickUpdate(release, { current: '1.4.0', platform: 'win32', portable: true }).kind, 'page');
  assert.equal(pickUpdate(release, { current: '1.4.1', platform: 'win32' }), null, 'already current');
  assert.equal(pickUpdate({ ...release, prerelease: true }, { current: '1.0.0', platform: 'win32' }), null);
  const foreign = { ...release, assets: [{ name: 'Chart-Craft-Setup.exe', browser_download_url: 'https://evil.example/x.exe' }] };
  assert.equal(pickUpdate(foreign, { current: '1.0.0', platform: 'win32' }).kind, 'page', 'only GitHub downloads are run');
});

test('the restart command runs the installer silently and reopens the app, with paths that contain spaces', () => {
  const args = relaunchCommand('C:\\Users\\A B\\AppData\\Local\\Temp\\Chart-Craft-Setup-1.4.1.exe', 'C:\\Users\\A B\\AppData\\Local\\Programs\\Chart Craft\\Chart Craft.exe');
  assert.deepEqual(args.slice(0, 3), ['/d', '/s', '/c']);
  assert.equal(args[3], '""C:\\Users\\A B\\AppData\\Local\\Temp\\Chart-Craft-Setup-1.4.1.exe" /S & start "" "C:\\Users\\A B\\AppData\\Local\\Programs\\Chart Craft\\Chart Craft.exe""');
});

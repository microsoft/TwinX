// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import test from 'node:test';
import { openUrlInBrowser, resolvePortalOpenCommand } from '../dist/env/open-browser.js';

test('resolvePortalOpenCommand picks platform-appropriate launcher and skips headless Linux', () => {
  assert.deepEqual(
    resolvePortalOpenCommand('http://127.0.0.1:7321/', 'win32', {}),
    { cmd: 'cmd', args: ['/c', 'start', '', 'http://127.0.0.1:7321/'] },
  );
  assert.deepEqual(
    resolvePortalOpenCommand('http://127.0.0.1:7321/', 'darwin', {}),
    { cmd: 'open', args: ['http://127.0.0.1:7321/'] },
  );
  assert.deepEqual(
    resolvePortalOpenCommand('http://127.0.0.1:7321/', 'linux', { WSL_DISTRO_NAME: 'Ubuntu' }),
    { cmd: 'cmd.exe', args: ['/c', 'start', '', 'http://127.0.0.1:7321/'] },
  );
  assert.deepEqual(
    resolvePortalOpenCommand('http://127.0.0.1:7321/', 'linux', { DISPLAY: ':0' }),
    { cmd: 'xdg-open', args: ['http://127.0.0.1:7321/'] },
  );
  assert.equal(
    resolvePortalOpenCommand('http://127.0.0.1:7321/', 'linux', {}),
    null,
  );
});

test('openUrlInBrowser handles async spawn error without uncaughtException', () => {
  const infos = [];
  const warns = [];
  const log = {
    info: (msg, meta) => infos.push({ msg, meta }),
    warn: (msg, meta) => warns.push({ msg, meta }),
  };
  let unrefCalled = false;
  const fakeChild = Object.assign(new EventEmitter(), {
    unref() { unrefCalled = true; },
  });

  openUrlInBrowser('http://127.0.0.1:7321/', log, {
    platform: 'linux',
    env: { DISPLAY: ':0' },
    spawnFn: () => fakeChild,
  });

  assert.equal(unrefCalled, true);
  assert.equal(infos.length, 0, 'must not claim browser opened before spawn succeeds');
  fakeChild.emit('error', Object.assign(new Error('spawn xdg-open ENOENT'), { code: 'ENOENT' }));
  assert.equal(warns.length, 1);
  assert.match(warns[0].meta.err, /ENOENT/);
});

test('openUrlInBrowser skips spawn cleanly on headless Linux', () => {
  const infos = [];
  const warns = [];
  let spawned = false;
  openUrlInBrowser('http://127.0.0.1:7321/', {
    info: (msg, meta) => infos.push({ msg, meta }),
    warn: (msg, meta) => warns.push({ msg, meta }),
  }, {
    platform: 'linux',
    env: {},
    spawnFn: () => { spawned = true; throw new Error('should not spawn'); },
  });
  assert.equal(spawned, false);
  assert.equal(warns.length, 0);
  assert.equal(infos.length, 1);
  assert.match(infos[0].msg, /open manually/);
});

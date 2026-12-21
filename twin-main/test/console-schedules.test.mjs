// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { ConsoleHomeRouteSchema, readConsoleHomeTab } from '../dist/config.js';
import { cronToEnglish, expandCronOccurrences, isFrequentCron } from '../dist/web/static/schedules-view.js';

test('old home tabs open Conversations but cannot be saved as new preferences', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'console-home-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const overridesPath = join(dir, 'local-overrides.json');
  for (const route of ['test-chats', 'machines', 'schedules']) {
    writeFileSync(overridesPath, JSON.stringify({ consoleHomeTab: route }));
    assert.equal(await readConsoleHomeTab({ overridesPath }), route === 'schedules' ? route : 'conversations');
    assert.equal(ConsoleHomeRouteSchema.safeParse(route).success, route === 'schedules');
  }
});

test('timeline expands local calendar days and groups frequent schedules separately', () => {
  const start = new Date(2026, 2, 2).getTime();
  const end = new Date(2026, 2, 9).getTime() - 1;
  const occurrences = cron => expandCronOccurrences(cron, start, end).map(ts => new Date(ts));
  const weekdays = occurrences('0 9 * * 1-5');
  assert.deepEqual(weekdays.map(date => date.getDay()), [1, 2, 3, 4, 5]);
  assert.ok(weekdays.every(date => date.getHours() === 9 && date.getMinutes() === 0));
  assert.deepEqual(occurrences('30 9,18 * * 7').map(date => [date.getDay(), date.getHours()]), [[0, 9], [0, 18]]);
  assert.equal(cronToEnglish('0 9,18 * * *'), 'daily, at 09:00, 18:00');
  assert.equal(isFrequentCron('*/15 * * * *'), true);
  assert.equal(isFrequentCron('0 * * * *'), false);
  assert.deepEqual(occurrences('0 9 * * 1-3-5'), []);
});

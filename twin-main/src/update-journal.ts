// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { appendFileSync, existsSync, readFileSync, renameSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { z } from 'zod';
import type { UpdateEvent } from './auto-update.js';

const EventSchema = z.object({
  at: z.number().finite(),
  phase: z.enum(['disabled', 'checking', 'detected', 'waiting-idle', 'waiting-install', 'downloading', 'verifying', 'installing', 'preparing', 'installed', 'restarting', 'current', 'skipped', 'error']),
  version: z.string().nullable(),
  reason: z.string(),
});
export function appendUpdateEvent(dataDir: string, event: UpdateEvent): void {
  const path = join(dataDir, 'auto-update-events.jsonl');
  if (existsSync(path) && statSync(path).size > 1_048_576) renameSync(path, `${path}.previous`);
  appendFileSync(path, `${JSON.stringify(event)}\n`, 'utf8');
}

export function readUpdateEvents(dataDir: string): UpdateEvent[] {
  const path = join(dataDir, 'auto-update-events.jsonl');
  const rows: UpdateEvent[] = [];
  for (const file of [`${path}.previous`, path]) {
    if (!existsSync(file)) continue;
    for (const line of readFileSync(file, 'utf8').split('\n').filter(Boolean)) {
      rows.push(EventSchema.parse(JSON.parse(line)));
    }
  }
  return rows.slice(-100);
}

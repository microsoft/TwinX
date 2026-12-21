// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createReadStream } from 'node:fs';
import { readdir } from 'node:fs/promises';
import { join } from 'node:path';
import { createInterface } from 'node:readline';
import { z } from 'zod';
import { ConversationsRepo, isPersonalChatScopeId, personalChatKey, type PersonalChatIdentity } from './repo/conversations.js';
import { getLogger } from './log.js';

const log = getLogger('personal-chat-scopes');
const PersonalActivity = z.object({
  conversation: z.object({ id: z.string().min(1), conversationType: z.literal('personal'), tenantId: z.string().uuid() }),
  from: z.object({ aadObjectId: z.string().uuid() }),
  recipient: z.object({ id: z.string().regex(/^28:[0-9a-f-]{36}$/i) }),
  channelData: z.object({ app: z.object({ id: z.string() }).optional() }).optional(),
});

export function personalChatIdentity(activity: unknown, botAppId?: string): PersonalChatIdentity | undefined {
  const parsed = PersonalActivity.safeParse(activity);
  if (!parsed.success) return undefined;
  const a = parsed.data;
  const recipient = a.recipient.id.slice(3).toLowerCase();
  if (botAppId && recipient !== botAppId.toLowerCase()) return undefined;
  return { tenantId: a.conversation.tenantId, botAppId: recipient, appId: a.channelData?.app?.id, userId: a.from.aadObjectId };
}

/** Recover authenticated identity metadata, never replay messages or modify their timestamps. */
export async function restorePersonalChatScopes(repo: ConversationsRepo, dataDir: string, botAppId: string): Promise<void> {
  const candidates = new Set(repo.list().filter(c => c.kind === 'personal' && !c.personalScopeId && !isPersonalChatScopeId(c.id)).map(c => c.id));
  if (!candidates.size) {
    repo.initializePersonalScopes();
    return;
  }
  const identities = new Map<string, Map<string, PersonalChatIdentity>>();
  const dir = join(dataDir, 'inbound-payloads');
  let files: string[];
  try {
    files = await readdir(dir);
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err;
    log.info('personal identity archive unavailable; keeping unresolved chats separate', { count: candidates.size });
    repo.initializePersonalScopes();
    return;
  }
  for (const file of files.filter(f => /^inbound-\d{8}\.jsonl$/.test(f)).sort()) {
    const lines = createInterface({ input: createReadStream(join(dir, file)), crlfDelay: Infinity });
    for await (const line of lines) {
      if (!line.trim()) continue;
      let raw: unknown;
      try { raw = JSON.parse(line); } catch (err) {
        log.warn('invalid archived activity', { file, err: String(err) });
        continue;
      }
      const record = z.object({ activity: z.unknown() }).safeParse(raw);
      if (!record.success) continue;
      const parsed = PersonalActivity.safeParse(record.data.activity);
      if (!parsed.success || !candidates.has(parsed.data.conversation.id)) continue;
      const identity = personalChatIdentity(parsed.data, botAppId);
      if (identity) {
        const id = parsed.data.conversation.id;
        const values = identities.get(id) ?? new Map<string, PersonalChatIdentity>();
        values.set(personalChatKey(identity), identity);
        identities.set(id, values);
      }
    }
  }
  // All identities must be restored before choosing the latest donor.
  const excluded = new Set<string>();
  for (const [id, values] of identities) {
    if (!repo.restorePersonalIdentities(id, [...values.values()])) excluded.add(id);
  }
  repo.initializePersonalScopes(excluded);
  log.info('personal chat scopes restored', { candidates: candidates.size });
}

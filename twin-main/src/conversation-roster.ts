// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';
import { z } from 'zod';
import type { MemberRefreshOverride } from './config.js';
import type { ConversationMembersRepo } from './repo/conversation-members.js';
import { AAD_OBJECT_ID_PATTERN, type GlobalUsersRepo } from './repo/global-users.js';
import type { MembersResultPayload, ReadMembersPayload } from '../../protocol/relay.js';

type ReadMembersRequest = Omit<ReadMembersPayload, 'type' | 'requestId'>;
type MembersReadResult = Omit<MembersResultPayload, 'type' | 'requestId'>;
import { getLogger } from './log.js';
import { isChannelScopeId, isPendingChannelThread, memberConversationId } from './repo/conversations.js';

const HOUR_MS = 60 * 60 * 1000;
const refreshConfigSchema = z.object({
  ownerOnlyRetryHours: z.number().min(24).default(24),
  refreshIntervalHours: z.number().min(24).default(24),
});

const memberSchema = z.object({
  mri: z.string().regex(/^(?:(?:29:|8:orgid:)[A-Za-z0-9:_=+/.\-]+|28:[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})$/i),
  displayName: z.string().trim().min(1),
  aadOid: z.string().regex(AAD_OBJECT_ID_PATTERN).optional(),
});
const resultSchema = z.object({
  members: z.array(memberSchema),
  scope: z.enum(['chat', 'team', 'channel']),
  continuationToken: z.string().optional(),
  memberPage: z.object({
    received: z.number().int().min(0).max(10_000),
    considered: z.number().int().min(0).max(200),
    skipped: z.number().int().min(0).max(200),
    bots: z.number().int().min(0).max(200),
  }).optional(),
}).refine(({ members, memberPage: page }) => !page
  || page.considered <= page.received && members.length + page.skipped + page.bots === page.considered);
export interface RosterRefreshResult {
  ok: boolean;
  fetchedAt?: number;
  merged?: number;
  limited?: boolean;
  memberPage?: MembersReadResult['memberPage'];
  skipped?: 'initialized' | 'cooldown';
  error?: { code: string; message: string };
}

/** Teams installation and messages share roster hydration; manual refresh bypasses intervals. */
export class ConversationRoster {
  private readonly inFlight = new Map<string, Promise<RosterRefreshResult>>();
  private readonly failures = new Map<string, { retryAt: number; error: { code: string; message: string } }>();
  private readonly lastRefresh = new Map<string, RosterRefreshResult>();
  private readonly config: Required<MemberRefreshOverride>;
  private readonly log = getLogger('conversation-roster');

  constructor(private readonly deps: {
    db: Database;
    members: ConversationMembersRepo;
    users: GlobalUsersRepo;
    ownerOid?: string;
    botAppId?: string;
    memberRefresh?: MemberRefreshOverride;
    readMembers: (request: ReadMembersRequest) => Promise<MembersReadResult>;
    now?: () => number;
  }) {
    this.config = refreshConfigSchema.parse(deps.memberRefresh === undefined ? {} : deps.memberRefresh);
  }

  status(conversationId: string) {
    conversationId = memberConversationId(conversationId);
    return {
      refreshing: this.inFlight.has(conversationId),
      error: this.failures.get(conversationId)?.error ?? null,
      lastRefresh: this.lastRefresh.get(conversationId) ?? null,
    };
  }

  refresh(conversationId: string, trigger: 'manual' | 'teams'): Promise<RosterRefreshResult> {
    const cacheId = memberConversationId(conversationId);
    const running = this.inFlight.get(cacheId);
    if (running) return running;
    const pending = this.fetch(cacheId, conversationId, trigger).then((result) => {
      if (!result.skipped) this.lastRefresh.set(cacheId, result);
      return result;
    }).finally(() => this.inFlight.delete(cacheId));
    this.inFlight.set(cacheId, pending);
    return pending;
  }

  private hasOnlyOwner(conversationId: string): boolean {
    const ownerOid = this.deps.ownerOid?.toLowerCase();
    if (!ownerOid) return false;
    const botAppId = this.deps.botAppId?.toLowerCase();
    const people = this.deps.members.listForConversation(conversationId).filter((member) => {
      const mri = member.mri.toLowerCase();
      return !mri.startsWith('28:') && (!botAppId
        || mri !== botAppId && mri !== `8:orgid:${botAppId}` && member.aadOid?.toLowerCase() !== botAppId);
    });
    return people.length > 0 && people.every((member) => member.aadOid
      ? member.aadOid.toLowerCase() === ownerOid
      : member.mri.toLowerCase() === `8:orgid:${ownerOid}`);
  }

  private async fetch(conversationId: string, requestContextId: string, trigger: 'manual' | 'teams'): Promise<RosterRefreshResult> {
    const now = this.deps.now ?? Date.now;
    try {
      const row = this.deps.db.prepare('SELECT members_fetched_at FROM conversations WHERE id = ?')
        .get(conversationId) as { members_fetched_at: number | null } | undefined;
      if (!row) return this.fail(conversationId, 'NOT_FOUND', 'Conversation does not exist', now());
      const failure = this.failures.get(conversationId);
      if (trigger === 'teams' && failure && now() < failure.retryAt) {
        return { ok: false, skipped: 'cooldown', error: failure.error };
      }
      const ownerOnly = this.hasOnlyOwner(conversationId);
      // An owner-only seed may carry a legacy success marker. Until this process
      // actually fetches it, that marker must not postpone its first hydration.
      const lastFetchedAt = ownerOnly ? this.lastRefresh.get(conversationId)?.fetchedAt : row.members_fetched_at;
      const intervalMs = (ownerOnly
        ? this.config.ownerOnlyRetryHours : this.config.refreshIntervalHours) * HOUR_MS;
      if (trigger === 'teams' && lastFetchedAt != null && now() < lastFetchedAt + intervalMs) {
        return { ok: true, fetchedAt: lastFetchedAt, skipped: 'initialized' };
      }
      // Keep the actual post context for the relay while sharing the local cache.
      // An unknown post may still have a valid channel-root reference.
      let response = await this.deps.readMembers({ conversationId: requestContextId, pageSize: 200 });
      if (response.error?.code === 'CONTEXT_UNAVAILABLE' && requestContextId !== conversationId) {
        response = await this.deps.readMembers({ conversationId, pageSize: 200 });
      } else if (response.error?.code === 'CONTEXT_UNAVAILABLE' && isChannelScopeId(conversationId)) {
        // The channel configuration row may have no relay ref while an inbound
        // post does. This is a context hint only: the relay still authenticates it.
        const posts = this.deps.db.prepare(`
          SELECT c.id FROM conversations c JOIN conversations root ON root.id = ?
           WHERE c.kind = 'channel' AND c.tenant_id IS root.tenant_id
             AND EXISTS (
               SELECT 1 FROM events e WHERE e.conversation_id = c.id
                 AND e.source = 'user'
                 AND json_extract(e.raw_json, '$.event.provenanceSource') = 'teams'
             )
           ORDER BY c.last_event_at DESC
        `).all(conversationId) as { id: string }[];
        const post = posts.find((candidate) => candidate.id !== conversationId
          && memberConversationId(candidate.id) === conversationId
          && !isPendingChannelThread(candidate.id));
        if (post) {
          requestContextId = post.id;
          response = await this.deps.readMembers({ conversationId: post.id, pageSize: 200 });
        }
      }
      if (response.error && response.error.code !== 'NO_USABLE_MEMBERS') {
        return this.fail(conversationId, response.error.code, response.error.message, now(), response.error.retryAfterMs);
      }
      const parsed = resultSchema.safeParse(response);
      if (!parsed.success) {
        return this.fail(conversationId, 'INVALID_RESPONSE', 'Relay returned an invalid member list', now());
      }
      const snapshot = parsed.data.members.slice(0, 200);
      const page = parsed.data.memberPage;
      const limited = !!parsed.data.continuationToken || parsed.data.members.length > 200
        || !!page && page.considered < page.received;
      if (response.error && (snapshot.length || !page?.skipped)) {
        return this.fail(conversationId, 'INVALID_RESPONSE', 'Relay returned inconsistent member page details', now());
      }
      if (!snapshot.length && page?.skipped) {
        return {
          ...this.fail(conversationId, 'NO_USABLE_MEMBERS',
            `No usable members in this page (${page.skipped} skipped); previous cached members were kept${limited ? '; more members may remain' : ''}`, now()),
          memberPage: page, limited,
        };
      }
      const fetchedAt = now();
      this.deps.db.transaction(() => {
        const exists = this.deps.db.prepare('SELECT 1 FROM conversations WHERE id = ?').get(conversationId);
        if (!exists) throw new Error('Conversation disappeared during member refresh');
        for (const member of snapshot) {
          const isBot = member.mri.toLowerCase().startsWith('28:');
          this.deps.members.upsert({ conversationId, ...member, aadOid: isBot ? undefined : member.aadOid, at: fetchedAt });
          if (isBot) this.deps.users.recordBotSeen(member.mri.slice(3), member.displayName, undefined, fetchedAt);
          else if (member.aadOid) this.deps.users.recordSeen(member.aadOid, member.displayName, fetchedAt, member.mri);
        }
        this.deps.db.prepare('UPDATE conversations SET members_fetched_at = ? WHERE id = ?').run(fetchedAt, conversationId);
      })();
      this.failures.delete(conversationId);
      this.log.info('members refreshed', { conversationId, requestContextId, trigger, scope: parsed.data.scope, merged: snapshot.length, limited, memberPage: page });
      return { ok: true, fetchedAt, merged: snapshot.length, limited, ...(page ? { memberPage: page } : {}) };
    } catch (error) {
      this.log.error('member refresh failed', { conversationId, trigger, err: error instanceof Error ? error.stack : String(error) });
      return this.fail(conversationId, 'REFRESH_FAILED', 'Member refresh failed; the previous list was kept', now());
    }
  }

  private fail(conversationId: string, code: string, message: string, at: number, retryAfterMs = 0): RosterRefreshResult {
    this.failures.set(conversationId, {
      retryAt: at + Math.max(this.config.ownerOnlyRetryHours * HOUR_MS, retryAfterMs), error: { code, message },
    });
    this.log.warn('member refresh unavailable', { conversationId, code });
    return { ok: false, error: { code, message } };
  }
}

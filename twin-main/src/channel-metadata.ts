// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { createAzureCliCredential, getAzureCliToken, invalidateAzureCliToken } from './auth/azure-cli-path.js';
import { getLogger } from './log.js';

const Identity = z.object({ botAppId: z.uuid(), ownerId: z.uuid(), tenantId: z.uuid() });
type Identity = z.infer<typeof Identity>;
const channelIdPattern = /^19:[^/\\;?#]+@thread\.tacv2$/;
const TeamPage = z.object({
  value: z.array(z.object({ id: z.uuid() })).max(2000),
  '@odata.nextLink': z.string().max(16000).optional(),
});
const ChannelPage = z.object({
  value: z.array(z.object({
    id: z.string().max(2048), displayName: z.string().max(4000).nullish(), webUrl: z.string().max(16000).nullish(),
  })).max(2000),
  '@odata.nextLink': z.string().max(16000).optional(),
});
const Batch = z.object({
  responses: z.array(z.object({
    id: z.string(), status: z.number().int(),
    headers: z.record(z.string(), z.unknown()).optional(), body: z.unknown(),
  })).max(20),
});
const Hint = z.object({
  recipient: z.object({ id: z.string() }),
  conversation: z.object({ id: z.string() }),
  channelData: z.object({
    tenant: z.object({ id: z.uuid() }),
    team: z.object({ aadGroupId: z.uuid() }),
    channel: z.object({ id: z.string() }),
  }),
});
export interface ChannelMetadata {
  channelId: string; teamId: string; tenantId: string; name: string; webUrl: string;
}
export interface ChannelMetadataSnapshot {
  schemaVersion: 1; botAppId: string; ownerId: string; tenantId: string;
  state: 'pending' | 'available' | 'partial' | 'unavailable';
  checkedAt: number | null; message: string;
  channels: ChannelMetadata[]; unresolvedChannelIds: string[];
}
interface MetadataIo {
  token(signal: AbortSignal): Promise<string>;
  fetcher: typeof fetch;
  now(): number;
  log(code: string): void;
}
class MetadataError extends Error {
  constructor(readonly code: string, message: string, readonly retryAfterMs = 60_000) { super(message); }
}
interface ChannelJob { teamId: string; url: string; page: number }
interface StoredChannelContext { id: string; tenantId: string | null; teamsTeamId: string | null }

export function knownChannelIds(ids: string[]): string[] {
  const result = [...new Set(ids.map(id => id.split(';messageid=')[0]).filter(id => channelIdPattern.test(id)))].sort();
  if (result.length > 1000) throw new MetadataError('LIMIT', 'Channel discovery exceeds the supported size.');
  return result;
}

export class ChannelMetadataService {
  private readonly identity: Identity;
  private readonly io: MetadataIo;
  private readonly hints = new Map<string, string>();
  private readonly abort = new AbortController();
  private pending?: Promise<void>;
  private channels = new Map<string, ChannelMetadata>();
  private checkedAt: number | null = null;
  private lastTargets = '';
  private nextAt = 0;
  private retryAt = 0;
  private problem?: MetadataError;
  private closed = false;

  constructor(identity: Identity, io: Partial<MetadataIo> = {}) {
    this.identity = Identity.parse(identity);
    const credential = createAzureCliCredential({ tenantId: identity.tenantId });
    this.io = {
      token: async signal => {
        const token = await getAzureCliToken(credential, 'https://graph.microsoft.com/.default', { abortSignal: signal });
        if (!token) throw new MetadataError('AUTH_REQUIRED', 'Sign in as the bot owner with Azure CLI on the backend machine.');
        return token.token;
      },
      fetcher: fetch,
      now: Date.now,
      log: code => getLogger('channel-metadata').warn('channel lookup incomplete', { code }),
      ...io,
    };
  }

  /** Input comes from the authenticated relay activity, never a desktop request. */
  observe(activity: unknown): void {
    const parsed = Hint.safeParse(activity);
    if (!parsed.success) return;
    const { recipient, conversation, channelData: data } = parsed.data;
    const { botAppId, tenantId } = this.identity;
    if (recipient.id.toLowerCase().replace(/^28:/, '') !== botAppId.toLowerCase()
      || data.tenant.id.toLowerCase() !== tenantId.toLowerCase()
      || !channelIdPattern.test(data.channel.id)
      || !conversation.id.startsWith(data.channel.id + ';messageid=')) return;
    this.rememberHint(data.channel.id, data.team.aadGroupId.toLowerCase());
  }

  private rememberHint(channelId: string, teamId: string): void {
    if (this.hints.get(channelId) === teamId) return;
    if (this.hints.size >= 1000 && !this.hints.has(channelId)) {
      this.io.log('HINT_LIMIT');
      return;
    }
    this.hints.set(channelId, teamId);
    this.nextAt = 0;
  }

  /** Stored context comes only from this bot's server-owned conversation registry. */
  read(sourceIds: string[], storedContexts: StoredChannelContext[] = []): ChannelMetadataSnapshot {
    const ids = knownChannelIds(sourceIds);
    if (!this.closed) {
      const targets = new Set(ids);
      for (const row of storedContexts) {
        if (row.teamsTeamId === null || row.tenantId === null) continue;
        const channelId = row.id.split(';messageid=')[0];
        if (!targets.has(channelId) || row.tenantId.toLowerCase() !== this.identity.tenantId.toLowerCase()
          || !z.uuid().safeParse(row.teamsTeamId).success) {
          this.io.log('INVALID_STORED_CONTEXT');
          continue;
        }
        if (!this.hints.has(channelId)) this.rememberHint(channelId, row.teamsTeamId.toLowerCase());
      }
    }
    const key = JSON.stringify(ids);
    if (!this.closed && ids.length && !this.pending && this.io.now() >= this.retryAt
      && (key !== this.lastTargets || this.io.now() >= this.nextAt)) {
      this.pending = this.refresh(ids, key).finally(() => { this.pending = undefined; });
    }
    const channels = ids.flatMap(id => {
      const channel = this.channels.get(id);
      return channel ? [{ ...channel }] : [];
    });
    const unresolvedChannelIds = ids.filter(id => !this.channels.has(id));
    const state = this.closed ? 'unavailable' : !ids.length ? 'available' : this.pending ? 'pending'
      : !unresolvedChannelIds.length ? 'available' : channels.length ? 'partial' : 'unavailable';
    const message = this.closed ? 'Channel metadata lookup has stopped.'
      : !ids.length ? 'No channel sessions need discovery.'
        : this.pending ? 'Discovering channel names and Teams links on the backend...'
          : state === 'available' ? 'Channel names and Teams links are current.'
            : `${unresolvedChannelIds.length} channel(s) unresolved. ${this.problem?.message ?? 'The backend owner may not have access to these channels.'}`;
    return { schemaVersion: 1, ...this.identity, state, checkedAt: this.checkedAt, message,
      channels: this.closed ? [] : channels, unresolvedChannelIds };
  }

  async close(): Promise<void> {
    this.closed = true;
    this.abort.abort();
    await this.pending;
    this.channels.clear();
  }

  private failure(status: number, retry: unknown): MetadataError {
    if (status === 401) {
      invalidateAzureCliToken('https://graph.microsoft.com/.default', this.identity.tenantId);
      return new MetadataError('AUTH_REQUIRED', 'Refresh the backend owner Microsoft sign-in; desktop sign-in is separate.');
    }
    if (status === 403) return new MetadataError('PERMISSION_REQUIRED', 'The backend owner needs authorized Graph channel-read permission.');
    if (status === 429) {
      const value = typeof retry === 'string' ? retry : '';
      const delay = /^\d+$/.test(value) ? Number(value) * 1000 : Date.parse(value) - this.io.now();
      return new MetadataError('THROTTLED', 'Graph throttled channel discovery; the backend will retry later.',
        Number.isFinite(delay) ? Math.max(60_000, delay) : 60_000);
    }
    return new MetadataError('GRAPH_UNAVAILABLE', 'Graph channel metadata is unavailable; the backend will retry later.');
  }

  private async json(url: URL, token: string, signal: AbortSignal, body?: unknown): Promise<unknown> {
    if (url.origin !== 'https://graph.microsoft.com' || !url.pathname.startsWith('/v1.0/')) {
      throw new MetadataError('INVALID_METADATA', 'Graph returned an invalid metadata destination.');
    }
    let response: Response;
    try {
      response = await this.io.fetcher(url, {
        method: body === undefined ? 'GET' : 'POST',
        headers: { Authorization: `Bearer ${token}`, ...(body === undefined ? {} : { 'content-type': 'application/json' }) },
        ...(body === undefined ? {} : { body: JSON.stringify(body) }),
        redirect: 'error', signal: AbortSignal.any([signal, AbortSignal.timeout(60_000)]),
      });
    } catch {
      throw new MetadataError('NETWORK', 'Graph could not be reached; channel discovery will retry later.');
    }
    if (!response.ok) {
      await response.body?.cancel();
      throw this.failure(response.status, response.headers.get('retry-after'));
    }
    if (!response.headers.get('content-type')?.includes('application/json') || !response.body) {
      await response.body?.cancel();
      throw new MetadataError('INVALID_METADATA', 'Graph returned an invalid metadata response.');
    }
    const reader = response.body.getReader();
    const chunks: Uint8Array[] = [];
    let size = 0;
    try {
      try {
        for (;;) {
          const chunk = await reader.read();
          if (chunk.done) break;
          size += chunk.value.length;
          if (size > 4_000_000) throw new MetadataError('LIMIT', 'Graph metadata response exceeded the supported size.');
          chunks.push(chunk.value);
        }
      } finally {
        await reader.cancel();
      }
    } catch (error) {
      if (error instanceof MetadataError) throw error;
      throw new MetadataError('NETWORK', 'Graph metadata response was interrupted; channel discovery will retry later.');
    }
    try { return JSON.parse(Buffer.concat(chunks).toString('utf8')); }
    catch { throw new MetadataError('INVALID_METADATA', 'Graph returned invalid metadata JSON.'); }
  }

  private graphUrl(route: string): URL {
    const url = new URL(route, 'https://graph.microsoft.com');
    if (url.origin !== 'https://graph.microsoft.com' || url.username || url.password || url.hash) {
      throw new MetadataError('INVALID_METADATA', 'Graph returned an invalid pagination link.');
    }
    return url;
  }

  private channelRow(row: z.infer<typeof ChannelPage>['value'][number], teamId: string): ChannelMetadata {
    if (!row.displayName?.trim() || !row.webUrl) {
      throw new MetadataError('INVALID_METADATA', 'Graph returned incomplete channel metadata.');
    }
    const url = new URL(row.webUrl);
    const parts = url.pathname.split('/').filter(Boolean).map(decodeURIComponent);
    if (url.protocol !== 'https:' || !['teams.microsoft.com', 'teams.cloud.microsoft'].includes(url.hostname)
      || url.username || url.password || url.port || url.hash
      || parts.length !== 4 || parts[0] !== 'l' || parts[1] !== 'channel' || parts[2] !== row.id
      || url.searchParams.getAll('groupId').length !== 1 || url.searchParams.getAll('tenantId').length !== 1
      || url.searchParams.get('groupId')?.toLowerCase() !== teamId.toLowerCase()
      || url.searchParams.get('tenantId')?.toLowerCase() !== this.identity.tenantId.toLowerCase()) {
      throw new MetadataError('INVALID_METADATA', 'Graph channel and Teams address identities do not match.');
    }
    return { channelId: row.id, teamId, tenantId: this.identity.tenantId, name: row.displayName.trim(), webUrl: url.href };
  }

  private async refresh(ids: string[], key: string): Promise<void> {
    const found = new Map<string, ChannelMetadata>();
    const targets = new Set(ids);
    let problem: MetadataError | undefined;
    const signal = AbortSignal.any([this.abort.signal, AbortSignal.timeout(120_000)]);
    try {
      const token = await this.io.token(signal);
      if (!token) throw new MetadataError('AUTH_REQUIRED', 'Sign in as the bot owner on the backend machine.');
      const me = z.object({ id: z.uuid() }).parse(await this.json(this.graphUrl('/v1.0/me?$select=id'), token, signal));
      if (me.id.toLowerCase() !== this.identity.ownerId.toLowerCase()) {
        invalidateAzureCliToken('https://graph.microsoft.com/.default', this.identity.tenantId);
        throw new MetadataError('OWNER_MISMATCH', 'The backend Graph account does not match this bot owner.');
      }
      const queried = new Set<string>();
      let requestCount = 0;
      const readTeams = async (teamIds: string[]) => {
        const jobs: ChannelJob[] = teamIds.filter(id => !queried.has(id)).map(teamId => {
          queried.add(teamId);
          return { teamId, page: 0, url: `/teams/${encodeURIComponent(teamId)}/channels?$select=id,displayName,webUrl` };
        });
        while (jobs.length && found.size !== targets.size) {
          signal.throwIfAborted();
          const batch = jobs.splice(0, 20);
          requestCount += batch.length;
          if (requestCount > 300) throw new MetadataError('LIMIT', 'Channel discovery exceeded its request budget.');
          const result = Batch.parse(await this.json(this.graphUrl('/v1.0/$batch'), token, signal, {
            requests: batch.map((job, i) => ({ id: String(i), method: 'GET', url: job.url })),
          }));
          if (result.responses.length !== batch.length || new Set(result.responses.map(row => row.id)).size !== batch.length) {
            throw new MetadataError('INVALID_METADATA', 'Graph metadata batch response was incomplete.');
          }
          for (const response of result.responses) {
            if (!/^(0|[1-9]\d*)$/.test(response.id) || !batch[Number(response.id)]) {
              throw new MetadataError('INVALID_METADATA', 'Graph metadata response correlation was invalid.');
            }
            const job = batch[Number(response.id)];
            if (response.status !== 200) {
              const retry = Object.entries(response.headers ?? {}).find(([name]) => name.toLowerCase() === 'retry-after')?.[1];
              const failure = this.failure(response.status, retry);
              if (!problem || failure.retryAfterMs > problem.retryAfterMs) problem = failure;
              continue;
            }
            const page = ChannelPage.parse(response.body);
            for (const row of page.value) {
              if (!targets.has(row.id)) continue;
              const channel = this.channelRow(row, job.teamId);
              if (found.has(row.id) && found.get(row.id)?.teamId !== channel.teamId) {
                throw new MetadataError('INVALID_METADATA', 'Graph returned conflicting channel identities.');
              }
              found.set(row.id, channel);
            }
            const next = page['@odata.nextLink'];
            if (next) {
              const url = this.graphUrl(next);
              if (url.pathname !== `/v1.0/teams/${job.teamId}/channels` || job.page >= 4) {
                throw new MetadataError('INVALID_METADATA', 'Graph channel pagination was invalid or exceeded its limit.');
              }
              jobs.push({ ...job, page: job.page + 1, url: url.pathname.slice('/v1.0'.length) + url.search });
            }
          }
        }
      };
      await readTeams([...new Set(ids.flatMap(id => this.hints.has(id) ? [this.hints.get(id)!] : []))]);
      if (found.size !== targets.size) {
        const teams: string[] = [];
        let next: string | undefined = '/v1.0/me/joinedTeams';
        for (let page = 0; next && page < 5; page++) {
          const url = this.graphUrl(next);
          if (url.pathname !== '/v1.0/me/joinedTeams') throw new MetadataError('INVALID_METADATA', 'Graph team pagination was invalid.');
          const result = TeamPage.parse(await this.json(url, token, signal));
          teams.push(...result.value.map(team => team.id.toLowerCase()));
          if (teams.length > 1000) throw new MetadataError('LIMIT', 'Team discovery exceeded the supported size.');
          next = result['@odata.nextLink'];
        }
        if (next) throw new MetadataError('LIMIT', 'Team discovery exceeded its page limit.');
        await readTeams([...new Set(teams)]);
      }
    } catch (error) {
      problem = error instanceof MetadataError ? error
        : new MetadataError('LOOKUP_FAILED', 'Channel metadata could not be read. Check backend Microsoft sign-in and Graph access.');
      if (['INVALID_METADATA', 'OWNER_MISMATCH', 'LOOKUP_FAILED'].includes(problem.code)) found.clear();
    }
    if (this.closed) return;
    this.channels = found;
    this.checkedAt = this.io.now();
    this.lastTargets = key;
    this.problem = problem;
    const complete = found.size === targets.size;
    this.nextAt = this.checkedAt + (complete ? 600_000 : problem?.retryAfterMs ?? 300_000);
    this.retryAt = problem ? this.checkedAt + problem.retryAfterMs : 0;
    if (!complete) this.io.log(problem?.code ?? 'CHANNELS_UNRESOLVED');
  }
}

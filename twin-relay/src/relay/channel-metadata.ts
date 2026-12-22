// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { ConnectorClient } from '@microsoft/agents-hosting';
import type { TeamsLayer } from './teams.js';
import { resolveMemberRef } from './members.js';
import { log } from '../shared/log.js';
import type { ChannelMetadataResult } from '../../../protocol/relay.js';
export type { ChannelMetadataResult } from '../../../protocol/relay.js';

const requests = new Map<string, number>();

function object(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Error('Invalid connector metadata');
  return value as Record<string, unknown>;
}

function name(value: unknown): string | null {
  if (value == null || value === '') return null;
  if (typeof value !== 'string' || value.length > 1024) throw new Error('Invalid connector name');
  return value.trim() || null;
}

export async function readChannelMetadata(
  layer: TeamsLayer, botAppId: string, tenantId: string, input: unknown,
): Promise<ChannelMetadataResult> {
  const fail = (code: string, message: string): ChannelMetadataResult => ({ error: { code, message } });
  if (!input || typeof input !== 'object' || Array.isArray(input)
    || Object.keys(input).some(key => key !== 'conversationId')) {
    return fail('INVALID_REQUEST', 'Expected a conversation ID');
  }
  const id = (input as { conversationId?: unknown }).conversationId;
  if (typeof id !== 'string' || !id || id.length > 2048 || /[\x00-\x1f]/.test(id)) {
    return fail('INVALID_REQUEST', 'Expected a conversation ID');
  }
  const ref = resolveMemberRef(botAppId, id, tenantId);
  const teamId = ref?.memberContext?.teamId;
  const channelId = ref?.memberContext?.channelId;
  const adapter = layer.adapters.get(botAppId);
  if (!ref || !teamId || !channelId || !adapter) {
    return fail('CONTEXT_UNAVAILABLE', 'Authenticated team and channel context is unavailable');
  }
  const now = Date.now();
  const cooldownKey = `${botAppId}\0${channelId}`;
  if ((requests.get(cooldownKey) ?? 0) > now) return fail('RATE_LIMITED', 'Channel metadata read is cooling down');
  if (requests.size > 1000) {
    for (const [k, until] of requests) {
      if (until <= now) requests.delete(k);
    }
  }
  requests.set(cooldownKey, now + 15_000);
  const controller = new AbortController();
  let timer: NodeJS.Timeout | undefined;
  let result: ChannelMetadataResult = fail('UPSTREAM_FAILED', 'Connector did not return metadata');
  try {
    await Promise.race([
      new Promise<never>((_, reject) => {
        timer = setTimeout(() => { controller.abort(); reject(new Error('Channel metadata timed out')); }, 15_000);
      }),
      adapter.continueConversation(botAppId, ref, async ctx => {
        if (controller.signal.aborted) return;
        // Capture errors inside the callback: adapters may swallow callback failures.
        try {
          const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
          if (!connector?.axiosInstance) throw new Error('Authenticated connector unavailable');
          const get = async (path: string) => {
            const response = await connector.axiosInstance.get(path, {
              signal: controller.signal, timeout: 10_000, maxContentLength: 2 * 1024 * 1024,
              maxRedirects: 0, validateStatus: () => true,
            });
            if (response.status !== 200) throw new Error(`Connector HTTP ${response.status}`);
            return object(response.data);
          };
          const team = await get(`v3/teams/${encodeURIComponent(teamId)}`);
          const list = await get(`v3/teams/${encodeURIComponent(teamId)}/conversations`);
          if (team.id !== teamId || typeof team.aadGroupId !== 'string'
            || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(team.aadGroupId)
            || !Array.isArray(list.conversations)) throw new Error('Inconsistent connector team metadata');
          const channel = list.conversations.map(object).find(item => item.id === channelId);
          if (!channel) {
            log.info('[channel-metadata] channel missing from connector team list', { botAppId, conversationId: id, channelId });
            result = fail('CHANNEL_NOT_FOUND', 'Channel missing from connector team list');
            return;
          }
          const channelName = name(channel.name);
          result = { metadata: {
            teamId: team.aadGroupId, teamName: name(team.name), channelId, channelName,
            channelNameStatus: channelName ? 'available' : channelId === teamId ? 'default' : 'missing',
          } };
          log.info('[channel-metadata] read', { botAppId, conversationId: id, channelId, channelNameStatus: result.metadata!.channelNameStatus });
        } catch (error) {
          log.warn('[channel-metadata] connector failed', { botAppId, conversationId: id, err: error instanceof Error ? error.message : String(error) });
          result = fail('UPSTREAM_FAILED', 'Unable to read channel metadata from Connector');
        }
      }),
    ]);
    return result;
  } catch (error) {
    log.warn('[channel-metadata] read failed', { botAppId, conversationId: id, err: error instanceof Error ? error.message : String(error) });
    return fail(controller.signal.aborted ? 'TIMEOUT' : 'UPSTREAM_FAILED', 'Channel metadata lookup failed');
  } finally {
    clearTimeout(timer);
    requests.set(cooldownKey, Date.now() + 1000);
  }
}

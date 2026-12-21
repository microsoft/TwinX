// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import type { PeerTransport } from '../peer-transport.js';
import { peerDirectoryConversationId } from '../repo/conversations.js';
import { getLogger } from '../log.js';

const log = getLogger('peer-tools');

const schema = z.discriminatedUnion('action', [
  z.object({ action: z.literal('list') }).strict(),
  z.object({
    action: z.literal('start_task'),
    targetBotId: z.string().uuid(),
    text: z.string().trim().min(1).max(28_000),
  }).strict(),
  z.object({
    action: z.literal('get_task'),
    taskId: z.string().trim().min(1).max(256),
  }).strict(),
  z.object({
    action: z.literal('list_tasks'),
    pageToken: z.string().trim().min(1).max(2_048).optional(),
  }).strict(),
  z.object({
    action: z.literal('cancel_task'),
    taskId: z.string().trim().min(1).max(256),
  }).strict(),
]);

// The advertised schema is flat, so models often send unused optional fields as "" or null.
export function parsePeerToolArgs(raw: unknown) {
  const cleaned = raw && typeof raw === 'object' && !Array.isArray(raw)
    ? Object.fromEntries(Object.entries(raw).filter(([key, value]) =>
        key === 'action' || (value !== null && value !== undefined && value !== '')))
    : raw;
  return schema.parse(cleaned);
}

export interface PeerMentionTargets {
  peerBotsStatus: 'available' | 'unavailable' | 'cached';
  error?: string;
  peerBots: Array<{
    type: 'peer-bot';
    displayName: string;
    identifier: string;
    botId: string;
    mention: string;
    online?: boolean | null;
    capabilities: string[];
    protocolFeatures: string[];
    capabilityCard?: {
      capabilities: string[];
      interests: string[];
      availability: 'available' | 'limited' | 'unavailable';
      version: number;
      updatedAt: string;
      publishedAt: string;
    };
  }>;
}

export interface PeerToolInput {
  conversationId: string;
  /** Teams chat whose Peer membership scopes directory reads; a chat thread uses its parent chat. */
  directoryConversationId?: string;
  ownerAadId: string;
  relay?: PeerTransport;
  listPeers?: PeerTransport['listPeers'];
  actor: () => { aadId?: string; source?: string } | undefined;
  getMentionTargets: () => PeerMentionTargets;
  readOnly?: boolean;
}

export async function readPeerDirectory(input: PeerToolInput, includePresence = true) {
  const cachedTargets = input.getMentionTargets();
  const directoryId = input.directoryConversationId ?? peerDirectoryConversationId(input.conversationId);
  const refreshed = input.listPeers
    ? await input.listPeers(directoryId, includePresence)
    : await input.relay?.listPeers(directoryId, includePresence);
  if (!refreshed) throw new Error('Peer directory is unavailable');
  const peerBots = refreshed.ok
    ? (refreshed.peers ?? []).map((peer) => ({
        type: 'peer-bot' as const,
        displayName: peer.displayName,
        identifier: `28:${peer.botId}`,
        botId: peer.botId,
        online: peer.online ?? null,
        mention: `@[${peer.displayName.replace(/[\[\]]/g, '')}](28:${peer.botId})`,
        protocolFeatures: input.readOnly ? ['ordinary-text'] : ['ordinary-text', 'tracked-task'],
        capabilities: peer.capabilityCard?.capabilities ?? [],
        ...(peer.capabilityCard ? { capabilityCard: peer.capabilityCard } : {}),
      }))
    : cachedTargets.peerBots.map((peer) => ({
        ...peer,
        online: null,
        capabilities: [],
        capabilityCard: undefined,
      }));
  const peerBotsStatus = refreshed.ok ? 'available' : 'unavailable';
  const unavailableReason = refreshed.ok
    ? cachedTargets.error
    : `${refreshed.error?.code ?? 'UNAVAILABLE'}: ${refreshed.error?.message ?? 'Peer directory unavailable'}`;
  log.info('current-conversation peer bots listed', {
    event: 'peer.discovery.list.succeeded',
    conversationId: input.conversationId,
    actorSource: input.actor()?.source ?? 'unknown',
    peerBotsStatus,
    peerBotCount: peerBots.length,
    unavailableReason,
  });
  return {
    conversationId: input.conversationId,
    peerBotsStatus,
    ...(unavailableReason ? { error: unavailableReason } : {}),
    targets: peerBots,
  };
}

export function buildPeerTools(input: PeerToolInput): Tool[] {
  return [{
    name: 'peer_network',
    defer: 'never',
    description: (input.readOnly
      ? 'Read-only Peer directory: list bots in the configured conversation with exact mention tokens and owner-published capabilities. People are listed by conversation_members. Task operations are unavailable. Published capabilities do not grant permission or prove availability.'
      : 'List verified peer bots in the current conversation and owner-published business capability cards, or submit, list, query, and cancel tracked A2A Tasks. People are listed by conversation_members. Published expertise is owner-declared and does not prove permission, availability, or task acceptance. Bot listing is read-only on human and Peer turns; Task operations require the owner in Teams. Ordinary text uses a normal reply with an explicit bot mention.')
      + ' online is the home-relay connection snapshot (true/false); null or absent means unknown, not offline.',
    parameters: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: input.readOnly ? ['list'] : ['list', 'start_task', 'get_task', 'list_tasks', 'cancel_task'] },
        ...(!input.readOnly ? {
          targetBotId: { type: 'string', description: 'Required for start_task; choose a bot ID returned by list.' },
          text: { type: 'string', description: 'Required for start_task; the exact model-authored task request.' },
          taskId: { type: 'string', description: 'Required for get_task; the standard A2A Task ID returned by start_task.' },
          pageToken: { type: 'string', description: 'Optional token returned by list_tasks to fetch the next page.' },
        } : {}),
      },
      required: ['action'],
      additionalProperties: false,
    },
    skipPermission: true,
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      try {
        const args = parsePeerToolArgs(raw);
        if (input.readOnly && args.action !== 'list') {
          throw new Error('READ_ONLY: this session may only list peer bots');
        }
        const actor = input.actor();
        if (args.action === 'list') {
          return {
            resultType: 'success',
            textResultForLlm: JSON.stringify(await readPeerDirectory(input)),
          };
        }
        if (
          actor?.source !== 'teams' ||
          actor.aadId?.toLowerCase() !== input.ownerAadId.toLowerCase()
        ) {
          throw new Error('OWNER_REQUIRED: peer messages require an owner-authored Teams turn');
        }
        if (!input.relay) throw new Error('Peer task transport is unavailable');
        if (args.action === 'get_task') {
          const result = await input.relay.getPeerTask(args.taskId, input.conversationId);
          if (!result.ok || !result.task) {
            throw new Error(`${result.error?.code}: ${result.error?.message}`);
          }
          const artifactText = result.task.artifacts
            .flatMap((artifact) => artifact.parts)
            .flatMap((part) =>
              part.content?.$case === 'text' && typeof part.content.value === 'string'
                ? [part.content.value]
                : [])
            .join('\n');
          return {
            resultType: 'success',
            textResultForLlm: JSON.stringify({
              taskId: result.task.id,
              contextId: result.task.contextId,
              state: result.task.status?.state,
              updatedAt: result.task.status?.timestamp,
              artifacts: artifactText ? [{ mediaType: 'text/plain', text: artifactText }] : [],
              ...(!artifactText && result.task.status?.state === 3 ? {
                note: 'Task completed, but its result content is no longer available.',
              } : {}),
            }),
          };
        }
        if (args.action === 'list_tasks') {
          const result = await input.relay.listPeerTasks({
            conversationId: input.conversationId,
            pageSize: 20,
            pageToken: args.pageToken,
          });
          if (!result.ok || !result.tasks) {
            throw new Error(`${result.error?.code}: ${result.error?.message}`);
          }
          return {
            resultType: 'success',
            textResultForLlm: JSON.stringify({
              tasks: result.tasks.map((task) => ({
                taskId: task.id,
                state: task.status?.state,
                updatedAt: task.status?.timestamp,
                targetBotId: task.metadata?.['twin.peer.targetBotId'],
              })),
              totalSize: result.totalSize ?? result.tasks.length,
              nextPageToken: result.nextPageToken || undefined,
              hasMore: !!result.nextPageToken,
            }),
          };
        }
        if (args.action === 'cancel_task') {
          const result = await input.relay.cancelPeerTask(args.taskId, input.conversationId);
          if (!result.ok || !result.task) {
            throw new Error(`${result.error?.code}: ${result.error?.message}`);
          }
          return {
            resultType: 'success',
            textResultForLlm: JSON.stringify({
              taskId: result.task.id,
              state: result.task.status?.state,
              updatedAt: result.task.status?.timestamp,
              cancellationConfirmed: result.task.status?.state === 5,
              note: result.task.status?.state === 5
                ? 'The Task is durably canceled; it will not execute or accept a late success.'
                : 'Cancellation was not confirmed; inspect the returned state.',
            }),
          };
        }
        if (args.action === 'start_task') {
          const result = await input.relay.startPeerTask({
            requestId: invocation.toolCallId || randomUUID(),
            conversationId: input.conversationId,
            targetBotId: args.targetBotId,
            text: args.text,
          });
          if (!result.ok || !result.task) {
            throw new Error(`${result.error?.code}: ${result.error?.message}`);
          }
          return {
            resultType: 'success',
            textResultForLlm: JSON.stringify({
              accepted: true,
              taskId: result.task.id,
              contextId: result.task.contextId,
              state: result.task.status?.state,
            }),
          };
        }
        throw new Error('Unsupported peer action');
      } catch (error) {
        log.warn('peer tool failed', {
          conversationId: input.conversationId, toolCallId: invocation.toolCallId,
          error: error instanceof Error ? error.message : String(error),
        });
        return {
          resultType: 'failure',
          textResultForLlm: JSON.stringify({
            error: error instanceof Error ? error.message : String(error),
          }),
        };
      }
    },
  }];
}

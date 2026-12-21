// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Tool } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';
import { readPeerDirectory, type PeerToolInput } from './peer-tools.js';

const log = getLogger('peer-v2-tools');
const schema = z.object({ action: z.literal('list') }).strict();

export function buildPeerV2Tools(input: PeerToolInput & {
  self?: { botId: string; displayName: string };
  peerId?: string | null;
}): Tool[] {
  return [{
    name: 'peer_network',
    defer: 'never',
    description: 'Twin Peer 2.0 directory: list peer bots in this conversation.'
      + ' Read-only; no messages or Task operations. Returns targets with exact mention tokens and owner-published capabilities; isSelf marks this bot, not a message target.'
      + ' peerBotsStatus=unavailable means discovery failed, not that no bots exist; targets may be cached. See error for details when present.'
      + ' online is the home-relay connection snapshot (true/false); null or absent means unknown, not offline.'
      + ' Entries do not prove reachability, permission or task acceptance. People are listed by conversation_members.',
    parameters: {
      type: 'object', properties: { action: { type: 'string', enum: ['list'] } },
      required: ['action'], additionalProperties: false,
    },
    skipPermission: true,
    handler: async (raw, invocation) => {
      try {
        schema.parse(raw);
        const directory = await readPeerDirectory({ ...input, readOnly: true });
        if (input.peerId && input.self) {
          const self = input.self;
          directory.targets = [
            { type: 'peer-bot', botId: self.botId, displayName: self.displayName,
              identifier: `28:${self.botId}`,
              mention: `@[${self.displayName.replace(/[\[\]]/g, '')}](28:${self.botId})`,
              protocolFeatures: ['ordinary-text'], capabilities: [],
              online: input.relay?.isConnected() ?? null },
            ...directory.targets.filter(p => p.botId.toLowerCase() !== self.botId.toLowerCase()),
          ];
        }
        return { resultType: 'success', textResultForLlm: JSON.stringify({
          ...directory,
          targets: directory.targets.map(target => ({
            ...target, protocolFeatures: ['ordinary-text'],
            isSelf: target.botId.toLowerCase() === input.self?.botId.toLowerCase(),
          })),
        }) };
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        log.warn('peer directory failed', { conversationId: input.conversationId,
          toolCallId: invocation.toolCallId, error: message });
        return { resultType: 'failure', textResultForLlm: JSON.stringify({ error: message }) };
      }
    },
  }];
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { SkillProvider } from '@microsoft/copilot-sdk';
import { loadPart } from '../agent-files/index.js';
import { getLogger } from '../log.js';
import { readPeerDirectory, type PeerToolInput } from './peer-tools.js';

const log = getLogger('peer-skills');
const botIdPattern = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;

export function createPeerSkillProvider(input: PeerToolInput & {
  selfBotId: string;
}): SkillProvider {
  const readSnapshot = async () => {
    try {
      const directory = await readPeerDirectory(input, false);
      if (directory.peerBotsStatus !== 'available')
        throw new Error(directory.error ?? 'Peer directory unavailable');
      const peers = directory.targets.filter(peer => botIdPattern.test(peer.botId)
        && peer.botId.toLowerCase() !== input.selfBotId.toLowerCase()
        && peer.capabilityCard?.publishedAt);
      const entries = peers.map(peer => {
        const slug = peer.displayName.normalize('NFKD').replace(/\p{M}/gu, '')
          .toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '')
          .slice(0, 59).replace(/-+$/g, '');
        return { peer, base: `peer-${slug || 'bot'}`, needsId: !slug };
      });
      const reserved = new Set(entries.map(entry => entry.base));
      const named = [...entries].sort((a, b) => a.peer.botId.localeCompare(b.peer.botId))
        .map(entry => {
          let name = entry.base;
          // ponytail: scan small channel catalogs; index name counts if catalogs grow.
          if (entry.needsId || entries.some(other => other !== entry && other.base === entry.base)) {
            let attempt = 1;
            do {
              const suffix = `-${entry.peer.botId.slice(0, 6).toLowerCase()}${attempt === 1 ? '' : `-${attempt}`}`;
              name = entry.base.slice(0, 64 - suffix.length).replace(/-+$/g, '') + suffix;
              attempt++;
            } while (reserved.has(name));
          }
          reserved.add(name);
          return { peer: entry.peer, name };
        });
      const instructions = named.length ? loadPart('peer-skill').raw : '';
      const skills = named.map(({ peer, name }) => {
        const data = JSON.stringify({ botId: peer.botId, displayName: peer.displayName,
          capabilityCard: peer.capabilityCard }, null, 2)
          .replace(/[<>&`]/g, char => `\\u${char.charCodeAt(0).toString(16).padStart(4, '0')}`);
        return {
          name,
          description: `Delegate to ${peer.displayName}. Owner-declared capabilities: ${
            peer.capabilityCard!.capabilities.join('; ')}`.slice(0, 1024),
          content: `${instructions}\n\n\`\`\`json\n${data}\n\`\`\`\n`,
        };
      });
      log.info('snapshot prepared', { conversationId: input.conversationId,
        skillCount: skills.length });
      return skills;
    } catch (error) {
      log.warn('snapshot unavailable; continuing without Peer skills', {
        conversationId: input.conversationId, error: error instanceof Error ? error.stack : String(error),
      });
      return [];
    }
  };
  let snapshot: ReturnType<typeof readSnapshot> | undefined;
  const getSnapshot = () => snapshot ??= readSnapshot();
  return {
    listSkills: async () => (await getSnapshot()).map(({ name, description }) => ({ name, description })),
    readSkill: async name => (await getSnapshot()).find(skill => skill.name === name.toLowerCase())?.content,
  };
}

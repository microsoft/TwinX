// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PeerRelayService } from '../peer/service.js';
import { getConversationRef } from '../relay/state.js';
import type { PortalDeps } from './routes.js';

export function peerPortalBindings(peer: PeerRelayService, tenantId: string): Pick<PortalDeps,
  'readPeerMemberships' | 'readPeerDirectory' | 'writePeerScopeDisplayName'
  | 'readPeerCapabilityCard' | 'readPeerReception' | 'writePeerReception' | 'writePeerCapabilityCard'> {
  return {
    readPeerMemberships: async (botAppId, serviceKey) => {
      const memberships = await peer.listMemberships(botAppId, serviceKey);
      return memberships.map(membership => {
        const ref = getConversationRef(botAppId, membership.scopeId) as
          | { conversation?: { name?: string; conversationType?: string };
              channelData?: { tenant?: { id?: string }; team?: { id?: string }; channel?: { id?: string; name?: string } } }
          | undefined;
        const personal = ref?.conversation?.conversationType === 'personal';
        const groupChat = !personal && membership.scopeId.endsWith('@thread.v2');
        const channel = !personal && membership.scopeId.endsWith('@thread.tacv2');
        const observedName = ref?.conversation?.name || ref?.channelData?.channel?.name;
        const displayName = observedName && !/^group chat$/i.test(observedName.trim()) ? observedName : undefined;
        let teamsUrl: string | undefined;
        if (groupChat) {
          teamsUrl = `https://teams.microsoft.com/l/chat/${encodeURIComponent(membership.scopeId)}/conversations?context=${encodeURIComponent(JSON.stringify({ contextType: 'chat' }))}`;
        } else if (channel && membership.channelMetadata?.channelName) {
          const metadata = membership.channelMetadata;
          teamsUrl = `https://teams.microsoft.com/l/channel/${encodeURIComponent(metadata.channelId)}/${encodeURIComponent(membership.channelMetadata.channelName)}?groupId=${encodeURIComponent(metadata.teamId)}&tenantId=${encodeURIComponent(tenantId)}`;
        } else if (channel && ref?.channelData?.team?.id && ref.channelData.channel?.id && ref.channelData.channel.name) {
          teamsUrl = `https://teams.microsoft.com/l/channel/${encodeURIComponent(ref.channelData.channel.id)}/${encodeURIComponent(ref.channelData.channel.name)}?groupId=${encodeURIComponent(ref.channelData.team.id)}&tenantId=${encodeURIComponent(ref.channelData.tenant?.id ?? tenantId)}`;
        }
        return {
          scopeId: membership.scopeId,
          displayName: membership.displayNameOverride
            || [membership.channelMetadata?.teamName, membership.channelMetadata?.channelName].filter(Boolean).join(' / ')
            || displayName,
          ...(membership.displayNameOverride ? { displayNameOverride: membership.displayNameOverride } : {}),
          ...(displayName ? { observedDisplayName: displayName } : {}),
          kind: groupChat ? 'group-chat' as const : channel ? 'channel' as const : 'unknown' as const,
          ...(teamsUrl ? { teamsUrl } : {}),
          reportedAt: membership.reportedAt, current: membership.current,
        };
      });
    },
    readPeerDirectory: (id, scope, key, presence) => peer.listPeers(id, scope, key, presence),
    writePeerScopeDisplayName: (id, scope, name, key) => peer.setScopeDisplayName(id, scope, name, key),
    readPeerCapabilityCard: (id, key) => peer.getCapabilityCard(id, key),
    readPeerReception: (id, key) => peer.getReception(id, key),
    writePeerReception: (id, enabled, key) => peer.setReception(id, enabled, key),
    writePeerCapabilityCard: (id, input, key) => peer.setCapabilityCard(id, input, key),
  };
}

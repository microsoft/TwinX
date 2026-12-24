// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { AppConfig } from '../config.js';
import type { openRelayData } from '../registry/runtime.js';
import type { TeamsLayer } from '../relay/teams.js';
import { state } from '../relay/state.js';
import { readChannelMetadata } from '../relay/channel-metadata.js';
import { peerScopeId } from './addressing.js';
import { createFreshRosterReader, createPeerMentionPoster, createPeerNoticePoster, exactPeerRef } from './teams-scope.js';
import { PeerRelayService, type PeerRelayServiceOptions } from './service.js';

export function createRelayPeer(
  cfg: Pick<AppConfig, 'publicBaseUrl' | 'tenantId'>,
  data: Awaited<ReturnType<typeof openRelayData>>,
  getLayer: () => TeamsLayer,
  stores: Pick<PeerRelayServiceOptions, 'central' | 'inbox' | 'tasks'>,
) {
  const { backend, repo, adminSettings } = data;
  return new PeerRelayService({
    ...stores,
    freshRoster: createFreshRosterReader(getLayer, cfg.tenantId),
    assertReference: (id, scope) => { exactPeerRef(id, scope, cfg.tenantId); },
    deliveryContext: (id, conversationId) => {
      const ref = exactPeerRef(id, conversationId, cfg.tenantId);
      return { serviceUrl: ref.serviceUrl!, tenantId: cfg.tenantId, kind: 'channel', channelId: peerScopeId(conversationId) };
    },
    readChannelMetadata: (id, scope) => readChannelMetadata(getLayer(), id, cfg.tenantId, { conversationId: scope }),
    postMention: createPeerMentionPoster(getLayer, cfg.tenantId),
    postNotice: createPeerNoticePoster(getLayer, cfg.tenantId),
    homeRelayUrl: `${cfg.publicBaseUrl.replace(/\/$/, '')}/peer/a2a`,
    getBot: id => repo.getByBotAppId(id) ?? undefined,
    isDeprovisionedBot: id => repo.isDeprovisioned(id),
    readBotPolicy: id => backend.loadBotPeerPolicy(id),
    readNetworkUsers: () => backend.loadSetting('network_users'),
    getSocket: id => {
      const socket = state.bots.get(id)?.socket;
      return socket?.connected ? socket : undefined;
    },
    readMessagesEnabled: () => adminSettings.readPeerMessagesEnabled(),
    readTeamsMessageIdEnabled: () => adminSettings.readPeerTeamsMessageIdEnabled(),
    readMessageRateLimit: () => adminSettings.readPeerMessageRateLimit(),
  });
}

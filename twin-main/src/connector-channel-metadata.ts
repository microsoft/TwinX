// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { getLogger } from './log.js';
import { channelScopeId, channelMetadataSchema, type ConversationsRepo } from './repo/conversations.js';
import type { ChannelMetadataResult } from '../../protocol/relay.js';

export interface MetadataRefreshResult {
  ok: boolean;
  skipped?: 'initialized' | 'cooldown' | 'not-channel';
  error?: { code: string; message: string };
}

/** Like roster hydration: share one read per channel and retry failures on a later inbound. */
export class ChannelMetadataHydrator {
  private readonly inFlight = new Map<string, Promise<MetadataRefreshResult>>();
  private readonly retryAt = new Map<string, number>();
  private readonly log = getLogger('connector-channel-metadata');

  constructor(private readonly deps: {
    conversations: ConversationsRepo;
    read: (conversationId: string) => Promise<ChannelMetadataResult>;
    now?: () => number;
  }) {}

  refresh(conversationId: string, trigger: 'teams' | 'manual' = 'teams'): Promise<MetadataRefreshResult> {
    const scopeId = channelScopeId(conversationId) ?? conversationId;
    const conv = this.deps.conversations.get(scopeId);
    if (!conv || conv.kind !== 'channel') return Promise.resolve({ ok: true, skipped: 'not-channel' });
    const metadata = conv.channelMetadata;
    if (trigger !== 'manual' && metadata?.teamName && metadata.channelNameStatus !== 'missing') {
      return Promise.resolve({ ok: true, skipped: 'initialized' });
    }
    const running = this.inFlight.get(scopeId);
    if (running) return running;
    const now = this.deps.now ?? Date.now;
    if (trigger !== 'manual' && (this.retryAt.get(scopeId) ?? 0) > now()) {
      return Promise.resolve({ ok: false, skipped: 'cooldown' });
    }
    this.retryAt.set(scopeId, now() + 5 * 60_000);
    const pending = this.read(conversationId, scopeId).finally(() => this.inFlight.delete(scopeId));
    this.inFlight.set(scopeId, pending);
    return pending;
  }

  private async read(conversationId: string, scopeId: string): Promise<MetadataRefreshResult> {
    try {
      let result = await this.deps.read(conversationId);
      if (result.error?.code === 'CONTEXT_UNAVAILABLE' && scopeId !== conversationId) {
        result = await this.deps.read(scopeId);
      }
      if (result.error?.code === 'CONTEXT_UNAVAILABLE') {
        for (const contextId of this.deps.conversations.metadataThreadContexts(scopeId)) {
          if (contextId === conversationId) continue;
          this.log.info('retrying stored thread context', { conversationId, scopeId, contextId });
          result = await this.deps.read(contextId);
          if (result.error?.code !== 'CONTEXT_UNAVAILABLE') break;
        }
      }
      if (result.error) {
        this.log.warn('lookup unavailable', { conversationId, code: result.error.code, message: result.error.message });
        return { ok: false, error: result.error };
      }
      const metadata = channelMetadataSchema.parse({
        ...result.metadata, fetchedAt: (this.deps.now ?? Date.now)(),
      });
      this.deps.conversations.setChannelMetadata(scopeId, metadata);
      this.log.info('initialized', { conversationId, channelId: scopeId, channelNameStatus: metadata.channelNameStatus });
      return { ok: true };
    } catch (error) {
      this.log.error('initialization failed', { conversationId, err: error instanceof Error ? error.stack : String(error) });
      return { ok: false, error: { code: 'INVALID_METADATA', message: 'Channel metadata could not be updated; previous values were kept' } };
    }
  }
}

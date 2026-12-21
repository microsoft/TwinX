// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { inactiveConversationsConfigSchema, type InactiveConversationsConfig } from './config.js';
import { getLogger } from './log.js';
import type { ConversationsRepo } from './repo/conversations.js';

const log = getLogger('inactive-conversations');
const SWEEP_INTERVAL_MS = 60 * 60 * 1000;

export class InactiveConversations {
  private config: InactiveConversationsConfig;
  private timer?: NodeJS.Timeout;

  constructor(private readonly opts: {
    conversations: ConversationsRepo;
    config?: Partial<InactiveConversationsConfig>;
    busyConversationIds: () => string[];
  }) {
    const config = inactiveConversationsConfigSchema.partial()
      .parse(opts.config === undefined ? {} : opts.config);
    this.config = { enabled: config.enabled ?? true, idleDays: config.idleDays ?? 30 };
  }

  getConfig(): InactiveConversationsConfig {
    return { ...this.config };
  }

  setConfig(config: InactiveConversationsConfig): void {
    this.config = inactiveConversationsConfigSchema.parse(config);
  }

  sweep(now = Date.now()): { id: string; lastActivityAt: number }[] {
    if (!this.config.enabled) return [];
    const cutoff = now - this.config.idleDays * 86_400_000;
    const disabled = this.opts.conversations.disableInactive(cutoff, this.opts.busyConversationIds());
    for (const row of disabled) {
      log.info('conversation automatically disabled', {
        conversationId: row.id, lastActivityAt: row.lastActivityAt, idleDays: this.config.idleDays,
      });
    }
    return disabled;
  }

  start(): void {
    if (this.timer) return;
    const tick = () => {
      try {
        this.sweep();
      } catch (err) {
        log.error('inactivity sweep failed', { err: err instanceof Error ? err.stack : String(err) });
      }
    };
    tick();
    this.timer = setInterval(tick, SWEEP_INTERVAL_MS);
    this.timer.unref();
    log.info('inactivity sweep started', { ...this.config, intervalMs: SWEEP_INTERVAL_MS });
  }

  stop(): void {
    clearInterval(this.timer);
    this.timer = undefined;
  }
}

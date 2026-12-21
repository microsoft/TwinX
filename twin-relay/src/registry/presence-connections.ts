// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PresenceStateRow, RegistryBackend } from './backend.js';
import type { PresenceEvent } from './presence-history.js';
import { log } from '../shared/log.js';

export const CONNECTION_CHECKPOINT_MS = 60_000;

export interface ConnectionRegistration {
  connectionId: string;
  lastConnectedAt: number;
  machineName: string | null;
  agentVersion: string | null;
}

/** Shared row ownership; a worker always supplies its own socket ID, never a cached remote ID. */
export class PresenceConnections {
  constructor(private readonly backend: RegistryBackend) {}

  async register(botAppId: string, connection: ConnectionRegistration, isOpen: () => boolean): Promise<PresenceStateRow> {
    if (!isOpen()) throw new Error('Connection closed before registration');
    const current = await this.backend.readPresenceState(botAppId);
    if (!isOpen()) throw new Error('Connection closed during registration');
    const row: PresenceStateRow = {
      botAppId, state: current?.row.state ?? 'offline', confirmedAt: current?.row.confirmedAt ?? 0,
      ...connection, lastSeenAt: connection.lastConnectedAt,
    };
    if (!await this.backend.compareAndSetPresenceState(row, current?.revision ?? null)) {
      throw new Error('Connection registration conflicted; notifications paused until reconnect');
    }
    if (!isOpen()) throw new Error('Connection closed during registration');
    log.info('[presence] connection registered', { botAppId, connectionId: row.connectionId });
    return row;
  }

  async checkpoint(botAppId: string, connectionId: string, lastSeenAt: number, disconnectedAt?: number): Promise<void> {
    const current = await this.backend.readPresenceState(botAppId);
    if (current?.row.connectionId !== connectionId) {
      log.info('[presence] checkpoint suppressed', { botAppId, connectionId, reason: 'connection_superseded' });
      return;
    }
    const row = {
      ...current.row, lastSeenAt: Math.max(current.row.lastSeenAt ?? 0, lastSeenAt),
      ...(disconnectedAt === undefined ? {} : { disconnectedAt }),
    };
    if (!await this.backend.compareAndSetPresenceState(row, current.revision)) {
      log.info('[presence] checkpoint suppressed', { botAppId, connectionId, reason: 'revision_changed' });
    }
  }

  async confirm(event: PresenceEvent): Promise<boolean> {
    const current = await this.backend.readPresenceState(event.botAppId);
    let reason: string | undefined;
    if (current?.row.connectionId !== event.connectionId) reason = 'connection_superseded';
    else if (current?.row.eventId === event.id) return true; // Resume an interrupted history append.
    else if (current?.row.state === event.state && current.row.confirmedAt > 0) reason = 'already_confirmed';
    if (!reason) {
      const row: PresenceStateRow = {
        ...current?.row, botAppId: event.botAppId, state: event.state,
        confirmedAt: event.confirmedAt, eventId: event.id,
        ...(event.disconnectedAt === undefined ? {} : { disconnectedAt: event.disconnectedAt }),
      };
      if (await this.backend.compareAndSetPresenceState(row, current?.revision ?? null)) return true;
      reason = 'revision_changed';
    }
    log.info('[presence] transition suppressed', {
      botAppId: event.botAppId, connectionId: event.connectionId, state: event.state, reason,
    });
    return false;
  }

  async isCurrent(row: PresenceStateRow): Promise<boolean> {
    const current = await this.backend.readPresenceState(row.botAppId);
    return !!current && current.row.connectionId === row.connectionId
      && current.row.state === row.state && current.row.confirmedAt === row.confirmedAt;
  }
}

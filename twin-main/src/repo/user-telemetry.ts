// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';

export type IncrementalCredits =
  | { status: 'complete'; creditNano: number }
  | { status: 'partial'; creditNano: number }
  | { status: 'unknown' };

/** Only live usage from the fresh review request, never historical fork totals. */
export class ReviewCredits {
  private readonly calls = new Map<number, { nano?: number; conflict: boolean; aliases: Set<string> }>();
  private readonly aliases = new Map<string, number>();
  private nextCall = 0;

  observe(event: { id?: string; data: unknown }, sessionId: string): void {
    const data = (event.data ?? {}) as {
      aiCreditsStatus?: string; copilotUsage?: { totalNanoAiu?: number };
      accounting?: { sourceSessionId?: string; usageId?: string };
      requestId?: string; serviceRequestId?: string; apiCallId?: string;
    };
    if (data.accounting?.sourceSessionId && data.accounting.sourceSessionId !== sessionId) return;
    // The provider trace can span distinct billed calls; it is not a call identity.
    const identities = [
      ['event', event.id], ['call', data.accounting?.usageId], ['call', data.apiCallId],
      ['service', data.serviceRequestId], ['request', data.requestId],
    ].filter((identity): identity is [string, string] => typeof identity[1] === 'string' && !!identity[1]);
    const keys = identities.map(([kind, id]) => JSON.stringify([sessionId, kind, id]));
    const matches = new Set(keys.flatMap(key => this.aliases.has(key) ? [this.aliases.get(key)!] : []));
    const id = matches.values().next().value ?? this.nextCall++;
    const call: { nano?: number; conflict: boolean; aliases: Set<string> } =
      this.calls.get(id) ?? { conflict: false, aliases: new Set<string>() };
    this.calls.set(id, call);
    const mergeAmount = (nano: number | undefined, conflict: boolean): void => {
      if (call.conflict || conflict || (call.nano !== undefined && nano !== undefined && call.nano !== nano)) {
        call.conflict = true;
        delete call.nano;
      } else if (nano !== undefined) call.nano = nano;
    };
    for (const otherId of matches) {
      if (otherId === id) continue;
      const other = this.calls.get(otherId)!;
      mergeAmount(other.nano, other.conflict);
      for (const alias of other.aliases) { call.aliases.add(alias); this.aliases.set(alias, id); }
      this.calls.delete(otherId);
    }
    for (const key of keys) { call.aliases.add(key); this.aliases.set(key, id); }
    const nano = data.copilotUsage?.totalNanoAiu;
    if (data.aiCreditsStatus === 'complete' && typeof nano === 'number'
      && Number.isSafeInteger(nano) && nano >= 0) mergeAmount(nano, false);
  }

  snapshot(): IncrementalCredits {
    const known = [...this.calls.values()].flatMap(call => call.nano !== undefined ? [call.nano] : []);
    const nano = known.reduce((sum, value) => sum + value, 0);
    return !known.length || !Number.isSafeInteger(nano) ? { status: 'unknown' }
      : { status: known.length !== this.calls.size ? 'partial' : 'complete', creditNano: nano };
  }
}

export interface TurnCreditUsage {
  conversationId: string;
  turnId: string;
  identityId: string;
  startedAt: number;
  finishedAt: number;
  creditNano: number;
  actualSenderId?: string | null;
  invitationId?: string | null;
}

export interface CreditUsageQuery {
  from?: number;
  to?: number;
  conversationId?: string;
}

export interface CreditUsageTotals {
  usedNanoAiu: number;
  usedCredits: number;
  turnCount: number;
}

const baseColumns = `conversation_id AS conversationId, turn_id AS turnId,
  identity_id AS identityId,
  started_at AS startedAt, finished_at AS finishedAt, credit_nano AS creditNano`;
const auditColumns = `${baseColumns},
  actual_sender_id AS actualSenderId, invitation_id AS invitationId`;

type RawTurnCreditRow = Omit<TurnCreditUsage, 'actualSenderId' | 'invitationId'> & {
  actualSenderId: string | null;
  invitationId: string | null;
};

function formatTurnCreditRow(row: RawTurnCreditRow): TurnCreditUsage {
  const { actualSenderId, invitationId, ...base } = row;
  return {
    ...base,
    ...(actualSenderId ? { actualSenderId } : {}),
    ...(invitationId ? { invitationId } : {}),
  };
}

export class UserTelemetryRepo {
  constructor(private readonly db: Database) {}

  private hasAuditColumns(): boolean {
    return !!this.db.prepare(
      "SELECT 1 FROM pragma_table_info('user_telemetry') WHERE name = 'actual_sender_id'",
    ).get();
  }

  recordTurn(input: TurnCreditUsage): void {
    const optionalValid = (value: string | null | undefined): boolean =>
      value === undefined || value === null || (typeof value === 'string' && value.trim().length > 0 && value.trim().length <= 256);
    if (![input.conversationId, input.turnId, input.identityId]
      .every(value => typeof value === 'string' && value.trim().length > 0)
      || ![input.startedAt, input.finishedAt, input.creditNano]
        .every(value => Number.isSafeInteger(value) && value >= 0)
      || input.finishedAt < input.startedAt
      || !optionalValid(input.actualSenderId)
      || !optionalValid(input.invitationId)) {
      throw new Error('INVALID_TURN_TELEMETRY: Stable identities, timestamps and an exact nonnegative credit amount are required.');
    }
    const row: RawTurnCreditRow = {
      conversationId: input.conversationId,
      turnId: input.turnId,
      identityId: input.identityId.toLowerCase(),
      startedAt: input.startedAt,
      finishedAt: input.finishedAt,
      creditNano: input.creditNano,
      actualSenderId: input.actualSenderId ? input.actualSenderId.trim().toLowerCase() : null,
      invitationId: input.invitationId ? input.invitationId.trim() : null,
    };
    const audit = this.hasAuditColumns();
    if (!audit && (row.actualSenderId !== null || row.invitationId !== null)) {
      throw new Error('TURN_TELEMETRY_SCHEMA_OUTDATED: Upgrade database to v113 for sponsorship audit columns.');
    }
    const result = audit
      ? this.db.prepare(`INSERT INTO user_telemetry
          (conversation_id,turn_id,identity_id,started_at,finished_at,credit_nano,actual_sender_id,invitation_id)
          VALUES (@conversationId,@turnId,@identityId,@startedAt,@finishedAt,@creditNano,@actualSenderId,@invitationId)
          ON CONFLICT(conversation_id,turn_id) DO NOTHING`).run(row)
      : this.db.prepare(`INSERT INTO user_telemetry
          (conversation_id,turn_id,identity_id,started_at,finished_at,credit_nano)
          VALUES (@conversationId,@turnId,@identityId,@startedAt,@finishedAt,@creditNano)
          ON CONFLICT(conversation_id,turn_id) DO NOTHING`).run(row);
    if (!result.changes) {
      const previous = this.db.prepare(`SELECT ${audit ? auditColumns : baseColumns} FROM user_telemetry
        WHERE conversation_id=? AND turn_id=?`).get(row.conversationId, row.turnId) as RawTurnCreditRow;
      const compareKeys: Array<keyof RawTurnCreditRow> = audit
        ? ['conversationId', 'turnId', 'identityId', 'startedAt', 'finishedAt', 'creditNano', 'actualSenderId', 'invitationId']
        : ['conversationId', 'turnId', 'identityId', 'startedAt', 'finishedAt', 'creditNano'];
      if (compareKeys.some(key => previous[key] !== row[key])) {
        throw new Error('TURN_TELEMETRY_CONFLICT: This turn already has different recorded usage.');
      }
    }
  }

  get(identityId: string, query: CreditUsageQuery = {}): CreditUsageTotals {
    const filter = this.filter(query, identityId);
    const row = this.db.prepare(`SELECT COALESCE(SUM(credit_nano),0) AS usedNanoAiu,
      COUNT(*) AS turnCount FROM user_telemetry ${filter.sql}`).get(...filter.values) as
      { usedNanoAiu: number; turnCount: number };
    if (!Number.isSafeInteger(row.usedNanoAiu)) throw new Error('CREDIT_TOTAL_OVERFLOW: The credit total exceeds the exact integer range.');
    return { ...row, usedCredits: row.usedNanoAiu / 1_000_000_000 };
  }

  list(identityId: string, query: CreditUsageQuery = {}): TurnCreditUsage[] {
    const filter = this.filter(query, identityId);
    const cols = this.hasAuditColumns() ? auditColumns : baseColumns;
    return (this.db.prepare(`SELECT ${cols} FROM user_telemetry ${filter.sql}
      ORDER BY finished_at DESC,conversation_id,turn_id LIMIT 100`).all(...filter.values) as RawTurnCreditRow[])
      .map(formatTurnCreditRow);
  }

  private filter(query: CreditUsageQuery, identityId: string): {
    sql: string; values: Array<string | number>;
  } {
    if ([query.from, query.to].some(value => value !== undefined && (!Number.isSafeInteger(value) || value < 0))
      || (query.from !== undefined && query.to !== undefined && query.from >= query.to)
      || (query.conversationId !== undefined && !query.conversationId.trim())
      || typeof identityId !== 'string' || !identityId.trim()) {
      throw new Error('INVALID_CREDIT_QUERY: Use a valid half-open time range and stable identifiers.');
    }
    const clauses = ['identity_id=?'];
    const values: Array<string | number> = [identityId.toLowerCase()];
    if (query.from !== undefined) { clauses.push('finished_at>=?'); values.push(query.from); }
    if (query.to !== undefined) { clauses.push('finished_at<?'); values.push(query.to); }
    if (query.conversationId !== undefined) { clauses.push('conversation_id=?'); values.push(query.conversationId); }
    return { sql: `WHERE ${clauses.join(' AND ')}`, values };
  }
}

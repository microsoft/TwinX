// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';
import { AAD_OBJECT_ID_PATTERN, BOT_USER_ID_PATTERN } from './global-users.js';
import { UserTelemetryRepo } from './user-telemetry.js';

const NANO = 1_000_000_000;

export function creditLimitPeriod(now = Date.now()) {
  const date = new Date(now);
  if (!Number.isSafeInteger(now) || now < 0 || !Number.isFinite(date.getTime())) {
    throw new Error('INVALID_CREDIT_PERIOD: Use a valid nonnegative timestamp.');
  }
  const year = date.getUTCFullYear(), month = date.getUTCMonth();
  const from = Date.UTC(year, month, 1);
  const to = Date.UTC(year, month + 1, 1);
  if (!Number.isSafeInteger(to) || to <= from) throw new Error('INVALID_CREDIT_PERIOD: Month is outside the supported range.');
  return { key: `${year}-${String(month + 1).padStart(2, '0')}`, timeZone: 'UTC', from, to };
}

export function creditsToNanoAiu(value: string | null): number | null {
  if (value === null) return null;
  if (typeof value !== 'string' || value.length > 32 || !/^(0|[1-9]\d*)(\.\d{1,9})?$/.test(value)) {
    throw new Error('INVALID_CREDIT_LIMIT: Use a nonnegative decimal with at most nine fractional digits.');
  }
  const [whole, fraction = ''] = value.split('.');
  const nano = BigInt(whole!) * BigInt(NANO) + BigInt(fraction.padEnd(9, '0'));
  if (nano > BigInt(Number.MAX_SAFE_INTEGER)) throw new Error('INVALID_CREDIT_LIMIT: The amount is too large.');
  return Number(nano);
}

export class CreditLimitReachedError extends Error {
  constructor(readonly scope: 'identity' | 'external') {
    super(`CREDIT_LIMIT_REACHED: The ${scope} monthly AI-credit allowance is exhausted. Contact this Twin's owner.`);
  }
}

export class CreditLimitsRepo {
  private readonly telemetry: UserTelemetryRepo;

  constructor(private readonly db: Database) {
    this.telemetry = new UserTelemetryRepo(db);
  }

  get(identityId: string, now = Date.now()) {
    this.validateIdentity(identityId);
    const row = this.db.prepare('SELECT limit_nano AS limitNano FROM identity_credit_limits WHERE identity_id=?')
      .get(identityId.toLowerCase()) as { limitNano: number } | undefined;
    const period = creditLimitPeriod(now);
    return this.view(row?.limitNano ?? null, this.telemetry.get(identityId, period).usedNanoAiu, period);
  }

  set(identityId: string, value: string | null) {
    this.validateIdentity(identityId);
    const nano = creditsToNanoAiu(value);
    if (nano === null) {
      this.db.prepare('DELETE FROM identity_credit_limits WHERE identity_id=?').run(identityId.toLowerCase());
    } else {
      this.db.prepare(`INSERT INTO identity_credit_limits(identity_id,limit_nano) VALUES (?,?)
        ON CONFLICT(identity_id) DO UPDATE SET limit_nano=excluded.limit_nano`).run(identityId.toLowerCase(), nano);
    }
    return this.get(identityId);
  }

  getExternal(receiverId: string, now = Date.now()) {
    this.validateIdentity(receiverId);
    const row = this.db.prepare('SELECT limit_nano AS limitNano FROM external_credit_limit WHERE id=1')
      .get() as { limitNano: number | null } | undefined;
    if (!row) throw new Error('CREDIT_LIMIT_SETTINGS_MISSING: The external setting is unavailable.');
    const period = creditLimitPeriod(now);
    const used = this.db.prepare(`SELECT COALESCE(SUM(t.credit_nano),0) AS usedNano
      FROM user_telemetry t JOIN global_users g ON g.user_id=t.identity_id
      WHERE t.finished_at>=? AND t.finished_at<? AND ((g.bot_id IS NULL AND g.user_id<>?)
        OR (g.bot_id IS NOT NULL AND g.owner_user_id IS NOT NULL AND g.owner_user_id<>?))`)
      .get(period.from, period.to, receiverId.toLowerCase(), receiverId.toLowerCase()) as { usedNano: number };
    return this.view(row.limitNano, used.usedNano, period);
  }

  setExternal(receiverId: string, value: string | null) {
    this.validateIdentity(receiverId);
    const nano = creditsToNanoAiu(value);
    const result = this.db.prepare('UPDATE external_credit_limit SET limit_nano=? WHERE id=1').run(nano);
    if (result.changes !== 1) throw new Error('CREDIT_LIMIT_SETTINGS_MISSING: The external setting is unavailable.');
    return this.getExternal(receiverId);
  }

  assertAvailable(identityId: string | null, receiverId: string): void {
    const now = Date.now();
    if (!identityId) {
      if (this.db.prepare('SELECT 1 FROM identity_credit_limits LIMIT 1').get()
        || this.getExternal(receiverId, now).limitNano !== null) {
        throw new Error('CREDIT_IDENTITY_UNAVAILABLE: A stable caller identity is required for credit-limited execution.');
      }
      return;
    }
    if (identityId.toLowerCase() === receiverId.toLowerCase()) return;
    if (this.get(identityId, now).blocked) throw new CreditLimitReachedError('identity');
    const caller = this.db.prepare('SELECT bot_id AS botId,owner_user_id AS ownerId FROM global_users WHERE user_id=?')
      .get(identityId.toLowerCase()) as { botId: string | null; ownerId: string | null } | undefined;
    const external = BOT_USER_ID_PATTERN.test(identityId)
      ? caller?.ownerId && caller.ownerId.toLowerCase() !== receiverId.toLowerCase()
      : true;
    if (external && this.getExternal(receiverId, now).blocked) throw new CreditLimitReachedError('external');
  }

  private view(limitNano: number | null, usedNano: number, period: ReturnType<typeof creditLimitPeriod>) {
    if (!Number.isSafeInteger(usedNano) || usedNano < 0) throw new Error('CREDIT_TOTAL_OVERFLOW: Usage is not an exact integer.');
    return {
      period, limitNano, limitCredits: limitNano === null ? null : limitNano / NANO,
      usedNanoAiu: usedNano, usedCredits: usedNano / NANO,
      remainingCredits: limitNano === null ? null : Math.max(0, limitNano - usedNano) / NANO,
      blocked: limitNano !== null && usedNano >= limitNano,
    };
  }

  private validateIdentity(identityId: string): void {
    if (!AAD_OBJECT_ID_PATTERN.test(identityId) && !BOT_USER_ID_PATTERN.test(identityId)) {
      throw new Error('INVALID_CREDIT_IDENTITY: Use a stable human or bot identity.');
    }
  }
}

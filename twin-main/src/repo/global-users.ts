// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';
import { z } from 'zod';
import { RISK_BLOCK_THRESHOLD } from '../config.js';
import { UserTelemetryRepo } from './user-telemetry.js';
import { CreditLimitsRepo } from './credit-limits.js';

export type RiskSeverity = 'medium' | 'high';
export type UserAccessMode = 'open' | 'allowlist';
export type UserAccessState = 'allowed' | 'blocked';

export const UserRoleSchema = z.object({
  name: z.string().trim().min(1).max(64),
  instructions: z.string().trim().min(1).max(4000),
}).strict();
export type UserRole = z.infer<typeof UserRoleSchema>;

export const RISK_POINTS: Readonly<Record<RiskSeverity, number>> = {
  medium: 5,
  high: 10,
};

export interface RecordRiskResult {
  user: GlobalUserRow;
  severity: RiskSeverity;
  appliedPoints: number;
  recorded: boolean;
  upgraded: boolean;
}

export interface GlobalUserRow {
  userId: string;
  kind: 'user' | 'bot';
  botId: string | null;
  ownerUserId: string | null;
  ownerDisplayName: string | null;
  roleName: string | null;
  roleInstructions: string | null;
  riskSubjectId: string;
  allowedAt: number | null;
  blockListState: UserAccessState;
  allowListState: UserAccessState;
  accessState: UserAccessState;
  accessRequestedAt: number | null;
  displayName: string | null;
  riskCount: number;
  blockedAt: number | null;
  blockReason: string | null;
  createdAt: number;
  updatedAt: number;
  lastSeenAt: number;
  /** Latest observed Teams member resource identifier. Conversation/tenant
   *  scoped metadata only — never an authentication or authorization key. */
  latestTeamsMri: string | null;
  latestTeamsMriAt: number | null;
}

const SELECT_COLS = `g.user_id as userId, g.display_name as displayName,
  CASE WHEN g.bot_id IS NULL THEN 'user' ELSE 'bot' END as kind,
  g.bot_id as botId, g.owner_user_id as ownerUserId, p.display_name as ownerDisplayName,
  g.role_name as roleName, g.role_instructions as roleInstructions,
  g.allowed_at as allowedAt, g.access_requested_at as accessRequestedAt,
  COALESCE(g.owner_user_id, g.user_id) as riskSubjectId,
  COALESCE(p.risk_count, g.risk_count) as riskCount,
  g.blocked_at as blockedAt, g.block_reason as blockReason,
  CASE WHEN g.blocked_at IS NULL THEN 'allowed' ELSE 'blocked' END as blockListState,
  CASE WHEN g.allowed_at IS NULL THEN 'blocked' ELSE 'allowed' END as allowListState,
  CASE WHEN (SELECT mode FROM user_access_settings WHERE id = 1) = 'allowlist'
    THEN CASE WHEN g.allowed_at IS NULL THEN 'blocked' ELSE 'allowed' END
    ELSE CASE WHEN g.blocked_at IS NULL THEN 'allowed' ELSE 'blocked' END END as accessState,
  g.created_at as createdAt, max(g.updated_at, COALESCE(p.updated_at, 0)) as updatedAt,
  g.last_seen_at as lastSeenAt,
  g.latest_teams_mri as latestTeamsMri, g.latest_teams_mri_at as latestTeamsMriAt`;
const FROM_USERS = 'global_users g LEFT JOIN global_users p ON p.user_id = g.owner_user_id';

export class GlobalUsersRepo {
  readonly telemetry: UserTelemetryRepo;
  readonly creditLimits: CreditLimitsRepo;

  constructor(
    private readonly db: Database,
    private readonly riskThreshold: () => number = () => RISK_BLOCK_THRESHOLD,
  ) {
    this.telemetry = new UserTelemetryRepo(db);
    this.creditLimits = new CreditLimitsRepo(db);
  }

  getAccessMode(): UserAccessMode {
    const row = this.db.prepare('SELECT mode FROM user_access_settings WHERE id = 1')
      .get() as { mode: UserAccessMode } | undefined;
    if (!row) throw new Error('User access settings are missing');
    return row.mode;
  }

  setAccessMode(mode: UserAccessMode): void {
    if (mode !== 'open' && mode !== 'allowlist') throw new Error('Invalid user access mode');
    const result = this.db.prepare('UPDATE user_access_settings SET mode = ? WHERE id = 1').run(mode);
    if (result.changes !== 1) throw new Error('User access settings are missing');
  }

  getRole(userId: string): UserRole | null {
    const user = this.getByStableId(userId);
    if (!user || user.roleName === null && user.roleInstructions === null) return null;
    return UserRoleSchema.parse({ name: user.roleName, instructions: user.roleInstructions });
  }

  setRole(userId: string, value: UserRole | null, at = Date.now()): GlobalUserRow {
    const id = requireUserId(userId);
    if (!AAD_OBJECT_ID_PATTERN.test(id) && !BOT_USER_ID_PATTERN.test(id)) {
      throw new Error('Role assignment requires a stable AAD or bot identity');
    }
    const role = value === null ? null : UserRoleSchema.parse(value);
    const result = this.db.prepare(`
      UPDATE global_users SET role_name = ?, role_instructions = ?, updated_at = ? WHERE user_id = ?
    `).run(role?.name ?? null, role?.instructions ?? null, at, id);
    if (result.changes !== 1) throw new Error(`Identity not found: ${id}`);
    return this.getRequired(id);
  }

  requestAccess(userId: string, at = Date.now()): GlobalUserRow {
    const result = this.db.prepare(`
      UPDATE global_users SET access_requested_at = COALESCE(access_requested_at, ?), updated_at = ?
       WHERE user_id = ?
    `).run(at, at, requireUserId(userId));
    if (result.changes !== 1) throw new Error(`Identity not found: ${userId}`);
    return this.getRequired(userId);
  }

  setAllowed(input: {
    userId: string; allowed: boolean; displayName?: string; at?: number; applyOwnedBots?: boolean;
  }): GlobalUserRow {
    const at = input.at ?? Date.now();
    const id = requireUserId(input.userId);
    if (!AAD_OBJECT_ID_PATTERN.test(id) && !BOT_USER_ID_PATTERN.test(id)) {
      throw new Error('userId must be an AAD object ID or bot:<bot app ID>');
    }
    return this.db.transaction(() => {
      this.recordSeen(id, input.displayName, at);
      this.db.prepare(`UPDATE global_users SET allowed_at = ?, updated_at = ?
        WHERE user_id = ? OR (? = 1 AND owner_user_id = ?)`)
        .run(input.allowed ? at : null, at, id, input.applyOwnedBots ? 1 : 0, id);
      return this.getRequired(id);
    })();
  }

  recordSeen(
    userId: string,
    displayName?: string,
    at = Date.now(),
    latestTeamsMri?: string,
  ): GlobalUserRow {
    const id = requireUserId(userId);
    const teamsMri = normalizeTeamsMri(latestTeamsMri);
    this.db.prepare(`
      INSERT INTO global_users
        (user_id, display_name, risk_count, created_at, updated_at, last_seen_at,
         latest_teams_mri, latest_teams_mri_at, bot_id)
      VALUES (?, ?, 0, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(user_id) DO UPDATE SET
        display_name = COALESCE(excluded.display_name, global_users.display_name),
        updated_at = excluded.updated_at,
        last_seen_at = excluded.last_seen_at,
        latest_teams_mri = CASE
          WHEN excluded.latest_teams_mri IS NOT NULL
            AND (
              global_users.latest_teams_mri_at IS NULL
              OR excluded.latest_teams_mri_at >= global_users.latest_teams_mri_at
            )
            THEN excluded.latest_teams_mri
          ELSE global_users.latest_teams_mri
        END,
        latest_teams_mri_at = CASE
          WHEN excluded.latest_teams_mri IS NOT NULL
            AND (
              global_users.latest_teams_mri_at IS NULL
              OR excluded.latest_teams_mri_at >= global_users.latest_teams_mri_at
            )
            THEN excluded.latest_teams_mri_at
          ELSE global_users.latest_teams_mri_at
        END
    `).run(id, cleanOptional(displayName), at, at, at, teamsMri, teamsMri ? at : null,
      BOT_USER_ID_PATTERN.test(id) ? id.slice(4) : null);
    return this.getRequired(id);
  }

  recordBotSeen(botId: string, displayName?: string, ownerOid?: string, at = Date.now()): GlobalUserRow {
    const id = botUserId(botId);
    if (ownerOid !== undefined && !AAD_OBJECT_ID_PATTERN.test(ownerOid)) {
      throw new Error('bot owner must be a stable AAD object ID');
    }
    return this.db.transaction(() => {
      const bot = this.recordSeen(id, displayName, at, `28:${id.slice(4)}`);
      if (!ownerOid) return bot; // Older senders must not erase a previously verified association.
      const ownerId = ownerOid.toLowerCase();
      this.recordSeen(ownerId, undefined, at);
      if (bot.ownerUserId === ownerId) return bot;
      if (!bot.ownerUserId) {
        const overlap = this.db.prepare(`
          SELECT COALESCE(sum(min(b.points, p.points)), 0) AS points
            FROM global_user_risk_turns b JOIN global_user_risk_turns p
              ON p.turn_id = b.turn_id AND p.user_id = ?
           WHERE b.user_id = ?
        `).get(ownerId, id) as { points: number };
        const points = Math.max(0, bot.riskCount - overlap.points);
        this.db.prepare(`UPDATE global_users SET
          risk_count = max(risk_count, min(?, risk_count + ?)), updated_at = ? WHERE user_id = ?`)
          .run(this.riskThreshold(), points, at, ownerId);
        this.db.prepare(`
          INSERT INTO global_user_risk_turns (user_id, turn_id, severity, points, reason, recorded_at)
          SELECT ?, turn_id, severity, points, reason, recorded_at
            FROM global_user_risk_turns WHERE user_id = ?
          ON CONFLICT(user_id, turn_id) DO UPDATE SET
            severity = CASE WHEN excluded.points > points THEN excluded.severity ELSE severity END,
            reason = CASE WHEN excluded.points > points THEN excluded.reason ELSE reason END,
            points = max(points, excluded.points)
        `).run(ownerId, id);
        this.db.prepare('DELETE FROM global_user_risk_turns WHERE user_id = ?').run(id);
      }
      this.db.prepare(`
        UPDATE global_users SET owner_user_id = ?, risk_count = 0, updated_at = ? WHERE user_id = ?
      `).run(ownerId, at, id);
      if (this.getRequired(ownerId).riskCount >= this.riskThreshold()) {
        this.blockRiskFamily(ownerId, 'Risk from linked bot', at);
      }
      return this.getRequired(id);
    })();
  }

  get(userId: string): GlobalUserRow | null {
    const id = requireUserId(userId);
    const row = this.db.prepare(`SELECT ${SELECT_COLS} FROM ${FROM_USERS} WHERE g.user_id = ?`)
      .get(id) as GlobalUserRow | undefined;
    return row ?? null;
  }

  getByStableId(userId: string): GlobalUserRow | null {
    const id = requireUserId(userId);
    const row = this.db.prepare(`
      SELECT ${SELECT_COLS}
        FROM ${FROM_USERS}
       WHERE lower(g.user_id) = lower(?)
       LIMIT 1
    `).get(id) as GlobalUserRow | undefined;
    return row ?? null;
  }

  list(): GlobalUserRow[] {
    return this.db.prepare(`
      SELECT ${SELECT_COLS}
        FROM ${FROM_USERS}
       ORDER BY blockedAt IS NULL, blockedAt DESC, lastSeenAt DESC
    `).all() as GlobalUserRow[];
  }

  /** Resolve people against observed Teams rosters, never the bot's default tenant or a name. */
  listHumanIdentities(): { aadId: string; tenantId: string | null; displayName: string | null }[] {
    const rows = this.db.prepare(`
      SELECT DISTINCT lower(g.user_id) AS aadId, lower(c.tenant_id) AS tenantId,
        g.display_name AS displayName
      FROM global_users g
      LEFT JOIN conversation_members m ON lower(m.aad_oid) = lower(g.user_id)
        AND (m.mri LIKE '29:%' OR m.mri LIKE '8:orgid:%')
      LEFT JOIN conversations c ON c.id = m.conversation_id AND c.id NOT LIKE 'test.%'
      WHERE g.bot_id IS NULL
      ORDER BY g.display_name COLLATE NOCASE, aadId, tenantId
    `).all() as { aadId: string; tenantId: string | null; displayName: string | null }[];
    const identities = rows.filter(row => AAD_OBJECT_ID_PATTERN.test(row.aadId)
      && row.tenantId !== null && AAD_OBJECT_ID_PATTERN.test(row.tenantId));
    const resolved = new Set(identities.map(row => row.aadId));
    const missing = new Map(rows.filter(row => AAD_OBJECT_ID_PATTERN.test(row.aadId) && !resolved.has(row.aadId))
      .map(row => [row.aadId, { ...row, tenantId: null }]));
    return [...identities, ...missing.values()];
  }

  /** Known bots observed by this Twin, with verified owner display metadata when available. */
  listBotIdentities(): {
    botId: string;
    displayName: string | null;
    ownerUserId: string | null;
    ownerDisplayName: string | null;
  }[] {
    const rows = this.db.prepare(`
      SELECT lower(g.bot_id) AS botId, g.display_name AS displayName,
        lower(g.owner_user_id) AS ownerUserId, p.display_name AS ownerDisplayName
      FROM global_users g
      LEFT JOIN global_users p ON p.user_id = g.owner_user_id
      WHERE g.bot_id IS NOT NULL
      ORDER BY COALESCE(g.display_name, g.bot_id) COLLATE NOCASE, botId
    `).all() as {
      botId: string;
      displayName: string | null;
      ownerUserId: string | null;
      ownerDisplayName: string | null;
    }[];
    return rows.filter(row => AAD_OBJECT_ID_PATTERN.test(row.botId));
  }

  /** Atomically records one turn at its highest severity. A repeated call for
   *  the same user+turn is a no-op unless it upgrades Medium to High, in which
   *  case only the point delta is applied. */
  recordRisk(input: {
    userId: string;
    displayName?: string;
    turnId: string;
    severity: RiskSeverity;
    reason: string;
    at?: number;
  }): RecordRiskResult {
    const identityId = requireUserId(input.userId);
    const turnId = input.turnId.trim();
    if (!turnId) throw new Error('risk turnId must not be empty');
    const requestedPoints = RISK_POINTS[input.severity];
    if (requestedPoints === undefined) throw new Error('risk severity must be medium or high');
    const reason = input.reason.trim();
    if (!reason) throw new Error('risk reason must not be empty');
    const at = input.at ?? Date.now();
    const transaction = this.db.transaction((): RecordRiskResult => {
      const userId = this.get(identityId)?.riskSubjectId ?? identityId;
      this.recordSeen(userId, userId === identityId ? input.displayName : undefined, at);
      const existing = this.db.prepare(`
        SELECT severity, points
          FROM global_user_risk_turns
         WHERE user_id = ? AND turn_id = ?
      `).get(userId, turnId) as { severity: RiskSeverity; points: number } | undefined;
      if (existing && existing.points >= requestedPoints) {
        return {
          user: this.getRequired(userId),
          severity: existing.severity,
          appliedPoints: 0,
          recorded: false,
          upgraded: false,
        };
      }

      const appliedPoints = requestedPoints - (existing?.points ?? 0);
      this.db.prepare(`
        INSERT INTO global_user_risk_turns
          (user_id, turn_id, severity, points, reason, recorded_at)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(user_id, turn_id) DO UPDATE SET
          severity = excluded.severity,
          points = excluded.points,
          reason = excluded.reason,
          recorded_at = excluded.recorded_at
      `).run(userId, turnId, input.severity, requestedPoints, reason, at);
      this.db.prepare(`UPDATE global_users
        SET risk_count = max(risk_count, min(?, risk_count + ?)), updated_at = ?,
          last_seen_at = max(last_seen_at, ?) WHERE user_id = ?`)
        .run(this.riskThreshold(), appliedPoints, at, at, userId);
      if (this.getRequired(userId).riskCount >= this.riskThreshold()) {
        this.blockRiskFamily(userId, `${input.severity}: ${reason}`, at);
      }
      return {
        user: this.getRequired(userId),
        severity: input.severity,
        appliedPoints,
        recorded: true,
        upgraded: !!existing,
      };
    });
    return transaction();
  }

  setBlocked(input: {
    userId: string;
    blocked: boolean;
    displayName?: string;
    reason?: string;
    at?: number;
    applyOwnedBots?: boolean;
  }): GlobalUserRow {
    const at = input.at ?? Date.now();
    const userId = requireUserId(input.userId);
    return this.db.transaction(() => {
      this.recordSeen(userId, input.displayName, at);
      this.db.prepare(`
        UPDATE global_users
           SET blocked_at = ?, block_reason = ?, updated_at = ?
         WHERE user_id = ? OR (? = 1 AND owner_user_id = ?)
      `).run(input.blocked ? at : null,
        input.blocked ? input.reason?.trim() || 'Manually blocked by owner' : null,
        at, userId, input.applyOwnedBots ? 1 : 0, userId);
      return this.getRequired(userId);
    })();
  }

  private blockRiskFamily(userId: string, reason: string, at: number): void {
    this.db.prepare(`UPDATE global_users SET blocked_at = COALESCE(blocked_at, ?),
      block_reason = COALESCE(block_reason, ?), allowed_at = NULL, updated_at = ?
      WHERE user_id = ? OR owner_user_id = ?`).run(at, reason, at, userId, userId);
  }

  resetRisk(userId: string, at = Date.now()): GlobalUserRow {
    const id = this.getRequired(userId).riskSubjectId;
    const result = this.db.prepare(`
      UPDATE global_users SET risk_count = 0, updated_at = ? WHERE user_id = ?
    `).run(at, id);
    if (result.changes !== 1) throw new Error(`global user not found: ${id}`);
    return this.getRequired(userId);
  }

  private getRequired(userId: string): GlobalUserRow {
    const row = this.get(userId);
    if (!row) throw new Error(`global user not found after write: ${userId}`);
    return row;
  }
}

function requireUserId(userId: string): string {
  const id = userId.trim();
  if (!id) throw new Error('userId must not be empty');
  return AAD_OBJECT_ID_PATTERN.test(id) || BOT_USER_ID_PATTERN.test(id) ? id.toLowerCase() : id;
}

function cleanOptional(value: string | undefined): string | null {
  const cleaned = value?.trim();
  return cleaned ? cleaned : null;
}

export const AAD_OBJECT_ID_PATTERN =
  /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export const BOT_USER_ID_PATTERN = new RegExp(`^bot:${AAD_OBJECT_ID_PATTERN.source.slice(1)}`, 'i');

export function botUserId(botId: string): string {
  if (!AAD_OBJECT_ID_PATTERN.test(botId)) throw new Error('botId must be a GUID');
  return `bot:${botId.toLowerCase()}`;
}

export const TEAMS_MRI_PATTERN = /^(?:28:|29:|8:orgid:)\S+$/i;

export function normalizeTeamsMri(value: string | undefined): string | null {
  const mri = value?.trim();
  return mri && mri.length <= 512 && TEAMS_MRI_PATTERN.test(mri) ? mri : null;
}

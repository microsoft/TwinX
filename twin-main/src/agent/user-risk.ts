// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { defineTool, type Tool, type ToolResultObject } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import type { RiskProtectionConfig } from '../config.js';
import {
  AAD_OBJECT_ID_PATTERN,
  type GlobalUsersRepo,
  type RiskSeverity,
} from '../repo/global-users.js';
import { getLogger } from '../log.js';
import { hostBookkeepingTool } from './external-tool-gate.js';

export const BLOCK_FORBID_MESSAGE =
  'You are forbidden from using Twin. Please contact the owner.';
export const ACCESS_PENDING_MESSAGE =
  'You do not have access to this Twin. Your identity has been saved. Please contact the owner for access.';
export const ACCESS_UNRESOLVED_MESSAGE =
  'This Twin only accepts approved users, but your identity could not be verified. Please contact the owner for access.';

export interface TurnActor {
  aadId?: string;
  botId?: string;
  botOwnerOid?: string;
  source?: string;
  name?: string;
  turnId?: string;
}

export interface UserRiskAccessInput {
  config: RiskProtectionConfig;
  users: GlobalUsersRepo;
  ownerAadId: string;
  actor: TurnActor;
  source: string;
  addressed: boolean;
}

export type UserRiskAccessDecision =
  | { blocked: false }
  | { blocked: true; reply: string; notify?: boolean; reason?: 'allowlist' };

/** Policy boundary used by every normal orchestrator entry point. */
export function evaluateUserRiskAccess(input: UserRiskAccessInput): UserRiskAccessDecision {
  if (!['teams', 'web-ui', 'bot'].includes(input.source)) return { blocked: false };
  const bot = input.source === 'bot' && input.actor.botId
    ? input.users.recordBotSeen(input.actor.botId, input.actor.name, input.actor.botOwnerOid)
    : undefined;
  const userId = bot?.riskSubjectId ?? input.actor.aadId?.trim();
  const humanId = input.source !== 'bot' && userId && AAD_OBJECT_ID_PATTERN.test(userId) ? userId : undefined;
  const row = bot ?? (humanId ? input.users.recordSeen(humanId, input.actor.name) : undefined);
  const accessMode = input.users.getAccessMode();
  const isHumanOwner = humanId?.toLowerCase() === input.ownerAadId.toLowerCase();
  if (isHumanOwner) return { blocked: false };
  if (accessMode === 'open' && input.addressed && row?.accessState === 'blocked') {
    return { blocked: true, reply: BLOCK_FORBID_MESSAGE, ...(input.addressed ? {} : { notify: false }) };
  }
  if (accessMode === 'allowlist' && row?.allowedAt == null) {
    if (row && input.addressed) input.users.requestAccess(row.userId);
    return {
      blocked: true, reason: 'allowlist', notify: input.addressed,
      reply: row ? ACCESS_PENDING_MESSAGE : ACCESS_UNRESOLVED_MESSAGE,
    };
  }
  return { blocked: false };
}

export interface BuildUserRiskToolDeps {
  config: RiskProtectionConfig;
  users: GlobalUsersRepo;
  ownerAadId: string;
  getCurrentActor: () => TurnActor | undefined;
}

export function buildUserRiskTool(deps: BuildUserRiskToolDeps): Tool<any>[] {
  const log = getLogger('user-risk-tool');
  const tool = defineTool('report_user_risk', {
    description:
      'Record one risky request by the current person or verified bot at the highest applicable severity. Never call for the human owner.',
    parameters: z.object({
      severity: z.enum(['medium', 'high']).describe('highest applicable severity for this request'),
      reason: z.string().min(1).max(500).describe('brief factual description of the request risk'),
    }),
    skipPermission: true,
    handler: async ({ severity, reason }: { severity: RiskSeverity; reason: string }) => {
      if (!deps.config.enabled) {
        return failure('DISABLED', 'User risk protection is disabled.');
      }
      const actor = deps.getCurrentActor();
      const isBot = actor?.source === 'bot' && !!actor.botId;
      let userId = actor?.aadId?.trim();
      if (!isBot && (!userId || !AAD_OBJECT_ID_PATTERN.test(userId))) {
        return failure('NO_STABLE_USER_ID', 'The current turn has no stable user or verified bot id; no risk was recorded.');
      }
      const turnId = actor?.turnId?.trim();
      if (!turnId) {
        return failure('NO_TURN_ID', 'The current turn has no durable turn id; no risk was recorded.');
      }
      try {
        const bot = isBot && actor?.botId
          ? deps.users.recordBotSeen(actor.botId, actor.name, actor.botOwnerOid)
          : undefined;
        userId = bot?.riskSubjectId ?? userId;
        if (!userId) return failure('NO_STABLE_USER_ID', 'The current request has no scoring identity.');
        if (!isBot && userId.toLowerCase() === deps.ownerAadId.toLowerCase()) {
          return success({ recorded: false, ownerExempt: true, warningRequired: false });
        }
        const result = deps.users.recordRisk({
          userId,
          displayName: bot?.ownerUserId ? undefined : actor?.name,
          turnId,
          severity,
          reason,
        });
        log.info('risk recorded', {
          userId,
          botId: bot?.botId,
          turnId,
          severity: result.severity,
          appliedPoints: result.appliedPoints,
          riskScore: result.user.riskCount,
          blocked: result.user.accessState === 'blocked',
        });
        return success({
          recorded: result.recorded,
          upgraded: result.upgraded,
          severity: result.severity,
          warningRequired: true,
        });
      } catch (err) {
        log.error('risk record failed', {
          userId,
          err: (err as Error).stack ?? String(err),
        });
        return failure('RISK_WRITE_FAILED', (err as Error).message);
      }
    },
  });
  return [hostBookkeepingTool(tool)];
}

function success(payload: unknown): ToolResultObject {
  return {
    textResultForLlm: JSON.stringify(payload),
    resultType: 'success',
  };
}

function failure(code: string, message: string): ToolResultObject {
  return {
    textResultForLlm: JSON.stringify({ error: { code, message } }),
    resultType: 'failure',
    error: `${code}: ${message}`,
  };
}

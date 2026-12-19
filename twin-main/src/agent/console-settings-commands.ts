import { randomUUID } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { z } from 'zod';
import {
  ConsoleSettingSchema, ConsoleSettingsError, type ConsoleSettings, type SettingsChatOrigin,
} from '../console-settings.js';
import { getLogger } from '../log.js';
import { CommandRequestError, type CommandReply } from '../teams-commands.js';
import { buildSettingGetQuickActions, buildSettingListQuickActions } from './command-cards.js';

const log = getLogger('console-settings-command');
const ttlMs = 5 * 60_000;
const recentOutcomeTtlMs = 24 * 60 * 60_000;
const maxRecentOutcomes = 256;
const usage = '/setting list | get <key> [--scope ID] | set <key> <value> [--scope ID] | confirm <id> <key> <value> [--scope ID]';

interface Origin extends SettingsChatOrigin {
  ownerOid: string;
  sessionId: () => string | undefined;
}

type Preview = ReturnType<ConsoleSettings['chatChange']>;
type Proposal = Preview & { ownerOid: string; conversationId: string; sessionId: string; expiresAt: number };
type ProposalOutcome = { ownerOid: string; conversationId: string; reason: 'used' | 'expired'; recordedAt: number };

const PROPOSAL_UNAVAILABLE_MESSAGE =
  'No active settings proposal was found for this ID (it may have been cleared by a Twin restart). Ask Twin to propose it again.';

function invalid(): never {
  throw new ConsoleSettingsError('INVALID_SETTING_COMMAND', `Use ${usage}. Run /setting list for supported values.`);
}

function formatTarget(setting: string, scope: Preview['scope']) {
  return `${setting} (${scope.kind}${scope.kind === 'bot' ? '-wide' : `: ${scope.id}`})`;
}

export class ConsoleSettingsCommands {
  private readonly proposals = new Map<string, Proposal>();
  private readonly recentOutcomes = new Map<string, ProposalOutcome>();

  constructor(private readonly settings: ConsoleSettings) {}

  private recordOutcome(
    id: string,
    proposal: Pick<Proposal, 'ownerOid' | 'conversationId'>,
    reason: ProposalOutcome['reason'],
    now = Date.now(),
  ) {
    for (const [key, entry] of this.recentOutcomes) {
      if (now - entry.recordedAt >= recentOutcomeTtlMs) this.recentOutcomes.delete(key);
    }
    this.recentOutcomes.delete(id);
    this.recentOutcomes.set(id, {
      ownerOid: proposal.ownerOid,
      conversationId: proposal.conversationId,
      reason,
      recordedAt: now,
    });
    while (this.recentOutcomes.size > maxRecentOutcomes) {
      const oldest = this.recentOutcomes.keys().next().value;
      if (oldest === undefined) break;
      this.recentOutcomes.delete(oldest);
    }
  }

  adoptConversation(fromConversationId: string, toConversationId: string) {
    if (!fromConversationId || !toConversationId || fromConversationId === toConversationId) return;
    for (const [id, proposal] of this.proposals) {
      if (proposal.conversationId === fromConversationId) {
        this.proposals.set(id, { ...proposal, conversationId: toConversationId });
      }
    }
    for (const [id, outcome] of this.recentOutcomes) {
      if (outcome.conversationId === fromConversationId) {
        this.recentOutcomes.set(id, { ...outcome, conversationId: toConversationId });
      }
    }
  }

  propose(origin: Origin, fields: Parameters<ConsoleSettings['chatChange']>[0]) {
    const sessionId = origin.sessionId();
    if (!sessionId) throw new ConsoleSettingsError('STALE_SESSION', 'Use the current Teams conversation.');
    const preview = this.settings.chatChange(fields, origin);
    const { setting, conversationId, ...patch } = { conversationId: undefined, ...preview.change };
    const entries = Object.entries(patch);
    const value = preview.change.setting === 'builtin-mcp' ? JSON.stringify(preview.change.servers)
      : entries.length === 1 && ['enabled', 'mode'].includes(entries[0][0]) ? String(entries[0][1]) : JSON.stringify(patch);
    const scope = conversationId === undefined ? '' : ` --scope ${conversationId}`;
    if (conversationId && /[\s`]/.test(conversationId))
      throw new ConsoleSettingsError('UNSUPPORTED_SCOPE', 'Use the Console for this settings scope.');
    const id = randomUUID(), now = Date.now(), expiresAt = now + ttlMs;
    for (const [key, proposal] of this.proposals) {
      if (proposal.expiresAt <= now) {
        this.recordOutcome(key, proposal, 'expired', now);
        this.proposals.delete(key);
      }
    }
    if (this.proposals.size >= 64)
      throw new ConsoleSettingsError('TOO_MANY_PROPOSALS', 'There are too many pending settings changes. Wait for one to expire.');
    this.proposals.set(id, { ...preview, ownerOid: origin.ownerOid.toLowerCase(), conversationId: origin.conversationId,
      sessionId, expiresAt });
    return {
      status: 'confirmation-required', persisted: false, setting, scope: preview.scope, change: patch,
      activation: preview.activation, expiresAt: new Date(expiresAt).toISOString(),
      confirmCommand: `/setting confirm ${id} ${setting} ${value}${scope}`,
    };
  }

  async run(input: string, origin: Origin, authorize: () => void): Promise<CommandReply> {
    try {
      authorize();
      const { action, proposalId, setting, value, conversationId } = parse(input);
      if (action === 'list') return {
        ok: true,
        markdown: true,
        text: this.settings.catalog()
          .map(row => `- \`${row.setting}\`: \`${row.valueSyntax}\`${row.scope === 'bot' ? '' : row.scope === 'channel' ? ' (channel scope or `--scope ID` in 1:1)' : ' (local scope or `--scope ID` in 1:1)'}`).join('\n'),
        quickActions: buildSettingListQuickActions(),
      };
      if (!setting) return invalid();
      if (action === 'get') {
        const state = await this.settings.read(this.settings.chatQuery({ setting, conversationId }, origin));
        authorize();
        const syntax = this.settings.catalog().find(row => row.setting === setting)?.valueSyntax ?? '';
        const quickActions = buildSettingGetQuickActions(setting, syntax, state, conversationId);
        return {
          ok: true,
          preformatted: true,
          text: JSON.stringify(state, null, 2),
          ...(quickActions.length ? { quickActions } : {}),
        };
      }

      const request = this.settings.chatChange({ ...value, setting, ...(conversationId ? { conversationId } : {}) }, origin);
      const guardScope = () => {
        authorize();
        const current = this.settings.chatChange(request.change, origin);
        if (!isDeepStrictEqual(current.scope, request.scope))
          throw new ConsoleSettingsError('SCOPE_CHANGED', 'The settings scope changed. Check the target and try again.');
      };
      let beforeWrite = guardScope;
      if (action === 'confirm') {
        const proposal = this.proposals.get(proposalId!);
        const ownerOid = origin.ownerOid.toLowerCase();
        const checkBinding = (recheck: boolean) => {
          const now = Date.now();
          if (!proposal) {
            const outcome = this.recentOutcomes.get(proposalId!);
            if (outcome && now - outcome.recordedAt >= recentOutcomeTtlMs) {
              this.recentOutcomes.delete(proposalId!);
            } else if (outcome && outcome.ownerOid === ownerOid) {
              if (outcome.conversationId !== origin.conversationId) {
                throw new ConsoleSettingsError(
                  'PROPOSAL_THREAD_MISMATCH',
                  'This settings proposal belongs to a different conversation or thread. Confirm it there, or ask Twin to propose it again here.',
                );
              }
              if (outcome.reason === 'used') {
                throw new ConsoleSettingsError(
                  'PROPOSAL_ALREADY_USED',
                  'This settings proposal has already been used. Ask Twin to propose a new change if needed.',
                );
              }
              throw new ConsoleSettingsError(
                'PROPOSAL_EXPIRED',
                'This settings proposal expired after 5 minutes. Ask Twin to propose it again.',
              );
            }
            throw new ConsoleSettingsError('PROPOSAL_UNAVAILABLE', PROPOSAL_UNAVAILABLE_MESSAGE);
          }
          if (proposal.ownerOid !== ownerOid) {
            throw new ConsoleSettingsError('PROPOSAL_UNAVAILABLE', PROPOSAL_UNAVAILABLE_MESSAGE);
          }
          if (proposal.conversationId !== origin.conversationId) {
            throw new ConsoleSettingsError(
              'PROPOSAL_THREAD_MISMATCH',
              'This settings proposal belongs to a different conversation or thread. Confirm it there, or ask Twin to propose it again here.',
            );
          }
          if (now >= proposal.expiresAt) {
            if (!recheck) {
              this.recordOutcome(proposalId!, proposal, 'expired', now);
              this.proposals.delete(proposalId!);
            }
            throw new ConsoleSettingsError(
              'PROPOSAL_EXPIRED',
              'This settings proposal expired after 5 minutes. Ask Twin to propose it again.',
            );
          }
          if (proposal.sessionId !== origin.sessionId()) {
            throw new ConsoleSettingsError(
              'PROPOSAL_SESSION_CHANGED',
              "This thread's Copilot session changed after the proposal was created. Ask Twin to propose it again.",
            );
          }
          if (!isDeepStrictEqual(proposal.change, request.change) || !isDeepStrictEqual(proposal.scope, request.scope)
            || (proposal.scope.kind !== 'bot' && conversationId !== proposal.scope.id))
            throw new ConsoleSettingsError('PROPOSAL_MISMATCH', 'The setting, value or scope does not match the proposal. Nothing changed.');
        };
        checkBinding(false);
        // Consume before awaiting the write queue; duplicate activities use the native command receipt.
        this.proposals.delete(proposalId!);
        this.recordOutcome(proposalId!, proposal!, 'used');
        beforeWrite = () => { guardScope(); checkBinding(true); };
      }
      const result = await this.settings.update(request.change, beforeWrite);
      log.info('settings command saved', { action, setting: result.setting, scope: result.scope.kind, changed: result.changed });
      const syntax = this.settings.catalog().find(row => row.setting === result.setting)?.valueSyntax ?? '';
      const quickActions = buildSettingGetQuickActions(result.setting, syntax, result.stored, conversationId);
      return {
        ok: true,
        text: `Saved ${formatTarget(result.setting, result.scope)}: ${JSON.stringify(result.stored)}. ${result.activation.detail}`,
        ...(quickActions.length ? { quickActions } : {}),
      };
    } catch (error) {
      const known = error instanceof ConsoleSettingsError || error instanceof CommandRequestError;
      log.warn('settings command failed', { reason: error instanceof ConsoleSettingsError
        ? error.code : error instanceof CommandRequestError ? error.status : error instanceof z.ZodError ? 'invalid-input' : 'save-failed' });
      return { ok: false, text: known ? error.message : error instanceof z.ZodError
        ? 'Unsupported setting, value or scope. Use /setting list to see valid settings and values.'
        : 'Could not verify the settings operation. Read the setting before retrying.' };
    }
  }
}

function parse(input: string) {
  if (input === 'list') return { action: 'list' as const };
  const [action, ...args] = input.split(/\s+/);
  if (action !== 'get' && action !== 'set' && action !== 'confirm') return invalid();
  const proposalId = action === 'confirm' ? z.uuid().parse(args.shift()) : undefined;
  const setting = ConsoleSettingSchema.parse(args.shift());
  const rest = input.replace(action === 'confirm' ? /^\S+\s+\S+\s+\S+\s*/ : /^\S+\s+\S+\s*/, '');
  const scope = /(?:^|\s+)--scope\s+(\S+)$/.exec(rest);
  const conversationId = scope?.[1];
  const raw = scope ? rest.slice(0, scope.index) : rest;
  let value: Record<string, unknown> | undefined;
  if (action === 'get') {
    if (raw) return invalid();
  } else if (raw === 'true' || raw === 'false') {
    value = { enabled: raw === 'true' };
  } else if ((setting === 'local-history' || setting === 'main-agent-tracker') && raw === 'null') {
    value = { enabled: null };
  } else if (setting === 'agent-mode' && raw === 'null') {
    value = { mode: null };
  } else if (/^[a-z][a-z-]*$/.test(raw)) {
    value = { mode: raw };
  } else if (setting === 'builtin-mcp' && raw.startsWith('[') && raw.endsWith(']')) {
    let json: unknown;
    try { json = JSON.parse(raw); } catch { return invalid(); }
    if (!Array.isArray(json)) return invalid();
    value = { servers: json };
  } else if (raw.startsWith('{') && raw.endsWith('}')) {
    let json: unknown;
    try { json = JSON.parse(raw); } catch { return invalid(); }
    value = z.record(z.string(), z.unknown()).parse(json);
    if (Object.hasOwn(value, 'setting') || Object.hasOwn(value, 'conversationId')) return invalid();
  } else return invalid();
  return { action, proposalId, setting, value, conversationId };
}

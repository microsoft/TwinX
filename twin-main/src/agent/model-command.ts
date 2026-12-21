// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// `/model` command helpers shared by the Teams command parser, the
// conversation worker (which talks to the Copilot session) and the
// orchestrator (which owns the Twin-side runtime settings).
//
// `/model` carries three independent, all-optional parts:
//   /model                                      → summary only
//   /model <id>                                 → Copilot model (session scope)
//   /model effort=high tier=long_context        → live session inference options
// All `/model` changes apply only to this conversation's current or next session
// and are preserved across worker restarts without mutating bot-wide or
// per-chat/channel defaults.

import type { ContextTierLevel, EffectiveModelConfig, ReasoningEffortLevel } from '../agent-files/index.js';
import type { PendingModelSelection } from '../repo/sessions.js';
import type { CopilotModelCatalogEntry } from './copilot-client.js';

export const MODEL_COMMAND_USAGE = '/model <id> [effort=...] [tier=default|long_context] [scope=global]';

/** Shape of one token a `/model` argument list may contain. Keys are validated
 *  by `parseModelCommand`, not here, so an unknown key gets a specific error
 *  instead of a generic "unsupported command". */
const TOKEN = /^[a-zA-Z0-9][a-zA-Z0-9._:/-]{0,127}(?:=[a-zA-Z0-9][a-zA-Z0-9._-]{0,127})?$/;
const MODEL_ID = /^[a-zA-Z0-9][a-zA-Z0-9._:/-]{0,127}$/;
const EFFORT = /^[a-z][a-z0-9_-]{0,31}$/;
const CONTEXT_TIERS: readonly ContextTierLevel[] = ['default', 'long_context'];
type OptionKey = 'effort' | 'tier' | 'scope';
const OPTION_KEYS: readonly OptionKey[] = ['effort', 'tier', 'scope'];

export interface ModelCommandArgs {
  modelId?: string;
  effort?: ReasoningEffortLevel;
  tier?: ContextTierLevel;
  scope?: 'global';
}

/** True when the `/model` argument string is shape-valid (so the Teams command
 *  parser admits it and the handler can produce a specific error). */
export function isModelCommandInput(input: string): boolean {
  if (!input) return true;
  const tokens = input.split(/\s+/).filter(Boolean);
  // `effort=high` and the spelled-out `effort high` both reach the handler, so
  // the limit covers an id plus options (including `scope=global`).
  return tokens.length > 0 && tokens.length <= 5 && tokens.every(token => TOKEN.test(token));
}

/** Parse `/model` arguments. Returns `{ error }` for anything unknown or
 *  malformed — arguments are never silently ignored. */
export function parseModelCommand(input: string): ModelCommandArgs | { error: string } {
  const args: ModelCommandArgs = {};
  const tokens = input.split(/\s+/).filter(Boolean);
  for (let index = 0; index < tokens.length; index++) {
    const token = tokens[index];
    if (!TOKEN.test(token)) return { error: `Unsupported argument: ${token}. Use ${MODEL_COMMAND_USAGE}.` };
    let equals = token.indexOf('=');
    let pair = token;
    // Accept the spelled-out `effort high` alongside `effort=high`; typing the
    // option name without `=` is the natural first attempt.
    if (equals < 0 && OPTION_KEYS.includes(token.toLowerCase() as OptionKey)) {
      const value = tokens[index + 1];
      if (value === undefined || value.includes('='))
        return { error: `${token.toLowerCase()} needs a value, e.g. ${token.toLowerCase()}=`
          + `${token.toLowerCase() === 'effort' ? 'high' : 'default'}. Use ${MODEL_COMMAND_USAGE}.` };
      pair = `${token}=${value}`;
      equals = token.length;
      index++;
    }
    if (equals < 0) {
      if (!MODEL_ID.test(token)) return { error: `Unsupported model id: ${token}. Use ${MODEL_COMMAND_USAGE}.` };
      if (args.modelId) return { error: `Only one model id is accepted. Use ${MODEL_COMMAND_USAGE}.` };
      args.modelId = token;
      continue;
    }
    const key = pair.slice(0, equals).toLowerCase(), value = pair.slice(equals + 1);
    if (key !== 'effort' && key !== 'tier' && key !== 'scope')
      return { error: `Unknown option ${key}=. Only effort=, tier=, and scope=global are accepted. Use ${MODEL_COMMAND_USAGE}.` };
    if (args[key] !== undefined) return { error: `${key}= was given twice. Use ${MODEL_COMMAND_USAGE}.` };
    if (key === 'effort') {
      if (!EFFORT.test(value)) return { error: `Unsupported reasoning effort: ${value}.` };
      args.effort = value;
    } else if (key === 'tier') {
      if (!CONTEXT_TIERS.includes(value as ContextTierLevel))
        return { error: `Unsupported context tier: ${value}. Use default or long_context.` };
      args.tier = value as ContextTierLevel;
    } else {
      if (value.toLowerCase() !== 'global')
        return { error: `Unsupported scope: ${value}. Use scope=global.` };
      args.scope = 'global';
    }
  }
  return args;
}

/** The single predicate deciding whether a Copilot catalog entry can be
 *  selected. Used BOTH for the `/model` listing and for `/model <id>`
 *  validation so the two can never disagree. */
export function isSelectableModel(model: unknown): model is { id: string } {
  if (!model || typeof model !== 'object') return false;
  const entry = model as Record<string, unknown>;
  if (typeof entry.id !== 'string' || !entry.id) return false;
  if ('disabled' in entry && entry.disabled) return false;
  if ('model_picker_enabled' in entry && entry.model_picker_enabled !== true) return false;
  const policy = entry.policy;
  if (policy && typeof policy === 'object' && 'state' in policy
    && (policy as Record<string, unknown>).state === 'disabled') return false;
  return true;
}

/** Reasoning efforts the given catalog entry advertises (empty when the model
 *  reports none — the SDK then uses its own default). */
export function modelReasoningEfforts(model: unknown): string[] {
  const efforts = (model as { supportedReasoningEfforts?: unknown } | undefined)?.supportedReasoningEfforts;
  return Array.isArray(efforts) ? efforts.filter((value): value is string => typeof value === 'string') : [];
}

export interface ModelState {
  currentModelId: string | null;
  routingPending?: boolean;
  sessionStatus?: 'running' | 'pending';
  pendingOverrides?: boolean;
  scopeLabel?: string;
  /** Selectable model ids, in catalog order. */
  models: string[];
  /** Reasoning efforts / context tiers the CURRENT model supports. */
  supportedEfforts: string[];
  supportedTiers: ContextTierLevel[];
  /** Whether the capability catalog answered for the current model. When it
   *  did not, an empty `supportedEfforts` means "unknown", not "none", and the
   *  requested effort is passed through rather than refused. */
  capabilitiesKnown: boolean;
  /** Twin's active SessionConfig values for this conversation. */
  effort: string | null;
  tier: string | null;
}

export function resolvePendingModelConfig(base: EffectiveModelConfig, pending?: PendingModelSelection | null): EffectiveModelConfig {
  if (!pending) return base;
  const model = pending.model ?? base.model;
  const inherited = model === base.model ? base : undefined;
  return {
    model,
    reasoningEffort: model === 'auto' || model === 'fusion' ? undefined
      : pending.reasoningEffort ?? inherited?.reasoningEffort,
    contextTier: model === 'fusion' ? undefined
      : pending.contextTier ?? (model === 'auto' ? undefined : inherited?.contextTier),
  };
}

/** Validate the entire request before replacing any part of a pending choice. */
export function planPendingModelSelection(
  args: ModelCommandArgs, base: EffectiveModelConfig, pending: PendingModelSelection | null,
  catalog: readonly CopilotModelCatalogEntry[],
): { ok: false; error: string } | { ok: true; selection: PendingModelSelection; notes: string[] } {
  const id = args.modelId ?? pending?.model ?? base.model;
  const model = catalog.find(entry => entry.id === id && isSelectableModel(entry));
  if (!model) return { ok: false, error: !catalog.length ? 'No selectable Copilot models are available right now.'
    : id ? `Unsupported or unavailable model: ${id}.` : 'Specify a model ID first.' };
  const efforts = id === 'fusion' || id === 'auto' ? [] : model.reasoningEfforts;
  const tiers = id === 'fusion' ? [] : model.contextTiers.map(tier => tier.id);
  if (args.effort && !efforts.includes(args.effort)) return {
    ok: false, error: efforts.length ? `Unsupported effort for ${id}. Supported: ${efforts.join(', ')}.`
      : `${id} does not support reasoning effort.`,
  };
  if (args.tier && !tiers.includes(args.tier)) return {
    ok: false, error: tiers.length ? `Unsupported context tier for ${id}. Supported: ${tiers.join(', ')}.`
      : `Context tier is router-managed for ${id}.`,
  };
  const notes: string[] = [];
  const selection = {
    model: args.modelId ?? pending?.model ?? null,
    reasoningEffort: args.effort ?? pending?.reasoningEffort ?? null,
    contextTier: args.tier ?? pending?.contextTier ?? null,
  };
  if (selection.reasoningEffort && !efforts.includes(selection.reasoningEffort)) {
    notes.push(`Previous effort ${selection.reasoningEffort} is not supported by ${id} and was cleared.`);
    selection.reasoningEffort = null;
  }
  if (selection.contextTier && !tiers.includes(selection.contextTier)) {
    notes.push(`Previous tier ${selection.contextTier} is not offered by ${id} and was cleared.`);
    selection.contextTier = null;
  }
  return { ok: true, selection, notes };
}

export interface ModelSettingsPlan {
  /** Plain-text lines describing what changed (or why it did not). */
  lines: string[];
  /** Twin SessionConfig overrides to persist. `null` clears the override. */
  overrides: { reasoningEffort?: string | null; contextTier?: ContextTierLevel | null };
  /** Whether anything should be persisted and applied. */
  changed: boolean;
}

/** Decide what `/model effort=... tier=...` does against the model that is
 *  active AFTER any model change. An effort the new model cannot serve — the
 *  requested one or the one already active — is reported and falls back to the
 *  model default rather than failing silently. */
export function planModelSettings(args: ModelCommandArgs, state: ModelState): ModelSettingsPlan {
  const plan: ModelSettingsPlan = { lines: [], overrides: {}, changed: false };
  const model = state.currentModelId ?? 'the current model';
  const requestedEffort = args.effort ?? state.effort ?? undefined;
  // The SDK publishes `supportedReasoningEfforts` only for models that offer
  // the setting, so a known-empty list means the model has none at all.
  const noEffortSupport = state.capabilitiesKnown && !state.supportedEfforts.length;
  const supportsEffort = (value: string) =>
    state.supportedEfforts.length ? state.supportedEfforts.includes(value) : !state.capabilitiesKnown;

  if (args.effort && noEffortSupport) {
    // Report and leave existing session settings alone: this model does not
    // advertise reasoning effort support.
    plan.lines.push(`${model} does not support reasoning effort — left unchanged.`);
  } else if (requestedEffort && noEffortSupport) {
    // Nothing was asked for; carrying an inherited value here is harmless.
  } else if (requestedEffort && !supportsEffort(requestedEffort)) {
    const supported = state.supportedEfforts.join(', ');
    plan.lines.push(`${args.effort ? 'Reasoning effort' : 'The previously active reasoning effort'} `
      + `${requestedEffort} is not supported by ${model} — falling back to that model's default. Supported: ${supported}.`);
    if (state.effort !== null) { plan.overrides.reasoningEffort = null; plan.changed = true; }
  } else if (args.effort && args.effort !== state.effort) {
    plan.overrides.reasoningEffort = args.effort;
    plan.changed = true;
    plan.lines.push(`Reasoning effort set to ${args.effort}.`);
  } else if (args.effort) {
    plan.lines.push(`Reasoning effort already ${args.effort}.`);
  }

  if (args.tier && !state.supportedTiers.includes(args.tier)) {
    plan.lines.push(`Context tier ${args.tier} is not offered by ${model} — unchanged. `
      + `Supported: ${state.supportedTiers.join(', ')}.`);
  } else if (args.tier && args.tier !== state.tier) {
    plan.overrides.contextTier = args.tier;
    plan.changed = true;
    plan.lines.push(`Context tier set to ${args.tier}.`);
  } else if (args.tier) {
    plan.lines.push(`Context tier already ${args.tier}.`);
  }
  return plan;
}

/** Plain-text summary shown for bare `/model` (and for the SDK's model-picker
 *  dialog, which Teams cannot render). Deliberately unstyled — these are ids,
 *  not prose, so markup adds noise and upkeep without aiding comprehension.
 *  The current model carries a trailing `*`. */
export function renderModelSummary(state: ModelState): string {
  const list = (values: readonly string[], empty: string) => (values.length ? values.join(', ') : empty);
  return [
    `Model: ${state.currentModelId ?? 'unknown'}`
      + ` (effort: ${state.effort ?? 'model default'}, tier: ${state.tier ?? 'sdk default'})`
      + (state.routingPending ? ' — routing preference pending' : ''),
    ...(state.sessionStatus === 'pending'
      ? ['', state.pendingOverrides ? 'Status: pending (saved for the first task)' : 'Status: pending (inherited defaults)']
      : state.sessionStatus === 'running' ? ['', 'Status: running (active Copilot session)'] : []),
    ...(state.scopeLabel ? ['', `Scope: ${state.scopeLabel}`] : []),
    // Teams folds single newlines into one paragraph, so each field needs a
    // blank line to render on its own line.
    '',
    `Models: ${list(state.models.map(id => (id === state.currentModelId ? `${id}*` : id)), 'none reported')}`,
    '',
    `Efforts: ${list(state.supportedEfforts, state.currentModelId === 'fusion' ? 'router-managed' : 'model default only')}`,
    '',
    `Tiers: ${list(state.supportedTiers, state.currentModelId === 'fusion' ? 'router-managed' : 'default')}`,
    '',
    `\`${MODEL_COMMAND_USAGE}\``,
  ].join('\n');
}

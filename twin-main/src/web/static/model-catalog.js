// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const FALLBACK_REASONING_EFFORTS = ['low', 'medium', 'high', 'xhigh', 'max'];
const FALLBACK_CONTEXT_TIERS = ['default', 'long_context'];
export const FALLBACK_MODEL_CAPABILITIES = {
  id: '__fallback__',
  name: 'Built-in fallback',
  maxContextWindowTokens: null,
  contextTiers: FALLBACK_CONTEXT_TIERS.map((id) => ({ id })),
  reasoningEfforts: [...FALLBACK_REASONING_EFFORTS],
};

// Last-known-good Copilot picker roster. Runtime discovery is authoritative;
// this list only preserves the previous settings experience while it is down.
export const COPILOT_SDK_MODELS = [
  { group: 'Anthropic · Claude', models: [
    { id: 'claude-opus-5', label: 'Claude Opus 5' },
    { id: 'claude-opus-4.8', label: 'Claude Opus 4.8' },
    { id: 'claude-opus-4.7', label: 'Claude Opus 4.7' },
    { id: 'claude-opus-4.6', label: 'Claude Opus 4.6' },
    { id: 'claude-opus-4.5', label: 'Claude Opus 4.5' },
    { id: 'claude-sonnet-5', label: 'Claude Sonnet 5' },
    { id: 'claude-sonnet-4.6', label: 'Claude Sonnet 4.6', note: 'faster / cheaper' },
    { id: 'claude-sonnet-4.5', label: 'Claude Sonnet 4.5' },
    { id: 'claude-haiku-4.5', label: 'Claude Haiku 4.5', note: 'fastest / cheapest' },
  ] },
  { group: 'OpenAI · GPT-6', models: [
    { id: 'gpt-6.1-sol', label: 'GPT-6.1 Sol', note: 'Twin default' },
    { id: 'gpt-6-sol', label: 'GPT-6 Sol' },
  ] },
  { group: 'OpenAI · GPT-5', models: [
    { id: 'gpt-5.5', label: 'GPT-5.5' },
    { id: 'gpt-5.4', label: 'GPT-5.4' },
    { id: 'gpt-5.4-mini', label: 'GPT-5.4 mini', note: 'faster / cheaper' },
    { id: 'gpt-5.3-codex', label: 'GPT-5.3-Codex', note: 'coding-tuned' },
    { id: 'gpt-5-mini', label: 'GPT-5 mini' },
    { id: 'gpt-5.6-luna', label: 'GPT-5.6 Luna', note: 'preview' },
    { id: 'gpt-5.6-sol', label: 'GPT-5.6 Sol', note: 'preview' },
    { id: 'gpt-5.6-terra', label: 'GPT-5.6 Terra', note: 'preview' },
  ] },
  { group: 'Google · Gemini', models: [
    { id: 'gemini-3.1-pro-preview', label: 'Gemini 3.1 Pro' },
    { id: 'gemini-3.5-flash', label: 'Gemini 3.5 Flash', note: 'fast' },
  ] },
  { group: 'Other', models: [
    { id: 'mai-code-1-flash-picker', label: 'MAI-Code-1-Flash' },
  ] },
  { group: 'GitHub Copilot', models: [
    { id: 'fusion', label: 'Copilot Fusion (High)', note: 'opt in to Fusion High routing; requires account access' },
  ] },
  { group: 'Aliases', models: [
    { id: 'opus', label: 'latest Claude Opus' },
    { id: 'sonnet', label: 'latest Claude Sonnet' },
    { id: 'haiku', label: 'latest Claude Haiku' },
  ] },
];

export function isFusionModel(id) {
  return id === 'fusion';
}

export const FALLBACK_COPILOT_MODELS = COPILOT_SDK_MODELS.flatMap((group) =>
  group.models.map((model) => ({
    id: model.id,
    name: model.label,
    maxContextWindowTokens: isFusionModel(model.id) ? null : FALLBACK_MODEL_CAPABILITIES.maxContextWindowTokens,
    contextTiers: isFusionModel(model.id)
      ? [{ id: 'default' }]
      : FALLBACK_MODEL_CAPABILITIES.contextTiers.map((tier) => ({ ...tier })),
    reasoningEfforts: isFusionModel(model.id) ? [] : [...FALLBACK_MODEL_CAPABILITIES.reasoningEfforts],
    group: group.group,
    note: model.note,
  })));

export function selectModelCapabilities(models, modelId, source) {
  return models?.find((model) => model.id === modelId)
    ?? (source === 'fallback' ? FALLBACK_MODEL_CAPABILITIES : null);
}

/** Reconcile overrides and inherited defaults for a known live model.
 *  Leaves overrides untouched when `model` is null/unknown. */
export function reconcileModelOverrides(overrides, model, defaults = {}) {
  if (!model || !overrides || typeof overrides !== 'object') {
    return { overrides, cleared: [] };
  }
  const next = { ...overrides };
  const cleared = [];
  if (isFusionModel(model.id)) {
    for (const key of ['reasoningEffort', 'contextTier']) {
      if (next[key] !== undefined) {
        cleared.push({ key, value: next[key] });
        delete next[key];
      }
    }
    return { overrides: next, cleared };
  }
  for (const [key, supported, fallback] of [
    ['reasoningEffort', model.reasoningEfforts, model.defaultReasoningEffort ?? model.reasoningEfforts[0]],
    ['contextTier', model.contextTiers.map(tier => tier.id), 'default'],
  ]) {
    const value = next[key] ?? defaults[key];
    if (value === undefined || supported.includes(value)) continue;
    if (next[key] !== undefined) {
      cleared.push({ key, value: next[key] });
      delete next[key];
    }
    if (defaults[key] !== undefined && !supported.includes(defaults[key]) && supported.includes(fallback)) {
      next[key] = fallback;
    }
  }
  return { overrides: next, cleared };
}

export function formatModelTokens(value) {
  if (!Number.isFinite(value) || value <= 0) return null;
  if (value >= 1_000_000) {
    return `${(value / 1_000_000).toFixed(2).replace(/0+$/, '').replace(/\.$/, '')}M`;
  }
  return `${Math.round(value / 1_000)}k`;
}

export function modelSettingOptions(model, key, currentValue, emptyLabel = '— inherit') {
  if (isFusionModel(model?.id) && (key === 'reasoningEffort' || key === 'contextTier')) {
    return [['', '— not applicable (Fusion routing)']];
  }
  const options = [['', emptyLabel]];
  if (model && key === 'contextTier') {
    for (const tier of model.contextTiers) {
      const tokens = formatModelTokens(tier.maxPromptTokens);
      options.push([tier.id, tokens ? `${tier.id} (${tokens} prompt)` : tier.id]);
    }
  } else if (model && key === 'reasoningEffort') {
    for (const effort of model.reasoningEfforts) {
      options.push([
        effort,
        effort === model.defaultReasoningEffort ? `${effort} (default)` : effort,
      ]);
    }
  }
  if (currentValue && !options.some(([value]) => value === currentValue)) {
    options.push([currentValue, `${currentValue} (not advertised)`, !!model]);
  }
  return options;
}

export function modelCapabilitySummary(model) {
  if (isFusionModel(model.id)) {
    return 'routing: Fusion High · effort/context: managed by router';
  }
  const context = model.contextTiers
    .map((tier) => {
      const tokens = formatModelTokens(tier.maxPromptTokens);
      return `${tier.id}${tokens ? ` ${tokens} prompt` : ''}`;
    })
    .join(' / ');
  const efforts = model.reasoningEfforts.length
    ? model.reasoningEfforts.join(', ')
    : 'fixed';
  const maxContext = formatModelTokens(model.maxContextWindowTokens);
  return `context: ${context}${maxContext ? ` · max ${maxContext}` : ''} · effort: ${efforts}`;
}

export function createModelCatalogLoader(fetchCatalog, onChange = () => {}, fallbackModels = []) {
  let models = null;
  let error = null;
  let pending = null;
  let source = null;

  return {
    get models() { return models; },
    get error() { return error; },
    get source() { return source; },
    load() {
      if (models && source === 'live') return Promise.resolve(models);
      if (pending) return pending;
      pending = Promise.resolve()
        .then(fetchCatalog)
        .then((response) => {
          if (!response || !Array.isArray(response.models)) {
            throw new Error('Copilot model catalog returned an invalid response');
          }
          models = response.models;
          error = null;
          source = 'live';
          onChange();
          return models;
        })
        .catch((err) => {
          models = fallbackModels;
          error = err;
          source = 'fallback';
          onChange();
          return models;
        })
        .finally(() => { pending = null; });
      return pending;
    },
  };
}

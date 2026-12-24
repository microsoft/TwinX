// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import express from 'express';
import {
  applySettingsPreset,
  classifyExternalToolLevel,
  computeSettingsPresetsStatus,
  SettingsPresetConflictError,
  SettingsPresetConsentError,
  UNCHANGED_GUARDRAILS,
} from '../dist/settings-presets.js';
import { EXTERNAL_TOOL_LIMITED_PRESET } from '../dist/agent/guardrail-setup-card.js';
import { migrate, openDb } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { EventsRepo } from '../dist/repo/events.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { mountSettingsNavigation } from '../src/web/static/settings-navigation.js';

function createFakeHost(overrides = {}, { includeOptional = true, ownerPersonal = true } = {}) {
  const state = {
    agentMode: 'interactive',
    enableConfigDiscovery: false,
    workiqDefault: false,
    sharedExplicitCount: 0,
    ownerPersonal: ownerPersonal ? {
      scopeId: 'twin.personal.owner',
      workiqEnabled: false,
      connectorsEnabled: false,
      agentModeOverride: null,
    } : null,
    browserUsePlugin: 'off',
    messageChecks: {
      mode: 'on',
      retryRejectedOutput: true,
      costConsent: 'fork-authorization-retry-v1',
      reviewerModel: 'gpt-6.1-sol',
      dailyAuditEnabled: true,
      dailyAuditTime: '09:00',
    },
    messageProcessing: 'sequential',
    userAccessMode: 'allowlist',
    externalToolConfig: { enabled: true, mode: 'none' },
    suggestedActions: 'off',
    messageEditing: false,
    mainAgentTracker: false,
    autoMemory: false,
    workspace: false,
    localHistory: false,
    personalFork: false,
    activeWorkersCount: 2,
    busyOrQueued: false,
    reloadResult: { reloaded: 2, deferredBusy: 1 },
    ...overrides,
  };
  const calls = [];

  const host = {
    getDefaultAgentMode: () => state.agentMode,
    setDefaultAgentMode: async (mode) => { calls.push(['agentMode', mode]); state.agentMode = mode; },
    getConfigDiscoveryEnabled: () => state.enableConfigDiscovery,
    setConfigDiscoveryEnabled: async (enabled) => { calls.push(['enableConfigDiscovery', enabled]); state.enableConfigDiscovery = enabled; },
    getWorkiqState: () => ({
      defaultEnabled: state.workiqDefault,
      sharedExplicitCount: state.sharedExplicitCount,
    }),
    setWorkiqDefaultForNewShared: async (enabled) => { calls.push(['workiqDefault', enabled]); state.workiqDefault = enabled; },
    getOwnerPersonalState: () => (state.ownerPersonal ? { ...state.ownerPersonal } : null),
    setOwnerPersonalWorkiq: async (scopeId, enabled) => {
      calls.push(['ownerWorkiq', scopeId, enabled]);
      if (state.ownerPersonal) state.ownerPersonal.workiqEnabled = enabled;
    },
    setOwnerPersonalConnectors: async (scopeId, enabled) => {
      calls.push(['ownerConnectors', scopeId, enabled]);
      if (state.ownerPersonal) state.ownerPersonal.connectorsEnabled = enabled;
    },
    clearOwnerPersonalAgentModeOverride: async (scopeId) => {
      calls.push(['clearOwnerAgentMode', scopeId]);
      if (state.ownerPersonal) state.ownerPersonal.agentModeOverride = null;
    },
    getBrowserUsePluginDefault: () => state.browserUsePlugin,
    setBrowserUsePluginDefault: async (scope) => { calls.push(['browserUsePlugin', scope]); state.browserUsePlugin = scope; },
    getMessageChecksStatus: () => ({ ...state.messageChecks }),
    setMessageChecks: async (config, acknowledgeCost) => {
      calls.push(['messageChecks', config, acknowledgeCost]);
      state.messageChecks = {
        ...config,
        ...(config.mode !== 'off' && acknowledgeCost ? { costConsent: 'fork-authorization-retry-v1' } : {}),
      };
    },
    getMessageProcessingMode: () => state.messageProcessing,
    setMessageProcessingMode: async (mode) => { calls.push(['messageProcessing', mode]); state.messageProcessing = mode; },
    getUserAccessMode: () => state.userAccessMode,
    setUserAccessMode: async (mode) => { calls.push(['userAccessMode', mode]); state.userAccessMode = mode; },
    getExternalToolConfig: () => ({ ...state.externalToolConfig }),
    setExternalToolConfig: async (mode, tools, enabled) => {
      calls.push(['externalToolPolicy', mode, tools, enabled]);
      const flipped = enabled !== state.externalToolConfig.enabled;
      state.externalToolConfig = tools ? { enabled, mode, tools } : { enabled, mode };
      return { restartedWorkers: flipped ? state.activeWorkersCount : 0 };
    },
    getSuggestedActionsMode: () => state.suggestedActions,
    setSuggestedActionsMode: async (mode) => { calls.push(['suggestedActions', mode]); state.suggestedActions = mode; },
    getMessageEditingEnabled: () => state.messageEditing,
    setMessageEditingEnabled: async (enabled) => { calls.push(['messageEditing', enabled]); state.messageEditing = enabled; },
    getMainAgentTrackerEnabled: () => state.mainAgentTracker,
    setMainAgentTrackerEnabled: async (enabled) => { calls.push(['mainAgentTracker', enabled]); state.mainAgentTracker = enabled; },
    getActiveWorkersCount: () => state.activeWorkersCount,
    hasBusyOrQueuedWorkers: () => state.busyOrQueued,
    reloadIdleWorkers: async (opts) => { calls.push(['reloadIdleWorkers', opts]); return state.reloadResult; },
  };

  if (includeOptional) {
    host.getAutoMemoryEnabled = () => state.autoMemory;
    host.setAutoMemoryEnabled = async (enabled) => { calls.push(['autoMemory', enabled]); state.autoMemory = enabled; };
    host.getWorkspaceEnabled = () => state.workspace;
    host.setWorkspaceEnabled = async (enabled) => { calls.push(['workspace', enabled]); state.workspace = enabled; };
    host.getLocalHistoryEnabled = () => state.localHistory;
    host.setLocalHistoryEnabled = async (enabled) => { calls.push(['localHistory', enabled]); state.localHistory = enabled; };
    host.getPersonalForkEnabled = () => state.personalFork;
    host.setPersonalForkEnabled = async (enabled) => { calls.push(['personalFork', enabled]); state.personalFork = enabled; };
  }

  return { host, state, calls };
}

test('computeSettingsPresetsStatus detects exact Strict baseline match and surfaces mandatory guardrails', () => {
  const { host } = createFakeHost();
  const status = computeSettingsPresetsStatus(host);
  assert.equal(status.alignment.status, 'matched');
  assert.equal(status.alignment.matchedPresetId, 'strict');
  assert.equal(status.alignment.overrideCount, 0);
  assert.ok(status.snapshotDigest.length === 64);
  assert.deepEqual(status.unchangedGuardrails, [...UNCHANGED_GUARDRAILS]);

  const strict = status.presets.find((p) => p.id === 'strict');
  assert.equal(strict.name, 'Strict');
  assert.equal(strict.shortName, 'Strict');

  const standard = status.presets.find((p) => p.id === 'standard');
  assert.ok(standard.diffCount > 0);
  assert.equal(standard.requiresConfigDiscoveryNotice, true);
  assert.equal(standard.requiresMessageChecksConsent, false, 'already on + retry with consent');
  assert.equal(standard.requiresAggressiveRiskConsent, false);

  const aggressive = status.presets.find((p) => p.id === 'aggressive');
  assert.equal(aggressive.requiresAggressiveRiskConsent, true);
});

test('applying Standard sets balanced everyday configuration, reloads idle workers, and tracks custom drift after manual edits', async () => {
  const { host, state, calls } = createFakeHost();
  const initial = computeSettingsPresetsStatus(host);
  const applied = await applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: initial.snapshotDigest,
  });

  assert.equal(applied.ok, true);
  assert.equal(applied.presetId, 'standard');
  assert.equal(applied.status.alignment.status, 'matched');
  assert.equal(applied.status.alignment.matchedPresetId, 'standard');
  assert.equal(applied.reloadedIdleWorkers, 2);
  assert.equal(applied.deferredBusyWorkers, 1);

  assert.equal(state.agentMode, 'autopilot');
  assert.equal(state.enableConfigDiscovery, true);
  assert.equal(state.workiqDefault, false);
  assert.equal(state.ownerPersonal.workiqEnabled, true);
  assert.equal(state.ownerPersonal.connectorsEnabled, true);
  assert.equal(state.browserUsePlugin, 'personal');
  assert.equal(state.messageChecks.mode, 'on');
  assert.equal(state.messageChecks.retryRejectedOutput, true);
  assert.equal(state.messageProcessing, 'steering-guarded');
  assert.equal(state.userAccessMode, 'open');
  assert.equal(classifyExternalToolLevel(state.externalToolConfig).value, 'limited');
  assert.deepEqual(state.externalToolConfig.tools, [...EXTERNAL_TOOL_LIMITED_PRESET]);
  assert.equal(state.suggestedActions, 'ai');
  assert.equal(state.messageEditing, true);
  assert.equal(state.mainAgentTracker, true);
  assert.equal(state.autoMemory, true);
  assert.equal(state.workspace, true);
  assert.equal(state.localHistory, true);
  assert.equal(state.personalFork, false);

  const reloadCall = calls.find((c) => c[0] === 'reloadIdleWorkers');
  assert.deepEqual(reloadCall, ['reloadIdleWorkers', { preserveMode: false }]);

  // Simulate user customizing two settings after applying Standard
  state.messageEditing = false;
  state.ownerPersonal.workiqEnabled = false;
  const drifted = computeSettingsPresetsStatus(host);
  assert.equal(drifted.alignment.status, 'custom');
  assert.equal(drifted.alignment.matchedPresetId, null);
  assert.equal(drifted.alignment.closestPresetId, 'standard');
  assert.equal(drifted.alignment.overrideCount, 2);
  assert.deepEqual(drifted.alignment.overrides.map((o) => o.key).sort(), ['messageEditing', 'ownerWorkiq']);

  // Idempotent re-apply of Standard touches ONLY those 2 overridden fields and preserves runtime mode
  calls.length = 0;
  const resetRes = await applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: drifted.snapshotDigest,
  });
  assert.equal(resetRes.appliedCount, 2);
  assert.deepEqual(resetRes.appliedFields.sort(), ['messageEditing', 'ownerWorkiq']);
  assert.deepEqual(calls.find((c) => c[0] === 'reloadIdleWorkers'), ['reloadIdleWorkers', { preserveMode: true }]);
});

test('every nonempty Aggressive apply requires explicit risk consent even when only caller access drifted (P0 #3)', async () => {
  const { host, state } = createFakeHost();
  const s0 = computeSettingsPresetsStatus(host);

  await assert.rejects(
    () => applySettingsPreset(host, { presetId: 'aggressive', expectedSnapshotDigest: s0.snapshotDigest }),
    (err) => err instanceof SettingsPresetConsentError && err.code === 'AGGRESSIVE_RISK_CONSENT_REQUIRED',
  );

  const applied = await applySettingsPreset(host, {
    presetId: 'aggressive',
    expectedSnapshotDigest: s0.snapshotDigest,
    acknowledgeAggressiveRisk: true,
  });
  assert.equal(applied.status.alignment.matchedPresetId, 'aggressive');
  assert.equal(state.workiqDefault, true);
  assert.equal(state.ownerPersonal.workiqEnabled, true);
  assert.equal(state.browserUsePlugin, 'all');
  assert.equal(state.messageChecks.mode, 'off');
  assert.equal(state.messageChecks.reviewerModel, 'gpt-6.1-sol', 'preserves existing reviewer model');
  assert.equal(state.messageChecks.dailyAuditEnabled, true, 'preserves existing daily audit setting');
  assert.equal(state.messageProcessing, 'steering-open');
  assert.equal(state.userAccessMode, 'open');
  assert.equal(state.externalToolConfig.mode, 'all');
  assert.equal(state.personalFork, true);

  // Revert ONLY caller access mode back to allowlist while All tools remains set
  state.userAccessMode = 'allowlist';
  const driftedAgg = computeSettingsPresetsStatus(host);
  const aggCard = driftedAgg.presets.find((p) => p.id === 'aggressive');
  assert.equal(aggCard.diffCount, 1);
  assert.equal(aggCard.changes[0].key, 'userAccessMode');
  assert.equal(aggCard.requiresAggressiveRiskConsent, true, 'preview must require risk consent on Aggressive reset');

  await assert.rejects(
    () => applySettingsPreset(host, {
      presetId: 'aggressive',
      expectedSnapshotDigest: driftedAgg.snapshotDigest,
    }),
    (err) => err instanceof SettingsPresetConsentError && err.code === 'AGGRESSIVE_RISK_CONSENT_REQUIRED',
  );

  const resetAgg = await applySettingsPreset(host, {
    presetId: 'aggressive',
    expectedSnapshotDigest: driftedAgg.snapshotDigest,
    acknowledgeAggressiveRisk: true,
  });
  assert.equal(resetAgg.status.alignment.matchedPresetId, 'aggressive');

  // Moving back from Aggressive (messageChecks off) to Standard requires messageChecks cost consent
  await assert.rejects(
    () => applySettingsPreset(host, {
      presetId: 'standard',
      expectedSnapshotDigest: resetAgg.status.snapshotDigest,
    }),
    (err) => err instanceof SettingsPresetConsentError && err.code === 'MESSAGE_CHECKS_CONSENT_REQUIRED',
  );
  const backToStandard = await applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: resetAgg.status.snapshotDigest,
    acknowledgeMessageChecksCost: true,
  });
  assert.equal(backToStandard.status.alignment.matchedPresetId, 'standard');
  assert.equal(state.messageChecks.mode, 'on');
  assert.equal(state.messageChecks.retryRejectedOutput, true);
  assert.equal(state.messageChecks.reviewerModel, 'gpt-6.1-sol');
});

test('stale preview digest rejects before mutating any setting (P0 #4)', async () => {
  const { host, state, calls } = createFakeHost({
    agentMode: 'autopilot',
    enableConfigDiscovery: true,
    messageEditing: false,
  });
  const preview = computeSettingsPresetsStatus(host);

  // Another tab disables enableConfigDiscovery between preview and confirm
  state.enableConfigDiscovery = false;
  calls.length = 0;

  await assert.rejects(
    () => applySettingsPreset(host, {
      presetId: 'standard',
      expectedSnapshotDigest: preview.snapshotDigest,
    }),
    (err) => {
      assert.ok(err instanceof SettingsPresetConflictError);
      assert.equal(err.code, 'STALE_PREVIEW');
      assert.ok(err.status && err.status.snapshotDigest !== preview.snapshotDigest);
      const refreshedStd = err.status.presets.find((p) => p.id === 'standard');
      assert.ok(refreshedStd.changes.some((c) => c.key === 'enableConfigDiscovery'));
      return true;
    },
  );
  assert.equal(calls.length, 0, 'zero mutations when preview snapshot is stale');
  assert.equal(state.enableConfigDiscovery, false, 'out-of-band edit must not be silently overwritten');
});

test('enabling tool policy from off rejects before any mutation while turns are active or queued (P0 #2)', async () => {
  const { host, state, calls } = createFakeHost({
    agentMode: 'autopilot',
    ownerPersonal: {
      scopeId: 'twin.personal.owner',
      workiqEnabled: true,
      connectorsEnabled: true,
      agentModeOverride: 'interactive',
    },
    externalToolConfig: { enabled: false, mode: 'all' },
    busyOrQueued: true,
  });
  const preview = computeSettingsPresetsStatus(host);
  const standard = preview.presets.find((p) => p.id === 'standard');
  assert.equal(standard.restartsActiveWorkersOnToolGateFlip, true);
  assert.equal(preview.hasBusyOrQueuedWorkers, true);

  await assert.rejects(
    () => applySettingsPreset(host, {
      presetId: 'standard',
      expectedSnapshotDigest: preview.snapshotDigest,
    }),
    (err) => err instanceof SettingsPresetConflictError && err.code === 'ACTIVE_TURNS_IN_PROGRESS',
  );
  assert.equal(calls.length, 0, 'zero mutations when busy/queued turns block tool-gate enable');
  assert.equal(state.ownerPersonal.agentModeOverride, 'interactive');
  assert.equal(state.externalToolConfig.enabled, false);

  // Once turns finish (idle), applying succeeds cleanly
  state.busyOrQueued = false;
  const idlePreview = computeSettingsPresetsStatus(host);
  const res = await applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: idlePreview.snapshotDigest,
  });
  assert.equal(state.ownerPersonal.agentModeOverride, null);
  assert.equal(res.restartedForToolGate, 2);
  assert.ok(calls.some((c) => c[0] === 'clearOwnerAgentMode' && c[1] === 'twin.personal.owner'));
});

test('fresh bot with zero chats has zero phantom drift after Strict/Standard/Aggressive and honestly reports unavailable 1:1 fields (P0 #5)', async () => {
  const { host } = createFakeHost({}, { includeOptional: false, ownerPersonal: false });
  const status = computeSettingsPresetsStatus(host);
  assert.equal(status.ownerPersonalObserved, false);
  assert.deepEqual(status.unavailableFields, ['Owner 1:1 WorkIQ MCP', 'Owner 1:1 GitHub Copilot Connectors']);
  const allKeys = status.presets[0].unchanged.concat(status.presets[0].changes).map((i) => i.key);
  for (const omitted of ['autoMemory', 'workspace', 'localHistory', 'personalFork', 'ownerWorkiq', 'ownerConnectors']) {
    assert.equal(allKeys.includes(omitted), false, `${omitted} must be omitted when capability/1:1 is absent`);
  }
  assert.equal(status.alignment.matchedPresetId, 'strict');

  const applied = await applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: status.snapshotDigest,
  });
  assert.equal(applied.status.alignment.matchedPresetId, 'standard');

  const backToStrict = await applySettingsPreset(host, {
    presetId: 'strict',
    expectedSnapshotDigest: applied.status.snapshotDigest,
  });
  assert.equal(backToStrict.status.alignment.matchedPresetId, 'strict');
  assert.equal(backToStrict.status.presets.find((p) => p.id === 'strict').diffCount, 0);
});

test('end-to-end Express + real SQLite + real disk persistence preserves explicit shared WorkIQ overrides and enforces HTTP security (P0 #1-#5)', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-presets-e2e-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const tenantId = '11111111-1111-4111-8111-111111111111';
  const botAppId = '22222222-2222-4222-8222-222222222222';
  const ownerAadId = '33333333-3333-4333-8333-333333333333';
  const configPaths = {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
  writeFileSync(configPaths.overridesPath, JSON.stringify({ autoUpdateChannel: 'stable' }, null, 2));

  const conversations = new ConversationsRepo(db);
  conversations.setOwnerOid(ownerAadId);
  const users = new GlobalUsersRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const events = new EventsRepo(db);
  const externalToolPolicy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'), () => false);
  let storedMc = {};
  const messageChecks = new MessageChecks(
    events,
    storedMc,
    undefined,
    async (next) => { storedMc = next; },
    undefined,
    () => false,
  );

  // Seed: Owner 1:1, shared group with explicit WorkIQ opt-in, shared channel with explicit WorkIQ opt-out
  conversations.upsertOnActivity({
    id: 'a:owner-1on1',
    kind: 'personal',
    serviceUrl: 'https://smba.trafficmanager.net/teams/',
    tenantId,
    displayNameHint: 'Owner 1:1',
    personalIdentity: { tenantId, botAppId, userId: ownerAadId },
  });
  conversations.upsertOnActivity({
    id: '19:shared-optin@thread.v2',
    kind: 'groupChat',
    serviceUrl: 'https://smba.trafficmanager.net/teams/',
    tenantId,
    displayNameHint: 'Shared Opt-In Group',
  });
  conversations.setConversationWorkiqEnabled('19:shared-optin@thread.v2', true);

  conversations.upsertOnActivity({
    id: '19:shared-optout@thread.tacv2;messageid=100',
    kind: 'channel',
    serviceUrl: 'https://smba.trafficmanager.net/teams/',
    tenantId,
    displayNameHint: 'Shared Opt-Out Channel',
  });
  conversations.setConversationWorkiqEnabled('19:shared-optout@thread.tacv2', false);

  let msgProcessing = 'sequential';
  let suggestedActions = 'off';
  let messageEditing = false;
  let mainAgentTracker = false;
  let autoMemory = false;
  let workspace = false;
  let localHistory = false;
  let personalFork = false;
  let busyOrQueued = false;
  let reloadCalls = 0;

  const orchestrator = {
    getGlobalMessageProcessingMode: () => msgProcessing,
    setGlobalMessageProcessingMode: (m) => { msgProcessing = m; },
    getSuggestedActionsMode: () => suggestedActions,
    setSuggestedActionsMode: (m) => { suggestedActions = m; },
    getMessageEditingEnabled: () => messageEditing,
    setMessageEditingEnabled: (v) => { messageEditing = v; },
    getMainAgentTrackerEnabled: () => mainAgentTracker,
    setMainAgentTrackerEnabled: (v) => { mainAgentTracker = v ?? false; },
    getProgressVisibility: () => 'owner',
    setProgressVisibility: () => {},
    getAutoMemoryEnabled: () => autoMemory,
    setAutoMemoryEnabled: (v) => { autoMemory = v; },
    getMemoryAutomationSettings: () => ({ captureEnabled: true, dreamEnabled: true }),
    setMemoryAutomationSettings: () => {},
    getWorkspaceEnabled: () => workspace,
    setWorkspaceEnabled: (v) => { workspace = v; },
    getWorkspaceAutomationSettings: () => ({ captureEnabled: true, dreamEnabled: true }),
    setWorkspaceAutomationSettings: () => {},
    getLocalHistoryEnabled: () => localHistory,
    setLocalHistoryEnabled: (v) => { localHistory = v ?? false; },
    getPersonalForkEnabled: () => personalFork,
    setPersonalForkEnabled: (v) => { personalFork = v; },
    getPersonalForkCreateCopilotSession: () => false,
    setPersonalForkCreateCopilotSession: () => {},
    reconcilePersonalHandoffs: async () => {},
    getMessageCheckStatus: () => ({ config: messageChecks.status() }),
    configureMessageChecks: (cfg, ack) => messageChecks.configure(cfg, ack),
    getExternalToolConfig: () => ({ ...externalToolPolicy.config(), enabled: externalToolPolicy.enabled() }),
    setExternalToolMode: async (mode, tools, enabled) => {
      const flipped = enabled !== externalToolPolicy.enabled();
      externalToolPolicy.set(mode, tools, enabled);
      return { restartedWorkers: flipped ? 1 : 0 };
    },
    loadedWorkerIds: () => ['a:owner-1on1'],
    hasBusyOrQueuedWorkers: () => busyOrQueued,
    reloadIdleWorkers: async () => { reloadCalls += 1; return { reloaded: 1, deferredBusy: 0 }; },
  };

  const webApp = express();
  webApp.use(express.json());
  registerWebRoutes(webApp, {
    log: () => {},
    port: 0,
    ownerUpn: 'owner@contoso.com',
    ownerAadId,
    botAppId,
    configPaths,
    conversations,
    users,
    mainOverrides,
    orchestrator,
    schedules: { list: () => [] },
    events,
  });
  const server = await new Promise((resolve) => {
    const s = webApp.listen(0, '127.0.0.1', () => resolve(s));
  });
  const base = `http://127.0.0.1:${server.address().port}`;

  try {
    // 1. Preview returns live status + snapshotDigest + sharedWorkiqExplicitCount=2
    const previewRes = await fetch(`${base}/api/twin/settings/presets`);
    assert.equal(previewRes.status, 200);
    const preview = await previewRes.json();
    assert.equal(preview.ownerPersonalObserved, true);
    assert.equal(preview.sharedWorkiqExplicitCount, 2);

    // 2. Cross-site POST is blocked with 403
    const crossSiteRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'sec-fetch-site': 'cross-site' },
      body: JSON.stringify({ presetId: 'standard', expectedSnapshotDigest: preview.snapshotDigest }),
    });
    assert.equal(crossSiteRes.status, 403);

    // 3. Busy/queued workers block enabling external tool policy with 409 BEFORE any mutation
    busyOrQueued = true;
    const busyRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        presetId: 'standard',
        expectedSnapshotDigest: preview.snapshotDigest,
        acknowledgeMessageChecksCost: true,
      }),
    });
    assert.equal(busyRes.status, 409);
    const busyBody = await busyRes.json();
    assert.equal(busyBody.error, 'ACTIVE_TURNS_IN_PROGRESS');
    assert.equal(externalToolPolicy.enabled(), false, 'must not mutate externalToolPolicy when busy');
    assert.equal(msgProcessing, 'sequential', 'must not mutate sibling settings when rejected');

    // 4. Stale digest rejected with 409 STALE_PREVIEW
    busyOrQueued = false;
    const staleRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        presetId: 'standard',
        expectedSnapshotDigest: '0'.repeat(64),
        acknowledgeMessageChecksCost: true,
      }),
    });
    assert.equal(staleRes.status, 409);
    assert.equal((await staleRes.json()).error, 'STALE_PREVIEW');

    // 5. Apply Standard succeeds, persists to real SQLite + disk, preserves shared explicit opt-in & opt-out
    const stdRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        presetId: 'standard',
        expectedSnapshotDigest: preview.snapshotDigest,
        acknowledgeMessageChecksCost: true,
      }),
    });
    assert.equal(stdRes.status, 200);
    const stdBody = await stdRes.json();
    assert.equal(stdBody.status.alignment.matchedPresetId, 'standard');
    assert.equal(reloadCalls, 1);

    const overridesAfterStd = JSON.parse(readFileSync(configPaths.overridesPath, 'utf8'));
    assert.deepEqual(overridesAfterStd.autoEnabledBuiltinMcp ?? [], []);
    assert.equal(users.getAccessMode(), 'open');
    assert.equal(externalToolPolicy.enabled(), true);
    assert.equal(externalToolPolicy.config().mode, 'custom');
    assert.equal(mainOverrides.getAll('default').agentMode ?? 'autopilot', 'autopilot');
    assert.equal(mainOverrides.getAll('default').enableConfigDiscovery ?? true, true);
    assert.deepEqual(conversations.get('19:shared-optin@thread.v2').enabledBuiltinMcp, ['workiq'], 'shared opt-in preserved');
    assert.deepEqual(conversations.get('19:shared-optout@thread.tacv2').enabledBuiltinMcp, [], 'shared opt-out preserved');

    // 6. Apply Aggressive sets workiqDefault=true for NEW shared chats while STILL preserving explicit shared opt-out
    const aggRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        presetId: 'aggressive',
        expectedSnapshotDigest: stdBody.status.snapshotDigest,
        acknowledgeAggressiveRisk: true,
      }),
    });
    assert.equal(aggRes.status, 200);
    const aggBody = await aggRes.json();
    assert.equal(aggBody.status.alignment.matchedPresetId, 'aggressive');
    const overridesAfterAgg = JSON.parse(readFileSync(configPaths.overridesPath, 'utf8'));
    assert.deepEqual(overridesAfterAgg.autoEnabledBuiltinMcp, ['workiq']);
    assert.deepEqual(conversations.get('19:shared-optout@thread.tacv2').enabledBuiltinMcp, [], 'Aggressive must NOT overwrite explicit shared opt-out');
    assert.deepEqual(conversations.get('19:shared-optin@thread.v2').enabledBuiltinMcp, ['workiq']);

    // 7. Apply Strict disables Owner 1:1 WorkIQ + workiqDefault=false while STILL preserving explicit shared opt-in
    const strictRes = await fetch(`${base}/api/twin/settings/presets/apply`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({
        presetId: 'strict',
        expectedSnapshotDigest: aggBody.status.snapshotDigest,
        acknowledgeMessageChecksCost: true,
      }),
    });
    assert.equal(strictRes.status, 200);
    const strictBody = await strictRes.json();
    assert.equal(strictBody.status.alignment.matchedPresetId, 'strict');
    assert.equal(users.getAccessMode(), 'allowlist');
    assert.equal(externalToolPolicy.config().mode, 'none');
    assert.deepEqual(conversations.getEffective('a:owner-1on1').enabledBuiltinMcp, [], 'Owner 1:1 WorkIQ disabled in Strict');
    assert.deepEqual(conversations.getEffective('19:shared-optin@thread.v2').enabledBuiltinMcp, ['workiq'], 'Strict must NOT erase explicit shared opt-in');
    assert.deepEqual(conversations.getEffective('19:shared-optout@thread.tacv2;messageid=100').enabledBuiltinMcp, [], 'Explicit shared opt-out stays off');
  } finally {
    await new Promise((resolve) => server.close(resolve));
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('unsupported legacy Reviewer model rejects before any mutation without silent replacement (P1)', async () => {
  const { host, state, calls } = createFakeHost({
    messageChecks: {
      mode: 'off',
      reviewerModel: 'legacy-unsupported-model',
      reviewerModelUnsupported: true,
    },
  });
  const status = computeSettingsPresetsStatus(host);
  const standard = status.presets.find((p) => p.id === 'standard');
  assert.equal(standard.unsupportedReviewerModel, 'legacy-unsupported-model');

  await assert.rejects(
    () => applySettingsPreset(host, {
      presetId: 'standard',
      expectedSnapshotDigest: status.snapshotDigest,
      acknowledgeMessageChecksCost: true,
    }),
    (err) => err instanceof SettingsPresetConflictError && err.code === 'UNSUPPORTED_REVIEWER_MODEL',
  );
  assert.equal(calls.length, 0, 'zero partial writes when saved Reviewer model is unsupported');
  assert.equal(state.messageChecks.reviewerModel, 'legacy-unsupported-model', 'never silently replaces saved model');
});

test('tool-gate flip holds admission lock before first awaited write so concurrent inbound delivery waits cleanly without cancellation (P0 #2)', async () => {
  const { SessionLifecycleCoordinator } = await import('../dist/agent/session-lifecycle.js');
  const lifecycle = new SessionLifecycleCoordinator();
  let releaseFirstWrite;
  const firstWriteStarted = new Promise((resolve) => {
    releaseFirstWrite = resolve;
  });
  let continueFirstWrite;
  const writeGate = new Promise((resolve) => {
    continueFirstWrite = resolve;
  });

  const order = [];
  const { host, state } = createFakeHost({
    externalToolConfig: { enabled: false, mode: 'all' },
    messageProcessing: 'sequential',
  });
  const origSetProcessing = host.setMessageProcessingMode;
  host.setMessageProcessingMode = async (mode) => {
    order.push('preset:write-start');
    releaseFirstWrite();
    await writeGate;
    await origSetProcessing(mode);
    order.push('preset:write-done');
  };
  const origSetTools = host.setExternalToolConfig;
  host.setExternalToolConfig = async (mode, tools, enabled, opts) => {
    assert.equal(opts?.underRuntimeLock, true, 'must execute under the already-held global runtime lock');
    lifecycle.assertAllLocked();
    order.push('preset:tool-gate-applied');
    return origSetTools(mode, tools, enabled, opts);
  };
  host.runWhileIdleForToolGate = async (action, onBusy) => (
    lifecycle.runAllExclusive(() => onBusy(), async () => {
      if (state.busyOrQueued) throw onBusy();
      return action();
    })
  );

  const preview = computeSettingsPresetsStatus(host);
  const applyPromise = applySettingsPreset(host, {
    presetId: 'standard',
    expectedSnapshotDigest: preview.snapshotDigest,
  });

  await firstWriteStarted;
  // Simulate an inbound delivery arriving mid-apply during the first awaited disk write
  const deliveryPromise = (async () => {
    order.push('delivery:arrived');
    await lifecycle.wait('19:shared@thread.v2');
    order.push(`delivery:admitted:toolGateEnabled=${state.externalToolConfig.enabled}`);
  })();

  await new Promise((resolve) => setTimeout(resolve, 20));
  assert.deepEqual(order, ['preset:write-start', 'delivery:arrived'], 'delivery must wait at lifecycle fence until tool-gate lock completes');

  continueFirstWrite();
  const res = await applyPromise;
  await deliveryPromise;

  assert.equal(res.ok, true);
  assert.equal(state.externalToolConfig.enabled, true);
  assert.deepEqual(order, [
    'preset:write-start',
    'delivery:arrived',
    'preset:write-done',
    'preset:tool-gate-applied',
    'delivery:admitted:toolGateEnabled=true',
  ]);
});

test('settings-presets.js binds modal to reviewed digest across delayed GET refresh and keeps Apply clickable after STALE_PREVIEW and busy-conflict retries (P0 #1 & P0 #3)', async () => {
  const { createSettingsPresetsSection } = await import('../src/web/static/settings-presets.js');
  const oldDocument = globalThis.document, oldNode = globalThis.Node, oldWindow = globalThis.window;

  class DomEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.children = [];
      this.childNodes = this.children;
      this.attributes = {};
      this.dataset = {};
      this.className = '';
      this.style = {};
      this.listeners = {};
      this.hidden = false;
      this.disabled = false;
      this.checked = false;
      this.textContent = '';
      this.open = false;
    }
    setAttribute(k, v) {
      this.attributes[k] = String(v);
      if (k === 'class') this.className = String(v);
      if (k === 'id') this.id = String(v);
      if (k.startsWith('data-')) this.dataset[k.slice(5).replace(/-([a-z])/g, (_, c) => c.toUpperCase())] = String(v);
    }
    getAttribute(k) { return this.attributes[k] ?? null; }
    removeAttribute(k) { delete this.attributes[k]; }
    appendChild(c) { this.children.push(c); c.parentElement = this; return c; }
    append(...cs) { cs.forEach((c) => c && this.appendChild(c)); }
    replaceChildren(...cs) { this.children.length = 0; cs.forEach((c) => c && this.appendChild(c)); }
    addEventListener(type, fn) { (this.listeners[type] ||= []).push(fn); }
    click() {
      if (this.disabled) return;
      if (this.onclick) this.onclick({ preventDefault() {}, target: this });
      for (const fn of this.listeners.click || []) fn({ preventDefault() {}, target: this });
    }
    showModal() { this.open = true; }
    close() { this.open = false; if (this.onclose) this.onclose(); }
    remove() {
      const idx = this.parentElement?.children.indexOf(this) ?? -1;
      if (idx >= 0) this.parentElement.children.splice(idx, 1);
    }
    focus() {}
    querySelectorAll(pred) {
      const out = [];
      const walk = (n) => {
        for (const c of n.children || []) {
          if (typeof c === 'object') {
            if (pred(c)) out.push(c);
            walk(c);
          }
        }
      };
      walk(this);
      return out;
    }
  }

  const body = new DomEl('body');
  globalThis.Node = DomEl;
  globalThis.document = {
    body,
    createElement: (tag) => new DomEl(tag),
    createTextNode: (text) => ({ textContent: String(text) }),
  };
  globalThis.window = { location: { hash: '#/settings' } };

  try {
    const mkStatus = (digest, diffKeys) => ({
      snapshotDigest: digest,
      alignment: {
        status: diffKeys.length ? 'custom' : 'matched',
        matchedPresetId: diffKeys.length ? null : 'standard',
        closestPresetId: 'standard',
        overrideCount: diffKeys.length,
        overrides: diffKeys.map((k) => ({
          key: k, label: k, scope: 'Bot', currentValue: 'false', targetValue: 'true',
          currentLabel: 'Off', targetLabel: 'On', changed: true, activation: 'Next turn',
          requiresWorkerReload: false, settingHash: '#/settings',
        })),
      },
      ownerPersonalObserved: true,
      ownerPersonalScopeId: 'twin.personal.owner',
      sharedWorkiqExplicitCount: 0,
      unavailableFields: [],
      activeWorkersCount: 0,
      hasBusyOrQueuedWorkers: false,
      unchangedGuardrails: ['OS sandbox'],
      presets: [
        {
          id: 'standard', name: 'Standard / Balanced', shortName: 'Standard', subtitle: 'Balanced',
          badge: 'Recommended', highlights: ['Autopilot'], highRisk: false,
          diffCount: diffKeys.length,
          changes: diffKeys.map((k) => ({
            key: k, label: k, scope: 'Bot', currentValue: 'false', targetValue: 'true',
            currentLabel: 'Off', targetLabel: 'On', changed: true, activation: 'Next turn',
            requiresWorkerReload: false, settingHash: '#/settings',
          })),
          unchanged: [],
          requiresMessageChecksConsent: false,
          requiresAggressiveRiskConsent: false,
          requiresConfigDiscoveryNotice: false,
          restartsActiveWorkersOnToolGateFlip: false,
          unsupportedReviewerModel: null,
          workerReloadNeeded: false,
        },
      ],
    });

    const statusA = mkStatus('a'.repeat(64), ['messageEditing']);
    const statusB = mkStatus('b'.repeat(64), ['messageEditing', 'enableConfigDiscovery']);
    const statusMatched = mkStatus('c'.repeat(64), []);
    let getCount = 0;
    const posts = [];

    const panel = createSettingsPresetsSection({
      get: async () => (++getCount === 1 ? statusA : statusB),
      post: async (_url, payload) => {
        posts.push(payload);
        if (posts.length === 1) {
          const err = new Error('Settings changed since this preview was loaded.');
          err.body = { error: 'STALE_PREVIEW', status: statusB };
          throw err;
        }
        if (posts.length === 2) {
          const err = new Error('Cannot enable caller-based external tool permissions while replies are in progress or queued.');
          err.body = { error: 'ACTIVE_TURNS_IN_PROGRESS' };
          throw err;
        }
        return {
          ok: true, presetId: 'standard', appliedCount: 2, appliedFields: ['messageEditing', 'enableConfigDiscovery'],
          reloadedIdleWorkers: 0, deferredBusyWorkers: 0, restartedForToolGate: 0,
          status: statusMatched,
        };
      },
      showToast: () => {},
      onApplied: async () => {},
    });

    await new Promise((r) => setImmediate(r));
    // Open modal while viewing statusA (1 change)
    const openBtn = panel.element.querySelectorAll((n) => n.dataset?.presetAction === 'standard')[0];
    openBtn.click();
    // Delayed background GET resolves with statusB while modal A is still open
    await panel.refresh();
    // Click Apply inside modal A -> must send statusA's digest, NOT statusB's!
    const modal1Apply = body.querySelectorAll((n) => n.tagName === 'BUTTON' && n.className === 'primary')[0];
    assert.equal(modal1Apply.disabled, false);
    modal1Apply.click();
    await new Promise((r) => setImmediate(r));
    assert.equal(posts.length, 1);
    assert.equal(posts[0].expectedSnapshotDigest, statusA.snapshotDigest, 'modal must submit the digest it actually rendered');

    // STALE_PREVIEW automatically opened refreshed modal B with NO consent checkbox -> Apply button MUST be enabled!
    const modal2Apply = body.querySelectorAll((n) => n.tagName === 'BUTTON' && n.className === 'primary')[0];
    assert.ok(modal2Apply, 'refreshed modal must be open');
    assert.equal(modal2Apply.disabled, false, 'refreshed Apply button after STALE_PREVIEW must NOT stay stuck disabled');

    // Clicking Apply on modal B hits ACTIVE_TURNS_IN_PROGRESS -> modal stays open and Apply re-enables for retry!
    modal2Apply.click();
    await new Promise((r) => setImmediate(r));
    assert.equal(posts.length, 2);
    assert.equal(posts[1].expectedSnapshotDigest, statusB.snapshotDigest);
    assert.equal(modal2Apply.disabled, false, 'Apply button must re-enable after ACTIVE_TURNS_IN_PROGRESS for direct retry');

    // Retry succeeds without closing modal
    modal2Apply.click();
    await new Promise((r) => setImmediate(r));
    assert.equal(posts.length, 3);
    assert.equal(body.querySelectorAll((n) => n.tagName === 'DIALOG').length, 0, 'modal closes on successful retry');

    // Code-only STALE_PREVIEW (without err.body) refreshes via GET and shows toast when diffCount drops to 0.
    const toasts = [];
    let codeGetCount = 0;
    const codePanel = createSettingsPresetsSection({
      get: async () => (++codeGetCount === 1 ? statusA : statusMatched),
      post: async () => {
        const err = new Error('Conflict');
        err.status = 409;
        err.code = 'STALE_PREVIEW';
        throw err;
      },
      showToast: (msg) => { toasts.push(msg); },
      onApplied: async () => {},
    });
    await new Promise((r) => setImmediate(r));
    codePanel.element.querySelectorAll((n) => n.dataset?.presetAction === 'standard')[0].click();
    body.querySelectorAll((n) => n.tagName === 'BUTTON' && n.className === 'primary')[0].click();
    await new Promise((r) => setImmediate(r));
    assert.equal(codeGetCount, 2, 'code-only STALE_PREVIEW triggers GET refresh');
    assert.equal(body.querySelectorAll((n) => n.tagName === 'DIALOG').length, 0, 'modal closes when refreshed diffCount is 0');
    assert.ok(toasts.some((m) => m.includes('already matches Standard')), 'toast announces already-matched preset');
  } finally {
    globalThis.document = oldDocument;
    globalThis.Node = oldNode;
    globalThis.window = oldWindow;
  }
});

test('mountSettingsNavigation places optional presetsSection in Settings Overview while preserving Essential settings and collapsed More settings', () => {
  const oldDocument = globalThis.document, oldNode = globalThis.Node, oldElement = globalThis.Element, oldWindow = globalThis.window, oldMO = globalThis.MutationObserver, oldRO = globalThis.ResizeObserver, oldDP = globalThis.DOMParser;
  class FakeEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.children = [];
      this.childNodes = this.children;
      this.attributes = {};
      this.dataset = {};
      this.className = '';
      this.isConnected = true;
      this.style = { setProperty() {} };
      this.classList = {
        add: (...cls) => { this.className = [...new Set([...this.className.split(/\s+/).filter(Boolean), ...cls])].join(' '); },
        remove: (...cls) => { this.className = this.className.split(/\s+/).filter((c) => c && !cls.includes(c)).join(' '); },
        toggle: (cls, force) => {
          const next = force === undefined ? !this.classList.contains(cls) : Boolean(force);
          if (next) this.classList.add(cls); else this.classList.remove(cls);
        },
        contains: (cls) => this.className.split(/\s+/).includes(cls),
      };
      this.hidden = false;
      this.open = false;
      this.textContent = '';
    }
    setAttribute(k, v) { this.attributes[k] = String(v); if (k === 'class') this.className = String(v); if (k.startsWith('data-')) this.dataset[k.slice(5).replace(/-([a-z])/g, (_, c) => c.toUpperCase())] = String(v); }
    getAttribute(k) { return this.attributes[k] ?? null; }
    removeAttribute(k) { delete this.attributes[k]; }
    appendChild(c) { this.children.push(c); c.parentElement = this; return c; }
    append(...cs) { cs.forEach((c) => c && this.appendChild(c)); }
    prepend(...cs) { cs.reverse().forEach((c) => { if (c) { this.children.unshift(c); c.parentElement = this; } }); }
    replaceChildren(...cs) { this.children.length = 0; cs.forEach((c) => c && this.appendChild(c)); }
    addEventListener() {}
    removeEventListener() {}
    scrollIntoView() {}
    focus() {}
    getBoundingClientRect() { return { height: 0 }; }
    querySelectorAll(sel) {
      const out = [];
      const match = (n) => {
        if (!n || typeof n !== 'object') return false;
        if (sel === '[data-setting]') return Boolean(n.dataset?.setting);
        if (sel.startsWith('.')) return n.classList?.contains(sel.slice(1));
        return n.tagName === sel.toUpperCase();
      };
      const walk = (n) => { for (const c of n.children || []) { if (match(c)) out.push(c); walk(c); } };
      walk(this);
      return out;
    }
    querySelector(sel) {
      const parts = sel.split(',').map((s) => s.trim());
      const match = (n) => parts.some((p) => {
        if (p.startsWith('.')) return n.classList?.contains(p.slice(1));
        if (p.startsWith('[data-section="')) {
          const id = p.slice('[data-section="'.length, -2);
          return n.dataset?.section === id;
        }
        return n.tagName === p.toUpperCase();
      });
      const walk = (n) => { for (const c of n.children || []) { if (typeof c === 'object') { if (match(c)) return c; const r = walk(c); if (r) return r; } } return null; };
      return walk(this);
    }
  }
  globalThis.Node = FakeEl;
  globalThis.Element = FakeEl;
  globalThis.DOMParser = class {
    parseFromString() { return { documentElement: new FakeEl('svg') }; }
  };
  globalThis.document = {
    createElement: (tag) => new FakeEl(tag),
    createTextNode: (text) => ({ textContent: String(text) }),
    importNode: (node) => node,
    activeElement: null,
  };
  globalThis.MutationObserver = class { observe() {} disconnect() {} };
  globalThis.ResizeObserver = class { observe() {} disconnect() {} };
  globalThis.window = {
    location: { hash: '#/settings' },
    history: { replaceState() {} },
    matchMedia: () => ({ matches: false }),
    addEventListener() {},
    removeEventListener() {},
  };
  try {
    const page = new FakeEl('div');
    const h1 = new FakeEl('h1');
    const lede = new FakeEl('p');
    lede.className = 'settings-lede';
    page.append(h1, lede);
    for (const key of ['model', 'agent-mode', 'message-checks', 'bot', 'updates', 'workiq']) {
      const card = new FakeEl('details');
      card.dataset.setting = key;
      const summary = new FakeEl('summary');
      const title = new FakeEl('span');
      title.className = 'settings-title';
      summary.appendChild(title);
      card.appendChild(summary);
      page.appendChild(card);
    }
    const presetsEl = new FakeEl('section');
    presetsEl.className = 'settings-presets';
    mountSettingsNavigation(page, globalThis.window.location, globalThis.window.history, { presetsSection: presetsEl });

    const overview = page.querySelector('.settings-overview');
    const snapshotIdx = overview.children.findIndex((c) => c.classList?.contains('settings-snapshot'));
    const presetsIdx = overview.children.indexOf(presetsEl);
    assert.ok(snapshotIdx >= 0 && presetsIdx === snapshotIdx + 1, 'presets section mounts directly below Current configuration');
    assert.equal(page.querySelector('.settings-tasks').querySelectorAll('.settings-task').length, 5);
    assert.equal(page.querySelector('.settings-more').open, false);
  } finally {
    globalThis.document = oldDocument;
    globalThis.Node = oldNode;
    globalThis.Element = oldElement;
    globalThis.window = oldWindow;
    globalThis.MutationObserver = oldMO;
    globalThis.ResizeObserver = oldRO;
    globalThis.DOMParser = oldDP;
  }
});

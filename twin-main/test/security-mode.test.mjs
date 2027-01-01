// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import express from 'express';

import {
  applyMainOverrides,
  loadMainAgent,
  loadMainRuntimeDefaults,
} from '../dist/agent-files/index.js';
import { WORKIQ_MCP_ID } from '../dist/agent/builtin-mcp.js';
import { buildConsoleSettingsTools } from '../dist/agent/console-settings-tools.js';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import {
  GUARDRAIL_SETUP_ACTION,
  OWNER_TARGETED_CARDS_RELAY_CAP,
} from '../dist/agent/guardrail-setup-card.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import {
  OWNER_PERSONAL_SETUP_ACTION,
  OWNER_PERSONAL_SETUP_RELAY_CAP,
  buildOwnerPersonalSetupCard,
} from '../dist/agent/owner-personal-setup-card.js';
import { probeSandboxHostReadiness, resolveSandboxPolicy } from '../dist/agent/sandbox.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import {
  patchLocalOverridesMessageChecks,
  readLocalOverrides,
  resolveConfigPaths,
} from '../dist/config.js';
import { ConsoleSettings, ConsoleSettingsError } from '../dist/console-settings.js';
import { migrate, openDb } from '../dist/db.js';
import { InactiveConversations } from '../dist/inactive-conversations.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import {
  SANDBOX_MODE_OVERRIDE,
  SecurityLockedBySandboxError,
  SecurityModeBusyError,
  SecurityModeConsentError,
  isBotSandboxEnabled,
  isStrictSandboxOverride,
} from '../dist/security-mode.js';
import { SecurityModeService } from '../dist/security-mode-service.js';
import { TestChatEventsRepo } from '../dist/repo/test-chat-events.js';
import { TestChatsRepo } from '../dist/repo/test-chats.js';
import { TestChatRegistry } from '../dist/test-chats/registry.js';
import { registerWebRoutes } from '../dist/web/server.js';

const OWNER_OID = '11111111-1111-4111-8111-111111111111';
const BOT_APP_ID = '33333333-3333-4333-8333-333333333333';
const TENANT_ID = '55555555-5555-4555-8555-555555555555';
const SERVICE_URL = 'https://smba.trafficmanager.net/teams/';
const OWNER_1ON1_ID = 'a:owner-personal-1on1';
const SHARED_GROUP_ID = '19:shared-group@thread.v2';

function makeHarness(t, opts = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-security-mode-'));
  const paths = resolveConfigPaths(dir);
  const db = openDb(paths.dbPath);
  migrate(db);

  const conversations = new ConversationsRepo(db);
  conversations.setOwnerOid(OWNER_OID);
  const events = new EventsRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const externalToolPolicy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'));
  const messageChecks = new MessageChecks(
    events,
    opts.initialMessageChecks ?? {},
    undefined,
    async (cfg) => {
      if (opts.failMessageChecksPersist?.()) {
        throw new Error('simulated messageChecks disk write error');
      }
      await patchLocalOverridesMessageChecks(paths, cfg);
    },
    undefined,
    opts.defaultMessageChecksEnabled ?? (() => true),
  );
  t.after(async () => {
    await messageChecks.shutdown();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });
  const inactiveConversations = new InactiveConversations(conversations, events);
  const users = new GlobalUsersRepo(db);

  let busy = false;
  let sandboxFlipDisposes = 0;
  let idleReloads = 0;
  let testChatReloads = 0;
  let lastSandbox = opts.initialSandbox;

  const service = new SecurityModeService({
    paths,
    conversations,
    mainOverrides,
    externalToolPolicy,
    messageChecks,
    initialSandbox: opts.initialSandbox,
    runtime: opts.noRuntime ? undefined : {
      hasBusyOrQueuedWorkers: () => busy,
      runWhileIdle: async (action, onBusy) => {
        if (busy) throw onBusy();
        return action();
      },
      setExternalToolMode: async (mode, tools, enabled) => {
        if (opts.failExternalTools?.()) {
          throw new Error('simulated external-tool-policy write failure');
        }
        externalToolPolicy.set(mode, tools, enabled ?? true);
        return { restartedWorkers: 0 };
      },
      configureMessageChecks: async (config, ack, mcOpts) => {
        await messageChecks.configure(config, ack, false, mcOpts);
      },
      onSandboxChanged: (nextSandbox) => {
        lastSandbox = nextSandbox;
      },
      reloadIdleWorkers: async () => {
        idleReloads += 1;
        return { reloaded: 1 };
      },
      reloadIdleTestChats: async () => {
        testChatReloads += 1;
        return 1;
      },
      disposeCopilotClientOnSandboxFlip: async () => {
        sandboxFlipDisposes += 1;
      },
    },
  });

  const consoleSettings = new ConsoleSettings({
    botAppId: BOT_APP_ID,
    paths,
    conversations,
    runtime: {
      getSuggestedActionsMode: () => 'off',
      setSuggestedActionsMode: () => {},
      getMessageEditingEnabled: () => false,
      setMessageEditingEnabled: () => {},
      getCopilotSubagentTrackerMode: () => 'off',
      setCopilotSubagentTrackerMode: () => {},
      getMainAgentTrackerEnabled: () => false,
      setMainAgentTrackerEnabled: () => {},
      getProgressVisibility: () => 'owner',
      setProgressVisibility: () => {},
      getGlobalMessageProcessingMode: () => 'sequential',
      setGlobalMessageProcessingMode: () => {},
      getMonologueFilterMode: () => 'off',
      setMonologueFilterMode: () => {},
      getReactionAckMode: () => 'off',
      setReactionAckMode: () => {},
      getReactionAckEmoji: () => 'random',
      setReactionAckEmoji: () => {},
      getTwinPeerNetworkEnabled: () => false,
      getTwinPeerV2Enabled: () => false,
      getLocalHistoryEnabled: () => false,
      setLocalHistoryEnabled: () => {},
    },
    inactiveConversations,
    mainOverrides,
    securityModeService: service,
  });

  return {
    dir,
    paths,
    db,
    conversations,
    events,
    mainOverrides,
    externalToolPolicy,
    messageChecks,
    inactiveConversations,
    users,
    service,
    consoleSettings,
    setBusy: (v) => { busy = v; },
    getCounts: () => ({ sandboxFlipDisposes, idleReloads, testChatReloads, lastSandbox }),
  };
}

async function startWebApi(t, h) {
  const app = express();
  app.use(express.json());
  registerWebRoutes(app, {
    port: 0,
    configPaths: h.paths,
    conversations: h.conversations,
    events: h.events,
    users: h.users,
    mainOverrides: h.mainOverrides,
    inactiveConversations: h.inactiveConversations,
    consoleSettings: h.consoleSettings,
    securityModeService: h.service,
    botAppId: BOT_APP_ID,
    ownerAadId: OWNER_OID,
    ownerUpn: 'owner@contoso.com',
    log: () => {},
    orchestrator: {
      describe: () => ({ state: 'idle' }),
      getExternalToolConfig: () => ({ enabled: h.externalToolPolicy.enabled(), config: h.externalToolPolicy.config() }),
      setExternalToolMode: async (m, tools, enabled) => {
        h.externalToolPolicy.set(m, tools, enabled ?? true);
        return { restartedWorkers: 0 };
      },
      getMessageCheckStatus: () => ({ config: h.messageChecks.status() }),
      configureMessageChecks: (cfg, ack, daily, mcOpts) => h.messageChecks.configure(cfg, ack, daily, mcOpts),
      getMainAgentTrackerEnabled: () => false,
      getProgressVisibility: () => 'owner',
      getLocalHistoryEnabled: () => false,
      getSuggestedActionsMode: () => 'off',
      getMessageEditingEnabled: () => false,
      getCopilotSubagentTrackerMode: () => 'off',
      getGlobalMessageProcessingMode: () => 'sequential',
      getMonologueFilterMode: () => 'off',
      getReactionAckMode: () => 'off',
      getReactionAckEmoji: () => 'random',
      getTwinPeerNetworkEnabled: () => false,
      getTwinPeerV2Enabled: () => false,
      getWorkingHoursConfig: () => ({ config: { enabled: false, timeZone: 'UTC', days: [1, 2, 3, 4, 5], start: '09:00', end: '18:00', exceptions: [] } }),
      getRiskProtectionConfig: () => ({ enabled: true, threshold: 3 }),
      loadedWorkerIds: () => [],
      hasBusyOrQueuedWorkers: () => false,
    },
  });
  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;
  return {
    base,
    get: (path) => fetch(`${base}${path}`),
    post: (path, body) => fetch(`${base}${path}`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', 'sec-fetch-site': 'same-origin' },
      body: JSON.stringify(body),
    }),
    put: (path, body) => fetch(`${base}${path}`, {
      method: 'PUT',
      headers: { 'content-type': 'application/json', 'sec-fetch-site': 'same-origin' },
      body: JSON.stringify(body),
    }),
    patch: (path, body) => fetch(`${base}${path}`, {
      method: 'PATCH',
      headers: { 'content-type': 'application/json', 'sec-fetch-site': 'same-origin' },
      body: JSON.stringify(body),
    }),
  };
}

test('1. Fresh onboard initializes strict Sandbox + AI Reply Check (On + retry) using ONLY existing storage formats', async (t) => {
  const h = makeHarness(t);
  await h.service.initializeFreshOnboard();

  const status = h.service.getStatus();
  assert.equal(status.currentMode, 'sandbox');
  assert.equal(status.matchedModeId, 'sandbox');
  assert.equal(status.sandboxActive, true);
  assert.equal(status.effectiveExternalTools, 'none');
  assert.equal(status.effectiveAiReplyCheck, 'on-retry');

  const saved = await readLocalOverrides(h.paths, true);
  assert.deepEqual(saved?.sandbox, SANDBOX_MODE_OVERRIDE);
  assert.deepEqual(saved?.autoEnabledBuiltinMcp, []);
  assert.equal(Object.hasOwn(saved ?? {}, 'securityMode'), false, 'zero new top-level JSON keys');
  assert.equal(h.externalToolPolicy.enabled(), true);
  assert.equal(h.externalToolPolicy.config().mode, 'none');
});

test('2. Real HTTP API: Sandbox -> Recommended -> All-Up -> Sandbox transitions, 409 Sandbox lock, and 404 retired preset routes', async (t) => {
  const h = makeHarness(t, { initialSandbox: structuredClone(SANDBOX_MODE_OVERRIDE) });
  await h.service.initializeFreshOnboard();
  h.conversations.upsertOnActivity({
    id: SHARED_GROUP_ID,
    kind: 'groupChat',
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    displayNameHint: 'Team Chat',
  });
  h.conversations.upsertOnActivity({
    id: OWNER_1ON1_ID,
    kind: 'personal',
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    displayNameHint: 'Owner 1:1',
    isOwnerPersonal: true,
    personalIdentity: { tenantId: TENANT_ID, botAppId: BOT_APP_ID, userId: OWNER_OID },
  });

  const api = await startWebApi(t, h);

  // Retired preset routes return 404
  assert.equal((await api.get('/api/twin/settings/presets')).status, 404);
  assert.equal((await api.post('/api/twin/settings/presets/apply', { presetId: 'strict' })).status, 404);

  // Initial Sandbox status
  const initRes = await api.get('/api/twin/security-mode');
  assert.equal(initRes.status, 200);
  const initBody = await initRes.json();
  assert.equal(initBody.currentMode, 'sandbox');
  assert.equal(initBody.sandboxActive, true);

  // Conversation detail exposes sandboxLocked=true
  const convRes = await api.get(`/api/twin/conversations/${encodeURIComponent(SHARED_GROUP_ID)}`);
  assert.equal(convRes.status, 200);
  assert.equal((await convRes.json()).sandboxLocked, true);

  // Incompatible Console HTTP writes fail with 409 LOCKED_BY_SANDBOX
  const wqLock = await api.put('/api/twin/workiq/config', { enabled: true });
  assert.equal(wqLock.status, 409);
  assert.equal((await wqLock.json()).error, 'LOCKED_BY_SANDBOX');

  const convWqLock = await api.patch(`/api/twin/conversations/${encodeURIComponent(SHARED_GROUP_ID)}`, {
    enabledBuiltinMcp: [WORKIQ_MCP_ID],
  });
  assert.equal(convWqLock.status, 409);
  assert.equal((await convWqLock.json()).error, 'LOCKED_BY_SANDBOX');

  const ownerScopeId = h.conversations.configScopeId(OWNER_1ON1_ID);
  const connLock = await api.patch(`/api/twin/conversations/${encodeURIComponent(ownerScopeId)}`, {
    copilotConnectorsEnabled: true,
  });
  assert.equal(connLock.status, 409);
  assert.equal((await connLock.json()).error, 'LOCKED_BY_SANDBOX');

  const discLock = await api.put('/api/twin/agents/main/default/overrides', {
    overrides: { enableConfigDiscovery: true },
  });
  assert.equal(discLock.status, 409);
  assert.equal((await discLock.json()).error, 'LOCKED_BY_SANDBOX');

  // Switch Sandbox -> Recommended (writes explicit sandbox.enabled = false in OSS!)
  const recRes = await api.post('/api/twin/security-mode/apply', { modeId: 'recommended' });
  assert.equal(recRes.status, 200);
  const recBody = await recRes.json();
  assert.equal(recBody.modeId, 'recommended');
  assert.equal(recBody.status.sandboxActive, false);
  assert.equal(recBody.status.effectiveExternalTools, 'limited');
  assert.equal(recBody.status.effectiveAiReplyCheck, 'on-retry');
  assert.equal((await readLocalOverrides(h.paths, true))?.sandbox?.enabled, false);
  assert.equal(h.getCounts().sandboxFlipDisposes, 1, 'disposed shared Copilot client on Sandbox -> Recommended flip');

  // Conversation detail now reports sandboxLocked=false
  const convAfter = await (await api.get(`/api/twin/conversations/${encodeURIComponent(SHARED_GROUP_ID)}`)).json();
  assert.equal(convAfter.sandboxLocked, false);

  // Switch Recommended -> All-Up without consent fails 400 CONSENT_REQUIRED
  const allUpNoConsent = await api.post('/api/twin/security-mode/apply', { modeId: 'all-up' });
  assert.equal(allUpNoConsent.status, 400);
  assert.equal((await allUpNoConsent.json()).error, 'CONSENT_REQUIRED');

  // Switch Recommended -> All-Up with consent succeeds and enables shared WorkIQ while preserving Owner 1:1 opt-out
  h.conversations.setEnabledBuiltinMcp(OWNER_1ON1_ID, []);
  const allUpRes = await api.post('/api/twin/security-mode/apply', {
    modeId: 'all-up',
    acknowledgeAllUpRisk: true,
  });
  assert.equal(allUpRes.status, 200);
  const allUpBody = await allUpRes.json();
  assert.equal(allUpBody.modeId, 'all-up');
  assert.equal(allUpBody.status.effectiveExternalTools, 'all');
  assert.equal(allUpBody.status.effectiveAiReplyCheck, 'off');
  assert.equal(allUpBody.status.owner1on1Workiq, 'off', 'explicit Owner 1:1 [] opt-out preserved');
  assert.deepEqual(h.conversations.get(SHARED_GROUP_ID)?.enabledBuiltinMcp, ['workiq']);
  assert.deepEqual(h.conversations.getEffective(OWNER_1ON1_ID)?.enabledBuiltinMcp, []);
  assert.equal(h.getCounts().sandboxFlipDisposes, 1, 'no CLI dispose when Sandbox stayed off');

  // Switch All-Up -> Sandbox flips Sandbox back on and disposes CLI
  const backRes = await api.post('/api/twin/security-mode/apply', { modeId: 'sandbox' });
  assert.equal(backRes.status, 200);
  assert.equal((await backRes.json()).modeId, 'sandbox');
  assert.equal(h.getCounts().sandboxFlipDisposes, 2);
});

test('3. Idle-only busy gate returns 409 CONVERSATION_BUSY without mutating any store', async (t) => {
  const h = makeHarness(t, { initialSandbox: structuredClone(SANDBOX_MODE_OVERRIDE) });
  await h.service.initializeFreshOnboard();
  h.setBusy(true);

  await assert.rejects(
    () => h.service.applyMode({ modeId: 'recommended' }),
    (err) => err instanceof SecurityModeBusyError && err.code === 'CONVERSATION_BUSY' && err.httpStatus === 409,
  );
  assert.equal(h.service.getStatus().currentMode, 'sandbox');
  assert.equal(h.getCounts().sandboxFlipDisposes, 0);
});

test('4. Late persistence failure rolls back all stores atomically including SQLite WorkIQ rows and MessageChecks', async (t) => {
  let failExt = false;
  const h = makeHarness(t, {
    initialSandbox: structuredClone(SANDBOX_MODE_OVERRIDE),
    failExternalTools: () => failExt,
  });
  await h.service.initializeFreshOnboard();
  h.conversations.upsertOnActivity({
    id: SHARED_GROUP_ID,
    kind: 'groupChat',
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    displayNameHint: 'Team Chat',
  });
  await h.service.applyMode({ modeId: 'recommended' });
  assert.equal(h.service.getStatus().currentMode, 'recommended');

  failExt = true;
  await assert.rejects(
    () => h.service.applyMode({ modeId: 'all-up', acknowledgeAllUpRisk: true }),
    /simulated external-tool-policy write failure/,
  );

  assert.equal(h.service.getStatus().currentMode, 'recommended');
  assert.equal(h.service.getStatus().effectiveAiReplyCheck, 'on-retry');
  assert.equal(h.conversations.getAutoEnabledBuiltinMcp().includes(WORKIQ_MCP_ID), false);
  assert.equal((h.conversations.get(SHARED_GROUP_ID)?.enabledBuiltinMcp ?? []).includes(WORKIQ_MCP_ID), false);
});

test('5. Runtime Sandbox hard-lock in ConversationWorker disables browser-use and computer-use when sandboxed', async (t) => {
  const worker = new ConversationWorker({
    conversationId: 'conv-sandbox-lock',
    isOwnerPersonal: true,
    sandbox: resolveSandboxPolicy(SANDBOX_MODE_OVERRIDE),
    enableConfigDiscovery: false,
    copilotConnectorsEnabled: false,
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    tools: [],
  });
  t.after(() => worker.shutdown());

  const cfg = worker.buildSessionConfig();
  assert.equal(cfg.enableConfigDiscovery, false);
  assert.ok(cfg.mcp?.disabledServers?.includes('browser-use'));
  assert.ok(cfg.mcp?.disabledServers?.includes('computer-use'));
});

test('6. Host readiness probe distinguishes verified / partial / unavailable states', async () => {
  const noRpc = await probeSandboxHostReadiness(null);
  assert.equal(noRpc.state, 'unavailable');

  const unsupported = await probeSandboxHostReadiness({
    rpc: { sandbox: { getHostSupport: async () => ({ supported: false, reason: 'No container runtime', capabilities: [] }) } },
  });
  assert.equal(unsupported.state, 'unavailable');
  assert.match(unsupported.reason, /No container runtime/);

  const partial = await probeSandboxHostReadiness({
    rpc: {
      sandbox: {
        getHostSupport: async () => ({
          supported: true,
          capabilities: [
            { name: 'shell', supported: true },
            { name: 'filesystem_enumeration', supported: false, reason: 'unsupported' },
          ],
        }),
      },
    },
  });
  assert.equal(partial.state, 'partial');
  assert.equal(partial.missingCapabilities[0].name, 'filesystem_enumeration');

  const verified = await probeSandboxHostReadiness({
    rpc: {
      sandbox: {
        getHostSupport: async () => ({
          supported: true,
          capabilities: [
            { name: 'shell', supported: true },
            { name: 'filesystem_enumeration', supported: true },
          ],
        }),
      },
    },
  });
  assert.equal(verified.state, 'verified');
});

test('7. Inline custom apply supports direct edits, enforces 409 Sandbox lock & consent, and preserves advanced Sandbox rules', async (t) => {
  const customSandbox = {
    enabled: true,
    sandboxMcpServers: true,
    allowBypass: false,
    failIfUnavailable: false,
    userPolicy: {
      filesystem: { deniedPaths: ['/secret/path'] },
      network: { allowOutbound: false, allowLocalNetwork: false },
    },
    conversations: {
      [SHARED_GROUP_ID]: { enabled: false },
    },
  };
  const h = makeHarness(t, { initialSandbox: customSandbox });

  // Non-strict sandbox (failIfUnavailable: false) starts as Custom, not Sandbox
  assert.equal(isBotSandboxEnabled(customSandbox), true);
  assert.equal(isStrictSandboxOverride(customSandbox), false);
  assert.equal(h.service.getStatus().currentMode, 'custom');

  // Single effective scope: per-conversation Sandbox exception unlocks ONLY that conversation
  assert.equal(h.service.isBotSandboxActive(), true);
  assert.equal(h.service.isSpaceSandboxActive(SHARED_GROUP_ID), false);
  assert.equal(h.service.isSpaceSandboxActive(OWNER_1ON1_ID), true);

  // Attempting to enable Config Discovery while Sandbox stays true rejects with 409 LOCKED_BY_SANDBOX
  await assert.rejects(
    () => h.service.applyMode({
      custom: {
        sandbox: true,
        enableConfigDiscovery: true,
        sharedWorkiq: false,
        externalTools: 'none',
        aiReplyCheck: 'on-retry',
      },
    }),
    (err) => err instanceof SecurityLockedBySandboxError && err.code === 'LOCKED_BY_SANDBOX',
  );

  // Unrelated Custom edit keeping sandbox=true preserves advanced rules + per-conversation overrides verbatim
  await h.service.applyMode({
    custom: {
      sandbox: true,
      enableConfigDiscovery: false,
      sharedWorkiq: false,
      externalTools: 'limited',
      aiReplyCheck: 'on-retry',
    },
  });
  const savedAfterCustom = (await readLocalOverrides(h.paths, true))?.sandbox;
  assert.deepEqual(savedAfterCustom?.userPolicy?.filesystem?.deniedPaths, ['/secret/path']);
  assert.deepEqual(savedAfterCustom?.conversations, { [SHARED_GROUP_ID]: { enabled: false } });
  assert.equal(savedAfterCustom?.failIfUnavailable, false);

  // Explicit named Sandbox preset enforces strict failIfUnavailable: true while retaining filesystem & per-conversation rules
  const strictRes = await h.service.applyMode({ modeId: 'sandbox' });
  assert.equal(strictRes.modeId, 'sandbox');
  const savedStrict = (await readLocalOverrides(h.paths, true))?.sandbox;
  assert.equal(savedStrict?.failIfUnavailable, true);
  assert.deepEqual(savedStrict?.userPolicy?.filesystem?.deniedPaths, ['/secret/path']);
  assert.deepEqual(savedStrict?.conversations, { [SHARED_GROUP_ID]: { enabled: false } });

  // Repeat apply on already-matched mode is a true no-op
  const noopRes = await h.service.applyMode({ modeId: 'sandbox' });
  assert.equal(noopRes.reloadedWorkers, 0);
});

test('8. agents/main/default.md prompt/config split keeps default.md pure prompt while config/main-defaults.json supplies OSS runtime defaults', (t) => {
  const pkgRoot = join(import.meta.dirname, '..');
  const rawDefaultMd = readFileSync(join(pkgRoot, 'agents', 'main', 'default.md'), 'utf8');
  const fmMatch = rawDefaultMd.match(/^---\r?\n([\s\S]*?)\r?\n---/);
  assert.ok(fmMatch, 'default.md keeps minimal displayName frontmatter');
  assert.doesNotMatch(fmMatch[1], /^model:|^enableConfigDiscovery:|^agentMode:|^workspaceDir:/m);

  const defaults = loadMainRuntimeDefaults();
  assert.equal(defaults.agentMode, 'interactive');
  assert.equal(defaults.enableConfigDiscovery, false);
  assert.equal(defaults.workspaceDir, '~/TwinX');

  const loaded = loadMainAgent('default');
  assert.equal(loaded.frontmatter.agentMode, 'interactive');
  assert.equal(loaded.frontmatter.enableConfigDiscovery, false);

  // Malformed or non-object JSON surfaces file path & error; missing file returns {}
  const dir = mkdtempSync(join(tmpdir(), 'twinx-main-defaults-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  assert.deepEqual(loadMainRuntimeDefaults(join(dir, 'missing.json')), {});
  const badJson = join(dir, 'bad.json');
  writeFileSync(badJson, '{not-json', 'utf8');
  assert.throws(() => loadMainRuntimeDefaults(badJson), (err) => err instanceof Error && err.message.includes(badJson));
  const arrayJson = join(dir, 'array.json');
  writeFileSync(arrayJson, '[]', 'utf8');
  assert.throws(() => loadMainRuntimeDefaults(arrayJson), (err) => err instanceof Error && err.message.includes(arrayJson) && /expected a JSON object/i.test(err.message));
});

test('9. Teams Guardrail Setup Card and Owner 1:1 Setup Card respect active Sandbox on render and submit', async (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-sm-cards-'));
  const agentsDir = join(dir, 'agents');
  mkdirSync(join(agentsDir, 'main'), { recursive: true });
  mkdirSync(join(agentsDir, 'parts'), { recursive: true });
  writeFileSync(join(agentsDir, 'main', 'default.md'), '---\ndisplayName: Twin\n---\nYou are Twin.\n');

  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  conversations.setOwnerOid(OWNER_OID);
  const updatedCards = [];
  const relayStub = {
    isConnected: () => true,
    hasRelayCapability: () => true,
    sendActivity: async () => ({ messageId: 'm1' }),
    updateActivity: async (req) => ({ messageId: req.messageId }),
    deleteActivity: async () => ({}),
    reactActivity: async () => ({}),
    sendOwnerTargetedCard: async () => ({ messageId: 'card-1' }),
    updateOwnerTargetedCard: async (req) => { updatedCards.push(req); return { messageId: req.messageId }; },
    listPeers: async () => ({ ok: true, peers: [] }),
  };

  const orchestrator = new Orchestrator({
    agentsDir,
    ownerAadId: OWNER_OID,
    ownerUpn: 'owner@contoso.com',
    botAppId: BOT_APP_ID,
    tenantId: TENANT_ID,
    runtimeUrls: { localConsoleUrl: 'http://127.0.0.1:7321' },
    conversations,
    sessions: new SessionsRepo(db),
    events: new EventsRepo(db),
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members: new ConversationMembersRepo(db),
    users: new GlobalUsersRepo(db),
    mainOverrides: new MainAgentOverridesRepo(db),
    schedules: new SchedulesRepo(db),
    relay: relayStub,
    sandboxOverride: structuredClone(SANDBOX_MODE_OVERRIDE),
  });
  t.after(async () => {
    await orchestrator.shutdown();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });

  // Owner 1:1 setup card under Sandbox omits WorkIQ/Connectors and links to #/settings?section=security
  const card = buildOwnerPersonalSetupCard({
    scopeId: OWNER_1ON1_ID,
    deliveryConversationId: OWNER_1ON1_ID,
    botAppId: BOT_APP_ID,
    shownOptions: ['autopilot'],
    configDiscoveryEnabled: false,
    sandboxActive: true,
    consoleBaseUrl: 'http://127.0.0.1:7321',
  });
  const cardJson = JSON.stringify(card);
  assert.match(cardJson, /#\/settings\?section=security/);
  assert.doesNotMatch(cardJson, /#\/agents\/main\/default/);
  assert.match(cardJson, /OS Sandbox is active/);

  // Submitting stale Guardrail card with workiqAccess='on' under Sandbox does NOT enable WorkIQ
  conversations.upsertOnActivity({
    id: SHARED_GROUP_ID,
    kind: 'groupChat',
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    displayNameHint: 'Team Chat',
  });
  conversations.setGuardrailReviewState(SHARED_GROUP_ID, 'pending', JSON.stringify({
    cards: [{
      deliveryConversationId: SHARED_GROUP_ID,
      cardMessageId: 'card-g1',
      inPersonalChat: false,
      shownGuardrails: ['aiReplyCheck'],
      lang: 'en',
    }],
  }));
  const gRes = await orchestrator.handleGuardrailSetupCardAction({
    conversationId: SHARED_GROUP_ID,
    conversationType: 'groupChat',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: '29:owner-mri',
    botAppId: BOT_APP_ID,
    replyToId: 'card-g1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: SHARED_GROUP_ID,
      conversationId: SHARED_GROUP_ID,
      botAppId: BOT_APP_ID,
      workiqAccess: 'on',
    },
  });
  assert.equal(gRes.ok, true);
  assert.equal((conversations.get(SHARED_GROUP_ID)?.enabledBuiltinMcp ?? []).includes(WORKIQ_MCP_ID), false);
  assert.ok(gRes.applied.some((line) => /locked off while OS Sandbox is active/i.test(line)));

  // Submitting stale Owner 1:1 setup card with WorkIQ & Connectors under Sandbox does NOT enable either
  conversations.upsertOnActivity({
    id: OWNER_1ON1_ID,
    kind: 'personal',
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    displayNameHint: 'Owner 1:1',
    isOwnerPersonal: true,
    personalIdentity: { tenantId: TENANT_ID, botAppId: BOT_APP_ID, userId: OWNER_OID },
  });
  const ownerScopeId = conversations.configScopeId(OWNER_1ON1_ID);
  conversations.setOwnerPersonalSetupState(ownerScopeId, 'pending', JSON.stringify({
    cards: [{
      deliveryConversationId: OWNER_1ON1_ID,
      cardMessageId: 'card-p1',
      shownOptions: ['workiq', 'copilotConnectors'],
      lang: 'en',
    }],
  }));
  const pRes = await orchestrator.handleOwnerPersonalSetupCardAction({
    conversationId: OWNER_1ON1_ID,
    conversationType: 'personal',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: '29:owner-mri',
    botAppId: BOT_APP_ID,
    replyToId: 'card-p1',
    personalIdentity: { tenantId: TENANT_ID, botAppId: BOT_APP_ID, userId: OWNER_OID },
    value: {
      action: OWNER_PERSONAL_SETUP_ACTION,
      operation: 'apply',
      scopeId: ownerScopeId,
      conversationId: OWNER_1ON1_ID,
      botAppId: BOT_APP_ID,
      enableWorkiq: 'true',
      enableCopilotConnectors: 'true',
    },
  });
  assert.equal(pRes.ok, true);
  assert.equal((conversations.get(ownerScopeId)?.enabledBuiltinMcp ?? []).includes(WORKIQ_MCP_ID), false);
  assert.notEqual(conversations.get(ownerScopeId)?.copilotConnectorsEnabled, true);
});

test('10. Read-only /setting security-mode and twin_settings return effective values and reject mutations with READ_ONLY', async (t) => {
  const h = makeHarness(t, { initialSandbox: structuredClone(SANDBOX_MODE_OVERRIDE) });
  await h.service.initializeFreshOnboard();

  const readRes = await h.consoleSettings.read({ setting: 'security-mode' });
  assert.equal(readRes.configured.mode, 'sandbox');
  assert.equal(readRes.configured.sandboxActive, true);
  assert.equal(readRes.configured.externalTools, 'none');
  assert.equal(readRes.configured.aiReplyCheck, 'on-retry');

  assert.throws(
    () => h.consoleSettings.chatChange({ setting: 'security-mode', mode: 'recommended' }, {
      conversationId: OWNER_1ON1_ID,
      allowOtherScopes: true,
      ownerOid: OWNER_OID,
      sessionId: () => 'sess-1',
    }),
    (err) => err instanceof ConsoleSettingsError && err.code === 'READ_ONLY',
  );

  const [tool] = buildConsoleSettingsTools({
    conversationId: OWNER_1ON1_ID,
    personal: true,
    ownerAadId: OWNER_OID,
    sessionId: () => 'sess-1',
    actor: () => ({ aadId: OWNER_OID, source: 'teams', turnId: 'ev-1' }),
    settings: () => h.consoleSettings,
    canSet: () => true,
    canPropose: () => true,
  });
  const setOut = await tool.handler(
    { action: 'set', setting: 'security-mode', mode: 'recommended' },
    { sessionId: 'sess-1', toolCallId: 'tc-1' },
  );
  assert.equal(setOut.resultType, 'failure');
  assert.match(setOut.textResultForLlm, /READ_ONLY/);
});

test('11. TestChatRegistry.runWhileIdle rejects busy test chats and detaches idle test workers under global lock', async (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-sm-tc-'));
  const db = openDb(join(dir, 'twin.db'));
  t.after(() => {
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });
  migrate(db);
  const registry = new TestChatRegistry({
    testChats: new TestChatsRepo(db),
    testChatEvents: new TestChatEventsRepo(db),
    conversations: new ConversationsRepo(db),
    events: new EventsRepo(db),
    mainOverrides: new MainAgentOverridesRepo(db),
    schedules: new SchedulesRepo(db),
    ownerAadId: OWNER_OID,
    botAppId: BOT_APP_ID,
    dataDir: dir,
    log: () => {},
  });

  // Busy worker rejects runWhileIdle
  registry.workers.set('tc-busy', { worker: { isBusy: () => true, shutdownAndWait: async () => {} } });
  await assert.rejects(
    () => registry.runWhileIdle(async () => 'ok', () => new SecurityModeBusyError()),
    (err) => err instanceof SecurityModeBusyError,
  );

  // Idle worker is detached under global lock
  let shutdownCalled = false;
  registry.workers.clear();
  registry.workers.set('tc-idle', {
    worker: {
      isBusy: () => false,
      shutdownAndWait: async () => { shutdownCalled = true; },
    },
  });
  const detached = await registry.runWhileIdle(
    () => registry.detachIdleTestChatsUnderGlobalLock(),
    () => new SecurityModeBusyError(),
  );
  assert.equal(detached, 1);
  assert.equal(shutdownCalled, true);
  assert.equal(registry.workers.size, 0);
});

test('12. MessageChecks defaultedFromSecurityMode persists without fabricating costConsent across reload', async (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-sm-mc-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const events = new EventsRepo(db);
  let persisted = null;
  const mc = new MessageChecks(events, {}, undefined, async (cfg) => { persisted = cfg; }, undefined, () => false);
  await mc.configure({ mode: 'on', retryRejectedOutput: true }, false, false, { fromSecurityModeDefault: true });
  assert.equal(persisted?.defaultedFromSecurityMode, true);
  assert.equal(persisted?.costConsent, undefined);

  // Reopen from persisted JSON: stays active without requiring authorization consent
  const reopened = new MessageChecks(events, persisted, undefined, async () => {}, undefined, () => false);
  t.after(async () => {
    await mc.shutdown();
    await reopened.shutdown();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });
  const status = reopened.status();
  assert.equal(status.mode, 'on');
  assert.equal(status.retryRejectedOutput, true);
  assert.equal(status.defaultedFromSecurityMode, true);
  assert.equal(status.requiresAuthorizationConsent, undefined);
});

test('13. SecurityModeService.applyMode computes returned status after runWhileIdle releases locks', async (t) => {
  const h = makeHarness(t, { initialSandbox: structuredClone(SANDBOX_MODE_OVERRIDE), noRuntime: true });
  await h.service.initializeFreshOnboard();
  let lockHeld = false;
  h.service.setRuntimeHooks({
    hasBusyOrQueuedWorkers: () => lockHeld,
    runWhileIdle: async (action) => {
      lockHeld = true;
      try {
        return await action();
      } finally {
        lockHeld = false;
      }
    },
    setExternalToolMode: async (mode, tools, enabled) => {
      h.externalToolPolicy.set(mode, tools, enabled ?? true);
      return { restartedWorkers: 0 };
    },
    configureMessageChecks: async (cfg, ack, mcOpts) => h.messageChecks.configure(cfg, ack, false, mcOpts),
    onSandboxChanged: () => {},
    reloadIdleWorkers: async () => ({ reloaded: 0 }),
  });

  const res = await h.service.applyMode({ modeId: 'recommended' });
  assert.equal(res.modeId, 'recommended');
  assert.equal(res.status.hasBusyOrQueuedWorkers, false, 'returned status must reflect post-lock idle state');
  const noop = await h.service.applyMode({ modeId: 'recommended' });
  assert.equal(noop.status.hasBusyOrQueuedWorkers, false);
});

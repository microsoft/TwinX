// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { loadMainAgent } from '../dist/agent-files/index.js';
import { readLocalOverrides, resolveConfigPaths } from '../dist/config.js';
import {
  resolveSandboxPolicy,
  resolveSessionSandbox,
  SandboxUnavailableError,
  validateSandboxOverride,
} from '../dist/agent/sandbox.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { ExternalToolGate } from '../dist/agent/external-tool-gate.js';
import { createManagedSafeApproveAllHandler } from '../dist/agent/native-permissions.js';

function fakeSession(sessionId = 'sess-1') {
  return {
    sessionId,
    on: () => () => {},
    send: async () => 'msg-1',
    disconnect: async () => {},
    abort: async () => {},
    getMessages: async () => [],
  };
}

function makeWorker(client, extra = {}) {
  return new ConversationWorker({
    conversationId: 'conv-1',
    ownerAadId: '11111111-1111-4111-8111-111111111111',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    clientFactory: async () => client,
    onSessionId: () => {},
    onReply: async () => {},
    ...extra,
  });
}

test('sandbox defaults deny outbound and host-local access unless explicitly enabled', () => {
  const defaults = {
    config: {
      enabled: true,
      sandboxMcpServers: true,
      addCurrentWorkingDirectory: true,
      allowTempStorage: true,
      allowBypass: false,
      userPolicy: { network: { allowOutbound: false, allowLocalNetwork: false } },
    },
    failIfUnavailable: false,
  };
  assert.deepEqual(resolveSandboxPolicy(undefined), defaults);
  assert.deepEqual(resolveSandboxPolicy({ enabled: true }), defaults);
  const network = settings => resolveSandboxPolicy({ userPolicy: { network: settings } }).config.userPolicy.network;
  assert.deepEqual(network({ allowOutbound: true }), { allowOutbound: true, allowLocalNetwork: false });
  assert.deepEqual(network({ allowLocalNetwork: true }), { allowOutbound: false, allowLocalNetwork: true });
  assert.deepEqual(network({ allowedHosts: ['api.github.com'] }), {
    allowOutbound: false, allowLocalNetwork: false, allowedHosts: ['api.github.com'],
  });

  // Explicit opt-out passes { enabled: false }
  assert.deepEqual(resolveSandboxPolicy({ enabled: false }), {
    config: { enabled: false },
    failIfUnavailable: false,
  });
});

test('resolveSandboxPolicy layers global -> scope -> conversation overrides', async t => {
  const rawOverride = {
    enabled: true,
    failIfUnavailable: true,
    userPolicy: {
      filesystem: { readonlyPaths: ['/docs'], deniedPaths: ['/secrets'] },
      network: { allowOutbound: true, allowedHosts: ['api.github.com'] },
    },
    credentials: {
      envVars: { GH_TOKEN: { injectHosts: ['api.github.com'] } },
    },
    conversations: {
      '19:chan@thread.tacv2': {
        userPolicy: {
          filesystem: { readwritePaths: ['/workspace/chan'] },
          network: { allowLocalNetwork: true },
        },
      },
      '19:chan@thread.tacv2;messageid=999': {
        userPolicy: {
          filesystem: { readonlyPaths: ['/extra-thread-docs'] },
          network: { allowOutbound: false },
        },
      },
      'conv-disabled': {
        enabled: false,
      },
    },
  };
  const validated = validateSandboxOverride(rawOverride);
  assert.ok(validated);

  const scopeResolved = resolveSandboxPolicy(validated, {
    conversationId: '19:chan@thread.tacv2;messageid=123',
    scopeId: '19:chan@thread.tacv2',
  });
  assert.equal(scopeResolved?.failIfUnavailable, true);
  assert.deepEqual(scopeResolved?.config, {
    enabled: true,
    sandboxMcpServers: true,
    addCurrentWorkingDirectory: true,
    allowTempStorage: true,
    allowBypass: false,
    userPolicy: {
      filesystem: {
        readonlyPaths: ['/docs'],
        deniedPaths: ['/secrets'],
        readwritePaths: ['/workspace/chan'],
      },
      network: {
        allowOutbound: true,
        allowedHosts: ['api.github.com'],
        allowLocalNetwork: true,
      },
    },
    credentials: {
      envVars: { GH_TOKEN: { injectHosts: ['api.github.com'] } },
    },
  });

  const layeredThread = resolveSandboxPolicy(validated, {
    conversationId: '19:chan@thread.tacv2;messageid=999',
    scopeId: '19:chan@thread.tacv2',
  });
  assert.deepEqual(layeredThread?.config.userPolicy?.filesystem, {
    readonlyPaths: ['/extra-thread-docs'],
    deniedPaths: ['/secrets'],
    readwritePaths: ['/workspace/chan'],
  });
  assert.deepEqual(layeredThread?.config.userPolicy?.network, {
    allowOutbound: false,
    allowLocalNetwork: true,
    allowedHosts: ['api.github.com'],
  });
  assert.equal(layeredThread?.failIfUnavailable, true);

  const disabledConv = resolveSandboxPolicy(validated, {
    conversationId: 'conv-disabled',
  });
  assert.deepEqual(disabledConv, {
    config: { enabled: false },
    failIfUnavailable: false,
  });

  // Invalid sandbox schema fails validation strictly
  assert.throws(() => validateSandboxOverride({ enabled: 'yes' }));
  assert.throws(() => validateSandboxOverride({ unknownField: true }));

  // local-overrides.json allowlist accepts `sandbox`
  const root = mkdtempSync(join(tmpdir(), 'twin-sandbox-cfg-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const paths = resolveConfigPaths(root);
  writeFileSync(paths.overridesPath, JSON.stringify({ sandbox: { enabled: true, sandboxMcpServers: true } }), 'utf8');
  const loaded = await readLocalOverrides(paths, true);
  assert.deepEqual(loaded?.sandbox, { enabled: true, sandboxMcpServers: true });
});

test('ConversationWorker passes SandboxConfig on createSession and resumeSession only when given a policy', async t => {
  // A worker without a policy is distinct from the default policy supplied by the orchestrator.
  let probeCalls = 0;
  let capturedCreate = null;
  const defaultClient = {
    rpc: { sandbox: { getHostSupport: async () => { probeCalls++; return { supported: true, capabilities: [] }; } } },
    createSession: async cfg => { capturedCreate = cfg; return fakeSession('sess-default'); },
    resumeSession: async () => fakeSession('sess-default'),
  };
  const defaultWorker = makeWorker(defaultClient);
  t.after(() => defaultWorker.shutdownAndWait());
  await defaultWorker.warmUp();
  assert.equal(probeCalls, 0);
  assert.equal(capturedCreate.permissions.sandbox, undefined);

  // 2. Configured sandbox: passed on createSession AND re-supplied on resumeSession
  const policy = resolveSandboxPolicy({
    enabled: true,
    sandboxMcpServers: true,
    userPolicy: {
      filesystem: { deniedPaths: ['/etc/shadow'] },
      network: { allowOutbound: true, allowedHosts: ['registry.npmjs.org'] },
    },
  });
  let capturedResume = null;
  capturedCreate = null;
  const sandboxClient = {
    rpc: {
      sandbox: {
        getHostSupport: async () => {
          probeCalls++;
          return {
            supported: true,
            capabilities: [
              { name: 'shell', supported: true },
              { name: 'network', supported: true },
              { name: 'network_filtering', supported: true },
              { name: 'denied_paths', supported: true },
              { name: 'filesystem_enumeration', supported: true },
            ],
          };
        },
      },
    },
    createSession: async cfg => { capturedCreate = cfg; return fakeSession('sess-create'); },
    resumeSession: async (id, cfg) => { capturedResume = { id, cfg }; return fakeSession(id); },
  };

  const createWorker = makeWorker(sandboxClient, { sandbox: policy });
  t.after(() => createWorker.shutdownAndWait());
  await createWorker.warmUp();
  assert.equal(probeCalls, 1);
  assert.deepEqual(capturedCreate.permissions.sandbox, policy.config);

  const resumeWorker = makeWorker(sandboxClient, { sandbox: policy, resumeSessionId: 'sess-existing' });
  t.after(() => resumeWorker.shutdownAndWait());
  await resumeWorker.warmUp();
  assert.equal(probeCalls, 2);
  assert.equal(capturedResume.id, 'sess-existing');
  assert.deepEqual(capturedResume.cfg.permissions.sandbox, policy.config);
});

for (const [scenario, override, resumeSessionId] of [
  ['default create', undefined, undefined],
  ['non-strict resume', { enabled: true, failIfUnavailable: false }, 'sess-existing'],
  ['strict create', { enabled: true, failIfUnavailable: true }, undefined],
]) {
  test(`unsupported sandbox rejects the turn before ${scenario}`, async t => {
    const calls = [];
    const session = {
      ...fakeSession(),
      send: async () => { calls.push('send'); throw new Error('unexpected send'); },
    };
    const client = {
      rpc: { sandbox: { getHostSupport: async () => {
        calls.push('probe');
        return { supported: false, reason: 'private host diagnostic', capabilities: [] };
      } } },
      listModels: async () => { calls.push('models'); return []; },
      createSession: async () => { calls.push('create'); return session; },
      resumeSession: async () => { calls.push('resume'); return session; },
    };
    const done = Promise.withResolvers();
    const failures = [];
    const replies = [];
    const worker = makeWorker(client, {
      sandbox: resolveSandboxPolicy(override),
      resumeSessionId,
      ...(!resumeSessionId ? { model: 'test-model', reasoningEffort: 'medium' } : {}),
      onMessageFailed: (id, error) => failures.push({ id, error }),
      onReply: async (text, meta, delivery) => replies.push({ text, delivery }),
      onTurnEnd: done.resolve,
    });
    t.after(() => worker.shutdownAndWait());
    worker.pushUserTurn('hello', { originEventId: 'turn-1' });
    await done.promise;

    assert.deepEqual(calls, ['probe']);
    assert.equal(failures.length, 1);
    assert.equal(failures[0].id, 'turn-1');
    assert.ok(failures[0].error instanceof SandboxUnavailableError);
    assert.equal(failures[0].error.code, 'SANDBOX_UNAVAILABLE');
    assert.equal(replies.length, 1);
    assert.equal(replies[0].delivery.hostPreSessionFailure, true);
    assert.match(replies[0].text, /SANDBOX_UNAVAILABLE: .*does not support.*sandbox/i);
    assert.doesNotMatch(replies[0].text, /private host diagnostic|failIfUnavailable/);
  });
}

test('disabled sandbox skips the probe; inconclusive probes retain the configured policy unless strict', async () => {
  const disabled = resolveSandboxPolicy({ enabled: false });
  const throwingClient = { rpc: { sandbox: { getHostSupport: async () => { throw new Error('probe failed'); } } } };
  const warnings = [];
  const logger = { warn: msg => warnings.push(msg) };
  assert.deepEqual(await resolveSessionSandbox(throwingClient, disabled, logger), { enabled: false });
  assert.equal(warnings.length, 0);

  const policy = resolveSandboxPolicy(undefined);
  const strict = resolveSandboxPolicy({ failIfUnavailable: true });
  for (const client of [{}, throwingClient]) {
    assert.deepEqual(await resolveSessionSandbox(client, policy, logger), policy.config);
    await assert.rejects(resolveSessionSandbox(client, strict, logger), SandboxUnavailableError);
  }
  assert.equal(warnings.length, 2);
});

test('partial host capability gaps warn while keeping the sandbox enabled', async () => {
  const warnings = [];
  const fakeLogger = {
    info: () => {},
    warn: (msg, meta) => warnings.push({ msg, meta }),
    error: () => {},
    debug: () => {},
  };
  const partialClient = {
    rpc: {
      sandbox: {
        getHostSupport: async () => ({
          supported: true,
          capabilities: [
            { name: 'network', supported: false },
            { name: 'network_filtering', supported: false, reason: 'slirp4netns missing' },
          ],
        }),
      },
    },
  };
  await resolveSessionSandbox(partialClient, resolveSandboxPolicy(undefined), fakeLogger);
  assert.equal(warnings.length, 0);
  const netPolicy = resolveSandboxPolicy({
    enabled: true,
    userPolicy: { network: { allowOutbound: true, allowedHosts: ['example.com'] } },
  });
  const resolvedPartial = await resolveSessionSandbox(partialClient, netPolicy, fakeLogger);
  assert.equal(resolvedPartial?.enabled, true);
  assert.equal(warnings.length, 1);
  assert.deepEqual(warnings[0].meta.missingCapabilities.map(cap => cap.name), ['network', 'network_filtering']);
});

test('permission handlers never silently auto-approve requestSandboxBypass requests', async () => {
  const bypassRequest = { kind: 'shell', toolCallId: 'call-1', requestSandboxBypass: true };
  const promptBypass = { kind: 'shell', toolCallId: 'call-2' };
  const invocationWithPromptBypass = { sessionId: 'sess-1', promptRequest: { kind: 'commands', requestSandboxBypass: true } };

  // Default (allowBypass off): rejected by createManagedSafeApproveAllHandler
  const rejectHandler = createManagedSafeApproveAllHandler({ allowSandboxBypassApproval: () => false });
  assert.equal((await rejectHandler(bypassRequest, { sessionId: 'sess-1' })).kind, 'reject');
  assert.equal((await rejectHandler(promptBypass, invocationWithPromptBypass)).kind, 'reject');

  // With allowBypass + nativePermissions enabled: awaits explicit human review (no-result)
  const reviewHandler = createManagedSafeApproveAllHandler({ allowSandboxBypassApproval: () => true });
  assert.equal((await reviewHandler(bypassRequest, { sessionId: 'sess-1' })).kind, 'no-result');

  // ExternalToolGate also never auto-approves requestSandboxBypass, even when unrestricted
  const gate = new ExternalToolGate(() => true, undefined, undefined, () => true);
  assert.equal((await gate.permissionHandler({ allowSandboxBypassApproval: () => false })(bypassRequest, { sessionId: 'sess-1' })).kind, 'reject');
  assert.equal((await gate.permissionHandler({ allowSandboxBypassApproval: () => true })(bypassRequest, { sessionId: 'sess-1' })).kind, 'no-result');
});

test('resolveSandboxPolicy denies bot dataDir by default and preserves user deniedPaths', () => {
  const botDataDir = join(tmpdir(), 'twin-bot-data');
  const resolved = resolveSandboxPolicy(undefined, { dataDir: botDataDir });
  assert.deepEqual(resolved?.config.userPolicy?.filesystem?.deniedPaths, [botDataDir]);

  const withUserDenied = resolveSandboxPolicy(
    { userPolicy: { filesystem: { deniedPaths: ['/secrets', botDataDir] } } },
    { dataDir: botDataDir },
  );
  assert.deepEqual(withUserDenied?.config.userPolicy?.filesystem?.deniedPaths, ['/secrets', botDataDir]);
});

test('default main agent workspaceDir uses ~/TwinX instead of home root', () => {
  const def = loadMainAgent('default');
  assert.equal(def.frontmatter.workspaceDir, join(homedir(), 'TwinX'));
  assert.notEqual(def.frontmatter.workspaceDir, homedir());
});


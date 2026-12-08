import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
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

test('resolveSandboxPolicy defaults unset to enabled and layers global -> scope -> conversation overrides', async t => {
  // Unset default -> secure-by-default enabled with sandboxMcpServers
  assert.deepEqual(resolveSandboxPolicy(undefined), {
    config: {
      enabled: true,
      sandboxMcpServers: true,
      addCurrentWorkingDirectory: true,
      allowTempStorage: true,
      allowBypass: false,
    },
    failIfUnavailable: false,
  });

  // Explicit opt-out passes { enabled: false }
  assert.deepEqual(resolveSandboxPolicy({ enabled: false }), {
    config: { enabled: false },
    failIfUnavailable: false,
  });

  // Minimal opt-in fills secure SDK defaults (sandboxMcpServers, CWD/temp, allowBypass: false)
  assert.deepEqual(resolveSandboxPolicy({ enabled: true }), {
    config: {
      enabled: true,
      sandboxMcpServers: true,
      addCurrentWorkingDirectory: true,
      allowTempStorage: true,
      allowBypass: false,
    },
    failIfUnavailable: false,
  });

  // Global + channel-scope + thread overrides layer cleanly without dropping scope rules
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
          network: { allowLocalNetwork: false },
        },
      },
      '19:chan@thread.tacv2;messageid=999': {
        userPolicy: {
          filesystem: { readonlyPaths: ['/extra-thread-docs'] },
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
        allowLocalNetwork: false,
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
  assert.equal(layeredThread?.config.userPolicy?.network?.allowLocalNetwork, false);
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

test('ConversationWorker passes SandboxConfig on createSession and resumeSession, and leaves unset default untouched', async t => {
  // 1. Default (no sandbox override): permissions.sandbox is omitted and host support is not probed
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

test('unsupported host handling distinguishes failIfUnavailable fail-closed from documented warning fallback', async t => {
  const createCalls = [];
  const unsupportedClient = {
    rpc: {
      sandbox: {
        getHostSupport: async () => ({
          supported: false,
          reason: 'Bubblewrap (bwrap) is not installed on this host.',
          capabilities: [],
        }),
      },
    },
    createSession: async cfg => {
      createCalls.push(cfg);
      return fakeSession('sess-fallback');
    },
    resumeSession: async () => fakeSession('sess-fallback'),
  };

  // Fail-closed when failIfUnavailable: true
  const strictPolicy = resolveSandboxPolicy({ enabled: true, failIfUnavailable: true });
  const strictWorker = makeWorker(unsupportedClient, { sandbox: strictPolicy });
  t.after(() => strictWorker.shutdownAndWait());
  await assert.rejects(
    strictWorker.warmUp(),
    err => err instanceof SandboxUnavailableError
      && err.code === 'SANDBOX_UNAVAILABLE'
      && /bwrap/i.test(err.message),
  );
  assert.equal(createCalls.length, 0, 'fail-closed mode must not open an unsandboxed session');

  // Documented fallback when failIfUnavailable: false (default)
  const warnings = [];
  const fakeLogger = {
    info: () => {},
    warn: (msg, meta) => warnings.push({ msg, meta }),
    error: () => {},
    debug: () => {},
  };
  const fallbackPolicy = resolveSandboxPolicy({ enabled: true });
  const resolved = await resolveSessionSandbox(unsupportedClient, fallbackPolicy, fakeLogger);
  assert.deepEqual(resolved, { enabled: false });
  assert.equal(warnings.length, 1);
  assert.match(warnings[0].msg, /unsupported/i);
  assert.match(warnings[0].meta.reason, /bwrap/i);

  // Partial capability gap warns while keeping sandbox enabled
  warnings.length = 0;
  const partialClient = {
    rpc: {
      sandbox: {
        getHostSupport: async () => ({
          supported: true,
          capabilities: [
            { name: 'network_filtering', supported: false, reason: 'slirp4netns missing' },
          ],
        }),
      },
    },
  };
  const netPolicy = resolveSandboxPolicy({
    enabled: true,
    userPolicy: { network: { allowedHosts: ['example.com'] } },
  });
  const resolvedPartial = await resolveSessionSandbox(partialClient, netPolicy, fakeLogger);
  assert.equal(resolvedPartial?.enabled, true);
  assert.equal(warnings.length, 1);
  assert.equal(warnings[0].meta.missingCapabilities[0].name, 'network_filtering');

  // Missing getHostSupport RPC fails closed under failIfUnavailable: true
  await assert.rejects(
    resolveSessionSandbox({}, strictPolicy, fakeLogger),
    err => err instanceof SandboxUnavailableError && err.code === 'SANDBOX_UNAVAILABLE',
  );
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

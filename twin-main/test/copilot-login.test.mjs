// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import Database from 'better-sqlite3';
import { migrate } from '../dist/db.js';
import { TeamsCommands } from '../dist/teams-commands.js';
import { CopilotLoginCoordinator, parseLoginCommand } from '../dist/agent/copilot-login.js';
import { sessionErrorRecoveryHint } from '../dist/agent/worker.js';

const BOT = '00000000-0000-4000-8000-000000000101';
const TENANT = '22222222-2222-4222-8222-222222222222';
const OWNER = '11111111-2222-4333-8444-555555555555';
const OTHER = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';

test('parseLoginCommand admits explicit structured subcommands and rejects unsafe inputs', () => {
  assert.deepEqual(parseLoginCommand(''), { action: 'list' });
  assert.deepEqual(parseLoginCommand('  status  '), { action: 'list' });
  assert.deepEqual(parseLoginCommand('LIST'), { action: 'list' });
  assert.deepEqual(parseLoginCommand('github'), { action: 'login', kind: 'gitHub', host: 'https://github.com' });
  assert.deepEqual(parseLoginCommand('https://github.com/'), { action: 'login', kind: 'gitHub', host: 'https://github.com' });
  assert.deepEqual(parseLoginCommand('microsoft.ghe.com'), {
    action: 'login', kind: 'gitHubEnterpriseCloud', host: 'https://microsoft.ghe.com',
  });
  assert.deepEqual(parseLoginCommand('https://Microsoft.GHE.com/'), {
    action: 'login', kind: 'gitHubEnterpriseCloud', host: 'https://microsoft.ghe.com',
  });
  assert.deepEqual(parseLoginCommand('switch 2'), { action: 'switch', target: '2' });
  assert.deepEqual(parseLoginCommand('switch alice'), { action: 'switch', target: 'alice' });
  assert.deepEqual(parseLoginCommand('logout'), { action: 'logout', confirmed: false });
  assert.deepEqual(parseLoginCommand('logout confirm'), { action: 'logout', confirmed: true });
  assert.deepEqual(parseLoginCommand('cancel'), { action: 'cancel' });

  for (const invalid of [
    'localhost', '127.0.0.1', 'foo.local', 'http://microsoft.ghe.com',
    'https://microsoft.ghe.com/path', 'https://user@microsoft.ghe.com',
    'switch', 'switch 1 2', 'logout force', 'github extra', 'cancel now', 'not a host',
  ]) {
    assert.equal(parseLoginCommand(invalid), null, invalid);
  }
});

function createFakeLoginFixture(overrides = {}) {
  let sessionsOpened = 0;
  let sessionsClosed = 0;
  let authChanges = 0;
  const notifications = [];
  const switched = [];
  const canceled = [];
  const beginCalls = [];
  let logoutCalls = 0;
  let activeId = overrides.activeId ?? 'https://microsoft.ghe.com:alice-ghe';
  let accounts = overrides.accounts ?? [
    {
      accountId: 'https://microsoft.ghe.com:alice-ghe',
      host: 'https://microsoft.ghe.com',
      login: 'alice-ghe',
      label: 'alice-ghe — GitHub Enterprise Cloud (https://microsoft.ghe.com)',
      kind: 'gitHubEnterpriseCloud',
      supportsInference: true,
      health: 'available',
    },
    {
      accountId: 'https://github.com:alice',
      host: 'https://github.com',
      login: 'alice',
      label: 'alice — GitHub.com',
      kind: 'gitHub',
      authSource: 'gh',
      supportsInference: true,
      health: 'available',
    },
    {
      accountId: 'entra:alice',
      host: 'https://login.microsoftonline.com',
      login: 'alice@contoso.com',
      label: 'alice@contoso.com — Microsoft Entra',
      kind: 'entra',
      supportsInference: false,
      health: 'unavailable',
      statusMessage: 'Sign-in identity; choose a linked account',
    },
  ];

  const beginImpl = overrides.begin ?? (async (params) => {
    beginCalls.push(params);
    return { flowId: params.kind === 'gitHubEnterpriseCloud' ? 'flow-ghe' : 'flow-gh' };
  });

  const advanceCounts = new Map();
  const advanceImpl = overrides.advance ?? (async ({ flowId }) => {
    const count = (advanceCounts.get(flowId) ?? 0) + 1;
    advanceCounts.set(flowId, count);
    if (count === 1) {
      if (flowId === 'flow-ghe') {
        const host = beginCalls.find(c => c.kind === 'gitHubEnterpriseCloud')?.host ?? 'https://microsoft.ghe.com';
        return {
          kind: 'device-code',
          userCode: 'GHEC-9999',
          verificationUri: `${host}/login/device`,
          expiresIn: 900,
          interval: 5,
        };
      }
      return {
        kind: 'device-code',
        userCode: 'ABCD-1234',
        verificationUri: 'https://github.com/login/device',
        expiresIn: 900,
        interval: 5,
      };
    }
    const host = flowId === 'flow-ghe' ? 'https://microsoft.ghe.com' : 'https://github.com';
    return {
      kind: 'completed',
      account: {
        accountId: `${host}:new-user`,
        login: 'new-user',
        host,
        kind: flowId === 'flow-ghe' ? 'gitHubEnterpriseCloud' : 'gitHub',
        supportsInference: true,
        health: 'available',
      },
    };
  });

  const client = {
    createSession: async () => {
      sessionsOpened++;
      return {
        disconnect: async () => { sessionsClosed++; },
        rpc: {
          account: {
            getActive: async () => overrides.activeAccount !== undefined
              ? overrides.activeAccount
              : (accounts.find(a => a.accountId === activeId) ?? null),
            setActive: async ({ accountId }) => {
              switched.push(accountId);
              activeId = accountId;
            },
            logout: async () => {
              logoutCalls++;
              accounts = accounts.filter(a => a.accountId !== activeId);
              activeId = null;
            },
          },
        },
      };
    },
    rpc: {
      account: {
        list: async () => accounts,
        authenticate: {
          begin: beginImpl,
          advance: advanceImpl,
          cancel: async ({ flowId }) => { canceled.push(flowId); },
        },
      },
    },
  };

  const coordinator = new CopilotLoginCoordinator({
    getClient: async () => client,
    workingDirectory: () => process.cwd(),
    onAuthChanged: () => { authChanges++; },
    onNotify: async (conversationId, text) => { notifications.push({ conversationId, text }); },
    canNotify: overrides.canNotify,
  });

  return {
    coordinator,
    stats: () => ({ sessionsOpened, sessionsClosed, authChanges, notifications, switched, canceled, beginCalls, logoutCalls }),
  };
}

test('list and switch accounts by number or login, refusing non-switchable entries', async () => {
  const f = createFakeLoginFixture();
  const listed = await f.coordinator.execute('a:owner-1on1', '');
  assert.equal(listed.ok, true);
  assert.match(listed.text, /alice-ghe/);
  assert.match(listed.text, /2\. \*\*alice — GitHub\.com\*\* \(switchable, via gh\)/);

  const switched = await f.coordinator.execute('a:owner-1on1', 'switch 2');
  assert.equal(switched.ok, true);
  assert.deepEqual(f.stats().switched, ['https://github.com:alice']);
  assert.equal(f.stats().authChanges, 1);

  const nonSwitchable = await f.coordinator.execute('a:owner-1on1', 'switch 3');
  assert.equal(nonSwitchable.ok, false);
  assert.match(nonSwitchable.text, /twin login/);

  const already = await f.coordinator.execute('a:owner-1on1', 'switch alice');
  assert.equal(already.ok, true);
  assert.match(already.text, /Already using/);
  assert.equal(f.stats().sessionsOpened, f.stats().sessionsClosed);
});

test('GitHub device-code login replies immediately, blocks overlap, activates account, and notifies on completion', async () => {
  let resolvePoll;
  let calls = 0;
  const f = createFakeLoginFixture({
    advance: () => {
      calls++;
      if (calls === 1) {
        return Promise.resolve({
          kind: 'device-code',
          userCode: 'ABCD-1234',
          verificationUri: 'https://github.com/login/device',
          expiresIn: 900,
          interval: 5,
        });
      }
      return new Promise(resolve => { resolvePoll = resolve; });
    },
  });

  const start = await f.coordinator.execute('a:owner-1on1', 'github');
  assert.equal(start.ok, true);
  assert.match(start.text, /https:\/\/github\.com\/login\/device/);
  assert.match(start.text, /`ABCD-1234`/);

  const overlap = await f.coordinator.execute('a:owner-1on1', 'github');
  assert.equal(overlap.ok, false);
  assert.match(overlap.text, /already in progress/);

  resolvePoll({
    kind: 'completed',
    account: { accountId: 'https://github.com:octocat', login: 'octocat', host: 'https://github.com', kind: 'gitHub' },
  });
  await new Promise(resolve => setImmediate(resolve));
  await new Promise(resolve => setImmediate(resolve));

  const s = f.stats();
  assert.deepEqual(s.switched, ['https://github.com:octocat']);
  assert.equal(s.authChanges, 1);
  assert.equal(s.notifications.length, 1);
  assert.match(s.notifications[0].text, /octocat/);
  assert.equal(s.sessionsOpened, s.sessionsClosed);
});

test('GHEC login passes host in begin and /login cancel cleans up cleanly', async () => {
  let resolveWait;
  let calls = 0;
  const f = createFakeLoginFixture({
    advance: async () => {
      calls++;
      if (calls === 1) {
        return {
          kind: 'device-code',
          userCode: 'GHEC-7777',
          verificationUri: 'https://microsoft.ghe.com/login/device',
          expiresIn: 600,
          interval: 5,
        };
      }
      return new Promise(resolve => { resolveWait = resolve; });
    },
  });

  const start = await f.coordinator.execute('a:owner-1on1', 'microsoft.ghe.com');
  assert.equal(start.ok, true);
  assert.deepEqual(f.stats().beginCalls[0], {
    kind: 'gitHubEnterpriseCloud',
    host: 'https://microsoft.ghe.com',
    method: 'device-code',
  });
  assert.match(start.text, /https:\/\/microsoft\.ghe\.com\/login\/device/);
  assert.match(start.text, /`GHEC-7777`/);

  const cancel = await f.coordinator.execute('a:owner-1on1', 'cancel');
  assert.equal(cancel.ok, true);
  assert.deepEqual(f.stats().canceled, ['flow-ghe']);
  resolveWait({ kind: 'failed', reason: 'cancelled', message: 'canceled' });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(f.stats().notifications.length, 0);
  assert.equal(f.stats().sessionsOpened, f.stats().sessionsClosed);
});

test('plaintext-consent-required fails closed and instructs local twin login', async () => {
  let calls = 0;
  const f = createFakeLoginFixture({
    advance: async () => {
      calls++;
      if (calls === 1) {
        return {
          kind: 'device-code',
          userCode: 'ABCD-1234',
          verificationUri: 'https://github.com/login/device',
          expiresIn: 900,
          interval: 5,
        };
      }
      return { kind: 'plaintext-consent-required' };
    },
  });

  const start = await f.coordinator.execute('a:owner-1on1', 'github');
  assert.equal(start.ok, true);
  await new Promise(resolve => setImmediate(resolve));

  const s = f.stats();
  assert.equal(s.authChanges, 0);
  assert.deepEqual(s.canceled, ['flow-gh']);
  assert.match(s.notifications[0].text, /credential store is unavailable.*twin login/i);
  assert.equal(s.sessionsOpened, s.sessionsClosed);
});

test('logout requires explicit confirmation before removing credentials', async () => {
  const f = createFakeLoginFixture();
  const prompt = await f.coordinator.execute('a:owner-1on1', 'logout');
  assert.equal(prompt.ok, true);
  assert.equal(prompt.confirmationRequired, true);
  assert.equal(f.stats().logoutCalls, 0);

  const done = await f.coordinator.execute('a:owner-1on1', 'logout confirm');
  assert.equal(done.ok, true);
  assert.equal(f.stats().logoutCalls, 1);
  assert.equal(f.stats().authChanges, 1);
});

test('TeamsCommands admits /login on first-contact Owner 1:1 while preserving all guards', async t => {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  const calls = [];
  const service = new TeamsCommands({
    db,
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations: { getEffective: () => null },
    users: { getByStableId: () => null },
    run: async (...args) => { calls.push(args); return { ok: true, markdown: true, text: 'Signed in flow' }; },
  });

  const base = {
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER,
    conversationId: 'a:brand-new-1on1', activityId: 'act-1',
    command: '/login github', deadline: Date.now() + 120_000,
  };
  assert.equal((await service.handle({ ...base, actorOid: OTHER, activityId: 'act-other' })).ok, false);
  assert.equal((await service.handle({ ...base, conversationId: '19:channel@thread.tacv2;messageid=1', activityId: 'act-ch' })).ok, false);
  assert.equal(calls.length, 0);

  const ok = await service.handle(base);
  assert.equal(ok.ok, true);
  assert.equal(calls.length, 1);
  assert.equal(calls[0][1], 'login');
  assert.equal(calls[0][2], 'github');
  assert.equal(calls[0][3].actorOid, OWNER);
});

test('sessionErrorRecoveryHint surfaces /login guidance for unauthenticated Copilot errors only', () => {
  assert.match(
    sessionErrorRecoveryHint('This session is not signed in.', null, 'no_account'),
    /\/login.*twin login/,
  );
  assert.match(
    sessionErrorRecoveryHint('Execution failed: InvalidArg, No GitHub OAuth token or Copilot HMAC key provided', null),
    /\/login.*twin login/,
  );
  assert.equal(sessionErrorRecoveryHint('HTTP 503 service_unavailable', null), '');
});

test('/login quick actions bind saved accounts to login@host and reject stale pending tokens', async () => {
  const f = createFakeLoginFixture({
    activeId: 'https://github.com:current-user',
    accounts: [
      { accountId: 'https://github.com:alice', host: 'https://github.com', login: 'alice', kind: 'gitHub', supportsInference: true, health: 'available' },
      { accountId: 'https://github.com:current-user', host: 'https://github.com', login: 'current-user', kind: 'gitHub', supportsInference: true, health: 'available' },
    ],
  });

  const listed = await f.coordinator.execute('a:owner-1on1', '');
  const savedSwitch = listed.quickActions?.find(a => a.label === '/login switch alice');
  assert.equal(savedSwitch?.command, '/login switch alice@github.com');

  const stalePending = await f.coordinator.execute('a:owner-1on1', 'switch pending:flow-gh:pend-bob');
  assert.equal(stalePending.ok, false);
  assert.match(stalePending.text, /expired or is no longer active/i);
});

test('/login surfaces external gh/env active account absent from account.list() and allows warning-health switches', async () => {
  const f = createFakeLoginFixture({
    accounts: [
      {
        accountId: 'https://microsoft.ghe.com:bob-ghe',
        host: 'https://microsoft.ghe.com',
        login: 'bob-ghe',
        kind: 'gitHubEnterpriseCloud',
        supportsInference: true,
        health: 'warning',
      },
    ],
    activeAccount: {
      accountId: 'https://github.com:gh-user',
      host: 'https://github.com',
      login: 'gh-user',
      kind: 'gitHub',
      authSource: 'gh',
      supportsInference: true,
      health: 'available',
    },
  });

  const listed = await f.coordinator.execute('a:owner-1on1', '');
  assert.equal(listed.ok, true);
  assert.match(listed.text, /\*\*Copilot active account:\*\* gh-user/);
  assert.doesNotMatch(listed.text, /Not signed in/);
  assert.match(listed.text, /1\. \*\*gh-user \(https:\/\/github\.com\)\*\* \(active, via gh\)/);
  assert.match(listed.text, /2\. \*\*bob-ghe \(https:\/\/microsoft\.ghe\.com\)\*\* \(switchable\)/);
  assert.ok(listed.quickActions?.some(a => a.command === '/login logout'));

  const switched = await f.coordinator.execute('a:owner-1on1', 'switch 2');
  assert.equal(switched.ok, true);
  assert.deepEqual(f.stats().switched, ['https://microsoft.ghe.com:bob-ghe']);
});

test('concurrent /login starts are rejected and mid-start /login cancel cancels the remote flow', async () => {
  let resolveBegin;
  const f = createFakeLoginFixture({
    begin: () => new Promise(resolve => { resolveBegin = resolve; }),
  });

  const first = f.coordinator.execute('a:owner-1on1', 'github');
  const second = await f.coordinator.execute('a:owner-1on1', 'github');
  assert.equal(second.ok, false);
  assert.match(second.text, /already starting/i);

  const cancel = await f.coordinator.execute('a:owner-1on1', 'cancel');
  assert.equal(cancel.ok, true);

  resolveBegin({ flowId: 'flow-mid-cancel' });
  const firstRes = await first;
  assert.equal(firstRes.ok, true);
  assert.deepEqual(f.stats().canceled, ['flow-mid-cancel']);
});

test('unexpected non-terminal step cancels the remote authentication flow', async () => {
  let calls = 0;
  const f = createFakeLoginFixture({
    advance: async () => {
      calls++;
      if (calls === 1) {
        return {
          kind: 'device-code',
          userCode: 'ABCD-1234',
          verificationUri: 'https://github.com/login/device',
          expiresIn: 900,
          interval: 5,
        };
      }
      return { kind: 'open-url', url: 'https://github.com/login/oauth' };
    },
  });

  const start = await f.coordinator.execute('a:owner-1on1', 'github');
  assert.equal(start.ok, true);
  await new Promise(resolve => setImmediate(resolve));

  assert.deepEqual(f.stats().canceled, ['flow-gh']);
  assert.match(f.stats().notifications[0].text, /Unexpected login step: open-url/);
});


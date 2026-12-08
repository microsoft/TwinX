import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { ExternalToolGate, ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const OTHER = '22222222-2222-4222-8222-222222222222';
const PEER_BOT = '33333333-3333-4333-8333-333333333333';

test('ExternalToolPolicy defaults to secure-by-default enabled with mode=none for non-owners and peers', t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ext-policy-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const policy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'));
  assert.equal(policy.enabled(), true);
  assert.deepEqual(policy.config(), { mode: 'none' });
  assert.equal(policy.allCallersUnrestricted(), false);

  // Owner always has tool access; non-owners and peers default to mode=none.
  assert.equal(policy.allows({ actorAadId: OWNER, source: 'teams' }, OWNER, 'builtin:bash'), true);
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:bash'), false);
  assert.equal(policy.allows({ actorBotId: PEER_BOT, source: 'bot' }, OWNER, 'builtin:bash'), false);
  assert.deepEqual(policy.identity(OTHER).effective, { mode: 'none' });
  assert.deepEqual(policy.identity(`bot:${PEER_BOT}`).effective, { mode: 'none' });

  // Explicit per-identity override grants scoped access while preserving default for others.
  policy.setIdentity(OTHER, { mode: 'custom', tools: ['builtin:view'] });
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:view'), true);
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:bash'), false);
  assert.equal(policy.allows({ actorBotId: PEER_BOT, source: 'bot' }, OWNER, 'builtin:view'), false);
});

test('ExternalToolGate blocks high-risk local tools for non-owners under default policy and allows owner turns', async () => {
  const gate = new ExternalToolGate(
    () => false,
    undefined,
    undefined,
    () => false,
  );
  const perm = gate.permissionHandler();
  const denied = await perm({ kind: 'shell', toolCallId: 'c1', fullCommandText: 'whoami' }, { sessionId: 's1' });
  assert.equal(denied.kind, 'reject');

  const ownerGate = new ExternalToolGate(
    () => true,
    undefined,
    undefined,
    () => true,
  );
  const allowed = await ownerGate.permissionHandler()({ kind: 'shell', toolCallId: 'c2', fullCommandText: 'whoami' }, { sessionId: 's1' });
  assert.equal(allowed.kind, 'approve-once');
});

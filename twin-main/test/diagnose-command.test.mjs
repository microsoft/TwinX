// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { mkdtemp, writeFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import test from 'node:test';
import { buildDiagnoseTools } from '../dist/agent/diagnose-tools.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { readLocalOverrides } from '../dist/config.js';

test('legacy product feedback settings are ignored without changing reply review', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twinx-feedback-'));
  try {
    const overridesPath = join(dir, 'local-overrides.json');
    const messageChecks = { mode: 'on', costConsent: 'fork-authorization-retry-v1' };
    await writeFile(overridesPath, JSON.stringify({
      feedback: { enabled: true }, messageChecks,
    }));
    const overrides = await readLocalOverrides({ overridesPath }, true);
    assert.deepEqual(overrides, { messageChecks });
    assert.equal(new MessageChecks({}, overrides.messageChecks).enabled('conv-1'), true);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('diagnose prompt and skill enforce local-only read-only hygiene with zero external URLs or feedback instructions', () => {
  const partPath = new URL('../agents/parts/diagnose.md', import.meta.url);
  const skillPath = new URL('../agents/skills/twin-diagnose/SKILL.md', import.meta.url);

  for (const [label, fileUrl] of [['agents/parts/diagnose.md', partPath], ['agents/skills/twin-diagnose/SKILL.md', skillPath]]) {
    const content = readFileSync(fileUrl, 'utf8');
    assert.ok(content.trim().length > 0, `${label} must be non-empty`);
    assert.doesNotMatch(content, /https?:\/\//i, `${label} must not contain external URLs`);
    assert.doesNotMatch(content, /twin_feedback/i, `${label} must not reference twin_feedback`);
    assert.doesNotMatch(content, /github\.com|gh\s+issue|gh\s+pr/i, `${label} must not reference GitHub issues/PRs`);
    assert.doesNotMatch(content, /send\s+email|email\s+draft/i, `${label} must not reference email feedback`);
    assert.doesNotMatch(content, /external\s+website|do\s+not\s+visit|do\s+not\s+search\s+online/i,
      `${label} must not contain negative prohibition phrasing about external websites`);
  }
});

test('buildDiagnoseTools exposes only local read-only twin_diagnose without feedbackEnabled', async () => {
  const calls = [];
  const owner = '11111111-1111-4111-8111-111111111111';
  const tools = buildDiagnoseTools({
    conversationId: 'conv-1',
    ownerAadId: owner,
    actor: () => ({ aadId: owner, source: 'teams', turnId: 'turn-1' }),
    sessionId: () => 'sess-1',
    enabled: () => true,
    diagnose: async (instruction, authorize) => {
      authorize();
      calls.push(instruction);
      return 'diag-receipt-1';
    },
  });

  assert.deepEqual(tools.map(t => t.name), ['twin_diagnose']);
  const result = await tools[0].handler(
    { instruction: 'Inspect local logs for slow startup' },
    { toolName: 'twin_diagnose', toolCallId: 'tc-1', sessionId: 'sess-1' },
  );
  assert.equal(result.resultType, 'success');
  const payload = JSON.parse(result.textResultForLlm);
  assert.equal(payload.status, 'running');
  assert.equal(payload.nativeTask, 'diag-receipt-1');
  assert.equal('feedbackEnabled' in payload, false);
  assert.deepEqual(calls, ['Inspect local logs for slow startup']);
});

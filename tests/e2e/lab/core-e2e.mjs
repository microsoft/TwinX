// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { parseArgs } from 'node:util';
import {
  autopilot,
  interactive,
  mentionCommands,
  peerV1,
  peerV2,
  planCommand,
  principalRoles,
  settingsShortcuts,
  statusCommand,
} from './cases/core-cases.mjs';
import {
  ossAllowlistAccess,
  ossExternalToolPolicy,
  ossLocalDiagnose,
  ossTestChatAndNativeSubagent,
  ossWorkiqOptIn,
} from './cases/oss-cases.mjs';

const CASES = new Map([
  // 9 migrated core baseline cases
  ['autopilot', autopilot],
  ['interactive', interactive],
  ['status-command', statusCommand],
  ['mention-commands', mentionCommands],
  ['settings-shortcuts', settingsShortcuts],
  ['plan-command', planCommand],
  ['principal-roles', principalRoles],
  ['peer-v1', peerV1],
  ['peer-v2', peerV2],
  // 5 OSS-specific security & feature cases
  ['oss-allowlist-access', ossAllowlistAccess],
  ['oss-external-tool-policy', ossExternalToolPolicy],
  ['oss-local-diagnose', ossLocalDiagnose],
  ['oss-workiq-opt-in', ossWorkiqOptIn],
  ['oss-test-chat-and-native-subagent', ossTestChatAndNativeSubagent],
]);

const { values } = parseArgs({
  options: {
    case: { type: 'string', multiple: true },
    model: { type: 'string' },
    nonce: { type: 'string' },
    'timeout-ms': { type: 'string', default: '90000' },
  },
  strict: false,
});

const selected = values.case?.length ? values.case : [...CASES.keys()];
for (const name of selected) {
  assert.ok(CASES.has(name), `Unknown --case '${name}'. Available: ${[...CASES.keys()].join(', ')}`);
}
const timeoutMs = Number(values['timeout-ms']);
assert.ok(Number.isInteger(timeoutMs) && timeoutMs >= 5_000 && timeoutMs <= 600_000, 'Invalid --timeout-ms');

for (const name of selected) {
  test(name, { concurrency: false, timeout: timeoutMs + 60_000 }, async () => {
    await CASES.get(name)(name, {
      model: values.model,
      nonce: values.nonce,
      timeoutMs,
    });
  });
}

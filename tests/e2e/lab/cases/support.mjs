import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { consoleApi, queryDb } from '../../harness/lab.mjs';

export function textChallenge(nonce = randomUUID().slice(0, 8)) {
  return {
    nonce,
    expected: `TWINX-${[...nonce].reverse().join('')}`,
    text: `Without using any tools, reverse the characters of ${nonce}, prefix the result with TWINX-, and reply with only that exact final text.`,
  };
}

export async function setMode(bot, workspaceDir, model, mode) {
  const contextTier = /terra/i.test(model ?? '') ? 'default' : undefined;
  const setup = await consoleApi(bot, '/api/twin/agents/main/default/overrides', 'PUT', {
    overrides: {
      agentMode: mode,
      model,
      workspaceDir,
      ...(contextTier ? { contextTier } : {}),
    },
  });
  assert.equal(setup.effective.agentMode, mode);
  return setup;
}

export async function assertNativeMode(bot, conversationId, mode) {
  const rows = queryDb(bot, 'SELECT main_session_id AS sid FROM conversation_sessions WHERE conversation_id = ?', conversationId);
  assert.ok(rows.length > 0 && rows[0].sid, `Expected active session for ${conversationId}`);
  const clientLog = await readFile(bot.logPath, 'utf8');
  assert.ok(
    clientLog.split('\n').some((line) => line.includes('native session policy applied')
      && line.includes(rows[0].sid)
      && line.includes(`mode=${mode} `)),
    `Native SDK mode=${mode} not observed in ${bot.logPath} for session ${rows[0].sid}`,
  );
}

export function peerInstructions(targetName, selfName, taskText) {
  return `Use peer_network to find ${targetName}. Send one ordinary Peer message (not a tracked task) asking ${targetName} to do this task: ${taskText} Tell ${targetName} to reply exactly once, with its exact mention of ${selfName} and the result. After getting the reply, report the result here; do not mention ${targetName} again.`;
}

export function assertPeerExchange(teams, [a, b], expected) {
  for (const [sender, target] of [[a, b], [b, a]]) {
    assert.ok(
      teams.events.some((e) => e.event === 'peer-delivery.accepted'
        && e.senderBotId === sender.botAppId
        && e.targetBotId === target.botAppId),
      `Missing peer-delivery.accepted for ${sender.name} -> ${target.name}`,
    );
  }
  assert.ok(
    teams.messages.some((m) => !m.deleted && m.botId === b.botAppId && (m.activity?.text ?? '').includes(expected)),
    `Missing receiver (${b.name}) reply containing ${expected}`,
  );
}

export function pairedChildren(a, b, conversationId) {
  return queryDb(
    a,
    'SELECT id FROM conversations WHERE collaboration_parent_id = ? AND collaboration_peer_id = ?',
    conversationId,
    b.botAppId,
  );
}

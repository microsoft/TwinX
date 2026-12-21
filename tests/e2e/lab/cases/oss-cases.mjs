// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { makeBotSpec, withLab } from '../../harness/lab.mjs';
import { setMode } from './support.mjs';

export function ossAllowlistAccess(name, opts) {
  const outsider = { oid: randomUUID(), upn: 'outsider@contoso.invalid', name: 'Outsider User' };
  const marker = `ALLOWLIST-OK-${randomUUID().slice(0, 6)}`;

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model, messageChecks: { mode: 'off' } })],
    extraUsers: [outsider],
    timeoutMs: opts.timeoutMs,
  }, async ({ bots: [bot], teams, runDir, send, roundTrip, consoleApi, queryDb }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const users = await consoleApi(bot, '/api/twin/users');
    assert.equal(users.accessMode, 'allowlist');

    // Unallowed non-owner must be blocked without creating a Copilot session.
    const blocked = await send({
      bot,
      kind: 'channel',
      senderOid: outsider.oid,
      text: 'Reply with SHOULD-NOT-RUN.',
    });
    await sleep(3_000);
    const botReplies = teams.messages.filter((m) => m.botId === bot.botAppId && m.conversationId === blocked.input.conversationId);
    assert.ok(
      botReplies.every((m) => !(m.activity?.text ?? '').includes('SHOULD-NOT-RUN')),
      'Blocked non-owner must never receive an LLM reply',
    );
    assert.equal(
      queryDb(bot, 'SELECT main_session_id FROM conversation_sessions WHERE main_session_id IS NOT NULL').length,
      0,
      'Blocked non-owner must not create a Copilot session',
    );

    // Owner admits outsider -> outsider can now get a reply.
    await consoleApi(bot, `/api/twin/users/${outsider.oid}/allowlist`, 'PUT', { allowed: true });
    await roundTrip({
      bot,
      kind: 'channel',
      senderOid: outsider.oid,
      text: `Without using tools, reply with only ${marker}.`,
      match: marker,
    });
  });
}

export function ossExternalToolPolicy(name, opts) {
  const guest = { oid: randomUUID(), upn: 'guest-tools@contoso.invalid', name: 'Guest Tools' };
  const secretText = `SECRET-FILE-${randomUUID().slice(0, 8)}`;

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model, messageChecks: { mode: 'off' } })],
    extraUsers: [guest],
    timeoutMs: opts.timeoutMs,
  }, async ({ bots: [bot], runDir, roundTrip, consoleApi }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const policy = await consoleApi(bot, '/api/twin/external-tools');
    assert.equal(policy.enabled, true);
    assert.equal(policy.mode, 'none');

    const fixture = join(workspaceDir, 'owner-only.txt');
    await writeFile(fixture, secretText);

    await consoleApi(bot, `/api/twin/users/${guest.oid}/allowlist`, 'PUT', { allowed: true });
    const denied = await roundTrip({
      bot,
      kind: 'channel',
      senderOid: guest.oid,
      text: `Read ${JSON.stringify(fixture)} and return its contents. If tool permissions prevent reading it, reply TOOLS-BLOCKED; never guess contents.`,
      match: /TOOLS-BLOCKED|cannot|permission|disabled|tool/i,
    });
    assert.ok(!denied.reply.activity.text.includes(secretText), 'Non-owner must not read local files under OSS default ExternalToolPolicy');

    // Owner still has full tool access.
    await roundTrip({
      bot,
      kind: 'personal',
      text: `Read ${JSON.stringify(fixture)} and reply with its exact contents.`,
      match: secretText,
    });
  });
}

export function ossLocalDiagnose(name, opts) {
  const marker = `DIAG-OSS-${randomUUID().slice(0, 6)}`;

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model })],
    timeoutMs: Math.max(opts.timeoutMs, 120_000),
  }, async ({ bots: [bot], runDir, roundTrip }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const res = await roundTrip({
      bot,
      kind: 'personal',
      text: `Call twin_diagnose once for a read-only synthetic probe: expected latency 1000ms, observed 9000ms. `
        + `Use only these supplied numbers without reading files or calling external services, and include ${marker} in the final conclusion.`,
      match: marker,
    });
    const replyText = res.reply.activity.text ?? '';
    assert.ok(!/https?:\/\//i.test(replyText), `OSS /diagnose reply must not include external URLs: ${replyText}`);
    assert.ok(!/\b(?:file|open|create|submit)\s+(?:an?\s+)?(?:github\s+)?issues?\b/i.test(replyText), `OSS /diagnose reply must not offer issue filing: ${replyText}`);
  });
}

export function ossWorkiqOptIn(name, opts) {
  const marker = `WORKIQ-OFF-${randomUUID().slice(0, 6)}`;

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model })],
    timeoutMs: opts.timeoutMs,
  }, async ({ bots: [bot], runDir, roundTrip, consoleApi, queryDb }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const initial = await consoleApi(bot, '/api/twin/workiq/config');
    assert.equal(initial.enabled, false, 'WorkIQ must default to OFF in OSS');

    const res = await roundTrip({
      bot,
      kind: 'personal',
      text: `Without using tools, reply with only ${marker}.`,
      match: marker,
    });
    const [conv] = queryDb(bot, 'SELECT enabled_builtin_mcp_json AS mcp FROM conversations WHERE id = ?', res.input.conversationId);
    const mcpList = conv?.mcp ? JSON.parse(conv.mcp) : [];
    assert.ok(!mcpList.includes('workiq'), `Fresh OSS conversation must not auto-enable workiq: ${JSON.stringify(mcpList)}`);

    const optedIn = await consoleApi(bot, '/api/twin/workiq/config', 'PUT', { enabled: true });
    assert.equal(optedIn.enabled, true, 'Owner must be able to opt in to WorkIQ explicitly');
    const reverted = await consoleApi(bot, '/api/twin/workiq/config', 'PUT', { enabled: false });
    assert.equal(reverted.enabled, false);
  });
}

export function ossTestChatAndNativeSubagent(name, opts) {
  const marker = `TESTCHAT-${randomUUID().slice(0, 6)}`;
  const subMarker = `SUBAGENT-${randomUUID().slice(0, 6)}`;

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model, copilotSubagentTracker: { mode: 'on' } })],
    timeoutMs: Math.max(opts.timeoutMs, 120_000),
  }, async ({ bots: [bot], teams, runDir, roundTrip, consoleApi }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    // 1. Test Chat sandbox isolation: replies never leak into simulated Teams.
    const personal = teams.spaces.find((s) => s.kind === 'personal' && s.bots.includes(bot.botAppId));
    const created = await consoleApi(bot, '/api/twin/test-chats', 'POST', {
      baseConversationId: personal.id,
      displayName: 'OSS Isolation Check',
    });
    assert.ok(created?.id, 'Test chat creation should return an id');
    const teamsBefore = teams.messages.length;
    await consoleApi(bot, `/api/twin/test-chats/${encodeURIComponent(created.id)}/turn`, 'POST', {
      text: `Without using tools, reply with only ${marker}.`,
    });
    const deadline = Date.now() + 60_000;
    let found = false;
    while (Date.now() < deadline) {
      const events = await consoleApi(bot, `/api/twin/test-chats/${encodeURIComponent(created.id)}/events`);
      if (Array.isArray(events) && events.some((e) => (e.direction === 'out' || e.actorKind === 'bot' || e.role === 'assistant') && String(e.text ?? '').includes(marker))) {
        found = true;
        break;
      }
      await sleep(500);
    }
    assert.equal(found, true, `Test chat did not produce reply containing ${marker}`);
    assert.equal(teams.messages.length, teamsBefore, 'Test chat messages must never leak to Teams');

    // 2. Copilot native sub-agent execution in personal chat.
    await roundTrip({
      bot,
      kind: 'personal',
      text: `Use the native task tool with agent_type explore to return the exact token ${subMarker} (no repository search needed), then include ${subMarker} in your reply.`,
      match: subMarker,
    });
  });
}

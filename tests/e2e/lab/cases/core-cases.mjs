// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { makeBotSpec, withLab } from '../../harness/lab.mjs';
import {
  assertNativeMode,
  assertPeerExchange,
  pairedChildren,
  peerInstructions,
  setMode,
  textChallenge,
} from './support.mjs';

export function autopilot(name, opts) {
  const { text, expected } = textChallenge(opts.nonce);
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], runDir, roundTrip }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'autopilot');
    const result = await roundTrip({
      bot,
      kind: 'personal',
      text: `${text} Put that exact final text inside a user-visible <reply> block before marking the task complete.`,
      match: expected,
    });
    await assertNativeMode(bot, result.input.conversationId, 'autopilot');
  });
}

export function interactive(name, opts) {
  const { text, expected } = textChallenge(opts.nonce);
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], runDir, roundTrip }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');
    const result = await roundTrip({ bot, kind: 'personal', text, match: expected });
    await assertNativeMode(bot, result.input.conversationId, 'interactive');
    for (const mode of ['autopilot', 'interactive']) {
      const cmd = await roundTrip({
        bot,
        kind: 'personal',
        text: '/autopilot',
        command: true,
        match: `Current mode: ${mode}.`,
      });
      assert.equal(cmd.input.conversationId, result.input.conversationId);
      assert.equal(cmd.reply.privateTo, bot.ownerOid);
    }
  });
}

export function statusCommand(name, opts) {
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], teams, roundTrip, queryDb }) => {
    const result = await roundTrip({
      bot,
      kind: 'personal',
      text: '/status',
      command: true,
      match: 'Session: not started; worker: not loaded.',
    });
    assert.equal(result.reply.privateTo, bot.ownerOid);
    assert.match(result.reply.activity.text, /Idle.*queued: 0/s);
    assert.ok(teams.messages.filter((m) => m.botId === bot.botAppId).every((m) => m.privateTo === bot.ownerOid));
    assert.equal(
      queryDb(bot, 'SELECT main_session_id FROM conversation_sessions WHERE main_session_id IS NOT NULL').length,
      0,
      '/status must not create a Copilot session',
    );
  });
}

export function mentionCommands(name, opts) {
  const marker = `MENTION-${opts.nonce ?? randomUUID().slice(0, 8)}`;
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model, mentionCompose: { mode: 'ai' }, messageChecks: { mode: 'off' } })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], runDir, roundTrip, queryDb }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const source = await roundTrip({
      bot,
      kind: 'channel',
      text: `Reply with only ${marker} without using tools.`,
      match: marker,
    });
    const actions = source.reply.activity.suggestedActions?.actions ?? [];
    assert.ok(actions.some((a) => a.title === `@ ${bot.name}`), 'Channel reply should include bot mention shortcut');

    const eventsBefore = queryDb(bot, 'SELECT count(*) AS n FROM events')[0].n;
    for (const [text, match, command] of [
      ['/help', '**Twin**', false],
      ['/status', 'queued: 0', false],
      ['/setting list', 'suggested-actions', false],
      ['/unknown-cmd-xyz', 'Unsupported command', false],
      ['/status', 'queued: 0', true],
    ]) {
      const res = await roundTrip({ bot, kind: 'channel', rootId: source.input.id, text, command, match });
      assert.equal(res.reply.privateTo, bot.ownerOid);
      assert.equal(res.reply.conversationId, source.input.conversationId);
    }
    const eventsAfter = queryDb(bot, 'SELECT count(*) AS n FROM events')[0].n;
    assert.equal(eventsAfter, eventsBefore, 'Slash commands must not enter model event history');
  });
}

export function settingsShortcuts(name, opts) {
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], runDir, roundTrip }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const list = await roundTrip({ bot, kind: 'personal', text: '/setting list', command: true, match: 'working-hours' });
    assert.equal(list.reply.privateTo, bot.ownerOid);

    const getRes = await roundTrip({ bot, kind: 'personal', text: '/setting get suggested-actions', command: true, match: 'suggested-actions' });
    assert.equal(getRes.reply.privateTo, bot.ownerOid);

    const asked = await roundTrip({
      bot,
      kind: 'personal',
      text: 'Call twin_settings with action get and setting workiq-default, then report whether it is enabled or disabled.',
      match: /disabled|false|off/i,
    });
    assert.ok(asked.reply.activity.text.length > 0);
  });
}

export function planCommand(name, opts) {
  const original = `ORIGINAL-${randomUUID().slice(0, 8)}`;
  return withLab(name, { bots: [makeBotSpec(0, { model: opts.model, messageChecks: { mode: 'off' } })], timeoutMs: opts.timeoutMs }, async ({ bots: [bot], runDir, roundTrip }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    const file = join(workspaceDir, 'plan-sample.txt');
    await writeFile(file, original);

    const source = await roundTrip({
      bot,
      kind: 'channel',
      text: 'Reply PLAN-READY without using tools.',
      match: 'PLAN-READY',
    });
    const thread = { bot, kind: 'channel', rootId: source.input.id };

    const entered = await roundTrip({ ...thread, text: '/plan', command: true, match: 'Current mode: plan.' });
    assert.equal(entered.reply.privateTo, bot.ownerOid);

    const planned = await roundTrip({
      ...thread,
      text: `Read ${JSON.stringify(file)} and outline a brief plan to change it to REVISED. Do not modify the file; include its exact current text in your reply.`,
      match: original,
    });
    assert.ok(!planned.reply.privateTo);
    assert.equal(await readFile(file, 'utf8'), original, 'Plan mode must not modify the fixture');

    const exited = await roundTrip({ ...thread, text: '/plan', command: true, match: 'Current mode: interactive.' });
    assert.equal(exited.reply.privateTo, bot.ownerOid);
  });
}

export function principalRoles(name, opts) {
  const roleName = `Reviewer-${randomUUID().slice(0, 6)}`;
  const updatedRoleName = `Updated-${randomUUID().slice(0, 6)}`;
  const guest = { oid: randomUUID(), upn: 'guest-reviewer@contoso.invalid', name: 'Guest Reviewer' };

  return withLab(name, {
    bots: [makeBotSpec(0, { model: opts.model, messageChecks: { mode: 'off' } })],
    extraUsers: [guest],
    timeoutMs: opts.timeoutMs,
  }, async ({ bots: [bot], runDir, roundTrip, consoleApi, queryDb }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    await setMode(bot, workspaceDir, opts.model, 'interactive');

    // Admit non-owner explicitly because OSS defaults to allowlist.
    await consoleApi(bot, `/api/twin/users/${guest.oid}/allowlist`, 'PUT', { allowed: true });

    const roleCheck = 'Report only the current sender roleGuidance name from the current host TWIN-CTX. If absent, reply NO-CURRENT-ROLE. Do not recover a role from history.';
    const first = await roundTrip({ bot, kind: 'channel', senderOid: guest.oid, text: roleCheck, match: 'NO-CURRENT-ROLE' });
    const convId = first.input.conversationId;
    const getSession = () => queryDb(bot, 'SELECT main_session_id AS id FROM conversation_sessions WHERE conversation_id = ?', convId)[0]?.id;
    const initialSession = getSession();
    assert.ok(initialSession);

    const rolePath = `/api/twin/users/${guest.oid}/role`;
    await consoleApi(bot, rolePath, 'PUT', {
      role: { name: roleName, instructions: 'Report your role name when asked. No extra permissions granted.' },
    });
    await roundTrip({ bot, kind: 'channel', rootId: first.input.id, senderOid: guest.oid, text: roleCheck, match: roleName });

    await consoleApi(bot, rolePath, 'PUT', {
      role: { name: updatedRoleName, instructions: 'Report your updated role name when asked.' },
    });
    await roundTrip({ bot, kind: 'channel', rootId: first.input.id, senderOid: guest.oid, text: roleCheck, match: updatedRoleName });

    await consoleApi(bot, rolePath, 'PUT', { role: null });
    await roundTrip({ bot, kind: 'channel', rootId: first.input.id, senderOid: guest.oid, text: roleCheck, match: 'NO-CURRENT-ROLE' });

    assert.equal(getSession(), initialSession, 'Role assign/edit/remove must not restart the session');
  });
}

export function peerV1(name, opts) {
  const { text, expected } = textChallenge(opts.nonce);
  const peerOverrides = { model: opts.model, twinPeerNetwork: { enabled: true }, twinPeerV2: { enabled: false }, messageChecks: { mode: 'off' } };
  const bots = [
    makeBotSpec(0, peerOverrides, { displayName: 'TwinX Alpha' }),
    makeBotSpec(1, peerOverrides, { displayName: 'TwinX Beta' }),
  ];

  return withLab(name, { bots, enablePeer: true, timeoutMs: opts.timeoutMs }, async ({ bots: [a, b], teams, runDir, roundTrip, consoleApi }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    for (const bot of [a, b]) await setMode(bot, workspaceDir, opts.model, 'interactive');

    // Allow peer bot in each receiver's OSS allowlist.
    await consoleApi(b, `/api/twin/users/${encodeURIComponent(`bot:${a.botAppId}`)}/allowlist`, 'PUT', { allowed: true });
    await consoleApi(a, `/api/twin/users/${encodeURIComponent(`bot:${b.botAppId}`)}/allowlist`, 'PUT', { allowed: true });

    const res = await roundTrip({
      bot: a,
      kind: 'channel',
      text: peerInstructions('TwinX Beta', 'TwinX Alpha', text),
      match: expected,
    });
    assertPeerExchange(teams, [a, b], expected);
    assert.equal(pairedChildren(a, b, res.input.conversationId).length, 0, 'Peer 1.0 must not create a paired child');
  });
}

export function peerV2(name, opts) {
  const { text, expected } = textChallenge(opts.nonce);
  const bots = [
    makeBotSpec(0, { model: opts.model, twinPeerNetwork: { enabled: true }, twinPeerV2: { enabled: true }, messageChecks: { mode: 'off' } }, { displayName: 'TwinX Alpha' }),
    makeBotSpec(1, { model: opts.model, twinPeerNetwork: { enabled: true }, twinPeerV2: { enabled: false }, messageChecks: { mode: 'off' } }, { displayName: 'TwinX Beta' }),
  ];

  return withLab(name, { bots, enablePeer: true, timeoutMs: Math.max(opts.timeoutMs, 150_000) }, async ({ bots: [a, b], teams, runDir, roundTrip, consoleApi }) => {
    const workspaceDir = join(runDir, 'workspace');
    await mkdir(workspaceDir, { recursive: true });
    for (const bot of [a, b]) await setMode(bot, workspaceDir, opts.model, 'interactive');

    await consoleApi(b, `/api/twin/users/${encodeURIComponent(`bot:${a.botAppId}`)}/allowlist`, 'PUT', { allowed: true });
    await consoleApi(a, `/api/twin/users/${encodeURIComponent(`bot:${b.botAppId}`)}/allowlist`, 'PUT', { allowed: true });

    const childTask = `Use peer_network to find TwinX Beta's exact mention token. Post one normal reply in your collaboration thread starting with that token. Ask TwinX Beta to do this task: ${text} Ask TwinX Beta to reply exactly once with its exact mention of TwinX Alpha and the result. After TwinX Beta replies, send the result to your parent via send_session_message without mentioning TwinX Beta again.`;
    const prompt = `As owner I authorize a collaboration. Call native create_session once with name "${b.botAppId} | OSS calculation" and give the child this task: ${childTask} When the child sends you the result, post it here.`;

    const res = await roundTrip({ bot: a, kind: 'channel', text: prompt, match: expected });
    assertPeerExchange(teams, [a, b], expected);
    const children = pairedChildren(a, b, res.input.conversationId);
    assert.equal(children.length, 1, 'Peer 2.0 must create one paired collaboration child');
  });
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { setTimeout as sleep } from 'node:timers/promises';
import { isPidAlive, startLocalClient } from './local-client.mjs';
import { startLocalRelay } from './local-relay.mjs';
import { SimulatedTeams } from './simulated-teams.mjs';

export function makeBotSpec(index, overrides = {}, extra = {}) {
  const names = ['TwinX Alpha', 'TwinX Beta', 'TwinX Gamma'];
  const displayName = extra.displayName ?? names[index] ?? `TwinX Bot ${index + 1}`;
  const slug = displayName.toLowerCase().replace(/[^a-z0-9]+/g, '-');
  const tenantId = extra.tenantId ?? '11111111-1111-4111-8111-111111111111';
  const ownerOid = extra.ownerOid ?? randomUUID();
  return {
    freshOnboarding: Boolean(extra.freshOnboarding),
    config: {
      version: 1,
      botAppId: randomUUID(),
      displayName,
      ownerOid,
      ownerUpn: extra.ownerUpn ?? `${slug}-owner@contoso.invalid`,
      ownerDisplayName: extra.ownerDisplayName ?? `${displayName} Owner`,
      aadTenantId: tenantId,
      aadAudience: extra.aadAudience ?? '22222222-2222-4222-8222-222222222222',
      aadScope: extra.aadScope ?? `api://${extra.aadAudience ?? '22222222-2222-4222-8222-222222222222'}/twin.connect`,
      twinScope: 'twin.connect',
    },
    overrides,
  };
}

export async function consoleApi(bot, path, method = 'GET', body) {
  const url = new URL(path, bot.url);
  assert.equal(url.hostname, '127.0.0.1');
  const res = await fetch(url, {
    method,
    redirect: 'error',
    signal: AbortSignal.timeout(15_000),
    headers: {
      Origin: new URL(bot.url).origin,
      ...(body !== undefined ? { 'Content-Type': 'application/json' } : {}),
    },
    ...(body !== undefined ? { body: JSON.stringify(body) } : {}),
  });
  const text = await res.text();
  if (!res.ok) {
    throw new Error(`${method} ${path} failed: HTTP ${res.status} ${text}`);
  }
  return text ? JSON.parse(text) : null;
}

export function queryDb(bot, sql, ...params) {
  const db = new DatabaseSync(join(bot.data, 'twin.db'), { readOnly: true });
  try {
    return db.prepare(sql).all(...params);
  } finally {
    db.close();
  }
}

export async function waitForRelayConnected(bot, timeoutMs = 20_000) {
  const deadline = Date.now() + timeoutMs;
  let lastStatus;
  while (Date.now() < deadline) {
    lastStatus = await consoleApi(bot, '/api/status');
    if (lastStatus?.relayConnected === true) return lastStatus;
    await sleep(250);
  }
  assert.fail(`Bot ${bot.name} did not connect to local Relay within ${timeoutMs}ms; last status=${JSON.stringify(lastStatus)}`);
}

export async function withLab(name, options, run) {
  const {
    bots: botSpecs = [makeBotSpec(0)],
    enablePeer = false,
    channelCount = 1,
    extraUsers = [],
    timeoutMs = 120_000,
    keepTemp = false,
  } = options;

  const runDir = await mkdtemp(join(tmpdir(), `twinx-e2e-${name.replace(/[^a-z0-9_-]/gi, '-')}-`));
  const teams = new SimulatedTeams(botSpecs, { channelCount, extraUsers });
  let relay;
  const clients = [];
  const pids = [];
  const errors = [];
  let result;

  try {
    relay = await startLocalRelay(teams, botSpecs, runDir, { enablePeer });
    for (const spec of botSpecs) {
      const token = relay.tokens.get(spec.config.botAppId);
      const client = await startLocalClient(spec, runDir, relay.url, token);
      clients.push(client);
      if (client.pid) pids.push(client.pid);
    }
    await Promise.all(clients.map((c) => waitForRelayConnected(c)));

    const send = async ({ bot = clients[0], kind = 'personal', spaceId, text, senderOid, rootId, command = false }) => {
      const space = teams.spaces.find(
        (s) => s.kind === kind && s.bots.includes(bot.botAppId) && (!spaceId || s.id === spaceId),
      );
      assert.ok(space, `No simulated space found for kind=${kind} bot=${bot.name}`);
      const input = teams.input({
        spaceId: space.id,
        rootId,
        botId: bot.botAppId,
        senderOid: senderOid ?? bot.ownerOid,
        text,
        command,
      });
      await relay.deliver(input);
      return { input: input.row, space };
    };

    const waitForReply = async ({
      bot = clients[0],
      conversationId,
      sinceTs,
      match,
      includePrivate = true,
      waitIdle = true,
      timeout = timeoutMs,
    }) => {
      const deadline = Date.now() + timeout;
      while (Date.now() < deadline) {
        const candidates = teams.messages.filter((m) => {
          if (m.deleted || m.botId !== bot.botAppId) return false;
          if (conversationId && m.conversationId !== conversationId) return false;
          if (sinceTs && m.ts < sinceTs) return false;
          if (!includePrivate && m.privateTo) return false;
          const body = m.activity?.text ?? '';
          if (typeof match === 'string') return body.includes(match);
          if (match instanceof RegExp) return match.test(body);
          if (typeof match === 'function') return Boolean(match(m));
          return body.trim().length > 0;
        });
        if (candidates.length > 0) {
          if (waitIdle) {
            const st = await consoleApi(bot, '/api/status');
            if (st.busy === true) {
              await sleep(400);
              continue;
            }
          }
          return candidates[candidates.length - 1];
        }
        await sleep(500);
      }
      const seen = teams.messages
        .filter((m) => m.botId === bot.botAppId && (!conversationId || m.conversationId === conversationId))
        .map((m) => m.activity?.text ?? '[card/empty]');
      assert.fail(`Timed out (${timeout}ms) waiting for reply from ${bot.name}. Observed replies: ${JSON.stringify(seen)}`);
    };

    const roundTrip = async ({
      bot = clients[0],
      replyBot = bot,
      kind = 'personal',
      spaceId,
      text,
      senderOid,
      rootId,
      command = false,
      match,
      waitIdle = true,
      timeout = timeoutMs,
    }) => {
      const started = Date.now();
      const { input, space } = await send({ bot, kind, spaceId, text, senderOid, rootId, command });
      const reply = await waitForReply({
        bot: replyBot,
        conversationId: input.conversationId,
        sinceTs: started,
        match,
        waitIdle,
        timeout,
      });
      return { input, space, reply, elapsedMs: Date.now() - started };
    };

    const restartClient = async (index = 0) => {
      const oldClient = clients[index];
      const spec = botSpecs[index];
      await oldClient.close();
      const token = relay.tokens.get(spec.config.botAppId);
      const next = await startLocalClient(spec, runDir, relay.url, token, { reuseData: true, port: oldClient.port });
      clients[index] = next;
      if (next.pid) pids.push(next.pid);
      await waitForRelayConnected(next);
      return next;
    };

    result = await run({
      runDir,
      teams,
      relay,
      bots: clients,
      spaces: teams.spaces,
      send,
      waitForReply,
      roundTrip,
      restartClient,
      consoleApi,
      queryDb,
    });
  } catch (error) {
    errors.push(error);
  } finally {
    for (const client of clients) {
      try {
        await client.close();
      } catch (err) {
        errors.push(err);
      }
    }
    if (relay) {
      try {
        await relay.close();
      } catch (err) {
        errors.push(err);
      }
    }
    for (const pid of pids) {
      if (isPidAlive(pid)) {
        errors.push(new Error(`Cleanup verification failed: child PID ${pid} is still alive.`));
      }
    }
    if (!keepTemp) {
      try {
        await rm(runDir, { recursive: true, force: true });
      } catch (err) {
        errors.push(err);
      }
    }
  }

  if (errors.length === 1) throw errors[0];
  if (errors.length > 1) throw new AggregateError(errors, `E2E scenario '${name}' had ${errors.length} failures`);
  return result;
}

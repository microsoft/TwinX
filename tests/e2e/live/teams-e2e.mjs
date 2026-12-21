#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// tests/e2e/live/teams-e2e.mjs
//
// Zero-hardcoded live Teams round-trip E2E runner using a caller-supplied
// profile JSON and WorkIQ CLI (structured fetch/create).

import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { randomUUID } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { setTimeout as sleep } from 'node:timers/promises';
import { parseArgs, promisify } from 'node:util';

const exec = promisify(execFile);

function escapeHtml(str) {
  return String(str).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
}

function stripHtml(html) {
  return String(html ?? '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
}

async function runWorkiq(binary, account, args) {
  const { stdout, stderr } = await exec(binary, [...args, '--account', account, '--log-level', 'Error'], {
    windowsHide: true,
    timeout: 45_000,
    maxBuffer: 8 * 1024 * 1024,
  });
  if (stderr?.trim()) process.stderr.write(`workiq: ${stderr.trim()}\n`);
  return stdout;
}

async function workiqFetch(binary, account, urlPath) {
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const { stdout, stderr } = await exec(
      binary,
      ['fetch', '--urls', urlPath, '--account', account, '--log-level', 'Error'],
      { windowsHide: true, timeout: 45_000, maxBuffer: 8 * 1024 * 1024 },
    );
    if (stdout.trim()) {
      const parsed = JSON.parse(stdout);
      if (parsed.error) throw new Error(`WorkIQ fetch error: ${JSON.stringify(parsed.error)}`);
      return parsed;
    }
    const retryMatch = /"retryAfterSeconds"\s*:\s*(\d+)/.exec(stderr ?? '');
    if (retryMatch && attempt < 2) {
      const waitSec = Math.min(Number(retryMatch[1]) + 2, 65);
      process.stderr.write(`workiq: HTTP 429 TooManyRequests; backing off ${waitSec}s...\n`);
      await sleep(waitSec * 1000);
      continue;
    }
    throw new Error(`WorkIQ fetch returned empty output. stderr=${(stderr ?? '').trim().slice(0, 400)}`);
  }
  throw new Error('WorkIQ fetch exhausted retries.');
}

async function workiqCreate(binary, account, urlPath, body) {
  const raw = await runWorkiq(binary, account, ['create', '--url', urlPath, '--body', JSON.stringify(body)]);
  const header = /^Created \(HTTP (?:200|201)\):\r?\n/.exec(raw);
  if (!header) throw new Error(`Unexpected WorkIQ create output: ${raw.slice(0, 300)}`);
  const parsed = JSON.parse(raw.slice(header[0].length));
  if (parsed.error) throw new Error(`WorkIQ create error: ${JSON.stringify(parsed.error)}`);
  return parsed;
}

async function listAllReplies(binary, account, teamId, channelId, rootId) {
  const rows = [];
  let next = `/teams/${teamId}/channels/${channelId}/messages/${rootId}/replies?$select=id,createdDateTime,from,body&$top=20`;
  while (next) {
    const page = await workiqFetch(binary, account, next);
    rows.push(...(page.value ?? []));
    const link = page['@odata.nextLink'];
    next = link ? new URL(link).pathname.replace(/^\/v1\.0(?=\/)/, '') + new URL(link).search : null;
  }
  return rows;
}

async function main() {
  const { values } = parseArgs({
    options: {
      profile: { type: 'string' },
      'workiq-bin': { type: 'string', default: 'workiq' },
      'new-thread': { type: 'string' },
      'timeout-ms': { type: 'string', default: '90000' },
      json: { type: 'boolean', default: false },
    },
  });

  if (!values.profile) {
    console.error('Usage: node tests/e2e/live/teams-e2e.mjs --profile <path.json> [--workiq-bin <path>] [--new-thread <title>] [--timeout-ms <ms>] [--json]');
    process.exit(2);
  }

  const profile = JSON.parse(await readFile(resolve(values.profile), 'utf8'));
  const bin = values['workiq-bin'];
  const timeoutMs = Number(values['timeout-ms']);
  assert.ok(Number.isInteger(timeoutMs) && timeoutMs >= 5_000 && timeoutMs <= 600_000, 'Invalid --timeout-ms (expected 5000..600000).');
  const { ownerUpn, ownerOid, botAppId, botDisplayName, teams } = profile;
  assert.ok(ownerUpn && ownerOid && botAppId && botDisplayName && teams, 'Profile missing required fields.');
  assert.equal(teams.kind, 'channel', 'Currently supports channel targets (kind: "channel").');

  // 1. Verify WorkIQ account matches profile owner.
  const me = await workiqFetch(bin, ownerUpn, '/me?$select=id,userPrincipalName');
  assert.equal(me.id?.toLowerCase(), ownerOid.toLowerCase(), 'WorkIQ /me OID does not match profile ownerOid.');

  // 2. Create a dedicated root thread if requested, or use profile rootMessageId.
  let rootId = teams.rootMessageId;
  if (values['new-thread']) {
    const rootMsg = await workiqCreate(bin, ownerUpn, `/teams/${teams.teamId}/channels/${teams.channelId}/messages`, {
      subject: values['new-thread'],
      body: { contentType: 'html', content: `<p>Automated TwinX OSS live E2E thread (${new Date().toISOString()}).</p>` },
    });
    rootId = rootMsg.id;
    assert.ok(rootId, 'Failed to obtain root message ID.');
  }
  assert.ok(rootId, 'Provide either --new-thread or teams.rootMessageId in profile.');

  // 3. Send a deterministic nonce round-trip mentioning the bot.
  const nonce = randomUUID().slice(0, 8);
  const expected = `TWINX-LIVE-${[...nonce].reverse().join('')}`;
  const prompt = `Without using tools, reverse the characters of ${nonce}, prefix with TWINX-LIVE-, and reply with only that text.`;
  const started = Date.now();
  const sent = await workiqCreate(
    bin,
    ownerUpn,
    `/teams/${teams.teamId}/channels/${teams.channelId}/messages/${rootId}/replies`,
    {
      body: {
        contentType: 'html',
        content: `<at id="0">${escapeHtml(botDisplayName)}</at> ${escapeHtml(prompt)}`,
      },
      mentions: [{
        id: 0,
        mentionText: botDisplayName,
        mentioned: {
          application: {
            id: botAppId,
            displayName: botDisplayName,
            applicationIdentityType: 'bot',
          },
        },
      }],
    },
  );

  // 4. Poll paginated replies until bot responds with expected token.
  let matched = null;
  while (Date.now() - started < timeoutMs) {
    const replies = await listAllReplies(bin, ownerUpn, teams.teamId, teams.channelId, rootId);
    matched = replies.find((r) => {
      if (r.id === sent.id) return false;
      const appId = r.from?.application?.id?.toLowerCase();
      const text = stripHtml(r.body?.content);
      return appId === botAppId.toLowerCase() && text.includes(expected);
    });
    if (matched) break;
    await sleep(5_000);
  }

  assert.ok(matched, `Timed out (${timeoutMs}ms) waiting for live Teams reply containing ${expected} in thread ${rootId}.`);
  const summary = {
    passed: true,
    teamId: teams.teamId,
    channelId: teams.channelId,
    rootMessageId: rootId,
    sentMessageId: sent.id,
    replyMessageId: matched.id,
    expected,
    replyText: stripHtml(matched.body?.content),
    elapsedMs: Date.now() - started,
  };
  if (values.json) console.log(JSON.stringify(summary, null, 2));
  else console.log(`PASS live Teams round-trip in ${summary.elapsedMs}ms (root=${rootId}, reply=${matched.id}): ${summary.replyText}`);
}

main().catch((err) => {
  console.error(err instanceof Error ? err.stack ?? err.message : String(err));
  process.exit(1);
});

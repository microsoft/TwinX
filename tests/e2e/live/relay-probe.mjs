#!/usr/bin/env node
// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// tests/e2e/live/relay-probe.mjs
//
// Zero-hardcoded live probe for any deployed self-hosted TwinX Relay and
// optional Azure Resource Group security posture check.

import { spawnSync } from 'node:child_process';
import { request as httpRequest } from 'node:http';
import { request as httpsRequest } from 'node:https';
import { resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { productRequire } from '../harness/env.mjs';

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const RG_NAME_RE = /^[a-zA-Z0-9._-]{1,90}$/;
const APP_NAME_RE = /^[a-zA-Z0-9-]{1,60}$/;
const SAFE_AZ_ARG_RE = /^[a-zA-Z0-9._:-]+$/;
const SECRET_NAME_RE =
  /(?:CLIENT_SECRET|APP_PASSWORD|BOT_PASSWORD|MICROSOFTAPPPASSWORD|STORAGE[_A-Z]*KEY|ACCOUNT_KEY|AZURE_STORAGE_CONNECTION_STRING|STORAGE_CONNECTION_STRING|COSMOS[_A-Z]*KEY|SERVICEBUS[_A-Z]*KEY)/i;
const SECRET_VALUE_RE = /(?:AccountKey=[^;\s]+|SharedAccessKey=[^;\s]+)/i;

function rawRequest(urlStr, { method = 'GET', headers = {}, body } = {}) {
  const target = new URL(urlStr);
  const reqFn = target.protocol === 'https:' ? httpsRequest : httpRequest;
  return new Promise((resolve, reject) => {
    const req = reqFn({
      hostname: target.hostname,
      port: target.port || (target.protocol === 'https:' ? 443 : 80),
      path: `${target.pathname}${target.search}`,
      method,
      headers,
      timeout: 15_000,
    }, (res) => {
      const chunks = [];
      res.on('data', (c) => chunks.push(c));
      res.on('end', () => resolve({
        status: res.statusCode ?? 0,
        headers: res.headers,
        body: Buffer.concat(chunks).toString('utf8'),
      }));
    });
    req.on('error', reject);
    req.on('timeout', () => req.destroy(new Error(`Request timed out: ${method} ${urlStr}`)));
    if (body !== undefined) req.write(body);
    req.end();
  });
}

async function probeWsNegative(relayUrl, token) {
  const { io } = productRequire('twin-main')('socket.io-client');
  return new Promise((resolve) => {
    const socket = io(`${relayUrl}/twin`, {
      transports: ['websocket'],
      reconnection: false,
      timeout: 10_000,
      auth: {
        botAppId: '00000000-0000-4000-8000-000000000000',
        ...(token !== undefined ? { token } : {}),
      },
    });
    const finish = (result) => {
      socket.removeAllListeners();
      socket.disconnect();
      resolve(result);
    };
    socket.on('connect', () => finish({ connected: true }));
    socket.on('connect_error', (err) => finish({ connected: false, message: err?.message ?? String(err) }));
    setTimeout(() => finish({ connected: false, message: 'TIMEOUT' }), 12_000);
  });
}

function runAz(args) {
  for (const arg of args) {
    if (typeof arg !== 'string' || !SAFE_AZ_ARG_RE.test(arg)) {
      throw new Error(`Unsafe az argument rejected: ${String(arg)}`);
    }
  }
  const isWin = process.platform === 'win32';
  const res = spawnSync(
    isWin ? (process.env.ComSpec ?? 'cmd.exe') : 'az',
    isWin ? ['/d', '/s', '/c', 'az', ...args] : args,
    { encoding: 'utf8', timeout: 60_000 },
  );
  if (res.status !== 0) {
    throw new Error(`az ${args.join(' ')} failed (${res.status}): ${(res.stderr || res.stdout || '').trim()}`);
  }
  return JSON.parse(res.stdout);
}

export async function runLiveProbe({ relay, tenant, rg, subscription }) {
  const origin = new URL(relay).origin;
  const checks = [];

  // 1. /api/health
  try {
    const res = await rawRequest(`${origin}/api/health`);
    const json = res.status === 200 ? JSON.parse(res.body) : null;
    const healthy = res.status === 200 && Boolean(json) && json.status !== 'error';
    checks.push({
      id: 'live.health',
      passed: healthy,
      details: `HTTP ${res.status}`,
    });
  } catch (err) {
    checks.push({ id: 'live.health', passed: false, details: String(err) });
  }

  // 2. /portal OIDC redirect
  try {
    const res = await rawRequest(`${origin}/portal`, {
      headers: {
        Accept: 'text/html',
        'sec-fetch-mode': 'navigate',
        'sec-fetch-dest': 'document',
      },
    });
    const loc = String(res.headers.location ?? '');
    let parsedLoc = null;
    try {
      parsedLoc = loc ? new URL(loc) : null;
    } catch {
      parsedLoc = null;
    }
    const hostOk = parsedLoc?.protocol === 'https:' && parsedLoc.hostname.toLowerCase() === 'login.microsoftonline.com';
    const pathLower = (parsedLoc?.pathname ?? '').toLowerCase();
    const pathOk = tenant
      ? pathLower === `/${tenant.toLowerCase()}/oauth2/v2.0/authorize`
      : /^\/[0-9a-f-]+\/oauth2\/v2\.0\/authorize$/i.test(pathLower);
    checks.push({
      id: 'live.portal-oidc',
      passed: res.status === 302 && hostOk && pathOk,
      details: `HTTP ${res.status}, location=${loc.slice(0, 120)}`,
    });
  } catch (err) {
    checks.push({ id: 'live.portal-oidc', passed: false, details: String(err) });
  }

  // 3. /api/auth/wam/login negative check
  try {
    const res = await rawRequest(`${origin}/api/auth/wam/login`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: '{}',
    });
    const notDisabled = !res.body.includes('OIDC_DISABLED') && res.status !== 404;
    checks.push({
      id: 'live.wam-endpoint',
      passed: (res.status === 400 || res.status === 401) && notDisabled,
      details: `HTTP ${res.status}`,
    });
  } catch (err) {
    checks.push({ id: 'live.wam-endpoint', passed: false, details: String(err) });
  }

  // 4. WebSocket /twin negative auth
  const wsNoTok = await probeWsNegative(origin, undefined);
  const wsBadTok = await probeWsNegative(origin, 'invalid.jwt.token');
  checks.push({
    id: 'live.ws-negative-auth',
    passed: !wsNoTok.connected && !wsBadTok.connected,
    details: `noToken=${wsNoTok.message ?? 'rejected'}, badToken=${wsBadTok.message ?? 'rejected'}`,
  });

  // 5. Optional read-only Azure RG security posture
  if (rg) {
    try {
      if (!RG_NAME_RE.test(rg)) throw new Error(`Invalid resource group name: ${rg}`);
      const subArgs = subscription ? ['--subscription', subscription] : [];
      const apps = runAz(['webapp', 'list', '-g', rg, ...subArgs, '-o', 'json']);
      const storage = runAz(['storage', 'account', 'list', '-g', rg, ...subArgs, '-o', 'json']);
      const failures = [];
      for (const app of apps) {
        if (!APP_NAME_RE.test(String(app.name ?? ''))) {
          failures.push(`webapp name rejected by allowlist: ${String(app.name)}`);
          continue;
        }
        if (!app.httpsOnly) failures.push(`webapp ${app.name}: httpsOnly=false`);
        const cfg = runAz(['webapp', 'config', 'show', '-g', rg, '-n', app.name, ...subArgs, '-o', 'json']);
        if (Number(cfg.minTlsVersion ?? 0) < 1.2) failures.push(`webapp ${app.name}: minTlsVersion=${cfg.minTlsVersion}`);
        if (cfg.ftpsState !== 'Disabled') failures.push(`webapp ${app.name}: ftpsState=${cfg.ftpsState}`);
        const settings = runAz(['webapp', 'config', 'appsettings', 'list', '-g', rg, '-n', app.name, ...subArgs, '-o', 'json']);
        for (const s of settings) {
          if (SECRET_NAME_RE.test(s.name) || SECRET_VALUE_RE.test(String(s.value ?? ''))) {
            failures.push(`webapp ${app.name}: forbidden secret-like app setting ${s.name}`);
          }
        }
      }
      for (const acct of storage) {
        if (acct.allowSharedKeyAccess !== false) failures.push(`storage ${acct.name}: allowSharedKeyAccess!=false`);
        if (acct.defaultToOAuthAuthentication !== true) failures.push(`storage ${acct.name}: defaultToOAuthAuthentication!=true`);
      }
      checks.push({
        id: 'live.rg-posture',
        passed: failures.length === 0 && apps.length > 0 && storage.length > 0,
        details: failures.length === 0
          ? `Verified ${apps.length} web app(s) and ${storage.length} OAuth-only storage account(s).`
          : failures.join('; '),
      });
    } catch (err) {
      checks.push({ id: 'live.rg-posture', passed: false, details: String(err) });
    }
  }

  return {
    relay: origin,
    passed: checks.every((c) => c.passed),
    checks,
  };
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  const { values } = parseArgs({
    options: {
      relay: { type: 'string' },
      tenant: { type: 'string' },
      rg: { type: 'string' },
      subscription: { type: 'string' },
      json: { type: 'boolean', default: false },
    },
  });
  if (!values.relay) {
    console.error('Usage: node tests/e2e/live/relay-probe.mjs --relay <https-url> [--tenant <guid>] [--rg <name>] [--subscription <guid>] [--json]');
    process.exit(2);
  }
  if (values.rg && !RG_NAME_RE.test(values.rg)) throw new Error(`Invalid --rg name: ${values.rg}`);
  if (values.tenant && !GUID_RE.test(values.tenant)) throw new Error(`Invalid --tenant GUID: ${values.tenant}`);
  if (values.subscription && !GUID_RE.test(values.subscription)) throw new Error(`Invalid --subscription GUID: ${values.subscription}`);

  const summary = await runLiveProbe(values);
  if (values.json) {
    console.log(JSON.stringify(summary, null, 2));
  } else {
    for (const c of summary.checks) {
      console.log(`${c.passed ? 'PASS' : 'FAIL'} ${c.id}: ${c.details}`);
    }
  }
  process.exit(summary.passed ? 0 : 1);
}

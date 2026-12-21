// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import appInsights from 'applicationinsights';
import { initTelemetry, trackUsage } from '../dist/shared/telemetry.js';

test('boot HTTP factory emits scrubbed request telemetry in ESM and release-style bundles', async t => {
  const root = fileURLToPath(new URL('../', import.meta.url));
  const entry = readFileSync(join(root, 'src/index.ts'), 'utf8');
  // Exercise the real boot binding without starting Azure/Teams or the full Relay.
  const httpImport = entry.match(/^import .+ from 'node:http';$/m)?.[0];
  const serverFactory = entry.match(/^\s*const httpServer = (.+);$/m)?.[1];
  assert.ok(httpImport && serverFactory, 'Locate the boot HTTP import and factory');
  const directory = mkdtempSync(join(tmpdir(), 'relay-request-telemetry-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  const probe = `
    ${httpImport}
    import express from 'express';
    import appInsights from 'applicationinsights';
    import Channel from 'applicationinsights/out/Library/Channel.js';
    import { initTelemetry } from './dist/shared/telemetry.js';
    const requests = [];
    // Intercept the SDK transport after processors, not its request collector.
    Channel.prototype.send = envelope => {
      if (envelope.data?.baseType === 'RequestData') requests.push(envelope.data.baseData);
    };
    initTelemetry();
    const app = express();
    app.get('/fixture', (_req, res) => res.status(200).end('ok'));
    const server = ${serverFactory};
    try {
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      const base = 'http://127.0.0.1:' + server.address().port;
      const response = await fetch(base + '/fixture?code=credential-canary');
      const body = await response.text();
      const denied = await fetch(base + '/missing?token=credential-canary');
      await denied.text();
      process.stdout.write('\\nRESULT:' + JSON.stringify({
        status: response.status, body, denied: denied.status, base, requests
      }) + '\\n');
    } finally {
      await new Promise(resolve => server.close(resolve));
      appInsights.dispose();
    }
  `;
  const bundled = join(directory, 'probe.mjs');
  await build({
    stdin: { contents: probe, resolveDir: root, sourcefile: 'request-telemetry-probe.mjs' },
    outfile: bundled, bundle: true, platform: 'node', format: 'esm', target: 'node20', keepNames: true,
    external: ['applicationinsights-native-metrics', '@azure/functions-core', 'supports-color'],
    banner: { js: "import { createRequire } from 'node:module'; import { fileURLToPath } from 'node:url'; import { dirname } from 'node:path'; const require = createRequire(import.meta.url); const __dirname = dirname(fileURLToPath(import.meta.url));" },
    logLevel: 'silent',
  });
  for (const [mode, args] of [['esm', ['--input-type=module', '--eval', probe]], ['bundle', [bundled]]]) {
    for (const enabled of [true, false]) {
      await t.test(`${mode}, telemetry ${enabled ? 'enabled' : 'unset'}`, () => {
        const env = { ...process.env, APPLICATION_INSIGHTS_NO_STATSBEAT: 'true',
          TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '0', WEBSITE_SITE_NAME: 'request-fixture' };
        if (enabled) env.APPLICATIONINSIGHTS_CONNECTION_STRING =
          'InstrumentationKey=00000000-0000-0000-0000-000000000001;IngestionEndpoint=http://127.0.0.1:1/';
        else delete env.APPLICATIONINSIGHTS_CONNECTION_STRING;
        const output = execFileSync(process.execPath, args, { cwd: root, env, encoding: 'utf8', timeout: 20_000 });
        const result = JSON.parse(output.split('\n').find(line => line.startsWith('RESULT:')).slice(7));
        assert.deepEqual([result.status, result.body, result.denied], [200, 'ok', 404]);
        assert.equal(result.requests.length, enabled ? 2 : 0);
        if (enabled) {
          assert.deepEqual(result.requests.map(row => row.url),
            [`${result.base}/fixture`, `${result.base}/missing`]);
          assert.deepEqual(result.requests.map(row => Number(row.responseCode)), [200, 404]);
          assert.ok(result.requests.every(row => row.properties.siteName === 'request-fixture'));
          assert.ok(!JSON.stringify(result.requests).includes('credential-canary'));
        }
      });
    }
  }
});

test('SDK envelopes carry site identity for all telemetry types and retain worker identity', t => {
  const keys = ['APPLICATIONINSIGHTS_CONNECTION_STRING', 'TWIN_ENVIRONMENT', 'TWIN_INSTANCE_ID',
    'WEBSITE_SITE_NAME', 'WEBSITE_INSTANCE_ID', 'COMPUTERNAME'];
  const original = Object.fromEntries(keys.map(k => [k, process.env[k]]));
  const originalClient = appInsights.defaultClient;
  t.after(() => {
    for (const key of keys) {
      if (original[key] === undefined) delete process.env[key]; else process.env[key] = original[key];
    }
    appInsights.defaultClient = originalClient;
  });
  process.env.APPLICATIONINSIGHTS_CONNECTION_STRING = 'InstrumentationKey=00000000-0000-0000-0000-000000000001';
  const envelopes = [];
  const chain = {};
  for (const name of ['setAutoCollectConsole', 'setAutoCollectRequests', 'setAutoCollectExceptions',
    'setAutoCollectDependencies', 'setAutoCollectPerformance', 'setSendLiveMetrics', 'setInternalLogging']) {
    chain[name] = () => chain;
  }
  t.mock.method(appInsights, 'setup', conn => {
    appInsights.defaultClient = new appInsights.TelemetryClient(conn);
    appInsights.defaultClient.channel.send = envelope => envelopes.push(envelope);
    return chain;
  });
  t.mock.method(appInsights, 'start', () => {
    assert.ok(appInsights.defaultClient.commonProperties.instanceId, 'identity is set before collectors start');
    return chain;
  });
  for (const [env, id, site, expected] of [
    ['prod', '0', 'contoso-twin-relay', 'prod'],
    ['test', '1', 'contoso-twin-relay-test1', 'test'],
    ['prod', '1', 'contoso-twin-relay-east', 'prod'],
    ['', '', '', 'local'],
    ['', '1', 'custom-site', 'unknown'],
  ]) {
    process.env.TWIN_ENVIRONMENT = env;
    process.env.TWIN_INSTANCE_ID = id;
    process.env.WEBSITE_SITE_NAME = site;
    process.env.WEBSITE_INSTANCE_ID = 'shared-physical-worker';
    envelopes.length = 0;
    initTelemetry();
    const client = appInsights.defaultClient;
    const properties = { environment: 'wrong', instanceId: undefined, siteName: 'wrong', preserved: 'value' };
    client.trackTrace({ message: 'fixture', properties });
    client.trackRequest({ name: 'GET /fixture', url: 'https://example.test/fixture?code=secret&state=xyz#frag', duration: 1, resultCode: 200, success: true, properties });
    client.trackDependency({ name: 'fixture', dependencyTypeName: 'HTTP', target: 'example.test', data: '/fixture?q=alice@example.test', duration: 1, resultCode: 200, success: true, properties });
    client.trackException({ exception: new Error('fixture'), properties });
    trackUsage('relay_usage', { ...properties, bot: 'fixture-bot' });
    assert.equal(envelopes.length, 5);
    assert.equal(envelopes[1].data.baseData.url, 'https://example.test/fixture');
    assert.equal(envelopes[2].data.baseData.data, '/fixture');
    for (const envelope of envelopes) {
      assert.equal(envelope.tags[client.context.keys.cloudRole], `twin-relay-${expected}-${id || '0'}`);
      assert.equal(envelope.tags[client.context.keys.cloudRoleInstance], 'shared-physical-worker');
      assert.deepEqual(
        Object.fromEntries(['environment', 'instanceId', 'siteName'].map(k => [k, envelope.data.baseData.properties[k]])),
        { environment: expected, instanceId: id || '0', siteName: site || 'local' },
      );
      assert.equal(envelope.data.baseData.properties.preserved, 'value');
    }
  }
});

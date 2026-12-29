// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import ts from 'typescript';
import { createLocalCopilot } from '../dist/local-session.js';
import {
  FALLBACK_TWIN_VERSION,
  TWIN_COPILOT_APPLICATION_NAME,
  twinCopilotClientInfo,
  twinMainVersion,
} from '../dist/version.js';

const PKG_ROOT = join(fileURLToPath(import.meta.url), '..', '..');
const SRC_ROOT = join(PKG_ROOT, 'src');

function collectTsFiles(dir) {
  const files = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) files.push(...collectTsFiles(full));
    else if (entry.isFile() && entry.name.endsWith('.ts') && !entry.name.endsWith('.d.ts')) files.push(full);
  }
  return files;
}

function hasObjectProperty(obj, name) {
  return obj.properties.some((prop) => {
    if (ts.isPropertyAssignment(prop) || ts.isShorthandPropertyAssignment(prop)) {
      return ts.isIdentifier(prop.name) && prop.name.text === name;
    }
    return false;
  });
}

function findLocalObjectInitializer(sourceFile, identifierName) {
  let found = null;
  const visit = (node) => {
    if (found) return;
    if (
      ts.isVariableDeclaration(node)
      && ts.isIdentifier(node.name)
      && node.name.text === identifierName
      && node.initializer
      && ts.isObjectLiteralExpression(node.initializer)
    ) {
      found = node.initializer;
      return;
    }
    ts.forEachChild(node, visit);
  };
  visit(sourceFile);
  return found;
}

test('twinCopilotClientInfo returns Twin applicationName and package version by default', () => {
  const pkg = JSON.parse(readFileSync(join(PKG_ROOT, 'package.json'), 'utf8'));
  assert.equal(twinMainVersion(), pkg.version);
  assert.deepEqual(twinCopilotClientInfo(), {
    applicationName: TWIN_COPILOT_APPLICATION_NAME,
    applicationVersion: pkg.version,
  });
});

test('twinCopilotClientInfo normalizes empty, whitespace, and non-version values to safe fallback', () => {
  for (const invalid of ['', '   ', 'dev', 'nightly', null]) {
    assert.deepEqual(twinCopilotClientInfo(undefined, invalid), {
      applicationName: TWIN_COPILOT_APPLICATION_NAME,
      applicationVersion: FALLBACK_TWIN_VERSION,
    });
  }
  assert.deepEqual(twinCopilotClientInfo(undefined, undefined), {
    applicationName: TWIN_COPILOT_APPLICATION_NAME,
    applicationVersion: twinMainVersion(),
  });

  for (const valid of ['0.9.79', '0.9.79-dev.1', '0.9.79+sha.abc123', '0.0.0', '1.2']) {
    assert.deepEqual(twinCopilotClientInfo(undefined, valid), {
      applicationName: TWIN_COPILOT_APPLICATION_NAME,
      applicationVersion: valid,
    });
  }

  assert.deepEqual(
    twinCopilotClientInfo({ applicationName: '   ', applicationVersion: '' }, '0.9.79'),
    { applicationName: TWIN_COPILOT_APPLICATION_NAME, applicationVersion: '0.9.79' },
  );

  assert.deepEqual(
    twinCopilotClientInfo(
      { applicationName: 'custom-host', applicationVersion: '2.1.0', integrationName: 'ext', integrationVersion: '1.0.0' },
      '0.9.79',
    ),
    {
      applicationName: 'custom-host',
      applicationVersion: '2.1.0',
      integrationName: 'ext',
      integrationVersion: '1.0.0',
    },
  );
});

test('createLocalCopilot passes non-empty Twin clientInfo to CopilotClient options', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'twin-clientinfo-local-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const home = join(root, 'copilot');
  const workspace = join(root, 'workspace');
  mkdirSync(workspace);

  let capturedConfig;
  const client = await createLocalCopilot(workspace, home, undefined, {
    createClient: (config) => {
      capturedConfig = config;
      return {
        async start() {},
        async ping() { return { timestamp: Date.now() }; },
        async stop() { return []; },
      };
    },
    resolveCliPath: () => fileURLToPath(import.meta.url),
    startupTimeoutMs: 100,
    cleanupTimeoutMs: 100,
  });
  try {
    assert.deepEqual(capturedConfig.clientInfo, twinCopilotClientInfo());
    assert.ok(capturedConfig.clientInfo.applicationName.length > 0);
    assert.ok(capturedConfig.clientInfo.applicationVersion.length > 0);
  } finally {
    assert.deepEqual(await client.stop(), []);
  }
});

test('every production CopilotClient construction site in twin-main/src sets clientInfo', () => {
  const sites = [];
  for (const filePath of collectTsFiles(SRC_ROOT)) {
    const content = readFileSync(filePath, 'utf8');
    const sourceFile = ts.createSourceFile(filePath, content, ts.ScriptTarget.Latest, true);
    const relPath = relative(PKG_ROOT, filePath).replaceAll('\\', '/');

    const visit = (node) => {
      if (
        ts.isNewExpression(node)
        && ts.isIdentifier(node.expression)
        && node.expression.text === 'CopilotClient'
      ) {
        const arg = node.arguments?.[0];
        let optionsObj = null;
        if (arg && ts.isObjectLiteralExpression(arg)) {
          optionsObj = arg;
        } else if (arg && ts.isIdentifier(arg)) {
          optionsObj = findLocalObjectInitializer(sourceFile, arg.text);
        }
        const line = sourceFile.getLineAndCharacterOfPosition(node.getStart(sourceFile)).line + 1;
        assert.ok(
          optionsObj && hasObjectProperty(optionsObj, 'clientInfo'),
          `${relPath}:${line} constructs ${node.expression.text} without an explicit clientInfo option`,
        );
        sites.push(`${relPath}:${line}`);
      }
      ts.forEachChild(node, visit);
    };
    visit(sourceFile);
  }

  const coveredFiles = new Set(sites.map((site) => site.split(':')[0]));
  for (const expectedFile of [
    'src/agent/copilot-client.ts',
    'src/agent/message-review.ts',
    'src/agent/rai-history.ts',
    'src/local-session.ts',
    'src/index.ts',
  ]) {
    assert.ok(coveredFiles.has(expectedFile), `expected CopilotClient site in ${expectedFile}`);
  }
  assert.equal(sites.length, 7, `expected 7 production CopilotClient construction sites, found: ${sites.join(', ')}`);
});

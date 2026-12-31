// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { applyMainOverrides, loadEffectiveMainAgent, loadMainAgent } from '../dist/agent-files/index.js';
import { OVERRIDE_KEYS, readLocalOverrides, resolveConfigPaths, writeBundle } from '../dist/config.js';
import { openDb, migrate } from '../dist/db.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';

const APP_JS_PATH = new URL('../src/web/static/app.js', import.meta.url);
const SERVER_TS_PATH = new URL('../src/server.ts', import.meta.url);

function makeSyntheticDef(raw, slug = 'default') {
  return {
    slug,
    filePath: `${slug}.md`,
    raw,
    frontmatter: {
      displayName: 'Test Agent',
      workspaceDir: '~/TwinX',
      allowedSubAgents: [],
      enableConfigDiscovery: true,
      agentMode: 'interactive',
      contextTier: 'long_context',
      manageScheduleEnabled: true,
    },
    body: 'Hello\n',
  };
}

test('bundled config/main-defaults.json declares agentMode=interactive and default.md stays pure prompt without stale approveAll comment', () => {
  const def = loadMainAgent('default');
  assert.equal(def.frontmatter.agentMode, 'interactive');
  const fmBlock = def.raw.match(/^---\r?\n([\s\S]*?)\r?\n---/)?.[1] ?? '';
  assert.doesNotMatch(fmBlock, /^agentMode:/m);
  assert.doesNotMatch(fmBlock, /\bapproveAll\b/);
  const defaults = JSON.parse(readFileSync(new URL('../config/main-defaults.json', import.meta.url), 'utf8'));
  assert.equal(defaults.agentMode, 'interactive');
  assert.equal(defaults.enableConfigDiscovery, false);
});

test('MainFmSchema falls back to interactive when frontmatter omits agentMode (default and custom slugs)', () => {
  for (const slug of ['default', 'custom-agent']) {
    const raw = `---\ndisplayName: ${slug}\nworkspaceDir: ~/TwinX\n---\nBody\n`;
    const parsed = applyMainOverrides(makeSyntheticDef(raw, slug), { workspaceDir: '~/TwinX' });
    assert.equal(parsed.frontmatter.agentMode, 'interactive');
  }
});

test('writeBundle does not inject mainAgentDefaultMode, while legacy local-overrides.json remains readable', async (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-agent-mode-bundle-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const paths = resolveConfigPaths(dir);

  await writeBundle(paths, {
    config: {
      relayUrl: 'wss://relay.example.test',
      botAppId: '11111111-1111-4111-8111-111111111111',
      ownerOid: '22222222-2222-4222-8222-222222222222',
      tenantId: '33333333-3333-4333-8333-333333333333',
      botDisplayName: 'TwinX Test',
    },
  });

  assert.equal(existsSync(paths.overridesPath), false, 'fresh writeBundle should not create local-overrides.json for mainAgentDefaultMode');
  assert.ok(OVERRIDE_KEYS.includes('mainAgentDefaultMode'), 'OVERRIDE_KEYS must retain mainAgentDefaultMode for backward compatibility');

  writeFileSync(paths.overridesPath, JSON.stringify({ mainAgentDefaultMode: 'interactive', consoleTheme: { mode: 'dark', accent: 'blue' } }), 'utf8');
  const parsed = await readLocalOverrides(paths, true);
  assert.equal(parsed?.mainAgentDefaultMode, 'interactive');
  assert.deepEqual(parsed?.consoleTheme, { mode: 'dark', accent: 'blue' });
});

test('explicit DB overrides (autopilot, plan, shell), direct default.md edits, and reset-to-default work without shadowing', (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const overridesRepo = new MainAgentOverridesRepo(db);

  // Server must construct MainAgentOverridesRepo without clientDefaultMode injection.
  const serverSource = readFileSync(SERVER_TS_PATH, 'utf8');
  assert.match(serverSource, /new MainAgentOverridesRepo\(db\)/);
  assert.doesNotMatch(serverSource, /new MainAgentOverridesRepo\([^)]*mainAgentDefaultMode/);

  // Direct frontmatter edits in default.md are honored when no DB override is stored.
  for (const mode of ['autopilot', 'plan', 'shell']) {
    const edited = makeSyntheticDef(`---\ndisplayName: Default Twin\nworkspaceDir: ~/TwinX\nagentMode: ${mode}\n---\nBody\n`, 'default');
    const resolved = applyMainOverrides(edited, overridesRepo.withClientDefaults('default', { workspaceDir: '~/TwinX' }));
    assert.equal(resolved.frontmatter.agentMode, mode);
  }

  // Default bundled agent starts at interactive with no DB override.
  assert.equal(loadEffectiveMainAgent('default', overridesRepo.getEffective('default')).frontmatter.agentMode, 'interactive');

  // Explicit DB overrides take precedence over default.md.
  for (const mode of ['autopilot', 'plan', 'shell']) {
    overridesRepo.replaceAll('default', { agentMode: mode });
    assert.equal(overridesRepo.getAll('default').agentMode, mode);
    assert.equal(loadEffectiveMainAgent('default', overridesRepo.getEffective('default')).frontmatter.agentMode, mode);
  }

  // Resetting DB overrides returns to the bundled interactive default.
  overridesRepo.replaceAll('default', {});
  assert.equal(overridesRepo.getAll('default').agentMode, undefined);
  assert.equal(loadEffectiveMainAgent('default', overridesRepo.getEffective('default')).frontmatter.agentMode, 'interactive');
});

test('Console Frontmatter Reference popover documents interactive as default without stale auto-approve claims', () => {
  const appJs = readFileSync(APP_JS_PATH, 'utf8');
  const start = appJs.indexOf("h('div', { class: 'fm-section-title' }, 'agentMode')");
  assert.ok(start > 0, 'expected agentMode section in Frontmatter Reference popover');
  const section = appJs.slice(start, start + 900);
  assert.match(section, /'interactive'[\s\S]*default/);
  assert.doesNotMatch(section, /worker auto-approves/i);
  assert.doesNotMatch(section, /hangs unattended/i);
  assert.doesNotMatch(section, /always auto-approves/i);
});

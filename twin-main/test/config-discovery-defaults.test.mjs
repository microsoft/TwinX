// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import express from 'express';
import { openDb, migrate } from '../dist/db.js';
import { applyMainOverrides, loadEffectiveMainAgent, loadMainAgent } from '../dist/agent-files/index.js';
import { resolveMcpServers } from '../dist/agent/builtin-mcp.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { registerWebRoutes } from '../dist/web/server.js';

test('default main agent and MainFmSchema default enableConfigDiscovery to false', () => {
  const def = loadMainAgent('default');
  assert.equal(def.frontmatter.enableConfigDiscovery, false);

  // When enableConfigDiscovery is omitted from raw frontmatter, schema default must resolve to false.
  const omittedRaw = `---\ndisplayName: Minimal Twin\nworkspaceDir: "~/TwinX"\n---\nHello\n`;
  const parsed = applyMainOverrides(
    { ...def, raw: omittedRaw },
    { workspaceDir: '~/TwinX' },
  );
  assert.equal(parsed.frontmatter.enableConfigDiscovery, false);
});

test('ConversationWorker defaults enableConfigDiscovery to false while preserving built-in tools, explicit roots, and WorkIQ MCP', async (t) => {
  const workiqServer = resolveMcpServers(['workiq']).servers.workiq;
  const customTool = { name: 'twin_probe_tool', description: 'probe', parameters: {}, handler: async () => ({}) };
  const skillDir = join(tmpdir(), 'twinx-explicit-skills');
  const instructionDir = join(tmpdir(), 'twinx-explicit-instructions');

  const worker = new ConversationWorker({
    conversationId: 'conv-config-discovery-default',
    isOwnerPersonal: true,
    copilotConnectorsEnabled: true,
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    tools: [customTool],
    skillDirectories: [skillDir],
    instructionDirectories: [instructionDir],
    mcpServers: { workiq: workiqServer },
    builtinMcpIds: ['workiq'],
  });
  t.after(() => worker.shutdown());

  const cfg = worker.buildSessionConfig();
  assert.equal(cfg.enableConfigDiscovery, false);
  assert.deepEqual(cfg.tools?.definitions?.map((tool) => tool.name), ['twin_probe_tool']);
  assert.deepEqual(cfg.skills?.directories, [skillDir]);
  assert.deepEqual(cfg.instructions?.directories, [instructionDir]);
  assert.deepEqual(cfg.mcp?.servers?.workiq, workiqServer);
  assert.equal(cfg.experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
});

test('explicit owner opt-in via Console overrides API persists enableConfigDiscovery across DB reopen and resets cleanly', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-config-discovery-'));
  const dbPath = join(dir, 'twin.db');
  const db = openDb(dbPath);
  let reopenedDb = null;
  let server = null;

  try {
    migrate(db);
    const mainOverrides = new MainAgentOverridesRepo(db);
    const app = express();
    app.use(express.json());
    registerWebRoutes(app, { log: () => {}, mainOverrides });
    server = await new Promise((resolve) => {
      const s = app.listen(0, '127.0.0.1', () => resolve(s));
    });

    const base = `http://127.0.0.1:${server.address().port}`;
    const getOverrides = async () => (await fetch(`${base}/api/twin/agents/main/default/overrides`)).json();
    const putOverrides = async (overrides) => fetch(`${base}/api/twin/agents/main/default/overrides`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ overrides }),
    });

    const initial = await getOverrides();
    assert.equal(initial.defaults.enableConfigDiscovery, false);
    assert.equal(initial.effective.enableConfigDiscovery, false);
    assert.equal(initial.overrides.enableConfigDiscovery, undefined);

    const optInRes = await putOverrides({ enableConfigDiscovery: true });
    assert.equal(optInRes.status, 200);
    const optedIn = await getOverrides();
    assert.equal(optedIn.defaults.enableConfigDiscovery, false);
    assert.equal(optedIn.overrides.enableConfigDiscovery, true);
    assert.equal(optedIn.effective.enableConfigDiscovery, true);

    // Simulate process restart by closing and reopening SQLite.
    db.close();
    reopenedDb = openDb(dbPath);
    const reopenedRepo = new MainAgentOverridesRepo(reopenedDb);
    assert.equal(
      loadEffectiveMainAgent('default', reopenedRepo.getEffective('default')).frontmatter.enableConfigDiscovery,
      true,
    );

    // Clearing overrides reverts to default false.
    reopenedRepo.replaceAll('default', {});
    assert.equal(
      loadEffectiveMainAgent('default', reopenedRepo.getEffective('default')).frontmatter.enableConfigDiscovery,
      false,
    );
  } finally {
    if (server) {
      server.closeAllConnections();
      await new Promise((resolve) => server.close(resolve));
    }
    if (reopenedDb?.open) reopenedDb.close();
    if (db.open) db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// main_agent_overrides table — per-slug runtime overrides layered on top of
// the agents/main/<slug>.md frontmatter defaults.
//
// The .md file is the DEFAULT (a repo file, shared across deployments). This
// table is the OVERRIDE layer the settings page writes to, so the owner can
// change a few SessionConfig knobs per-deployment WITHOUT mutating the prompt
// file. applyMainOverrides() (agent-files/index.ts) merges these on top of the
// file frontmatter at worker spawn. Sparse: only explicitly-set keys have a
// row; every other field inherits the file default.

import type { Database } from 'better-sqlite3';

interface OverrideRow {
  key: string;
  value_json: string;
}

export class MainAgentOverridesRepo {
  constructor(private readonly db: Database, private readonly clientDefaultMode?: 'interactive') {}

  withClientDefaults(slug: string, overrides: Record<string, unknown> = {}): Record<string, unknown> {
    return slug === 'default' && this.clientDefaultMode === 'interactive'
      ? { agentMode: this.clientDefaultMode, ...overrides }
      : overrides;
  }

  getEffective(slug: string): Record<string, unknown> {
    return this.withClientDefaults(slug, this.getAll(slug));
  }

  /**
   * Return the sparse override object for a slug: { <key>: <parsed value> }.
   * Only keys the owner explicitly set are present; everything else inherits
   * the .md default. Rows with un-parseable JSON are skipped defensively.
   */
  getAll(slug: string): Record<string, unknown> {
    const rows = this.db
      .prepare(`SELECT key, value_json FROM main_agent_overrides WHERE slug = ?`)
      .all(slug) as OverrideRow[];
    const out: Record<string, unknown> = {};
    for (const r of rows) {
      try {
        out[r.key] = JSON.parse(r.value_json);
      } catch {
        // Skip corrupt rows rather than crashing worker spawn.
      }
    }
    return out;
  }

  /**
   * Replace the entire override set for a slug in one transaction. Keys absent
   * from `overrides` are deleted (back to inheriting the .md default); keys
   * present are upserted. Pass `{}` to clear all overrides for the slug.
   */
  replaceAll(slug: string, overrides: Record<string, unknown>): void {
    const now = Date.now();
    const del = this.db.prepare(`DELETE FROM main_agent_overrides WHERE slug = ?`);
    const ins = this.db.prepare(
      `INSERT INTO main_agent_overrides (slug, key, value_json, updated_at) VALUES (?, ?, ?, ?)`,
    );
    const tx = this.db.transaction((obj: Record<string, unknown>) => {
      del.run(slug);
      for (const [key, value] of Object.entries(obj)) {
        if (value === undefined) continue;
        ins.run(slug, key, JSON.stringify(value), now);
      }
    });
    tx(overrides);
  }
}

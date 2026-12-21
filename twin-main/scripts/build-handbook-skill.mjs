// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const SLUG_RE = /^[a-z0-9]+(?:-[a-z0-9]+)*$/;

const SKILL_DESCRIPTION = 'Use for Twin product questions, feature recommendations, bot rename/icons or Teams name caching, commands, setup, and troubleshooting; skip unrelated tasks.';

const SKILL_INTRO = `---
name: twin-handbook
description: ${SKILL_DESCRIPTION}
---

# Twin Handbook

Use \`get_twin_handbook\` to read full bundled chapters for features, setup, usage, bot rename/icons, commands, and troubleshooting (works offline and under restricted tool policies). Before detailed advice, read the full chapter and cite its link when available. Read a focused chapter directly from the index below; use \`feature-guide\` to choose between features.

Task first. Recommend at most one relevant feature with its benefit and verified entry point; respect declines and stop requests.

On owner turns, inspect relevant \`twin_settings\` master/child controls and conversation scope. Prefer \`active\`, otherwise \`configured\` plus activation details. Missing overrides are not Off; bot defaults do not prove conversation state. Suggest enabling only when confirmed Off; qualify unknown state, use enabled features, and explain pending activation rather than suggest re-enabling.

For editing this bot's Teams display name or icons (as opposed to a conversational nickname), direct owners to **Console > Settings > Connection & identity > Bot identity & Portal** or the home Twin Portal (\`/portal/bots/<botAppId>/edit\`) — never \`twin_settings\` or the local prompt editor — and consult \`updates-and-maintenance\` for Azure Bot Service sync, Teams package upload, and Teams' 24+ hour bot-name cache refresh steps.

Report documentation gaps, not feature nonexistence. Documentation proves neither session availability nor authorization. Discovery grants no consent to act; retain operation-specific approval rules.

## Chapters (\`get_twin_handbook({ slug })\` or \`references/<slug>.md\`)
`;

function renderChapterIndex(chapters) {
  const sections = [];
  const bySection = new Map();
  for (const chapter of chapters) {
    let list = bySection.get(chapter.section);
    if (!list) {
      list = [];
      bySection.set(chapter.section, list);
      sections.push([chapter.section, list]);
    }
    list.push(chapter);
  }
  return sections
    .map(([section, items]) => [
      `### ${section}`,
      ...items.map(c => `- \`${c.slug}\` — **${c.title}**: ${c.summary}`),
    ].join('\n'))
    .join('\n\n');
}

/**
 * Build the isolated standard `dist/skills/twin-handbook/` skill directory
 * (`SKILL.md` + `references/<slug>.md`) and `dist/handbook/contents.json`
 * from the single source of truth in `twin-relay/handbook/`.
 */
export function buildHandbookSkill(twinMainRoot) {
  const sourceDir = join(twinMainRoot, '..', 'twin-relay', 'handbook');
  const contentsPath = join(sourceDir, 'contents.json');
  if (!existsSync(contentsPath)) {
    throw new Error(`build-handbook-skill: missing handbook source at ${contentsPath}`);
  }
  const rawContents = JSON.parse(readFileSync(contentsPath, 'utf8'));
  if (!Array.isArray(rawContents) || rawContents.length === 0) {
    throw new Error('build-handbook-skill: contents.json must be a non-empty array');
  }

  const seen = new Set();
  const chapters = [];
  const hash = createHash('sha256');
  const skillDir = join(twinMainRoot, 'dist', 'skills', 'twin-handbook');
  const refsDir = join(skillDir, 'references');
  const indexDir = join(twinMainRoot, 'dist', 'handbook');

  rmSync(skillDir, { recursive: true, force: true });
  mkdirSync(refsDir, { recursive: true });
  mkdirSync(indexDir, { recursive: true });

  for (const entry of rawContents) {
    if (!entry || typeof entry !== 'object') throw new Error('build-handbook-skill: invalid chapter entry');
    const { slug, title, summary, section } = entry;
    if (typeof slug !== 'string' || !SLUG_RE.test(slug)) throw new Error(`build-handbook-skill: invalid slug "${slug}"`);
    if (seen.has(slug)) throw new Error(`build-handbook-skill: duplicate slug "${slug}"`);
    if (typeof title !== 'string' || !title.trim()) throw new Error(`build-handbook-skill: missing title for "${slug}"`);
    if (typeof summary !== 'string') throw new Error(`build-handbook-skill: invalid summary for "${slug}"`);
    if (typeof section !== 'string' || !section.trim()) throw new Error(`build-handbook-skill: missing section for "${slug}"`);
    seen.add(slug);

    const srcFile = join(sourceDir, `${slug}.md`);
    if (!existsSync(srcFile)) continue;
    const markdown = readFileSync(srcFile, 'utf8');
    if (!markdown.trim()) throw new Error(`build-handbook-skill: empty chapter markdown ${srcFile}`);

    copyFileSync(srcFile, join(refsDir, `${slug}.md`));
    const item = { slug, title: title.trim(), summary: summary.trim(), section: section.trim() };
    chapters.push(item);
    hash.update(JSON.stringify(item));
    hash.update('\0');
    hash.update(markdown, 'utf8');
    hash.update('\0');
  }

  const revision = hash.digest('hex');
  writeFileSync(join(skillDir, 'SKILL.md'), `${SKILL_INTRO}\n${renderChapterIndex(chapters)}\n`, 'utf8');
  writeFileSync(join(indexDir, 'contents.json'), `${JSON.stringify({ revision, chapters }, null, 2)}\n`, 'utf8');
  return { revision, count: chapters.length, skillDir, indexDir };
}

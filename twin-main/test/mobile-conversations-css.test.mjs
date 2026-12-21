// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const staticDir = join(dirname(fileURLToPath(import.meta.url)), '..', 'src', 'web', 'static');

test('mobile conversations status pill-toggle stays single-line and fits inside narrow cells', () => {
  const baseCss = readFileSync(join(staticDir, 'styles-base.css'), 'utf8');
  const pagesCss = readFileSync(join(staticDir, 'styles-pages.css'), 'utf8');

  const pillRule = pagesCss.match(/table \.pill-toggle\s*\{([^}]+)\}/)?.[1];
  assert.ok(pillRule, 'missing table .pill-toggle rule');
  assert.match(pillRule, /\bwhite-space:\s*nowrap\b/);
  assert.match(pillRule, /\boverflow-wrap:\s*normal\b/);
  const minWidthPx = Number(pillRule.match(/\bmin-width:\s*(\d+)px\b/)?.[1]);
  assert.ok(minWidthPx >= 44, 'pill-toggle should preserve touch-friendly min-width');

  // Locate the @media (max-width: 600px) block that defines mobile .conversations-table widths.
  const mediaMatches = [...pagesCss.matchAll(/@media\s*\(max-width:\s*600px\)\s*\{/g)];
  let mobileBlock = '';
  for (const m of mediaMatches) {
    let depth = 1;
    let i = m.index + m[0].length;
    while (i < pagesCss.length && depth > 0) {
      if (pagesCss[i] === '{') depth++;
      else if (pagesCss[i] === '}') depth--;
      i++;
    }
    const candidate = pagesCss.slice(m.index + m[0].length, i - 1);
    if (candidate.includes('.conversations-table .col-status')) {
      mobileBlock = candidate;
      break;
    }
  }
  assert.ok(mobileBlock, 'missing @media (max-width: 600px) .conversations-table block');

  const readPct = (cls) => {
    const match = mobileBlock.match(new RegExp(`\\.conversations-table\\s+\\.${cls}\\s*\\{[^}]*\\bwidth:\\s*(\\d+(?:\\.\\d+)?)%`));
    assert.ok(match, `missing mobile width for .conversations-table .${cls}`);
    return Number(match[1]);
  };
  const primaryPct = readPct('col-primary');
  const childrenPct = readPct('col-children');
  const statusPct = readPct('col-status');
  const timePct = readPct('col-time');
  assert.equal(primaryPct + childrenPct + statusPct + timePct, 100, 'mobile .conversations-table columns must sum to 100%');

  const resolvePx = (value) => {
    const varMatch = value.match(/^var\((--[\w-]+)\)$/);
    const raw = varMatch
      ? baseCss.match(new RegExp(`${varMatch[1]}:\\s*(\\d+(?:\\.\\d+)?)px`))?.[1]
      : value.match(/^(\d+(?:\.\d+)?)px$/)?.[1];
    assert.ok(raw != null, `unable to resolve px value: ${value}`);
    return Number(raw);
  };
  const tdPadToken = mobileBlock.match(/\.conversations-table\s+td\.col-status\s*\{[^}]*\bpadding-inline:\s*([^;}\s]+)/)?.[1];
  assert.ok(tdPadToken, 'mobile .conversations-table td.col-status must tighten padding-inline');
  assert.match(mobileBlock, /\.conversations-table\s+th\.col-status[^{]*\{[^}]*\bpadding-inline:/, 'mobile th.col-status should share tightened padding-inline');
  const btnPadToken = mobileBlock.match(/\.conversations-table\s+\.pill-toggle\s*\{[^}]*\bpadding-inline:\s*([^;}\s]+)/)?.[1];
  assert.ok(btnPadToken, 'mobile .conversations-table .pill-toggle must tighten padding-inline');

  // Verify 375px mobile viewport budget: 375 - 24 (page padding) - 2 (table border) = 349px inner table width.
  const tdPadInline = resolvePx(tdPadToken);
  const btnPadInline = resolvePx(btnPadToken);
  const statusContentAt375 = (349 * statusPct) / 100 - 2 * tdPadInline;
  const pillInnerTextWidth = minWidthPx - 2 * btnPadInline - 2; // 2px border
  assert.ok(
    statusContentAt375 >= minWidthPx,
    `td.col-status content width at 375px (${statusContentAt375.toFixed(1)}px) must fit min-width ${minWidthPx}px pill-toggle`,
  );
  assert.ok(
    pillInnerTextWidth >= 24,
    `mobile pill-toggle inner text width (${pillInnerTextWidth}px) must fit "Off" on a single line`,
  );
});

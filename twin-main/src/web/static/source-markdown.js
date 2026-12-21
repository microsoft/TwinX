// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Marked, Renderer } from './vendor/marked.js';
import { escapeHtml } from './presentation.js';

const renderer = new Renderer();
// Preview drafts without executing their HTML or fetching embedded images.
renderer.html = ({ text }) => escapeHtml(text);
renderer.link = function ({ href, title, tokens }) {
  const label = this.parser.parseInline(tokens);
  if (!/^(https?:|mailto:)/i.test(href)) {
    return `${label} <span class="source-link-target">(${escapeHtml(href)})</span>`;
  }
  return `<a href="${escapeHtml(href)}"${title ? ` title="${escapeHtml(title)}"` : ''} target="_blank" rel="noopener noreferrer">${label}</a>`;
};
renderer.image = ({ href, text }) =>
  `<span class="source-link-target">[Image: ${escapeHtml(text)}] (${escapeHtml(href)})</span>`;
renderer.code = ({ text, lang }) => {
  const safeLang = typeof lang === 'string' ? lang.trim().split(/\s+/)[0] : '';
  const classAttr = safeLang ? ` class="language-${escapeHtml(safeLang)}"` : '';
  const label = safeLang ? `${escapeHtml(safeLang)} code block` : 'Code block';
  return `<pre tabindex="0" role="region" aria-label="${label}"><code${classAttr}>${escapeHtml(text)}</code></pre>\n`;
};

const markdown = new Marked({ renderer, async: false, gfm: true });

export function renderSourceMarkdown(text) {
  const frontmatter = text.match(/^---\r?\n(?:[^\n]*\n)*?---(?:\r?\n|$)/);
  if (!frontmatter) return markdown.parse(text);
  const yaml = `<div class="small muted">Frontmatter (YAML)</div><pre tabindex="0" role="region" aria-label="YAML frontmatter"><code class="language-yaml">${escapeHtml(frontmatter[0])}</code></pre>`;
  return yaml + markdown.parse(text.slice(frontmatter[0].length));
}

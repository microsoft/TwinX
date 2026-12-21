// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { mkdirSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import MarkdownIt from 'markdown-it';
import { renderAddToTeamsGuide, renderCollaborationGuide } from '../src/portal/guidance-pages.ts';
import { handbookRevision, handbookToc, parseHandbook } from '../src/portal/handbook.ts';
import { uiGuides } from '../handbook/ui-guides.mjs';
import { renderGuidePage, indexTitle, homeLabel } from '../handbook/layout.mjs';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const source = join(root, 'handbook');
const md = new MarkdownIt({ html: false, linkify: true, typographer: false });
md.renderer.rules.link_open = (tokens, index, options, env, renderer) => {
  const token = tokens[index];
  const href = token.attrGet('href');
  const chapter = href?.match(/^\.\/([a-z0-9-]+)\.md([?#].*)?$/);
  if (chapter) token.attrSet('href', `/portal/guides/${chapter[1]}${chapter[2] ?? ''}`);
  return renderer.renderToken(tokens, index, options);
};
const read = file => readFileSync(file, 'utf8');

export function buildHandbook(destination) {
  const manifest = JSON.parse(read(join(source, 'contents.json')));
  const chapters = manifest.map(c => {
    if (!/^[a-z0-9]+(?:-[a-z0-9]+)*$/.test(c.slug)) throw new Error('Invalid chapter slug');
    let ui = uiGuides[c.slug];
    if (c.slug === 'collaboration') {
      const guide = renderCollaborationGuide();
      const visual = guide.match(/<section class="tg-visual"[\s\S]*?<\/section>/)?.[0];
      const prefixEnd = guide.indexOf('<div class="tg tg-detail">');
      if (!visual || prefixEnd < 0) throw new Error(`Missing primary walkthrough for ${c.slug}`);
      ui = `<section class="hb-scene" aria-label="Teams workflow example">${guide.slice(0, prefixEnd)}<div class="tg tg-detail">${visual.replaceAll('<main ', '<div ').replaceAll('</main>', '</div>')}</div></section>`;
    }
    const parts = read(join(source, `${c.slug}.md`)).split(/^\{\{ui\}\}[ \t]*\r?$/m);
    if (parts.length > 2 || (parts.length === 2 && !ui)) {
      throw new Error(`Invalid UI placement in ${c.slug}`);
    }
    let html = parts.map(part => md.render(part)).join(ui ?? '');
    // These existing scenes remain the source of truth, compiled into the
    // content pack, not called by the live handbook. No relay rebuild required.
    const scene = c.slug === 'add-to-teams' ? renderAddToTeamsGuide() : '';
    if (scene) {
      const illustration = scene
        .replace(/<a class="tg-back"[\s\S]*?<\/a>/, '')
        .replaceAll('<h1>', '<h2>').replaceAll('</h1>', '</h2>')
        .replaceAll('<main ', '<div ').replaceAll('</main>', '</div>')
        .replaceAll('/portal/guidance-assets/', '/portal/handbook-assets/__HANDBOOK_REVISION__/');
      const visual = `<section class="hb-scene" aria-label="Illustrated walkthrough">${illustration}</section>`;
      html += visual;
    }
    return { ...c, html };
  });
  const css = read(join(source, 'handbook.css'));
  let customization = read(join(source, 'customization.html'));
  for (const icon of ['robot', 'fox', 'rocket', 'owl', 'unicorn']) {
    const image = readFileSync(join(root, 'public', 'preset-icons', icon, 'color-192.png')).toString('base64');
    customization = customization.replaceAll(`__CT_${icon.toUpperCase()}__`, `data:image/png;base64,${image}`);
  }
  const template = read(join(root, 'public', 'index.html'));
  if (template.split('<!--CUSTOMIZATION-->').length !== 2) throw new Error('Homepage requires one customization marker');
  const homeTemplate = template.replace('<!--CUSTOMIZATION-->', `<style>${read(join(source, 'customization.css'))}</style>${customization}<script id="customization-demo">${read(join(source, 'customization.js'))}</script>`);
  if (homeTemplate.split('<!--HANDBOOK_TOC-->').length !== 2) throw new Error('Homepage requires one handbook TOC marker');
  const home = homeTemplate.replace('<!--HANDBOOK_TOC-->', `<style>${css}</style><section class="hb-home" id="handbook" aria-labelledby="handbook-title"><div class="hb-home-intro"><h2 id="handbook-title">Twin handbook</h2><p>Setup, everyday work, collaboration and help. ${chapters.length} focused guides.</p><a href="/portal/guides">Open the handbook &rarr;</a><small>Sign in to read the guides.</small></div><nav aria-label="Handbook table of contents">${handbookToc({ chapters })}</nav></section>`);
  const assets = {};
  for (const file of readdirSync(join(root, 'public', 'portal', 'guidance')).sort()) {
    if (file.endsWith('.png')) assets[file] = readFileSync(join(root, 'public', 'portal', 'guidance', file)).toString('base64');
  }
  for (const chapter of chapters) {
    for (const [, file] of chapter.html.matchAll(/\/portal\/handbook-assets\/__HANDBOOK_REVISION__\/([a-z0-9-]+\.png)/g)) {
      if (!Object.hasOwn(assets, file)) throw new Error(`Missing handbook image: ${file}`);
    }
  }
  const content = { home, css, chapters, assets };
  const chapterPages = Object.fromEntries(chapters.map(chapter => [chapter.slug, renderGuidePage(content, chapter.slug)]));
  const bytes = Buffer.from(JSON.stringify({
    schema: 2, ...content, indexTitle, homeLabel, faviconSvg: read(join(root, 'public', 'favicon.svg')),
    indexHtml: renderGuidePage(content), chapterPages,
  }));
  parseHandbook(bytes);
  mkdirSync(dirname(destination), { recursive: true });
  writeFileSync(destination, bytes);
  const revision = handbookRevision(bytes);
  writeFileSync(join(dirname(destination), 'revision.json'), JSON.stringify({ revision }));
  console.log(`Handbook: ${chapters.length} chapters, ${bytes.length} bytes, revision ${revision}`);
  return revision;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  if (process.argv[2] === '--validate') {
    const bytes = readFileSync(process.argv[3]);
    parseHandbook(bytes);
    if (handbookRevision(bytes) !== process.argv[4]) throw new Error('Handbook checksum mismatch');
    console.log('Handbook schema and checksum valid');
  } else {
    buildHandbook(resolve(process.argv[2] ?? join(root, '.handbook-out', 'book.json')));
  }
}

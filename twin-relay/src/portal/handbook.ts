// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { existsSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { Router, type RequestHandler } from 'express';
import sanitizeHtml from 'sanitize-html';
import { overlayPublicDir, resolvePublicDir } from '../shared/public-dir.js';
import { log } from '../shared/log.js';

export interface HandbookChapter {
  slug: string;
  title: string;
  summary: string;
  html: string;
  section?: string;
}

interface HandbookContent {
  home: string;
  css: string;
  chapters: HandbookChapter[];
  assets: Record<string, string>;
}

export type Handbook = HandbookContent & (
  | { schema: 1 }
  | { schema: 2; indexHtml: string; chapterPages: Record<string, string>; indexTitle: string; homeLabel: string; faviconSvg: string }
);

export const REVISION = /^[a-f0-9]{64}$/;
const SLUG = /^[a-z0-9]+(?:-[a-z0-9]+)*$/;
const MAX_BYTES = 16 * 1024 * 1024;
const cache = new Map<string, { book: Handbook; revision: string }>();

function object(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

export function parseHandbook(bytes: Buffer): Handbook {
  if (bytes.length > MAX_BYTES) throw new Error('Handbook exceeds 16 MiB');
  const value: unknown = JSON.parse(bytes.toString('utf8'));
  if (!object(value) || (value.schema !== 1 && value.schema !== 2) || typeof value.home !== 'string'
    || typeof value.css !== 'string' || !Array.isArray(value.chapters)
    || value.chapters.length === 0 || value.chapters.length > 100 || !object(value.assets)) {
    throw new Error('Invalid handbook schema');
  }
  const chapters: HandbookChapter[] = [];
  const slugs = new Set<string>();
  for (const c of value.chapters) {
    if (!object(c) || typeof c.slug !== 'string' || !SLUG.test(c.slug) || slugs.has(c.slug)
      || typeof c.title !== 'string' || !c.title.trim() || typeof c.summary !== 'string'
      || typeof c.html !== 'string' || !c.html.trim()) throw new Error('Invalid handbook chapter');
    const section = c.section;
    if (section !== undefined && (typeof section !== 'string' || !section.trim() || section.length > 80)) {
      throw new Error('Invalid handbook section');
    }
    slugs.add(c.slug);
    chapters.push({ slug: c.slug, title: c.title, summary: c.summary, html: c.html,
      ...(section === undefined ? {} : { section }) });
  }
  const assets: Record<string, string> = {};
  for (const [name, data] of Object.entries(value.assets)) {
    if (!/^[a-z0-9-]+\.png$/.test(name) || typeof data !== 'string'
      || Buffer.from(data, 'base64').toString('base64') !== data
      || !Buffer.from(data, 'base64').subarray(0, 8).equals(Buffer.from('89504e470d0a1a0a', 'hex'))) {
      throw new Error('Invalid handbook PNG asset');
    }
    assets[name] = data;
  }
  const content = { home: value.home, css: value.css, chapters, assets };
  if (value.schema === 1) return { schema: 1, ...content };
  if (typeof value.indexHtml !== 'string' || !value.indexHtml.trim()
    || typeof value.indexTitle !== 'string' || !value.indexTitle.trim() || value.indexTitle.length > 120
    || typeof value.homeLabel !== 'string' || !value.homeLabel.trim() || value.homeLabel.length > 40
    || typeof value.faviconSvg !== 'string' || !value.faviconSvg.trim().startsWith('<svg')
    || !value.faviconSvg.trim().endsWith('</svg>') || value.faviconSvg.length > 256 * 1024
    || !object(value.chapterPages) || Object.keys(value.chapterPages).length !== chapters.length) {
    throw new Error('Invalid handbook page layout');
  }
  const chapterPages: Record<string, string> = {};
  for (const chapter of chapters) {
    const page = value.chapterPages[chapter.slug];
    if (typeof page !== 'string' || !page.trim()) throw new Error(`Missing handbook page: ${chapter.slug}`);
    chapterPages[chapter.slug] = page;
  }
  return { schema: 2, ...content, indexHtml: value.indexHtml, chapterPages, indexTitle: value.indexTitle, homeLabel: value.homeLabel, faviconSvg: value.faviconSvg };
}

export function handbookRevision(bytes: Buffer): string {
  return createHash('sha256').update(bytes).digest('hex');
}

function readPack(file: string, expected?: string): { book: Handbook; revision: string } {
  const info = statSync(file);
  if (info.size > MAX_BYTES) throw new Error('Handbook exceeds 16 MiB');
  const key = `${file}:${expected ?? 'bundled'}:${info.mtimeMs}:${info.size}`;
  const cached = cache.get(key);
  if (cached) return cached;
  const bytes = readFileSync(file);
  const revision = handbookRevision(bytes);
  if (expected && expected !== revision) throw new Error('Handbook revision checksum mismatch');
  const book = parseHandbook(bytes);
  if (cache.size >= 2) cache.delete(cache.keys().next().value!);
  cache.set(key, { book, revision });
  return { book, revision };
}

export function loadHandbook(): { book: Handbook; revision: string } {
  const root = join(overlayPublicDir(), 'handbook');
  const active = join(root, 'active.json');
  // The pointer is read every request. Missing is the initial bundled state;
  // a corrupt pointer or pack is an error, never a silent rollback.
  if (!existsSync(active)) return readPack(join(resolvePublicDir(import.meta.url), 'handbook', 'book.json'));
  if (statSync(active).size > 256) throw new Error('Invalid handbook pointer size');
  const pointer: unknown = JSON.parse(readFileSync(active, 'utf8'));
  if (!object(pointer) || typeof pointer.revision !== 'string' || !REVISION.test(pointer.revision)) {
    throw new Error('Invalid handbook active revision');
  }
  return readPack(join(root, 'releases', `${pointer.revision}.json`), pointer.revision);
}

export function loadHandbookAsset(revision: string, name: string): Buffer | null {
  if (!REVISION.test(revision) || !/^[a-z0-9-]+\.png$/.test(name)) return null;
  const file = join(overlayPublicDir(), 'handbook', 'releases', `${revision}.json`);
  const snapshot = existsSync(file)
    ? readPack(file, revision)
    : readPack(join(resolvePublicDir(import.meta.url), 'handbook', 'book.json'));
  if (snapshot.revision !== revision || !Object.hasOwn(snapshot.book.assets, name)) return null;
  return Buffer.from(snapshot.book.assets[name], 'base64');
}

export function escapeHandbook(value: string): string {
  return value.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!);
}

export function handbookToc(book: Pick<Handbook, 'chapters'>, current?: string): string {
  const chapterLink = (c: HandbookChapter, i: number) =>
    `<li><a href="/portal/guides/${c.slug}"${current === c.slug ? ' aria-current="page"' : ''}><span class="hb-number">${String(i + 1).padStart(2, '0')}</span><span><strong>${escapeHandbook(c.title)}</strong><small>${escapeHandbook(c.summary)}</small></span><span aria-hidden="true">&rarr;</span></a></li>`;
  if (!book.chapters.some(c => c.section)) {
    return `<ol class="hb-toc">${book.chapters.map(chapterLink).join('')}</ol>`;
  }
  const groups: { section: string | undefined; links: string[] }[] = [];
  for (const [i, chapter] of book.chapters.entries()) {
    let group = groups.at(-1);
    if (!group || group.section !== chapter.section) {
      group = { section: chapter.section, links: [] };
      groups.push(group);
    }
    group.links.push(chapterLink(chapter, i));
  }
  const selectedSection = book.chapters.find(c => c.slug === current)?.section ?? groups[0]?.section;
  return `<ol class="hb-toc">${groups.map(group => {
    const chapters = `<ol class="hb-toc-chapters">${group.links.join('')}</ol>`;
    return `<li class="hb-toc-group">${group.section
      ? `<details${group.section === selectedSection ? ' open' : ''}><summary><h2>${escapeHandbook(group.section)}</h2></summary>${chapters}</details>`
      : chapters}</li>`;
  }).join('')}</ol>`;
}

export function handbookBody(book: Handbook, revision: string, slug?: string): string | null {
  if (book.schema === 2) {
    const page = slug === undefined ? book.indexHtml
      : Object.hasOwn(book.chapterPages, slug) ? book.chapterPages[slug] : undefined;
    return page?.replaceAll('__HANDBOOK_REVISION_SHORT__', revision.slice(0, 12))
      .replaceAll('__HANDBOOK_REVISION__', revision) ?? null;
  }
  // Version-one packs remain readable for rollback across the layout cutover.
  const index = book.chapters.findIndex(c => c.slug === slug);
  if (slug && index < 0) return null;
  const chapter = book.chapters[index];
  const navLink = (c: HandbookChapter | undefined, label: string) => c
    ? `<a href="/portal/guides/${c.slug}"><small>${label}</small>${escapeHandbook(c.title)} &rarr;</a>` : '<span></span>';
  const content = chapter
    ? `<header class="hb-heading"><p class="hb-eyebrow">Twin handbook / Chapter ${String(index + 1).padStart(2, '0')}</p><h1>${escapeHandbook(chapter.title)}</h1><p>${escapeHandbook(chapter.summary)}</p></header><div class="hb-prose">${chapter.html.replaceAll('__HANDBOOK_REVISION__', revision)}</div><nav class="hb-pagination" aria-label="Chapter navigation">${navLink(book.chapters[index - 1], 'Previous')}${navLink(book.chapters[index + 1], 'Next')}</nav>`
    : `<header class="hb-heading"><h1>Twin handbook</h1><p>Create your bot, connect Teams, and choose a workflow.</p></header><a class="hb-start" href="/portal/guides/${book.chapters[0].slug}">Start here &rarr;</a>`;
  return `<style>${book.css}</style><div class="hb-book" data-handbook-revision="${revision}"><a class="hb-back" href="/#handbook">Twin home &larr;</a><div class="hb-layout"><aside class="hb-sidebar"><details open><summary>In this handbook</summary><nav aria-label="Handbook chapters">${handbookToc(book, slug)}</nav></details></aside><article class="hb-article">${content}<p class="hb-edition">Content edition ${revision.slice(0, 12)} &middot; <a href="/portal/guides">All chapters</a></p></article></div></div>`;
}

export const handbookRoute = (handler: RequestHandler): RequestHandler => async (req, res, next) => {
  try {
    await handler(req, res, next);
  } catch (error) {
    log.error('[handbook] content unavailable', { route: req.path, error: error instanceof Error ? error.stack : String(error) });
    if (req.query.format === 'json') {
      res.status(503).json({ ok: false, error: 'HANDBOOK_UNAVAILABLE', message: 'The handbook is temporarily unavailable.' });
    } else {
      res.status(503).type('text/plain').send('The handbook is temporarily unavailable. Please try again shortly.');
    }
  }
};

export const serveHandbookJson: RequestHandler = handbookRoute((req, res, next) => {
  if (req.query.format !== 'json') { next(); return; }
  const { book, revision } = loadHandbook();
  res.set('Cache-Control', 'private, no-store').set('X-Handbook-Revision', revision);
  const describe = ({ slug, title, summary }: HandbookChapter) => ({ slug, title, summary });
  if (req.params.slug === undefined) {
    res.json({ ok: true, revision, chapters: book.chapters.map(describe) });
    return;
  }
  const chapter = book.chapters.find(chapter => chapter.slug === req.params.slug);
  if (!chapter) {
    res.status(404).json({ ok: false, error: 'CHAPTER_NOT_FOUND', message: 'Handbook chapter not found.' });
    return;
  }
  const html = sanitizeHtml(chapter.html.replaceAll('__HANDBOOK_REVISION__', revision), {
    nonTextTags: ['style', 'script', 'svg', 'textarea', 'option'],
  });
  res.json({ ok: true, revision, chapter: { ...describe(chapter), html } });
});

export function createProductPage(): RequestHandler {
  return handbookRoute(async (_req, res) => {
    const { book, revision } = loadHandbook();
    res.status(200)
      .set('Cache-Control', 'private, no-store').set('X-Handbook-Revision', revision)
      .set('X-Handbook-Schema-Max', '2')
      .type('html').send(book.home);
  });
}

export function createProductPagesRouter(requireSession: RequestHandler): Router {
  const router = Router();
  router.get('/', requireSession, createProductPage());
  return router;
}

export const serveHandbookHome: RequestHandler = createProductPage();

export const serveHandbookFavicon: RequestHandler = handbookRoute((_req, res) => {
  const { book, revision } = loadHandbook();
  const svg = book.schema === 2 ? book.faviconSvg
    : readFileSync(join(resolvePublicDir(import.meta.url), 'favicon.svg'), 'utf8');
  res.set('Cache-Control', 'no-cache').set('X-Handbook-Revision', revision)
    .set('Content-Security-Policy', "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'; sandbox")
    .type('image/svg+xml').send(svg);
});

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { escapeHandbook, handbookToc } from '../src/portal/handbook.ts';

export const indexTitle = 'Twin handbook';
export const homeLabel = 'home';

// Compiled into each content pack, never imported by the running relay.
export function renderGuidePage(book, slug) {
  const index = book.chapters.findIndex(c => c.slug === slug);
  const chapter = book.chapters[index];
  if (slug && !chapter) throw new Error(`Unknown handbook chapter: ${slug}`);
  const link = (c, label) => c
    ? `<a href="/portal/guides/${c.slug}"><small>${label}</small>${escapeHandbook(c.title)} &rarr;</a>` : '<span></span>';
  const content = chapter
    ? `<header class="hb-heading"><p class="hb-eyebrow">Twin handbook / Chapter ${String(index + 1).padStart(2, '0')}</p><h1>${escapeHandbook(chapter.title)}</h1><p>${escapeHandbook(chapter.summary)}</p></header><div class="hb-prose">${chapter.html}</div><nav class="hb-pagination" aria-label="Chapter navigation">${link(book.chapters[index - 1], 'Previous')}${link(book.chapters[index + 1], 'Next')}</nav>`
    : `<header class="hb-heading"><h1>${escapeHandbook(indexTitle)}</h1><p>Create your bot, connect Teams, and choose a workflow.</p></header><a class="hb-start" href="/portal/guides/${book.chapters[0].slug}">Start here &rarr;</a>`;
  return `<style>${book.css}</style><div class="hb-book" data-handbook-revision="__HANDBOOK_REVISION__"><a class="hb-back" href="/#handbook">${escapeHandbook(homeLabel)} &larr;</a><div class="hb-layout"><aside class="hb-sidebar"><details open><summary>In this handbook</summary><nav aria-label="Handbook chapters">${handbookToc(book, slug)}</nav></details></aside><article class="hb-article">${content}<p class="hb-edition">Content edition __HANDBOOK_REVISION_SHORT__ &middot; <a href="/portal/guides">All chapters</a></p></article></div></div>`;
}

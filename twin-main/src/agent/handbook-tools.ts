// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';

const log = getLogger('handbook-tools');
const PAGE_SIZE = 5;
const slugSchema = z.string().min(1).max(120).regex(/^[a-z0-9]+(?:-[a-z0-9]+)*$/);
const argumentsSchema = z.object({
  query: z.string().trim().min(1).max(256).optional(),
  slug: slugSchema.optional(),
  offset: z.number().int().min(0).optional(),
}).strict().refine(args => !args.slug || (args.query === undefined && args.offset === undefined), {
  message: 'Use slug alone to read a chapter, or query and offset to search the contents.',
});
const chapterSchema = z.object({
  slug: slugSchema,
  title: z.string().min(1),
  summary: z.string(),
});
const revisionSchema = z.string().regex(/^[a-f0-9]{64}$/);
const localIndexSchema = z.object({
  revision: revisionSchema,
  chapters: z.array(chapterSchema).min(1).max(100),
});

function resolveDistRoot(): string {
  const parent = dirname(dirname(fileURLToPath(import.meta.url)));
  if (existsSync(join(parent, 'skills', 'twin-handbook', 'SKILL.md'))) return parent;
  const fallback = join(dirname(parent), 'dist');
  if (existsSync(join(fallback, 'skills', 'twin-handbook', 'SKILL.md'))) return fallback;
  return parent;
}

export const BUILTIN_SKILLS_DIR = join(resolveDistRoot(), 'skills');

export function mergeSkillDirectories(builtinDir: string, configured?: readonly string[]): string[] {
  const dirs = [builtinDir, ...(configured ?? [])].filter(dir => typeof dir === 'string' && dir.trim().length > 0);
  return [...new Set(dirs)];
}

function normalizeGuidesBaseUrl(portalBaseUrl?: string | null): string {
  if (!portalBaseUrl || !portalBaseUrl.trim()) return '';
  try {
    const normalized = portalBaseUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:');
    return new URL('/portal/guides', new URL(normalized).origin).href;
  } catch {
    return '';
  }
}

export function createLocalHandbookReader(opts?: {
  portalBaseUrl?: string | null;
  distRoot?: string;
}): (slug?: string) => Promise<{ data: unknown; sourceUrl: string }> {
  const distRoot = opts?.distRoot ?? resolveDistRoot();
  const guidesBaseUrl = normalizeGuidesBaseUrl(opts?.portalBaseUrl);
  return async (slug?: string) => {
    const indexPath = join(distRoot, 'handbook', 'contents.json');
    const index = localIndexSchema.parse(JSON.parse(readFileSync(indexPath, 'utf8')));
    if (slug !== undefined) {
      const safeSlug = slugSchema.parse(slug);
      const chapter = index.chapters.find(entry => entry.slug === safeSlug);
      if (!chapter) throw new Error(`No bundled Handbook chapter matches slug "${safeSlug}".`);
      const markdown = readFileSync(join(distRoot, 'skills', 'twin-handbook', 'references', `${safeSlug}.md`), 'utf8');
      if (!markdown.trim()) throw new Error(`Bundled Handbook chapter "${safeSlug}" is empty.`);
      const sourceUrl = guidesBaseUrl ? `${guidesBaseUrl}/${encodeURIComponent(safeSlug)}` : '';
      return {
        data: { ok: true, revision: index.revision, chapter: { ...chapter, markdown } },
        sourceUrl,
      };
    }
    return {
      data: { ok: true, revision: index.revision, chapters: index.chapters },
      sourceUrl: guidesBaseUrl,
    };
  };
}

export function buildHandbookTools(input: {
  conversationId: string;
  readHandbook?: (slug?: string) => Promise<{ data: unknown; sourceUrl: string }>;
  portalBaseUrl?: string | null;
  distRoot?: string;
}): Tool[] {
  const readHandbook = input.readHandbook ?? createLocalHandbookReader({
    portalBaseUrl: input.portalBaseUrl,
    distRoot: input.distRoot,
  });
  const defaultSource = input.readHandbook ? 'active-handbook' : 'bundled-handbook';
  return [{
    name: 'get_twin_handbook',
    defer: 'never',
    description: 'Read the bundled Twin Handbook for this Twin version: permanent feature, setup, usage, bot identity and troubleshooting guides, independently of Notes. '
      + 'No arguments lists five chapter summaries in handbook order. query searches chapter titles and summaries '
      + '(case-insensitive substring); continue with nextOffset and the same query. '
      + 'Use a returned slug alone to read the complete chapter. '
      + 'Results include the content revision and Portal URLs when configured, not publication dates. Read-only; local and works offline.',
    parameters: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Optional literal title/summary substring.' },
        slug: { type: 'string', description: 'Returned chapter slug, alone, for the complete chapter.' },
        offset: { type: 'integer', minimum: 0, description: 'Use nextOffset to continue the same contents search.' },
      },
      additionalProperties: false,
    },
    skipPermission: true,
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      const fail = (error: string, message: string, cause?: unknown) => {
        log.warn('Handbook lookup failed', {
          conversationId: input.conversationId, toolCallId: invocation.toolCallId, error, message,
          ...(cause instanceof Error ? { stack: cause.stack } : {}),
        });
        return { resultType: 'failure' as const, textResultForLlm: JSON.stringify({ error, message }) };
      };
      const parsed = argumentsSchema.safeParse(raw ?? {});
      if (!parsed.success) return fail('INVALID_ARGUMENTS', parsed.error.message);
      try {
        const args = parsed.data;
        const { data, sourceUrl } = await readHandbook(args.slug);
        if (args.slug) {
          const result = z.object({
            ok: z.literal(true), revision: revisionSchema,
            chapter: z.union([
              chapterSchema.extend({ markdown: z.string().min(1).max(16 * 1024 * 1024) }),
              chapterSchema.extend({ html: z.string().min(1).max(16 * 1024 * 1024) }),
            ]),
          }).parse(data);
          if (result.chapter.slug !== args.slug) return fail('CHAPTER_MISMATCH', 'The Handbook returned a different chapter.');
          const format = 'markdown' in result.chapter ? 'markdown' : 'html';
          return { resultType: 'success', textResultForLlm: JSON.stringify({
            source: format === 'markdown' ? 'bundled-handbook' : defaultSource,
            revision: result.revision,
            chapter: {
              ...result.chapter,
              ...(sourceUrl ? { url: sourceUrl } : {}),
              format,
            },
          }) };
        }
        const result = z.object({
          ok: z.literal(true), revision: revisionSchema, chapters: z.array(chapterSchema).max(100),
        }).parse(data);
        const query = args.query?.toLowerCase() ?? '';
        const chapters = result.chapters.filter(chapter =>
          chapter.title.toLowerCase().includes(query) || chapter.summary.toLowerCase().includes(query));
        const offset = args.offset ?? 0;
        const page = chapters.slice(offset, offset + PAGE_SIZE);
        log.info('Handbook contents searched', {
          conversationId: input.conversationId, toolCallId: invocation.toolCallId,
          revision: result.revision, matched: chapters.length, returned: page.length,
        });
        return { resultType: 'success', textResultForLlm: JSON.stringify({
          source: defaultSource, revision: result.revision, matched: chapters.length,
          chapters: page.map(chapter => ({
            ...chapter,
            ...(sourceUrl ? { url: `${sourceUrl}/${encodeURIComponent(chapter.slug)}` } : {}),
          })),
          ...(offset + page.length < chapters.length ? { nextOffset: offset + page.length } : {}),
        }) };
      } catch (error) {
        return fail('HANDBOOK_READ_FAILED', error instanceof Error ? error.message : 'Could not read the Twin Handbook.', error);
      }
    },
  }];
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import type { ConversationMember } from '../repo/conversation-members.js';
import { getLogger } from '../log.js';

const log = getLogger('conversation-member-tools');
const PAGE_SIZE = 50;
const schema = z.object({
  search: z.string().trim().min(1).max(256).optional(),
  pageToken: z.string().min(1).max(4096).regex(/^[A-Za-z0-9_-]+$/).optional(),
}).strict();
const cursorSchema = z.object({
  conversationId: z.string(),
  search: z.string().max(256),
  after: z.string().min(1).max(2048),
}).strict();

export function buildConversationMemberTools(input: {
  conversationId: string;
  getMembers: () => ConversationMember[] | undefined;
}): Tool[] {
  return [{
    name: 'conversation_members',
    description: 'List or search people in the current conversation from the local member cache, with exact Teams mention tokens. '
      + 'No arguments returns the first 50 people. Copy returned mention tokens rather than inventing IDs. '
      + 'This does not refresh Teams or search other conversations. Bots are listed by peer_network.',
    parameters: {
      type: 'object',
      properties: {
        search: { type: 'string', description: 'Optional case-insensitive display-name substring.' },
        pageToken: {
          type: 'string',
          description: 'Use nextPageToken to continue. Omit search to reuse the previous search.',
        },
      },
      additionalProperties: false,
    },
    skipPermission: true,
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      const fail = (error: string, message: string, cause?: unknown) => {
        log.warn('conversation member lookup failed', {
          conversationId: input.conversationId, toolCallId: invocation.toolCallId,
          error, message, ...(cause instanceof Error ? { stack: cause.stack } : {}),
        });
        return { resultType: 'failure' as const, textResultForLlm: JSON.stringify({ error, message }) };
      };
      const parsed = schema.safeParse(raw ?? {});
      if (!parsed.success) return fail('INVALID_ARGUMENTS', parsed.error.message);
      const args = parsed.data;
      let search = args.search?.toLowerCase() ?? '';
      let after = '';
      if (args.pageToken) {
        try {
          const cursor = cursorSchema.parse(JSON.parse(Buffer.from(args.pageToken, 'base64url').toString('utf8')));
          if (cursor.conversationId !== input.conversationId
            || (args.search !== undefined && cursor.search !== search)) {
            return fail('INVALID_PAGE_TOKEN', 'The page token belongs to a different conversation or search.');
          }
          search = cursor.search;
          after = cursor.after;
        } catch (err) {
          return fail('INVALID_PAGE_TOKEN', 'Invalid page token. Start again without pageToken.', err);
        }
      }

      let members: ConversationMember[] | undefined;
      try {
        members = input.getMembers();
      } catch (err) {
        return fail('MEMBERS_READ_FAILED', 'Could not read the local member cache.', err);
      }
      if (!members) return fail('MEMBERS_UNAVAILABLE', 'The local member cache is unavailable.');

      const people = members.filter(member => !member.mri.toLowerCase().startsWith('28:'));
      const matched = people.filter(member => member.displayName.toLowerCase().includes(search));
      // Cursor on the stored primary key, not the mutable last_seen_at order.
      const remaining = matched.filter(member => member.mri > after)
        .sort((a, b) => a.mri < b.mri ? -1 : a.mri > b.mri ? 1 : 0);
      const page = remaining.slice(0, PAGE_SIZE);
      const nextPageToken = remaining.length > PAGE_SIZE
        ? Buffer.from(JSON.stringify({
            conversationId: input.conversationId, search, after: page[page.length - 1]!.mri,
          })).toString('base64url')
        : undefined;

      log.info('conversation members listed', {
        conversationId: input.conversationId, toolCallId: invocation.toolCallId,
        matched: matched.length, returned: page.length, hasMore: !!nextPageToken,
      });
      return {
        resultType: 'success',
        textResultForLlm: JSON.stringify({
          conversationId: input.conversationId,
          source: 'local-cache',
          peopleStatus: 'cached',
          total: people.length,
          matched: matched.length,
          people: page.map(member => ({
            type: 'person',
            displayName: member.displayName,
            identifier: member.aadOid ?? member.mri,
            mention: `@[${member.displayName.replace(/[\[\]]/g, '')}](${member.aadOid ?? member.mri})`,
          })),
          ...(nextPageToken ? { nextPageToken } : {}),
        }),
      };
    },
  }];
}

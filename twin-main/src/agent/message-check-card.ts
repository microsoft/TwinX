// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';

export type MessageCheckNoticeLifecycle = 'superseded' | 'discarded';

export const messageCheckViewSchema = z.object({
  type: z.literal('invoke'), name: z.literal('adaptiveCard/action'),
  conversation: z.object({ id: z.string().min(1) }),
  from: z.object({ id: z.string().min(1), aadObjectId: z.string().min(1) }),
  recipient: z.object({ id: z.string().min(1) }), replyToId: z.string().min(1),
  value: z.object({ action: z.object({
    type: z.literal('Action.Execute'), verb: z.literal('twinMessageCheckView'),
    data: z.object({ noticeId: z.string().min(1).max(256), page: z.number().int().nonnegative().optional() }),
  }) }),
});

function pages(text: string): string[] {
  const result: string[] = [];
  let chunk: string[] = [], bytes = 0;
  for (const char of text) {
    const size = Buffer.byteLength(JSON.stringify(char), 'utf8') - 2;
    if (bytes + size > 12_000) {
      result.push(chunk.join(''));
      chunk = []; bytes = 0;
    }
    chunk.push(char); bytes += size;
  }
  result.push(chunk.join(''));
  return result;
}

export function messageCheckCard(input: {
  noticeId: string; summary: string; botAppId?: string; ownerMri?: string;
  lifecycle?: MessageCheckNoticeLifecycle;
  details?: { draft: string; reason: string; status: string };
  page?: number;
}) {
  const action = (title: string, page = 0) => ({
    type: 'Action.Execute', title, verb: 'twinMessageCheckView',
    data: { noticeId: input.noticeId, page },
  });
  const content = input.details ? pages(
    `${input.summary}\n\nReview reason\n${input.details.reason}\n\nDraft (NOT SENT)\n${input.details.draft}`) : undefined;
  const page = input.page ?? 0;
  if (page < 0 || !Number.isSafeInteger(page) || content && page >= content.length) {
    throw new Error('MESSAGE_CHECK_CARD_PAGE_UNAVAILABLE');
  }
  const lifecycle = input.lifecycle === 'superseded' || input.lifecycle === 'discarded' ? input.lifecycle : undefined;
  const card = {
    type: 'AdaptiveCard', version: '1.4', msteams: { width: 'Full' },
    body: [
      { type: 'TextBlock', text: lifecycle ? `Output check: temporary draft ${lifecycle}` : 'Output check: draft not sent',
        weight: 'Bolder', wrap: true },
      ...(lifecycle ? [{ type: 'TextBlock', wrap: true,
        text: 'This notice concerns an earlier temporary draft, not a final task outcome. The draft was not sent; its original review verdict is unchanged.' }] : []),
      ...(input.details && content ? [
        { type: 'TextBlock', text: `Review status: ${input.details.status}`, wrap: true },
        { type: 'TextBlock', text: `Owner-only details (page ${page + 1}/${content.length})`, weight: 'Bolder', wrap: true },
      ] : []),
      { type: 'TextBlock', text: content ? content[page]! : input.summary, wrap: true },
      ...(!input.details ? [{ type: 'TextBlock', text: 'Only this bot owner can view the withheld draft and content-review rationale.', wrap: true }] : []),
    ],
    ...(content ? { actions: [
      ...(page > 0 ? [action('Previous page', page - 1)] : []),
      ...(page + 1 < content.length ? [action('Next page', page + 1)] : []),
    ] } : {}),
    ...(!input.details ? { refresh: {
      action: action('Refresh card'),
      userIds: input.ownerMri ? [input.ownerMri] : [],
    } } : {}),
  };
  if (Buffer.byteLength(JSON.stringify(card), 'utf8') > 24_000) {
    throw new Error('MESSAGE_CHECK_CARD_TOO_LARGE');
  }
  return card;
}

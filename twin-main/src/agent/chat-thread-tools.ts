// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';

const log = getLogger('chat-thread-tools');
const chatSchema = z.object({
  messageId: z.string().regex(/^\d+$/).describe('A message ID in this chat main to use as the thread root.'),
  title: z.string().trim().min(1).max(200),
  prompt: z.string().trim().min(1).max(16000).describe('Self-contained task prompt, including all background needed by the independent session.'),
}).strict();
export type CreateChatThreadInput = z.infer<typeof chatSchema>;
const channelSchema = z.object({
  title: z.string().trim().min(1).max(200),
  prompt: z.string().trim().min(1).max(16000).describe('Self-contained task prompt, including all background needed by the independent session.'),
}).strict();
export type CreateChannelPostInput = z.infer<typeof channelSchema>;
export interface ChatThreadActor { aadId?: string; botId?: string; source?: string; turnId?: string; name?: string; mri?: string }

type CommonInput = {
  conversationId: string;
  enabled: () => boolean;
  sessionId: () => string | undefined;
  actor: () => ChatThreadActor | undefined;
};

export function buildChatThreadTools(input: CommonInput & (
  | { kind?: 'chat'; create: (args: CreateChatThreadInput, actor: ChatThreadActor) => Promise<unknown> }
  | { kind: 'channel'; create: (args: CreateChannelPostInput, actor: ChatThreadActor) => Promise<unknown> }
)): Tool[] {
  const isChannel = input.kind === 'channel';
  return [{
    name: 'create_chat_thread', defer: 'auto', skipPermission: true,
    description: isChannel
      ? 'Start an independent Copilot task in a new post in this channel. '
        + 'Supply a title and one self-contained prompt with the task and complete background; the current session is not copied. '
        + 'Returns the new post link or the Teams HTTP status/code/message if creation fails. '
        + 'The current bot and channel are fixed.'
      : 'Start an independent Copilot task in a native thread under a message in this chat main. '
        + 'Supply one self-contained prompt with the task and complete background; the main session is not copied. '
        + 'Returns the thread link or the Teams HTTP status/code/message if creation fails. '
        + 'The current bot/chat are fixed.',
    parameters: z.toJSONSchema(isChannel ? channelSchema : chatSchema, { io: 'input' }),
    handler: async (raw: unknown, invocation: ToolInvocation) => {
      try {
        const actor = input.actor();
        if (!input.enabled() || invocation.agentId !== undefined || !invocation.sessionId
          || invocation.sessionId !== input.sessionId() || !actor?.turnId || !(actor.aadId || actor.botId)
          || !['teams', 'web-ui', 'bot'].includes(actor.source ?? '')) {
          throw new Error(isChannel
            ? 'Channel post creation requires the current identified actor in an enabled channel post session.'
            : 'Thread creation requires the current identified actor in an enabled chat main session.');
        }
        const result = input.kind === 'channel'
          ? await input.create(channelSchema.parse(raw), actor)
          : await input.create(chatSchema.parse(raw), actor);
        return { resultType: 'success', textResultForLlm: JSON.stringify(result) };
      } catch (error) {
        const detail = error instanceof Error ? error.message : String(error);
        log.warn('thread creation failed', { conversationId: input.conversationId, detail });
        return { resultType: 'failure', textResultForLlm: JSON.stringify({
          error: 'CHAT_THREAD_FAILED', message: detail,
          ...(error instanceof ChatThreadSendError ? error.delivery : {}),
        }) };
      }
    },
  }];
}

export class ChatThreadSendError extends Error {
  constructor(readonly delivery: { code: string; message: string; httpStatus?: number }, readonly postedMessageId?: string) {
    super(delivery.httpStatus ? `Teams HTTP ${delivery.httpStatus}: ${delivery.message}` : delivery.message);
  }
}

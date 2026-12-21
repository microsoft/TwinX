// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { CopilotSession, SessionEvent, Tool, ToolInvocation } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';
import type { TurnMeta } from './worker.js';

const log = getLogger('native-session-message');
const overrides = new WeakSet<object>();
const fullSessionId = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const SESSION_NAME_RESTORE_EVENT_TYPES: readonly [string, ...string[]] = [
  'tool.execution_start',
  'tool.execution_complete',
];
const SESSION_NAME_RESTORE_PAGE_SIZE = 200;
export const SESSION_MESSAGE_INPUT_SOURCE = 'agent-twin-session-message' as const;
export const SESSION_MESSAGE_TOOL_ID = 'builtin:send_session_message';
export const LIST_SESSIONS_TOOL_ID = 'builtin:list_sessions';
export const SESSION_MANAGEMENT_TOOLS = [
  'send_session_message',
  'list_sessions',
  'create_session',
  'close_session',
] as const;
const listArgsSchema = z.object({
  cwd: z.string().min(1).optional(),
}).strict();
const argsSchema = z.object({
  session_id: z.string().min(1),
  message: z.string().min(1).refine(text => Buffer.byteLength(text, 'utf8') <= 16_384,
    'Message must not exceed 16 KiB'),
}).strict();
export type SessionMessageArgs = z.infer<typeof argsSchema>;
export type SessionMessageResult = { accepted: boolean; targetSessionName?: string; sessionId?: string };
export interface SavedPeerSession {
  sessionId: string;
  name: string;
  cwd: string;
  state: 'cold';
  model?: string;
  parentSessionId?: string;
}
const resolvedResult = z.object({ sessionId: z.string().min(1) });
const resolvedFailure = resolvedResult.extend({ code: z.literal('SESSION_MESSAGE_TARGET_FAILED') });

export function isNativeSessionToolOverride(tool: Tool): boolean {
  return (tool.name === 'send_session_message' || tool.name === 'list_sessions') && overrides.has(tool);
}
export function preserveNativeSessionToolOverride(original: Tool, wrapped: Tool): Tool {
  if (overrides.has(original)) overrides.add(wrapped);
  return wrapped;
}
export function isNativeSessionMessageOverride(tool: Tool): boolean {
  return tool.name === 'send_session_message' && overrides.has(tool);
}
export function preserveNativeSessionMessageOverride(original: Tool, wrapped: Tool): Tool {
  return preserveNativeSessionToolOverride(original, wrapped);
}

export function buildNativeListSessionsTool(options: {
  session: () => CopilotSession | undefined;
  caller: () => TurnMeta | undefined;
  allowed: (caller: TurnMeta | undefined) => boolean;
  isAllowedTarget: (sessionId: string) => boolean;
  savedTargets?: (cwd?: string) => SavedPeerSession[];
}): Tool {
  const tool: Tool = {
    name: 'list_sessions',
    description: 'Lists collaboration sessions owned by this thread. Saved sessions marked cold resume on follow-up. Use the full session ID for reliable follow-up.',
    parameters: z.toJSONSchema(listArgsSchema),
    overridesBuiltInTool: true,
    handler: async (raw, invocation) => {
      const session = options.session();
      const caller = options.caller();
      const args = listArgsSchema.parse(raw ?? {});
      invocation.signal?.throwIfAborted();
      if (!session || session.sessionId !== invocation.sessionId)
        throw new Error('The requesting session is no longer available.');
      const policy = await session.rpc.management.configure({});
      invocation.signal?.throwIfAborted();
      if (options.session() !== session) throw new Error('The requesting session changed.');
      if (!policy.enabled || !policy.list)
        throw new Error('Session listing is disabled for this session.');
      if (!options.allowed(caller))
        throw new Error('The current tool policy does not allow listing sessions.');
      const result = await session.rpc.management.list(args.cwd ? { cwd: args.cwd } : {});
      invocation.signal?.throwIfAborted();
      if (options.session() !== session) throw new Error('The requesting session changed.');
      const selfId = session.sessionId.toLowerCase();
      const liveSessions = result.sessions.filter(peer =>
        peer.sessionId.toLowerCase() !== selfId
        && options.isAllowedTarget(peer.sessionId));
      const liveIds = new Set(liveSessions.map(peer => peer.sessionId.toLowerCase()));
      const savedSessions = policy.scope === 'in-process' && options.savedTargets
        ? options.savedTargets(args.cwd).filter(peer => {
          const id = peer.sessionId.toLowerCase();
          return id !== selfId && !liveIds.has(id) && options.isAllowedTarget(peer.sessionId);
        })
        : [];
      const sessions = [...liveSessions, ...savedSessions];
      log.info('native list_sessions override returned scoped peers', {
        sessionId: invocation.sessionId, toolCallId: invocation.toolCallId,
        visibleCount: sessions.length, savedCount: savedSessions.length,
        filteredOut: result.sessions.length - liveSessions.length,
      });
      return { sessions };
    },
  };
  overrides.add(tool);
  return tool;
}

export function buildNativeSessionMessageTool(options: {
  session: () => CopilotSession | undefined;
  caller: () => TurnMeta | undefined;
  enabled: () => boolean;
  unrestricted: () => boolean;
  allowed: (caller: TurnMeta | undefined) => boolean;
  isAllowedTarget: (sessionId: string) => boolean;
  savedTargets?: () => SavedPeerSession[];
  withTargetOperation?: <T>(sessionId: string, fn: () => Promise<T>) => Promise<T>;
  prepareTarget?: (sessionId: string) => Promise<void>;
  deliver: (session: CopilotSession, args: SessionMessageArgs, invocation: ToolInvocation,
    caller: TurnMeta, originalReference: string) => Promise<SessionMessageResult>;
  pairedPeerBotId?: () => string | null | undefined;
}): Tool {
  let addressSession: CopilotSession | undefined;
  let restoredNames: Promise<void> | undefined;
  const names = new Map<string, string>();
  const unprovenNames = new Set<string>();
  const remember = (name: string, id: string) => {
    const previous = names.get(name);
    if (previous && previous !== id) throw new Error('A previously used session name now identifies a different session. Use its full ID.');
    names.set(name, id);
  };
  const readToolEvents = async function* (session: CopilotSession): AsyncGenerator<SessionEvent[]> {
    if (!session.rpc?.eventLog?.read) {
      yield await session.getEvents();
      return;
    }
    const types: [string, ...string[]] = [...SESSION_NAME_RESTORE_EVENT_TYPES];
    let cursor: string | undefined;
    while (true) {
      const page = await session.rpc.eventLog.read({
        view: 'history',
        direction: 'forward',
        types,
        max: SESSION_NAME_RESTORE_PAGE_SIZE,
        includeEphemeral: false,
        ...(cursor ? { cursor } : {}),
      });
      if (page.cursorStatus !== 'ok')
        throw new Error('SDK history cursor expired during session-name restoration.');
      if (page.hasMore && page.cursor === cursor)
        throw new Error('SDK history cursor did not advance during session-name restoration.');
      yield page.events;
      if (!page.hasMore) return;
      cursor = page.cursor;
    }
  };
  const restoreNames = (session: CopilotSession): Promise<void> => {
    if (addressSession !== session) {
      addressSession = session;
      names.clear();
      unprovenNames.clear();
      restoredNames = (async () => {
        const requests = new Map<string, string>();
        for await (const events of readToolEvents(session)) {
          if (addressSession !== session) throw new Error('The session changed during address restoration.');
          for (const event of events) {
            if (event.type === 'tool.execution_start') {
              const { toolName, toolCallId, arguments: args, mcpServerName, mcpConfigServerName, mcpToolName } = event.data;
              if (mcpServerName || mcpConfigServerName || mcpToolName
                || !['send_session_message', 'close_session'].includes(toolName)) continue;
              if (args && typeof args === 'object' && !Array.isArray(args)
                && typeof args.session_id === 'string' && !fullSessionId.test(args.session_id))
                requests.set(toolCallId, args.session_id);
            } else if (event.type === 'tool.execution_complete') {
              const name = requests.get(event.data.toolCallId);
              if (!name) continue;
              const text = event.data.success ? event.data.result?.content : event.data.error?.message;
              if (typeof text !== 'string') { unprovenNames.add(name); continue; }
              let value: unknown;
              try { value = JSON.parse(text); }
              catch { unprovenNames.add(name); continue; } // Old errors do not prove a resolved target.
              const parsed = (event.data.success ? resolvedResult : resolvedFailure).safeParse(value);
              if (parsed.success) remember(name, parsed.data.sessionId);
              else unprovenNames.add(name);
            }
          }
        }
      })().catch(error => {
        if (addressSession === session) addressSession = undefined;
        throw error;
      });
    }
    return restoredNames!;
  };
  const tool: Tool = {
    name: 'send_session_message',
    description: 'Send a message to another opted-in Copilot session. Use its full session ID or exact, unique current name. Name lookup requires session-list permission. The message is non-empty and at most 16 KiB. Acceptance is not task completion. Use the returned sessionId for follow-ups.',
    parameters: z.toJSONSchema(argsSchema),
    overridesBuiltInTool: true,
    handler: async (raw, invocation) => {
      const session = options.session();
      const caller = options.caller();
      let targetId: string | undefined;
      let named = false;
      try {
        const args = argsSchema.parse(raw);
        const peerBotId = options.pairedPeerBotId?.()?.toLowerCase();
        if (peerBotId && args.session_id.trim().toLowerCase() === peerBotId)
          throw new Error(`${args.session_id} is the paired peer bot's ID, not a Copilot session ID. `
            + 'To reach the peer bot, post a normal reply in this thread that starts with its exact '
            + 'mention token from peer_network. Use send_session_message only for Copilot sessions, '
            + 'such as reporting the result to the parent session.');
        invocation.signal?.throwIfAborted();
        if (!session || session.sessionId !== invocation.sessionId)
          throw new Error('The sending session is no longer available.');
        const policy = await session.rpc.management.configure({});
        log.info('native session-message override invoked', { sessionId: invocation.sessionId,
          toolCallId: invocation.toolCallId, targetSessionId: args.session_id,
          source: caller?.source ?? 'unattributed', policy });
        invocation.signal?.throwIfAborted();
        if (options.session() !== session) throw new Error('The sending session changed.');
        if (!policy.enabled || !policy.message)
          throw new Error('Session messaging is disabled for the sending session.');
        if (!options.allowed(caller))
          throw new Error('The current tool policy does not allow this session message.');
        targetId = args.session_id;
        if (!fullSessionId.test(targetId)) {
          if (!policy.list) throw new Error('Session-name lookup requires session-list permission.');
          await restoreNames(session);
          if (unprovenNames.has(args.session_id) && !names.has(args.session_id))
            throw new Error('The previous target of this session name is unproven. Use the full ID.');
          const peers = await session.rpc.management.list({});
          const liveIds = new Set(peers.sessions.map(peer => peer.sessionId.toLowerCase()));
          const saved = policy.scope === 'in-process' && options.savedTargets
            ? options.savedTargets().filter(peer => !liveIds.has(peer.sessionId.toLowerCase()))
            : [];
          const matches = [...peers.sessions, ...saved].filter(peer =>
            options.isAllowedTarget(peer.sessionId) && peer.name === args.session_id);
          if (matches.length !== 1) throw new Error('The session name is unavailable or ambiguous. Use the full ID.');
          targetId = matches[0]!.sessionId.toLowerCase();
          remember(args.session_id, targetId);
          named = true;
        } else targetId = targetId.toLowerCase();
        const resolvedTargetId = targetId;
        const runDelivery = async () => {
          if (options.prepareTarget && policy.scope === 'in-process' && options.isAllowedTarget(resolvedTargetId)) {
            await options.prepareTarget(resolvedTargetId);
          }
          invocation.signal?.throwIfAborted();
          if (options.session() !== session) throw new Error('The sending session changed.');
          if (!options.allowed(caller)) throw new Error('The current tool policy does not allow this session message.');
          if (!options.isAllowedTarget(resolvedTargetId)) {
            log.warn('session message blocked by soft isolation', {
              sessionId: invocation.sessionId, toolCallId: invocation.toolCallId, targetSessionId: resolvedTargetId,
            });
            throw new Error('The target session is outside this conversation\'s allowed collaboration scope.');
          }
          if (!options.enabled() || options.unrestricted() || !caller || policy.scope !== 'in-process') {
            const result = await session.rpc.management.message({ targetSessionId: resolvedTargetId, message: args.message });
            return { ...result, sessionId: resolvedTargetId };
          }
          const result = await options.deliver(session, { ...args, session_id: resolvedTargetId }, invocation,
            structuredClone(caller), args.session_id);
          return { ...result, sessionId: resolvedTargetId };
        };
        return options.withTargetOperation && options.isAllowedTarget(resolvedTargetId)
          ? await options.withTargetOperation(resolvedTargetId, runDelivery)
          : await runDelivery();
      } catch (error) {
        log.error('session message failed', { sessionId: invocation.sessionId,
          toolCallId: invocation.toolCallId, error: error instanceof Error ? error.stack : String(error) });
        if (named && targetId) throw new Error(JSON.stringify({
          code: 'SESSION_MESSAGE_TARGET_FAILED', sessionId: targetId,
          message: error instanceof Error ? error.message : String(error),
        }), { cause: error });
        throw error;
      }
    },
  };
  overrides.add(tool);
  return tool;
}

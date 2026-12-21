// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  CopilotRequestHandler, CopilotWebSocketForwarder, type CopilotRequestContext,
} from '@microsoft/copilot-sdk';
import { getLogger } from '../log.js';

const log = getLogger('review-prompt-cache');
const object = (value: unknown): value is Record<string, unknown> =>
  value !== null && typeof value === 'object' && !Array.isArray(value);

export function supportsReviewCacheBoundaries(model: string): boolean {
  const version = /^gpt-(\d+)(?:\.(\d+))?(?:-|$)/.exec(model);
  return !!version && (Number(version[1]) > 5 || Number(version[1]) === 5 && Number(version[2] ?? 0) >= 6);
}

export function addReviewCacheBoundaries(value: unknown): { value: unknown; indices: number[] } {
  if (!object(value) || !Array.isArray(value.input)) return { value, indices: [] };
  const input: unknown[] = value.input;
  const lastUser = input.reduce<number>((last, item, index) => object(item) && item.role === 'user' ? index : last, -1);
  if (lastUser < 1) return { value, indices: [] };
  const history = input.flatMap((item, index) => {
    if (index >= lastUser || !object(item) || item.role !== 'user' || !Array.isArray(item.content)) return [];
    const content: unknown[] = item.content;
    const blockIndex = content.reduce<number>((last, block, index) => object(block) && block.type === 'input_text'
      && typeof block.text === 'string' ? index : last, -1);
    const block = content[blockIndex];
    return object(block) && !Object.hasOwn(block, 'prompt_cache_breakpoint')
      ? [{ index, item, content, blockIndex, block }] : [];
  });
  // Existing cached markers are lookup boundaries, not necessarily new writes.
  const selected = history.slice(-2);
  if (history.length > selected.length) selected.unshift(history[0]);
  if (!selected.length) return { value, indices: [] };
  const marked = [...input];
  for (const { index, item, content, blockIndex, block } of selected) {
    const blocks = [...content];
    blocks[blockIndex] = { ...block, prompt_cache_breakpoint: { mode: 'explicit' } };
    marked[index] = { ...item, content: blocks };
  }
  return { value: { ...value, input: marked }, indices: selected.map(item => item.index) };
}

export class ReviewCacheRequestHandler extends CopilotRequestHandler {
  private readonly sessions = new Map<string, string>();

  register(sessionId: string, model: string): void {
    if (supportsReviewCacheBoundaries(model)) {
      this.sessions.set(sessionId, model);
      log.info('owned Reviewer cache scope registered', { sessionId, model });
    }
  }

  unregister(sessionId: string): void { this.sessions.delete(sessionId); }

  transform(data: string | Uint8Array, context: CopilotRequestContext): string | undefined {
    const model = context.sessionId && this.sessions.get(context.sessionId);
    log.info('Reviewer cache request observed', {
      sessionId: context.sessionId, agentId: context.agentId, parentAgentId: context.parentAgentId,
      interactionType: context.interactionType, transport: context.transport, registered: !!model,
    });
    if (!model || context.parentAgentId || context.agentId && context.agentId !== context.sessionId
      || context.interactionType && context.interactionType !== 'conversation-agent') return undefined;
    const url = new URL(context.url);
    if (!['https:', 'wss:'].includes(url.protocol) || !url.hostname.endsWith('.githubcopilot.com')
      || url.pathname !== '/responses') return undefined;
    let value: unknown;
    try { value = JSON.parse(typeof data === 'string' ? data : Buffer.from(data).toString('utf8')); }
    catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
      log.warn('review cache annotation skipped: invalid JSON', { sessionId: context.sessionId, model });
      return undefined;
    }
    if (!object(value) || value.model !== model) {
      log.warn('review cache annotation skipped: model mismatch', { sessionId: context.sessionId, model });
      return undefined;
    }
    const result = addReviewCacheBoundaries(value);
    if (!result.indices.length) {
      log.info('review cache annotation skipped: no unmarked eligible history', {
        sessionId: context.sessionId, model, inputCount: Array.isArray(value.input) ? value.input.length : null,
        inputShapes: Array.isArray(value.input) ? value.input.map(item => object(item)
          ? { role: item.role, contentType: Array.isArray(item.content) ? 'blocks' : typeof item.content } : {}) : [],
      });
      return undefined;
    }
    log.info('review history cache boundaries prepared', {
      sessionId: context.sessionId, requestId: context.requestId, model,
      transport: context.transport, inputIndices: result.indices,
    });
    return JSON.stringify(result.value);
  }

  protected override async sendRequest(request: Request, context: CopilotRequestContext): Promise<Response> {
    if (request.method !== 'POST') return super.sendRequest(request, context);
    const body = this.transform(await request.clone().text(), context);
    if (body === undefined) return super.sendRequest(request, context);
    const headers = new Headers(request.headers);
    headers.delete('content-length');
    return super.sendRequest(new Request(request, { headers, body }), context);
  }

  protected override async openWebSocket(context: CopilotRequestContext): Promise<CopilotWebSocketForwarder> {
    return new ReviewCacheWebSocket(context, this);
  }
}

class ReviewCacheWebSocket extends CopilotWebSocketForwarder {
  constructor(context: CopilotRequestContext, private readonly cache: ReviewCacheRequestHandler) { super(context); }

  override sendRequestMessage(data: string | Uint8Array, context = this.context): void {
    super.sendRequestMessage(this.cache.transform(data, context) ?? data, context);
  }
}

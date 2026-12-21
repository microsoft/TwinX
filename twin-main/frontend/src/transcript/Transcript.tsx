// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { CodeBlock } from '../components/ai-elements/CodeBlock';
import { Conversation, ConversationContent } from '../components/ai-elements/Conversation';
import { Message, MessageContent, MessageResponse } from '../components/ai-elements/Message';
import { Reasoning, ReasoningContent, ReasoningTrigger } from '../components/ai-elements/Reasoning';
import { Tool, ToolContent, ToolHeader } from '../components/ai-elements/Tool';
import type { TranscriptBlock, TranscriptPage, TranscriptProps } from './types';

class TranscriptRequestError extends Error {
  constructor(
    message: string,
    readonly status: number,
    readonly code?: string,
  ) {
    super(message);
  }
}

function mergeBlock(existing: TranscriptBlock, incoming: TranscriptBlock): TranscriptBlock {
  if (existing.kind === 'tool' && incoming.kind === 'tool') {
    return {
      ...existing,
      ...incoming,
      name: incoming.name === 'Unknown tool' ? existing.name : incoming.name,
      input: existing.input ?? incoming.input,
      output: incoming.output ?? existing.output,
      error: incoming.error ?? existing.error,
      status: incoming.status === 'partial' ? existing.status : incoming.status,
    };
  }
  if (existing.kind === 'assistant' && incoming.kind === 'assistant') {
    return incoming.incomplete === false ? incoming : existing;
  }
  return incoming;
}

export function mergeTranscriptBlocks(
  current: TranscriptBlock[],
  incoming: TranscriptBlock[],
  prepend: boolean,
): TranscriptBlock[] {
  const ordered = prepend ? [...incoming, ...current] : [...current, ...incoming];
  const positions = new Map<string, number>();
  const merged: TranscriptBlock[] = [];
  for (const block of ordered) {
    const position = positions.get(block.id);
    if (position === undefined) {
      positions.set(block.id, merged.length);
      merged.push(block);
    } else {
      merged[position] = mergeBlock(merged[position], block);
    }
  }
  return merged;
}

function LongText({ html }: { html: string }) {
  const frameRef = useRef<HTMLDivElement>(null);
  const [expanded, setExpanded] = useState(false);
  const [overflowing, setOverflowing] = useState(false);

  useLayoutEffect(() => {
    const frame = frameRef.current;
    if (!frame) return;
    const measure = () => {
      if (!expanded) setOverflowing(frame.scrollHeight > frame.clientHeight + 1);
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(frame);
    return () => observer.disconnect();
  }, [expanded, html]);

  return (
    <div className="native-transcript-long-text">
      <div
        className={`native-transcript-long-text-frame${expanded ? ' expanded' : ''}${overflowing ? ' overflowing' : ''}`}
        ref={frameRef}
      >
        <MessageResponse className="native-transcript-markdown" html={html} />
      </div>
      {overflowing && (
        <button
          aria-expanded={expanded}
          className="native-transcript-show-more"
          onClick={() => setExpanded((value) => !value)}
          type="button"
        >
          {expanded ? 'Show less' : 'Show more'}
        </button>
      )}
    </div>
  );
}

function TranscriptItem({
  block,
  renderMarkdown,
}: {
  block: TranscriptBlock;
  renderMarkdown: (text: string) => string;
}) {
  if (block.kind === 'user' || block.kind === 'assistant') {
    return (
      <Message className="native-transcript-message" data-transcript-id={block.id} from={block.kind}>
        <MessageContent className={block.kind === 'user' ? 'native-transcript-user' : 'native-transcript-assistant'}>
          <LongText html={renderMarkdown(block.text || (block.kind === 'assistant' ? '(no assistant text)' : ''))} />
          {block.kind === 'assistant' && block.incomplete && (
            <span className="native-transcript-secondary">Partial response</span>
          )}
        </MessageContent>
      </Message>
    );
  }
  if (block.kind === 'thinking') {
    return (
      <Message className="native-transcript-message" data-transcript-id={block.id} from="assistant">
        <MessageContent>
          <Reasoning className="native-transcript-reasoning">
            <ReasoningTrigger>{block.incomplete ? 'Thinking (partial)' : 'Thinking'}</ReasoningTrigger>
            <ReasoningContent>
              <MessageResponse className="native-transcript-markdown" html={renderMarkdown(block.text)} />
            </ReasoningContent>
          </Reasoning>
        </MessageContent>
      </Message>
    );
  }
  if (block.kind === 'tool') {
    const stateIcon = block.status === 'completed' ? '✓' : block.status === 'error' ? '!' : '◌';
    return (
      <Message
        className="native-transcript-message native-transcript-tool-message"
        data-transcript-id={block.id}
        from="assistant"
      >
        <MessageContent>
          <Tool className="native-transcript-tool">
            <ToolHeader>
              <span className={`native-transcript-tool-state ${block.status}`}>{stateIcon}</span>
              <span className="native-transcript-tool-name">{block.name}</span>
              {block.mcpServerName && <span className="native-transcript-mcp">MCP: {block.mcpServerName}</span>}
              <span className="native-transcript-tool-status">{block.status}</span>
              <span aria-hidden="true" className="native-transcript-chevron">›</span>
            </ToolHeader>
            <ToolContent>
              {block.input !== undefined && (
                <>
                  <h4>Input</h4>
                  <CodeBlock code={JSON.stringify(block.input, null, 2)} language="json" />
                </>
              )}
              {block.output && (
                <>
                  <h4>Output</h4>
                  <CodeBlock code={block.output} language="text" />
                </>
              )}
              {block.error && (
                <>
                  <h4>Error</h4>
                  <CodeBlock className="error" code={block.error} language="text" />
                </>
              )}
            </ToolContent>
          </Tool>
        </MessageContent>
      </Message>
    );
  }
  return (
    <div className={`native-transcript-status ${block.tone ?? 'muted'}`} data-transcript-id={block.id}>
      {block.label}
    </div>
  );
}

export function Transcript({ apiUrl, renderMarkdown, active = true }: TranscriptProps) {
  const activeRef = useRef(active);
  activeRef.current = active;
  const scrollRef = useRef<HTMLDivElement>(null);
  const endCursorRef = useRef<string | null>(null);
  const beforeCursorRef = useRef<string | null>(null);
  const loadingRef = useRef(false);
  const prependAnchorRef = useRef<{ element: HTMLElement; top: number } | null>(null);
  const pinBottomRef = useRef(true);
  const stickyToBottomRef = useRef(true);
  const [blocks, setBlocks] = useState<TranscriptBlock[]>([]);
  const [meta, setMeta] = useState<Pick<TranscriptPage, 'availability' | 'sessionId' | 'source' | 'totalEvents' | 'lastUpdated'> | null>(null);
  const [hasMore, setHasMore] = useState(false);
  const [error, setError] = useState('');

  const fetchPage = useCallback(async (query = ''): Promise<TranscriptPage> => {
    const response = await fetch(`${apiUrl}${query}`, { cache: 'no-store' });
    const body = await response.json() as TranscriptPage & { error?: string; message?: string };
    if (!response.ok) {
      throw new TranscriptRequestError(
        body.message ?? body.error ?? `HTTP ${response.status}`,
        response.status,
        body.error,
      );
    }
    return body;
  }, [apiUrl]);

  const loadInitial = useCallback(async () => {
    if (loadingRef.current || !activeRef.current || document.hidden) return;
    loadingRef.current = true;
    try {
      const page = await fetchPage();
      setBlocks(page.blocks);
      setMeta(page);
      beforeCursorRef.current = page.beforeCursor;
      endCursorRef.current = page.endCursor;
      setHasMore(page.hasMore);
      setError('');
      stickyToBottomRef.current = true;
      pinBottomRef.current = true;
    } catch (err) {
      setError((err as Error).message);
    } finally {
      loadingRef.current = false;
    }
  }, [fetchPage]);

  const loadOlder = useCallback(async () => {
    const scroller = scrollRef.current;
    const cursor = beforeCursorRef.current;
    if (!scroller || !cursor || loadingRef.current || !activeRef.current || document.hidden) return;
    loadingRef.current = true;
    let reset = false;
    const anchor = scroller.querySelector<HTMLElement>('[data-transcript-id]');
    if (anchor) prependAnchorRef.current = { element: anchor, top: anchor.getBoundingClientRect().top };
    try {
      const page = await fetchPage(`?cursor=${encodeURIComponent(cursor)}`);
      if (page.availability !== 'ready' || !page.endCursor) {
        setBlocks([]);
        setMeta(page);
        beforeCursorRef.current = null;
        endCursorRef.current = null;
        setHasMore(false);
        setError('');
      } else {
        setBlocks((current) => mergeTranscriptBlocks(current, page.blocks, true));
        beforeCursorRef.current = page.beforeCursor;
        setHasMore(page.hasMore);
        setError('');
      }
    } catch (err) {
      prependAnchorRef.current = null;
      reset = err instanceof TranscriptRequestError
        && (err.code === 'INVALID_CURSOR' || err.code === 'STALE_CURSOR');
      if (!reset) setError((err as Error).message);
    } finally {
      loadingRef.current = false;
    }
    if (reset) await loadInitial();
  }, [fetchPage, loadInitial]);

  const pollAppend = useCallback(async () => {
    const cursor = endCursorRef.current;
    if (!cursor || loadingRef.current || !activeRef.current || document.hidden) return;
    loadingRef.current = true;
    let reset = false;
    try {
      const page = await fetchPage(`?after=${encodeURIComponent(cursor)}`);
      if (page.availability !== 'ready' || !page.endCursor) {
        setBlocks([]);
        setMeta(page);
        beforeCursorRef.current = null;
        endCursorRef.current = null;
        setHasMore(false);
        setError('');
      } else if (page.resetRequired) {
        reset = true;
      } else {
        pinBottomRef.current = stickyToBottomRef.current;
        if (page.blocks.length > 0) setBlocks((current) => mergeTranscriptBlocks(current, page.blocks, false));
        endCursorRef.current = page.endCursor;
        setMeta(page);
        setError('');
      }
    } catch (err) {
      reset = err instanceof TranscriptRequestError
        && (err.code === 'INVALID_CURSOR' || err.code === 'STALE_CURSOR');
      if (!reset) {
        if (err instanceof TranscriptRequestError && err.status === 404) {
          setBlocks([]);
          setMeta(null);
          beforeCursorRef.current = null;
          endCursorRef.current = null;
          setHasMore(false);
        }
        setError((err as Error).message);
      }
    } finally {
      loadingRef.current = false;
    }
    if (reset) await loadInitial();
  }, [fetchPage, loadInitial]);

  useEffect(() => {
    if (!active) return;
    const refresh = () => {
      if (!document.hidden) void (endCursorRef.current ? pollAppend() : loadInitial());
    };
    refresh();
    const timer = window.setInterval(refresh, 10000);
    document.addEventListener('visibilitychange', refresh);
    return () => {
      window.clearInterval(timer);
      document.removeEventListener('visibilitychange', refresh);
    };
  }, [active, loadInitial, pollAppend]);

  useLayoutEffect(() => {
    const scroller = scrollRef.current;
    if (!scroller) return;
    let animationFrame = 0;
    let secondFrame = 0;
    const anchor = prependAnchorRef.current;
    if (anchor) {
      const restore = () => {
        if (anchor.element.isConnected) {
          scroller.scrollTop += anchor.element.getBoundingClientRect().top - anchor.top;
        }
      };
      restore();
      animationFrame = requestAnimationFrame(() => {
        restore();
        secondFrame = requestAnimationFrame(restore);
      });
      prependAnchorRef.current = null;
    } else if (pinBottomRef.current) {
      const pin = () => { scroller.scrollTop = scroller.scrollHeight; };
      if (scroller.clientHeight > 0) {
        pin();
        animationFrame = requestAnimationFrame(() => {
          pin();
          secondFrame = requestAnimationFrame(pin);
        });
        pinBottomRef.current = false;
      }
    }
    return () => {
      cancelAnimationFrame(animationFrame);
      cancelAnimationFrame(secondFrame);
    };
  }, [blocks]);

  useEffect(() => {
    const scroller = scrollRef.current;
    if (!scroller) return;
    const observer = new ResizeObserver(() => {
      if (!pinBottomRef.current || scroller.clientHeight === 0) return;
      scroller.scrollTop = scroller.scrollHeight;
      requestAnimationFrame(() => { scroller.scrollTop = scroller.scrollHeight; });
      pinBottomRef.current = false;
    });
    observer.observe(scroller);
    return () => observer.disconnect();
  }, []);

  const shortSession = meta?.sessionId ? `${meta.sessionId.slice(0, 8)}…` : '';

  return (
    <div className="native-transcript">
      <div className="native-transcript-toolbar">
        <strong>Transcript</strong>
        {meta?.availability === 'ready' && <><span>{meta.source}</span><code title={meta.sessionId ?? ''}>{shortSession}</code><span>{meta.totalEvents.toLocaleString()} events</span></>}
        <span className="spacer" />
        {meta?.lastUpdated != null && <span>{new Date(meta.lastUpdated).toLocaleTimeString()}</span>}
      </div>
      <Conversation
        className="native-transcript-scroll"
        onScroll={(event) => {
          stickyToBottomRef.current = event.currentTarget.scrollHeight
            - event.currentTarget.scrollTop
            - event.currentTarget.clientHeight < 24;
          if (event.currentTarget.scrollTop < 120 && hasMore) void loadOlder();
        }}
        ref={scrollRef}
      >
        <ConversationContent className="native-transcript-content">
          {hasMore && <div className="native-transcript-secondary">Scroll up to load earlier turns</div>}
          {blocks.map((block) => <TranscriptItem block={block} key={block.id} renderMarkdown={renderMarkdown} />)}
          {error && <div className="native-transcript-empty error">{error}</div>}
          {!error && blocks.length === 0 && (
            <div className="native-transcript-empty">
              {meta?.availability === 'waiting_for_session'
                ? 'This chat has not started a Copilot session yet.'
                : 'The native session transcript is not available yet.'}
            </div>
          )}
        </ConversationContent>
      </Conversation>
    </div>
  );
}

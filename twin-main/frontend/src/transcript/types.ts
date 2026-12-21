// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export type TranscriptBlock =
  | { id: string; kind: 'user'; timestamp?: string; text: string; attachments: unknown[] }
  | { id: string; kind: 'assistant'; timestamp?: string; text: string; incomplete?: boolean }
  | { id: string; kind: 'thinking'; timestamp?: string; text: string; incomplete?: boolean }
  | {
      id: string;
      kind: 'tool';
      timestamp?: string;
      toolCallId: string;
      name: string;
      mcpServerName?: string;
      input?: unknown;
      output?: string;
      error?: string;
      status: 'running' | 'completed' | 'error' | 'partial';
    }
  | { id: string; kind: 'status'; timestamp?: string; label: string; tone?: 'muted' | 'error' };

export interface TranscriptPage {
  availability: 'ready' | 'waiting_for_session' | 'waiting_for_events';
  sessionId: string | null;
  source: 'events.jsonl';
  totalEvents: number;
  lastUpdated: number | null;
  blocks: TranscriptBlock[];
  beforeCursor: string | null;
  endCursor: string | null;
  hasMore: boolean;
  parseErrors: number;
  resetRequired?: boolean;
}

export interface TranscriptProps {
  apiUrl: string;
  renderMarkdown: (text: string) => string;
  active?: boolean;
}

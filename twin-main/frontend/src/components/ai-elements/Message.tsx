// Adapted from Vercel AI Elements message.tsx at commit
// 6a9d5b1822ffb10bba4bd97175f01edd7d8651cd.
// Copyright 2023 Vercel, Inc. Licensed under Apache-2.0.
import type { HTMLAttributes } from 'react';

export function Message(props: HTMLAttributes<HTMLDivElement> & { from: 'user' | 'assistant' | 'system' }) {
  const { from, ...rest } = props;
  return <div data-role={from} {...rest} />;
}

export function MessageContent(props: HTMLAttributes<HTMLDivElement>) {
  return <div {...props} />;
}

declare global {
  interface Window {
    __twinConsoleUiPolicy?: {
      createHTML(value: string): unknown;
    } | null;
  }
}

export function MessageResponse(props: HTMLAttributes<HTMLDivElement> & { html: string }) {
  const { html, ...rest } = props;
  const policy = typeof window !== 'undefined' ? window.__twinConsoleUiPolicy : null;
  const trustedHtml = (policy ? policy.createHTML(html) : html) as string;
  return <div {...rest} dangerouslySetInnerHTML={{ __html: trustedHtml }} />;
}

// Adapted from Vercel AI Elements tool.tsx at commit
// 6a9d5b1822ffb10bba4bd97175f01edd7d8651cd.
// Copyright 2023 Vercel, Inc. Licensed under Apache-2.0.
import type { DetailsHTMLAttributes, HTMLAttributes } from 'react';

export function Tool(props: DetailsHTMLAttributes<HTMLDetailsElement>) {
  return <details {...props} />;
}

export function ToolHeader(props: HTMLAttributes<HTMLElement>) {
  return <summary {...props} />;
}

export function ToolContent(props: HTMLAttributes<HTMLDivElement>) {
  return <div {...props} />;
}

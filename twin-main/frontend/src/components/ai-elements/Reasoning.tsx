// Adapted from Vercel AI Elements reasoning.tsx at commit
// 6a9d5b1822ffb10bba4bd97175f01edd7d8651cd.
// Copyright 2023 Vercel, Inc. Licensed under Apache-2.0.
import type { DetailsHTMLAttributes, HTMLAttributes } from 'react';

export function Reasoning(props: DetailsHTMLAttributes<HTMLDetailsElement>) {
  return <details {...props} />;
}

export function ReasoningTrigger(props: HTMLAttributes<HTMLElement>) {
  return <summary {...props} />;
}

export function ReasoningContent(props: HTMLAttributes<HTMLDivElement>) {
  return <div {...props} />;
}

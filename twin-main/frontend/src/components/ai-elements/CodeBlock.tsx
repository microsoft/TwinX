// Adapted from Vercel AI Elements code-block.tsx at commit
// 6a9d5b1822ffb10bba4bd97175f01edd7d8651cd.
// Copyright 2023 Vercel, Inc. Licensed under Apache-2.0.
import type { HTMLAttributes } from 'react';

export function CodeBlock({ code, language = 'text', ...props }: HTMLAttributes<HTMLPreElement> & {
  code: string;
  language?: string;
}) {
  return <pre data-language={language} {...props}><code>{code}</code></pre>;
}

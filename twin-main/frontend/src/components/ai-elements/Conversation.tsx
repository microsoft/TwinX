// Adapted from Vercel AI Elements conversation.tsx at commit
// 6a9d5b1822ffb10bba4bd97175f01edd7d8651cd.
// Copyright 2023 Vercel, Inc. Licensed under Apache-2.0.
import { forwardRef, type HTMLAttributes } from 'react';

export const Conversation = forwardRef<HTMLDivElement, HTMLAttributes<HTMLDivElement>>(
  (props, ref) => <div ref={ref} role="log" {...props} />,
);
Conversation.displayName = 'Conversation';

export function ConversationContent(props: HTMLAttributes<HTMLDivElement>) {
  return <div {...props} />;
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';

export const MessageCursorSchema = z.string().max(1024).regex(/^\d+:[\s\S]+$/)
  .refine(value => Number.isSafeInteger(Number(value.slice(0, value.indexOf(':')))),
    'Invalid message cursor timestamp');

export type MessageCursor = { ts: number; id: string };

export function parseMessageCursor(value?: string): MessageCursor | undefined {
  if (value === undefined) return undefined;
  const cursor = MessageCursorSchema.parse(value);
  const separator = cursor.indexOf(':');
  return { ts: Number(cursor.slice(0, separator)), id: cursor.slice(separator + 1) };
}

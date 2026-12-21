// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';

export function stableKey(value: string): string {
  return createHash('sha256').update(value).digest('base64url');
}

export function messageKey(messageId: string): string {
  return stableKey(messageId);
}

export function acknowledgementId(messageId: string): string {
  return `ack-${stableKey(messageId).slice(0, 32)}`;
}

export function payloadHash(payloadJson: string, routingJson: string): string {
  return createHash('sha256')
    .update(payloadJson)
    .update('\n')
    .update(routingJson)
    .digest('hex');
}

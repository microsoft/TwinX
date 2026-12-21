// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { ChannelMetadata } from './types.js';

export function parseChannelMetadata(value: unknown, channelId: string): ChannelMetadata {
  if (!value || typeof value !== 'object') throw new Error('Invalid channel metadata');
  const data = value as Record<string, unknown>;
  const status = data.channelNameStatus;
  const validName = (name: unknown): name is string | null =>
    name === null || typeof name === 'string' && name.length <= 1024 && !/[\u0000-\u001f\u007f]/.test(name);
  if (data.channelId !== channelId || typeof data.teamId !== 'string'
    || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(data.teamId)
    || !validName(data.teamName) || !validName(data.channelName)
    || (status !== 'available' && status !== 'default' && status !== 'missing')) {
    throw new Error('Invalid or mismatched channel metadata');
  }
  return {
    teamId: data.teamId, teamName: data.teamName, channelId, channelName: data.channelName,
    channelNameStatus: status,
  };
}

export function membershipScopeId(id: string): string {
  return id.replace(/^(19:[A-Za-z0-9_-]+@thread\.tacv2);messageid=[0-9]+$/, '$1');
}

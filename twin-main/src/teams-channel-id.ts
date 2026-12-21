// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

/** Address syntax only, not membership or authorization. Explicit chat kinds win. */
export function isChannelScopeId(id: string, kind?: string): boolean {
  return (kind === undefined || kind === 'unknown' || kind === 'channel')
    && /^19:[^;\s]+@thread\.(?:tacv2|skype)$/i.test(id);
}

/** Strip a channel post suffix without interpreting opaque personal/chat IDs. */
export function channelScopeId(id: string, kind?: string): string | null {
  const i = id.indexOf(';messageid=');
  return i > 0 && isChannelScopeId(id.slice(0, i), kind) ? id.slice(0, i) : null;
}

export function isChannelThread(id: string, kind?: string): boolean {
  return channelScopeId(id, kind) !== null;
}

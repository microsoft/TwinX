// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Socket } from 'socket.io';
import { log } from '../shared/log.js';
import { invalidateOfflineNoticeOnLoss, reconcileOfflineNoticeOnDelivery } from './offline-notice.js';
import { getBotBuffer, getBotState, MAX_BUFFERED_ACTIVITIES } from './state.js';
import type { ActivityPayload, BufferedActivity } from './types.js';

export function bufferActivity(botAppId: string, deliveryId: string, item: BufferedActivity): void {
  const buf = getBotBuffer(botAppId);
  if (buf.size >= MAX_BUFFERED_ACTIVITIES) {
    const oldest = buf.keys().next().value;
    if (oldest !== undefined) {
      const evicted = buf.get(oldest);
      buf.delete(oldest);
      if (evicted?.offlineBuffered) invalidateOfflineNoticeOnLoss(botAppId, evicted.activity, oldest);
    }
    log.warn('[activity] buffer full; evicted oldest', { bot: botAppId, limit: MAX_BUFFERED_ACTIVITIES });
  }
  buf.set(deliveryId, item);
}

/** Online and reconnect delivery share the same retention and ACK boundary. */
export function deliverActivity(botAppId: string, socket: Socket, deliveryId: string, item: BufferedActivity): boolean {
  const bot = getBotState(botAppId);
  if (bot.socket !== socket || !socket.connected || (item.ownerOid && item.ownerOid !== bot.ownerOid)) return false;
  const storeId = bot.activityStoreId;
  if (item.storeId && (item.storeId !== storeId || item.socketId === socket.id)) return false;
  const payload: ActivityPayload = {
    type: 'activity', id: item.id, receivedAt: new Date(item.receivedAt).toISOString(),
    activity: item.activity,
    ...(item.workspaceWikiPublicSource === true ? { workspaceWikiPublicSource: true } : {}),
    ...(item.attachmentToken ? { attachmentToken: item.attachmentToken } : {}),
  };
  if (!storeId) {
    socket.emit('activity', payload);
    const buf = getBotBuffer(botAppId);
    if (buf.get(deliveryId) === item) buf.delete(deliveryId);
    if (item.offlineBuffered) void reconcileOfflineNoticeOnDelivery(botAppId, item.activity, deliveryId);
    return true;
  }
  if (!getBotBuffer(botAppId).has(deliveryId)) bufferActivity(botAppId, deliveryId, item);
  item.storeId = storeId;
  item.socketId = socket.id;
  // Socket.IO releases the callback on timeout. Do not retry on a stalled connection.
  socket.timeout(45_000).emit('activity', { ...payload, deliveryId }, receipt(botAppId, deliveryId, socket.id, new WeakRef(item)));
  return true;
}

// Socket.IO owns timeout callbacks even after disconnect. Never pin evicted payloads or old sockets.
function receipt(botAppId: string, deliveryId: string, socketId: string, reference: WeakRef<BufferedActivity>) {
  return (err: Error | null, result?: { ok: boolean }) => {
    const buf = getBotBuffer(botAppId);
    const item = buf.get(deliveryId);
    if (!item || item !== reference.deref() || item.socketId !== socketId || getBotState(botAppId).socket?.id !== socketId) return;
    if (!err && result?.ok === true) {
      buf.delete(deliveryId);
      if (item.offlineBuffered) void reconcileOfflineNoticeOnDelivery(botAppId, item.activity, deliveryId);
    } else log.warn('[activity] retained for reconnect', { bot: botAppId, reason: err ? 'timeout' : 'not_admitted' });
  };
}

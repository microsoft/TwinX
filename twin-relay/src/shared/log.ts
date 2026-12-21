// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Tiny structured-ish logger. Console only — App Service captures stdout.
// Strip plaintext user email/UPN and mask user OID, bot, conversation, and
// message identifiers to an 8-character prefix plus "***" on stdout.

const STRIPPED_LOG_KEYS = new Set(['upn', 'email']);

const MASKED_LOG_KEYS = new Set([
  'by',
  'bot', 'botid', 'botappid', 'sourcebotid', 'targetbotid', 'targetbotids', 'acceptedtargetbotids', 'aud',
  'conv', 'conversationid', 'chatid', 'channelid', 'scopeid', 'thread', 'threadid',
  'activityid', 'messageid', 'rootmessageid', 'teamsmessageid', 'peermessageid', 'clientmessageid', 'replyto', 'msg',
]);

function isMaskedLogKey(key: string): boolean {
  const lower = key.toLowerCase();
  if (MASKED_LOG_KEYS.has(lower)) return true;
  // Mask any *oid key (oid, senderOid, sessionOid, callerOid, etc.) while keeping boolean flags like hasOid.
  return lower.endsWith('oid') && !lower.startsWith('has');
}

function maskLogId(value: string): string {
  const clean = value.endsWith('…') ? value.slice(0, -1) : value;
  if (!clean) return '';
  return `${clean.slice(0, 8)}***`;
}

function maskLogValue(value: unknown): unknown {
  if (typeof value === 'string') return maskLogId(value);
  if (Array.isArray(value)) return value.map(item => (typeof item === 'string' ? maskLogId(item) : item));
  return value;
}

function ts(): string {
  return new Date().toISOString();
}

export function formatLogFields(o: Record<string, unknown>): string {
  return Object.entries(o)
    .filter(([k, v]) => v !== undefined && !STRIPPED_LOG_KEYS.has(k.toLowerCase()))
    .map(([k, v]) => {
      const value = isMaskedLogKey(k) ? maskLogValue(v) : v;
      return `${k}=${typeof value === 'string' ? value : JSON.stringify(value)}`;
    })
    .join(' ');
}

function line(level: string, msg: string, fields?: Record<string, unknown>): string {
  const formatted = fields ? formatLogFields(fields) : '';
  return `${ts()} ${level} ${msg}${formatted ? ' ' + formatted : ''}`;
}

export const log = {
  debug: (msg: string, fields?: Record<string, unknown>) => {
    if (process.env.TWIN_LOG_DEBUG === '1') {
      console.log(line('DEBUG', msg, fields));
    }
  },
  info: (msg: string, fields?: Record<string, unknown>) => {
    console.log(line('INFO', msg, fields));
  },
  warn: (msg: string, fields?: Record<string, unknown>) => {
    console.warn(line('WARN', msg, fields));
  },
  error: (msg: string, fields?: Record<string, unknown>) => {
    console.error(line('ERROR', msg, fields));
  },
};

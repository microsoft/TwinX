// Tiny structured-ish logger. Console only — App Service captures stdout.
// Strip user, bot, conversation, and message identifiers from stdout log lines
// so operational logs do not retain linkable IDs or EUII.

const STRIPPED_LOG_KEYS = new Set([
  'oid', 'senderoid', 'owneroid', 'actoroid', 'useroid', 'targetoid',
  'upn', 'email',
  'bot', 'botid', 'botappid', 'sourcebotid', 'targetbotid', 'aud',
  'conv', 'conversationid', 'chatid', 'channelid', 'thread', 'threadid',
  'activityid', 'messageid', 'rootmessageid', 'msg',
]);

function ts(): string {
  return new Date().toISOString();
}

export function formatLogFields(o: Record<string, unknown>): string {
  return Object.entries(o)
    .filter(([k, v]) => v !== undefined && !STRIPPED_LOG_KEYS.has(k.toLowerCase()))
    .map(([k, v]) => `${k}=${typeof v === 'string' ? v : JSON.stringify(v)}`)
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

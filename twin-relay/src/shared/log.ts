// Tiny structured-ish logger. Console only — App Service captures stdout.

function ts(): string {
  return new Date().toISOString();
}

export const log = {
  debug: (msg: string, fields?: Record<string, unknown>) => {
    if (process.env.TWIN_LOG_DEBUG === '1') {
      console.log(`${ts()} DEBUG ${msg}${fields ? ' ' + kv(fields) : ''}`);
    }
  },
  info: (msg: string, fields?: Record<string, unknown>) => {
    console.log(`${ts()} INFO ${msg}${fields ? ' ' + kv(fields) : ''}`);
  },
  warn: (msg: string, fields?: Record<string, unknown>) => {
    console.warn(`${ts()} WARN ${msg}${fields ? ' ' + kv(fields) : ''}`);
  },
  error: (msg: string, fields?: Record<string, unknown>) => {
    console.error(`${ts()} ERROR ${msg}${fields ? ' ' + kv(fields) : ''}`);
  },
};

function kv(o: Record<string, unknown>): string {
  return Object.entries(o)
    .map(([k, v]) => `${k}=${typeof v === 'string' ? v : JSON.stringify(v)}`)
    .join(' ');
}

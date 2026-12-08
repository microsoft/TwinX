import { Transform } from 'node:stream';
import { StringDecoder } from 'node:string_decoder';

const CREDENTIAL_KEY = /^(?:authorization|proxy[-_]?authorization|cookie|set[-_]?cookie|client[-_]?assertion|client[-_]?secret|password|secret|access[-_]?token|refresh[-_]?token|id[-_]?token|token|code[-_]?verifier|api[-_]?key|sig|signature|sharedaccesssignature)$/i;

/** Best-effort credential filtering for diagnostic copies, never operational input. */
export function redactDiagnosticText(text: string): string {
  return text
    .replace(/-----BEGIN [^-]*PRIVATE KEY-----[\s\S]*?-----END [^-]*PRIVATE KEY-----/g, '[redacted private key]')
    .replace(/\b(?:Bearer|Basic)\s+[A-Za-z0-9._~+/-]+={0,2}/gi, '[redacted credential]')
    .replace(/\beyJ[A-Za-z0-9_-]*\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, '[redacted token]')
    .replace(/\b(?:gh[pousr]_|github_pat_|sk-)[A-Za-z0-9_-]+\b/g, '[redacted token]')
    .replace(/\b(?:https?|wss?):\/\/[^\s"'<>]+/gi, value => {
      try {
        const url = new URL(value);
        const parameters = [...url.searchParams.keys(), ...new URLSearchParams(url.hash.slice(1)).keys()];
        const sensitive = url.username !== '' || url.password !== '' || parameters.some(key =>
          CREDENTIAL_KEY.test(key) || /^(?:code|x-amz-credential|x-amz-signature|x-goog-signature)$/i.test(key));
        if (!sensitive) return value;
        // Do not preserve signed URL parameters or fragments beside a known credential.
        return `${url.origin}${url.pathname}?[redacted parameters]`;
      } catch { return '[redacted URL]'; }
    })
    .replace(/((?:["']\s*)?\b(?:authorization|proxy[-_]?authorization|cookie|set[-_]?cookie|client[-_]?assertion|client[-_]?secret|password|secret|access[-_]?token|refresh[-_]?token|id[-_]?token|token|code[-_]?verifier|api[-_]?key)\b\s*(?:["']\s*)?[:=]\s*)(?:"(?:\\.|[^"\\])*"|'(?:\\.|[^'\\])*'|[^\s,;}&]+)/gi,
      '$1[redacted]');
}

export function stringifyDiagnostic(value: object, space?: number): string {
  return JSON.stringify(value, (key, item: unknown) => {
    if (CREDENTIAL_KEY.test(key) && item !== null && item !== undefined) return '[redacted]';
    return typeof item === 'string' ? redactDiagnosticText(item) : item;
  }, space);
}

/** Keep JSONL framing and decoded-string filtering across arbitrary UTF-8 chunks. */
export function diagnosticJsonlStream(): Transform {
  const decoder = new StringDecoder('utf8');
  let pending = '';
  const line = (value: string): string => {
    if (!value.trim()) return value;
    try { return stringifyDiagnostic(JSON.parse(value)); }
    catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
      return JSON.stringify({ diagnostic: 'Malformed JSONL record withheld during diagnostic export' });
    }
  };
  return new Transform({
    transform(chunk: Buffer, _encoding, callback) {
      try {
        pending += decoder.write(chunk);
        let end: number;
        while ((end = pending.indexOf('\n')) >= 0) {
          this.push(line(pending.slice(0, end)) + '\n');
          pending = pending.slice(end + 1);
        }
        callback();
      } catch (error) { callback(error instanceof Error ? error : new Error('Diagnostic redaction failed')); }
    },
    flush(callback) {
      try {
        pending += decoder.end();
        if (pending) this.push(line(pending));
        callback();
      } catch (error) { callback(error instanceof Error ? error : new Error('Diagnostic redaction failed')); }
    },
  });
}

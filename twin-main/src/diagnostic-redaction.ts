// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { unescape } from 'node:querystring';
import { Transform } from 'node:stream';
import { StringDecoder } from 'node:string_decoder';

const CREDENTIAL_KEY = /^(?:authorization|proxy[-_]?authorization|cookie|set[-_]?cookie|client[-_]?assertion|client[-_]?secret|password|secret|access[-_]?token|refresh[-_]?token|id[-_]?token|token|code[-_]?verifier|api[-_]?key|sig|signature|sharedaccesssignature)$/i;
const JWT = /\beyJ[A-Za-z0-9_-]*\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+/g;
const WEB_URL = /\b(?:https?|wss?):\/\/[^\s"'<>]+/gi;

function hasCredentialValue(value: string): boolean {
  return !!value && !/^\.+$/.test(value) && !/^(?:\[redacted\]|<[^>]+>|your[-_][\w-]+|redacted|\*+)[).,;]*$/i.test(value);
}

function isBasicUserPass(token: string): boolean {
  if (!/^[A-Za-z0-9+/]{8,}={0,2}$/.test(token) || token.length % 4 !== 0) return false;
  return /^[\x21-\x39\x3B-\x7E]+:[\x21-\x7E]+$/.test(Buffer.from(token, 'base64').toString('utf8'));
}

function stripTrailingDots(token: string): string {
  let end = token.length;
  while (end > 0 && token[end - 1] === '.') end--;
  return token.slice(0, end);
}

function isProseWordSeries(value: string): boolean {
  const parts = value.split(/[/-]/);
  return parts.length >= 2 && parts.every(part => /^[A-Z]+$|^[A-Za-z][a-z]*$/.test(part));
}

/** Unlike diagnostic redaction, admission requires a credential shape, not just a field name. */
export function inboundCredential(...fields: (string | undefined)[]) {
  for (const text of fields) {
    if (!text) continue;
    if (/-----BEGIN (?:[A-Z0-9]+ )*PRIVATE KEY-----/.test(text)) return 'PEM private key';
    if (text.match(JWT)) return 'JWT';
    if (/\b(?:gh[pousr]_|github_pat_)[A-Za-z0-9_]{20,}/.test(text)) return 'GitHub token';
    if (/\bsk-[A-Za-z0-9_-]{20,}/.test(text)) return 'API key';
    if (/\bAKIA[0-9A-Z]{16}\b/.test(text)) return 'AWS access key';
    for (const [, header, scheme, token] of text.matchAll(/\b(Authorization\s*:\s*)?(Bearer|Basic)\s+([A-Za-z0-9._~+/-]+={0,2})/gi)) {
      if (!hasCredentialValue(token) || /^(?:token|secret|password)\.?$/i.test(token)) continue;
      if (header) return 'authorization token';
      const bare = stripTrailingDots(token);
      if (scheme.toLowerCase() === 'basic') {
        // Bare "basic" is common in English prose ("basic XMLHttpRequest", "Basic authentication/authorization.").
        if (isBasicUserPass(bare) || (/^[A-Za-z0-9+/]{16,}={0,2}$/.test(bare) && /[0-9+=]/.test(bare)))
          return 'authorization token';
        continue;
      }
      // Bare "Bearer" can also appear in prose ("Bearer authentication/authorization.", "Bearer XMLHttpRequest").
      if (isProseWordSeries(bare)) continue;
      if (bare.length >= 24 || (bare.length >= 12 && /[0-9+/=_~]/.test(bare)))
        return 'authorization token';
    }
    for (const [, key] of text.matchAll(/\b(?:AccountKey|SharedAccessKey)\s*=\s*([A-Za-z0-9+/=_-]{12,})/gi)) {
      if (hasCredentialValue(key)) return 'Azure connection string';
    }
    for (const [raw] of text.matchAll(WEB_URL)) {
      const url = URL.parse(raw);
      if (!url) continue;
      if (hasCredentialValue(unescape(url.password))) return 'URL password';
      for (const params of [url.searchParams, new URLSearchParams(url.hash.slice(1))]) {
        for (const [name, value] of params) {
          if (/^(?:sig|sharedaccesssignature|x-amz-signature|access_token|api_key)$/i.test(name) && hasCredentialValue(value))
            return 'signed URL or URL token';
        }
      }
    }
  }
  return undefined;
}

export type InboundCredential = NonNullable<ReturnType<typeof inboundCredential>>;

export function credentialWarning(category: InboundCredential): string {
  return `Message blocked before AI processing: possible ${category}. Delete the message, rotate the credential, and resend without secrets.`;
}

/** Best-effort credential filtering for diagnostic copies, never operational input. */
export function redactDiagnosticText(text: string): string {
  return text
    .replace(/-----BEGIN [^-]*PRIVATE KEY-----[\s\S]*?-----END [^-]*PRIVATE KEY-----/g, '[redacted private key]')
    .replace(/\b(?:Bearer|Basic)\s+[A-Za-z0-9._~+/-]+={0,2}/gi, '[redacted credential]')
    .replace(JWT, '[redacted token]')
    .replace(/\b(?:gh[pousr]_|github_pat_|sk-)[A-Za-z0-9_-]+\b/g, '[redacted token]')
    .replace(WEB_URL, value => {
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

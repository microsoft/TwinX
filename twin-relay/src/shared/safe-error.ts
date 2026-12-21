// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const MAX_ERROR_LENGTH = 160;

const SAFE_ERROR_CLASSES = new Set([
  'AbortError',
  'AuthError',
  'CredentialUnavailableError',
  'Error',
  'FetchError',
  'JOSEError',
  'JWTClaimValidationFailed',
  'JWTExpired',
  'JWSSignatureVerificationFailed',
  'SyntaxError',
  'TimeoutError',
  'TypeError',
]);

const SAFE_IDP_ERROR_CODES = new Set([
  'consent_required',
  'interaction_required',
  'invalid_client',
  'invalid_grant',
  'invalid_request',
  'invalid_scope',
  'login_required',
  'temporarily_unavailable',
  'unauthorized_client',
  'unsupported_grant_type',
]);

const SERIALIZED_INPUT = /\b(?:serialized\s+)?(?:request|body|payload|headers?)\b\s*[:=]\s*(?:\{|\[)[\s\S]*$/i;
const RAW_IDP_DESCRIPTION = /\berror_description\b\s*[:=]\s*(?:"[^"]*"|'[^']*'|[^;,&}]+)(?=[;,&}]|$)/gi;
const SENSITIVE_FIELD = /(?:["']\s*)?\b(?:authorization|proxy-authorization|cookie|set-cookie|headers?|credential|client_assertion|client_secret|password|secret|access_token|refresh_token|id_token|token|code_verifier|error_description)\b\s*(?:["']\s*)?[:=]\s*(?:"[^"]*"|'[^']*'|[^,;}]+)/gi;
const IDENTITY_FIELD = /(?:["']\s*)?\b(?:oid|tid|upn|preferred_username|email|user(?:name|id)?|subject|sub)\b\s*(?:["']\s*)?[:=]\s*(?:"[^"]*"|'[^']*'|[^,;\s}]+)/gi;
const URL_WITH_QUERY = /\b(?:https?|wss?):\/\/[^\s"'<>]+/gi;
const BEARER_TOKEN = /\bBearer\s+[A-Za-z0-9._~+/-]+={0,2}/gi;
const JWT_LIKE = /\beyJ[A-Za-z0-9_-]*\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g;
const OPAQUE_TOKEN = /\b[A-Za-z0-9_-]{48,}\b/g;
const GUID = /\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi;
const EMAIL = /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi;
const JSON_PAYLOAD_START = /(?:^|[\s(=:])(?:\{|\[)\s*["'][^"']+["']\s*:/;

function errorText(error: unknown): string {
  if (typeof error === 'string') return error;
  if (!error || typeof error !== 'object') return '';
  try {
    const message = (error as { message?: unknown }).message;
    return typeof message === 'string' ? message : '';
  } catch {
    return '';
  }
}

function normalize(value: string): string {
  return value.replace(/[\u0000-\u001F\u007F]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function redactUrl(raw: string): string {
  const trailing = raw.match(/[),.;]+$/)?.[0] ?? '';
  const candidate = trailing ? raw.slice(0, -trailing.length) : raw;
  try {
    const url = new URL(candidate);
    return `${url.protocol}//${url.host}${url.pathname}${trailing}`;
  } catch {
    return '[redacted]';
  }
}

/** Bounded, text-only diagnostic detail safe for relay logs and telemetry. */
export function sanitizeErrorMessage(error: unknown): string {
  let value = normalize(errorText(error));
  if (!value) return 'unknown';

  value = value.replace(SERIALIZED_INPUT, '[redacted]');
  const jsonStart = value.search(JSON_PAYLOAD_START);
  if (jsonStart >= 0) value = `${value.slice(0, jsonStart).trimEnd()} [redacted]`;

  value = value
    .replace(URL_WITH_QUERY, redactUrl)
    .replace(RAW_IDP_DESCRIPTION, '[redacted]')
    .replace(SENSITIVE_FIELD, '[redacted]')
    .replace(IDENTITY_FIELD, '[redacted]')
    .replace(BEARER_TOKEN, '[redacted]')
    .replace(JWT_LIKE, '[redacted]')
    .replace(OPAQUE_TOKEN, '[redacted]')
    .replace(GUID, '[redacted]')
    .replace(EMAIL, '[redacted]');

  value = normalize(value);
  return value.length <= MAX_ERROR_LENGTH ? value || 'unknown' : `${value.slice(0, MAX_ERROR_LENGTH - 3)}...`;
}

/** Return only a fixed, recognized error class; custom class names are untrusted input. */
export function safeErrorClass(error: unknown): string {
  if (!error || typeof error !== 'object') return 'Error';
  try {
    const name = (error as { name?: unknown }).name;
    return typeof name === 'string' && SAFE_ERROR_CLASSES.has(name) ? name : 'Error';
  } catch {
    return 'Error';
  }
}

/** Keep only stable OAuth protocol error codes, never provider prose. */
export function safeIdpErrorCode(value: unknown): string | undefined {
  return typeof value === 'string' && SAFE_IDP_ERROR_CODES.has(value) ? value : undefined;
}

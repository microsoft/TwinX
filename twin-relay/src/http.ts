// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomBytes } from 'node:crypto';
import express, { type Express, type RequestHandler, type Response } from 'express';
import compression from 'compression';
import { log } from './shared/log.js';
import type { StrongCspConfig, StrongCspMode } from './portal/admin-settings.js';

export const RELAY_PERMISSIONS_POLICY =
  'camera=(), microphone=(), geolocation=(), payment=(), usb=()';

export const RELAY_DEFAULT_CSP =
  "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'";

export const RELAY_STRONG_DEFAULT_CSP =
  `${RELAY_DEFAULT_CSP}; sandbox`;

export const PORTAL_TRUSTED_TYPES =
  'twin-network-ui twin-monaco defaultWorkerFactory';

export type RelayCspKind =
  | 'default'
  | 'portal'
  | 'whats-new'
  | 'monaco-worker';

export interface RelayHttpOptions {
  getStrongCspConfig?: () => StrongCspConfig;
}

function buildHtmlCsp(options: {
  frameAncestors: string;
  scriptSrc: string;
  connectSrc: string;
  baseUri?: string;
  trustedTypes?: { requireScript: boolean; policies?: string };
  reportUri?: string;
}): string {
  const directives = [
    "default-src 'self'",
    `base-uri ${options.baseUri ?? "'self'"}`,
    "object-src 'none'",
    `frame-ancestors ${options.frameAncestors}`,
    "form-action 'self' https://login.microsoftonline.com",
    `script-src ${options.scriptSrc}`,
    "style-src 'self' 'unsafe-inline'",
    "img-src 'self' data: blob:",
    "font-src 'self' data:",
    "media-src 'self'",
    `connect-src ${options.connectSrc}`,
    "worker-src 'self' blob:",
    "frame-src 'self'",
  ];
  if (options.trustedTypes?.requireScript) {
    directives.push("require-trusted-types-for 'script'");
    if (options.trustedTypes.policies) {
      directives.push(`trusted-types ${options.trustedTypes.policies}`);
    }
  }
  if (options.reportUri) directives.push(`report-uri ${options.reportUri}`);
  return directives.join('; ');
}

export const PORTAL_CSP = buildHtmlCsp({
  frameAncestors: "'self'",
  scriptSrc: "'self' 'unsafe-inline'",
  connectSrc: "'self'",
});

// What's New strips inline scripts (stripScriptBlocks); keep script-src closed.
export const WHATS_NEW_CSP = buildHtmlCsp({
  frameAncestors: "'self'",
  scriptSrc: "'none'",
  connectSrc: "'self'",
});

function withReportUri(policy: string, reportUri?: string): string {
  return reportUri ? `${policy}; report-uri ${reportUri}` : policy;
}

export function buildRelayCspHeaders(
  kind: RelayCspKind,
  options: { mode: StrongCspMode; nonce?: string; reportUri?: string },
): { csp: string; reportOnly?: string } {
  const { mode, nonce, reportUri } = options;
  if (kind === 'default') {
    return {
      csp: mode === 'off' ? RELAY_DEFAULT_CSP : withReportUri(RELAY_STRONG_DEFAULT_CSP, reportUri),
    };
  }
  if (kind === 'monaco-worker') {
    const baseWorker = "default-src 'self'; base-uri 'none'; object-src 'none'; script-src 'self'";
    const tt = "require-trusted-types-for 'script'; trusted-types defaultWorkerFactory twin-monaco";
    if (mode === 'off') return { csp: PORTAL_CSP };
    if (mode === 'enforce-all') return { csp: withReportUri(`${baseWorker}; ${tt}`, reportUri) };
    return {
      csp: withReportUri(baseWorker, reportUri),
      reportOnly: withReportUri(`${baseWorker}; ${tt}`, reportUri),
    };
  }

  const isWhatsNew = kind === 'whats-new';
  const baseline = isWhatsNew ? WHATS_NEW_CSP : PORTAL_CSP;
  if (mode === 'off') return { csp: baseline };

  const frameAncestors = "'self'";
  const connectSrc = "'self'";
  const strictScriptSrc = isWhatsNew ? "'none'" : `'nonce-${nonce ?? ''}' 'strict-dynamic'`;
  const ttConfig = isWhatsNew
    ? { requireScript: true }
    : { requireScript: true, policies: PORTAL_TRUSTED_TYPES };

  if (mode === 'report-only') {
    return {
      csp: baseline,
      reportOnly: buildHtmlCsp({
        frameAncestors,
        connectSrc,
        baseUri: "'none'",
        scriptSrc: strictScriptSrc,
        trustedTypes: ttConfig,
        reportUri,
      }),
    };
  }
  if (mode === 'enforce-nonce') {
    const ttReportOnly = isWhatsNew
      ? "require-trusted-types-for 'script'"
      : `require-trusted-types-for 'script'; trusted-types ${PORTAL_TRUSTED_TYPES}`;
    return {
      csp: buildHtmlCsp({
        frameAncestors,
        connectSrc,
        baseUri: "'none'",
        scriptSrc: strictScriptSrc,
        reportUri,
      }),
      reportOnly: withReportUri(ttReportOnly, reportUri),
    };
  }
  return {
    csp: buildHtmlCsp({
      frameAncestors,
      connectSrc,
      baseUri: "'none'",
      scriptSrc: strictScriptSrc,
      trustedTypes: ttConfig,
      reportUri,
    }),
  };
}

export function applyRelayCsp(res: Response, kind: RelayCspKind): void {
  const cfg = (res.locals.strongCspConfig as StrongCspConfig | undefined) ?? { mode: 'enforce-all' };
  const nonce = typeof res.locals.cspNonce === 'string' ? res.locals.cspNonce : undefined;
  const { csp, reportOnly } = buildRelayCspHeaders(kind, {
    mode: cfg.mode,
    nonce,
    reportUri: cfg.reportUri,
  });
  res.locals.relayCspKind = kind;
  res.setHeader('Content-Security-Policy', csp);
  if (reportOnly) res.setHeader('Content-Security-Policy-Report-Only', reportOnly);
  else res.removeHeader('Content-Security-Policy-Report-Only');
}

/**
 * Injects `nonce="..."` on executable `<script>` opening tags in an HTML
 * document while jumping across each `<script>...</script>` body so literal
 * `<script` text inside JS strings is never modified.
 */
export function injectScriptNonces(html: string, nonce: string): string {
  if (!nonce || !/<script(?=[\s/>])/i.test(html)) return html;
  const lower = html.toLowerCase();
  let out = '';
  let i = 0;
  while (i < html.length) {
    const start = lower.indexOf('<script', i);
    if (start === -1) {
      out += html.slice(i);
      break;
    }
    const nextChar = html[start + 7];
    if (nextChar && !/[\s/>]/.test(nextChar)) {
      out += html.slice(i, start + 7);
      i = start + 7;
      continue;
    }
    // Locate the closing '>' of the opening <script ...> tag, honoring quotes.
    let tagEnd = -1;
    let quote = '';
    for (let j = start + 7; j < html.length; j++) {
      const ch = html[j];
      if (quote) {
        if (ch === quote) quote = '';
      } else if (ch === '"' || ch === "'") {
        quote = ch;
      } else if (ch === '>') {
        tagEnd = j;
        break;
      }
    }
    if (tagEnd === -1) {
      out += html.slice(i);
      break;
    }
    const openTag = html.slice(start, tagEnd + 1);
    const attrs = openTag.slice(7, -1);
    const hasNonce = /\bnonce\s*=/i.test(attrs);
    const isJsonData = /\btype\s*=\s*(?:"application\/json"|'application\/json'|application\/json(?=[\s/>]|$))/i.test(attrs);
    out += html.slice(i, start);
    out += (hasNonce || isJsonData)
      ? openTag
      : `<script nonce="${nonce}"${openTag.slice(7)}`;
    const closeStart = lower.indexOf('</script', tagEnd + 1);
    if (closeStart === -1) {
      out += html.slice(tagEnd + 1);
      break;
    }
    const closeEnd = html.indexOf('>', closeStart + 8);
    if (closeEnd === -1) {
      out += html.slice(tagEnd + 1);
      break;
    }
    out += html.slice(tagEnd + 1, closeEnd + 1);
    i = closeEnd + 1;
  }
  return out;
}

function shouldInjectNonces(res: Response, body: unknown): body is string {
  if (typeof body !== 'string') return false;
  if (res.locals.skipScriptNonce) return false;
  const cfg = res.locals.strongCspConfig as StrongCspConfig | undefined;
  if (!cfg || cfg.mode === 'off') return false;
  if (typeof res.locals.cspNonce !== 'string' || !res.locals.cspNonce) return false;
  const ct = String(res.getHeader('Content-Type') ?? '').toLowerCase();
  if (ct) return ct.includes('text/html');
  return /^\s*<(?:!doctype\s+html|html)\b/i.test(body);
}

export function configureRelayHttp(app: Express, options?: RelayHttpOptions): void {
  app.disable('x-powered-by');
  // Global baseline security headers applied before static files, APIs and 404 handlers.
  // COOP: same-origin and COEP: require-corp are intentionally omitted to keep Teams
  // iframe embedding, AAD SSO popup window.opener handoff, and Dev Tunnel fetches working.
  app.use((_req, res, next) => {
    const strongCspConfig = options?.getStrongCspConfig?.() ?? { mode: 'enforce-all' as const };
    res.locals.strongCspConfig = strongCspConfig;
    res.locals.cspNonce = randomBytes(16).toString('base64');
    res.set({
      'X-Content-Type-Options': 'nosniff',
      'Strict-Transport-Security': 'max-age=31536000',
      'Permissions-Policy': RELAY_PERMISSIONS_POLICY,
      'Cross-Origin-Resource-Policy': 'same-origin',
    });
    applyRelayCsp(res, 'default');
    const originalSend = res.send.bind(res);
    res.send = ((body?: unknown) => {
      if (shouldInjectNonces(res, body)) {
        return originalSend(injectScriptNonces(body, String(res.locals.cspNonce)));
      }
      return originalSend(body);
    }) as Response['send'];
    next();
  });
  const portalResponse: RequestHandler = (req, res, next) => {
    res.locals.portalResponse = true;
    applyRelayCsp(res, req.baseUrl === '' && /^\/whats-new\/?$/i.test(req.path) ? 'whats-new' : 'portal');
    res.set('Cache-Control', 'private, no-store');
    const methods = ['GET', 'HEAD', 'POST', 'PUT', 'PATCH', 'DELETE', 'OPTIONS'];
    if (!methods.includes(req.method)) {
      log.warn('[http] unsupported Portal method', { method: req.method, path: req.path });
      res.set('Allow', methods.join(', ')).status(405).json({ error: 'METHOD_NOT_ALLOWED' });
      return;
    }
    next();
  };
  app.use('/portal', portalResponse);
  app.all(['/', '/whats-new'], portalResponse);
  app.use(['/api', '/peer'], (_req, res, next) => {
    res.set('Cache-Control', 'no-store');
    next();
  });
  app.use(compression({
    filter: (req, res) => {
      const fullPath = (req.originalUrl || req.url || req.path).split('?', 1)[0] ?? '';
      if (/^\/(?:api|peer|portal\/api)(?:\/|$)/i.test(fullPath)) return false;
      if (String(res.getHeader('Cache-Control') ?? '')
        .split(',').some(value => value.trim().toLowerCase() === 'no-store')) return false;
      const contentType = String(res.getHeader('Content-Type') ?? '').toLowerCase();
      if (contentType.startsWith('text/event-stream')
        || /^application\/(?:[a-z0-9.+-]+\+)?json\b/.test(contentType)) return false;
      return compression.filter(req, res);
    },
  }));
  app.use(express.json({ limit: '4mb' }));
  app.use((error: unknown, req: express.Request, res: express.Response, _next: express.NextFunction) => {
    const status = error && typeof error === 'object' && 'status' in error && error.status === 413 ? 413 : 400;
    log.warn('[http] request body rejected', { method: req.method, path: req.path, status });
    res.status(status).json({ error: status === 413 ? 'REQUEST_TOO_LARGE' : 'INVALID_REQUEST_BODY' });
  });
}

// Mount after all routes so unmatched 404s and fallthrough:false static misses
// do not reach Express finalhandler (which overwrites CSP to bare "default-src 'none'").
export function mountRelayNotFound(app: Express): void {
  app.use((_req, res) => {
    applyRelayCsp(res, 'default');
    res.status(404).type('text/plain').send('Not Found');
  });
  app.use((err: unknown, _req: express.Request, res: express.Response, next: express.NextFunction) => {
    if (res.headersSent) { next(err); return; }
    const rawStatus = err && typeof err === 'object' && 'status' in err
      ? Number((err as { status?: unknown }).status) : 500;
    const status = Number.isInteger(rawStatus) && rawStatus >= 400 && rawStatus <= 599 ? rawStatus : 500;
    if (status >= 500) {
      log.error('[http] unhandled route error', { status, err: err instanceof Error ? err.message : String(err) });
    }
    applyRelayCsp(res, 'default');
    res.status(status).type('text/plain').send(status === 404 ? 'Not Found' : 'Error');
  });
}

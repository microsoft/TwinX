import type { Express, Request, Response, NextFunction } from 'express';
import { rateLimit } from 'express-rate-limit';
import multer from 'multer';
import type { AgentConfig } from './config.js';
import type { BotProfileEvent } from './relay-client.js';
import { BOT_PERSONA_MAX_LENGTH, loadBotPersona, writeBotPersona } from './agent-files/index.js';
import { getLogger } from './log.js';

const blog = getLogger('bot-identity');
const PRESET_SLUG_RE = /^[a-z0-9-]{1,40}$/;
const AVATAR_JOB_ID_RE = /^job-\d{13}-[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/;
const ICON_UPLOAD_MAX_BYTES = 8 * 1024 * 1024;

export interface BotIdentityRouteState {
  cfg: AgentConfig | null;
  pkce: { getToken(): Promise<{ accessToken: string }> } | null;
}

export interface BotIdentityRouteDeps {
  snapshot: () => unknown;
  applyProfileSync: (profile: BotProfileEvent) => Promise<unknown>;
  /** Resolve the active bot's local persona file (`<dataDir>/bot-persona.md`)
   *  at request time so onboarding/import re-homing never writes to `.onboarding`. */
  getBotPersonaPath?: () => string | null | undefined;
}

function relayHttpOrigin(cfg: AgentConfig): string {
  const url = new URL(cfg.relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, ''));
  if (url.protocol !== 'http:' && url.protocol !== 'https:') throw new Error('Relay URL must use http or https.');
  return url.origin;
}

async function relayAuth(state: BotIdentityRouteState, res: Response): Promise<{ origin: string; botAppId: string; token: string } | null> {
  if (!state.cfg) { res.status(409).json({ ok: false, error: 'No bot configured.' }); return null; }
  if (!state.pkce) { res.status(503).json({ ok: false, error: 'Owner sign-in is not ready. Sign in and retry.' }); return null; }
  try {
    const origin = relayHttpOrigin(state.cfg);
    const { accessToken } = await state.pkce.getToken();
    return { origin, botAppId: state.cfg.botAppId, token: accessToken };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    blog.warn('bot-identity auth failed', { err: msg });
    res.status(503).json({ ok: false, error: `Could not authenticate with Relay: ${msg}` });
    return null;
  }
}

async function readRelayJson(response: globalThis.Response): Promise<Record<string, unknown>> {
  const text = await response.text();
  if (!text) return {};
  try {
    const parsed = JSON.parse(text);
    return parsed && typeof parsed === 'object' ? parsed as Record<string, unknown> : {};
  } catch { return {}; }
}

async function proxyBinaryImage(
  res: Response,
  url: string,
  token: string,
  opts: { cacheControl: string; defaultType: string; timeoutMs: number; label: string },
): Promise<Buffer | null> {
  try {
    const upstream = await fetch(url, { headers: { authorization: `Bearer ${token}` }, signal: AbortSignal.timeout(opts.timeoutMs) });
    if (!upstream.ok) { res.sendStatus(upstream.status); return null; }
    const bytes = Buffer.from(await upstream.arrayBuffer());
    res.set({ 'Cache-Control': opts.cacheControl, 'Content-Type': upstream.headers.get('content-type') || opts.defaultType, 'X-Content-Type-Options': 'nosniff' });
    res.send(bytes);
    return bytes;
  } catch (err) {
    blog.warn(`${opts.label} proxy failed`, { err: err instanceof Error ? err.message : String(err) });
    res.sendStatus(502);
    return null;
  }
}

export function registerBotIdentityRoutes(app: Express, state: BotIdentityRouteState, deps: BotIdentityRouteDeps): void {
  const identityWriteLimit = rateLimit({ windowMs: 60_000, limit: 30, standardHeaders: true, legacyHeaders: false });
  const identityReadLimit = rateLimit({ windowMs: 60_000, limit: 120, standardHeaders: true, legacyHeaders: false });
  const identityImageLimit = rateLimit({ windowMs: 60_000, limit: 3000, standardHeaders: true, legacyHeaders: false });
  const presetIconCache = new Map<string, Buffer>();
  const iconUpload = multer({
    storage: multer.memoryStorage(),
    limits: { fileSize: ICON_UPLOAD_MAX_BYTES, files: 2, fields: 16 },
  }).fields([{ name: 'iconColor', maxCount: 1 }, { name: 'iconOutline', maxCount: 1 }]);

  const parseIconUpload = (req: Request, res: Response, next: NextFunction): void => {
    iconUpload(req, res, (err: unknown) => {
      if (!err) { next(); return; }
      const code = (err as { code?: string })?.code;
      res.status(400).json({
        ok: false,
        error: code === 'LIMIT_FILE_SIZE' ? 'Image must be 8 MiB or smaller.' : (err instanceof Error ? err.message : 'Invalid upload payload.'),
      });
    });
  };

  // Onboarding can re-home the active bot after route registration. No Relay sign-in is needed.
  const resolveActivePersonaPath = (res: Response): string | null => {
    res.set('Cache-Control', 'no-store');
    if (!state.cfg) { res.status(409).json({ ok: false, error: 'No bot configured.' }); return null; }
    const filePath = deps.getBotPersonaPath?.();
    if (!filePath) { res.status(404).json({ ok: false, error: 'Bot persona path is not configured.' }); return null; }
    return filePath;
  };

  app.get('/api/bot-identity/persona', identityReadLimit, (_req: Request, res: Response) => {
    const filePath = resolveActivePersonaPath(res);
    if (!filePath) return;
    try {
      res.json({ ok: true, persona: loadBotPersona(filePath).trim(), maxLength: BOT_PERSONA_MAX_LENGTH });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      blog.warn('bot-persona read failed', { err: msg });
      res.status(500).json({ ok: false, error: 'Could not read bot-persona.md. Check local file permissions.' });
    }
  });

  app.put('/api/bot-identity/persona', identityWriteLimit, (req: Request, res: Response) => {
    const filePath = resolveActivePersonaPath(res);
    if (!filePath) return;
    const body = req.body as { persona?: unknown } | null | undefined;
    if (!body || typeof body !== 'object' || typeof body.persona !== 'string') {
      res.status(400).json({ ok: false, error: 'Persona must be a string.' });
      return;
    }
    try {
      const saved = writeBotPersona(filePath, body.persona).trim();
      res.json({ ok: true, persona: saved, maxLength: BOT_PERSONA_MAX_LENGTH });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      if (err instanceof RangeError) {
        res.status(400).json({ ok: false, error: msg });
        return;
      }
      blog.warn('bot-persona write failed', { err: msg });
      res.status(500).json({ ok: false, error: 'Could not save bot-persona.md. Check local file permissions.' });
    }
  });

  app.get('/api/bot-identity', identityReadLimit, async (_req: Request, res: Response) => {
    const auth = await relayAuth(state, res);
    if (!auth) return;
    try {
      const upstream = await fetch(`${auth.origin}/portal/bots/${encodeURIComponent(auth.botAppId)}/appearance`, {
        headers: { authorization: `Bearer ${auth.token}`, accept: 'application/json' },
        signal: AbortSignal.timeout(15_000),
      });
      if (upstream.status === 404) {
        res.json({ ok: true, supported: false, reason: 'relay_upgrade_required', botAppId: auth.botAppId, displayName: state.cfg?.displayName ?? '', status: deps.snapshot() });
        return;
      }
      const data = await readRelayJson(upstream);
      if (!upstream.ok) {
        res.status(upstream.status).json({ ok: false, error: typeof data.error === 'string' && data.error ? data.error : `Relay returned HTTP ${upstream.status}.` });
        return;
      }
      res.json({ ok: true, supported: true, ...data, status: deps.snapshot() });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      blog.warn('bot-identity fetch failed', { err: msg });
      res.status(502).json({ ok: false, error: `Could not reach Relay: ${msg}` });
    }
  });

  app.get('/api/bot-identity/preset-icon/:slug', identityImageLimit, async (req: Request, res: Response) => {
    const slug = String(req.params.slug ?? '').trim();
    if (!PRESET_SLUG_RE.test(slug)) { res.status(400).json({ ok: false, error: 'Invalid preset icon slug.' }); return; }
    const file = req.query.size === '192' ? 'color-192.png' : 'color-thumb.png';
    const cacheKey = `${slug}/${file}`;
    const cached = presetIconCache.get(cacheKey);
    if (cached) { res.set({ 'Cache-Control': 'public, max-age=86400', 'Content-Type': 'image/png', 'X-Content-Type-Options': 'nosniff' }); res.send(cached); return; }
    const auth = await relayAuth(state, res);
    if (!auth) return;
    const bytes = await proxyBinaryImage(res, `${auth.origin}/portal/preset-icons/${encodeURIComponent(slug)}/${file}`, auth.token, {
      cacheControl: 'public, max-age=86400', defaultType: 'image/png', timeoutMs: 10_000, label: 'preset icon',
    });
    if (bytes && presetIconCache.size < 2000) presetIconCache.set(cacheKey, bytes);
  });

  app.get('/api/bot-identity/avatars', identityReadLimit, async (req: Request, res: Response) => {
    const auth = await relayAuth(state, res);
    if (!auth) return;
    const before = typeof req.query.before === 'string' && req.query.before.trim() ? req.query.before.trim() : null;
    if (before && !AVATAR_JOB_ID_RE.test(before)) { res.status(400).json({ ok: false, error: 'Invalid avatar page cursor.' }); return; }
    try {
      const qs = before ? `?before=${encodeURIComponent(before)}` : '';
      const upstream = await fetch(`${auth.origin}/portal/avatar-library${qs}`, {
        headers: { authorization: `Bearer ${auth.token}`, accept: 'application/json' },
        signal: AbortSignal.timeout(15_000),
      });
      const data = await readRelayJson(upstream);
      if (!upstream.ok) {
        res.status(upstream.status).json({ ok: false, error: typeof data.error === 'string' && data.error ? data.error : `Relay returned HTTP ${upstream.status}.` });
        return;
      }
      const items = Array.isArray(data.items)
        ? data.items.map((item) => {
          const rec = item && typeof item === 'object' ? item as Record<string, unknown> : {};
          const id = typeof rec.id === 'string' ? rec.id : '';
          return { ...rec, thumbnailUrl: id ? `/api/bot-identity/avatars/${encodeURIComponent(id)}/image?thumb=1` : '' };
        })
        : [];
      res.json({ ok: true, items, next: typeof data.next === 'string' ? data.next : null, studioUrl: typeof data.studioUrl === 'string' ? data.studioUrl : null });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      blog.warn('avatar library proxy failed', { err: msg });
      res.status(502).json({ ok: false, error: `Could not reach Twin Avatar library: ${msg}` });
    }
  });

  app.get('/api/bot-identity/avatars/:id/image', identityImageLimit, async (req: Request, res: Response) => {
    const id = String(req.params.id ?? '').trim();
    if (!AVATAR_JOB_ID_RE.test(id)) { res.status(400).json({ ok: false, error: 'Invalid avatar ID.' }); return; }
    const auth = await relayAuth(state, res);
    if (!auth) return;
    const qs = req.query.thumb === '1' ? '?thumb=1' : '';
    await proxyBinaryImage(res, `${auth.origin}/portal/avatar-library/${encodeURIComponent(id)}/image${qs}`, auth.token, {
      cacheControl: 'private, max-age=300', defaultType: 'image/jpeg', timeoutMs: 15_000, label: 'avatar image',
    });
  });

  app.post('/api/bot-identity', identityWriteLimit, parseIconUpload, async (req: Request, res: Response) => {
    const auth = await relayAuth(state, res);
    if (!auth) return;
    const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
    const displayName = typeof body.displayName === 'string' ? body.displayName.trim() : '';
    const revision = typeof body.revision === 'string' ? body.revision.trim() : '';
    const iconMode = typeof body.iconMode === 'string' ? body.iconMode.trim() : 'keep';
    const presetSlug = typeof body.presetSlug === 'string' ? body.presetSlug.trim() : '';
    const avatarJobId = typeof body.avatarJobId === 'string' ? body.avatarJobId.trim() : '';
    const files = (req.files && typeof req.files === 'object' ? req.files : {}) as Record<string, Express.Multer.File[]>;
    const colorFile = files.iconColor?.[0];
    const outlineFile = files.iconOutline?.[0];

    if (!displayName) { res.status(400).json({ ok: false, error: 'Display name is required.' }); return; }
    if (!revision) { res.status(400).json({ ok: false, error: 'Missing revision. Reload Bot identity and try again.' }); return; }
    if (!['keep', 'preset', 'upload', 'avatar'].includes(iconMode)) { res.status(400).json({ ok: false, error: 'Choose a valid avatar option.' }); return; }
    if (iconMode === 'preset' && !PRESET_SLUG_RE.test(presetSlug)) { res.status(400).json({ ok: false, error: 'Choose a valid emoji preset.' }); return; }
    if (iconMode === 'avatar' && !AVATAR_JOB_ID_RE.test(avatarJobId)) { res.status(400).json({ ok: false, error: 'Select an image from your Twin Avatar library.' }); return; }
    if (iconMode === 'upload' && !colorFile && !outlineFile) { res.status(400).json({ ok: false, error: 'Choose an image file to upload.' }); return; }

    const form = new FormData();
    form.set('displayName', displayName);
    form.set('revision', revision);
    form.set('iconMode-edit', iconMode);
    if (iconMode === 'preset') form.set('presetSlug', presetSlug);
    if (iconMode === 'avatar') form.set('avatarJobId', avatarJobId);
    if (colorFile) form.set('iconColor', new Blob([new Uint8Array(colorFile.buffer)], { type: colorFile.mimetype || 'application/octet-stream' }), colorFile.originalname || 'color.png');
    if (outlineFile) form.set('iconOutline', new Blob([new Uint8Array(outlineFile.buffer)], { type: outlineFile.mimetype || 'application/octet-stream' }), outlineFile.originalname || 'outline.png');

    try {
      const upstream = await fetch(`${auth.origin}/portal/bots/${encodeURIComponent(auth.botAppId)}/edit`, {
        method: 'POST',
        headers: { authorization: `Bearer ${auth.token}`, accept: 'application/json' },
        body: form,
        signal: AbortSignal.timeout(30_000),
      });
      const data = await readRelayJson(upstream);
      if (!upstream.ok) {
        res.status(upstream.status).json({
          ok: false,
          error: typeof data.error === 'string' && data.error ? data.error : `Relay rejected update (HTTP ${upstream.status}).`,
          ...(typeof data.revision === 'string' ? { revision: data.revision } : {}),
        });
        return;
      }

      const changed = data.changed !== false;
      const bot = data.bot && typeof data.bot === 'object' ? data.bot as Record<string, unknown> : null;
      if (changed && bot && typeof bot.displayName === 'string') {
        let iconColor: Buffer | undefined;
        if (iconMode !== 'keep') {
          try {
            const iconRes = await fetch(`${auth.origin}/portal/bots/${encodeURIComponent(auth.botAppId)}/icon/color`, {
              headers: { authorization: `Bearer ${auth.token}` },
              signal: AbortSignal.timeout(10_000),
            });
            if (iconRes.ok) iconColor = Buffer.from(await iconRes.arrayBuffer());
          } catch (iconErr) {
            blog.warn('bot-identity icon refresh failed; WS botProfile will catch up', { err: iconErr instanceof Error ? iconErr.message : String(iconErr) });
          }
        }
        try {
          await deps.applyProfileSync({
            displayName: bot.displayName,
            ...(iconColor ? { iconColor } : {}),
            ...(typeof bot.teamsAppVersion === 'string' ? { teamsAppVersion: bot.teamsAppVersion, teamsAppUpdateReason: 'branding' } : {}),
            ...(typeof bot.updatedAt === 'number' ? { updatedAt: bot.updatedAt } : {}),
          });
        } catch (syncErr) {
          blog.warn('bot-identity local profile sync failed', { err: syncErr instanceof Error ? syncErr.message : String(syncErr) });
        }
      }
      res.json({ ok: true, changed, bot, status: deps.snapshot() });
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      blog.warn('bot-identity save failed', { err: msg });
      res.status(502).json({ ok: false, error: `Could not save to Relay: ${msg}` });
    }
  });
}

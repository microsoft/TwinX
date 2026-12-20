// Server-side HTML rendering for portal pages.
// Plain string templates aligned with TwinX Console's Fluent 2 design tokens
// (Light/Dark ready, Strong CSP & WCAG 2.1 AA compliant).

import { createHash, randomUUID } from 'node:crypto';
import { botSearch, glyph, portalHeaderScript, themePicker, workspaceScript } from './bot-workspace.js';
import { botStyles } from './bot-styles.js';
import { portalStyles } from './portal-styles.js';
import { csrfBootstrap, csrfInput } from './csrf.js';
import { PRESENCE_PANEL_SCRIPT, PRESENCE_TOAST_HTML } from './presence-panel.js';
import { localTimestampScript } from './local-timestamp.js';
import { COLUMN_FILTER_SCRIPT } from './column-filters.js';
import { BOT_DISPLAY_NAME_MAX_LENGTH, type BotRecord } from '../registry/bots-repo.js';
import {
  USER_BOT_LIMIT_MAX,
  USER_BOT_LIMIT_MIN,
  tryNormalizeUserBotLimitKey,
  type UserBotLimitRow,
} from '../registry/user-bot-limits.js';
import type { PortalSession, UserRole } from './auth.js';
import { log } from '../shared/log.js';
import { classifyAgentVersion, compareAgentVersions } from '../agent-versions.js';
import { getInstanceId, isTestEnvironment, resolvePortalShortlink } from '../shared/instance-config.js';
export { resolvePortalShortlink };
import {
  TEAMS_ICON_MAX_DIMENSION,
  TEAMS_ICON_MAX_PIXELS,
  TEAMS_ICON_UPLOAD_MAX_BYTES,
} from '../shared/teams-icon.js';
import {
  CSP_REPORT_URI_MAX_LENGTH,
  DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR,
  type StrongCspMode,
} from './admin-settings.js';
import {
  renderAddToTeamsGuide,
  renderCollaborationGuide,
  renderDevWorkspaceGuide,
} from './guidance-pages.js';

function html(strings: TemplateStringsArray, ...values: unknown[]): string {
  let out = strings[0];
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    out += (typeof v === 'string' || typeof v === 'number' || typeof v === 'boolean') ? String(v) : '';
    out += strings[i + 1];
  }
  return out;
}

export interface AdminContact {
  name?: string;
  email: string;
}

const DISABLED_SETTING_VALUES = new Set(['off', 'none', 'false', '0']);

function parseOptionalHttpsUrl(raw: string | undefined): string | undefined {
  const value = raw?.trim() ?? '';
  if (!value || DISABLED_SETTING_VALUES.has(value.toLowerCase())) return undefined;
  if (!URL.canParse(value)) return undefined;
  const parsed = new URL(value);
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password) return undefined;
  return parsed.href;
}

/** Optional community channel URL shown in the header nav and top banner. */
export function resolveCommunityUrl(env: NodeJS.ProcessEnv = process.env): string | undefined {
  return parseOptionalHttpsUrl(env.TWIN_COMMUNITY_URL);
}

/** Optional comma-separated admin contacts (`Name <email>` or `email`) for allowlist help. */
export function resolveAdminContacts(env: NodeJS.ProcessEnv = process.env): AdminContact[] {
  const raw = env.TWIN_ADMIN_CONTACTS?.trim() ?? '';
  if (!raw || DISABLED_SETTING_VALUES.has(raw.toLowerCase())) return [];
  const contacts: AdminContact[] = [];
  for (const part of raw.split(',')) {
    const item = part.trim();
    if (!item) continue;
    const named = /^([^<>]+?)\s*<([^<>\s@]+@[^<>\s@]+\.[^<>\s@]+)>$/.exec(item);
    if (named) {
      contacts.push({ name: named[1].trim(), email: named[2].trim() });
      continue;
    }
    if (/^[^<>\s@]+@[^<>\s@]+\.[^<>\s@]+$/.test(item)) {
      contacts.push({ email: item });
    }
  }
  return contacts;
}

function adminContactsHtml(env: NodeJS.ProcessEnv = process.env): string {
  return resolveAdminContacts(env)
    .map((a) => {
      const link = `<a href="https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(a.email)}" target="_blank" rel="noopener">${esc(a.email)}</a>`;
      return a.name ? `${esc(a.name)} (${link})` : link;
    })
    .join(' or ');
}

export function esc(s: string | null | undefined): string {
  if (s == null) return '';
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function botIconHtml(bot: BotRecord): string {
  const base = `/portal/bots/${encodeURIComponent(bot.botAppId)}/icon/color`;
  const fallback = `${base}?fallback=1`;
  return `<img class="bot-icon" src="${esc(base)}" alt="Teams app icon for ${esc(bot.displayName)}" data-fallback-src="${esc(fallback)}">`;
}

const CSS = `
  :root {
    color-scheme: light;
    /* Fluent 2 teamsLightTheme tokens aligned with TwinX Local Console (styles-base.css) */
    --bg: #f5f5f5;
    --bg-elev: #ffffff;
    --bg-elev2: #fafafa;
    --bg-hover: #f0f0f0;
    --bg-pressed: #e0e0e0;
    --border: #e0e0e0;
    --border-strong: #d1d1d1;
    --border-accessible: #616161;
    --text: #242424;
    --text-secondary: #424242;
    --text-muted: #616161;
    --accent: #4f52b2;
    --accent-hover: #444791;
    --accent-bg: #e8ebfa;
    --brand-bg: #5b5fc7;
    --brand-bg-hover: #4f52b2;
    --brand-bg-pressed: #383966;
    --brand-border: #c5cbfa;
    --accent-on: #ffffff;
    --focus: #000000;
    --ok-bg: #f1faf1;
    --ok-fg: #094509;
    --ok-border: #a6d8b7;
    --warn-bg: #fff9f5;
    --warn-fg: #8a3707;
    --warn-border: #f0c29e;
    --bad-bg: #fdf3f4;
    --bad-fg: #6e0811;
    --bad-border: #eeacb2;
    --danger-bg: #c50f1f;
    --danger-bg-hover: #9a0b18;
    --info-bg: #e8f3fc;
    --info-fg: #004377;
    --info-border: #b3d6f2;
    --role-admin-bg: #f3ecfc;
    --role-admin-fg: #5b2d90;
    --role-admin-border: #d7c2f4;
    --sp-1: 4px;
    --sp-2: 8px;
    --sp-3: 12px;
    --sp-4: 16px;
    --sp-5: 24px;
    --radius-1: 4px;
    --radius-2: 6px;
    --radius-3: 10px;
    --shadow-1: 0 0 2px rgba(0,0,0,0.12), 0 1px 2px rgba(0,0,0,0.14);
    --shadow-2: 0 0 2px rgba(0,0,0,0.12), 0 2px 6px rgba(0,0,0,0.14);
    --ease: 150ms cubic-bezier(0.4, 0, 0.2, 1);
  }
  @media (prefers-color-scheme: dark) {
    :root:not([data-theme="light"]) {
      color-scheme: dark;
      --bg: #1f1f1f;
      --bg-elev: #292929;
      --bg-elev2: #242424;
      --bg-hover: #3d3d3d;
      --bg-pressed: #1f1f1f;
      --border: #525252;
      --border-strong: #666666;
      --border-accessible: #adadad;
      --text: #ffffff;
      --text-secondary: #d6d6d6;
      --text-muted: #adadad;
      --accent: #aab1fa;
      --accent-hover: #c5cbfa;
      --accent-bg: #2f2f4a;
      --brand-bg: #4f52b2;
      --brand-bg-hover: #5b5fc7;
      --brand-bg-pressed: #383966;
      --brand-border: #3d3e78;
      --accent-on: #ffffff;
      --focus: #ffffff;
      --ok-bg: #052505;
      --ok-fg: #9fd89f;
      --ok-border: #265926;
      --warn-bg: #4a1e04;
      --warn-fg: #fdcfb4;
      --warn-border: #8a3707;
      --bad-bg: #3b0509;
      --bad-fg: #eeacb2;
      --bad-border: #8f1d28;
      --danger-bg: #c50f1f;
      --danger-bg-hover: #dc2638;
      --info-bg: #004377;
      --info-fg: #a9d3f2;
      --info-border: #1e6299;
      --role-admin-bg: #2e1f47;
      --role-admin-fg: #d7c2f4;
      --role-admin-border: #5b3b8c;
      --shadow-1: 0 0 2px rgba(0,0,0,0.24), 0 1px 2px rgba(0,0,0,0.28);
      --shadow-2: 0 0 2px rgba(0,0,0,0.24), 0 4px 12px rgba(0,0,0,0.34);
    }
  }
  :root[data-theme="dark"] {
    color-scheme: dark;
    --bg: #1f1f1f;
    --bg-elev: #292929;
    --bg-elev2: #242424;
    --bg-hover: #3d3d3d;
    --bg-pressed: #1f1f1f;
    --border: #525252;
    --border-strong: #666666;
    --border-accessible: #adadad;
    --text: #ffffff;
    --text-secondary: #d6d6d6;
    --text-muted: #adadad;
    --accent: #aab1fa;
    --accent-hover: #c5cbfa;
    --accent-bg: #2f2f4a;
    --brand-bg: #4f52b2;
    --brand-bg-hover: #5b5fc7;
    --brand-bg-pressed: #383966;
    --brand-border: #3d3e78;
    --accent-on: #ffffff;
    --focus: #ffffff;
    --ok-bg: #052505;
    --ok-fg: #9fd89f;
    --ok-border: #265926;
    --warn-bg: #4a1e04;
    --warn-fg: #fdcfb4;
    --warn-border: #8a3707;
    --bad-bg: #3b0509;
    --bad-fg: #eeacb2;
    --bad-border: #8f1d28;
    --danger-bg: #c50f1f;
    --danger-bg-hover: #dc2638;
    --info-bg: #004377;
    --info-fg: #a9d3f2;
    --info-border: #1e6299;
    --role-admin-bg: #2e1f47;
    --role-admin-fg: #d7c2f4;
    --role-admin-border: #5b3b8c;
    --shadow-1: 0 0 2px rgba(0,0,0,0.24), 0 1px 2px rgba(0,0,0,0.28);
    --shadow-2: 0 0 2px rgba(0,0,0,0.24), 0 4px 12px rgba(0,0,0,0.34);
  }
  *, *::before, *::after { box-sizing: border-box; }
  body { font-family: "Segoe UI Variable", "Segoe UI", -apple-system, BlinkMacSystemFont, sans-serif; margin: 0; padding: 0; background: var(--bg); color: var(--text); font-size: 14px; line-height: 1.5; }
  .skip-link { position: absolute; left: -9999px; top: auto; width: 1px; height: 1px; overflow: hidden; }
  .skip-link:focus { position: fixed; left: 12px; top: 12px; width: auto; height: auto; overflow: visible; z-index: 2000; padding: 8px 14px; border-radius: var(--radius-2); background: var(--bg-elev); color: var(--accent); border: 2px solid var(--focus); font-size: 14px; font-weight: 600; text-decoration: underline; box-shadow: var(--shadow-2); }
  #main-content:focus { outline: none; }
  .portal-link { display: inline-flex; align-items: center; gap: 6px; padding: 3px 10px; font-size: 12px; line-height: 1.5; border-radius: 999px; background: var(--info-bg); color: var(--info-fg); border: 1px solid var(--info-border); cursor: pointer; font-family: inherit; white-space: nowrap; }
  .portal-link:hover { background: var(--accent-bg); color: var(--accent); border-color: var(--brand-border); }
  .portal-link .portal-link-url { font-family: ui-monospace, SFMono-Regular, monospace; font-weight: 600; }
  .portal-link.copied { background: var(--ok-bg); color: var(--ok-fg); border-color: var(--ok-border); }
  h1 { font-size: 22px; font-weight: 600; letter-spacing: -.015em; line-height: 1.3; margin: 0 0 var(--sp-3) 0; color: var(--text); }
  h2 { font-size: 16px; font-weight: 600; letter-spacing: -.01em; line-height: 1.35; margin: 0 0 var(--sp-3) 0; color: var(--text); }
  h3 { font-size: 14px; font-weight: 600; line-height: 1.4; color: var(--text); }
  table { width: 100%; border-collapse: collapse; background: var(--bg-elev); border: 1px solid var(--border); border-radius: var(--radius-2); overflow: hidden; }
  th, td { text-align: left; padding: 10px 14px; border-bottom: 1px solid var(--border); font-size: 14px; }
  th { background: var(--bg-elev2); color: var(--text-secondary); font-weight: 600; font-size: 13px; }
  tr:last-child td { border-bottom: none; }
  td { vertical-align: middle; }
  td.nowrap, th.nowrap { white-space: nowrap; }
  td.col-actions, th.col-actions { text-align: right; white-space: nowrap; }
  tbody tr:hover { background: var(--bg-hover); }
  .cell-title { font-weight: 600; }
  .cell-sub { font-size: 12px; color: var(--text-muted); margin-top: 2px; }
  .bot-name { display: flex; align-items: center; gap: 10px; min-width: 0; }
  .bot-icon { width: 28px; height: 28px; flex: none; object-fit: cover; border-radius: var(--radius-2); background: var(--bg-elev2); border: 1px solid var(--border); }
  table.fleet td:first-child, table.fleet th:first-child { width: 100%; }
  .table-scroll { overflow-x: auto; border-radius: var(--radius-2); }
  table.owner-bots { min-width: 820px; }
  table.owner-bots th, table.owner-bots td { padding: 9px 11px; font-size: 13px; }
  table.owner-bots .col-actions { min-width: 180px; }
  table.owner-bots .actions { justify-content: flex-end; align-items: center; flex-wrap: nowrap; gap: 6px; }
  table.owner-bots .actions > * { flex-shrink: 0; }
  table.owner-bots .presence-bell { width: 28px; height: 28px; border-radius: var(--radius-2); }
  table.owner-bots .presence-bell svg { width: 16px; height: 16px; }
  table.dense-admin th, table.dense-admin td { padding: 7px 9px; font-family: inherit; font-size: 13px; line-height: 1.3; vertical-align: middle; }
  table.dense-admin th { text-align: left; font-weight: 600; }
  table.dense-admin td { font-weight: 400; }
  table.dense-admin th.col-actions { text-align: right; }
  table.fleet.dense-admin { overflow: visible; border-collapse: separate; border-spacing: 0; }
  table.fleet.dense-admin .col-actions { position: sticky; right: 0; z-index: 1; background: var(--bg-elev); box-shadow: -1px 0 0 var(--border); }
  table.fleet.dense-admin th.col-actions { z-index: 2; background: var(--bg-elev2); }
  table.fleet.dense-admin tbody tr:hover td.col-actions { background: var(--bg-hover); }
  table.dense-admin .badge { padding: 1px 6px; font-size: 11px; line-height: 1.3; }
  table.dense-admin .cell-sub, table.dense-admin .help, table.dense-admin .muted { font-size: 11px; line-height: 1.3; color: var(--text-muted); }
  table.dense-admin code { font: inherit; overflow-wrap: anywhere; }
  table.dense-admin select, table.dense-admin button { box-sizing: border-box; min-height: 26px; border-radius: var(--radius-1); font: inherit; font-size: 11px; line-height: 1; vertical-align: middle; }
  table.dense-admin button { min-width: 26px; padding: 3px 6px; }
  table.dense-admin input[type="number"].bot-limit-input { width: 68px; min-height: 26px; padding: 2px 6px; margin: 0 4px 0 0; font-size: 12px; vertical-align: middle; }
  .bot-limit-cell { display: flex; flex-wrap: wrap; align-items: center; gap: 4px; }
  .bot-limit-preset-form { display: flex; flex-wrap: wrap; align-items: flex-end; gap: 12px; margin-top: 12px; }
  .bot-limit-preset-form .field { display: flex; flex-direction: column; min-width: 160px; }
  .bot-limit-preset-form .field-key { flex: 1 1 280px; }
  .bot-limit-preset-form .field-limit { width: 140px; min-width: 120px; }
  .bot-limit-preset-form label { margin-top: 0; }
  .bot-limit-preset-form input { margin-bottom: 0; }
  table.dense-admin .inline-form { vertical-align: middle; }
  .policy-stack { display: grid; gap: 6px; min-width: 150px; }
  table.dense-admin .policy-stack select { field-sizing: content; width: auto; min-width: 72px; max-width: 84px; padding: 1px 16px 1px 5px; border: 1px solid var(--border-strong); background: var(--bg-elev); color: var(--text); }
  .badge { display: inline-flex; align-items: center; gap: 5px; padding: 2px 9px; border-radius: var(--radius-3); font-size: 12px; font-weight: 500; line-height: 1.4; }
  .badge.active { background: var(--ok-bg); color: var(--ok-fg); border: 1px solid var(--ok-border); }
  .badge.pending { background: var(--warn-bg); color: var(--warn-fg); border: 1px solid var(--warn-border); }
  .badge.disabled { background: var(--bad-bg); color: var(--bad-fg); border: 1px solid var(--bad-border); }
  .badge.deprovisioning { background: var(--bad-bg); color: var(--bad-fg); border: 1px solid var(--bad-border); }
  .badge.deprovisioned { background: var(--bg-elev2); color: var(--text-muted); border: 1px solid var(--border); }
  .badge.online { background: var(--ok-bg); color: var(--ok-fg); border: 1px solid var(--ok-border); }
  .badge.offline { background: var(--bg-elev2); color: var(--text-muted); border: 1px solid var(--border); }
  .badge.stale { background: var(--warn-bg); color: var(--warn-fg); border: 1px solid var(--warn-border); }
  .badge.role-admin { background: var(--role-admin-bg); color: var(--role-admin-fg); border: 1px solid var(--role-admin-border); }
  .badge.role-creator { background: var(--info-bg); color: var(--info-fg); border: 1px solid var(--info-border); }
  .badge.role-viewer { background: var(--bg-elev2); color: var(--text-muted); border: 1px solid var(--border-strong); }
  .card { background: var(--bg-elev); border: 1px solid var(--border); border-radius: var(--radius-3); padding: var(--sp-5); margin-bottom: var(--sp-4); box-shadow: var(--shadow-1); }
  button, .btn { background: var(--brand-bg); color: var(--accent-on); border: 1px solid transparent; padding: 7px 16px; border-radius: var(--radius-1); font-family: inherit; font-size: 14px; font-weight: 500; line-height: 1.4; cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; gap: 6px; transition: background var(--ease), border-color var(--ease), color var(--ease); }
  button:hover, .btn:hover { background: var(--brand-bg-hover); color: var(--accent-on); text-decoration: none; }
  button:active, .btn:active { background: var(--brand-bg-pressed); }
  button:disabled, .btn:disabled { opacity: .5; cursor: not-allowed; }
  .btn-danger { background: var(--danger-bg); color: #fff; border-color: transparent; }
  .btn-danger:hover { background: var(--danger-bg-hover); color: #fff; }
  .btn-neutral { background: var(--bg-elev); color: var(--text); border: 1px solid var(--border-strong); }
  .btn-neutral:hover { background: var(--bg-hover); color: var(--text); border-color: var(--border-accessible); }
  .btn-warn { background: var(--warn-bg); color: var(--warn-fg); border: 1px solid var(--warn-border); }
  .btn-warn:hover { background: var(--warn-border); color: var(--warn-fg); }
  .btn-sm { padding: 4px 10px; font-size: 12px; border-radius: var(--radius-1); font-weight: 500; }
  /* Uniform, single-line update-status labels so the Update column reads
     consistently across rows (button OR muted hint, same footprint). */
  .upd { display: inline-block; font-size: 12px; line-height: 24px; white-space: nowrap; }
  .upd-ok { color: var(--ok-fg); }
  .upd-muted { color: var(--text-muted); }
  .badge.preview { background: var(--info-bg); color: var(--info-fg); border: 1px solid var(--info-border); }
  .upd-dash { color: var(--text-muted); }
  /* In-place async states for the remote-update button (see the bot-list
     submit handler in shell()): a spinner while the command is delivered +
     the agent restarts, and a muted retry note on timeout/failure. */
  .upd-updating { color: var(--text-muted); }
  .upd-note { color: var(--warn-fg); margin-right: 6px; }
  .upd-spin {
    display: inline-block; width: 11px; height: 11px; margin-right: 6px; vertical-align: -1px;
    border: 2px solid currentColor; border-right-color: transparent; border-radius: 50%;
    animation: btn-spin 0.7s linear infinite;
  }
  @keyframes btn-spin { to { transform: rotate(360deg); } }
  /* Version tag: one consistent muted style for every row (no padded badge),
     with an amber ⬆ marker only when an update is available. */
  .ver { display: inline-block; font-size: 13px; color: var(--text-muted); white-space: nowrap; font-variant-numeric: tabular-nums; }
  .ver .upd-arrow { color: var(--warn-fg); font-weight: 700; }
  input[type=text], input[type=search], input[type=number], textarea, select, input[type=file] { width: 100%; padding: 8px 10px; border: 1px solid var(--border-strong); border-bottom-color: var(--border-accessible); border-radius: var(--radius-1); font-size: 14px; box-sizing: border-box; font-family: inherit; background: var(--bg-elev); color: var(--text); transition: border-color var(--ease); }
  label { display: block; font-size: 13px; font-weight: 600; margin: 12px 0 6px; color: var(--text); }
  .help { font-size: 12px; color: var(--text-muted); margin-top: 4px; line-height: 1.5; }
  code, pre { font-family: "Cascadia Code", "SF Mono", Consolas, ui-monospace, SFMono-Regular, monospace; }
  code { background: var(--bg-elev2); border: 1px solid var(--border); padding: 1px 5px; border-radius: var(--radius-1); font-size: 12.5px; }
  pre { background: var(--bg-elev2); border: 1px solid var(--border); padding: 12px 14px; border-radius: var(--radius-2); overflow-x: auto; font-size: 12.5px; line-height: 1.55; color: var(--text); }
  pre code { background: none; border: 0; padding: 0; }
  .flash { padding: 12px 16px; border-radius: var(--radius-2); margin-bottom: var(--sp-4); font-size: 14px; line-height: 1.5; }
  .flash.error { background: var(--bad-bg); color: var(--bad-fg); border: 1px solid var(--bad-border); }
  .flash.ok { background: var(--ok-bg); color: var(--ok-fg); border: 1px solid var(--ok-border); }
  .flash.warn { background: var(--warn-bg); color: var(--warn-fg); border: 1px solid var(--warn-border); }
  .flash.info { background: var(--info-bg); color: var(--info-fg); border: 1px solid var(--info-border); }
  .community-banner { display: flex; align-items: center; justify-content: space-between; gap: 12px; }
  .community-banner .banner-icon { width: 20px; height: 20px; vertical-align: middle; margin-right: 8px; flex: none; }
  a { color: var(--accent); text-decoration: none; transition: color var(--ease); }
  a:hover { color: var(--accent-hover); text-decoration: underline; }
  .muted { color: var(--text-muted); }
  .help a:not(.btn), .muted a:not(.btn), .flash a:not(.btn), .card p a:not(.btn), .card li a:not(.btn), .cf-copy a:not(.btn), .hb-edition a { text-decoration: underline; text-underline-offset: 2px; }
  .row { display: flex; gap: 12px; align-items: flex-start; }
  .row > * { flex: 1; }
  .actions { display: flex; gap: 8px; flex-wrap: wrap; align-items: center; }
  .inline-form { display: inline-block; margin: 0; }
  .tabs { display: flex; gap: 4px; margin: 0 0 var(--sp-4) 0; border-bottom: 1px solid var(--border); padding: 0 4px; overflow-x: auto; }
  .tabs a { padding: 8px 14px; color: var(--text-muted); font-size: 14px; font-weight: 500; border: 1px solid transparent; border-bottom: none; border-radius: var(--radius-2) var(--radius-2) 0 0; text-decoration: none; margin-bottom: -1px; white-space: nowrap; }
  .tabs a:hover { color: var(--text); background: var(--bg-hover); text-decoration: none; }
  .tabs a.active { color: var(--accent); background: var(--bg-elev); border-color: var(--border); font-weight: 600; }
  .portal-empty { text-align: center; padding: 36px var(--sp-5); }
  .portal-empty h2 { font-size: 18px; margin-bottom: var(--sp-2); }
  .portal-empty-lead { max-width: 520px; margin: 0 auto var(--sp-4); color: var(--text-muted); font-size: 14px; }
  .portal-empty-steps { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: var(--sp-3); max-width: 720px; margin: 0 auto var(--sp-5); text-align: left; list-style: none; padding: 0; }
  .portal-empty-steps li { background: var(--bg-elev2); border: 1px solid var(--border); border-radius: var(--radius-2); padding: var(--sp-3); font-size: 13px; color: var(--text-secondary); }
  .portal-empty-steps strong { display: block; color: var(--text); margin-bottom: 4px; font-size: 13px; }
  .portal-empty-actions { display: flex; justify-content: center; flex-wrap: wrap; gap: var(--sp-2); }
  .portal-steps { list-style: none; padding: 0; margin: var(--sp-4) 0 var(--sp-2); counter-reset: setup-step; display: grid; gap: var(--sp-3); }
  .portal-steps > li { position: relative; padding: var(--sp-4) var(--sp-4) var(--sp-4) 50px; background: var(--bg-elev2); border: 1px solid var(--border); border-radius: var(--radius-2); counter-increment: setup-step; }
  .portal-steps > li::before { content: counter(setup-step); position: absolute; left: 14px; top: 15px; width: 24px; height: 24px; border-radius: 50%; background: var(--accent-bg); color: var(--accent); border: 1px solid var(--brand-border); font-size: 12px; font-weight: 700; display: grid; place-items: center; }
  .portal-steps > li > b { display: inline-block; margin-bottom: 4px; color: var(--text); }
  @media (max-width: 700px) { .portal-empty-steps { grid-template-columns: 1fr; } }
  .network-workspace { overflow: hidden; border: 1px solid var(--border); border-radius: var(--radius-3); background: var(--bg-elev); box-shadow: var(--shadow-1); }
  .network-toolbar { display: flex; flex-wrap: wrap; align-items: center; gap: 9px; padding: 14px 16px; border-bottom: 1px solid var(--border); }
  .network-toolbar label { margin: 0; }
  .network-toolbar input, .network-toolbar select { min-height: 36px; box-sizing: border-box; padding: 7px 10px; border: 1px solid var(--border-strong); border-radius: var(--radius-2); background: var(--bg-elev); color: var(--text); font: inherit; }
  .network-search { flex: 1 1 280px; }
  .network-search input { width: 100%; }
  .network-view-switch { display: flex; gap: 2px; margin-left: auto; padding: 2px; border: 1px solid var(--border); border-radius: var(--radius-2); background: var(--bg-elev2); }
  .network-view-switch button, .network-graph-tools button { padding: 6px 10px; border: 0; background: var(--bg-elev); color: var(--text-muted); font-size: 12px; }
  .network-view-switch button[aria-pressed=true] { background: var(--accent-bg); color: var(--accent); }
  .network-content { display: grid; grid-template-columns: minmax(0,1fr) auto; min-height: 570px; }
  .network-main { position: relative; min-width: 0; background-image: radial-gradient(var(--border) .7px,transparent .7px); background-size: 23px 23px; }
  #network-graph-wrap { position: relative; overflow: hidden; }
  #network-graph { display: block; width: 100%; height: 650px; touch-action: none; }
  .network-edge { fill: none; stroke: var(--border-strong); stroke-width: 1.2; opacity: .55; }
  .network-edge.selected { stroke: var(--accent); stroke-width: 2; opacity: 1; }
  .network-edge.dimmed { opacity: .08; }
  .network-node { cursor: pointer; outline: none; }
  .network-node.dimmed { opacity: .2; }
  .network-node.dimmed:focus-visible { opacity: 1; }
  .network-node > :first-child { fill: var(--bg-elev); stroke: var(--border-strong); stroke-width: 1.3; }
  .network-node text { fill: var(--text); font: 13px "Segoe UI Variable","Segoe UI",-apple-system,BlinkMacSystemFont,sans-serif; }
  .network-node.owner > rect { fill: var(--ok-bg); stroke: var(--ok-border); stroke-width: 1.5; }
  .network-node.owner > text { font-weight: 600; }
  .network-node.bot.own > rect { stroke: var(--ok-fg); }
  .network-node.bot.peer > rect { stroke: var(--border-accessible); }
  .network-node.bot > circle { fill: var(--ok-bg); }
  .network-topology-label { overflow: hidden; white-space: nowrap; text-overflow: ellipsis; color: var(--text); font: 600 14px/22px "Segoe UI Variable","Segoe UI",-apple-system,BlinkMacSystemFont,sans-serif; }
  .network-topology-avatar { display: grid; width: 32px; height: 32px; place-items: center; color: var(--ok-fg); font: 600 13px/1 "Segoe UI Variable","Segoe UI",-apple-system,BlinkMacSystemFont,sans-serif; }
  .network-topology-avatar:empty::before { content: attr(data-initial); }
  .network-node.bot > text:not(.label) { font-weight: 600; fill: var(--ok-fg); }
  .network-node.chat > rect { fill: var(--warn-bg); stroke: var(--warn-border); }
  .network-node.chat > text:first-of-type { fill: var(--warn-fg); }
  .network-node.selected > :first-child, .network-node:hover > :first-child, .network-node:focus-visible > :first-child { stroke: var(--accent); stroke-width: 2.5; }
  .network-graph-tools { position: absolute; right: 14px; bottom: 14px; display: flex; padding: 3px; border: 1px solid var(--border); border-radius: var(--radius-2); background: var(--bg-elev); box-shadow: var(--shadow-1); }
  #network-directory { display: grid; grid-template-columns: repeat(auto-fill,minmax(210px,1fr)); align-content: start; gap: 12px; min-height: 520px; padding: 16px; background: var(--bg); }
  #network-directory[hidden] { display: none; }
  .network-bot-card { display: flex; min-width: 0; min-height: 180px; flex-direction: column; gap: 10px; padding: 16px; border: 1px solid var(--border-strong); border-radius: var(--radius-3); background: var(--bg-elev); color: var(--text); text-align: left; box-shadow: var(--shadow-1); }
  .network-bot-card:hover, .network-bot-card.selected { border-color: var(--accent); background: var(--bg-elev); box-shadow: var(--shadow-2); }
  .network-card-title { display: block; font-size: 15px; overflow-wrap: anywhere; }
  .network-card-head { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
  .network-card-head > .network-presence { margin-left: auto; }
  .network-presence, .network-graph-presence { --presence-bg: var(--warn-bg); --presence-color: var(--warn-fg); --presence-border: var(--warn-border); }
  .network-presence.online, .network-graph-presence.online { --presence-bg: var(--ok-bg); --presence-color: var(--ok-fg); --presence-border: var(--ok-border); }
  .network-presence.offline, .network-graph-presence.offline { --presence-bg: var(--bg-elev2); --presence-color: var(--text-muted); --presence-border: var(--border-strong); }
  .network-presence { display: inline-flex; align-items: center; flex-shrink: 0; gap: 6px; padding: 4px 9px; border: 1px solid var(--presence-border); border-radius: 999px; background: var(--presence-bg); color: var(--presence-color); font-size: 12px; font-weight: 600; line-height: 1.4; }
  .network-presence::before { content: ''; width: 7px; height: 7px; border-radius: 50%; background: currentColor; }
  .network-graph-presence rect { fill: var(--presence-bg); stroke: var(--presence-border); }
  .network-graph-presence circle { fill: var(--presence-color); }
  .network-graph-presence text { fill: var(--presence-color); font-size: 12px; font-weight: 600; }
  .network-card-avatar { display: grid; place-items: center; flex: 0 0 36px; height: 36px; border-radius: var(--radius-2); background: var(--ok-bg); color: var(--ok-fg); font-weight: 700; }
  .network-card-owner { display: block; margin-top: 2px; color: var(--text-muted); font-size: 11px; font-weight: 400; }
  .network-card-tags { display: flex; flex-wrap: wrap; gap: 5px; }
  .network-card-tag { padding: 3px 7px; border: 1px solid var(--border); border-radius: 999px; background: var(--bg-elev2); color: var(--text-secondary); font-size: 11px; line-height: 1.3; }
  .network-card-meta { margin-top: auto; color: var(--text-muted); font-size: 11px; line-height: 1.45; }
  #network-detail { width: 310px; box-sizing: border-box; padding: 20px; border-left: 1px solid var(--border); background: var(--bg-elev); color: var(--text); overflow-wrap: anywhere; }
  #network-detail h2 { margin-top: 5px; font-size: 19px; color: var(--text); }
  #network-detail h3 { margin: 20px 0 8px; color: var(--text-muted); font-size: 12px; }
  #network-detail code { display: block; font-size: 11px; }
  .network-detail-close { float: right; padding: 0 6px; border: 0; background: transparent; color: var(--text-muted); font-size: 20px; }
  .network-chips { display: flex; flex-wrap: wrap; gap: 5px; }
  .network-chips span { padding: 3px 7px; border-radius: var(--radius-1); background: var(--bg-elev2); color: var(--text-secondary); border: 1px solid var(--border); font-size: 10px; }
  .network-capability { margin: 0; padding: 6px 0; border-bottom: 1px solid var(--border); font-size: 12px; color: var(--text); }
  .network-related { display: flex; justify-content: space-between; width: 100%; margin: 0 0 6px; padding: 7px 9px; border: 1px solid var(--border-strong); background: var(--bg-elev); color: var(--text); text-align: left; font-size: 12px; }
  .network-related:hover { background: var(--bg-hover); }
  .network-action { display: block; box-sizing: border-box; margin-top: 12px; text-align: center; }
  .network-rename { margin-top: 18px; padding-top: 2px; border-top: 1px solid var(--border); }
  .network-rename input { width: 100%; box-sizing: border-box; }
  .network-rename-actions { display: flex; gap: 8px; margin-top: 8px; }
  .network-card-editor textarea, .network-card-editor select { width: 100%; box-sizing: border-box; }
  .network-card-editor select { min-height: 36px; padding: 7px 10px; border: 1px solid var(--border-strong); border-radius: var(--radius-2); background: var(--bg-elev); color: var(--text); font: inherit; }
  .network-editor-actions { display: flex; flex-wrap: wrap; gap: 7px; margin-top: 12px; }
  .network-editor-status { min-height: 18px; margin: 9px 0 0; font-size: 12px; }
  .network-editor-status.error { color: var(--bad-fg); }
  .network-editor-status.ok { color: var(--ok-fg); }
  .network-empty { padding: 90px 20px; text-align: center; color: var(--text-muted); }
  .network-status { display: flex; justify-content: space-between; gap: 12px; padding: 10px 16px; border-top: 1px solid var(--border); color: var(--text-muted); font-size: 11px; }
  .network-key { display: inline-block; width: 9px; height: 9px; margin: 0 5px 0 12px; border: 1px solid var(--ok-border); background: var(--bg-elev); vertical-align: -1px; }
  .network-key.owner, .network-key.bot { border-radius: 50%; }
  .network-key.owner { background: var(--ok-bg); }
  .network-key.chat { border-radius: 3px; background: var(--warn-bg); border-color: var(--warn-border); }
  .sr-only { position: absolute; width: 1px; height: 1px; padding: 0; margin: -1px; overflow: hidden; clip: rect(0,0,0,0); white-space: nowrap; border: 0; }
  @media (max-width: 760px) {
    .network-content { grid-template-columns: 1fr; min-height: 420px; }
    #network-detail { width: auto; border-left: 0; border-top: 1px solid var(--border); }
    .network-view-switch { margin-left: 0; }
    .network-toolbar label { flex: 1 1 100%; }
    .network-toolbar select { width: 100%; }
    #network-directory { grid-template-columns: 1fr; min-height: 360px; }
    .network-status { flex-wrap: wrap; }
  }
  button:focus-visible, a:focus-visible, input:focus-visible, select:focus-visible, textarea:focus-visible {
    outline: 2px solid var(--focus);
    outline-offset: 2px;
  }
  .settings-row + .settings-row { border-top: 1px solid var(--border); margin-top: 18px; padding-top: 18px; }
  .settings-row h3 { font-size: 14px; margin: 0 0 4px; }
  .settings-toggle { display: inline-flex; align-items: center; gap: 8px; margin: 8px 0 0; cursor: pointer; }
  .settings-toggle input { width: auto; margin: 0; }
  .column-filter-button { padding: 3px 7px; margin-left: 5px; font-size: 11px; color: var(--text-muted); background: var(--bg-elev2); border: 1px solid var(--border-strong); border-radius: var(--radius-1); white-space: nowrap; }
  .column-filter-button[data-selected="true"] { background: var(--info-bg); color: var(--info-fg); border-color: var(--info-border); }
  .column-filter { position: fixed; margin: 0; padding: 14px; width: min(320px, calc(100vw - 24px)); max-height: calc(100dvh - 24px); overflow: auto; border: 1px solid var(--border-strong); border-radius: var(--radius-2); background: var(--bg-elev); color: var(--text); box-shadow: var(--shadow-2); font-weight: normal; text-align: left; white-space: normal; }
  .column-filter::backdrop { background: rgba(0,0,0,.35); }
  .column-filter h3 { margin: 0 0 8px; }
  .column-filter input[type="search"] { width: 100%; box-sizing: border-box; margin: 0 0 8px; }
  .column-filter-options { max-height: min(240px, 40dvh); overflow-y: auto; margin: 8px 0 12px; }
  .column-filter-options label { display: flex; align-items: flex-start; gap: 8px; padding: 6px 2px; font-weight: normal; overflow-wrap: anywhere; }
  .column-filter-options label[hidden], .column-filter [hidden] { display: none; }
  .column-filter-options input { width: auto; flex-shrink: 0; margin-top: 3px; }
  .column-filter-actions { display: flex; align-items: center; gap: 8px; }
  .column-filter .column-filter-actions > :is(button, a) { box-sizing: border-box; display: inline-flex; align-items: center; justify-content: center; height: 32px; min-width: 72px; padding: 6px 12px; font: inherit; font-size: 13px; line-height: 18px; border-radius: var(--radius-1); }
  .presence-panel { border-top: 1px solid var(--border); padding-top: 16px; margin-top: 18px; }
  [data-presence-panel] [hidden] { display: none !important; }
  .presence-panel .settings-toggle:has(input:disabled) { opacity: .55; cursor: not-allowed; }
  .presence-bell { position: relative; display: inline-flex; align-items: center; justify-content: center; width: 32px; height: 32px; margin: 0; border: 1px solid var(--border-strong); border-radius: var(--radius-2); color: var(--text-muted); background: var(--bg-elev2); cursor: pointer; transition: color .2s, background .2s, border-color .2s; }
  .presence-bell input { position: absolute; width: 1px; height: 1px; padding: 0; margin: 0; opacity: 0; }
  .presence-bell svg { width: 18px; height: 18px; fill: none; stroke: currentColor; stroke-width: 1.8; stroke-linecap: round; stroke-linejoin: round; }
  .presence-bell:has(input:checked) { color: var(--ok-fg); background: var(--ok-bg); border-color: var(--ok-border); }
  .presence-bell:has(input:focus-visible) { outline: 2px solid var(--focus); outline-offset: 3px; }
  .presence-bell:has(input:disabled) { opacity: .55; cursor: not-allowed; }
  .presence-bell:not(:has(input:disabled)):hover { border-color: currentColor; }
  .presence-bell[aria-busy="true"] { cursor: progress; }
  .presence-bell .bell-slash { stroke-dasharray: 26; stroke-dashoffset: 0; transition: stroke-dashoffset .25s; }
  .presence-bell:has(input:checked) .bell-slash { stroke-dashoffset: 26; }
  .presence-bell.presence-animate:has(input:checked) .bell-body { transform-origin: 12px 4px; animation: presence-ring .55s ease-in-out; }
  .presence-bell.presence-animate:not(:has(input:checked)) .bell-slash { animation: presence-mute .3s ease-out; }
  .presence-control [role="status"] { max-width: 190px; margin: 4px 0 0 auto; font-size: 12px; color: var(--text-muted); white-space: normal; }
  .presence-control [role="status"]:empty { margin: 0; }
  .presence-control [data-presence-disabled] { display: none; }
  .presence-toast { position: fixed; right: max(20px, env(safe-area-inset-right)); bottom: max(20px, env(safe-area-inset-bottom)); z-index: 1000; display: flex; align-items: center; gap: 10px; box-sizing: border-box; max-width: min(380px, calc(100vw - 40px)); padding: 12px 16px; border: 1px solid var(--ok-border); border-radius: var(--radius-3); background: var(--bg-elev); color: var(--text); box-shadow: var(--shadow-2); font-size: 13px; line-height: 1.5; overflow-wrap: anywhere; pointer-events: none; opacity: 0; visibility: hidden; transform: translateY(8px); transition: opacity .18s, transform .18s, visibility .18s; }
  .presence-toast::before { content: '\\2713'; display: grid; place-items: center; flex: 0 0 22px; height: 22px; border-radius: 50%; background: var(--ok-bg); color: var(--ok-fg); font-weight: 600; }
  .presence-toast[data-visible="true"] { opacity: 1; visibility: visible; transform: translateY(0); }
  .presence-toast[data-kind="error"] { color: var(--bad-fg); border-color: var(--bad-border); }
  .presence-toast[data-kind="error"]::before { content: '!'; color: var(--bad-fg); background: var(--bad-bg); }
  .presence-heading { display: flex; align-items: center; gap: 10px; }
  @keyframes presence-ring { 0%,100% { transform: rotate(0); } 20%,60% { transform: rotate(18deg); } 40%,80% { transform: rotate(-15deg); } }
  @keyframes presence-mute { from { stroke-dashoffset: 26; } to { stroke-dashoffset: 0; } }
  @media (prefers-reduced-motion: reduce) { .presence-toast, .presence-bell, .presence-bell .bell-slash { transition: none; } .presence-bell.presence-animate .bell-body, .presence-bell.presence-animate .bell-slash { animation: none; } }
  .presence-history { max-height: 220px; overflow-y: auto; border: 1px solid var(--border); border-radius: var(--radius-2); margin-top: 12px; }
  .presence-history ul { list-style: none; margin: 0; padding: 0; }
  .presence-history li { display: flex; justify-content: space-between; align-items: center; gap: 12px; padding: 9px 12px; border-bottom: 1px solid var(--border); }
  .presence-history li:last-child { border-bottom: 0; }
  .presence-history time { font-size: 12px; color: var(--text-muted); font-variant-numeric: tabular-nums; }
  .presence-panel [role="status"] { font-size: 12px; margin: 6px 0; }
  .settings-count { display: block; margin-top: 4px; font-variant-numeric: tabular-nums; }
  .list-tools { display: flex; flex-wrap: wrap; align-items: end; justify-content: space-between; gap: 8px 16px; width: 100%; margin: 0 0 12px; }
  .list-tools-primary { flex: 1 1 220px; }
  .list-tools-secondary { display: flex; flex-wrap: wrap; align-items: end; justify-content: flex-end; gap: 8px; margin-left: auto; }
  .list-tools label { margin: 0; }
  .list-tools label span { display: block; margin-bottom: 4px; }
  .list-tools input[type=text] { width: 100%; }
  .list-tools select { width: auto; padding: 8px 28px 8px 10px; border: 1px solid var(--border-strong); border-radius: var(--radius-1); background: var(--bg-elev); color: var(--text); font: inherit; font-size: 13px; }
  .list-pager { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-top: 12px; font-size: 13px; color: var(--text-muted); }
  .list-pager .pager-links { display: flex; align-items: center; gap: 8px; }
  .list-pager .disabled { color: var(--text-muted); }
  .pill { display: inline-block; padding: 2px 9px; border-radius: 999px; font-size: 11px; font-weight: 600; background: var(--info-bg); color: var(--info-fg); border: 1px solid var(--info-border); vertical-align: middle; }
  .pill.pill-ok { background: var(--ok-bg); color: var(--ok-fg); border-color: var(--ok-border); }
  .os-toggle { margin: 8px 0; }
  .os-toggle > input { position: absolute; width: 1px; height: 1px; opacity: 0; pointer-events: none; }
  .os-tabs { display: inline-flex; gap: 4px; margin: 6px 0 4px; }
  .os-tabs label { display: inline-block; margin: 0; padding: 6px 14px; font-size: 13px; font-weight: 600; cursor: pointer; border: 1px solid var(--border-strong); border-radius: var(--radius-1); background: var(--bg-elev2); color: var(--text-muted); }
  .os-pane { display: none; }
  #os-win:checked ~ .os-tabs label[for="os-win"],
  #os-mac:checked ~ .os-tabs label[for="os-mac"] { background: var(--bg-elev); color: var(--text); border-color: var(--brand-bg); box-shadow: inset 0 -2px 0 var(--brand-bg); }
  #os-win:checked ~ .os-win-pane,
  #os-mac:checked ~ .os-mac-pane { display: block; }

  /* ---- Notes feature (timeline, editor, ticker) ---- */
  .nt-toolbar { display: flex; align-items: center; gap: 10px; margin-bottom: 14px; }
  .nt-toolbar .sp { flex: 1; }
  .nt-filters { display: flex; flex-wrap: wrap; gap: 8px; margin: 4px 0 18px; }
  .nt-chip { display: inline-flex; align-items: center; gap: 6px; padding: 5px 12px; border-radius: 999px; border: 1px solid var(--border-strong); background: var(--bg-elev); color: var(--text-muted); font-size: 13px; cursor: pointer; text-decoration: none; }
  .nt-chip:hover { text-decoration: none; background: var(--bg-hover); }
  .nt-chip .n { font-size: 12px; font-variant-numeric: tabular-nums; }
  .nt-chip.active { border-color: var(--c, var(--brand-bg)); background: var(--bg, var(--accent-bg)); color: var(--c, var(--accent)); font-weight: 600; }
  .nt-catpill { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11px; font-weight: 600; background: var(--bg); color: var(--c); border: 1px solid var(--bd); }
  .nt-status { display: inline-block; padding: 1px 7px; border-radius: 999px; font-size: 10.5px; font-weight: 700; text-transform: uppercase; letter-spacing: .3px; vertical-align: middle; }
  .nt-status.draft { background: var(--bg-elev2); color: var(--text-muted); border: 1px solid var(--border-strong); }
  .nt-status.published { background: var(--ok-bg); color: var(--ok-fg); border: 1px solid var(--ok-border); }
  .nt-tl { position: relative; padding-left: 40px; }
  .nt-tl::before { content: ''; position: absolute; left: 15px; top: 8px; bottom: 8px; width: 2px; background: var(--border); }
  .nt-item { position: relative; margin-bottom: 22px; }
  .nt-node { position: absolute; left: -40px; top: -2px; width: 32px; height: 32px; border-radius: 50%; background: var(--bg-elev2); border: 2px solid var(--border-strong); display: flex; align-items: center; justify-content: center; font-size: 15px; }
  .nt-date { font-size: 12px; color: var(--text-muted); font-weight: 600; margin-bottom: 6px; display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  .nt-card { border: 1px solid var(--border); border-left: 3px solid var(--c, var(--border-strong)); border-radius: var(--radius-2); background: var(--bg-elev); color: var(--text); padding: 14px 16px; }
  .nt-card.nt-draft { border-style: dashed; background: var(--bg-elev2); }
  .nt-card .nt-h { display: flex; align-items: flex-start; gap: 10px; }
  .nt-title { font-weight: 600; font-size: 16px; margin: 0 0 2px; flex: 1; }
  .nt-actions { display: flex; gap: 6px; }
  .nt-meta { font-size: 11.5px; color: var(--text-muted); margin-top: 10px; }
  .nt-body { font-size: 14px; line-height: 1.65; margin-top: 8px; }
  .nt-body h1 { font-size: 19px; margin: 14px 0 6px; } .nt-body h2 { font-size: 16px; margin: 12px 0 6px; } .nt-body h3 { font-size: 14px; margin: 10px 0 6px; }
  .nt-body p { margin: 8px 0; } .nt-body ul, .nt-body ol { margin: 8px 0; padding-left: 22px; } .nt-body li { margin: 3px 0; }
  .nt-body code { background: var(--bg-elev2); padding: 1px 5px; border-radius: var(--radius-1); font-size: 12.5px; }
  .nt-body pre { background: var(--bg-elev2); padding: 12px; border-radius: var(--radius-2); overflow-x: auto; } .nt-body pre code { background: none; padding: 0; }
  .nt-body blockquote { margin: 8px 0; padding: 4px 14px; border-left: 3px solid var(--border-strong); color: var(--text-muted); }
  .nt-empty { text-align: center; color: var(--text-muted); padding: 40px 20px; border: 1px dashed var(--border); border-radius: var(--radius-2); }
  .nt-editor { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
  .nt-pane { border: 1px solid var(--border-strong); border-radius: var(--radius-2); overflow: hidden; display: flex; flex-direction: column; background: var(--bg-elev); }
  .nt-pane-h { background: var(--bg-elev2); border-bottom: 1px solid var(--border); padding: 6px 10px; font-size: 11px; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: .4px; display: flex; justify-content: space-between; }
  .nt-pane textarea { border: none; border-radius: 0; min-height: 320px; resize: vertical; font-family: ui-monospace, SFMono-Regular, monospace; font-size: 13px; line-height: 1.6; width: 100%; box-sizing: border-box; padding: 10px 12px; }
  .nt-pane textarea:focus { outline: none; }
  .nt-prev { padding: 12px 16px; overflow: auto; min-height: 320px; }
  .nt-count.over { color: var(--bad-fg); font-weight: 700; }
  .nt-catselect { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 6px; }
  .nt-catopt { display: inline-flex; align-items: center; gap: 6px; padding: 6px 12px; border-radius: 999px; border: 1px solid var(--border-strong); background: var(--bg-elev); font-size: 13px; cursor: pointer; color: var(--text-muted); position: relative; }
  .nt-catopt.sel { border-color: var(--c); background: var(--bg); color: var(--c); font-weight: 600; }
  .nt-ticker { display: flex; align-items: center; gap: 12px; background: var(--bg-elev); border: 1px solid var(--border); border-radius: var(--radius-2); padding: 8px 14px; margin-bottom: 16px; overflow: hidden; }
  .nt-ticker-label { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: .4px; color: var(--text-muted); white-space: nowrap; }
  .nt-ticker-track { position: relative; flex: 1; min-width: 0; height: 22px; }
  .nt-ticker-item { position: absolute; inset: 0; display: flex; align-items: center; gap: 8px; font-size: 13px; opacity: 0; transition: opacity .5s ease; min-width: 0; }
  .nt-ticker-item.on { opacity: 1; }
  .nt-ticker-item a { color: var(--text); text-decoration: none; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .nt-ticker-item a:hover { text-decoration: underline; }
  .nt-more { font-size: 12px; white-space: nowrap; }
  @media (prefers-reduced-motion: reduce) { .nt-ticker-item { transition: none; } }

  /* ---- Shared add-to-Teams screenshot guide ---- */
  .tg-add-guide { margin-top: 32px; padding: 24px 4px 8px; border-top: 1px solid var(--border); scroll-margin-top: 24px; }
  .tg-add-guide:focus { outline: none; }
  .tg-add-guide:focus-visible { outline: 2px solid var(--focus); outline-offset: 6px; }
  .tg-add-head { margin-bottom: 18px; }
  .tg-add-head h2 { margin: 0; font-size: 21px; letter-spacing: -.02em; }
  .tg-add-head .tg-kicker { margin: 0 0 7px; color: var(--text-muted); font-size: 11px; font-weight: 700; letter-spacing: .09em; text-transform: uppercase; }
  .tg-add-shots { display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 14px; }
  .tg-add-shots figure { min-width: 0; margin: 0; }
  .tg-add-shot-trigger { position: relative; display: block; width: 100%; padding: 0; overflow: hidden; border: 1px solid var(--border-strong); border-radius: var(--radius-2); background: var(--bg-elev2); color: var(--text); cursor: zoom-in; text-align: left; }
  .tg-add-shot-trigger:hover { background: var(--bg-hover); }
  .tg-add-shot-trigger:focus-visible { outline: 2px solid var(--focus); outline-offset: 3px; }
  .tg-add-shots img { display: block; width: 100%; aspect-ratio: 16 / 10; object-fit: cover; object-position: top left; }
  .tg-add-shot-trigger img { transition: transform .16s ease; }
  .tg-add-shot-trigger:hover img, .tg-add-shot-trigger:focus-visible img { transform: scale(1.015); }
  .tg-add-expand { position: absolute; top: 8px; right: 8px; display: grid; width: 26px; height: 26px; place-items: center; border: 1px solid var(--border-strong); border-radius: var(--radius-1); background: var(--bg-elev); color: var(--text-muted); font-size: 14px; }
  .tg-add-hint { position: absolute; right: 8px; bottom: 8px; padding: 4px 7px; border-radius: var(--radius-1); background: rgba(31,35,40,.85); color: #fff; font-size: 10px; font-weight: 600; opacity: 0; transition: opacity .16s ease; }
  .tg-add-shot-trigger:hover .tg-add-hint, .tg-add-shot-trigger:focus-visible .tg-add-hint { opacity: 1; }
  .tg-add-shots figcaption { padding-top: 9px; font-size: 12px; line-height: 1.45; }
  .tg-add-shots figcaption b, .tg-add-shots figcaption span { display: block; }
  .tg-add-shots figcaption span { margin-top: 3px; color: var(--text-muted); }
  .tg-add-note { margin: 18px 0 0; padding-left: 12px; border-left: 2px solid var(--border-strong); color: var(--text-muted); font-size: 12px; line-height: 1.5; }
  .tg-lightbox { width: min(1120px, calc(100vw - 32px)); max-width: none; padding: 0; overflow: hidden; border: 1px solid var(--border-strong); border-radius: var(--radius-3); background: var(--bg-elev); color: var(--text); }
  .tg-lightbox::backdrop { background: rgba(0,0,0,.7); }
  .tg-lightbox-head { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding: 12px 16px; border-bottom: 1px solid var(--border); }
  .tg-lightbox-head strong { font-size: 14px; }
  .tg-lightbox-close { display: grid; width: 32px; height: 32px; padding: 0; place-items: center; border: 1px solid var(--border-strong); border-radius: var(--radius-1); background: var(--bg-elev2); color: var(--text); font-size: 20px; line-height: 1; }
  .tg-lightbox-close:hover { background: var(--bg-hover); }
  .tg-lightbox-image { display: block; width: 100%; max-height: calc(100vh - 110px); object-fit: contain; background: var(--bg-elev2); }
  @media (max-width: 700px) {
    .tg-add-shots { grid-template-columns: 1fr; gap: 22px; }
    .tg-add-shots img { aspect-ratio: auto; }
  }
  @media (prefers-reduced-motion: reduce) {
    .tg-add-shot-trigger img, .tg-add-hint { transition: none; }
  }

  header .instance-meta { color: var(--text-muted); font-size: 12px; line-height: 1.5; font-weight: 400; }
  #admin-instance-dialog, #admin-instance-dialog * { box-sizing: border-box; }
  #admin-instance-dialog { inset: 146px 0 auto; margin: 0 auto; width: min(640px, calc(100% - 32px)); max-height: calc(100dvh - 165px); overflow: auto; border: 1px solid var(--border-strong); border-radius: var(--radius-3); padding: 0; background: var(--bg-elev); color: var(--text); box-shadow: var(--shadow-2); }
  #admin-instance-dialog::backdrop { background: rgba(0,0,0,.45); }
  #admin-instance-dialog .ai-content { padding: 28px 30px 24px; }
  #admin-instance-title { font-size: 22px; line-height: 1.3; letter-spacing: -.4px; margin: 0 0 12px; font-weight: 600; }
  #admin-instance-title:focus { outline: none; }
  #admin-instance-status { font-size: 14px; line-height: 1.65; color: var(--text-muted); margin: 0 0 20px; }
  #admin-instance-dialog .ai-guidance { border-left: 2px solid var(--brand-bg); padding: 1px 0 1px 12px; line-height: 1.6; font-size: 13px; color: var(--text-secondary); margin: 0 0 22px; }
  #admin-instance-dialog .ai-guidance b { color: var(--text); font-weight: 600; }
  #admin-instance-options { border: 1px solid var(--border); border-radius: var(--radius-2); overflow: hidden; }
  #admin-instance-options:empty { display: none; }
  #admin-instance-dialog .ai-choice { position: relative; display: flex; align-items: center; justify-content: space-between; gap: 12px; padding: 18px 18px 18px 21px; color: var(--text); background: var(--bg-elev); text-decoration: none; }
  #admin-instance-dialog .ai-choice + .ai-choice { border-top: 1px solid var(--border); }
  #admin-instance-dialog .ai-default::before { content: ""; position: absolute; left: 0; top: 16px; bottom: 16px; width: 3px; border-radius: 0 2px 2px 0; background: var(--brand-bg); }
  #admin-instance-dialog .ai-choice:hover { background: var(--bg-hover); }
  #admin-instance-dialog .ai-name { display: block; font-size: 15px; font-weight: 600; margin-bottom: 5px; }
  #admin-instance-dialog .ai-url { display: block; font-size: 12px; font-weight: 400; color: var(--text-muted); overflow-wrap: anywhere; }
  #admin-instance-dialog .ai-tags { display: flex; gap: 6px; white-space: nowrap; font-size: 11px; }
  #admin-instance-dialog .ai-tag { border: 1px solid var(--border); background: var(--bg-elev2); color: var(--text-muted); border-radius: var(--radius-1); padding: 3px 6px; }
  #admin-instance-dialog .ai-tag-default { color: var(--info-fg); background: var(--info-bg); border-color: var(--info-border); }
  #admin-instance-dialog footer { border-top: 1px solid var(--border); padding: 17px 30px; display: flex; align-items: center; justify-content: space-between; gap: 16px; background: var(--bg-elev2); }
  #admin-instance-dialog footer a { font-size: 13px; }
  #admin-instance-close { border: 1px solid var(--border-strong); border-radius: var(--radius-1); background: var(--bg-elev); color: var(--text); padding: 7px 18px; font-size: 13px; }
  #admin-instance-close:hover { background: var(--bg-hover); }
  #admin-instance-dialog a:focus-visible, #admin-instance-close:focus-visible { outline: 2px solid var(--focus); outline-offset: 3px; }
  #admin-instance-dialog .ai-choice:focus-visible { outline-offset: -3px; }
  @media (max-width: 650px) {
    #admin-instance-dialog .ai-content { padding: 24px; }
    #admin-instance-dialog .ai-choice { align-items: flex-start; flex-direction: column; }
    #admin-instance-dialog .ai-tags { margin-top: 4px; }
    #admin-instance-dialog footer { padding: 16px 24px; }
  }
  @media (max-height: 650px) {
    #admin-instance-dialog { inset: 20px 0 auto; max-height: calc(100dvh - 40px); }
  }

  /* ---- Confirmation dialogs (create-bot consent + zip risk warning) ---- */
  .cf-dialog { border: 1px solid var(--border-strong); border-radius: var(--radius-3); padding: 0; max-width: 480px; width: calc(100% - 32px); background: var(--bg-elev); color: var(--text); box-shadow: var(--shadow-2); }
  .cf-dialog::backdrop { background: rgba(0,0,0,.45); }
  .cf-dialog .cf-head { padding: 18px 20px 0; }
  .cf-dialog h2 { font-size: 16px; margin: 0; }
  .cf-copy { font-size: 14px; line-height: 1.55; color: var(--text); }
  .cf-dialog .cf-body { padding: 6px 20px 4px; }
  .cf-list { margin: 8px 0; padding-left: 20px; } .cf-list li { margin: 5px 0; }
  .cf-dialog .cf-actions { display: flex; justify-content: flex-end; gap: 8px; padding: 16px 20px 18px; }
  .cf-inline { margin-top: 16px; padding: 12px 14px; border: 1px solid var(--border); border-radius: var(--radius-2); background: var(--bg-elev2); }
  .cf-inline label { display: flex; gap: 8px; align-items: flex-start; margin: 8px 0 0; font-weight: 400; font-size: 13px; }
  .cf-inline input[type=checkbox] { width: auto; margin-top: 3px; }
`;

function iconDownloadSvg(): string {
  return '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4.5v10.5"/><path d="M7.8 10.8L12 15l4.2-4.2"/><path d="M4.5 16.5v1.8A1.7 1.7 0 0 0 6.2 20h11.6a1.7 1.7 0 0 0 1.7-1.7v-1.8"/></svg>';
}

interface OwnerWorkspace {
  bots: { bot: BotRecord; connection: FleetConnectionInfo | undefined }[];
  canCreate: boolean;
  showNetwork: boolean;
}

function ownerState(info: FleetConnectionInfo | undefined) {
  return info?.connected ? 'online' : info?.lastSeenAt ? 'offline' : 'new';
}

function ownerIcon(bot: BotRecord) {
  return `<span class="bot-avatar">${botIconHtml(bot)}</span>`;
}

function agentLabel(connection: FleetConnectionInfo | undefined, withAge = false) {
  const state = ownerState(connection);
  const age = withAge && connection?.connected && connection.connectedSince ? ' · ' + humanizeAge(Date.now() - connection.connectedSince) : '';
  return `<span class="agent-state ${state}">${state === 'new' ? 'Not connected' : state === 'online' ? 'Online' : 'Offline'}${age}</span>`;
}

const emptySearch = '<div class="bot-empty" hidden>No matching bots. <button type="button" class="btn-neutral">Clear filters</button></div>';

function ownerRail({ bots, canCreate }: OwnerWorkspace): string {
  return `<aside class="bot-rail" aria-label="Your bots"><details open>
    <summary>Your bots / <span></span></summary>
    <div class="rail-head"><a href="/portal">${glyph('back')}Your bots</a>
      ${canCreate ? `<a data-bot-link href="/portal/register" aria-label="Register bot" title="Register bot">${glyph('plus')}</a>` : ''}</div>
    ${botSearch()}<div class="rail-list">${bots.map(({ bot, connection }) => {
      const age = connection?.connected && connection.connectedSince ? humanizeAge(Date.now() - connection.connectedSince) : '';
      return `<a class="rail-item" data-bot-link href="/portal/bots/${esc(bot.botAppId)}" data-roster-item="${ownerState(connection)}"
        data-search="${esc(bot.displayName)}" title="${esc(bot.displayName)}">${ownerIcon(bot)}
        <span class="rail-copy"><b>${esc(bot.displayName)}</b><span>${agentLabel(connection)}
        ${bot.status !== 'active' || bot.adminEnabled === false ? availabilityHtml(bot) : ''}</span></span>
        <span class="age">${age}</span>${glyph('right')}</a>`;
    }).join('')}</div>${emptySearch}
  </details></aside>`;
}

type PortalSection = 'bots' | 'network' | 'handbook';
function workspaceHeader(session: PortalSession, role: UserRole, section: PortalSection | undefined, network: boolean, adminLink: string, chip: string, community: string | undefined, isAdmin: boolean) {
  const current = (key: PortalSection) => section === key ? ' aria-current="page"' : '';
  const initials = session.name.trim().split(/\s+/).slice(0, 2).map(part => Array.from(part)[0]).join('').toUpperCase();
  const accountMeta = isAdmin ? `${role} · instance ${getInstanceId()}` : session.upn;
  return `<header class="owner-head"><a class="skip-link" href="#main-content">Skip to main content</a><a class="owner-brand" href="/portal"><img src="/favicon.svg" width="34" height="34" alt="">TwinX Portal${isTestEnvironment() ? '<small>Test</small>' : ''}</a>
    <nav aria-label="Portal home"><a href="/portal?tab=bots"${current('bots')}>${glyph('bots')}Bots</a>
    ${network ? `<a href="/portal?tab=network"${current('network')}>${glyph('network')}Network</a>` : ''}</nav>
    <div class="owner-links"><a href="/portal/guides"${current('handbook')}>Handbook</a>${community ? `<a href="${esc(community)}" target="_blank" rel="noopener">Community</a>` : ''}</div>
    ${themePicker}<button type="button" class="profile" popovertarget="portal-menu" aria-label="Account and portal links"><b>${esc(initials || '?')}</b>${glyph('down')}</button>
    <div id="portal-menu" popover><b>${esc(session.name)}</b><small>${esc(accountMeta)}</small>${chip}
    <a href="/">Home</a><a href="/portal/guides">Handbook</a>${community ? `<a href="${esc(community)}" target="_blank" rel="noopener">Join community</a>` : ''}${adminLink}<a href="/portal/auth/logout">Sign out</a></div>
  </header>`;
}

type BotPage = { showNetwork: boolean; workspace?: OwnerWorkspace; route?: string };

export function shell(title: string, session: PortalSession, body: string, opts?: { isAdmin?: boolean; role?: UserRole; botPage?: BotPage; section?: PortalSection; showNetwork?: boolean }): string {
  const adminLink = opts?.isAdmin
    ? `<a href="/portal/admin/users" id="admin-instance-open" aria-haspopup="dialog">admin</a><a href="/portal/preview/viewer">viewer preview</a>`
    : '';
  const role: UserRole = opts?.role ?? (opts?.isAdmin ? 'admin' : 'viewer');
  const portalShortlink = resolvePortalShortlink();
  const shortlinkChip = portalShortlink
    ? `\n    <button type="button" class="portal-link" data-copy="${esc(portalShortlink)}" title="Click to copy the Twin portal link">\n      <span class="portal-link-url">${esc(portalShortlink.replace(/^https?:\/\//, '').replace(/\/$/, ''))}</span>\n    </button>`
    : '';
  const communityUrl = resolveCommunityUrl();
  const page = opts?.botPage;
  const section = page ? 'bots' : opts?.section;
  const workspace = page?.workspace;
  // Fall back to full navigation if the signed-in context or available destinations changed.
  const scope = workspace && createHash('sha256').update(JSON.stringify([
    session.oid, session.csrfToken, role, opts?.isAdmin, page?.showNetwork, workspace.canCreate,
    workspace.bots.map(({ bot }) => bot.botAppId),
  ])).digest('hex');
  const pageHeading = /<h1\b/i.test(body) ? '' : `<h1 class="sr-only">${esc(title)}</h1>\n`;
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
${csrfBootstrap(session.csrfToken)}
<link rel="icon" type="image/svg+xml" href="/favicon.svg">
<title>${isTestEnvironment() ? '[Test] ' : ''}${esc(title)} · TwinX Portal</title>
<style>${CSS}</style>
<style>${page?.route ? ICON_WIDGET_CSS : ''}\n${botStyles}\n${page ? '' : portalStyles}</style>
</head>
<body class="owner-ui">
${workspaceHeader(session, role, section, page?.showNetwork ?? opts?.showNetwork ?? section === 'network', adminLink, shortlinkChip, communityUrl, !!opts?.isAdmin)}
${page ? `<main id="main-content" class="wrap bot-workspace${workspace ? ' split' : ''}" tabindex="-1" data-scope="${scope ?? ''}">
  ${pageHeading}${workspace ? ownerRail(workspace) : ''}<div class="bot-page" data-route="${esc(page.route)}"><div>${body}</div></div>
  </main>` : `<main id="main-content" class="wrap portal-content" tabindex="-1">${pageHeading}${body}</main>`}
${localTimestampScript(!!page?.route)}
${opts?.isAdmin ? `<dialog id="admin-instance-dialog" aria-labelledby="admin-instance-title">
  <div class="ai-content">
    <h2 id="admin-instance-title" tabindex="-1">Select an instance</h2>
    <p id="admin-instance-status" role="status"></p>
    <p class="ai-guidance"><b>Adding a new user?</b> Open the default instance and add them to Creators.</p>
    <div id="admin-instance-options"></div>
  </div>
  <footer>
    <a href="/portal/admin/users">Open Admin on this instance</a>
    <button type="button" id="admin-instance-close">Close</button>
  </footer>
</dialog>
<script>
(function(){
  var opener = document.getElementById('admin-instance-open');
  var dialog = document.getElementById('admin-instance-dialog');
  var close = document.getElementById('admin-instance-close');
  var status = document.getElementById('admin-instance-status');
  var options = document.getElementById('admin-instance-options');
  opener.addEventListener('click', async function(event){
    event.preventDefault();
    if (!dialog.open) dialog.showModal();
    document.getElementById('admin-instance-title').focus();
    options.replaceChildren();
    status.textContent = 'Loading configured instances...';
    try {
      var response = await fetch('/portal/admin/routing/instances', { headers: { Accept: 'application/json' }, cache: 'no-store' });
      if (!response.ok) throw new Error('Instance directory unavailable (HTTP ' + response.status + ').');
      var data = await response.json();
      if (!Array.isArray(data.instances)) throw new Error('Invalid instance directory response.');
      data.instances.forEach(function(instance){
        var url = new URL(instance.baseUrl);
        if (url.protocol !== 'https:' || url.username || url.password) throw new Error('Invalid instance URL.');
        var link = document.createElement('a');
        link.href = new URL('/portal/admin/users', url).href;
        link.className = 'ai-choice' + (instance.instanceId === data.defaultInstanceId ? ' ai-default' : '');
        var label = document.createElement('span');
        var name = document.createElement('span');
        name.className = 'ai-name';
        name.textContent = 'Instance ' + instance.instanceId;
        var address = document.createElement('span');
        address.className = 'ai-url';
        address.textContent = '- ' + url.origin;
        label.appendChild(name);
        label.appendChild(address);
        link.appendChild(label);
        var tags = document.createElement('span');
        tags.className = 'ai-tags';
        if (instance.instanceId === data.currentInstanceId) {
          var currentTag = document.createElement('span');
          currentTag.className = 'ai-tag';
          currentTag.textContent = '[current]';
          tags.appendChild(currentTag);
        }
        if (instance.instanceId === data.defaultInstanceId) {
          var defaultTag = document.createElement('span');
          defaultTag.className = 'ai-tag ai-tag-default';
          defaultTag.textContent = '[default]';
          tags.appendChild(defaultTag);
        }
        link.appendChild(tags);
        options.appendChild(link);
      });
      status.textContent = 'We currently have ' + data.instances.length + ' instance' + (data.instances.length === 1 ? '' : 's') + '. Each instance has its own users and bots. The Routing tab controls where users are redirected.';
      if (!data.instances.length) status.textContent += ' The shared instance directory has not been initialized. Current-instance Admin remains available.';
    } catch(error) {
      options.replaceChildren();
      status.textContent = error.message || 'Instance directory unavailable.';
    }
  });
  close.addEventListener('click', function(){ dialog.close(); });
  dialog.addEventListener('click', function(event){
    if (event.target !== dialog) return;
    var rect = dialog.getBoundingClientRect();
    if (event.clientX < rect.left || event.clientX > rect.right || event.clientY < rect.top || event.clientY > rect.bottom) dialog.close();
  });
  dialog.addEventListener('close', function(){ opener.focus(); });
})();
</script>` : ''}
<script>
(function(){
  function copyFallback(text){
    var ta = document.createElement('textarea');
    ta.value = text; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.focus(); ta.select();
    try { document.execCommand('copy'); } catch (_e) {}
    document.body.removeChild(ta);
  }
  document.addEventListener('click', function(e){
    var el = e.target && e.target.closest ? e.target.closest('[data-copy]') : null;
    if (!el) return;
    e.preventDefault();
    if (el.getAttribute('data-copied') === '1') return;
    var label = el.querySelector('.portal-link-url') || el;
    var original = label.textContent;
    var val = el.getAttribute('data-copy') || original;
    var done = function(){
      el.setAttribute('data-copied', '1');
      el.classList.add('copied');
      label.textContent = '\u2713 copied';
      setTimeout(function(){
        el.classList.remove('copied');
        label.textContent = original;
        el.removeAttribute('data-copied');
      }, 1500);
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(val).then(done, function(){ copyFallback(val); done(); });
    } else { copyFallback(val); done(); }
  });

  // Delegated handlers replacing inline onsubmit / onchange / onerror attributes (Strict CSP).
  document.addEventListener('submit', function(e){
    var form = e.target && e.target.closest ? e.target.closest('form[data-confirm]') : null;
    if (!form) return;
    var msg = form.getAttribute('data-confirm');
    if (msg && !window.confirm(msg)) e.preventDefault();
  });
  document.addEventListener('change', function(e){
    var el = e.target && e.target.closest ? e.target.closest('[data-auto-submit]') : null;
    if (el && el.form) el.form.submit();
  });
  function applyFallback(img){
    var fb = img && img.getAttribute ? img.getAttribute('data-fallback-src') : null;
    if (!fb) return;
    img.removeAttribute('data-fallback-src');
    img.src = fb;
  }
  document.addEventListener('error', function(e){
    if (e.target && e.target.tagName === 'IMG') applyFallback(e.target);
  }, true);
  [].slice.call(document.querySelectorAll('img[data-fallback-src]')).forEach(function(img){
    if (img.complete && img.naturalWidth === 0) applyFallback(img);
  });

  // Remote-update button (bot list): run it async in-place instead of a
  // full-page POST. On submit → confirm, swap the cell for a spinner, deliver
  // the command via fetch, then poll /portal/bots/:id/version until the agent
  // reconnects on a NEW version (success → "up to date") or a ~10-minute timeout
  // (→ restore the button so a retry is possible). Progressive enhancement:
  // if this script never runs, the plain form POST still works (302 + flash).
  var UPD_TIMEOUT_MS = 600000;   // 10 min — matches the agent's own update-return timeout (app.js)
  var UPD_POLL_MS = 4000;
  var UPD_FIRST_DELAY_MS = 5000;
  function updSpinner(msg){
    var s = document.createElement('span');
    s.className = 'upd upd-updating';
    var d = document.createElement('span'); d.className = 'upd-spin';
    s.appendChild(d);
    s.appendChild(document.createTextNode(msg));
    return s;
  }
  document.addEventListener('submit', function(e){
    var form = e.target && e.target.closest ? e.target.closest('form[data-update-form]') : null;
    if (!form) return;
    e.preventDefault();
    if (form.getAttribute('data-loading') === '1') return;   // debounce double-fire
    var current = form.getAttribute('data-current') || '';
    var pollUrl = form.getAttribute('data-poll') || '';
    var action = form.getAttribute('action') || '';
    if (!window.confirm('Update this Twin now? The machine will run \`twin update\` then restart, going briefly offline.')) return;
    var cell = form.parentNode;
    var originalNodes = [].slice.call(cell.childNodes); // capture the clean form BEFORE marking it loading, so a
    form.setAttribute('data-loading', '1'); // timeout restore yields a re-clickable button (not stuck loading)
    var started = Date.now();
    var pollTimer = null;
    function stopPoll(){ if (pollTimer) { clearTimeout(pollTimer); pollTimer = null; } }
    function showSpinner(msg){ cell.replaceChildren(updSpinner(msg)); }
    function fail(note){
      stopPoll();
      form.removeAttribute('data-loading');
      cell.replaceChildren.apply(cell, originalNodes);
      if (note) {
        var n = document.createElement('span');
        n.className = 'upd-note';
        n.textContent = note;
        cell.insertBefore(n, cell.firstChild);
      }
    }
    function succeed(version){
      stopPoll();
      var s = document.createElement('span');
      s.className = 'upd upd-ok';
      s.textContent = '\u2713 up to date';
      if (version) { s.title = 'Now running v' + version; }
      cell.replaceChildren(s);
      var row = cell.closest ? cell.closest('tr') : null;
      var ver = row ? row.querySelector('.ver') : null;
      if (ver && version) { ver.textContent = 'v' + version; ver.title = s.title; }
    }
    function poll(){
      if (Date.now() - started > UPD_TIMEOUT_MS) { fail('\u26a0 took too long \u2014 '); return; }
      fetch(pollUrl, { headers: { Accept: 'application/json' }, cache: 'no-store' })
        .then(function(r){ return r.ok ? r.json() : null; })
        .then(function(j){
          var v = j && j.version;
          if (v && v !== current) { succeed(v); return; }
          pollTimer = setTimeout(poll, UPD_POLL_MS);
        })
        .catch(function(){ pollTimer = setTimeout(poll, UPD_POLL_MS); });
    }
    showSpinner('updating\u2026');
    fetch(action, { method: 'POST', headers: { Accept: 'application/json' }, cache: 'no-store' })
      .then(function(r){ return r.json().then(function(j){ return { ok: r.ok, j: j }; }, function(){ return { ok: r.ok, j: null }; }); })
      .then(function(res){
        if (!res.ok) {
          var msg = (res.j && (res.j.error || res.j.message)) || 'update failed';
          fail('\u26a0 ' + msg + ' \u2014 ');
          return;
        }
        pollTimer = setTimeout(poll, UPD_FIRST_DELAY_MS);
      })
      .catch(function(){ fail('\u26a0 network error \u2014 '); });
  });
})();
</script>
<dialog id="cf-dialog" class="cf-dialog" aria-labelledby="cf-title">
  <form method="dialog">
    <div class="cf-head"><h2 id="cf-title"></h2></div>
    <div class="cf-body cf-copy" id="cf-body"></div>
    <div class="cf-actions">
      <button value="cancel" class="btn btn-neutral" id="cf-cancel">Cancel</button>
      <button value="confirm" class="btn" id="cf-ok">Confirm</button>
    </div>
  </form>
</dialog>
<script>
(function(){
  // Generic confirm dialog. Triggers opt in via data-cf="<template-id>":
  //   - <a data-cf data-cf-go="…">  -> confirm navigates to data-cf-go (else href)
  //   - <form data-cf>              -> confirm ticks input[name=consent] + submits
  // Copy comes from a page-local <template>. If <dialog> is unsupported OR a
  // template is missing, we do NOT intercept — the default action proceeds and
  // the server-side gate (zip interstitial / consent check) still blocks it, so
  // no path silently executes.
  var dlg = document.getElementById('cf-dialog');
  if (!dlg || typeof dlg.showModal !== 'function') return;
  var titleEl = dlg.querySelector('#cf-title'), bodyEl = dlg.querySelector('#cf-body'), okEl = dlg.querySelector('#cf-ok');
  var pending = null;
  function open(tplId, onConfirm){
    var tpl = tplId ? document.getElementById(tplId) : null;
    if (!tpl) return false;
    titleEl.textContent = tpl.getAttribute('data-cf-title') || 'Please confirm';
    okEl.textContent = tpl.getAttribute('data-cf-ok') || 'Confirm';
    bodyEl.replaceChildren(tpl.content.cloneNode(true));
    pending = onConfirm;
    dlg.returnValue = '';
    dlg.showModal();
    okEl.focus();
    return true;
  }
  dlg.addEventListener('close', function(){
    var fn = pending; pending = null;
    if (dlg.returnValue === 'confirm' && typeof fn === 'function') fn();
  });
  document.addEventListener('click', function(e){
    var a = e.target && e.target.closest ? e.target.closest('a[data-cf]') : null;
    if (!a) return;
    var go = a.getAttribute('data-cf-go') || a.getAttribute('href');
    if (open(a.getAttribute('data-cf'), function(){ window.location.assign(go); })) e.preventDefault();
  });
  function bindConfirmations() {
  [].slice.call(document.querySelectorAll('form[data-cf]')).forEach(function(form){
    var inline = form.querySelector('[data-cf-inline]');
    if (inline){ inline.style.display = 'none'; var c0 = inline.querySelector('input[name=consent]'); if (c0) c0.removeAttribute('required'); }
    form.addEventListener('submit', function(e){
      if (e.defaultPrevented) return;
      if (form.getAttribute('data-cf-pending') === '1') { e.preventDefault(); return; }
      if (form.getAttribute('data-cf-confirmed') === '1') return;
      var shown = open(form.getAttribute('data-cf'), function(){
        var c = form.querySelector('input[name=consent]'); if (c) c.checked = true;
        form.setAttribute('data-cf-confirmed', '1');
        form.removeAttribute('data-cf-pending');
        form.requestSubmit();
      });
      if (shown) {
        form.setAttribute('data-cf-pending', '1');
        dlg.addEventListener('close', function(){ form.removeAttribute('data-cf-pending'); }, { once: true });
        e.preventDefault();
      }
    });
  });
  }
  ${page?.route ? `document.addEventListener('portal:panel',bindConfirmations);` : 'bindConfirmations();'}
})();
</script>
<dialog id="tg-lightbox" class="tg-lightbox" aria-labelledby="tg-lightbox-title">
  <div class="tg-lightbox-head">
    <strong id="tg-lightbox-title"></strong>
    <button type="button" class="tg-lightbox-close" aria-label="Close enlarged image">×</button>
  </div>
  <img class="tg-lightbox-image" alt="">
</dialog>
<script>
(function(){
  var dlg = document.getElementById('tg-lightbox');
  if (!dlg || typeof dlg.showModal !== 'function') return;
  var image = dlg.querySelector('.tg-lightbox-image');
  var title = dlg.querySelector('#tg-lightbox-title');
  var close = dlg.querySelector('.tg-lightbox-close');
  var opener = null;
  document.addEventListener('click', function(e){
    var trigger = e.target && e.target.closest ? e.target.closest('[data-tg-lightbox]') : null;
    if (!trigger) return;
    opener = trigger;
    image.src = trigger.getAttribute('data-src') || '';
    image.alt = trigger.getAttribute('data-alt') || '';
    title.textContent = trigger.getAttribute('data-caption') || 'Screenshot';
    dlg.showModal();
    close.focus();
  });
  close.addEventListener('click', function(){ dlg.close(); });
  dlg.addEventListener('click', function(e){ if (e.target === dlg) dlg.close(); });
  dlg.addEventListener('close', function(){
    image.removeAttribute('src');
    if (opener) opener.focus();
    opener = null;
  });
})();
</script>
<script>
(() => {
  ${portalHeaderScript}
  ${page?.route ? `function initBotPanel() {
    if (document.querySelector('.icon-section')) {
      ${renderIconWidgetScript()}
      if (document.getElementById('autoForm')) {
        ${registrationScript()}
        previewRegistration();
      } else {
        ${editScript()}
      }
    } else {
      ${PRESENCE_PANEL_SCRIPT}
    }
    document.dispatchEvent(new Event('portal:panel'));
  }
  initBotPanel();` : ''}
  ${page ? workspaceScript : ''}
})();
</script>
</body>
</html>`;
}

type AdminTab = 'users' | 'bots' | 'settings' | 'creators' | 'admins' | 'routing' | 'identity';

export function renderAdminTabs(active: AdminTab): string {
  const tab = (id: AdminTab, label: string, href: string): string =>
    `<a href="${href}"${id === active ? ' class="active"' : ''}>${label}</a>`;
  return `<nav class="tabs">${tab('users', 'Users', '/portal/admin/users')}${tab('bots', 'Bots', '/portal/admin/bots')}${tab('routing', 'Routing', '/portal/admin/routing')}${tab('identity', 'Identities', '/portal/admin/identity')}${tab('settings', 'Settings', '/portal/admin/settings')}${tab('creators', 'Creators', '/portal/admin/creators')}${tab('admins', 'Admins', '/portal/admin/admins')}</nav>`;
}

export interface AdminColumnFacet {
  key: string;
  label: string;
  options: readonly { value: string; label: string }[];
  selected: readonly string[];
}

export interface AdminListView {
  q: string;
  sort: string;
  order: 'asc' | 'desc';
  page: number;
  pageSize: number;
  total: number;
  sortOptions: readonly { value: string; label: string }[];
  facets?: readonly AdminColumnFacet[];
  signedInOnly?: boolean;
}

function adminListParams(list: AdminListView, omitFacet?: string): URLSearchParams {
  const params = new URLSearchParams();
  if (list.q) params.set('q', list.q);
  params.set('sort', list.sort);
  params.set('order', list.order);
  params.set('pageSize', String(list.pageSize));
  if (list.signedInOnly !== undefined) params.set('signedIn', list.signedInOnly ? '1' : '0');
  for (const facet of list.facets ?? []) {
    if (facet.key !== omitFacet) for (const value of facet.selected) params.append(facet.key, value);
  }
  return params;
}

function adminListUrl(path: string, list: AdminListView, page: number): string {
  const params = adminListParams(list);
  params.set('page', String(page));
  return esc(`${path}?${params.toString()}`);
}

function columnFilter(path: string, list: AdminListView, key: string): string {
  const facet = list.facets?.find(item => item.key === key);
  if (!facet) return '';
  const id = `column-filter-${key}`;
  const params = adminListParams(list, key);
  const hidden = [...params].map(([name, value]) => `<input type="hidden" name="${esc(name)}" value="${esc(value)}">`).join('');
  return `<button type="button" class="column-filter-button" data-column-filter data-selected="${facet.selected.length > 0}"
    aria-haspopup="dialog" aria-expanded="false" aria-controls="${id}" aria-label="Filter ${esc(facet.label)}${facet.selected.length ? ` (${facet.selected.length} selected)` : ''}">${['connection', 'version'].includes(key) ? esc(facet.label) : 'Filter'}${facet.selected.length ? ` (${facet.selected.length})` : ''}</button>
    <dialog id="${id}" class="column-filter" aria-labelledby="${id}-title">
      <form method="get" action="${path}">
        <h3 id="${id}-title">${esc(facet.label)}</h3>
        <p class="help">No selection means all values.</p>
        ${hidden}
        ${key === 'version' ? `<input type="search" aria-label="Search versions" placeholder="Search versions">` : ''}
        <div class="column-filter-options">
          ${facet.options.map(option => `<label data-filter-option><input type="checkbox" name="${esc(key)}" value="${esc(option.value)}"${facet.selected.includes(option.value) ? ' checked' : ''}><span>${esc(option.label)}</span></label>`).join('')}
          <p class="help" data-filter-empty${facet.options.length ? ' hidden' : ''}>No values found.</p>
        </div>
        <div class="column-filter-actions">
          <button type="submit">Apply</button>
          <a class="btn btn-neutral" href="${esc(path + '?' + params.toString())}">Clear</a>
          <button type="button" class="btn-neutral" data-filter-cancel>Cancel</button>
        </div>
      </form>
    </dialog>`;
}

function renderAdminListControls(path: string, label: string, list: AdminListView): string {
  const options = list.sortOptions.map((o) =>
    `<option value="${esc(o.value)}"${o.value === list.sort ? ' selected' : ''}>${esc(o.label)}</option>`
  ).join('');
  return html`<form class="list-tools" method="get" action="${path}" aria-label="${esc(label)} list controls">
    ${(list.facets ?? []).flatMap(facet => facet.selected.map(value => `<input type="hidden" name="${esc(facet.key)}" value="${esc(value)}">`)).join('')}
    ${list.signedInOnly !== undefined ? `<input type="hidden" name="signedIn" value="0"><label class="settings-toggle"><input type="checkbox" name="signedIn" value="1"${list.signedInOnly ? ' checked' : ''}> Signed-in users only</label>` : ''}
    <div class="list-tools-primary"><label><span>Filter</span><input type="text" name="q" value="${esc(list.q)}" maxlength="100" placeholder="Name, email, status…"></label></div>
    <div class="list-tools-secondary">
      <label><span>Sort by</span><select name="sort">${options}</select></label>
      <label><span>Order</span><select name="order">
        <option value="asc"${list.order === 'asc' ? ' selected' : ''}>Ascending</option>
        <option value="desc"${list.order === 'desc' ? ' selected' : ''}>Descending</option>
      </select></label>
      <label><span>Rows</span><select name="pageSize">
        ${[10, 25, 50].map((n) => `<option value="${n}"${n === list.pageSize ? ' selected' : ''}>${n}</option>`).join('')}
      </select></label>
      <button type="submit" class="btn">Apply</button>
      <a class="btn btn-neutral" href="${path}${list.signedInOnly === false ? '?signedIn=0' : ''}">Clear</a>
    </div>
  </form>`;
}

function renderAdminPager(path: string, list: AdminListView): string {
  const totalPages = Math.max(1, Math.ceil(list.total / list.pageSize));
  const from = list.total === 0 ? 0 : (list.page - 1) * list.pageSize + 1;
  const to = Math.min(list.total, list.page * list.pageSize);
  const prev = list.page > 1
    ? `<a href="${adminListUrl(path, list, list.page - 1)}" aria-label="Previous page">← Previous</a>`
    : '<span class="disabled">← Previous</span>';
  const next = list.page < totalPages
    ? `<a href="${adminListUrl(path, list, list.page + 1)}" aria-label="Next page">Next →</a>`
    : '<span class="disabled">Next →</span>';
  return html`<div class="list-pager">
    <span>Showing ${from}–${to} of ${list.total}</span>
    <span class="pager-links">${prev}<span>Page ${list.page} of ${totalPages}</span>${next}</span>
  </div>`;
}

function lifecycleLabel(status: BotRecord['status']): string {
  return status === 'pending'
    ? 'Provisioning'
    : status === 'deprovisioning' ? 'Deprovisioning' : 'Removed';
}

function lifecycleBadge(status: BotRecord['status']): string {
  return `<span class="badge ${esc(status)}">${lifecycleLabel(status)}</span>`;
}

function availabilityHtml(bot: BotRecord): string {
  if (bot.status !== 'active' && bot.status !== 'disabled') return lifecycleBadge(bot.status);
  if (bot.adminEnabled === false) return '<span class="badge disabled">Disabled by admin</span>';
  if (bot.status === 'disabled' && bot.adminEnabled !== true) return '<span class="badge disabled">Disabled by owner</span>';
  return '<span class="badge active">Enabled</span>'
    + (bot.status === 'disabled'
      ? '<div class="help">Admin override; owner disabled.</div>'
      : '');
}

/** Connection-state snapshot for the admin fleet view. */
export interface FleetConnectionInfo {
  connected: boolean;
  connectedSince: number | null;
  ownerUpn: string | null;
  /** Running twin-main version reported by the agent (last known); null if unknown. */
  agentVersion?: string | null;
  machineName?: string | null;
  /** Capability tokens the agent advertised on its handshake (empty/absent for
   *  older builds). Feature-detected in the UI — `caps.includes('update')` gates
   *  the remote Update button. */
  caps?: string[];
  /** Last time the agent was heard from (ms epoch); survives disconnect. */
  lastSeenAt?: number | null;
}

/**
 * Compact version tag for fleet/list tables. A muted `v…` when up to date; an
 * amber `v… ⬆` (or `⬆ update`) ONLY when an update is available; a purple
 * `Preview` badge when running newer than Stable — the latest published version
 * is shown once globally (above the table), not per row.
 */
function versionCell(info: FleetConnectionInfo | undefined, latest: string | null, latestPreview: string | null = null): string {
  const running = info?.agentVersion ?? null;
  const everSeen = info?.connected || !!info?.lastSeenAt;
  const status = classifyAgentVersion(running, latest, latestPreview);
  switch (status.kind) {
    case 'unreported':
      return latest && everSeen
        ? `<span class="badge offline" title="Predates version reporting — update recommended (latest v${esc(latest)})">⬆ update</span>`
        : `<span class="muted">—</span>`;
    case 'update_available':
      return `<span class="badge offline" title="Update available — latest published is v${esc(status.stable)}">v${esc(status.running)} ⬆</span>`;
    case 'up_to_date':
      return `<span class="muted" title="Up to date">v${esc(status.running)}</span>`;
    case 'preview_current':
      return `<span class="muted" title="Matches the latest published Preview version">v${esc(status.running)}</span> <span class="badge preview" title="Matches the latest published Preview version">Preview</span>`;
    case 'preview_outdated':
      return `<span class="muted" title="Preview version — newer Preview v${esc(status.preview)} is available">v${esc(status.running)}</span> <span class="badge preview" title="Preview version — newer Preview v${esc(status.preview)} is available">Preview</span>`;
    case 'ahead_of_stable':
      return `<span class="muted" title="Newer than the latest published Stable version (v${esc(status.stable)})">v${esc(status.running)}</span> <span class="badge preview" title="Newer than the latest published Stable version (v${esc(status.stable)})">Preview</span>`;
    case 'unknown_latest':
      return `<span class="muted">v${esc(status.running)}</span>`;
  }
}

/**
 * Owner bot-list variant of the version tag. Same states as versionCell() but a
 * single consistent muted `.ver` style per row (no padded badge), with an amber
 * ⬆ marker only when an update is available — so the owner list's Version /
 * Update / Created columns line up cleanly across rows. Kept separate from
 * versionCell() so the admin fleet's compact subline is unaffected.
 */
function ownerVersionCell(info: FleetConnectionInfo | undefined, latest: string | null, latestPreview: string | null = null): string {
  const running = info?.agentVersion ?? null;
  const everSeen = info?.connected || !!info?.lastSeenAt;
  const status = classifyAgentVersion(running, latest, latestPreview);
  switch (status.kind) {
    case 'unreported':
      return latest && everSeen
        ? `<span class="upd upd-muted" title="Predates version reporting — update recommended (latest v${esc(latest)})">⬆ update</span>`
        : `<span class="muted">—</span>`;
    case 'update_available':
      return `<span class="ver" title="Update available — latest published is v${esc(status.stable)}">v${esc(status.running)} <span class="upd-arrow">⬆</span></span>`;
    case 'up_to_date':
      return `<span class="ver" title="Up to date">v${esc(status.running)}</span>`;
    case 'preview_current':
      return `<span class="ver" title="Matches the latest published Preview version">v${esc(status.running)}</span> <span class="badge preview" title="Matches the latest published Preview version">Preview</span>`;
    case 'preview_outdated':
      return `<span class="ver" title="Preview version — newer Preview v${esc(status.preview)} is available">v${esc(status.running)}</span> <span class="badge preview" title="Preview version — newer Preview v${esc(status.preview)} is available">Preview</span>`;
    case 'ahead_of_stable':
      return `<span class="ver" title="Newer than the latest published Stable version (v${esc(status.stable)})">v${esc(status.running)}</span> <span class="badge preview" title="Newer than the latest published Stable version (v${esc(status.stable)})">Preview</span>`;
    case 'unknown_latest':
      return `<span class="ver">v${esc(status.running)}</span>`;
  }
}

/**
 * "Update" action for the owner's bot-list row. Feature-detected on the agent's
 * advertised capabilities (see FleetConnectionInfo.caps):
 *
 *   - offline agent            → nothing (can't drive a restart on a machine
 *                                that isn't connected).
 *   - online, NO `update` cap  → a muted hint ("update unsupported"); older
 *                                twins simply can't be driven remotely.
 *   - online, cap, up to date  → a muted "up to date".
 *   - online, cap, preview     → never offers a Stable downgrade button; hints
 *                                when a newer Preview is available in Console.
 *   - online, cap, newer bundle→ the POST Update button (runs `twin update` +
 *                                restart on the machine via the WS command).
 *
 * The button posts to /portal/bots/:id/update, which is owner-only and re-checks
 * the capability server-side — this is purely the UI gate. The form carries
 * data-* hooks (data-update-form / data-current / data-latest / data-poll) that
 * the shell() script uses to run the update asynchronously: on click it turns
 * into an in-place spinner and polls /portal/bots/:id/version until the agent
 * reconnects on a new version (→ "✓ up to date") or a ~10-minute timeout (→ retry),
 * with NO full-page reload. Without JS the plain form POST still works (302 +
 * flash) — progressive enhancement.
 */
function updateActionCell(
  info: FleetConnectionInfo | undefined,
  latest: string | null,
  botAppId: string,
  csrfToken?: string,
  latestPreview: string | null = null,
): string {
  if (!info?.connected) return `<span class="upd upd-dash">—</span>`;
  const supportsUpdate = Array.isArray(info.caps) && info.caps.includes('update');
  if (!supportsUpdate) {
    return `<span class="upd upd-muted" title="This agent's version doesn't support remote update. Update it on the machine (run \`twin update\`), then it will support this button.">update unsupported</span>`;
  }
  const status = classifyAgentVersion(info.agentVersion ?? null, latest, latestPreview);
  switch (status.kind) {
    case 'update_available':
      return html`<form class="inline-form" method="POST" action="/portal/bots/${esc(botAppId)}/update" style="display:inline" data-update-form data-current="${esc(status.running)}" data-latest="${esc(status.stable)}" data-poll="/portal/bots/${esc(botAppId)}/version">
        ${csrfInput(csrfToken)}
        <button type="submit" class="btn btn-warn btn-sm" aria-label="Update to v${esc(status.stable)}" title="update available: v${esc(status.running)} → v${esc(status.stable)}. Runs twin update + restart on your machine.">Update</button>
      </form>`;
    case 'up_to_date':
      return `<span class="upd upd-ok" title="Running the latest published bundle">✓ up to date</span>`;
    case 'preview_current':
      return `<span class="upd upd-ok" title="Running the latest published Preview bundle">✓ up to date</span>`;
    case 'preview_outdated':
      return `<span class="upd upd-muted" title="Newer Preview v${esc(status.preview)} is available. Update in local Console or wait for automatic Preview updates (Portal remote update targets Stable v${esc(status.stable)}).">v${esc(status.preview)} in Console</span>`;
    case 'ahead_of_stable':
      return `<span class="upd upd-muted" title="Running a build newer than published Stable (v${esc(status.stable)})">newer than stable</span>`;
    case 'unreported':
    case 'unknown_latest':
      return latest
        ? `<span class="upd upd-muted" title="Agent version could not be compared with the latest published bundle">—</span>`
        : `<span class="upd upd-muted" title="Latest published version unknown right now — can't check">—</span>`;
  }
}

function hostingMachineIcon(online: boolean): string {
  const label = online ? 'Hosting machine' : 'Last reported hosting machine';
  return `<span role="img" aria-label="${label}" title="${label}">🖥️</span>`;
}

function connectionBadge(info: FleetConnectionInfo | undefined): string {
  const machine = info?.machineName
    ? `<div class="cell-sub">${hostingMachineIcon(info.connected)} ${esc(info.machineName)}</div>` : '';
  if (!info || !info.connected) {
    return `<span class="badge offline" title="No WS connection from owner's machine">offline</span>${machine}`;
  }
  const sinceMs = info.connectedSince ? Date.now() - info.connectedSince : 0;
  const human = humanizeAge(sinceMs);
  return `<span class="badge online" title="WS connected; uptime ${esc(human)}">online · ${esc(human)}</span>${machine}`;
}

function humanizeAge(ms: number): string {
  if (ms < 60_000) return Math.round(ms / 1000) + 's';
  if (ms < 3_600_000) return Math.round(ms / 60_000) + 'm';
  if (ms < 86_400_000) return Math.round(ms / 3_600_000) + 'h';
  return Math.round(ms / 86_400_000) + 'd';
}

// Refresh the managed-identity activity at least this often; past it the UAMI
// risks the "unused managed identity" (no sign-in in 150 days) governance alert,
// so we flag it well ahead of that at 30 days.
const STALE_REFRESH_MS = 30 * 86_400_000;

/**
 * "Refreshed" cell for a bot's last managed-identity activity refresh: a compact
 * relative age ("3d ago") with the exact UTC time on hover. When the last
 * refresh is over 30 days old — or never happened — it renders an amber "stale"
 * badge to emphasise the identity needs a refresh.
 */
function refreshedAge(lastRefreshedAt: unknown): string {
  let ms = NaN;
  if (typeof lastRefreshedAt === 'number' && Number.isFinite(lastRefreshedAt) && lastRefreshedAt > 0) ms = lastRefreshedAt;
  else if (typeof lastRefreshedAt === 'bigint') ms = Number(lastRefreshedAt);
  if (!Number.isFinite(ms) || ms <= 0) {
    return html`<span class="badge stale" title="Never refreshed — click &#8635; to register managed-identity activity">never</span>`;
  }
  const age = Math.max(0, Date.now() - ms);
  let exact: string;
  try {
    exact = new Date(ms).toISOString().replace('T', ' ').slice(0, 19) + ' UTC';
  } catch {
    exact = 'unknown time';
  }
  const rel = age < 10_000 ? 'just now' : humanizeAge(age) + ' ago';
  if (age > STALE_REFRESH_MS) {
    return html`<span class="badge stale" title="Last refreshed ${esc(exact)} — over 30 days ago; click &#8635; to refresh">${esc(rel)}</span>`;
  }
  return html`<span class="muted" title="Last refreshed ${esc(exact)}">${esc(rel)}</span>`;
}

/**
 * Consolidated "Agent" cell for the admin fleet table. Collapses the former
 * separate Local agent / Dev tunnel / Version columns into one: the WS
 * connection state (online · uptime / offline) plus, while online, the dev-tunnel
 * marker on the primary line, with the reported agent version as a muted subline.
 */
function agentCell(info: FleetConnectionInfo | undefined, latest: string | null, latestPreview: string | null = null): string {
  const conn = connectionBadge(info);
  const everSeen = !!info?.connected || !!info?.lastSeenAt;
  const showSub = !!info?.agentVersion || (everSeen && !!latest);
  const sub = showSub ? `<div class="cell-sub">${versionCell(info, latest, latestPreview)}</div>` : '';
  return `<div>${conn}</div>${sub}`;
}

/**
 * Defensive timestamp formatter. Returns a `<span title=ISO>YYYY-MM-DD</span>`
 * (or longer slice) for a valid ms epoch; otherwise returns `<span class="muted">—</span>`.
 *
 * Background: Azure Table Storage round-trips JS numbers as `Edm.Double`. For
 * a row written without a `createdAt` (legacy migration, manual table edit, or
 * an old client that didn't set it), the field can come back as `undefined`,
 * `null`, `NaN`, `0`, or `bigint`. `new Date(...).toISOString()` throws
 * `RangeError: Invalid time value` on NaN — taking down the whole portal page.
 * Always render dates through this helper to keep a single bad row from
 * crashing list/detail views.
 */
export function fmtDateUtc(raw: unknown, sliceLen: number | 'short' | 'long' = 10): string {
  let ms: number;
  if (typeof raw === 'number' && Number.isFinite(raw) && raw > 0) {
    ms = raw;
  } else if (typeof raw === 'bigint') {
    ms = Number(raw);
  } else if (typeof raw === 'string' && raw) {
    const parsed = Date.parse(raw);
    ms = Number.isFinite(parsed) ? parsed : NaN;
  } else {
    ms = NaN;
  }
  if (!Number.isFinite(ms) || ms <= 0) {
    return `<span class="muted" title="missing or invalid timestamp">—</span>`;
  }
  try {
    const d = new Date(ms);
    const iso = d.toISOString();
    if (typeof sliceLen === 'string') {
      const date = d.toLocaleDateString('en-US', { timeZone: 'UTC', month: 'short', day: 'numeric',
        year: sliceLen === 'long' || d.getUTCFullYear() !== new Date().getUTCFullYear() ? 'numeric' : undefined });
      return `<time class="muted" datetime="${iso}" title="${iso}">${date}</time>`;
    }
    if (sliceLen === 19) {
      return `<time class="muted" data-local-timestamp datetime="${esc(iso)}">${esc(iso.slice(0, 19).replace('T', ' '))} (UTC+00:00)</time>`;
    }
    return `<span class="muted" title="${esc(iso)}">${esc(iso.slice(0, sliceLen))}</span>`;
  } catch (err) {
    // Belt-and-suspenders: should be unreachable given the guard above,
    // but if a future change loosens the guard we want a single log line
    // identifying the bad input, not a 500 that takes down the page.
    // Per AGENTS.md "Add logs when you're not sure — don't guess".
    log.warn('[pages] fmtDateUtc fallback', {
      raw,
      rawType: typeof raw,
      rawStr: typeof raw === 'string' ? raw.slice(0, 80) : undefined,
      ms,
      err: (err as Error).message,
    });
    return `<span class="muted" title="bad date: ${esc(String(raw))}">—</span>`;
  }
}

function presenceBell(bot: BotRecord, canEdit: boolean, adminEnabled: boolean, describedBy = ''): string {
  const title = !canEdit ? 'Only the owner can change notifications.'
    : !adminEnabled ? 'Disabled by administrator. Your preference is unchanged.'
    : `Online/offline notifications: ${bot.presenceNotificationsEnabled ? 'on. Click to turn off.' : 'off. Click to turn on.'} Add this bot to your personal chat to receive notifications.`;
  return html`<label class="presence-bell" data-presence-bell title="${esc(title)}">
    <input type="checkbox" data-presence-toggle${bot.presenceNotificationsEnabled ? ' checked' : ''}${!canEdit || !adminEnabled ? ' disabled' : ''}
      aria-label="Online/offline notifications for ${esc(bot.displayName)}"${describedBy ? ` aria-describedby="${esc(describedBy)}"` : ''}>
    <svg viewBox="0 0 24 24" aria-hidden="true">
      <g class="bell-body"><path d="M18 8a6 6 0 0 0-12 0c0 7-3 7-3 9h18c0-2-3-2-3-9"/><path d="M10 21h4"/></g>
      <path class="bell-slash" d="M3 3l18 18"/>
    </svg>
  </label>`;
}

export function renderBotsList(opts: {
  session: PortalSession;
  myBots: BotRecord[];
  myBotsConnections?: Record<string, FleetConnectionInfo>;
  canCreate: boolean;
  creatorOptIn?: boolean;
  showNetwork?: boolean;
  isAdmin: boolean;
  role: UserRole;
  /** Latest published Stable bundle version (relay agent/version.json) — drives
   *  the per-row Version cell + whether the Update button is offered. */
  latestAgentVersion?: string | null;
  /** Latest published Preview bundle version (relay agent/prerelease.json). */
  latestPreviewVersion?: string | null;
  flash?: { type: 'ok' | 'error'; msg: string };
  /** Pre-rendered "recent notes" ticker, shown at the top of the home page. */
  tickerHtml?: string;
  presenceNotificationsGloballyEnabled?: boolean;
}): string {
  const { session, myBots, myBotsConnections, canCreate: canCreateBot, isAdmin: admin, role, latestAgentVersion = null, latestPreviewVersion = null, flash, tickerHtml } = opts;

  let myCard: string;
  if (myBots.length > 0) {
    const createBtn = canCreateBot
      ? html`<a class="btn create-bot" href="/portal/register" title="Register another bot">${glyph('plus')}Register bot</a>`
      : '';

    const filters = [['', 'All bots'], ['online', 'Online'], ['offline', 'Offline'], ['new', 'Not connected']];
    const cardsHtml = myBots.map((b) => {
      const conn = myBotsConnections?.[b.botAppId];
      const state = ownerState(conn);
      const actionLink = conn?.connected
        ? html`<a class="bot-card-action online" href="/portal/bots/${esc(b.botAppId)}">Bot details ${glyph('right')}</a>`
        : html`<a class="bot-card-action ${state}" href="/portal/bots/${esc(b.botAppId)}#connection-setup">${conn?.lastSeenAt ? 'Setup guide' : 'Finish setup'} ${glyph('right')}</a>`;
      const verText = ownerVersionCell(conn, latestAgentVersion, latestPreviewVersion);
      const updHtml = updateActionCell(conn, latestAgentVersion, b.botAppId, session.csrfToken, latestPreviewVersion);
      const hasUpdateBtn = updHtml.includes('data-update-form');
      const cardVer = hasUpdateBtn ? updHtml : (conn?.agentVersion ? verText : '');
      return html`<article class="bot-card" data-roster-item="${state}" data-created="${b.createdAt}" data-search="${esc(b.displayName + ' ' + (conn?.machineName ?? ''))}">
        <div class="bot-card-head">
          ${ownerIcon(b)}
          <div class="bot-card-meta">
            <a class="bot-card-title" href="/portal/bots/${esc(b.botAppId)}">${esc(b.displayName)}</a>
            <div class="bot-card-sub">${agentLabel(conn, true)}${b.status !== 'active' || b.adminEnabled === false ? availabilityHtml(b) : ''}</div>
          </div>
          <details class="card-menu">
            <summary aria-label="More actions for ${esc(b.displayName)}" title="More actions">${glyph('more')}</summary>
            <div class="card-menu-list">
              <a href="/portal/bots/${esc(b.botAppId)}">${glyph('info')}Bot details</a>
              <a href="/portal/bots/${esc(b.botAppId)}/edit">${glyph('edit')}Edit name &amp; icons</a>
              <a href="/portal/bots/${esc(b.botAppId)}/teams-zip" data-cf="cf-tpl-zip" data-cf-go="/portal/bots/${esc(b.botAppId)}/teams-zip?confirmed=1">${iconDownloadSvg()}Download Teams package</a>
            </div>
          </details>
        </div>
        <div class="bot-card-foot">
          ${actionLink}
          <div class="bot-card-ver">${cardVer}</div>
        </div>
      </article>`;
    }).join('');
    myCard = html`<div class="bot-list" data-view="list">
        <div class="list-title"><h2>Your bots <small>${myBots.length}</small></h2>${createBtn}</div>
        <div class="list-tools-owner"><div class="bot-filters" role="group" aria-label="Local agent status">
          ${filters.map(([key, label]) => html`<button type="button" data-status-filter="${key}" aria-pressed="${!key}">
            <span class="agent-state ${key}">${label}</span>${myBots.filter(b => !key || ownerState(myBotsConnections?.[b.botAppId]) === key).length}
          </button>`).join('')}
        </div><div class="list-controls-right">${botSearch()}<div class="view-switch" role="group" aria-label="View mode">
          <button type="button" data-bots-view="list" aria-pressed="true" title="List view">${glyph('list')}<span>List</span></button>
          <button type="button" data-bots-view="cards" aria-pressed="false" title="Card view">${glyph('bots')}<span>Cards</span></button>
        </div></div></div>
        <div class="bot-cards" aria-label="Your bots cards">${cardsHtml}</div>
        <div class="table-scroll" role="region" aria-label="Your bots" tabindex="0">
        <table class="owner-bots">
          <thead><tr>
            <th>Bot</th>
            <th>Status</th>
            <th>Local agent</th>
            <th>Version</th>
            <th aria-sort="descending"><button type="button" data-sort-created>Created ${glyph('up')}</button></th>
            <th class="col-actions">Actions</th>
          </tr></thead>
          <tbody>
            ${myBots.map((b) => {
              const conn = myBotsConnections?.[b.botAppId];
              return html`<tr data-agent-version="${esc(conn?.agentVersion ?? '')}" data-roster-item="${ownerState(conn)}" data-created="${b.createdAt}" data-search="${esc(b.displayName + ' ' + (conn?.machineName ?? ''))}">
              <td><div class="bot-name">${ownerIcon(b)}<a href="/portal/bots/${esc(b.botAppId)}">${esc(b.displayName)}</a></div></td>
              <td>${availabilityHtml(b)}</td>
              <td>${agentLabel(conn, true)}${conn?.machineName ? `<div class="cell-sub"><span class="sr-only">${hostingMachineIcon(conn.connected)}</span>${esc(conn.machineName)}</div>` : ''}</td>
              <td><div data-agent-version-cell>${ownerVersionCell(conn, latestAgentVersion, latestPreviewVersion)}
                <div data-agent-update-cell>${updateActionCell(conn, latestAgentVersion, b.botAppId, session.csrfToken, latestPreviewVersion)}</div></div></td>
              <td class="nowrap"><span class="created-label">Created </span>${fmtDateUtc(b.createdAt, 'short')}</td>
              <td class="col-actions presence-control" data-presence-panel
                data-bot-name="${esc(b.displayName)}"
                data-preference-url="/portal/bots/${esc(b.botAppId)}/presence-notifications"
                data-revision="${esc(b.revision)}" data-can-edit="${b.ownerOid === session.oid}" data-admin-enabled="${!!opts.presenceNotificationsGloballyEnabled}">
                <div class="actions">
                  ${conn?.connected ? '' :
                    html`<a class="setup-link" href="/portal/bots/${esc(b.botAppId)}#connection-setup" aria-label="Setup guide for ${esc(b.displayName)}">${conn?.lastSeenAt ? 'Setup guide' : 'Set up'} ${glyph('right')}</a>`}
                  <a class="row-icon-btn" href="/portal/bots/${esc(b.botAppId)}/teams-zip" data-cf="cf-tpl-zip" data-cf-go="/portal/bots/${esc(b.botAppId)}/teams-zip?confirmed=1" aria-label="Download Teams package (.zip)" title="Download Teams package (.zip)">${iconDownloadSvg()}</a>
                  ${presenceBell(b, b.ownerOid === session.oid, !!opts.presenceNotificationsGloballyEnabled, `presence-help-${b.botAppId}`)}
                </div>
                <span id="presence-help-${esc(b.botAppId)}" data-presence-disabled${opts.presenceNotificationsGloballyEnabled ? ' hidden' : ''}>Disabled by administrator.</span>
                <p role="status" aria-live="polite" data-presence-save-status></p>
              </td>
            </tr>`;
            }).join('')}
          </tbody>
        </table>
        </div>${emptySearch}
      </div>`;
  } else if (canCreateBot) {
    myCard = html`<div class="card portal-empty">
        <h2>No bots yet</h2>
        <p class="portal-empty-lead">Register a personal TwinX bot to route Microsoft Teams messages to the local agent running on your machine.</p>
        <ol class="portal-empty-steps">
          <li><strong>1. Register your bot</strong>Provision its Azure Bot identity and Teams channel in one step.</li>
          <li><strong>2. Connect local TwinX</strong>Download your bot <code>.zip</code>, import it in Local Console, and sign in with Entra.</li>
          <li><strong>3. Upload to Teams</strong>Upload the same <code>.zip</code> in Teams and send your first chat.</li>
        </ol>
        <div class="portal-empty-actions">
          <a class="btn" href="/portal/register">+ Register bot</a>
          <a class="btn btn-neutral" href="/portal/guides">Read setup guide</a>
        </div>
      </div>`;
  } else {
    const contacts = adminContactsHtml();
    myCard = html`<div class="card portal-empty">
        <h2>No bots</h2>
        ${opts.creatorOptIn ? creatorOptInForm('bots', session.csrfToken) : `<p class="portal-empty-lead">Your account is not on the creator allowlist. Ask an admin to add you${contacts ? ` — ping ${contacts}` : ''}.</p>`}
        <p class="muted">Email <code>${esc(session.upn)}</code> · OID <code>${esc(session.oid)}</code></p>
      </div>`;
  }

  const flashBlock = flash
    ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>`
    : '';

  // Ticker visibility is decided HERE, by role, so EVERY caller of
  // renderBotsList (the live bots list AND /preview/viewer) stays consistent:
  // a viewer never sees the recent-notes ticker, whatever a caller passes.
  const tickerBlock = !myBots.length && role !== 'viewer' ? (tickerHtml ?? '') : '';
  return shell('Bots', session, flashBlock + myCard + tickerBlock + (myBots.length ? zipRiskTemplate() + PRESENCE_TOAST_HTML + html`<script>${PRESENCE_PANEL_SCRIPT}</script>` : ''), { isAdmin: admin, role, botPage: { showNetwork: !!opts.showNetwork } });
}

export function renderRegisterOnboarding(session: PortalSession, role: UserRole, isAdmin: boolean): string {
  return shell('Register bot', session, html`<article class="card"><h1>Register bot</h1>
    ${creatorOptInForm('register', session.csrfToken)}</article>`, { role, isAdmin });
}

function creatorOptInForm(from: 'bots' | 'network' | 'register', csrfToken?: string): string {
  return html`<form method="post" action="/portal/creators/join" data-cf="cf-tpl-creator">
    ${csrfInput(csrfToken)}
    <input type="hidden" name="from" value="${from}">
    <label data-cf-inline><input type="checkbox" name="consent" value="yes" required> Allow this account to create bots.</label>
    <button class="btn" type="submit">Become a creator</button>
  </form>${confirmTemplate('cf-tpl-creator', 'Become a creator?', 'Become a creator', '<p>You’ll be able to create your own bots.</p>')}`;
}

export function renderPeerJoinPage(opts: {
  session: PortalSession; role: UserRole; isAdmin: boolean; eligible: boolean; canJoin: boolean; creatorOptIn?: boolean; peerOptIn?: boolean; message?: string;
}): string {
  return shell('Join Peer Network', opts.session, html`
    <article class="card">
      <p class="muted">TWIN PEER NETWORK</p>
      <h1>Let your Twin collaborate with other Twins.</h1>
      <p>Your Twin can @mention other Twins in shared Teams chats and channels to exchange messages and collaborate on tasks.</p>
      <h2>What joining means</h2>
      <ul>
        <li><strong>For your account:</strong> ${esc(opts.session.upn)}. Your existing and future bots managed here become eligible, with Peer reception enabled by default. Any choice you already made to turn Peer off is kept.</li>
        <li><strong>Shared, not private:</strong> other participating bots can see your bot identity and published profile in shared chats. Peer stores participation and exchanged messages/tasks; private chat history is not automatically shared.</li>
        <li><strong>Your bot may act:</strong> incoming Peer messages can use its tools and AI credits. Collaborate only in chats you trust.</li>
      </ul>
      <h2>Turn it off anytime</h2>
      <p><strong>Stop receiving:</strong> open <a href="/portal?tab=network">Network</a>, select a bot, and switch off <strong>Accept Peer messages</strong>.</p>
      <p><strong>Stop sending:</strong> turn off <strong>Twin Peer Network</strong> in that bot's Console Settings. Repeat for each bot; ordinary Teams chats still work.</p>
      <p class="muted">Use Twin 0.6.61 or later and reconnect after joining. Joining does not upgrade your client or send messages.</p>
      ${opts.message ? `<div class="flash warn" role="status">${esc(opts.message)}</div>` : ''}
      ${opts.eligible
        ? '<p><strong>Your account has joined.</strong></p><a class="btn" href="/portal?tab=network">Open Network</a>'
        : opts.peerOptIn === false
        ? '<p role="status">Self-service Network enrollment is currently closed. Contact a Portal administrator.</p>'
        : !opts.canJoin
        ? `<p role="status">${opts.creatorOptIn ? 'Become a creator before joining the network.' : 'Creator access is required to join. Ask a Portal administrator to grant Creator access to your account. You can still read this guide.'}</p>${opts.creatorOptIn ? creatorOptInForm('network', opts.session.csrfToken) : ''}`
        : `<form method="post" action="/portal/peer/join">${csrfInput(opts.session.csrfToken)}<label><input type="checkbox" name="consent" value="yes" required> I understand the account-wide effects and how to turn Peer off.</label><p><button class="btn" type="submit">Join Peer Network for my account</button></p></form>`}
    </article>`, { role: opts.role, isAdmin: opts.isAdmin, section: 'network' });
}

export function renderDevWorkspaceGuidePage(opts: {
  session: PortalSession;
  isAdmin: boolean;
  role: UserRole;
}): string {
  return shell('Devbox agents in Teams', opts.session, renderDevWorkspaceGuide(), {
    isAdmin: opts.isAdmin,
    role: opts.role,
  });
}

export function renderCollaborationGuidePage(opts: {
  session: PortalSession;
  isAdmin: boolean;
  role: UserRole;
}): string {
  return shell('Delegate to the right person’s Twin', opts.session, renderCollaborationGuide(), {
    isAdmin: opts.isAdmin,
    role: opts.role,
  });
}

/**
 * Admin-only "All bots" page — full-width table of every bot in the fleet
 * with WS-connection status.
 */
export function renderAdminBots(opts: {
  session: PortalSession;
  showNetwork?: boolean;
  bots: BotRecord[];
  fleetConnections: Record<string, FleetConnectionInfo>;
  botProviders?: Record<string, string | null>;
  list: AdminListView;
  latestAgentVersion?: string | null;
  latestPreviewVersion?: string | null;
  flash?: { type: 'ok' | 'error'; msg: string };
}): string {
  const { session, bots, fleetConnections, botProviders = {}, list, latestAgentVersion = null, latestPreviewVersion = null, flash } = opts;
  const flashBlock = flash ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>` : '';

  const table = html`<table class="fleet dense-admin">
        <thead><tr>
          <th>Bot</th>
          <th class="nowrap">Provider ${columnFilter('/portal/admin/bots', list, 'provider')}</th>
          <th class="nowrap">Status ${columnFilter('/portal/admin/bots', list, 'status')}</th>
          <th class="nowrap">Agent ${columnFilter('/portal/admin/bots', list, 'connection')} ${columnFilter('/portal/admin/bots', list, 'version')}</th>
          <th class="nowrap">Details</th>
          <th class="nowrap">Peer</th>
          <th class="col-actions" scope="col">Manage</th>
        </tr></thead>
        <tbody>
          ${bots.map((b) => html`<tr>
            <td>
              <div class="bot-name">${botIconHtml(b)}<div><div class="cell-title">${esc(b.displayName)}</div>
              <div class="cell-sub">${esc(b.ownerDisplayName)}${b.ownerUpn ? ' · ' + esc(b.ownerUpn) : ''}</div></div></div>
            </td>
            <td class="nowrap">${botProviders[b.botAppId]
              ? `<a href="/portal/admin/identity/providers/${encodeURIComponent(botProviders[b.botAppId]!)}/edit" title="Remote provider configuration">${esc(botProviders[b.botAppId])}</a>`
              : '<span class="badge" title="Uses the relay local managed identity">Local</span>'}</td>
            <td${b.adminEnabled === false ? ' class="status-admin-disabled"' : ''}>
              <div class="policy-stack">
                <div class="status-summary">${availabilityHtml(b)}</div>
                ${b.status === 'active' || b.status === 'disabled' ? html`<form method="post" action="/portal/admin/bots/${esc(b.botAppId)}/enabled" class="inline-form">
                  ${csrfInput(session.csrfToken)}
                  <input type="hidden" name="revision" value="${esc(b.revision)}">
                  <select name="override" aria-label="Admin override" data-auto-submit>
                    <option value="inherit"${b.adminEnabled === null ? ' selected' : ''}>Inherit</option>
                    <option value="enabled"${b.adminEnabled === true ? ' selected' : ''}>Enabled</option>
                    <option value="disabled"${b.adminEnabled === false ? ' selected' : ''}>Disabled</option>
                  </select>
                </form>` : ''}
              </div>
            </td>
            <td class="nowrap">${agentCell(fleetConnections[b.botAppId], latestAgentVersion, latestPreviewVersion)}</td>
            <td><details class="fleet-details">
              <summary>Identity &amp; auth</summary>
              <div>Created ${fmtDateUtc(b.createdAt, 10)}</div>
              <form method="post" action="/portal/admin/bots/${esc(b.botAppId)}/refresh-activity" title="Refresh this bot's managed-identity activity now (mints an ARM token as its UAMI)">
                ${csrfInput(session.csrfToken)}Identity ${refreshedAge(b.lastRefreshedAt)}
                <button type="submit" aria-label="Refresh managed-identity activity">&#8635;</button>
              </form>
            </details></td>
            <td class="nowrap">
              ${(['send', 'receive'] as const).map(direction => html`<form method="post" action="/portal/admin/bots/${esc(b.botAppId)}/peer/${direction}" class="inline-form">
                ${csrfInput(session.csrfToken)}
                <input type="hidden" name="revision" value="${esc(b.revision)}">
                <input type="hidden" name="enabled" value="off">
                <label class="settings-toggle" title="Admin-only gate. Off blocks this direction regardless of owner or Peer settings. On still requires all other permissions.">
                  <input type="checkbox" name="enabled" value="on"${(direction === 'send' ? b.adminPeerSendEnabled : b.adminPeerReceiveEnabled) !== false ? ' checked' : ''} data-auto-submit>
                  ${direction === 'send' ? 'Send' : 'Receive'}
                </label>
              </form>`).join('')}
            </td>
            <td class="col-actions"><a href="/portal/bots/${esc(b.botAppId)}">manage</a></td>
          </tr>`).join('') || '<tr><td colspan="7" class="muted">No bots match these filters.</td></tr>'}
        </tbody>
      </table>`;

  const previewNote = latestAgentVersion && latestPreviewVersion && compareAgentVersions(latestPreviewVersion, latestAgentVersion) === 1
    ? html` · Preview: <code>v${esc(latestPreviewVersion)}</code>`
    : '';
  const latestNote = latestAgentVersion
    ? html`<details class="help"><summary>Latest published bundle: <code>v${esc(latestAgentVersion)}</code>${previewNote}</summary>
        <p>⬆ Update available · Preview: newer than stable · stale: identity not refreshed in 30+ days.</p></details>`
    : '';

  const body = renderAdminTabs('bots') + flashBlock + html`
    <div class="card">
      <h2>All bots (${list.total})</h2>
      ${latestNote}
      ${renderAdminListControls('/portal/admin/bots', 'Bots', list)}
      <div class="table-scroll" role="region" aria-label="Bots table" tabindex="0">${table}</div>
      ${renderAdminPager('/portal/admin/bots', list)}
    </div>
    ${COLUMN_FILTER_SCRIPT}
  `;
  return shell('Admin · Bots', session, body, { isAdmin: true, role: 'admin', showNetwork: opts.showNetwork });
}

// ── Confirmation dialogs (create-bot consent + zip risk warning) ────────────
// Copy is single-sourced here so the JS <dialog>, the no-JS fallbacks (the
// register-form inline checkbox + the zip interstitial page), and the tests all
// agree. The mandated facts below MUST NOT drift.

/** Data-collection notice shown before creating a bot. */
export function renderCreateConsentBody(): string {
  return html`<p style="margin:8px 0;">This portal is deployed and operated by your organization using TwinX, open-source software published by Microsoft. Your organization collects and manages bot activity statistics through its TwinX Relay. <b>Microsoft’s TwinX development team does not collect or manage these statistics.</b></p>
    <ul class="cf-list">
      <li>The Relay runs in your organization’s Azure subscription and counts messages sent and received by each bot. These statistics do not include <b>message content or credentials</b>.</li>
      <li><b>Authorized administrators</b> within your organization can access these statistics to monitor usage and troubleshoot message delivery issues.</li>
    </ul>
    <p style="margin:8px 0;">For more information about how your organization processes and protects your personal data, please refer to your organization’s Privacy Notice.</p>
    <p style="margin:8px 0 0;">By selecting “Agree &amp; create bot,” you consent to your organization’s collection and use of these statistics for the purposes described above.</p>`;
}

/** Sharing and access warning shown before downloading the Teams package. */
export function renderZipRiskBody(): string {
  return html`<ul class="cf-list">
      <li>This bot is for <b>users in your organization’s Microsoft Entra tenant only</b>. Run it in environments you trust.</li>
      <li>AI replies can be wrong. <b>Verify them before acting.</b></li>
      <li><b>Limit access.</b> Check who can use the bot and which tools and local files it can access. With too much access, the bot could edit files by mistake or quote private notes in a reply.</li>
      <li><b>Check the audience.</b> Don’t add the bot to a channel or group chat anyone in your organization can join or read. All members can see replies posted there, even if they can’t use the bot.</li>
    </ul>
    <p style="margin:8px 0 0;"><a href="https://github.com/microsoft/TwinX/blob/main/TRANSPARENCY_FAQ.md#how-does-twinx-handle-ai-safety-limitations-and-risk-mitigation" target="_blank" rel="noopener noreferrer">AI risks and safeguards</a> · <a href="/portal/guides/security-and-privacy" target="_blank" rel="noopener noreferrer">Sharing and permissions</a></p>`;
}

function confirmTemplate(id: string, title: string, okLabel: string, bodyHtml: string): string {
  return `<template id="${id}" data-cf-title="${esc(title)}" data-cf-ok="${esc(okLabel)}">${bodyHtml}</template>`;
}

/** Hidden <template> that feeds the create-bot consent <dialog> (JS path). */
export function createConsentTemplate(): string {
  return confirmTemplate('cf-tpl-create', 'Before you create this bot', 'Agree & create bot', renderCreateConsentBody());
}

/** Hidden <template> that feeds the zip risk <dialog> (JS path). */
export function zipRiskTemplate(): string {
  return confirmTemplate('cf-tpl-zip', 'Before you download — please read', 'I understand — download', renderZipRiskBody());
}

/**
 * Server-rendered interstitial shown by GET /teams-zip when the request isn't
 * yet confirmed — the no-JS fallback for the zip risk warning. Same copy as the
 * dialog; a plain link carries `confirmed=1` to proceed, so nothing downloads
 * without an explicit second click. Prompts on every visit (no state kept).
 */
export function renderZipConfirmPage(opts: {
  session: PortalSession;
  botAppId: string;
  displayName: string;
  isAdmin: boolean;
  role: UserRole;
}): string {
  const { session, botAppId, displayName, isAdmin, role } = opts;
  const dl = `/portal/bots/${esc(botAppId)}/teams-zip?confirmed=1`;
  const back = `/portal/bots/${esc(botAppId)}`;
  const body = html`<div class="card" style="max-width:560px;">
      <h2>⚠ Before you download — please read</h2>
      <p class="muted" style="margin-top:-4px;">Teams package for <code>${esc(displayName)}</code></p>
      <div class="cf-copy">${renderZipRiskBody()}</div>
      <div style="margin-top:18px; display:flex; gap:8px;">
        <a class="btn" href="${dl}">I understand — download</a>
        <a class="btn btn-neutral" href="${back}">Cancel</a>
      </div>
    </div>`;
  return shell('Download — confirm', session, body, { isAdmin, role });
}

const ICON_WIDGET_CSS = `
      .icon-section { margin-top: 20px; padding-top: 20px; border-top: 1px solid var(--border); }
      .icon-mode-toggle { display: flex; flex-wrap: wrap; gap: 16px; margin: 8px 0 12px; font-size: 13px; }
      .icon-mode-toggle label { display: flex; align-items: center; gap: 6px; font-weight: 500; cursor: pointer; }
      .preset-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(64px, 1fr)); gap: 8px; margin: 8px 0; }
      .preset-thumb { background: var(--bg-elev2); border: 2px solid transparent; border-radius: var(--radius-2); padding: 4px; cursor: pointer; transition: border-color .12s, transform .12s; }
      .preset-thumb:hover { border-color: var(--brand-border); transform: translateY(-1px); }
      .preset-thumb.selected { border-color: var(--brand-bg); background: var(--accent-bg); }
      .preset-thumb img { display: block; }
      .preset-more { margin-top: 10px; }
      .preset-more-toggle { font-size: 13px; padding: 5px 12px; }
      .preset-more-body[hidden] { display: none; }
      .preset-filters { display: flex; gap: 8px; margin: 10px 0 4px; }
      .preset-search { flex: 1; box-sizing: border-box; padding: 7px 10px; border: 1px solid var(--border-strong); border-radius: var(--radius-1); font-size: 13px; background: var(--bg-elev); color: var(--text); }
      .preset-group { box-sizing: border-box; padding: 7px 10px; border: 1px solid var(--border-strong); border-radius: var(--radius-1); font-size: 13px; background: var(--bg-elev); color: var(--text); max-width: 200px; }
      .preset-grid-more { max-height: 300px; overflow-y: auto; padding: 2px; }
      .preset-preview { display: flex; align-items: center; gap: 12px; margin-top: 12px; }
      .preset-preview-imgs { display: inline-flex; gap: 8px; align-items: center; }
      .upload-pane[hidden] { display: none; }
      .icon-section [hidden] { display: none !important; }
      .outline-pane[hidden] { display: none; }
      /* Submit-button loading state. */
      button.btn-loading { position: relative; padding-left: 28px; opacity: 0.75; cursor: progress; }
      button.btn-loading::before {
        content: ''; position: absolute; left: 10px; top: 50%; width: 12px; height: 12px;
        margin-top: -6px; border: 2px solid currentColor; border-right-color: transparent;
        border-radius: 50%; animation: btn-spin 0.7s linear infinite;
      }
      @keyframes btn-spin { to { transform: rotate(360deg); } }
`;

function renderIconWidgetScript(): string {
  return `
      // ── Per-form icon widget (keep / preset / upload, mutually exclusive). ──
      function initIconWidget(root) {
        var scope = root.getAttribute('data-scope');
        var radios = root.querySelectorAll('input[type=radio][name="iconMode-' + scope + '"]');
        var presetPane = root.querySelector('.preset-pane');
        var uploadPane = root.querySelector('.upload-pane');
        var outlinePane = root.querySelector('.outline-pane');
        var thumbs = root.querySelectorAll('.preset-thumb');
        var presetMap = new Map(Array.from(thumbs, t => [t.dataset.slug, t]));
        var colorPreview = root.querySelector('.iconColorPreview');
        var outlinePreview = root.querySelector('.iconOutlinePreview');
        var slugHidden = root.querySelector('.presetSlug');
        var colorFile = root.querySelector('.upload-pane input[type=file][name="iconColor"]');
        var outlineFile = root.querySelector('input[type=file][name="iconOutline"]');
        var uploadColorPreview = root.querySelector('.uploadColorPreview');
        var uploadOutlinePreview = root.querySelector('.uploadOutlinePreview');
        var selectedLabel = root.querySelector('.preset-selected-label');

        function setMode(mode) {
          var isKeep = mode === 'keep';
          var isPreset = mode === 'preset';
          var isUpload = mode === 'upload';
          presetPane.hidden = !isPreset;
          uploadPane.hidden = !isUpload;
          outlinePane.hidden = isPreset || isKeep;
          // Mutual exclusivity: disable inactive inputs so the POST only carries one icon source.
          if (colorFile) colorFile.disabled = !isUpload;
          if (outlineFile) outlineFile.disabled = isPreset || isKeep;
          slugHidden.disabled = !isPreset;
        }

        function selectPreset(slug) {
          var p = presetMap.get(slug);
          if (!p) return;
          slugHidden.value = slug;
          if (selectedLabel) selectedLabel.textContent = p.title;
          thumbs.forEach(function(t){ t.classList.toggle('selected', t.getAttribute('data-slug') === slug); });
          if (colorPreview) colorPreview.src = '/portal/preset-icons/' + slug + '/color-192.png';
          if (outlinePreview) outlinePreview.src = '/portal/preset-icons/' + slug + '/outline-32.png';
        }

        radios.forEach(function(r){
          r.addEventListener('change', function(){ if (r.checked) setMode(r.value); });
        });
        function previewUpload(input, preview) {
          if (!input || !preview) return;
          input.addEventListener('change', function(){
            if (preview.dataset.objectUrl) URL.revokeObjectURL(preview.dataset.objectUrl);
            var file = input.files && input.files[0];
            if (!file) {
              preview.removeAttribute('src');
              preview.hidden = true;
              delete preview.dataset.objectUrl;
              return;
            }
            var url = URL.createObjectURL(file);
            preview.dataset.objectUrl = url;
            preview.src = url;
            preview.hidden = false;
          });
        }
        previewUpload(colorFile, uploadColorPreview);
        previewUpload(outlineFile, uploadOutlinePreview);
        thumbs.forEach(function(t){
          t.addEventListener('click', function(e){
            e.preventDefault();
            selectPreset(t.getAttribute('data-slug'));
          });
        });

        var moreToggle = root.querySelector('.preset-more-toggle');
        var moreBody = root.querySelector('.preset-more-body');
        var moreGrid = root.querySelector('.preset-grid-more');
        var search = root.querySelector('.preset-search');
        var groupSel = root.querySelector('.preset-group');
        var searchEmpty = root.querySelector('.preset-search-empty');
        if (moreToggle && moreBody) {
          moreToggle.addEventListener('click', function(){
            var show = moreBody.hidden;
            moreBody.hidden = !show;
            moreToggle.setAttribute('aria-expanded', String(show));
            moreToggle.textContent = show ? 'Fewer icons' : 'More icons';
            if (show && search) search.focus();
          });
        }
        function applyFilter() {
          if (!moreGrid) return;
          var q = search ? search.value.trim().toLowerCase() : '';
          var g = groupSel ? groupSel.value : '';
          var shown = 0;
          moreGrid.querySelectorAll('.preset-thumb').forEach(function(t){
            var hitText = !q || t.getAttribute('data-label').indexOf(q) !== -1;
            var hitGroup = !g || t.getAttribute('data-group') === g;
            var hit = hitText && hitGroup;
            t.style.display = hit ? '' : 'none';
            if (hit) shown++;
          });
          if (searchEmpty) searchEmpty.hidden = shown !== 0;
        }
        if (search) search.addEventListener('input', applyFilter);
        if (groupSel) groupSel.addEventListener('change', applyFilter);

        var initialMode = root.getAttribute('data-initial-mode') || 'preset';
        var initialPreset = root.getAttribute('data-initial-preset') || '';
        setMode(initialMode);
        if (initialPreset && presetMap.has(initialPreset)) selectPreset(initialPreset);
        else if (thumbs.length) selectPreset(thumbs[0].getAttribute('data-slug'));
      }

      document.querySelectorAll('.icon-section').forEach(initIconWidget);
  `;
}

export function renderRegisterForm(opts: {
  session: PortalSession;
  workspace?: OwnerWorkspace;
  isAdmin?: boolean;
  role: UserRole;
  publicBaseUrl: string;
  azureResourceGroup?: string;
  presets: Array<{ slug: string; label: string; emoji: string; featured?: boolean; group?: string }>;
  mode?: 'auto' | 'manual';
  error?: string;
  formValues?: {
    displayName?: string;
    botAppId?: string;
    uamiName?: string;
    uamiResourceId?: string;
    azureBotName?: string;
  };
}): string {
  const { session, role, presets, error, formValues = {} } = opts;
  const errBlock = error ? html`<div class="flash error">${esc(error)}</div>` : '';
  const initialDisplayName = formValues.displayName
    ?? `${session.name.split(' ')[0]}'s Twin`.slice(0, BOT_DISPLAY_NAME_MAX_LENGTH);

  // Portal UI exposes only automatic provisioning; "Connect existing bot" is
  // hidden from the register form while backend/existing manual-bot handling
  // stays intact for stored rows.
  const body = html`
    ${errBlock}
    <div class="bot-editor">
      <form id="autoForm" method="POST" action="/portal/register" enctype="multipart/form-data" data-cf="cf-tpl-create">
        <noscript><p role="alert">Enable JavaScript to submit uploads with a session-bound request token.</p></noscript>
        <input type="hidden" name="mode" value="auto">
        <input type="hidden" name="requestId" value="${randomUUID()}">

        <div class="bot-hero">
          <span class="new-icon">${glyph('plus')}</span>
          <div><h2>Register a bot</h2><span class="muted">Personal bot &nbsp; · &nbsp; About 1 minute</span></div>
          <div class="form-actions"><a class="btn btn-neutral" href="/portal">Cancel</a><button type="submit">Create bot</button></div>
        </div>
        <div class="bot-surface">
        <div class="name-row">
          <div><label for="displayName">Display name</label>
            <input type="text" id="displayName" name="displayName" required maxlength="${BOT_DISPLAY_NAME_MAX_LENGTH}" value="${esc(initialDisplayName)}">
            <div class="help">Up to ${BOT_DISPLAY_NAME_MAX_LENGTH} characters</div>
          </div>
          <div class="teams-preview"><span class="bot-avatar"><canvas data-preview-icon width="144" height="144"></canvas></span>
            <div><b data-preview-name>${esc(initialDisplayName)}</b><div class="help">Teams preview</div></div>
          </div>
        </div>

        ${iconWidget('auto', presets)}
        </div>

        <div class="cf-inline" data-cf-inline>
          <div class="cf-copy">${renderCreateConsentBody()}</div>
          <label><input type="checkbox" name="consent" value="1" required> I consent to my organization’s collection and use of these statistics as described above.</label>
        </div>
      </form>
    </div>`;
  return shell('Register bot', session, body + createConsentTemplate(), {
    role, isAdmin: opts.isAdmin, botPage: { route: '/portal/register', workspace: opts.workspace, showNetwork: !!opts.workspace?.showNetwork },
  });
}

function registrationScript(): string {
  return `

      var registrationBusy = false;
      function attachSubmitFeedback(formId, label) {
        var f = document.getElementById(formId);
        if (!f) return;
        var requestId = f.querySelector('input[name=requestId]');
        f.addEventListener('submit', function(event){
          if (registrationBusy) { event.preventDefault(); return; }
          var consent = f.querySelector('input[name=consent]');
          var dialog = document.getElementById('cf-dialog');
          if (dialog && typeof dialog.showModal === 'function' &&
              f.getAttribute('data-cf-confirmed') !== '1') return;
          if (!consent || !consent.checked) return;
          registrationBusy = true;
          var btn = f.querySelector('button[type=submit]');
          var initialLabel = btn && btn.textContent ? btn.textContent : 'Create bot';
          if (btn) {
            btn.disabled = true;
            btn.classList.add('btn-loading');
            btn.textContent = label;
          }
          f.querySelectorAll('a.btn').forEach(function(a){
            a.style.pointerEvents = 'none';
            a.style.opacity = '0.5';
          });
          event.preventDefault();
          var note = document.createElement('p');
          note.setAttribute('role', 'status');
          note.setAttribute('aria-live', 'polite');
          note.textContent = 'Creating your bot...';
          f.appendChild(note);
          var waitingTimer = setTimeout(function(){
            note.textContent = 'Please be patient, provisioning is still in progress. We are checking the identity binding; this can take up to 15 minutes. Please do not create another bot.';
          }, 60000);
          var statusId = requestId ? requestId.value : '';
          var pollStarted = Date.now();
          function fail(message) {
            clearTimeout(waitingTimer);
            note.textContent = message + ' Check your bot list before creating another bot.';
            note.setAttribute('role', 'alert');
            if (btn) btn.textContent = 'Creation needs attention';
            var link = document.createElement('a');
            link.href = '/portal';
            link.textContent = ' View bots';
            note.appendChild(link);
          }
          function receive(job) {
            if (job.id) statusId = job.id;
            if (job.status === 'succeeded' && job.redirect) {
              clearTimeout(waitingTimer);
              window.location.assign(job.redirect);
            } else if (job.status === 'failed') {
              fail(job.error || 'Provisioning failed.');
            } else if (job.status === 'running') {
              setTimeout(poll, 3000);
            } else {
              fail('Unexpected creation status.');
            }
          }
          function poll() {
            if (Date.now() - pollStarted > 30 * 60000) { fail('Status checking timed out.'); return; }
            fetch('/portal/register/status/' + encodeURIComponent(statusId), {
              headers: { Accept: 'application/json' }, cache: 'no-store',
              signal: AbortSignal.timeout(30000)
            }).then(async function(r){
              if (!r.ok) { fail('Creation status unavailable.'); return; }
              receive(await r.json());
            }).catch(function(){
              note.textContent = 'Connection interrupted. Rechecking creation status; do not submit again.';
              setTimeout(poll, 3000);
            });
          }
          fetch(f.action, {
            method: 'POST', body: new FormData(f),
            headers: { Accept: 'application/json', 'X-Twin-Registration': 'async' },
            signal: AbortSignal.timeout(60000)
          }).then(async function(r){
            if (!r.ok || !(r.headers.get('content-type') || '').includes('application/json')) {
              var ct = (r.headers.get('content-type') || '').toLowerCase();
              var message = 'Creation request was not accepted. Please check your sign-in.';
              if (ct.includes('application/json')) {
                try {
                  var payload = await r.json();
                  if (payload && typeof payload.error === 'string' && payload.error) message = payload.error;
                } catch (_) {}
              } else {
                var text = await r.text();
                var doc = new DOMParser().parseFromString(text, 'text/html');
                var error = doc.querySelector('.flash.error');
                if (error && error.textContent) message = error.textContent;
              }
              fail(message);
              if (r.status >= 400 && r.status < 500) {
                registrationBusy = false;
                f.removeAttribute('data-cf-confirmed');
                if (btn) {
                  btn.disabled = false;
                  btn.classList.remove('btn-loading');
                  btn.textContent = initialLabel;
                }
              }
              return;
            }
            receive(await r.json());
          }).catch(function(){
            note.textContent = 'Connection interrupted. Checking whether creation started; do not submit again.';
            poll();
          });
        });
      }
      attachSubmitFeedback('autoForm', 'Creating bot…');
  `;
}

/**
 * Icon picker. Per-form widget with three mutually-exclusive color sources:
 *
 *   - **preset** (default): a grid of curated Fluent Emoji thumbnails
 *     (96×96 PNG, fast load). Click one and we just write the slug into a
 *     hidden input — the server reads the pre-rendered 192×192 color PNG
 *     and 32×32 outline PNG from disk, ready-to-ship Teams icon sizes.
 *
 *   - **upload**: classic file inputs.
 *
 * Mutual exclusivity is enforced by disabling the *other* mode's submittable
 * inputs whenever the active mode changes — so even if the user fills both,
 * the inactive ones are not submitted and the server only ever sees one
 * source of icons.
 */
function iconWidget(
  scope: 'auto' | 'edit',
  presets: Array<{ slug: string; label: string; emoji: string; featured?: boolean; group?: string }>,
  options: {
    allowKeepCurrent?: boolean;
    initialMode?: 'keep' | 'preset' | 'upload';
    initialPresetSlug?: string | null;
  } = {},
): string {
  const allowKeep = options.allowKeepCurrent === true;
  const initialMode = options.initialMode ?? (allowKeep ? 'keep' : 'preset');
  const initialPreset = options.initialPresetSlug ?? '';
  const featured = presets.filter(p => p.featured);
  const featuredList = (featured.length ? featured : presets).slice(0, 8);
  const moreList = presets.filter(p => !featuredList.includes(p));

  // Distinct Fluent categories present in the "more" set, for the filter <select>.
  const groups = Array.from(
    new Set(moreList.map((p) => p.group).filter((g): g is string => Boolean(g))),
  ).sort((a, b) => a.localeCompare(b));

  const thumb = (p: { slug: string; label: string; group?: string }): string => html`
          <button type="button" class="preset-thumb" data-slug="${esc(p.slug)}" data-label="${esc(p.label.toLowerCase())}" data-group="${esc(p.group ?? '')}" title="${esc(p.label)}">
            <img src="/portal/preset-icons/${esc(p.slug)}/color-thumb.png" alt="${esc(p.label)}" width="56" height="56" loading="lazy">
          </button>`;

  const grid = presets.length === 0
    ? html`<p class="muted">No preset icons are available right now.</p>`
    : html`<div class="preset-grid">
        ${featuredList.map(thumb).join('')}
      </div>`;

  const groupSelect = groups.length === 0 ? '' : html`
          <select class="preset-group" aria-label="Filter by category">
            <option value="">All categories</option>
            ${groups.map((g) => html`<option value="${esc(g)}">${esc(g)}</option>`).join('')}
          </select>`;

  const moreBlock = moreList.length === 0 ? '' : html`
      <div class="preset-more">
        <button type="button" class="preset-more-toggle btn btn-neutral" aria-expanded="false">More icons</button>
        <div class="preset-more-body" hidden>
          <div class="preset-filters">
            <input type="search" class="preset-search" placeholder="Search ${moreList.length} icons…" autocomplete="off">
            ${groupSelect}
          </div>
          <div class="preset-grid preset-grid-more">
            ${moreList.map(thumb).join('')}
          </div>
          <p class="muted preset-search-empty" hidden style="font-size:12px;">No icons match your search.</p>
        </div>
      </div>`;

  return html`
    <div class="icon-section" data-scope="${scope}" data-initial-mode="${esc(initialMode)}" data-initial-preset="${esc(initialPreset)}">
      <h3>Bot icon</h3>

      <div class="icon-mode-toggle">
        ${allowKeep ? html`<label><input type="radio" name="iconMode-${scope}" value="keep"${initialMode === 'keep' ? ' checked' : ''}> Keep current icons</label>` : ''}
        <label><input type="radio" name="iconMode-${scope}" value="preset"${initialMode === 'preset' ? ' checked' : ''}> Pick a preset</label>
        <label><input type="radio" name="iconMode-${scope}" value="upload"${initialMode === 'upload' ? ' checked' : ''}> Upload your own</label>
      </div>

      <div class="preset-pane"${initialMode === 'preset' ? '' : ' hidden'}>
        ${grid}
        ${moreBlock}
        <div class="preset-preview">
          <span class="muted preset-selected-label">—</span>
          <span class="preset-preview-imgs">
            <span style="display:inline-block; border:1px solid #ddd; padding:4px; border-radius:6px; background:#fff;" title="Teams color icon (192×192)"><img class="iconColorPreview" width="48" height="48" alt="color preview"></span>
            <span style="display:inline-block; border:1px solid #ddd; padding:4px; border-radius:6px; background:#333;" title="Teams outline icon (32×32)"><img class="iconOutlinePreview" width="32" height="32" alt="outline preview"></span>
          </span>
        </div>
      </div>

      <div class="upload-pane"${initialMode === 'upload' ? '' : ' hidden'}>
        <label>Color image${allowKeep ? ' (optional — leave empty to keep current)' : ''}<input type="file" name="iconColor" accept="image/png,image/jpeg,image/webp"${initialMode === 'upload' ? '' : ' disabled'}></label>
        <img class="uploadColorPreview" width="64" height="64" alt="Selected color image preview" hidden style="margin-top:8px; object-fit:cover; border:1px solid #ddd; border-radius:6px;">
      </div>
      <div class="outline-pane"${initialMode === 'upload' ? '' : ' hidden'}>
        <label style="margin-top: 8px;">Outline image (optional; white mark on transparent background)<input type="file" name="iconOutline" accept="image/png,image/webp"${initialMode === 'upload' ? '' : ' disabled'}></label>
        <img class="uploadOutlinePreview" width="48" height="48" alt="Selected outline image preview" hidden style="margin-top:8px; object-fit:cover; background:#333; border:1px solid #ddd; border-radius:6px;">
        <p class="muted" style="font-size:12px; margin-top:8px;">PNG, JPEG, or WebP; up to ${Math.floor(TEAMS_ICON_UPLOAD_MAX_BYTES / 1024 / 1024)} MiB, ${TEAMS_ICON_MAX_DIMENSION.toLocaleString('en-US')} px per side, and ${TEAMS_ICON_MAX_PIXELS.toLocaleString('en-US')} pixels each. Twin auto-orients, center-crops to a square, resizes, strips metadata, and saves a Teams-ready PNG. Transparent pixels are preserved; the outline must include transparency.${allowKeep ? ' Leave either image empty to keep its current icon.' : ' Leave Outline empty to use the default Twin favicon mark.'}</p>
      </div>

      <input type="hidden" class="presetSlug" name="presetSlug" value="${esc(initialPreset)}"${initialMode === 'preset' ? '' : ' disabled'}>
    </div>`;
}

export function renderBotEditForm(opts: {
  session: PortalSession;
  workspace?: OwnerWorkspace;
  bot: BotRecord;
  role: UserRole;
  isAdmin: boolean;
  presets: Array<{ slug: string; label: string; emoji: string; featured?: boolean; group?: string }>;
  error?: string;
  formValues?: {
    displayName?: string;
    iconMode?: 'keep' | 'preset' | 'upload';
    presetSlug?: string;
  };
}): string {
  const { session, bot, role, isAdmin: admin, presets, error, formValues = {} } = opts;
  const initialDisplayName = formValues.displayName ?? bot.displayName;
  const initialMode = formValues.iconMode ?? 'keep';
  const initialPresetSlug = formValues.presetSlug ?? bot.presetSlug ?? '';
  const detailHref = `/portal/bots/${encodeURIComponent(bot.botAppId)}`;
  const colorUrl = `${detailHref}/icon/color`;
  const outlineUrl = `${detailHref}/icon/outline`;

  const body = html`
    <div id="editBotError" class="flash error" role="alert"${error ? '' : ' hidden'}>${error ? esc(error) : ''}</div>
    <div class="bot-editor">
      <form id="editBotForm" method="POST" action="${esc(detailHref)}/edit" enctype="multipart/form-data">
        <noscript><p role="alert">Enable JavaScript to submit uploads with a session-bound request token.</p></noscript>
        <input type="hidden" name="revision" value="${esc(bot.revision)}">
        <div class="bot-hero">${ownerIcon(bot)}
          <div><h2>Edit bot</h2><a class="muted" data-bot-link href="${esc(detailHref)}">${esc(bot.displayName)}</a></div>
          <div class="form-actions"><a class="btn btn-neutral" data-bot-link href="${esc(detailHref)}">Cancel</a><button type="submit">Save changes</button></div>
        </div>
        <div class="bot-surface">
        <div class="name-row">
          <div><label for="editDisplayName">Display name</label>
            <input type="text" id="editDisplayName" name="displayName" required maxlength="${BOT_DISPLAY_NAME_MAX_LENGTH}" value="${esc(initialDisplayName)}">
            <div class="help">Up to ${BOT_DISPLAY_NAME_MAX_LENGTH} characters</div>
          </div>
          <div class="teams-preview current-icons">
            <img src="${esc(colorUrl)}" width="48" height="48" alt="Current color icon">
            <img src="${esc(outlineUrl)}" width="32" height="32" alt="Current outline icon">
            <span class="muted">Current icons</span>
          </div>
        </div>

        ${iconWidget('edit', presets, {
          allowKeepCurrent: true,
          initialMode,
          initialPresetSlug,
        })}

        <details class="provision"><summary>What changes when you save ${glyph('down')}</summary>
          <p>Saving updates your connected Twin and prepares an updated Teams app package.
            Your Bot App ID and conversation history stay the same.</p>
          <p>Teams may still show the old name for 24+ hours after updating.</p>
        </details>
        </div>
        <p class="help">After saving, update the app in Teams to show the new name and icons.</p>
      </form>
    </div>`;
  return shell(`Edit ${bot.displayName}`, session, body, {
    isAdmin: admin, role, botPage: { route: detailHref + '/edit', workspace: opts.workspace, showNetwork: !!opts.workspace?.showNetwork },
  });
}

function editScript(): string {
  return `
      var f = document.getElementById('editBotForm');
      var errBox = document.getElementById('editBotError');
      var busy = false;
      function showError(message) {
        if (!errBox) return;
        errBox.textContent = message;
        errBox.hidden = false;
      }
      if (f) {
        f.addEventListener('submit', function(event){
          event.preventDefault();
          if (busy) return;
          busy = true;
          if (errBox) errBox.hidden = true;
          var btn = f.querySelector('button[type=submit]');
          var initialLabel = btn && btn.textContent ? btn.textContent : 'Save changes';
          var resetBtn = function(){
            busy = false;
            if (btn) {
              btn.disabled = false;
              btn.classList.remove('btn-loading');
              btn.textContent = initialLabel;
            }
          };
          if (btn) {
            btn.disabled = true;
            btn.classList.add('btn-loading');
            btn.textContent = 'Saving changes…';
          }
          fetch(f.action, {
            method: 'POST',
            headers: { Accept: 'application/json' },
            body: new FormData(f),
          }).then(async function(r){
            var data = null;
            try { data = await r.json(); } catch {}
            if (r.ok && data && typeof data.redirect === 'string' && data.redirect.indexOf('/portal/') === 0) {
              location.href = data.redirect;
              return;
            }
            if (data && typeof data.revision === 'string') {
              var revInput = f.querySelector('input[name=revision]');
              if (revInput) revInput.value = data.revision;
            }
            showError((data && data.error) || 'Could not save changes. Please try again.');
            resetBtn();
          }).catch(function(){
            showError('Connection interrupted while saving changes. Reload the page before retrying.');
            resetBtn();
          });
        });
      }
  `;
}

export function renderBotDetail(opts: {
  session: PortalSession;
  workspace?: OwnerWorkspace;
  bot: BotRecord;
  isOwner: boolean;
  presenceNotificationsGloballyEnabled?: boolean;
  canDeprovision: boolean;
  isAdmin: boolean;
  role: UserRole;
  connection: FleetConnectionInfo | null;
  publicBaseUrl?: string;
  azureResourceGroup?: string;
  latestAgentVersion?: string | null;
  latestPreviewVersion?: string | null;
  appearanceUpdated?: boolean;
  flash?: { type: 'ok' | 'error'; msg: string };
}): string {
  const { session, bot, isOwner, canDeprovision, isAdmin: admin, role, connection, publicBaseUrl, azureResourceGroup, latestAgentVersion = null, latestPreviewVersion = null, appearanceUpdated = false, flash } = opts;
  const flashBlock = flash
    ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>`
    : '';

  const canEdit = (isOwner || admin) && (bot.status === 'active' || bot.status === 'disabled');

  const { hero, connectionBlock, teamsBlock, identityBlock } = renderInfoCard({
    bot,
    connection,
    latestAgentVersion,
    latestPreviewVersion,
    canEdit,
    appearanceUpdated,
    azureResourceGroup,
    showVersion: isOwner || admin,
    showPackage: isOwner,
    isAdmin: admin,
  });

  const showAdminCard = admin || canDeprovision || isOwner;
  const presence = isOwner || admin;
  const presenceAttrs = presence ? html`data-presence-panel
        data-bot-name="${esc(bot.displayName)}"
        data-preference-url="/portal/bots/${esc(bot.botAppId)}/presence-notifications"
        data-history-url="/portal/bots/${esc(bot.botAppId)}/presence-events"
        data-revision="${esc(bot.revision)}" data-can-edit="${isOwner}" data-admin-enabled="${!!opts.presenceNotificationsGloballyEnabled}"` : '';
  const settings = showAdminCard || canEdit ? html`<section class="bot-section"><h3>Bot settings</h3><div class="bot-surface">
      ${canEdit ? html`<a class="bot-action" data-bot-link href="/portal/bots/${esc(bot.botAppId)}/edit">${glyph('edit')}Edit name &amp; icons ${glyph('right')}</a>` : ''}
      ${presence ? html`<div class="bot-action preference">
        ${glyph('bell')}
        ${presenceBell(bot, isOwner, !!opts.presenceNotificationsGloballyEnabled, 'presenceNotificationsHelp presenceDisabledHint')}
        <div><b>Online/offline notifications</b>
          <p id="presenceNotificationsHelp" class="sr-only">Add this bot to your personal chat to receive notifications.</p>
          <p id="presenceDisabledHint" data-presence-disabled${opts.presenceNotificationsGloballyEnabled ? ' hidden' : ''}>Disabled by administrator.</p>
          <p role="status" aria-live="polite" data-presence-save-status></p>
        </div>
      </div>` : ''}
      ${showAdminCard ? html`<details id="management">
      <summary class="bot-action">${glyph('controls')}Manage bot <small>Availability &amp; history</small>${glyph('right')}</summary>
      ${admin && connection?.ownerUpn ? html`<div class="bot-action">${glyph('shield')}Agent signed in as<small>${esc(connection.ownerUpn)}</small></div>` : ''}
      ${presence ? html`<div class="bot-action history">
        ${glyph('history')}<div><b>Connection history</b>
          <div class="presence-history" role="region" aria-label="Online/offline history (local time with UTC offset)" tabindex="0">
            <ul data-presence-events aria-label="Confirmed transitions"></ul>
          </div>
          <p role="status" aria-live="polite" data-presence-history-status>Loading…</p>
          <button type="button" class="btn-neutral" data-presence-more hidden>Load more</button>
          <noscript>Enable JavaScript to view history and change notifications.</noscript>
        </div>
      </div>` : ''}
        <div class="bot-action">${glyph('power')}
          <div><b>Availability</b> ${availabilityHtml(bot)}</div>
          ${isOwner && (bot.status === 'active' || bot.status === 'disabled') ? html`<form class="inline-form" data-presence-availability method="POST" action="/portal/bots/${esc(bot.botAppId)}/${bot.status === 'active' ? 'disable' : 'enable'}">
            ${csrfInput(session.csrfToken)}
            <input type="hidden" name="revision" value="${esc(bot.revision)}">
            <button type="submit" class="${bot.status === 'active' ? 'btn-warn' : ''}">${bot.status === 'active' ? 'Disable bot' : 'Enable bot'}</button>
          </form>` : ''}
        </div>
        ${admin && connection?.connected ? html`<div class="bot-action">${glyph('network')}
          <div><b>Connected machine</b><p>Disconnect the owner's machine from the relay. It can reconnect.</p></div>
          <form class="inline-form" method="POST" action="/portal/bots/${esc(bot.botAppId)}/kick" data-confirm="Force-disconnect the machine?">
            ${csrfInput(session.csrfToken)}
            <button type="submit" class="btn-neutral">Kick machine</button>
          </form>
        </div>` : ''}
        ${canDeprovision ? html`<div class="bot-action">${glyph('trash')}
          <div><b>Retire bot</b><p>Check Teams installations before permanently removing this bot.</p></div>
          <a class="btn btn-neutral" href="/portal/bots/${esc(bot.botAppId)}/retire">Review cleanup</a>
        </div>` : ''}
      </details>` : ''}
    </div></section>` : '';

  const setupCard = isOwner ? renderSetupCard({
    bot,
    expanded: flash?.type === 'ok' && !connection?.connected && !connection?.lastSeenAt,
    publicBaseUrl,
  }) : '';
  const aboutCard = html`<details class="bot-privacy" id="privacy">
    <summary>Privacy &amp; risk</summary>
    <p>This bot runs on ${esc(bot.ownerDisplayName)}’s computer with the owner’s local access and signed-in Azure and GitHub sessions.
      The relay routes messages. It doesn’t host the model, prompts or conversation memory.</p>
    <p><b>Everyone in the chat can prompt the bot and see its replies.</b> Use trusted chats and never paste secrets.
      Owner-only actions require verified identity.</p>
    <p><a href="/portal/guides/security-and-privacy">Security &amp; privacy</a></p>
  </details>`;

  const body = flashBlock + html`<div class="bot-overview">${hero}${identityBlock}</div>
    <div class="bot-detail" ${presenceAttrs}>
    ${connectionBlock}${teamsBlock}${settings}
    <div class="bot-resources">${setupCard}${aboutCard}<a href="/portal/guides/troubleshooting">Troubleshooting</a></div>
    </div>${presence ? PRESENCE_TOAST_HTML : ''}`;
  return shell(bot.displayName, session, body, { isAdmin: admin, role,
    botPage: { route: `/portal/bots/${bot.botAppId}`, workspace: opts.workspace, showNetwork: !!opts.workspace?.showNetwork } });
}

export interface PeerMembershipView {
  scopeId: string;
  displayName?: string;
  displayNameOverride?: string;
  observedDisplayName?: string;
  kind: 'group-chat' | 'channel' | 'unknown';
  teamsUrl?: string;
  reportedAt: string;
  current: boolean;
}

function renderInfoCard(opts: {
  bot: BotRecord;
  connection: FleetConnectionInfo | null;
  latestAgentVersion: string | null;
  latestPreviewVersion: string | null;
  canEdit: boolean;
  appearanceUpdated: boolean;
  azureResourceGroup?: string;
  showVersion: boolean;
  showPackage: boolean;
  isAdmin?: boolean;
}) {
  const { bot, connection, latestAgentVersion, latestPreviewVersion, canEdit, appearanceUpdated, azureResourceGroup, showVersion, showPackage, isAdmin = false } = opts;
  const running = connection?.agentVersion ?? null;
  const online = connection?.connected === true;
  const everSeen = online || !!connection?.lastSeenAt;
  const versionStatus = classifyAgentVersion(running, latestAgentVersion, latestPreviewVersion);
  const updateAvailable = versionStatus.kind === 'update_available';
  // An agent that never reported a version predates version-reporting, so if a
  // bundle is published it is by definition older — recommend an update too.
  const oldUnversioned = !running && !!latestAgentVersion && everSeen;

  const stamp = online ? connection?.connectedSince : connection?.lastSeenAt;
  const lastOnline = stamp ? html`<span class="sr-only">${online ? 'since' : 'last seen'} ${fmtDateUtc(stamp, 19)}</span>
    <span title="${esc(new Date(stamp).toUTCString())}">${esc(humanizeAge(Date.now() - stamp))}${online ? '' : ' ago'}</span>` : online ? '—' : 'Never';

  let runningCell: string;
  switch (versionStatus.kind) {
    case 'update_available':
      runningCell = html`<code>v${esc(versionStatus.running)}</code> <span class="badge offline" title="a newer bundle is published">update available</span>`;
      break;
    case 'up_to_date':
      runningCell = html`<code>v${esc(versionStatus.running)}</code> <span class="badge online" title="matches the latest published bundle">up to date</span>`;
      break;
    case 'preview_current':
      runningCell = html`<code>v${esc(versionStatus.running)}</code> <span class="badge preview" title="matches the latest published Preview bundle">Preview</span>`;
      break;
    case 'preview_outdated':
      runningCell = html`<code>v${esc(versionStatus.running)}</code> <span class="badge preview" title="Preview version — newer Preview v${esc(versionStatus.preview)} is available">Preview</span>`;
      break;
    case 'ahead_of_stable':
      runningCell = html`<code>v${esc(versionStatus.running)}</code> <span class="badge preview" title="newer than the latest published Stable bundle">Preview</span>`;
      break;
    case 'unknown_latest':
      runningCell = html`<code>v${esc(versionStatus.running)}</code>`;
      break;
    case 'unreported':
      runningCell = html`<span class="muted" title="agent is on an older build that doesn't report its version, or has never connected">unknown</span>${oldUnversioned ? html` <span class="badge offline" title="predates version-reporting, so older than the published bundle">old build · update recommended</span>` : ''}`;
      break;
  }

  const howToUpdate = html`<a href="/portal/guides/troubleshooting">details</a>`;

  let updateBlock: string;
  if (!showVersion) {
    updateBlock = '';
  } else if (updateAvailable) {
    updateBlock = html`<div class="flash warn" style="display:block; margin-top:12px;">
      <b>⬆ Update available — v${esc(running!)} → v${esc(latestAgentVersion!)}.</b>
      Upgrade from source (<code>git pull --ff-only &amp;&amp; npm run setup</code>) or from a shared <code>.zip</code> (<code>node dist/index.js upgrade --from &lt;zip&gt;</code>). ${howToUpdate}
    </div>`;
  } else if (oldUnversioned) {
    updateBlock = html`<div class="flash warn" style="display:block; margin-top:12px;">
      <b>⬆ Update recommended.</b> This agent predates version-reporting
      (latest is <code>v${esc(latestAgentVersion!)}</code>). Upgrade from source (<code>git pull --ff-only &amp;&amp; npm run setup</code>) or from a shared <code>.zip</code> (<code>node dist/index.js upgrade --from &lt;zip&gt;</code>). ${howToUpdate}
    </div>`;
  } else if (versionStatus.kind === 'preview_outdated') {
    updateBlock = html`<p class="help" style="margin-top:10px;">
      Newer Preview version <code>v${esc(versionStatus.preview)}</code> is available. Upgrade from source (<code>git pull --ff-only &amp;&amp; npm run setup</code>) or from a shared <code>.zip</code> (<code>node dist/index.js upgrade --from &lt;zip&gt;</code>).
    </p>`;
  } else if (versionStatus.kind === 'preview_current') {
    updateBlock = html`<p class="help" style="margin-top:10px;">${online
      ? 'This agent is running the latest published Preview bundle.'
      : 'Last reported version matches the latest published Preview bundle.'}</p>`;
  } else if (versionStatus.kind === 'ahead_of_stable') {
    updateBlock = html`<p class="help" style="margin-top:10px;">${online ? 'This agent is running a version' : 'The last reported version is'} newer than the latest published Stable bundle (<code>v${esc(versionStatus.stable)}</code>).</p>`;
  } else {
    let okMsg: string;
    if (running && latestAgentVersion && versionStatus.kind === 'up_to_date') {
      okMsg = online
        ? 'This agent is running the latest published bundle.'
        : 'Last reported version matches the latest published bundle.';
    } else if (running && latestAgentVersion) {
      okMsg = 'Reported version could not be compared with the latest published bundle.';
    } else if (running) {
      okMsg = 'Latest published version is unavailable right now, so the portal can\'t check for updates.';
    } else if (!everSeen) {
      okMsg = 'This bot has never connected, so no agent version has been reported yet.';
    } else {
      okMsg = 'The last connected agent did not report a version (likely an older build).';
    }
    updateBlock = html`<p class="help" style="margin-top:10px;">${okMsg}</p>`;
  }

  const provisioningResourceGroup = azureResourceGroup || process.env.TWIN_AZURE_RESOURCE_GROUP || 'the configured Azure resource group';
  const pill = bot.provisioningMode === 'manual'
    ? html`<span class="pill" title="Caller provisioned the Azure resources. Deprovision only removes the registry row.">manually connected</span>`
    : html`<span class="pill pill-ok" title="Portal provisioned UAMI + Azure Bot + Teams channel in ${esc(provisioningResourceGroup)}.">auto-provisioned</span>`;

  const previewRowHint = latestAgentVersion && latestPreviewVersion && compareAgentVersions(latestPreviewVersion, latestAgentVersion) === 1
    ? html` <span class="muted">· preview <code>v${esc(latestPreviewVersion)}</code></span>`
    : '';

  const zipHref = `/portal/bots/${esc(bot.botAppId)}/teams-zip`;
  const updatedPackageCallout = appearanceUpdated && (showPackage || canEdit) ? html`<div class="flash warn" style="display:block; margin-top:12px;">
      <b>Teams package update required.</b> Download the updated Teams package and upload or update this app in Teams (<em>Apps &rsaquo; Manage your apps &rsaquo; Upload an app</em>) for the Teams-visible name and icons to change.
      <p class="help" style="margin:6px 0 0;">Microsoft Teams clients cache bot names on message headers and existing 1:1 chats, so the old name can persist for 24+ hours after uploading. To refresh sooner, check Teams Web, clear the Teams desktop cache, or remove and re-add the app.</p>
      <div class="actions" style="margin-top:8px;">
        <a class="btn" href="${zipHref}" data-cf="cf-tpl-zip" data-cf-go="${zipHref}?confirmed=1">&darr; Download updated Teams package</a>${showPackage ? '' : zipRiskTemplate()}
      </div>
    </div>` : '';

  const hero = html`<div class="bot-hero">${ownerIcon(bot)}
    <div><h2>${esc(bot.displayName)}</h2><span class="muted">${availabilityHtml(bot)} &nbsp; · &nbsp; Created ${fmtDateUtc(bot.createdAt, 'long')}</span></div>
  </div>`;
  const connectionBlock = showVersion ? html`<section class="bot-surface" aria-label="Connection &amp; runtime">
    <div class="bot-state"><div>${agentLabel(connection ?? undefined)}
      <p>${online ? 'Connected and ready. Manage conversations in local Console at http://127.0.0.1:7321.' : everSeen ? 'Disconnected from your computer.' : 'Not connected yet.'}</p></div>
      ${!online && showPackage ? `<a class="setup-link" href="#connection-setup">${everSeen ? 'Setup guide' : 'Set up'} ${glyph('right')}</a>` : ''}
    </div>
    ${everSeen ? html`<div class="runtime">
      <div>${online ? 'Hosting machine' : 'Last reported machine'}<strong><span class="sr-only">${hostingMachineIcon(online)}</span>${esc(connection?.machineName || 'Not reported by client')}</strong></div>
      <div>Agent version<strong>${runningCell}</strong></div>
      <div>${online ? 'Uptime' : 'Last seen'}<strong>${lastOnline}</strong></div>
    </div>` : ''}
  </section>` : '';
  const teamsBlock = html`${updatedPackageCallout}${showPackage ? html`<section class="bot-section"><h3>Microsoft Teams</h3><div class="bot-surface">
    <a class="bot-action" href="${zipHref}" data-cf="cf-tpl-zip" data-cf-go="${zipHref}?confirmed=1">${iconDownloadSvg()}Download Teams package<small>.zip</small></a>
  </div></section>` : ''}`;
  const showProvisioning = isAdmin || bot.provisioningMode === 'manual';
  const identityBlock = html`<details class="bot-section" id="bot-info">
    <summary class="btn btn-neutral">Bot info ${glyph('down')}</summary>
    <div class="bot-surface">
    <dl><dt>Owner</dt><dd>${esc(bot.ownerDisplayName)} <span class="muted">${esc(bot.ownerUpn)}</span></dd>
      <dt>Bot App ID</dt><dd>${esc(bot.botAppId)}</dd>
      <dt>Created</dt><dd>${fmtDateUtc(bot.createdAt, 19)}${showProvisioning ? html` &nbsp; · &nbsp; ${pill}` : ''}</dd>
      ${showVersion && !everSeen ? html`<dt>Hosting machine</dt><dd><span class="sr-only">${hostingMachineIcon(false)}</span>${esc(connection?.machineName || 'Not reported by client')}</dd>` : ''}
      ${showVersion && latestAgentVersion ? html`<dt>Latest release</dt><dd>v${esc(latestAgentVersion)}${previewRowHint}</dd>` : ''}
    </dl>
    ${showVersion ? updateBlock : ''}
    </div></details>`;
  return { hero, connectionBlock, teamsBlock, identityBlock };
}

function renderSetupCard(opts: { bot: BotRecord; expanded: boolean; publicBaseUrl?: string }): string {
  const { bot, expanded } = opts;
  const relayUrl = (opts.publicBaseUrl ?? process.env.TWIN_PUBLIC_BASE_URL ?? '').trim().replace(/\/+$/, '') || '<your-relay-url>';
  const zipHref = `/portal/bots/${esc(bot.botAppId)}/teams-zip`;
  // `twin start` prefers 7321 and floats up if it's taken; show the default.
  const defaultPort = '7321';
  const localUrl = `http://127.0.0.1:${defaultPort}/`;

  return html`<details class="card" id="connection-setup"${expanded ? ' open' : ''}>
    <summary><b>Connection setup &amp; repair</b></summary>
    <p class="muted" style="margin-top:-4px;">
      Set up this bot on a machine for the first time, or repeat the relevant step
      to repair an interrupted connection. Twin runs on your machine; this portal is the Teams bridge.
    </p>

    <ol class="steps portal-steps">
      <li>
        <b>Clone and build the local TwinX client from source</b> (Node.js 24+, one-time per machine):
        <div class="os-toggle">
          <input type="radio" name="os" id="os-win" checked>
          <input type="radio" name="os" id="os-mac">
          <div class="os-tabs">
            <label for="os-win">Windows</label>
            <label for="os-mac">macOS / Linux</label>
          </div>
          <div class="os-pane os-win-pane">
            <p class="help" style="margin:4px 0;">Run in PowerShell (targets <code>${esc(relayUrl)}</code> after zip onboarding):</p>
<pre>git clone https://github.com/microsoft/TwinX.git
cd TwinX\\twin-main
npm run setup
node dist/index.js start</pre>
          </div>
          <div class="os-pane os-mac-pane">
            <p class="help" style="margin:4px 0;">Run in Terminal (targets <code>${esc(relayUrl)}</code> after zip onboarding):</p>
<pre>git clone https://github.com/microsoft/TwinX.git
cd TwinX/twin-main
npm run setup
node dist/index.js start</pre>
          </div>
        </div>
        <p class="help" style="margin-top:6px;">
          To upgrade later from source, run <code>git pull --ff-only &amp;&amp; npm run setup</code>. To upgrade offline from a client <code>.zip</code> built by your organization (<code>npm run pack:client</code>), run <code>node dist/index.js upgrade --from &lt;path-to-zip&gt;</code>.
        </p>
      </li>

      <li>
        <b>Download the Teams package &amp; onboarding bundle for <code>${esc(bot.displayName)}</code></b>
        <div class="actions" style="margin: 8px 0;">
          <a class="btn" href="${zipHref}" data-cf="cf-tpl-zip" data-cf-go="${zipHref}?confirmed=1">⬇ Download zip</a>${zipRiskTemplate()}
        </div>
        <p class="help">
          Use this package both to import into the Local Console (step 3) and to upload your bot app into Microsoft Teams (step 4).
        </p>
      </li>

      <li>
        <b>Start the local client and complete the 4-step Console checklist for <code>${esc(bot.displayName)}</code></b>:
<pre>node dist/index.js start</pre>
        <p class="help" style="margin-top:8px;">
          Open your local console at <a href="${esc(localUrl)}" target="_blank" rel="noopener">${esc(localUrl)}</a>,
          import the zip from step 2, sign in with Microsoft Entra (Windows WAM or browser loopback PKCE),
          and verify that local Copilot CLI shows <b>Ready</b>.
        </p>
        <details style="margin-top:8px;">
          <summary class="muted">No browser on that machine? Configure by hand (advanced)</summary>
          <p class="help" style="margin-top:8px;">
            Save this JSON as <code>config.json</code> in this bot's data directory
            (<code>%USERPROFILE%\\.twin\\data\\${esc(bot.botAppId)}\\</code>) before running
            <code>node dist/index.js start</code>.
          </p>
          <pre style="margin-top:8px;">${esc(JSON.stringify(localTwinConfig(bot, relayUrl), null, 2))}</pre>
        </details>
      </li>

      <li>${renderAddToTeamsGuide()}</li>

      <li>
        <b>Start chatting and manage your agent</b> — send a message to <code>${esc(bot.displayName)}</code> in Teams, and manage conversations, schedules, and access at <code>http://127.0.0.1:${defaultPort}</code> (or the port printed by <code>twin start</code>).
      </li>
    </ol>

    <p class="help" style="margin-top: 16px;">
      Messaged the bot in Teams and got no reply, or stuck on install/start/sign-in?
      See the <a href="/portal/guides/troubleshooting">Troubleshooting guide</a>.
    </p>
  </details>`;
}


function localTwinConfig(bot: BotRecord, relayUrl?: string): unknown {
  const resolvedRelay = (relayUrl ?? process.env.TWIN_PUBLIC_BASE_URL ?? '').trim().replace(/\/+$/, '') || '<your-relay-url>';
  return {
    twin: {
      botAppId: bot.botAppId,
      // For multi-bot relay laptops connect with bearer AAD tokens scoped to
      // the shared app reg; the relay maps the WS connection back to this
      // ownerOid → bot at connect time.
      relayWsUrl: resolvedRelay,
    },
  };
}

export function renderErrorPage(opts: { session: PortalSession | null; status: number; message: string; role?: UserRole; isAdmin?: boolean }): string {
  const { session, status, message, role, isAdmin: admin } = opts;
  const sess: PortalSession = session ?? { oid: '', upn: '', name: 'guest', exp: 0 };
  return shell(`Error ${status}`, sess, html`
    <div class="card">
      <h2>Error ${status}</h2>
      <p>${esc(message)}</p>
      <a class="btn btn-neutral" href="/portal">Back</a>
    </div>
  `, { isAdmin: admin, role });
}

/**
 * Standalone access-denied page (e.g. user tried to /register without being on
 * the creator allowlist). Distinct from renderErrorPage so we can show the
 * user's own UPN + OID for easy copy-paste to the admin.
 */
export function renderAccessDenied(opts: {
  session: PortalSession;
  title: string;
  reason: string;
  oid: string;
  upn: string;
  role?: UserRole;
}): string {
  const { session, title, reason, oid, upn, role } = opts;
  const contacts = adminContactsHtml();
  return shell(title, session, html`
    <div class="card">
      <h2>🚫 ${esc(title)}</h2>
      <p>${esc(reason)}</p>
      ${contacts ? `<p class="muted">Ping an admin to get added: ${contacts}</p>` : ''}
      <p class="muted">Share <b>either</b> of these with your admin:</p>
      <pre>email: ${esc(upn)}
oid:   ${esc(oid)}</pre>
      <a class="btn btn-neutral" href="/portal">Back to portal</a>
    </div>
  `, { role });
}

/**
 * Admin-only settings page. Currently exposes the creator allowlist as a
 * textarea — one entry per line. Entries can be:
 *   - work email (`user@contoso.com`)
 *   - domain wildcard (`*@contoso.com`)
 *   - AAD object id (uuid)
 * Saves to the JSON-backed settings file; changes apply immediately to
 * subsequent requests (no restart).
 */
/** Admin · Creators tab — just the creator allowlist textarea. */
export function renderAdminCreators(opts: {
  session: PortalSession;
  showNetwork?: boolean;
  allowedCreators: readonly string[];
  networkUsers?: readonly string[];
  flash?: { type: 'ok' | 'error'; msg: string };
}): string {
  const { session, allowedCreators, networkUsers = [], flash } = opts;
  const flashBlock = flash
    ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>`
    : '';
  const creatorsValue = esc(allowedCreators.join('\n'));
  const networkUsersValue = esc(networkUsers.join('\n'));
  const body = renderAdminTabs('creators') + flashBlock + html`
    <div class="card">
      <h2>Quick-add creator(s)</h2>
      <p class="muted">Append one or more creators to the list below without editing the full textarea. Separate multiple with commas, spaces, or new lines. Duplicates are ignored; invalid entries are reported.</p>
      <form method="POST" action="/portal/admin/creators/add">
        ${csrfInput(session.csrfToken)}
        <label for="creators">New creator(s)</label>
        <input type="text" id="creators" name="creators" placeholder="alice@contoso.com, *@contoso.com, 11111111-1111-4111-8111-111111111111">
        <div class="help">
          Each is one of: <code>user@domain</code> · <code>*@domain</code> · <code>&lt;aad-oid&gt;</code>. Appended to the allowlist; existing entries are kept.
        </div>
        <div style="margin-top: 20px;">
          <button type="submit">+ Add creator(s)</button>
        </div>
      </form>
    </div>
    <div class="card">
      <h2>Creator allowlist</h2>
      <p class="muted">Who can register a new bot at <code>/portal/register</code>. Admins always pass. Hot-reloaded.</p>
      <form method="POST" action="/portal/admin/creators">
        ${csrfInput(session.csrfToken)}
        <label for="allowedCreators">Entries (one per line)</label>
        <textarea id="allowedCreators" name="allowedCreators" rows="12" placeholder="alice@contoso.com&#10;*@contoso.com&#10;11111111-1111-4111-8111-111111111111" style="font-family: ui-monospace, SFMono-Regular, monospace; font-size: 13px;">${creatorsValue}</textarea>
        <div class="help">
          One of: <code>user@domain</code> · <code>*@domain</code> · <code>&lt;aad-oid&gt;</code>. Case-insensitive. Blanks/dupes stripped on save.
        </div>
        <div style="margin-top: 20px;"><button type="submit">Save Creator allowlist</button></div>
      </form>
    </div>
    <div class="card">
      <h2>Network eligibility allowlist</h2>
      <form method="POST" action="/portal/admin/creators">
        ${csrfInput(session.csrfToken)}
        <p class="muted">Who can see and use the Twin Peer Network portal. Saving auto-enables Peer reception once for all existing bots owned by matching users; new bots start enabled. A later owner opt-out is preserved. Admin status grants no bypass, and matching this list grants no admin role.</p>
        <label for="networkUsers">Entries (one per line)</label>
        <textarea id="networkUsers" name="networkUsers" rows="8" placeholder="alice@contoso.com&#10;*@contoso.com&#10;11111111-1111-4111-8111-111111111111" style="font-family: ui-monospace, SFMono-Regular, monospace; font-size: 13px;">${networkUsersValue}</textarea>
        <div style="margin-top: 20px;">
          <button type="submit">Save Network allowlist</button>
        </div>
      </form>
    </div>
  `;
  return shell('Admin · Creators', session, body, { isAdmin: true, role: 'admin', showNetwork: opts.showNetwork });
}

/** Admin · Admins tab — DB-admin textarea + read-only env-admins block. */
export function renderAdminAdmins(opts: {
  session: PortalSession;
  showNetwork?: boolean;
  dbAdmins: readonly string[];
  envAdmins: readonly string[];
  flash?: { type: 'ok' | 'error'; msg: string };
}): string {
  const { session, dbAdmins, envAdmins, flash } = opts;
  const flashBlock = flash
    ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>`
    : '';
  const dbAdminsValue = esc(dbAdmins.join('\n'));
  const envAdminsList = envAdmins.length === 0
    ? '<span class="muted">none</span>'
    : html`<ul style="margin: 0; padding-left: 18px;">${envAdmins.map((a) => html`<li><code>${esc(a)}</code></li>`).join('')}</ul>`;
  const body = renderAdminTabs('admins') + flashBlock + html`
    <div class="card">
      <h2>DB-admins (hot-reloadable)</h2>
      <p class="muted">Added on top of the env <code>TWIN_ADMINS</code> list below.</p>
      <form method="POST" action="/portal/admin/admins">
        ${csrfInput(session.csrfToken)}
        <label for="dbAdmins">Entries (one per line)</label>
        <textarea id="dbAdmins" name="dbAdmins" rows="8" placeholder="admin@contoso.com&#10;*@contoso.com&#10;11111111-..." style="font-family: ui-monospace, SFMono-Regular, monospace; font-size: 13px;">${dbAdminsValue}</textarea>
        <div style="margin-top: 20px;">
          <button type="submit">Save</button>
        </div>
      </form>
    </div>
    <div class="card">
      <h2>Env admins (read-only)</h2>
      <p class="muted">From <code>TWIN_ADMINS</code>. Restart to change.</p>
      ${envAdminsList}
    </div>
  `;
  return shell('Admin · Admins', session, body, { isAdmin: true, role: 'admin', showNetwork: opts.showNetwork });
}

/** Admin · Settings — durable controls shared by relay workers. */
export function renderAdminSettings(opts: {
  session: PortalSession;
  showNetwork?: boolean;
  botOfflineAutoReply: string;
  teamsManifestTemplate?: string;
  presenceNotificationsEnabled?: boolean;
  peerMessagesEnabled?: boolean;
  creatorSelfEnrollmentEnabled?: boolean;
  peerSelfEnrollmentEnabled?: boolean;
  peerMessageRateLimitEnabled?: boolean;
  peerMessageRateLimitPerHour?: number;
  connectorFallbackEnabled?: boolean;
  strongCspMode?: StrongCspMode;
  cspReportUri?: string;
  presenceRetention?: import('../registry/presence-history.js').PresenceRetention;
  revision: string;
  maxOfflineReplyLength: number;
  flash?: { type: 'ok' | 'error'; msg: string };
}): string {
  const {
    session, botOfflineAutoReply, revision, maxOfflineReplyLength, flash,
    presenceRetention = { retentionDays: 7, maxRecordsPerBot: 100 },
  } = opts;
  const flashBlock = flash
    ? html`<div class="flash ${flash.type}" role="status">${esc(flash.msg)}</div>`
    : '';
  const body = renderAdminTabs('settings') + flashBlock + html`
    <div class="card">
      <h2>Admin settings</h2>
      <details class="settings-row">
        <summary>Teams app manifest</summary>
        <p>Versioned templates with a JSON editor, highlighted comparisons and explicit activation.</p>
        <a class="btn" href="/portal/admin/manifest-templates">Manage manifest templates &#8599;</a>
        <p class="help">Templates have their own Save and Enable actions, separate from the settings below.</p>
      </details>
      <form method="POST" action="/portal/admin/settings">
        ${csrfInput(session.csrfToken)}
        <input type="hidden" name="revision" value="${esc(revision)}">
        <div class="settings-row">
          <h3>Self-service enrollment</h3>
          <input type="hidden" name="creatorSelfEnrollmentEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="creatorSelfEnrollmentEnabled" value="on"${opts.creatorSelfEnrollmentEnabled ? ' checked' : ''}> Let users become creators</label>
          <input type="hidden" name="peerSelfEnrollmentEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="peerSelfEnrollmentEnabled" value="on"${opts.peerSelfEnrollmentEnabled !== false ? ' checked' : ''}> Let creators join Peer Network</label>
          <p class="help">Applies to this Portal without a restart. Closing enrollment does not revoke existing access or disable Peer traffic.</p>
        </div>
        <div class="settings-row">
          <h3>Bot offline auto-reply</h3>
          <label for="botOfflineAutoReply">Reply text</label>
          <textarea id="botOfflineAutoReply" name="botOfflineAutoReply" rows="6" maxlength="${maxOfflineReplyLength}" aria-describedby="botOfflineAutoReplyHelp botOfflineAutoReplyCount">${esc(botOfflineAutoReply)}</textarea>
          <div id="botOfflineAutoReplyHelp" class="help">Plain message text. Use <code>{{twinName}}</code> once for the bot's display name; unknown or repeated placeholders remain literal.</div>
          <span id="botOfflineAutoReplyCount" class="help settings-count" aria-live="polite">${botOfflineAutoReply.length} / ${maxOfflineReplyLength} characters</span>
        </div>
        <div class="settings-row">
          <h3>Twin Peer messages</h3>
          <input type="hidden" name="peerMessagesEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="peerMessagesEnabled" value="on"${opts.peerMessagesEnabled ? ' checked' : ''}> Allow Peer message and task traffic</label>
          <p class="help">Off by default. Metadata, participation and directory management remain available.</p>
          <input type="hidden" name="peerMessageRateLimitEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="peerMessageRateLimitEnabled" value="on"${opts.peerMessageRateLimitEnabled !== false ? ' checked' : ''}> Limit Peer text forwarding</label>
          <label for="peerMessageRateLimitPerHour">Messages per bot per thread/chat per rolling hour</label>
          <input id="peerMessageRateLimitPerHour" name="peerMessageRateLimitPerHour" type="number" min="1" step="1" required value="${opts.peerMessageRateLimitPerHour ?? DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR}" aria-describedby="peerMessageRateLimitHelp">
          <p id="peerMessageRateLimitHelp" class="help">Rate limiting is on by default at 60/hour. Applies to every bot on this relay after Save, without a restart; the traffic switch above still takes precedence. Over-limit messages remain visible in Teams but do not trigger peers. Counters and notice suppression are memory-only and reset on relay restart.</p>
        </div>
        <div class="settings-row">
          <h3>Connector 401 fallback</h3>
          <input type="hidden" name="connectorFallbackEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="connectorFallbackEnabled" value="on"${opts.connectorFallbackEnabled ? ' checked' : ''}> Retry Connector 401 on alternate endpoints</label>
          <p class="help">Experimental, off by default. Applies to every bot on this relay immediately after Save, without a restart. Up to three alternate host/region attempts; only explicit 401 responses are retried. Turning this off stops subsequent attempts, not an HTTP request already in flight.</p>
        </div>
        <div class="settings-row">
          <h3>Strong CSP (M1 / M2 / M3)</h3>
          <p class="muted">Controls Script Nonces and Trusted Types on Portal, homepage, auth, and API responses. Applies without a restart.</p>
          <label><input type="radio" name="strongCspMode" value="off"${(opts.strongCspMode ?? 'off') === 'off' ? ' checked' : ''}> Off (baseline CSP)</label>
          <label><input type="radio" name="strongCspMode" value="report-only"${opts.strongCspMode === 'report-only' ? ' checked' : ''}> Report-Only (M1: Nonces + Trusted Types report-only)</label>
          <label><input type="radio" name="strongCspMode" value="enforce-nonce"${opts.strongCspMode === 'enforce-nonce' ? ' checked' : ''}> Enforce Script Nonces (M2: Nonces enforced, Trusted Types report-only)</label>
          <label><input type="radio" name="strongCspMode" value="enforce-all"${opts.strongCspMode === 'enforce-all' ? ' checked' : ''}> Enforce All (M2 + M3: Nonces + Trusted Types enforced)</label>
          <label for="cspReportUri">CSP report URI (optional, HTTPS)</label>
          <input id="cspReportUri" name="cspReportUri" type="url" maxlength="${CSP_REPORT_URI_MAX_LENGTH}" value="${esc(opts.cspReportUri ?? '')}" placeholder="https://csp-reports.contoso.example/report/<workload>">
          <p class="help">Optional CSP reporting endpoint appended as <code>report-uri</code> when Strong CSP is not Off. Leave blank to fall back to <code>TWIN_CSP_REPORT_URI</code> or omit reporting.</p>
        </div>
        <div class="settings-row">
          <h3>Presence notifications</h3>
          <input type="hidden" name="presenceNotificationsEnabled" value="off">
          <label class="settings-toggle"><input type="checkbox" name="presenceNotificationsEnabled" value="on"${opts.presenceNotificationsEnabled ? ' checked' : ''}> Allow bot online/offline notifications</label>
        </div>
        <div class="settings-row">
          <h3>Presence history retention</h3>
          <label for="presenceRetentionDays">Days (1–365)</label>
          <input id="presenceRetentionDays" name="presenceRetentionDays" type="number" min="1" max="365" step="1" required value="${presenceRetention.retentionDays}" aria-describedby="presenceRetentionHelp">
          <label for="presenceMaxRecordsPerBot">Maximum records per bot (1–10000)</label>
          <input id="presenceMaxRecordsPerBot" name="presenceMaxRecordsPerBot" type="number" min="1" max="10000" step="1" required value="${presenceRetention.maxRecordsPerBot}" aria-describedby="presenceRetentionHelp">
          <p id="presenceRetentionHelp" class="help">Both limits apply.</p>
        </div>
        <div style="margin-top: 20px;"><button type="submit">Save settings</button></div>
      </form>
    </div>
    <script>
      (function(){
        var field = document.getElementById('botOfflineAutoReply');
        var count = document.getElementById('botOfflineAutoReplyCount');
        if (!field || !count) return;
        function update(){ count.textContent = field.value.length + ' / ${maxOfflineReplyLength} characters'; }
        field.addEventListener('input', update);
        update();
      })();
    </script>
  `;
  return shell('Admin · Settings', session, body, { isAdmin: true, role: 'admin', showNetwork: opts.showNetwork });
}

// =========================================================================
// Admin-only "Users" page.
//
// Unions everyone the portal knows about into a single list:
//   - bot owners (from the registry) — concrete users with oid+upn+name
//   - admin allowlist entries (TWIN_ADMINS)
//   - creator allowlist entries (portal-settings.json)
// Concrete-string entries (email or oid) get folded into a matching bot
// owner row when possible; otherwise they show up as their own row (no
// bot, no display name — they haven't signed in / registered yet).
// Wildcard patterns (`*@domain`) are surfaced in a separate section since
// they don't correspond to a single identity.
// =========================================================================

/** One "concrete" user row in the admin users table. */
export interface UserListRow {
  oid: string | null;          // null when we only know the entry literal
  upn: string | null;          // null for entries with no @ that don't match an owner
  displayName: string | null;  // bot owner display name when known
  entryLiteral: string | null; // when admin/creator was added as a literal pattern
  roles: ('admin' | 'creator' | 'owner' | 'viewer')[];
  bot: BotRecord | null;       // their bot if any
  botCount: number;            // aggregate count from the one batched bot pass
  /** Sign-in tracking — when we've actually seen them sign in to the portal. */
  lastSeen?: number;
  signInCount?: number;
  hasSignIn?: boolean;
}

/** A wildcard pattern (no specific user). */
export interface UserPatternRow {
  pattern: string;              // e.g. "*@contoso.com"
  grants: ('admin' | 'creator')[];
}

export function renderUsersList(opts: {
  session: PortalSession;
  showNetwork?: boolean;
  rows: UserListRow[];
  patterns: UserPatternRow[];
  list: AdminListView;
  flash?: { type: 'ok' | 'error'; msg: string };
  botLimitOverrides?: readonly UserBotLimitRow[];
  defaultBotLimit?: number;
  botLimitsConfigurable?: boolean;
}): string {
  const {
    session,
    rows,
    patterns,
    list,
    flash,
    botLimitOverrides = [],
    defaultBotLimit = isTestEnvironment() ? 100 : 10,
    botLimitsConfigurable = true,
  } = opts;
  const flashBlock = flash ? html`<div class="flash ${flash.type}">${esc(flash.msg)}</div>` : '';

  const overrideByKey = new Map<string, UserBotLimitRow>();
  for (const ov of botLimitOverrides) {
    overrideByKey.set(`${ov.kind}:${ov.key}`, ov);
  }

  const roleBadge = (r: 'admin' | 'creator' | 'owner' | 'viewer'): string => {
    if (r === 'admin') return `<span class="badge role-admin">admin</span>`;
    if (r === 'creator') return `<span class="badge role-creator">creator</span>`;
    if (r === 'owner') return `<span class="badge active">owner</span>`;
    return `<span class="badge">viewer</span>`;
  };

  const fmtLastSeen = (ms?: number): string => {
    if (typeof ms !== 'number' || !Number.isFinite(ms) || ms <= 0) {
      return '<span class="muted">never</span>';
    }
    return fmtDateUtc(ms, 19);
  };

  const renderBotLimitCell = (r: UserListRow): string => {
    const oidParsed = tryNormalizeUserBotLimitKey(r.oid);
    const upnParsed = tryNormalizeUserBotLimitKey(r.upn);
    const oidKey = oidParsed?.kind === 'oid' ? oidParsed.key : null;
    const upnKey = upnParsed?.kind === 'upn' ? upnParsed.key : null;
    const oidOverride = oidKey ? overrideByKey.get(`oid:${oidKey}`) ?? null : null;
    const upnOverride = upnKey ? overrideByKey.get(`upn:${upnKey}`) ?? null : null;
    const active = oidOverride ?? upnOverride;
    const saveKey = oidKey ?? upnKey;
    const userLabel = r.displayName ?? r.upn ?? r.oid ?? 'user';

    if (!botLimitsConfigurable || !saveKey) {
      return active
        ? html`<span>${active.limit}</span> <span class="muted">(override)</span>`
        : html`<span class="muted">${defaultBotLimit} (default)</span>`;
    }

    const supersedeInput = oidKey && upnOverride
      ? html`<input type="hidden" name="supersedeUpn" value="${esc(upnOverride.key)}">`
      : '';
    const clearKey = active ? active.key : saveKey;
    const alsoClearInput = oidOverride && upnOverride
      ? html`<input type="hidden" name="alsoClearUpn" value="${esc(upnOverride.key)}">`
      : '';
    const statusHint = active
      ? (active.limit === 0
        ? '<span class="badge disabled">blocked</span>'
        : (active.kind === 'upn' && oidKey ? '<span class="muted" title="Matched by UPN; saving switches to OID">via email</span>' : ''))
      : '';

    return html`<div class="bot-limit-cell">
      <form method="POST" action="/portal/admin/users/bot-limit" class="inline-form">
        ${csrfInput(session.csrfToken)}
        <input type="hidden" name="action" value="set">
        <input type="hidden" name="key" value="${esc(saveKey)}">
        ${supersedeInput}
        <input type="number" name="limit" class="bot-limit-input" min="${USER_BOT_LIMIT_MIN}" max="${USER_BOT_LIMIT_MAX}" step="1" required value="${active ? String(active.limit) : ''}" placeholder="${defaultBotLimit}" aria-label="Bot limit for ${esc(userLabel)}">
        <button type="submit">Save</button>
      </form>
      ${active ? html`<form method="POST" action="/portal/admin/users/bot-limit" class="inline-form">
        ${csrfInput(session.csrfToken)}
        <input type="hidden" name="action" value="clear">
        <input type="hidden" name="key" value="${esc(clearKey)}">
        ${alsoClearInput}
        <button type="submit" class="btn-neutral">Clear</button>
      </form>` : ''}
      ${statusHint}
    </div>`;
  };

  const usersTable = html`<table class="dense-admin">
        <thead><tr>
          <th>User</th>
          <th>Email</th>
          <th>Roles ${columnFilter('/portal/admin/users', list, 'role')}</th>
          <th>Owned bots</th>
          <th>Bot limit</th>
          <th>Last sign-in</th>
          <th>Sign-ins</th>
        </tr></thead>
        <tbody>
          ${rows.map((r) => {
            const label = r.displayName
              ? esc(r.displayName)
              : (r.upn
                ? esc(r.upn)
                : (r.entryLiteral
                  ? html`<span class="muted">${esc(r.entryLiteral)}</span>`
                  : '<span class="muted">—</span>'));
            const upnCell = r.upn ? html`<code title="${esc(r.upn)}">${esc(r.upn)}</code>` : '<span class="muted">—</span>';
            const rolesCell = r.roles.length > 0
              ? r.roles.map(roleBadge).join(' ')
              : '<span class="muted">—</span>';
            const botCell = r.botCount > 0
              ? html`<a href="/portal/admin/bots?q=${encodeURIComponent(r.upn ?? r.oid ?? '')}" title="Filter the Bots list to this owner">${r.botCount}</a>`
              : '<span class="muted">0</span>';
            const botLimitCell = renderBotLimitCell(r);
            const lastSeenCell = fmtLastSeen(r.lastSeen);
            const countCell = r.signInCount ? String(r.signInCount) : '<span class="muted">—</span>';
            return html`<tr>
              <td>${label}</td>
              <td>${upnCell}</td>
              <td>${rolesCell}</td>
              <td>${botCell}</td>
              <td>${botLimitCell}</td>
              <td>${lastSeenCell}</td>
              <td>${countCell}</td>
            </tr>`;
          }).join('') || '<tr><td colspan="7" class="muted">No users match these filters.</td></tr>'}
        </tbody>
      </table>`;

  const overridesCard = !botLimitsConfigurable
    ? ''
    : html`<div class="card">
        <h2>Per-user bot limit overrides (${botLimitOverrides.length})</h2>
        <p class="muted">Default limit: <b>${defaultBotLimit}</b> bots per user. Set an integer from <code>${USER_BOT_LIMIT_MIN}</code> to <code>${USER_BOT_LIMIT_MAX}</code> by exact email (UPN) or AAD object ID (wildcards are not allowed; OID takes precedence over UPN). Setting <code>0</code> blocks new registrations without deleting existing bots.</p>
        <form method="POST" action="/portal/admin/users/bot-limit" class="bot-limit-preset-form">
          ${csrfInput(session.csrfToken)}
          <input type="hidden" name="action" value="set">
          <div class="field field-key">
            <label for="botLimitKey">User email (UPN) or AAD OID</label>
            <input type="text" id="botLimitKey" name="key" required placeholder="alice@contoso.com or 11111111-1111-4111-8111-111111111111">
          </div>
          <div class="field field-limit">
            <label for="botLimitValue">Bot limit (${USER_BOT_LIMIT_MIN}–${USER_BOT_LIMIT_MAX})</label>
            <input type="number" id="botLimitValue" name="limit" min="${USER_BOT_LIMIT_MIN}" max="${USER_BOT_LIMIT_MAX}" step="1" required placeholder="${defaultBotLimit}">
          </div>
          <div>
            <button type="submit">Save override</button>
          </div>
        </form>
        ${botLimitOverrides.length > 0 ? html`<div class="table-scroll" role="region" aria-label="Active bot limit overrides" tabindex="0" style="margin-top: 16px;">
          <table class="dense-admin">
            <thead><tr>
              <th>Target</th>
              <th>Key type</th>
              <th>Limit</th>
              <th>Updated</th>
              <th class="col-actions">Actions</th>
            </tr></thead>
            <tbody>
              ${botLimitOverrides.map((ov) => html`<tr>
                <td><code>${esc(ov.key)}</code></td>
                <td><span class="badge">${esc(ov.kind)}</span></td>
                <td>${ov.limit === 0 ? html`<b>0</b> <span class="badge disabled">blocked</span>` : String(ov.limit)}</td>
                <td>${fmtLastSeen(ov.updatedAt)}</td>
                <td class="col-actions">
                  <form method="POST" action="/portal/admin/users/bot-limit" class="inline-form">
                    ${csrfInput(session.csrfToken)}
                    <input type="hidden" name="action" value="clear">
                    <input type="hidden" name="key" value="${esc(ov.key)}">
                    <button type="submit" class="btn-neutral">Clear</button>
                  </form>
                </td>
              </tr>`).join('')}
            </tbody>
          </table>
        </div>` : ''}
      </div>`;

  const patternsCard = patterns.length === 0 || list.signedInOnly === true
    ? ''
    : html`<div class="card">
        <h2>Wildcard patterns (${patterns.length})</h2>
        <table>
          <thead><tr><th>Pattern</th><th>Grants</th></tr></thead>
          <tbody>
            ${patterns.map((p) => html`<tr>
              <td><code>${esc(p.pattern)}</code></td>
              <td>${p.grants.map((g) => roleBadge(g)).join(' ')}</td>
            </tr>`).join('')}
          </tbody>
        </table>
      </div>`;

  const body = renderAdminTabs('users') + flashBlock + html`
    <div class="card">
      <h2>Users (${list.total})</h2>
      ${renderAdminListControls('/portal/admin/users', 'Users', list)}
      <div class="table-scroll" role="region" aria-label="Users table" tabindex="0">${usersTable}</div>
      ${renderAdminPager('/portal/admin/users', list)}
    </div>
    ${overridesCard}
    ${patternsCard}
    ${COLUMN_FILTER_SCRIPT}
  `;
  return shell('Admin · Users', session, body, { isAdmin: true, role: 'admin', showNetwork: opts.showNetwork });
}

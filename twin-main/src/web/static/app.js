// Twin Local Console — vanilla JS SPA.
import { inferRelayEnvFromUrl, portalUrlFromStatus, portalBotUrlFromStatus, updatePortalLink, wireExternalLink } from './external-links.js';
import { mountSettingsNavigation, configurationNote, updateConfigurationNote, setSettingState, setSettingOverview, conversationSettingState, settingsHash, SETTING_LABELS, SETTINGS_ENTRIES } from './settings-navigation.js';
import { h, fmtTs, findScrollParent, formatRelative, truncate, renderMarkdown, renderMarkdownNodes, sortConversationRows, conversationTitle } from './presentation.js';
import { rawEvent, raiMetadata, isRaiAuxiliaryEvent, raiFooterChip, deliveryFooterChip, openRaiAudit } from './rai-metadata.js';
import { openModal, confirmDialog, promptDialog } from './dialogs.js';
import { installNetworkDiagnostics, openNetworkDiagnostics } from './network-diagnostics.js';
import { mountCommandInput, renderCommandRecord, mergeCommandRecords } from './conversation-commands.js';
import { mountMessageChecks } from './message-checks.js';
import { mountBotIdentityEditor } from './bot-identity.js';
import { createMainOverridesUpdater } from './main-overrides.js';
import { waitForForgetRestart, waitForTwinRestart } from './forget-restart.js';
import { workingHoursPanel, workingHoursSummary } from './working-hours-people.js';
import {
  FALLBACK_COPILOT_MODELS,
  createModelCatalogLoader,
  isFusionModel,
  modelCapabilitySummary,
  modelSettingOptions,
  reconcileModelOverrides,
  selectModelCapabilities,
} from './model-catalog.js';
window.addEventListener('twin-theme-change', () => {
  window.monaco?.editor.setTheme(document.documentElement.dataset.theme === 'light' ? 'vs' : 'vs-dark');
});
//
// Routes (hash-based):
//   #/conversations
//   #/conversations/<id>
//   #/tasks
//   #/tasks/<handoff event id>
//   #/agents                       (landing — sidebar shows everything)
//   #/agents/main/<slug>           (edit main agent file)
//   #/agents/sub-contract          (edit shared sub-agent contract)
//   #/agents/parts/<name>          (edit a shared prompt part)
//   #/agents/sub/<slug>            (edit a sub-agent file)
//   #/agents/sub/new               (create a new sub-agent)
//   #/schedules
//   #/schedules/new
//   #/schedules/<id>
//   #/test-chats
//   #/test-chats/<id>

// ---- URL base prefix ------------------------------------------------
// Local Console runs directly on 127.0.0.1 in the user's browser.
const BASE_PREFIX = '';
const CONSOLE_VISIBILITY_EVENT = 'twin-console-visibilitychange';
function isConsoleVisible() {
  return !document.hidden;
}
function withBase(path) {
  return path;
}
window.__twinBasePrefix = BASE_PREFIX;
window.__twinWithBase = withBase;

const main = document.getElementById('main');
const toast = document.getElementById('toast');
const topNav = document.querySelector('header nav');
const pageSwitcher = document.getElementById('page-switcher');
const routeMenu = document.getElementById('route-menu');
const currentPageLabel = document.getElementById('current-page-label');
const pageSwitcherSummary = pageSwitcher.querySelector('summary');
const HOME_TAB_ROUTES = new Set([
  'conversations', 'users', 'agents', 'schedules', 'test-chats', 'settings',
]);
const HOME_ICON_SVG = '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true" focusable="false"><path d="M8 2.2 2.2 7.2h1.5v5.6h3.2V9.6h2.2v3.2h3.2V7.2h1.5L8 2.2Z" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>';

let savedHomeTab = null;
let homeTabSaveSeq = 0;
let homeTabSaving = false;

function getHomeTab() {
  return savedHomeTab;
}

function syncHomeTab(route) {
  const next = typeof route === 'string' && HOME_TAB_ROUTES.has(route) ? route : null;
  savedHomeTab = next;
  syncHomeTabIndicators();
  return next;
}

async function saveHomeTab(route, label) {
  if (homeTabSaving) return;
  const target = getHomeTab() === route ? null : route;
  const seq = ++homeTabSaveSeq;
  homeTabSaving = true;
  try {
    const result = await put('/api/twin/console-home/config', { route: target });
    if (seq !== homeTabSaveSeq) return;
    const applied = syncHomeTab(result?.route ?? null);
    if (typeof showToast === 'function') {
      showToast(applied ? `${label} set as home page` : 'Home page reset to default');
    }
  } catch (err) {
    if (seq !== homeTabSaveSeq) return;
    syncHomeTabIndicators();
    if (typeof showToast === 'function') {
      showToast(`Failed to save home page: ${err?.message || err}`, { error: true });
    }
  } finally {
    homeTabSaving = false;
  }
}

function createHomeTabButton(route, label) {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'nav-home-btn';
  button.dataset.homeRoute = route;
  button.dataset.homeLabel = label;
  button.innerHTML = HOME_ICON_SVG;
  button.addEventListener('click', (event) => {
    event.preventDefault();
    event.stopPropagation();
    void saveHomeTab(route, label);
  });
  return button;
}

function syncHomeTabIndicators() {
  const home = getHomeTab();
  document.querySelectorAll('header .nav-home-btn[data-home-route]').forEach((button) => {
    const route = button.dataset.homeRoute;
    const label = button.dataset.homeLabel || route;
    const isHome = route === home;
    button.classList.toggle('is-home', isHome);
    button.setAttribute('aria-pressed', String(isHome));
    const description = isHome
      ? `${label} is your home page (click to reset to default)`
      : `Set ${label} as home page`;
    button.setAttribute('aria-label', description);
    button.title = description;
    button.closest('.nav-tab')?.classList.toggle('is-home', isHome);
    button.closest('.route-menu-row')?.classList.toggle('is-home', isHome);
  });
  topNav.querySelectorAll('.nav-group').forEach((group) => {
    const hasHome = Boolean(home && group.querySelector(`a[data-route="${home}"]`));
    group.classList.toggle('has-home', hasHome);
    const badge = group.querySelector('.nav-group-home-badge');
    if (badge) badge.hidden = !hasHome;
  });
}

[...topNav.querySelectorAll('a[data-route]')].forEach((link) => {
  const route = link.dataset.route;
  const label = link.textContent.trim();
  const menuRow = document.createElement('div');
  menuRow.className = 'route-menu-row';
  menuRow.append(link.cloneNode(true), createHomeTabButton(route, label));
  routeMenu.appendChild(menuRow);

  const inGroup = Boolean(link.closest('.nav-group'));
  const wrapper = document.createElement(inGroup ? 'div' : 'span');
  wrapper.className = inGroup ? 'route-menu-row' : 'nav-tab';
  link.replaceWith(wrapper);
  wrapper.append(link, createHomeTabButton(route, label));
});
topNav.querySelectorAll('.nav-group > summary').forEach((summary) => {
  const badge = document.createElement('span');
  badge.className = 'nav-group-home-badge';
  badge.setAttribute('aria-hidden', 'true');
  badge.hidden = true;
  badge.innerHTML = HOME_ICON_SVG;
  summary.appendChild(badge);
});
syncHomeTabIndicators();
pageSwitcher.addEventListener('toggle', () => {
  pageSwitcherSummary.setAttribute('aria-expanded', String(pageSwitcher.open));
  pageSwitcherSummary.setAttribute('aria-label', `${pageSwitcher.open ? 'Close' : 'Open'} page menu`);
});

let savedConsoleTheme = null;
let hasServerConsoleTheme = false;
let themeSaveSeq = 0;
let themeSaving = false;
let pendingThemeSave = null;

function normalizeConsoleTheme(value) {
  if (value === null || value === undefined || typeof value !== 'object') return null;
  const mode = value.mode === 'dark' || value.mode === 'light' ? value.mode : null;
  if (!mode) return null;
  const accent = value.accent === null
    ? null
    : (typeof value.accent === 'string' && /^#[0-9a-f]{6}$/i.test(value.accent)
      ? value.accent.toLowerCase()
      : undefined);
  if (accent === undefined) return null;
  return { mode, accent };
}

function syncConsoleTheme(value) {
  const next = normalizeConsoleTheme(value);
  savedConsoleTheme = next;
  hasServerConsoleTheme = true;
  window.__twinTheme?.sync?.(next);
  return next;
}

async function persistConsoleTheme(value) {
  const theme = window.__twinTheme;
  if (!theme) return;
  if (!state.twinApiReady) {
    try {
      if (value === null) theme.reset();
      else theme.set(value);
    } catch (err) {
      const verb = value === null ? 'reset' : 'save';
      showToast?.(`Could not ${verb} appearance: ${err?.message || err}`, { error: true });
    }
    return;
  }
  const rollback = hasServerConsoleTheme ? savedConsoleTheme : theme.get();
  let normalized;
  try {
    normalized = value === null ? null : theme.sync(value);
    if (value === null) theme.sync(null);
  } catch (err) {
    const verb = value === null ? 'reset' : 'save';
    showToast?.(`Could not ${verb} appearance: ${err?.message || err}`, { error: true });
    return;
  }
  const seq = ++themeSaveSeq;
  if (themeSaving) {
    pendingThemeSave = { value: normalized, seq };
    return;
  }
  themeSaving = true;
  let currentReq = { value: normalized, seq };
  let batchRollback = rollback;
  try {
    while (currentReq) {
      try {
        const result = await put('/api/twin/console-theme/config', { theme: currentReq.value });
        savedConsoleTheme = normalizeConsoleTheme(result?.theme ?? null);
        hasServerConsoleTheme = true;
        batchRollback = savedConsoleTheme;
        if (!pendingThemeSave && currentReq.seq === themeSaveSeq) {
          theme.sync(savedConsoleTheme);
        }
      } catch (err) {
        if (!pendingThemeSave && currentReq.seq === themeSaveSeq) {
          theme.sync(batchRollback);
          const verb = currentReq.value === null ? 'reset' : 'save';
          showToast?.(`Could not ${verb} appearance: ${err?.message || err}`, { error: true });
        }
      }
      currentReq = pendingThemeSave;
      pendingThemeSave = null;
    }
  } finally {
    themeSaving = false;
  }
}
routeMenu.addEventListener('click', (event) => {
  if (event.target.closest('a')) pageSwitcher.open = false;
});
topNav.addEventListener('click', (event) => {
  event.target.closest('a')?.closest('.nav-group')?.removeAttribute('open');
});
const restartMenu = document.getElementById('restart-menu');
restartMenu.addEventListener('click', (event) => {
  if (!event.target.closest('button')) return;
  restartMenu.open = false;
  restartMenu.querySelector('summary').focus();
}, true);
document.querySelectorAll('header details').forEach((panel) => {
  panel.addEventListener('toggle', () => {
    if (!panel.open) return;
    document.querySelectorAll('header details[open]').forEach((other) => {
      if (other !== panel) other.open = false;
    });
  });
  panel.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape' || !panel.open) return;
    panel.open = false;
    panel.querySelector('summary').focus();
    event.preventDefault();
    event.stopPropagation();
  });
});
document.addEventListener('click', (event) => {
  document.querySelectorAll('header details[open]').forEach((panel) => {
    if (!panel.contains(event.target)) panel.open = false;
  });
});

// ---- Conversation-detail React island (Vite/React/Fluent build) -----
//
// `renderChatPage()` dynamically imports this bundle instead of a static
// top-level import so every OTHER route's cold-load stays free of
// React/Fluent's bytes. The bundle publishes its API on
// `window.__twinConvIsland` (see main.tsx) rather than via the dynamic
// import()'s namespace object — Rollup's production minifier is free to
// rename ESM export bindings it can't see external (non-Rollup) consumers
// of, which a plain global object's string keys are immune to. Cached
// after first load (import() of the same URL resolves to the same module
// record, so re-navigating to another conversation doesn't re-fetch it).
async function loadConvIsland() {
  const staticBase = window.__twinStaticBase || '';
  await import(withBase(`${staticBase}/conv/main.js`));
  return window.__twinConvIsland;
}

const state = {
  route: { name: 'conversations', params: {} },
  personalForkEnabled: false,
  updateChannel: 'stable',
  twinApiReady: false,
  routeWaitingForApi: false,
  sse: {
    events: null, sdk: null, 'pending-permissions': null, 'subagent-calls': null,
    'test-chat-events': null, 'test-chat-sdk': null, 'test-chat-subagent-calls': null,
  },
};
const networkDiagnostics = installNetworkDiagnostics(() => ({
  mode: 'Local/direct',
  visible: isConsoleVisible(),
  documentHidden: document.hidden,
  frameVisible: true,
  route: location.hash.split('/')[1]?.split('?')[0] || 'conversations',
  panel: localStorage.getItem('twin.conv.tab') || 'subagents',
}));
window.__twinNetworkDiagnostics = networkDiagnostics;
document.getElementById('network-diagnostics-btn').addEventListener('click', () => openNetworkDiagnostics(networkDiagnostics));
mountViewControls();

// Zoom and force-refresh controls in the status panel. Phones and tablets
// have no hard-refresh shortcut, and fixed snapshot URLs can stay cached.
function mountViewControls() {
  const footer = document.querySelector('#status-card .status-panel-footer');
  const zoomApi = window.__twinZoom;
  if (!footer || !zoomApi) return;
  const button = (label, title, extraClass = '') => {
    const el = document.createElement('button');
    el.type = 'button';
    el.className = `btn ${extraClass}`.trim();
    el.textContent = label;
    el.title = title;
    el.setAttribute('aria-label', title);
    return el;
  };
  const zoomOut = button('A−', 'Zoom out');
  const zoomReset = button('100%', 'Reset zoom', 'view-zoom-value');
  const zoomIn = button('A+', 'Zoom in');
  const refresh = button('Force refresh', 'Reload the console and bypass the browser cache', 'force-refresh-btn');
  const row = document.createElement('div');
  row.className = 'status-view-controls';
  row.setAttribute('role', 'group');
  row.setAttribute('aria-label', 'Display');
  row.append(zoomOut, zoomReset, zoomIn, refresh);
  footer.before(row);

  const sync = () => {
    const value = zoomApi.get();
    const index = zoomApi.steps.indexOf(value);
    zoomReset.textContent = `${Math.round(value * 100)}%`;
    zoomOut.disabled = index <= 0;
    zoomIn.disabled = index >= zoomApi.steps.length - 1;
  };
  const step = (delta) => {
    const steps = zoomApi.steps;
    const index = Math.max(0, steps.indexOf(zoomApi.get()));
    zoomApi.set(steps[Math.min(steps.length - 1, Math.max(0, index + delta))]);
  };
  zoomOut.addEventListener('click', () => step(-1));
  zoomIn.addEventListener('click', () => step(1));
  zoomReset.addEventListener('click', () => zoomApi.set(1));
  window.addEventListener('twin-zoom-change', sync);
  sync();

  refresh.addEventListener('click', async () => {
    refresh.disabled = true;
    refresh.textContent = 'Refreshing…';
    const urls = new Set([location.href.split('#')[0]]);
    for (const el of document.querySelectorAll('link[href][rel="stylesheet"], link[href][rel="modulepreload"], script[src]')) {
      urls.add(el.href || el.src);
    }
    for (const entry of performance.getEntriesByType('resource')) {
      if (/\.(?:m?js|css)(?:[?#]|$)/.test(entry.name)) urls.add(entry.name);
    }
    const sameOrigin = [...urls].filter((url) => {
      try { return new URL(url, location.href).origin === location.origin; } catch { return false; }
    });
    try {
      if ('caches' in window) await Promise.all((await caches.keys()).map((key) => caches.delete(key)));
      await Promise.allSettled(sameOrigin.map((url) => fetch(url, { cache: 'reload', credentials: 'same-origin' })));
    } finally {
      location.reload();
    }
  });
}

// Cached Monaco shell for the agents editor — kept alive across sidebar
// navigations so switches don't re-create the editor.
let agentsShell = null;
let settingsNavigation = null;
let conversationShellHandle = null;
let conversationShellHost = null;
let conversationDetailCleanup = null;

function disposeAgentsShell() {
  if (!agentsShell) return;
  try { agentsShell.dispose?.(); } catch { /* ignore */ }
  try { agentsShell.editor?.dispose(); } catch { /* ignore */ }
  agentsShell = null;
}

// ---- API helpers -----------------------------------------------------

// Rolling latency samples — keep last 20 RTT measurements per path-class
// (status, sse, other) so we can show a stable median + spot outliers.
// Exposed at window.__twinLatency for debugging from devtools.
const __latencySamples = []; // {path, method, ms, status, ts, viaTunnel}
const LATENCY_MAX = 50;
function recordLatency(sample) {
  __latencySamples.push(sample);
  if (__latencySamples.length > LATENCY_MAX) __latencySamples.shift();
}
window.__twinLatency = {
  samples: __latencySamples,
  median: (filter) => {
    const xs = __latencySamples.filter(filter ?? (() => true)).map((s) => s.ms).sort((a, b) => a - b);
    return xs.length === 0 ? null : xs[Math.floor(xs.length / 2)];
  },
  clear: () => { __latencySamples.length = 0; },
};

async function api(method, path, body, options = {}) {
  const url = withBase(path);
  const t0 = performance.now();
  let res;
  let networkErr;
  try {
    res = await fetch(url, {
      method,
      headers: body ? { 'content-type': 'application/json' } : undefined,
      body: body ? JSON.stringify(body) : undefined,
      signal: options.signal,
    });
  } catch (err) {
    networkErr = err;
  }
  const ms = Math.round(performance.now() - t0);
  if (networkErr) {
    recordLatency({ path, method, ms, status: 0, ts: Date.now(), err: String(networkErr) });
    // eslint-disable-next-line no-console
    console.warn('[twin] %s %s — network error after %dms: %s', method, path, ms, String(networkErr));
    throw networkErr;
  }
  recordLatency({ path, method, ms, status: res.status, ts: Date.now() });
  // Loud log for slow or failed calls — these are the ones worth debugging.
  if (!res.ok || ms > 1500) {
    // eslint-disable-next-line no-console
    console.warn('[twin] %s %s → HTTP %d in %dms', method, path, res.status, ms);
  }
  let data = null;
  try { data = await res.json(); } catch { /* ignore */ }
  if (!res.ok) {
    const msg = data?.message || data?.error || `HTTP ${res.status}`;
    throw Object.assign(new Error(msg), {
      status: res.status,
      ...(typeof data?.error === 'string' ? { code: data.error } : {}),
    });
  }
  return data;
}

const get = (p) => api('GET', p);
const post = (p, b) => api('POST', p, b);
const patch = (p, b) => api('PATCH', p, b);
const put = (p, b) => api('PUT', p, b);
const updateMainOverrides = createMainOverridesUpdater({ get, put });
const del = (p, b) => api('DELETE', p, b);

const PERSISTENT_TOAST_LIMIT = 3;
let toastSeq = 0;
let transientToast = null;
const persistentToasts = [];

function renderToasts() {
  if (!toast) return;
  if (persistentToasts.length === 0 && !transientToast) {
    toast.classList.add('hidden');
    toast.classList.remove('error');
    if (typeof toast.replaceChildren === 'function') toast.replaceChildren();
    else toast.textContent = '';
    return;
  }
  toast.classList.remove('hidden');
  toast.classList.toggle('error', persistentToasts.some((item) => item.error));
  if (typeof toast.replaceChildren !== 'function' || typeof h !== 'function') {
    toast.textContent = [...persistentToasts.map((item) => item.msg), transientToast?.msg].filter(Boolean).join('\n');
    return;
  }
  const items = persistentToasts.map((item) => h('div', {
    class: `toast-item${item.error ? ' error' : item.warn ? ' warn' : ''}`,
    role: item.error ? 'alert' : 'status',
    ...(item.key ? { 'data-toast-key': item.key } : {}),
  },
    h('span', { class: 'toast-message' }, item.msg),
    h('span', { class: 'toast-actions' },
      h('button', {
        type: 'button',
        class: 'toast-action-btn',
        onClick: () => void copyToClipboard(item.msg),
      }, 'Copy'),
      h('button', {
        type: 'button',
        class: 'toast-action-btn toast-dismiss-btn',
        'aria-label': 'Dismiss notification',
        onClick: () => dismissToast(item.id),
      }, '×'),
    ),
  ));
  if (transientToast) {
    items.push(h('div', { class: 'toast-item', role: 'status' },
      h('span', { class: 'toast-message' }, transientToast.msg),
    ));
  }
  toast.replaceChildren(...items);
}

function dismissToast(keyOrId) {
  if (keyOrId == null) return;
  const before = persistentToasts.length;
  for (let i = persistentToasts.length - 1; i >= 0; i -= 1) {
    if (persistentToasts[i].key === keyOrId || persistentToasts[i].id === keyOrId) {
      persistentToasts.splice(i, 1);
    }
  }
  if (persistentToasts.length !== before) renderToasts();
}

function showToast(msg, opts = {}) {
  const text = String(msg ?? '');
  if (opts.error || opts.persist) {
    const entry = {
      id: ++toastSeq,
      key: typeof opts.key === 'string' && opts.key ? opts.key : null,
      msg: text,
      error: !!opts.error,
      warn: !!opts.warn && !opts.error,
    };
    const existingIndex = entry.key
      ? persistentToasts.findIndex((item) => item.key === entry.key)
      : -1;
    if (existingIndex >= 0) {
      persistentToasts[existingIndex] = entry;
    } else {
      persistentToasts.push(entry);
      while (persistentToasts.length > PERSISTENT_TOAST_LIMIT) {
        const evictIndex = persistentToasts.findIndex((item) => !item.key);
        persistentToasts.splice(evictIndex >= 0 ? evictIndex : 0, 1);
      }
    }
    renderToasts();
    return entry.id;
  }
  clearTimeout(showToast._t);
  transientToast = { msg: text };
  renderToasts();
  showToast._t = setTimeout(() => {
    transientToast = null;
    renderToasts();
  }, 4500);
  return null;
}

async function copyToClipboard(text) {
  try {
    await navigator.clipboard.writeText(text);
    showToast('copied to clipboard');
  } catch {
    showToast('clipboard write failed (browser denied permission)', { error: true, key: 'clipboard' });
  }
}
async function renameParent(parent) {
  const newName = await promptDialog('Display name:', parent.displayName || '');
  if (newName === null) return;
  try {
    await patch(`/api/twin/conversations/${encodeURIComponent(parent.id)}`, {
      displayName: newName.trim() || null,
    });
    showToast('renamed');
    await navigate();
  } catch (err) { showToast(err.message, { error: true }); }
}

// ---- Router ----------------------------------------------------------

function safeDecode(s) {
  try { return decodeURIComponent(s); } catch { return s; }
}

function parseHash() {
  const searchParams = window.location.search && typeof URLSearchParams === 'function'
    ? new URLSearchParams(window.location.search) : null;
  let raw = window.location.hash.replace(/^#/, '');
  const viewParam = searchParams?.get('view');
  if (!raw && (viewParam === 'wiki-review' || viewParam === 'dream-review')) raw = `/${viewParam}`;
  if (!raw) raw = '/conversations';
  // Strip off ?key=value query params on the hash, parsed into `query`.
  const query = {};
  const qIdx = raw.indexOf('?');
  if (qIdx >= 0) {
    const qs = raw.slice(qIdx + 1);
    raw = raw.slice(0, qIdx);
    for (const [k, v] of new URLSearchParams(qs)) query[k] = v;
  }
  const segs = raw.split('/').filter(Boolean);
  if (segs.length === 0) return { name: 'conversations', params: {} };
  const root = segs[0];
  if (root === 'wiki-review') {
    return {
      name: 'wiki-review',
      params: {
        conversationId: query.conversationId || searchParams?.get('conversationId') || '',
        sourceId: query.sourceId || searchParams?.get('sourceId') || '',
        proposalId: query.proposalId || searchParams?.get('proposalId') || '',
        lang: query.lang || searchParams?.get('lang') || '',
      },
    };
  }
  if (root === 'dream-review') {
    return {
      name: 'dream-review',
      params: {
        scope: query.scope || searchParams?.get('scope') || '',
        conversationId: query.conversationId || searchParams?.get('conversationId') || '',
        kind: query.kind || searchParams?.get('kind') || '',
        id: query.id || searchParams?.get('id') || '',
        lang: query.lang || searchParams?.get('lang') || '',
      },
    };
  }
  if (root === 'super-session') return { name: 'super-session', params: {} };
  // Anything after the root is treated as the id and decoded once — link
  // generators encode with encodeURIComponent, fetch calls encode again, so
  // without this decode the server gets a double-encoded path and 404s.
  const id = segs.length > 1 ? safeDecode(segs.slice(1).join('/')) : '';
  if (root === 'conversations') {
    return {
      name: 'conversation-detail',
      params: {
        id,
        branch: query.branch || null,
        day: query.day || null,
        occurrence: query.occurrence || null,
      },
    };
  }
  if (root === 'tasks') {
    if (id) return { name: 'task-detail', params: { id } };
    return { name: 'tasks', params: {} };
  }
  if (root === 'schedules') {
    if (segs[1] === 'new') return { name: 'schedule-new', params: { conv: query.conv || null } };
    if (id) return { name: 'schedule-detail', params: { id } };
    return { name: 'schedules', params: {} };
  }
  if (root === 'test-chats') {
    if (id) return { name: 'test-chat-detail', params: { id } };
    return { name: 'test-chats', params: {} };
  }
  if (root === 'users') {
    return { name: 'users', params: {} };
  }
  if (root === 'machines') {
    return { name: 'machines', params: {} };
  }
  if (root === 'local-subs') {
    return { name: 'local-subs', params: {} };
  }
  if (root === 'agents') {
    if (segs[1] === 'main') {
      const slug = segs.length > 2 ? safeDecode(segs.slice(2).join('/')) : '';
      if (slug) return { name: 'agent-main', params: { slug } };
    }
    if (segs[1] === 'sub-contract') return { name: 'agent-sub-contract', params: {} };
    if (segs[1] === 'bindings') return { name: 'agent-bindings', params: {} };
    if (segs[1] === 'custom-main-prompt') return { name: 'agent-custom-main', params: {} };
    if (segs[1] === 'parts') {
      const name = segs.length > 2 ? safeDecode(segs.slice(2).join('/')) : '';
      if (name) return { name: 'agent-part', params: { name } };
    }
    if (segs[1] === 'sub') {
      if (segs[2] === 'new') return { name: 'agent-sub-new', params: {} };
      const slug = segs.length > 2 ? safeDecode(segs.slice(2).join('/')) : '';
      if (slug) return { name: 'agent-sub', params: { slug } };
    }
    return { name: 'agents', params: {} };
  }
  if (root === 'settings') {
    return { name: 'settings', params: {} };
  }
  return { name: 'conversations', params: {} };
}

function routeNavGroup(name) {
  if (name.startsWith('conversation')) return 'conversations';
  if (name === 'tasks' || name === 'task-detail') return 'tasks';
  if (name.startsWith('schedule')) return 'schedules';
  if (name === 'agents' || name.startsWith('agent-')) return 'agents';
  if (name === 'test-chats' || name === 'test-chat-detail') return 'test-chats';
  if (name === 'settings') return 'settings';
  return name;
}

function syncTasksVisibility(enabled) {
  state.personalForkEnabled = enabled === true;
  document.querySelectorAll('header a[data-route="tasks"]').forEach((link) => {
    link.hidden = !state.personalForkEnabled;
  });
  if (!state.personalForkEnabled && routeNavGroup(parseHash().name) === 'tasks') {
    main.replaceChildren();
    window.location.replace('#/conversations');
  }
  return state.personalForkEnabled;
}

function syncSuperSessionVisibility(updateChannel) {
  const nextChannel = updateChannel === 'preview' ? 'preview' : 'stable';
  const available = nextChannel === 'preview';
  const changed = state.updateChannel !== nextChannel;
  state.updateChannel = nextChannel;
  document.querySelectorAll('header a[data-route="super-session"]').forEach((link) => {
    link.hidden = !available;
  });
  if (routeNavGroup(parseHash().name) === 'super-session') {
    if (!available) {
      conversationDetailCleanup?.();
      conversationDetailCleanup = null;
      main.replaceChildren();
      window.location.replace('#/conversations');
    }
  }
  return available;
}

function isHomeTabAvailable(route) {
  if (!route || !HOME_TAB_ROUTES.has(route)) return false;
  if (route === 'tasks') return state.personalForkEnabled === true;
  if (route === 'super-session') return state.updateChannel === 'preview';
  return true;
}

function isBareHomeLocation() {
  const searchParams = window.location.search && typeof URLSearchParams === 'function'
    ? new URLSearchParams(window.location.search) : null;
  const viewParam = searchParams?.get('view');
  if (viewParam === 'wiki-review' || viewParam === 'dream-review') return false;
  const raw = window.location.hash.replace(/^#/, '');
  return !raw || raw === '/';
}

function applyHomeTabRedirect() {
  if (!isBareHomeLocation()) return null;
  const home = getHomeTab();
  if (!isHomeTabAvailable(home)) return null;
  const targetHash = `#/${home}`;
  if (typeof history?.replaceState === 'function') {
    history.replaceState(null, '', `${window.location.pathname}${window.location.search}${targetHash}`);
  } else {
    window.location.hash = targetHash;
  }
  return home;
}

function renderSuperSessionPreviewOnly() {
  main.replaceChildren(
    h('section', { class: 'ss-page', 'aria-label': 'Super Session' },
      h('div', { class: 'ss-heading' }, h('h1', {}, 'Super Session')),
      h('div', { class: 'empty-state', role: 'status' },
        'Super Session is available only on the Preview update channel. Switch to Preview in Console Settings → Updates & maintenance.')),
  );
}

// The conversation-detail view installs a document-level double-Esc handler
// (stop the current turn). It's per-view, so navigate() removes it on every
// route change to avoid stacking handlers across navigations.
let detailEscHandler = null;
let taskThreadRefreshTimer = null;
let navigationGeneration = 0;

function beginNavigationLoading() {
  const generation = ++navigationGeneration;
  const indicator = document.getElementById('navigation-loading');
  indicator.hidden = false;
  main.setAttribute('aria-busy', 'true');
  return () => {
    // A previous page can finish while the latest navigation is still loading.
    if (generation !== navigationGeneration) return;
    indicator.hidden = true;
    main.removeAttribute('aria-busy');
  };
}

async function navigate() {
  const prev = state.route;
  const r = parseHash();
  state.routeWaitingForApi = false;
  if (prev?.name === 'settings' && r.name === 'settings' && settingsNavigation?.applyLocation()) {
    state.route = r;
    return;
  }
  unsavedForms.clear();
  settingsNavigation?.dispose();
  settingsNavigation = null;
  closeSse();
  clearTimeout(taskThreadRefreshTimer);
  taskThreadRefreshTimer = null;
  conversationDetailCleanup?.();
  conversationDetailCleanup = null;
  if (detailEscHandler) {
    document.removeEventListener('keydown', detailEscHandler);
    detailEscHandler = null;
  }
  if (typeof lastBotStatus !== 'undefined' && lastBotStatus?.cfgLoaded === false
    && r.name !== 'settings') {
    window.location.hash = '#/settings';
    return;
  }
  if (routeNavGroup(r.name) === 'tasks' && !syncTasksVisibility(state.personalForkEnabled)) return;
  if (routeNavGroup(r.name) === 'super-session' && !syncSuperSessionVisibility(state.updateChannel)) return;
  document.documentElement?.classList?.toggle('wiki-review-standalone',
    r.name === 'wiki-review' || r.name === 'dream-review');
  state.route = r;
  if (prev?.name === 'conversation-detail' && r.name !== 'conversation-detail') {
    conversationShellHandle?.destroy();
    conversationShellHandle = null;
    conversationShellHost = null;
  }

  // Tear down the Monaco shell when leaving the agents area entirely.
  const wasInAgents = prev && (prev.name === 'agents' || (prev.name && prev.name.startsWith('agent-')));
  const willBeInAgents = r.name === 'agents' || r.name.startsWith('agent-');
  if (wasInAgents && !willBeInAgents) {
    disposeAgentsShell();
  }

  let activeNavLink = null;
  document.querySelectorAll('header nav a').forEach((a) => {
    a.classList.toggle('active', a.dataset.route === routeNavGroup(r.name));
    if (a.classList.contains('active')) a.setAttribute('aria-current', 'page');
    else a.removeAttribute('aria-current');
    if (a.classList.contains('active')) activeNavLink = a;
  });
  document.querySelectorAll('header nav .nav-group').forEach((group) => {
    group.classList.toggle('active', !!group.querySelector('a.active'));
  });
  const activeRoute = activeNavLink?.dataset.route ?? 'conversations';
  currentPageLabel.textContent = activeNavLink?.textContent ?? 'Conversations';
  routeMenu.querySelectorAll('a').forEach((a) => {
    a.classList.toggle('active', a.dataset.route === activeRoute);
    if (a.classList.contains('active')) a.setAttribute('aria-current', 'page');
    else a.removeAttribute('aria-current');
  });
  const finishLoading = beginNavigationLoading();
  try {
    // Conversations is the default landing (with no id), but our parseHash maps
    // bare "#/conversations" to "conversation-detail" with empty id. Fix that.
    if (r.name === 'conversation-detail' && !r.params.id) {
      return await renderConversationsList();
    }
    switch (r.name) {
      case 'conversations': return await renderConversationsList();
      case 'users': return await renderUsers();
      case 'conversation-detail':
        return await renderConversationDetail(r.params.id, r.params.branch, r.params.day, r.params.occurrence);
      case 'schedules': return await renderSchedulesList();
      case 'schedule-new': return renderScheduleForm(null, null, null, r.params.conv);
      case 'schedule-detail': return await renderScheduleDetail(r.params.id);
      case 'agents': return await renderAgents({ section: 'index' });
      case 'agent-main': return await renderAgents({ section: 'main', slug: r.params.slug });
      case 'agent-custom-main': return await renderAgents({ section: 'custom-main' });
      case 'agent-part': return await renderAgents({ section: 'part', slug: r.params.name });
      case 'test-chats': return await renderTestChatsList();
      case 'test-chat-detail': return await renderTestChatDetail(r.params.id);
      case 'settings': return await renderSettings();
      default: return await renderConversationsList();
    }
  } catch (err) {
    const pendingTwinApi =
      err?.code === 'NOT_CONFIGURED'
      || err?.code === 'STARTING'
      || err?.code === 'CONNECT_FAILED'
      || (!state.twinApiReady && err?.status === 404 && r.name !== 'settings');
    if (pendingTwinApi) {
      state.routeWaitingForApi = true;
      main.innerHTML = '';
      const isNotConfigured = err?.code === 'NOT_CONFIGURED'
        || (!err?.code && lastBotStatus?.cfgLoaded === false);
      const isFailed = err?.code === 'CONNECT_FAILED'
        || (!err?.code && !!lastBotStatus?.lastConnectError);
      const heading = isNotConfigured
        ? 'No bot is configured yet.'
        : isFailed
          ? `Twin could not finish starting: ${lastBotStatus?.lastConnectError || err.message}`
          : 'Twin is finishing startup…';
      const detail = isNotConfigured
        ? 'Connect a bot or import a bundle in Settings, then return here.'
        : isFailed
          ? 'Check Connection & sign-in in Settings, or retry.'
          : 'This page will load automatically once the local Twin runtime is ready.';
      const actions = h('div', { class: 'form-row', style: 'justify-content:center;margin-top:0.75rem' },
        h('a', { class: 'btn primary', href: '#/settings' }, 'Open Settings'),
        !isNotConfigured
          ? h('button', { type: 'button', onClick: () => { void refreshStatus(); void navigate(); } }, 'Retry')
          : null,
      );
      main.appendChild(h('div', { class: 'page' },
        h('div', { class: 'empty-state' },
          h('p', {}, heading),
          h('p', { class: 'muted small' }, detail),
          actions,
        ),
      ));
      if (!isNotConfigured) void refreshStatus();
    } else {
      showToast(`load failed: ${err.message}`, { error: true });
      main.innerHTML = '';
      main.appendChild(h('div', { class: 'page' }, h('div', { class: 'empty-state' }, `Error: ${err.message}`)));
    }
  } finally {
    finishLoading();
  }
}

// Navigation guard: manual-save forms share the existing editor decision.
// hashchange has already happened by the time we see the event, so we
// rewind via history.replaceState to avoid re-firing the handler.
const unsavedForms = new Map();
function registerUnsavedForm(element, isDirty) {
  unsavedForms.set(element, isDirty);
}
function hasUnsavedChanges() {
  return !!agentsShell?.isDirty?.()
    || [...unsavedForms].some(([element, isDirty]) => element.isConnected && isDirty());
}
let pendingNavigation = null;
window.addEventListener('hashchange', async (e) => {
  // Back/forward can still change the hash while an in-page dialog is open.
  // Keep one decision, the original editor URL, and the latest destination.
  if (pendingNavigation) {
    pendingNavigation.newURL = e.newURL;
    return;
  }
  const retainsSettings = state.route?.name === 'settings' && parseHash().name === 'settings' && settingsNavigation;
  if (!retainsSettings && hasUnsavedChanges()) {
    pendingNavigation = { oldURL: e.oldURL, newURL: e.newURL };
    const ok = await confirmDialog('You have unsaved changes. Discard and continue?');
    history.replaceState(null, '', ok ? pendingNavigation.newURL : pendingNavigation.oldURL);
    pendingNavigation = null;
    if (!ok) { agentsShell?.syncSelection?.(); return; }
  }
  if (typeof applyHomeTabRedirect === 'function') applyHomeTabRedirect();
  navigate();
});

window.addEventListener('beforeunload', (e) => {
  if (hasUnsavedChanges()) {
    e.preventDefault();
    e.returnValue = '';
  }
});

// ---- Status bar ------------------------------------------------------

let relayReconnectPending = false;
let relayWaitTimedOut = false;
let localReconnectError = null;
let lastObservedRelayError = null;
const RELAY_RECONNECT_TOAST_KEY = 'relay-reconnect';

function relayStatusNoteDescriptor({ connected, reconnecting, starting, relayError }) {
  if (relayError) {
    return {
      kind: 'error',
      label: 'Last error',
      noteText: `Last relay error: ${relayError}`,
      copyText: relayError,
      dismissible: false,
    };
  }
  if (!connected && localReconnectError) {
    return {
      kind: 'error',
      label: 'Reconnect error',
      noteText: `Last reconnect error: ${localReconnectError.message}`,
      copyText: localReconnectError.message,
      dismissible: true,
    };
  }
  if (!connected && starting) {
    return {
      kind: 'warn',
      label: 'Startup status',
      noteText: 'Starting Twin and connecting to relay…',
      copyText: null,
      dismissible: false,
    };
  }
  if (!connected && reconnecting) {
    return {
      kind: 'warn',
      label: 'Reconnect status',
      noteText: relayWaitTimedOut
        ? 'Still connecting to relay after 30 seconds — background retries are continuing.'
        : 'Reconnecting to relay in the background…',
      copyText: null,
      dismissible: false,
    };
  }
  return null;
}

function renderRelayStatusNote({ connected, reconnecting, starting, relayError, labelEl = null, valueEl = null }) {
  const desc = relayStatusNoteDescriptor({ connected, reconnecting, starting, relayError });
  const copyFn = typeof copyToClipboard === 'function' ? copyToClipboard : null;
  const dismissLocalError = () => {
    localReconnectError = null;
    if (typeof dismissToast === 'function') dismissToast(RELAY_RECONNECT_TOAST_KEY);
    renderRelayStatusNote({ connected, reconnecting, starting, relayError });
  };
  const makeActions = () => {
    const actions = [];
    if (desc.copyText && copyFn) {
      actions.push(h('button', {
        type: 'button',
        class: 'btn status-note-btn',
        onClick: () => void copyFn(desc.copyText),
      }, 'Copy'));
    }
    if (desc.dismissible) {
      actions.push(h('button', {
        type: 'button',
        class: 'btn status-note-btn',
        onClick: dismissLocalError,
      }, 'Dismiss'));
    }
    return actions;
  };

  const relayNote = document.getElementById('status-relay-note');
  if (relayNote) {
    if (!desc) {
      relayNote.hidden = true;
      relayNote.className = 'status-relay-note';
      if (typeof relayNote.replaceChildren === 'function') relayNote.replaceChildren();
      else relayNote.textContent = '';
    } else {
      relayNote.hidden = false;
      relayNote.className = `status-relay-note${desc.kind === 'warn' ? ' warn' : ''}`;
      if (typeof relayNote.replaceChildren === 'function' && typeof h === 'function') {
        const actions = makeActions();
        relayNote.replaceChildren(
          h('span', { class: 'status-relay-note-text' }, desc.noteText),
          ...(actions.length ? [h('span', { class: 'status-relay-note-actions' }, ...actions)] : []),
        );
      } else {
        relayNote.textContent = desc.noteText;
      }
    }
  }

  const settingsLabel = labelEl || document.getElementById('settings-relay-note-label');
  const settingsValue = valueEl || document.getElementById('settings-relay-note');
  if (settingsLabel && settingsValue) {
    if (!desc) {
      settingsLabel.hidden = true;
      settingsValue.hidden = true;
      if (typeof settingsValue.replaceChildren === 'function') settingsValue.replaceChildren();
      else settingsValue.textContent = '';
    } else {
      settingsLabel.hidden = false;
      settingsValue.hidden = false;
      settingsLabel.textContent = desc.label;
      if (typeof settingsValue.replaceChildren === 'function' && typeof h === 'function') {
        const content = desc.kind === 'error'
          ? h('code', { class: 'err' }, desc.copyText || desc.noteText)
          : h('span', { class: 'status-pill warn' }, desc.noteText);
        const actions = makeActions();
        settingsValue.replaceChildren(
          h('div', { class: 'relay-note-detail' },
            content,
            actions.length ? h('span', { class: 'status-relay-note-actions' }, ...actions) : null,
          ),
        );
      } else {
        settingsValue.textContent = desc.copyText || desc.noteText;
      }
    }
  }
}

function syncRelayRecoveryState({ connected, reconnecting, relayError }) {
  if (connected) {
    const recoveredFromWaitOrError = relayWaitTimedOut || !!localReconnectError || !!lastObservedRelayError;
    relayWaitTimedOut = false;
    localReconnectError = null;
    lastObservedRelayError = null;
    if (typeof dismissToast === 'function') dismissToast(RELAY_RECONNECT_TOAST_KEY);
    if (recoveredFromWaitOrError && !relayReconnectPending && typeof showToast === 'function') {
      showToast('Connected to relay');
    }
    return;
  }
  if (relayError) {
    const hadWaitTimeout = relayWaitTimedOut;
    relayWaitTimedOut = false;
    localReconnectError = null;
    lastObservedRelayError = relayError;
    if (hadWaitTimeout && !relayReconnectPending && typeof showToast === 'function') {
      showToast(`Reconnect failed: ${relayError}`, { error: true, persist: true, key: RELAY_RECONNECT_TOAST_KEY });
    }
    return;
  }
  if (!reconnecting && relayWaitTimedOut) {
    relayWaitTimedOut = false;
    const message = 'Background reconnect stopped while relay is still offline; check Settings for connection details';
    localReconnectError = { message };
    if (!relayReconnectPending && typeof showToast === 'function') {
      showToast(`Reconnect failed: ${message}`, { error: true, persist: true, key: RELAY_RECONNECT_TOAST_KEY });
    }
  }
}

function relayReconnectButton() {
  return h('button', {
    type: 'button',
    class: 'btn relay-reconnect-btn',
    'data-relay-reconnect': true,
    disabled: relayReconnectPending,
    onClick: reconnectRelay,
  }, relayReconnectPending ? 'Connecting...' : 'Reconnect');
}

function syncRelayReconnectButtons(available = true) {
  document.querySelectorAll('[data-relay-reconnect]').forEach((button) => {
    button.disabled = relayReconnectPending || !available;
    button.textContent = relayReconnectPending ? 'Connecting...' : 'Reconnect';
  });
}

async function reconnectRelay() {
  if (relayReconnectPending) return;
  relayReconnectPending = true;
  relayWaitTimedOut = false;
  localReconnectError = null;
  lastObservedRelayError = null;
  if (typeof dismissToast === 'function') dismissToast(RELAY_RECONNECT_TOAST_KEY);
  syncRelayReconnectButtons();
  try {
    const response = await fetch(withBase('/api/reconnect'), {
      method: 'POST',
      headers: { accept: 'application/json' },
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || `HTTP ${response.status}`);
    showToast('Reconnect requested — waiting for relay connection');
    let lastStatus = data?.status ?? null;
    const deadline = Date.now() + 30_000;
    while (Date.now() < deadline) {
      const status = await get('/api/status');
      lastStatus = status;
      const reconnecting = status.relayReconnecting === true;
      const starting = status.relayStarting === true;
      setRelayStatus(
        document.getElementById('status-relay'),
        document.getElementById('status-summary-relay'),
        status.relayConnected,
        { reconnecting, starting },
      );
      if (status.relayConnected) {
        relayWaitTimedOut = false;
        localReconnectError = null;
        lastObservedRelayError = null;
        if (typeof dismissToast === 'function') dismissToast(RELAY_RECONNECT_TOAST_KEY);
        showToast('Connected to relay');
        return;
      }
      if (status.lastConnectError) {
        const err = new Error(status.lastConnectError);
        err.fromBackend = true;
        throw err;
      }
      if (!status.signedIn && !reconnecting) throw new Error('Sign in on the Settings page before reconnecting');
      await new Promise((resolve) => setTimeout(resolve, 1000));
    }
    if (lastStatus?.relayReconnecting === true) {
      relayWaitTimedOut = true;
      showToast(
        'Still connecting to relay after 30 seconds — Twin is continuing to retry in the background.',
        { persist: true, warn: true, key: RELAY_RECONNECT_TOAST_KEY },
      );
      return;
    }
    throw new Error('Relay is still offline after 30 seconds; check Settings for connection details');
  } catch (err) {
    const message = err?.message || String(err);
    if (!err?.fromBackend) {
      localReconnectError = { message };
    } else {
      lastObservedRelayError = message;
    }
    showToast(`Reconnect failed: ${message}`, { error: true, persist: true, key: RELAY_RECONNECT_TOAST_KEY });
  } finally {
    relayReconnectPending = false;
    await refreshStatus();
  }
}

document.getElementById('status-reconnect-btn').addEventListener('click', reconnectRelay);

async function refreshStatus() {
  // /api/twin/status is registered only after a bundle is imported. Before
  // that we fall back to /api/status (the always-on portal endpoint).
  const relay = document.getElementById('status-relay');
  const latencyEl = document.getElementById('status-latency');
  const summaryRelay = document.getElementById('status-summary-relay');
  const countRows = document.querySelectorAll('.status-count-row');
  const repliesRow = document.getElementById('status-replies-row');
  try {
    const homeVersion = typeof homeTabSaveSeq === 'number' ? homeTabSaveSeq : 0;
    const themeVersion = typeof themeSaveSeq === 'number' ? themeSaveSeq : 0;
    const status = await get('/api/twin/status');
    state.twinApiReady = true;
    if (typeof lastBotStatus !== 'undefined' && lastBotStatus?.cfgLoaded === false) {
      lastBotStatus = { ...lastBotStatus, cfgLoaded: true };
    }
    if (typeof setUnconfiguredChrome === 'function') setUnconfiguredChrome(false);
    syncTasksVisibility(status.personalForkEnabled);
    syncSuperSessionVisibility(status.updateChannel);
    if (typeof updateAttendedBanner === 'function') {
      updateAttendedBanner(status.mainSessionAttended === true);
    }
    if (typeof syncHomeTab === 'function' && (typeof homeTabSaveSeq !== 'number' || homeVersion === homeTabSaveSeq)) {
      syncHomeTab(status.consoleHomeTab);
    }
    if (status.consoleTheme !== undefined && typeof syncConsoleTheme === 'function'
      && (typeof themeSaveSeq !== 'number' || (themeVersion === themeSaveSeq && !themeSaving))) {
      syncConsoleTheme(status.consoleTheme);
    }
    const relayConnected = !!status.relay?.connected;
    const relayStarting = !relayConnected
      && (status.relay?.starting === true || status.relay?.details?.starting === true);
    const relayReconnecting = !relayConnected
      && (status.relay?.reconnecting === true || status.relay?.details?.reconnecting === true);
    const relayError = status.relay?.details?.lastConnectError || null;
    if (typeof syncRelayRecoveryState === 'function') {
      syncRelayRecoveryState({ connected: relayConnected, reconnecting: relayReconnecting, relayError });
    }
    setRelayStatus(relay, summaryRelay, relayConnected, { reconnecting: relayReconnecting, starting: relayStarting });
    document.getElementById('status-owner').textContent = status.owner?.upn ?? '—';
    document.getElementById('status-conversations').textContent = status.conversationCount ?? '—';
    document.getElementById('status-main-agents').textContent = status.mainAgentCount ?? '—';
    document.getElementById('status-sub-agents').textContent = status.subAgentCount ?? '—';
    document.getElementById('status-schedules').textContent = status.scheduleCount ?? '—';
    countRows.forEach((row) => { row.hidden = false; });
    repliesRow.hidden = true;
    if (typeof renderRelayStatusNote === 'function') {
      renderRelayStatusNote({ connected: relayConnected, reconnecting: relayReconnecting, starting: relayStarting, relayError });
    } else {
      const relayNote = document.getElementById('status-relay-note');
      relayNote.textContent = relayError ? `Last relay error: ${relayError}` : '';
      relayNote.hidden = !relayError;
    }
    if (status.teamsApp && typeof updateTeamsAppUi === 'function') {
      updateTeamsAppUi({
        ...(lastBotStatus ?? {}),
        botAppId: status.botAppId ?? lastBotStatus?.botAppId ?? null,
        relayPublicBaseUrl: status.relayPublicBaseUrl ?? lastBotStatus?.relayPublicBaseUrl ?? null,
        teamsApp: status.teamsApp,
      });
    }
    updateLatencyPill(latencyEl);
    if (state.routeWaitingForApi && typeof navigate === 'function') {
      state.routeWaitingForApi = false;
      void navigate();
    }
    return;
  } catch (err) {
    state.twinApiReady = false;
    // Fall through to /api/status — twin UI not mounted (no bundle yet).
  }
  try {
    const s = await get('/api/status');
    if (typeof updateTeamsAppUi === 'function') updateTeamsAppUi(s);
    countRows.forEach((row) => { row.hidden = true; });
    repliesRow.hidden = false;
    document.getElementById('status-replies').textContent = s.replyCount ?? 0;
    document.getElementById('status-owner').textContent = s.ownerUpn ?? '—';
    const relayConnected = !!s.relayConnected;
    const relayStarting = !relayConnected && s.relayStarting === true;
    const relayReconnecting = !relayConnected && s.relayReconnecting === true;
    const relayError = s.lastConnectError || null;
    if (typeof syncRelayRecoveryState === 'function') {
      syncRelayRecoveryState({ connected: relayConnected, reconnecting: relayReconnecting, relayError });
    }
    if (typeof renderRelayStatusNote === 'function') {
      renderRelayStatusNote({ connected: relayConnected, reconnecting: relayReconnecting, starting: relayStarting, relayError });
    } else {
      const relayNote = document.getElementById('status-relay-note');
      relayNote.textContent = relayError ? `Last relay error: ${relayError}` : '';
      relayNote.hidden = !relayError;
    }
    if (!s.cfgLoaded) {
      if (typeof setUnconfiguredChrome === 'function') setUnconfiguredChrome(true);
      relay.textContent = 'Not configured';
      relay.className = 'bad';
      summaryRelay.textContent = 'Not configured';
      document.getElementById('status-card').className = 'status-card bad';
      syncRelayReconnectButtons(false);
      if (state.route?.name !== 'settings') {
        window.location.hash = '#/settings';
      }
    } else {
      if (typeof setUnconfiguredChrome === 'function') setUnconfiguredChrome(false);
      setRelayStatus(relay, summaryRelay, relayConnected, { reconnecting: relayReconnecting, starting: relayStarting });
    }
    updateLatencyPill(latencyEl);
  } catch (err) {
    relay.textContent = 'Local agent unavailable';
    relay.className = 'bad';
    summaryRelay.textContent = 'Unavailable';
    document.getElementById('status-card').className = 'status-card bad';
    syncRelayReconnectButtons(false);
    updateLatencyPill(latencyEl);
  }
}

// Shortcut/startup part of the Status card summary. Stashed on the card
// itself so the periodic relay refresh below can re-apply it instead of
// overwriting the summary with the relay label alone.
function setSettingsShortcutSummary(text) {
  const pill = document.getElementById('settings-relay-status');
  const card = pill?.closest('.settings-card');
  if (!card) return;
  if (card.dataset) card.dataset.shortcutSummary = text || '';
  const relaySummary = pill.textContent === 'connected'
    ? 'Connected'
    : pill.textContent === 'starting'
      ? 'Starting…'
      : pill.textContent === 'reconnecting'
        ? 'Reconnecting…'
        : 'Offline';
  setSettingsValue(card, [relaySummary, text]
    .filter(Boolean).join(' · '));
}

function setRelayStatus(detail, summary, connected, opts = {}) {
  const starting = !connected && opts?.starting === true;
  const reconnecting = !connected && !starting && opts?.reconnecting === true;
  const label = connected ? 'Connected' : starting ? 'Starting…' : reconnecting ? 'Reconnecting…' : 'Offline';
  const stateClass = connected ? 'ok' : (starting || reconnecting) ? 'warn' : 'bad';
  detail.textContent = label;
  detail.className = stateClass;
  summary.textContent = label;
  document.getElementById('status-card').className = `status-card ${stateClass}`;
  syncRelayReconnectButtons();
  const settingsRelay = document.getElementById('settings-relay-status');
  if (settingsRelay) {
    settingsRelay.textContent = connected ? 'connected' : starting ? 'starting' : reconnecting ? 'reconnecting' : 'offline';
    settingsRelay.className = `status-pill ${stateClass}`;
    const card = settingsRelay.closest('.settings-card');
    setSettingsValue(card, [label, card?.dataset?.shortcutSummary].filter(Boolean).join(' · '));
  }
}

function updateLatencyPill(el) {
  if (!el) return;
  // Median of last 10 status polls — they're 5 s apart, so this is a ~50 s
  // rolling window. Status calls are tiny GETs, so the number reflects the
  // pure network hop more than payload size. When tunneled, this is the
  // full WAN + WS roundtrip; when direct, it's loopback latency (~1-5 ms).
  const recent = __latencySamples
    .filter((s) => /status/.test(s.path))
    .slice(-10)
    .map((s) => s.ms)
    .sort((a, b) => a - b);
  if (recent.length === 0) {
    el.textContent = '—';
    el.className = '';
    document.getElementById('status-summary-latency').textContent = '—';
    return;
  }
  const med = recent[Math.floor(recent.length / 2)];
  const last = __latencySamples.filter((s) => /status/.test(s.path)).slice(-1)[0]?.ms ?? med;
  const cls = med < 50 ? 'ok' : med < 250 ? '' : 'bad';
  el.textContent = `${med} ms`;
  el.className = cls;
  document.getElementById('status-summary-latency').textContent = `${med} ms`;
  el.title =
    `Direct loopback (127.0.0.1)\n` +
    `Median: ${med}ms · last: ${last}ms · samples: ${recent.length}\n` +
    `(window.__twinLatency for raw samples)`;
}
setInterval(() => { if (isConsoleVisible()) void refreshStatus(); }, 5000);
for (const event of ['visibilitychange', CONSOLE_VISIBILITY_EVENT]) {
  document.addEventListener(event, () => { if (isConsoleVisible()) void refreshStatus(); });
}

// ---- Instance label (distinguish multiple local instances) -----------
// With more than one local twin-main running (e.g. :7321 "Alice's Twin" and
// :7331 "Twin-Test-Bot"), the browser tabs are otherwise both "Twin Console"
// and impossible to tell apart. Put the bot's displayName + port in the tab
// title AND the header brand. Source: /api/status (always-on; has displayName +
// port even before a bundle is imported → falls back to "Twin").
let configurationBotName;
let lastBotStatus = null;
let iconExtractSeq = 0;

const TZ_ICONS = {
  brush: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M16.85 3.15a1.6 1.6 0 0 0-2.26 0L8.97 8.77l2.26 2.26 5.62-5.62a1.6 1.6 0 0 0 0-2.26Zm-6.33 8.6L8.25 9.48 7.9 9.84a2.6 2.6 0 0 0-.73 1.47l-.03.2a1.5 1.5 0 0 1-1.04 1.22l-.2.06A2.73 2.73 0 0 0 4 15.4V17a.5.5 0 0 0 .5.5h1.75c1.6 0 3.03-.98 3.61-2.47l.12-.31a2.5 2.5 0 0 1 .55-.86l.35-.35.63-.63-.99-.13ZM13.88 2.44a2.6 2.6 0 0 1 3.68 3.68l-6.5 6.5-.82.82a1.5 1.5 0 0 0-.33.52l-.12.31A4.87 4.87 0 0 1 6.25 18.5H4.5A1.5 1.5 0 0 1 3 17v-1.6a3.73 3.73 0 0 1 2.66-3.57l.2-.06a.5.5 0 0 0 .34-.4l.03-.2c.1-.74.44-1.42.96-1.94l6.69-6.79Z"/></svg>',
  sparkle: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M7.4 12.8a1.04 1.04 0 0 0 1.59-.51l.45-1.37a2.34 2.34 0 0 1 1.47-1.48l1.4-.45A1.04 1.04 0 0 0 12.25 7l-1.37-.45A2.34 2.34 0 0 1 9.4 5.08l-.46-1.4a1.04 1.04 0 0 0-1.97.02l-.45 1.4a2.34 2.34 0 0 1-1.44 1.45l-1.4.45a1.04 1.04 0 0 0 .02 1.97l1.37.45a2.33 2.33 0 0 1 1.48 1.48l.46 1.4c.07.2.2.38.38.5Zm.1-8.8.45 1.4a3.34 3.34 0 0 0 2.12 2.11l1.4.45h.03l-1.4.45a3.34 3.34 0 0 0-2.12 2.12l-.45 1.38-.46-1.4A3.34 3.34 0 0 0 4.96 8.4l-1.4-.45 1.4-.46A3.34 3.34 0 0 0 7.04 5.4L7.5 4Zm7.1 13.84a.8.8 0 0 0 1.22-.4l.25-.76a1.09 1.09 0 0 1 .68-.68l.77-.25a.8.8 0 0 0-.02-1.52l-.77-.25a1.08 1.08 0 0 1-.68-.68l-.25-.77a.8.8 0 0 0-1.52.01l-.24.77a1.1 1.1 0 0 1-.67.68l-.77.25a.8.8 0 0 0 0 1.52l.77.25c.33.11.58.37.68.69l.25.76c.06.16.16.3.3.4Zm-.1-3.48.1-.28.1.28a2.09 2.09 0 0 0 1.32 1.32l.3.1-.28.1a2.08 2.08 0 0 0-1.33 1.32l-.1.29-.1-.29a2.08 2.08 0 0 0-1.32-1.32l-.29-.1.29-.1c.62-.21 1.1-.7 1.31-1.32Z"/></svg>',
  info: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M10 2a8 8 0 1 1 0 16 8 8 0 0 1 0-16Zm0 1a7 7 0 1 0 0 14 7 7 0 0 0 0-14Zm0 5.5a.5.5 0 0 1 .5.5v4.5a.5.5 0 0 1-1 0V9a.5.5 0 0 1 .5-.5Zm0-2.25a.75.75 0 1 1 0 1.5.75.75 0 0 1 0-1.5Z"/></svg>',
  caution: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M8.68 2.79a1.5 1.5 0 0 1 2.64 0l6.5 12A1.5 1.5 0 0 1 16.5 17h-13a1.5 1.5 0 0 1-1.32-2.21l6.5-12Zm1.76.48a.5.5 0 0 0-.88 0l-6.5 12a.5.5 0 0 0 .44.73h13a.5.5 0 0 0 .44-.73l-6.5-12ZM10.5 14a.5.5 0 1 1-1 0 .5.5 0 0 1 1 0Zm-.5-7a.5.5 0 0 1 .5.5v4a.5.5 0 0 1-1 0v-4A.5.5 0 0 1 10 7Z"/></svg>',
  tip: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M10 2a6 6 0 0 1 3.5 10.87V14.5a.5.5 0 0 1-.5.5H7a.5.5 0 0 1-.5-.5v-1.63A6 6 0 0 1 10 2Zm0 1a5 5 0 0 0-2.75 9.18.5.5 0 0 1 .25.43V14h5v-1.39c0-.17.1-.33.25-.43A5 5 0 0 0 10 3ZM7.5 16.5a.5.5 0 0 1 .5-.5h4a.5.5 0 0 1 0 1H8a.5.5 0 0 1-.5-.5Z"/></svg>',
  open: '<svg class="tz-ext" viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="M6 4a2 2 0 0 0-2 2v8c0 1.1.9 2 2 2h8a2 2 0 0 0 2-2v-2.5a.5.5 0 0 1 1 0V14a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3V6a3 3 0 0 1 3-3h2.5a.5.5 0 0 1 0 1H6Zm5-.5c0-.28.22-.5.5-.5h5c.28 0 .5.22.5.5v5a.5.5 0 0 1-1 0V4.7l-4.15 4.15a.5.5 0 0 1-.7-.7L15.29 4H11.5a.5.5 0 0 1-.5-.5Z"/></svg>',
  dismiss: '<svg viewBox="0 0 20 20" fill="currentColor" aria-hidden="true"><path d="m4.09 4.22.06-.07a.5.5 0 0 1 .63-.06l.07.06L10 9.29l5.15-5.14a.5.5 0 0 1 .63-.06l.07.06c.18.17.2.44.06.63l-.06.07L10.71 10l5.14 5.15c.18.17.2.44.06.63l-.06.07a.5.5 0 0 1-.63.06l-.07-.06L10 10.71l-5.15 5.14a.5.5 0 0 1-.63.06l-.07-.06a.5.5 0 0 1-.06-.63l.06-.07L9.29 10 4.15 4.85a.5.5 0 0 1-.06-.63l.06-.07Z"/></svg>',
};

function tzIconEl(name, cls) {
  const span = h('span', { class: cls });
  span.innerHTML = TZ_ICONS[name] || '';
  return span;
}

function teamsAppSummaryText(teamsApp) {
  if (!teamsApp) return 'Download from Portal to install or update in Teams';
  if (teamsApp.updateAvailable && teamsApp.latestVersion && teamsApp.acknowledgedVersion) {
    return `Update available: v${teamsApp.acknowledgedVersion} → v${teamsApp.latestVersion}`;
  }
  if (teamsApp.needsConfirmation && teamsApp.latestVersion) {
    return `Latest v${teamsApp.latestVersion} (not confirmed uploaded)`;
  }
  if (teamsApp.latestVersion) {
    return `Up to date (v${teamsApp.latestVersion})`;
  }
  if (teamsApp.acknowledgedVersion) {
    return `Uploaded v${teamsApp.acknowledgedVersion} (latest not reported by relay)`;
  }
  return 'Download from Portal to install or update in Teams';
}

async function saveTeamsAppPreference(action, version, triggerBtn) {
  if (!version) return false;
  if (triggerBtn) triggerBtn.disabled = true;
  try {
    const res = await post(`/api/teams-app/${action}`, { version });
    updateTeamsAppUi(res.status);
    if (action === 'acknowledge') {
      showToast(`Marked Teams app package v${version} as uploaded`);
      if (state.route?.name === 'settings') await renderSettings();
    }
    return true;
  } catch (err) {
    if (triggerBtn) triggerBtn.disabled = false;
    const message = action === 'acknowledge' ? 'Could not update Teams package status' : 'Could not dismiss banner';
    showToast(`${message}: ${err.message}`, { error: true });
    return false;
  }
}

function teamsAppSettingsActions(status, prefix) {
  const zipUrl = portalBotUrlFromStatus(status, 'teams-zip');
  if (!zipUrl) return [];
  const zipLink = h('a', {
    href: zipUrl, target: '_blank', rel: 'noopener',
    class: (status.teamsApp?.updateAvailable || status.teamsApp?.needsConfirmation) ? 'primary-link' : 'btn',
    'data-action': `${prefix}-download-teams-zip`,
  }, 'Download Teams zip ↗');
  wireExternalLink(zipLink);
  const actions = [zipLink, h('button', {
    type: 'button', class: 'btn', 'data-action': `${prefix}-teams-zip-steps`,
    onclick: () => openTeamsAppUploadGuide(status),
  }, 'Upload steps')];
  if (status.teamsApp?.latestVersion && (status.teamsApp.updateAvailable || status.teamsApp.needsConfirmation)) {
    const ackBtn = h('button', {
      type: 'button', class: 'btn', 'data-action': `${prefix}-acknowledge-teams-zip`,
      onclick: () => saveTeamsAppPreference('acknowledge', status.teamsApp.latestVersion, ackBtn),
    }, `I’ve uploaded v${status.teamsApp.latestVersion}`);
    actions.push(ackBtn);
  }
  return actions;
}

function openTeamsAppUploadGuide(statusLike) {
  const s = statusLike ?? lastBotStatus ?? {};
  const teamsApp = s.teamsApp ?? null;
  const zipUrl = portalBotUrlFromStatus(s, 'teams-zip');
  const versionText = teamsApp?.latestVersion ? `v${teamsApp.latestVersion}` : 'the latest package';
  const noteEl = (kind, iconName, contentNodes) => {
    const iconWrap = h('span');
    iconWrap.innerHTML = TZ_ICONS[iconName];
    return h('div', { class: `tz-note tz-note--${kind}` }, iconWrap.firstChild, h('span', {}, ...contentNodes));
  };
  const tipIconWrap = h('span');
  tipIconWrap.innerHTML = TZ_ICONS.tip;
  const body = h('div', {},
    h('ol', { class: 'tz-steps' },
      h('li', { class: 'tz-step' }, h('div', { class: 'tz-step__main' },
        h('div', { class: 'tz-step__title' }, 'Download the updated ', h('span', { class: 'tz-code' }, '.zip'), ' from Portal'),
        h('div', { class: 'tz-step__desc' }, 'Use ', h('span', { class: 'tz-ui' }, 'Download zip'), ' below or on the banner.'))),
      h('li', { class: 'tz-step' }, h('div', { class: 'tz-step__main' },
        h('div', { class: 'tz-step__title' }, 'Open ', h('span', { class: 'tz-ui' }, 'Apps'), ' → ', h('span', { class: 'tz-ui' }, 'Manage your apps')),
        h('div', { class: 'tz-step__desc' }, h('span', { class: 'tz-ui' }, 'Apps'), ' is in the Teams left rail (labeled ', h('span', { class: 'tz-ui' }, 'Store'), ' in newer Teams). ', h('span', { class: 'tz-ui' }, 'Manage your apps'), ' is at the bottom-left, or under the settings gear at the top-right.'))),
      h('li', { class: 'tz-step' }, h('div', { class: 'tz-step__main' },
        h('div', { class: 'tz-step__title' }, 'Select ', h('span', { class: 'tz-ui' }, 'Upload an app'), ' → ', h('span', { class: 'tz-ui' }, 'Upload a custom app')),
        noteEl('caution', 'caution', ['Don’t choose ', h('strong', {}, 'Submit an app to your org'), ' — that sends it for admin review instead of installing it for you.']))),
      h('li', { class: 'tz-step' }, h('div', { class: 'tz-step__main' },
        h('div', { class: 'tz-step__title' }, 'Pick the ', h('span', { class: 'tz-code' }, '.zip'), ', then select ', h('span', { class: 'tz-ui' }, 'Add'), ' or ', h('span', { class: 'tz-ui' }, 'Update')),
        noteEl('info', 'info', [h('strong', {}, 'No need to remove'), ' the existing app first — Update replaces it in place.']))),
      h('li', { class: 'tz-step' }, h('div', { class: 'tz-step__main' },
        h('div', { class: 'tz-step__title' }, 'Wait for ', h('span', { class: 'tz-ui' }, 'Added successfully!'), ' → ', h('span', { class: 'tz-ui' }, 'Open')),
        h('div', { class: 'tz-step__desc' }, 'Then select ', h('span', { class: 'tz-ui' }, 'I’ve uploaded'), ' here to hide this reminder.'))),
    ),
    h('div', { class: 'tz-tip' },
      tipIconWrap.firstChild,
      h('div', {},
        h('p', {}, 'Still seeing the old bot name? Microsoft Teams caches bot names on message headers and existing 1:1 chats for 24+ hours after uploading. Check Teams Web, clear the Teams desktop cache, or remove and re-add the app.'),
        h('p', {}, 'Still seeing old slash commands or tabs? Reopen the chat or restart Teams — it caches the previous app.'),
        h('p', {}, 'This is separate from local Twin code updates, which don’t need a new zip.')),
    ),
  );
  const foot = h('div', { class: 'tz-dialog-foot' });
  if (zipUrl) {
    const dlLink = h('a', {
      href: zipUrl,
      target: '_blank',
      rel: 'noopener',
      class: 'tz-btn tz-btn--outline tz-btn--lg',
      'aria-label': 'Download zip from Portal (opens in a new tab)',
    }, 'Download zip');
    dlLink.insertAdjacentHTML('beforeend', TZ_ICONS.open);
    wireExternalLink(dlLink);
    foot.appendChild(dlLink);
  }
  foot.appendChild(h('span', { class: 'tz-spacer' }));
  const closeBtn = h('button', { type: 'button', class: 'tz-btn tz-btn--outline tz-btn--lg', onclick: () => modal.close() }, 'Close');
  foot.appendChild(closeBtn);
  if (teamsApp?.latestVersion && (teamsApp.updateAvailable || teamsApp.needsConfirmation)) {
    const ackBtn = h('button', {
      type: 'button',
      class: 'tz-btn primary-link tz-btn--lg',
      onclick: async () => {
        if (await saveTeamsAppPreference('acknowledge', teamsApp.latestVersion, ackBtn)) modal.close();
      },
    }, 'I’ve uploaded');
    foot.appendChild(ackBtn);
  }
  body.appendChild(foot);
  const modal = openModal({
    title: 'Upload the app package to Teams',
    subtitle: `Install ${versionText} as a custom app. Takes about a minute.`,
    bodyNode: body,
    width: 'min(560px, calc(100vw - 32px))',
    initialFocus: closeBtn,
  });
}

const ATTENDED_MODE_CONFIRM_MESSAGE = [
  'Main-session Attended mode is debug-only and not recommended for routine use, especially in shared group chats or channels.',
  '',
  'While enabled, main sessions intentionally skip:',
  '• External tool permissions (ExternalToolGate)',
  '• Open / Guarded steering (falls back to sequential FIFO)',
  '• Outbound Reviewer checks and automatic rejection retries',
  '',
  'Inbound access rules (enabled toggle, allowlist / blocklist) remain active. Continue only if you accept responsibility for sessions started in this mode.',
].join('\n');

function updateAttendedBanner(enabled) {
  const banner = document.getElementById('attended-mode-banner');
  if (!banner) return;
  const shouldShow = enabled === true;
  if (!shouldShow) {
    banner.hidden = true;
    banner.replaceChildren();
    delete banner.dataset.renderKey;
    return;
  }
  if (!banner.hidden && banner.dataset.renderKey === 'on') return;
  banner.dataset.renderKey = 'on';
  const icon = h('span', { class: 'am-banner__icon', 'aria-hidden': 'true' });
  icon.innerHTML = '<svg viewBox="0 0 16 16" width="18" height="18" focusable="false" fill="currentColor"><path d="M6.457 1.047c.659-1.234 2.427-1.234 3.086 0l6.082 11.378A1.75 1.75 0 0 1 14.082 15H1.918a1.75 1.75 0 0 1-1.543-2.575Zm1.763.707a.25.25 0 0 0-.44 0L1.698 13.132a.25.25 0 0 0 .22.368h12.164a.25.25 0 0 0 .22-.368Zm.53 3.996v2.5a.75.75 0 0 1-1.5 0v-2.5a.75.75 0 0 1 1.5 0ZM9 11a1 1 0 1 1-2 0 1 1 0 0 1 2 0Z"/></svg>';
  const settingsLink = h('a', {
    href: '#/settings?setting=main-launch',
    class: 'am-banner__link',
  }, 'Launch settings');
  banner.replaceChildren(
    h('section', { class: 'am-banner' },
      icon,
      h('div', { class: 'am-banner__body' },
        h('strong', { class: 'am-banner__title' }, 'Debug-only Attended mode enabled'),
        h('span', { class: 'am-banner__msg' }, 'Main sessions skip tool permissions, steering, and outbound review. Not recommended for shared chats.'),
      ),
      h('div', { class: 'am-banner__actions' }, settingsLink),
    ),
  );
  banner.hidden = false;
}

function updateTeamsAppUi(statusLike) {
  if (!statusLike) return;
  lastBotStatus = { ...(lastBotStatus ?? {}), ...statusLike };
  const banner = document.getElementById('teams-app-banner');
  if (!banner) return;
  const teamsApp = lastBotStatus.teamsApp;
  const zipUrl = portalBotUrlFromStatus(lastBotStatus, 'teams-zip');
  const shouldShow = lastBotStatus.cfgLoaded !== false
    && !!zipUrl
    && !!teamsApp?.latestVersion
    && !teamsApp.bannerDismissed
    && (teamsApp.updateAvailable || teamsApp.needsConfirmation);
  if (!shouldShow) {
    banner.hidden = true;
    banner.replaceChildren();
    return;
  }
  const key = `${teamsApp.latestVersion}|${teamsApp.acknowledgedVersion ?? ''}|${teamsApp.updateReason ?? ''}|${teamsApp.updateAvailable}|${teamsApp.needsConfirmation}|${zipUrl}`;
  if (!banner.hidden && banner.dataset.renderKey === key) return;
  banner.dataset.renderKey = key;

  const kind = teamsApp.updateReason === 'branding'
    ? 'branding'
    : teamsApp.updateAvailable
      ? 'manifest'
      : 'unconfirmed';
  const copy = kind === 'branding'
    ? { icon: 'brush', title: 'Bot name or icon changed', msg: 'Upload the new zip to show it in Teams.', primary: 'Download zip' }
    : kind === 'manifest'
      ? { icon: 'sparkle', title: 'New Teams app package', msg: 'Upload it to get the latest Teams features.', primary: 'Download zip' }
      : { icon: 'info', title: 'Teams app package available', msg: 'Not uploaded yet? Download it and upload once.', primary: 'Download Teams zip' };

  const verText = teamsApp.updateAvailable
    ? `v${teamsApp.acknowledgedVersion} → v${teamsApp.latestVersion}`
    : `v${teamsApp.latestVersion}`;
  const verAria = teamsApp.updateAvailable
    ? `Version v${teamsApp.acknowledgedVersion} to v${teamsApp.latestVersion}`
    : `Version v${teamsApp.latestVersion}`;

  const ackBtn = h('button', {
    type: 'button',
    class: 'tz-btn tz-btn--outline',
    'data-action': 'acknowledge-teams-zip',
    onclick: () => saveTeamsAppPreference('acknowledge', teamsApp.latestVersion, ackBtn),
  }, 'I’ve uploaded');

  const stepsBtn = h('button', {
    type: 'button',
    class: 'tz-btn tz-btn--outline',
    'data-action': 'teams-zip-steps',
    'aria-haspopup': 'dialog',
    onclick: () => openTeamsAppUploadGuide(lastBotStatus),
  }, 'Upload steps');

  const dlLink = h('a', {
    href: zipUrl,
    target: '_blank',
    rel: 'noopener',
    class: 'tz-btn primary-link',
    'data-action': 'download-teams-zip',
    'aria-label': `${copy.primary} from Portal (opens in a new tab)`,
  }, copy.primary);
  dlLink.insertAdjacentHTML('beforeend', TZ_ICONS.open);
  wireExternalLink(dlLink);

  const dismissBtn = h('button', {
    type: 'button',
    class: 'tz-btn tz-btn--icon tz-banner__dismiss',
    'data-action': 'dismiss-teams-zip-banner',
    'aria-label': 'Hide until the next version',
    title: 'Hide until the next version',
    onclick: () => saveTeamsAppPreference('dismiss', teamsApp.latestVersion, dismissBtn),
  });
  dismissBtn.innerHTML = TZ_ICONS.dismiss;

  banner.replaceChildren(
    h('section', { class: 'tz-banner', role: 'status', 'aria-label': 'Teams app package update' },
      tzIconEl(copy.icon, 'tz-banner__icon'),
      h('div', { class: 'tz-banner__body' },
        h('strong', { class: 'tz-banner__title' }, copy.title),
        h('span', { class: 'tz-banner__ver', 'aria-label': verAria }, verText),
        h('span', { class: 'tz-banner__msg' }, copy.msg),
      ),
      h('div', { class: 'tz-banner__actions' }, ackBtn, stepsBtn, dlLink),
      dismissBtn,
    ),
  );
  banner.hidden = false;
}

function setUnconfiguredChrome(unconfigured) {
  document.documentElement?.classList?.toggle('console-unconfigured', Boolean(unconfigured));
}

async function applyInstanceLabel(status) {
  let name = 'Twin';
  let port = location.port || '';
  let relayUrl = '';
  let iconUrl = '';
  let statusLoaded = false;
  try {
    const s = status ?? await get('/api/status');
    statusLoaded = true;
    if (s && typeof s.cfgLoaded === 'boolean') setUnconfiguredChrome(!s.cfgLoaded);
    configurationBotName = s?.displayName || s?.botAppId;
    const portalLink = document.getElementById('portal-external-link');
    updatePortalLink(portalLink, s);
    wireExternalLink(portalLink);
    updateTeamsAppUi(s);
    if (s && s.displayName) name = s.displayName;
    if (s && s.port) port = String(s.port);
    if (s && s.relayUrl) relayUrl = String(s.relayUrl);
    if (s && s.iconUrl) iconUrl = withBase(String(s.iconUrl));
  } catch {
    /* onboarding / not reachable — keep defaults */
  }
  const alias = inferRelayEnvFromUrl(relayUrl);
  const aliasTag = alias ? `[${alias}] ` : '';
  const portTag = port ? ` :${port}` : '';
  // Tab title: keep any leading dirty marker ("● ") that updateDirty() manages.
  const dirty = document.title.startsWith('● ');
  document.title = `${dirty ? '● ' : ''}${aliasTag}${name}${portTag} — Twin Console`;
  // Header brand.
  const brand = document.querySelector('header .brand');
  if (brand) {
    brand.textContent = '';
    if (alias) {
      const badge = document.createElement('span');
      badge.className = `env-badge env-${alias}`;
      badge.textContent = alias;
      brand.appendChild(badge);
      brand.appendChild(document.createTextNode(' '));
    }
    const extractSeq = ++iconExtractSeq;
    if (iconUrl) {
      const icon = document.createElement('img');
      icon.className = 'bot-icon';
      icon.alt = '';
      const syncAvatarAccent = () => {
        if (extractSeq !== iconExtractSeq) return;
        window.__twinTheme?.setAvatarAccent(window.__twinTheme.extractImageColor(icon), iconUrl);
      };
      icon.addEventListener('load', syncAvatarAccent, { once: true });
      icon.addEventListener('error', () => {
        if (extractSeq !== iconExtractSeq) return;
        window.__twinTheme?.setAvatarAccent(null);
      }, { once: true });
      icon.src = iconUrl;
      if (icon.complete && icon.naturalWidth > 0) syncAvatarAccent();
      brand.appendChild(icon);
    } else if (statusLoaded) {
      window.__twinTheme?.setAvatarAccent(null);
    }
    const instanceName = document.createElement('span');
    instanceName.className = 'instance-name';
    instanceName.textContent = name;
    brand.appendChild(instanceName);
    if (port) {
      const tag = document.createElement('span');
      tag.className = 'muted';
      tag.textContent = ` :${port}`;
      brand.appendChild(tag);
    }
  }
  let favicon = document.querySelector('link[rel="icon"]');
  if (iconUrl) {
    if (!favicon) {
      favicon = document.createElement('link');
      favicon.rel = 'icon';
      document.head.appendChild(favicon);
    }
    favicon.type = 'image/png';
    favicon.href = iconUrl;
  } else {
    favicon?.remove();
  }
}
applyInstanceLabel();

// ---- Restart Copilot CLI (header button) ----------------------------
// Explicitly restart owned main TUI servers and the shared headless runtime.
(function wireRestartCopilot() {
  const btn = document.getElementById('restart-copilot-btn');
  if (!btn) return;
  btn.addEventListener('click', async () => {
    const ok = await confirmDialog(
      'Restart Copilot?\n\n' +
      'Restarts this bot’s main Copilot sessions and shared Copilot runtime, ' +
      'loading saved launch settings and global plugins and skills.\n\n' +
      'Replies in progress in this bot’s conversations and test chats will stop, ' +
      'and sub-agents in the shared runtime will be interrupted. Loaded sessions are ' +
      'reloaded, but interrupted tasks are not run again. Other bots are not affected.\n\nContinue?',
    );
    if (!ok) return;
    btn.disabled = true;
    const previousContent = [...btn.childNodes];
    btn.textContent = 'Restarting…';
    try {
      const r = await post('/api/twin/sdk-cli-restart');
      showToast(
        `Copilot restarted: ${r.resumedConvWorkers}/${r.convWorkers} conversations and ` +
        `${r.resumedTestChatWorkers}/${r.testChatWorkers} test chats reloaded. Interrupted tasks were not run again.`,
      );
    } catch (err) {
      showToast(`Could not restart Copilot: ${err.message}`, { error: true });
    } finally {
      btn.disabled = false;
      btn.replaceChildren(...previousContent);
    }
  });
})();

// ---- Restart this Twin process (header button) -----------------------
(function wireRestartTwin() {
  const btn = document.getElementById('restart-twin-btn');
  if (!btn) return;
  btn.addEventListener('click', async () => {
    if (!await confirmDialog(
      'The Console disconnects while Twin restarts, then tries to reconnect.\n' +
      'Active replies may be interrupted, and queued messages won\'t replay.\n\n' +
      'Unsaved Console edits will be lost. Saved settings and history are kept.',
      { title: 'Restart Twin for this bot?', confirmLabel: 'Restart Twin', danger: true },
    )) return;
    btn.disabled = true;
    const previousContent = [...btn.childNodes];
    btn.textContent = 'Restarting…';
    let restarting = false;
    try {
      const receipt = await post('/api/restart', { confirmed: true });
      restarting = true;
      main.replaceChildren(h('section', { class: 'page console-page' },
        h('h1', {}, 'Restarting Twin'),
        h('p', { role: 'status' }, 'The Console will reconnect and reload when this bot is ready. Interrupted work is not replayed automatically.')));
      await waitForTwinRestart(withBase('/api/healthz'), receipt);
      window.location.reload();
    } catch (error) {
      const message = `Could not restart Twin: ${error.message}`;
      if (restarting) main.replaceChildren(h('p', { role: 'alert' }, message));
      showToast(message, { error: true });
    } finally {
      btn.disabled = false;
      btn.replaceChildren(...previousContent);
    }
  });
})();

// ---- SSE management -------------------------------------------------

function openSse(channel, conversationId, onFrame, onOpen) {
  closeSse(channel);
  const url = `/api/twin/stream/${channel}` + (conversationId ? `?conv=${encodeURIComponent(conversationId)}` : '');
  const es = new EventSource(withBase(url));
  if (onOpen) es.addEventListener('open', onOpen);
  es.addEventListener(channel, (e) => {
    try { onFrame(JSON.parse(e.data)); } catch { /* ignore */ }
  });
  es.onerror = () => {
    if (es.readyState !== EventSource.CLOSED || channel !== 'commands') return;
    void fetch(withBase('/api/status'))
      .catch(() => {})
      .finally(() => {
        if (state.sse[channel] === es) {
          setTimeout(() => {
            if (state.sse[channel] === es) openSse(channel, conversationId, onFrame, onOpen);
          }, 5_000);
        }
      });
  };
  state.sse[channel] = es;
}

function closeSse(channel) {
  if (channel) {
    if (state.sse[channel]) { state.sse[channel].close(); state.sse[channel] = null; }
  } else {
    for (const k of Object.keys(state.sse)) {
      if (state.sse[k]) { state.sse[k].close(); state.sse[k] = null; }
    }
  }
}

// ---- Conversations list --------------------------------------------

async function renderConversationsList() {
  const rows = await get('/api/twin/conversations');
  const topRows = rows.filter((row) => !row.isThread && !row.chatParentId && !row.personalScopeId);
  main.innerHTML = '';
  const kindIcon = (kind) => {
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('class', 'conversation-kind-icon');
    svg.setAttribute('viewBox', '0 0 20 20');
    svg.setAttribute('aria-hidden', 'true');
    const paths = kind === 'channel'
      ? ['M7 3 5 17M15 3l-2 14M3 8h14M2 13h14']
      : ['M3.5 4.5h13v9h-7l-4 3v-3h-2z', 'M7 8h6M7 10.5h4'];
    for (const d of paths) {
      const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
      path.setAttribute('d', d);
      svg.appendChild(path);
    }
    return svg;
  };
  const tableBody = h('tbody');
  let kindFilter = 'all';
  let sortKey = 'lastEventAt';
  let sortDirection = 'desc';
  const sortHeaders = new Map();
  const defaultSortDirection = (key) =>
    ['children', 'events', 'members', 'pending', 'lastEventAt'].includes(key) ? 'desc' : 'asc';
  const sortableHeader = (key, label, attrs = {}) => {
    const th = h('th', { ...attrs, 'aria-sort': key === sortKey ? 'descending' : 'none' });
    const indicator = h('span', { class: 'sort-indicator', 'aria-hidden': 'true' }, key === sortKey ? '↓' : '↕');
    const button = h('button', {
      type: 'button',
      class: 'table-sort',
      title: key === 'index'
        ? 'Sort by original API order; row numbers remain visible ordinals'
        : `Sort by ${label}`,
      onclick: () => {
        if (sortKey === key) sortDirection = sortDirection === 'asc' ? 'desc' : 'asc';
        else {
          sortKey = key;
          sortDirection = defaultSortDirection(key);
        }
        renderRows();
      },
    }, label, indicator);
    th.appendChild(button);
    sortHeaders.set(key, { th, indicator });
    return th;
  };
  const renderRows = () => {
    const visible = sortConversationRows(
      topRows.filter((row) =>
        kindFilter === 'all'
        || (kindFilter === 'channel' ? row.kind === 'channel' : row.kind !== 'channel')),
      sortKey,
      sortDirection,
    );
    for (const [key, header] of sortHeaders) {
      const active = key === sortKey;
      header.th.setAttribute('aria-sort', active ? (sortDirection === 'asc' ? 'ascending' : 'descending') : 'none');
      header.indicator.textContent = active ? (sortDirection === 'asc' ? '↑' : '↓') : '↕';
    }
    tableBody.innerHTML = '';
    visible.forEach((r, visibleIndex) => {
      const ownerBadge = h('span', { class: 'owner-badge', title: 'Added by the owner' }, 'owner');
      const addedByCell = r.addedByName
        ? h('td', { class: 'small col-owner' }, r.addedByName, ...(r.addedByIsOwner ? [' ', ownerBadge] : []))
        : r.addedByIsOwner
          ? h('td', { class: 'small col-owner' }, ownerBadge)
          : h('td', { class: 'small muted col-owner' }, '—');
      const toggleBtn = h('button', {
        class: r.enabled ? 'pill-toggle on' : 'pill-toggle off',
        title: r.enabled ? 'Enabled — click to disable' : 'Disabled — click to enable',
      }, r.enabled ? 'On' : 'Off');
      toggleBtn.addEventListener('click', async (e) => {
        e.stopPropagation();
        const next = !r.enabled;
        toggleBtn.disabled = true;
        try {
          await patch(`/api/twin/conversations/${encodeURIComponent(r.id)}`, { enabled: next });
          r.enabled = next;
          toggleBtn.textContent = next ? 'On' : 'Off';
          toggleBtn.className = next ? 'pill-toggle on' : 'pill-toggle off';
          toggleBtn.title = next ? 'Enabled — click to disable' : 'Disabled — click to enable';
          showToast(next ? 'Chat enabled' : 'Chat disabled');
        } catch (err) {
          showToast('Toggle failed: ' + err.message, { error: true });
        } finally {
          toggleBtn.disabled = false;
        }
      });
      const isChannel = r.kind === 'channel';
      const kindLabel = isChannel ? 'Channel' : 'Chat';
      const childDescription = isChannel
        ? `${r.childCount} children: ${r.threadCount} Channel Threads and ${r.testChatCount} sandbox Chats`
        : `${r.childCount} Chats: 1 Production Chat${r.threadCount ? `, ${r.threadCount} message threads` : ''} and ${r.testChatCount} Test chats`;
      tableBody.appendChild(h('tr', {
          style: 'cursor:pointer',
          onclick: (event) => {
            if (event.target.closest('a, button')) return;
            window.location.hash = `#/conversations/${encodeURIComponent(r.id)}`;
          },
        },
        h('td', { class: 'col-index' }, String(visibleIndex + 1)),
        h('td', { class: 'col-primary' },
          h('a', { href: `#/conversations/${encodeURIComponent(r.id)}`, class: 'conversation-link' },
            conversationTitle(r) || '(unnamed)'),
          ...(isChannel && r.channelMetadata && r.channelMetadata.channelName !== r.displayName ? [h('div', { class: 'small muted' },
            `${r.channelMetadata.teamName || 'Unknown team'} / ${r.channelMetadata.channelName
              || (r.channelMetadata.channelNameStatus === 'default' ? 'Default channel (name omitted)' : 'Unknown channel')}`)] : [])),
        h('td', { class: 'small col-kind' },
          h('span', { class: 'conversation-kind' },
            kindIcon(r.kind),
            kindLabel,
            ...(r.kind === 'personal'
              ? [h('span', { class: 'conversation-kind-tag', title: 'Personal direct chat' }, '1:1')]
              : []))),
        h('td', {
          class: 'col-children col-number',
          title: childDescription,
          'aria-label': childDescription,
        }, String(r.childCount)),
        addedByCell,
        h('td', { class: 'col-status' }, toggleBtn),
        h('td', { class: 'col-number' }, String(r.eventCount)),
        h('td', {
          class: 'col-number col-members',
          title: r.memberCount > 0 || r.membersFetchedAt != null
            ? 'Locally cached identities for this chat or shared channel roster, including observed increments; not a remote team or global-user total.'
            : 'No cached identities and no successful remote snapshot yet.',
        }, r.memberCount > 0 || r.membersFetchedAt != null ? String(r.memberCount) : '—'),
        h('td', { class: 'col-number' },
          r.pendingDepth > 0
            ? h('span', { class: 'status-cell skipped_no_output' }, String(r.pendingDepth))
            : '0'),
        h('td', { class: 'small muted col-time' }, fmtTs(r.lastEventAt)),
      ));
    });
  };
  const filterButtons = ['all', 'chat', 'channel'].map((kind) => {
    const label = kind === 'all' ? 'All' : kind === 'chat' ? 'Chat' : 'Channel';
    const button = h('button', {
      type: 'button',
      class: `conversation-filter${kind === 'all' ? ' active' : ''}`,
      'aria-pressed': kind === 'all' ? 'true' : 'false',
      title: `Show ${label.toLowerCase()} conversations`,
    }, ...(kind === 'all' ? [] : [kindIcon(kind)]), label);
    button.addEventListener('click', () => {
      kindFilter = kind;
      for (const peer of filterButtons) {
        const active = peer === button;
        peer.classList.toggle('active', active);
        peer.setAttribute('aria-pressed', String(active));
      }
      renderRows();
    });
    return button;
  });
  const headerRow = h('tr', {},
    sortableHeader('index', 'No.', { class: 'col-index' }),
    sortableHeader('name', 'Display name', { class: 'col-primary' }),
    sortableHeader('kind', 'Kind', { class: 'col-kind' }),
    sortableHeader('children', 'Threads / Chats', {
      class: 'col-children col-number',
      title: 'Channels: Threads plus sandbox Chats. Chats: Production Chat, message threads and Test chats.',
    }),
    sortableHeader('owner', 'Added by', { class: 'col-owner' }),
    h('th', { class: 'col-status' }, 'Enabled'),
    sortableHeader('events', 'Events', { class: 'col-number' }),
    sortableHeader('members', 'Members', {
      class: 'col-number col-members',
      title: 'Local cached identity count shared by posts in this channel; excludes global fallback users.',
    }),
    sortableHeader('pending', 'Pending', { class: 'col-number' }),
    sortableHeader('lastEventAt', 'Last event', { class: 'col-time' }),
  );
  const page = h('div', { class: 'page console-page conversations-page' },
    h('div', { class: 'conversation-list-heading' },
      h('h1', {}, 'Conversations'),
      h('div', { class: 'conversation-filters', role: 'group', 'aria-label': 'Filter conversations by kind' },
        ...filterButtons)),
    topRows.length === 0
      ? h('div', { class: 'empty-state' },
          'No conversations yet.',
          h('div', { class: 'small' }, 'Send a message to the Twin bot in Teams to register a chat.'))
      : h('table', { class: 'console-table conversations-table' },
          h('thead', {}, headerRow),
          tableBody,
        ),
  );
  main.appendChild(page);
  renderRows();
}

// ---- Personal task threads -----------------------------------------

const taskStatusLabel = (status) => ({
  pending: 'Pending',
  recovering: 'Recovering',
  active: 'Active',
  reporting: 'Reporting',
  completed: 'Completed',
  failed: 'Needs attention',
}[status] || status);

function taskStatusClass(status, archived = false) {
  if (archived) return 'completed';
  if (status === 'completed') return 'completed';
  if (status === 'failed') return 'failed';
  if (status === 'pending' || status === 'recovering' || status === 'reporting') return 'waiting';
  return 'active';
}

function taskOptions(status) {
  if (status === 'completed') {
    return [
      ['Review the completed result and make the requested improvements.', 'Revise the result'],
      ['Continue this completed task with the most useful follow-up work.', 'Handle a follow-up'],
      ['Summarize the final result, key decisions, and any remaining follow-up.', 'Summarize the outcome'],
    ];
  }
  return [
    ['Continue this task from the current state.', 'Continue working'],
    ['Review the current state and tell me what is complete, what remains, and any blockers.', 'Check progress'],
    ['Finish the remaining work autonomously and report the final result through the handoff.', 'Finish and report'],
  ];
}

function taskResultText(result) {
  if (!result?.blocks) return '';
  return result.blocks.map((block) =>
    typeof block === 'string' ? block : block?.fallbackText || '').filter(Boolean).join('\n\n');
}

function taskBoardStatusSelect(task, onUpdated) {
  const select = h('select', {
    'aria-label': `Task #${task.handoffId} board status`,
  },
  h('option', { value: 'open' }, 'Open'),
  h('option', { value: 'archived' }, 'Archived'));
  select.value = task.archivedAt ? 'archived' : 'open';
  select.addEventListener('change', async () => {
    const previous = task.archivedAt ? 'archived' : 'open';
    select.disabled = true;
    try {
      const result = await patch(`/api/twin/personal-tasks/${encodeURIComponent(task.eventId)}/status`, {
        status: select.value,
      });
      Object.assign(task, result.task);
      showToast(`Task #${task.handoffId} status set to ${select.value === 'archived' ? 'Archived' : 'Open'}`);
      await onUpdated();
    } catch (error) {
      select.value = previous;
      select.disabled = false;
      showToast(`Task status update failed: ${error.message}`, { error: true });
    }
  });
  return select;
}

async function renderPersonalTasks() {
  const data = await get('/api/twin/personal-tasks');
  if (!syncTasksVisibility(data.personalForkEnabled)) return;
  main.innerHTML = '';
  let filter = 'open';
  const list = h('div', { class: 'task-list' });
  const filters = ['open', 'completed', 'archived', 'all'].map((value) => {
    const button = h('button', {
      type: 'button',
      class: `task-filter${value === filter ? ' active' : ''}`,
      'aria-pressed': value === filter ? 'true' : 'false',
    }, value === 'open' ? 'Open' : value === 'completed' ? 'Completed' : value === 'archived' ? 'Archived' : 'All');
    button.addEventListener('click', () => {
      filter = value;
      for (const peer of filters) {
        const active = peer === button;
        peer.classList.toggle('active', active);
        peer.setAttribute('aria-pressed', String(active));
      }
      renderList();
    });
    return button;
  });
  const renderList = () => {
    const tasks = data.tasks.filter((task) =>
      filter === 'all'
      || (filter === 'completed' ? task.status === 'completed' && !task.archivedAt
        : filter === 'archived' ? !!task.archivedAt
          : task.status !== 'completed' && !task.archivedAt));
    list.replaceChildren(...(tasks.length ? tasks.map((task) => {
      const actions = [];
      if (task.source.teamsUrl) {
        const requestLink = h('a', {
          href: task.source.teamsUrl,
          target: '_blank',
          rel: 'noopener',
        }, 'Goto Request Chat');
        wireExternalLink(requestLink);
        actions.push(requestLink);
      }
      if (task.threadTeamsUrl) {
        const threadLink = h('a', {
          href: task.threadTeamsUrl,
          target: '_blank',
          rel: 'noopener',
        }, 'Goto Task Thread');
        wireExternalLink(threadLink);
        actions.push(threadLink);
      }
      if (data.personalForkEnabled) {
        actions.push(taskBoardStatusSelect(task, () => renderList()));
      }
      return h('article', { class: 'task-list-card' },
        h('a', {
          class: 'task-list-open',
          href: `#/tasks/${encodeURIComponent(task.threadId || task.eventId)}`,
        },
        h('div', { class: 'task-list-head' },
          h('strong', { class: 'mono' }, `#${task.handoffId}`),
          h('span', { class: `task-status ${taskStatusClass(task.status, !!task.archivedAt)}` },
            task.archivedAt ? 'Archived' : taskStatusLabel(task.status))),
        h('div', { class: 'task-list-title' }, task.task),
        h('div', { class: 'small muted' },
          `Requested by ${task.requesterName || 'Unknown requester'} · ${task.source.name} · ${formatRelative(task.updatedAt)}`)),
        actions.length ? h('div', { class: 'task-list-actions' }, ...actions) : null);
    }) : [h('div', { class: 'empty-state' }, `No ${filter === 'all' ? '' : `${filter} `}tasks.`)]));
  };
  main.appendChild(h('div', { class: 'page console-page tasks-page' },
    h('div', { class: 'tasks-heading' },
      h('div', {},
        h('h1', {}, 'Tasks'),
        h('p', { class: 'muted' }, 'Forked work grouped into task-specific threads.')),
      h('div', { class: 'task-filters', role: 'group', 'aria-label': 'Filter tasks' }, ...filters)),
    list,
  ));
  renderList();
}

async function renderTaskThread(eventId) {
  clearTimeout(taskThreadRefreshTimer);
  taskThreadRefreshTimer = null;
  const data = await get(`/api/twin/personal-tasks/${encodeURIComponent(eventId)}`);
  if (!syncTasksVisibility(data.personalForkEnabled)) return;
  const { task, turns } = data;
  const latest = turns.at(-1);
  const busy = latest
    && !latest.result
    && !latest.resultError
    && (latest.deliveryStatus === 'received' || latest.deliveryStatus === 'delivered');
  main.innerHTML = '';

  const sourceLabel = h('span', { class: 'muted' }, task.source.name);
  const requestLink = task.source.teamsUrl
    ? h('a', { href: task.source.teamsUrl, target: '_blank', rel: 'noopener' }, 'Goto Request Chat')
    : null;
  if (requestLink) wireExternalLink(requestLink);
  const threadLink = task.threadTeamsUrl
    ? h('a', { href: task.threadTeamsUrl, target: '_blank', rel: 'noopener' }, 'Goto Task Thread')
    : null;
  if (threadLink) wireExternalLink(threadLink);

  const timeline = h('div', { class: 'task-thread-timeline' });
  if (!turns.length) {
    timeline.appendChild(h('div', { class: 'empty-state' }, 'No follow-up messages yet.'));
  } else {
    for (const turn of turns) {
      const output = taskResultText(turn.result);
      let reply;
      if (output) {
        reply = h('div', { class: 'task-thread-reply' });
        reply.append(
          h('div', { class: 'task-thread-meta' },
            h('strong', {}, 'Twin'),
            h('span', { class: 'muted small', title: fmtTs(turn.result.occurredAt) },
              formatRelative(turn.result.occurredAt))),
          h('div', { class: 'task-thread-message' }, renderMarkdownNodes(output)),
        );
      } else if (turn.resultError) {
        reply = h('div', { class: 'task-thread-pending failed' },
          turn.resultError.code === 'RESULT_TOO_LARGE'
            ? 'Twin completed this turn, but its result is too large to display here.'
            : turn.resultError.message);
      } else {
        const pending = turn.deliveryStatus === 'received' || turn.deliveryStatus === 'delivered';
        const failed = turn.deliveryStatus === 'failed' || turn.deliveryStatus === 'canceled';
        reply = h('div', { class: `task-thread-pending ${turn.deliveryStatus || ''}` },
          failed
            ? `Turn ${turn.deliveryStatus}.`
            : pending ? 'Twin is working…'
              : turn.deliveryStatus === 'answered'
                ? 'Turn finished. No complete reply is available here.'
                : 'No complete reply is available here.');
        if (!pending && !failed && threadLink) {
          const messages = h('a', {
            href: task.threadTeamsUrl, target: '_blank', rel: 'noopener',
          }, 'View task thread messages');
          wireExternalLink(messages);
          reply.append(' ', messages);
        }
      }
      timeline.appendChild(h('article', { class: 'task-thread-turn' },
        h('div', { class: 'task-thread-meta' },
          h('strong', {}, turn.actorName || 'You'),
          h('span', { class: 'muted small', title: fmtTs(turn.ts) }, formatRelative(turn.ts))),
        h('div', { class: 'task-thread-message' }, renderMarkdownNodes(turn.text || '')),
        reply,
      ));
    }
  }

  const composer = h('section', { class: 'card task-thread-composer' },
    h('h2', {}, 'Continue this task'));
  if (task.resumable && data.personalForkEnabled) {
    const options = taskOptions(task.status);
    const choice = h('select', { 'aria-label': 'Suggested task action' },
      ...options.map(([value, label]) => h('option', { value }, label)));
    const custom = h('textarea', {
      rows: '4',
      maxlength: '1000',
      placeholder: 'Or type your own instruction…',
      'aria-label': 'Custom task instruction',
    });
    const run = async (auto) => {
      const instruction = auto
        ? (task.status === 'completed'
            ? 'Handle the most useful follow-up autonomously. Make all safe decisions yourself and update the source report if the result changes. Stop only for a required owner checkpoint.'
            : 'Continue this task autonomously until it is fully complete. Make all safe decisions yourself, call complete_personal_handoff with the final result, and stop only for a required owner checkpoint.')
        : custom.value.trim() || choice.value;
      if (!instruction) return;
      composer.querySelectorAll('button, textarea, select').forEach((control) => { control.disabled = true; });
      try {
        const dedicatedThread = task.threadConversationId && task.threadConversationId !== task.target.id;
        await post('/api/twin/trigger', {
          conversationId: dedicatedThread ? task.threadConversationId : task.target.id,
          text: `#${task.handoffId} ${instruction}`,
        });
        showToast(`Task #${task.handoffId} queued`);
        taskThreadRefreshTimer = setTimeout(() => {
          if (state.route.name === 'task-detail' && state.route.params.id === eventId) {
            void renderTaskThread(eventId);
          }
        }, 500);
      } catch (error) {
        composer.querySelectorAll('button, textarea, select').forEach((control) => { control.disabled = false; });
        showToast(`Task action failed: ${error.message}`, { error: true });
      }
    };
    composer.append(
      h('label', {}, 'Suggested action', choice),
      h('label', {}, 'Custom instruction', custom),
      h('div', { class: 'task-thread-actions' },
        h('button', { type: 'button', class: 'primary', onclick: () => run(false) }, 'Run'),
        h('button', { type: 'button', onclick: () => run(true) }, 'Auto finish')),
    );
  } else {
    composer.appendChild(h('p', { class: 'muted' },
      data.personalForkEnabled
        ? task.archivedAt ? 'This task is archived.' : 'This task is not currently resumable.'
        : 'Personal handoffs are off. This thread is read-only.'));
  }

  const headerActions = [
    ...(requestLink ? [requestLink] : []),
    ...(threadLink ? [threadLink] : []),
    ...(data.personalForkEnabled ? [
      taskBoardStatusSelect(task, () => renderTaskThread(eventId)),
    ] : []),
    h('button', {
      type: 'button',
      onclick: () => void renderTaskThread(eventId),
    }, 'Refresh'),
  ];
  main.appendChild(h('div', { class: 'page console-page task-thread-page' },
    h('a', { href: '#/tasks', class: 'task-thread-back' }, '← Tasks'),
    h('div', { class: 'task-thread-header' },
      h('div', {},
        h('div', { class: 'row' },
          h('h1', {}, `#${task.handoffId}`),
          h('span', { class: `task-status ${taskStatusClass(task.status, !!task.archivedAt)}` },
            task.archivedAt ? 'Archived' : taskStatusLabel(task.status))),
        h('p', { class: 'task-thread-goal' }, task.task),
        h('p', { class: 'small muted' },
          `Requested by ${task.requesterName || 'Unknown requester'} · `, sourceLabel)),
      h('div', { class: 'task-thread-actions' }, ...headerActions)),
    task.failureReason ? h('div', { class: 'task-thread-alert' }, task.failureReason) : null,
    task.sourceReport ? h('section', { class: 'card task-thread-report' },
      h('h2', {}, 'Current result'),
      h('div', {}, renderMarkdownNodes(task.sourceReport))) : null,
    h('section', { class: 'task-thread-section' },
      h('h2', {}, 'Thread'),
      timeline),
    composer,
  ));

  if (busy) {
    taskThreadRefreshTimer = setTimeout(() => {
      if (state.route.name === 'task-detail' && state.route.params.id === eventId) {
        void renderTaskThread(eventId);
      }
    }, 1500);
  }
}

// ---- Global users + risk protection ---------------------------------

async function renderUsers() {
  main.innerHTML = '';
  const page = h('div', { class: 'page console-page users-page' },
    h('div', { class: 'users-page-heading' },
      h('div', {},
        h('h1', {}, 'Access & credits'),
        h('p', { class: 'muted' },
          'People and bots observed by this Twin. Local scores and blocks apply across its chats, channels, and threads.')),
      h('button', { class: 'secondary', id: 'users-refresh', type: 'button' }, 'Refresh')),
  );
  const configHost = h('section', { class: 'card users-config', 'aria-labelledby': 'users-settings-heading' },
    h('h2', { id: 'users-settings-heading' }, 'Settings'),
    h('div', { class: 'users-loading', role: 'status' }, 'Loading configuration…'),
  );
  const listHost = h('section', { class: 'users-list', 'aria-labelledby': 'global-users-heading' },
    h('div', { class: 'users-list-heading' },
      h('div', {},
        h('h2', { id: 'global-users-heading' }, 'Users and bots'),
        h('p', { class: 'muted small' },
          'Stable AAD identities observed by this Twin instance. Teams MRI is the latest observed conversation/tenant-scoped member identifier; it is not used for authentication or authorization.')),
      h('span', { class: 'status-pill muted', id: 'users-count' }, '—'),
    ),
    h('div', { class: 'users-loading', role: 'status' }, 'Loading users…'),
  );
  const externalHost = h('section', { class: 'card users-config', 'aria-label': 'External callers AI credit usage' });
  const accountHost = h('section', { class: 'card users-config', 'aria-label': 'Copilot account balance' });
  const toolHost = h('section', { class: 'card users-config', 'aria-label': 'External tool mode' });
  page.append(accountHost, configHost, externalHost, toolHost, listHost);
  main.appendChild(page);

  const refresh = async () => {
    const refreshBtn = page.querySelector('#users-refresh');
    refreshBtn.disabled = true;
    const usersRequest = get('/api/twin/users');
    const quotaRequest = get('/api/copilot-quota');
    await Promise.all([
      loadCopilotAccountBalance(accountHost, quotaRequest),
      loadUsersSettings(configHost, listHost),
      loadExternalCreditUsage(externalHost, quotaRequest, usersRequest),
      loadGlobalUsers(listHost, usersRequest),
      loadExternalToolMode(toolHost),
    ]);
    refreshBtn.disabled = false;
  };
  page.querySelector('#users-refresh').addEventListener('click', refresh);
  await refresh();
}

function externalToolPresets() {
  const query = ['builtin:view', 'builtin:glob', 'builtin:grep', 'builtin:rg', 'builtin:web_fetch',
    'builtin:read_powershell', 'builtin:list_powershell', 'builtin:read_agent', 'builtin:list_agents',
    'custom:conversation_members'];
  return [
    { id: 'none', name: '1. Chat only', policy: { mode: 'none' },
      description: 'Answer from messages and shared history. No business-tool calls. Previously shared data remains in history.' },
    { id: 'query', name: '2. Query', policy: { mode: 'custom', tools: query },
      description: 'Read files, web pages, existing command output, agent results, and conversation members. No edit or command-execution tools. Queries can expose data in replies or web requests.' },
    { id: 'limited', name: '3. Limited operations', policy: { mode: 'custom', tools: [...query, 'builtin:create', 'builtin:edit', 'builtin:apply_patch'] },
      description: 'Query access plus file creation, edits, and deletion through apply_patch. No command, message-send, or service-write tools are selected.' },
    { id: 'all', name: '4. All tools', policy: { mode: 'all' },
      description: 'Every exposed tool, including commands, computer control, agents, and connected services. Existing resource and owner-only rules still apply.' },
  ];
}

function externalToolPresetId(config) {
  return externalToolPresets().find(({ policy }) => policy.mode === config.mode && (config.mode !== 'custom'
    || policy.tools.length === config.tools.length && policy.tools.every(id => config.tools.includes(id))))?.id || 'custom';
}

function externalToolGuidance(id, description) {
  if (id === 'custom:peer_network') return ['external',
    description || 'Review the current tool description. Available actions depend on the conversation configuration.'];
  const known = {
    'builtin:view': ['read', 'Reads files, images, and directories. Their contents can enter the conversation.'],
    'builtin:glob': ['read', 'Finds filenames and paths. This can reveal directory structure.'],
    'builtin:grep': ['read', 'Searches file contents. Matching text can enter the conversation.'],
    'builtin:rg': ['read', 'Searches file contents. Matching text can enter the conversation.'],
    'builtin:read_powershell': ['read', 'Reads command output, which can contain private data.'],
    'builtin:list_powershell': ['read', 'Lists active command sessions and their commands.'],
    'builtin:create': ['write', 'Creates files. The grant does not restrict the destination folder.'],
    'builtin:edit': ['write', 'Changes file contents. This can affect source code and settings.'],
    'builtin:apply_patch': ['write', 'Creates, changes, or deletes files. Review the requested changes.'],
    'builtin:powershell': ['command', 'Runs scripts with this process account. Can change or delete files, use the network, and automate browsers or apps.', true],
    'builtin:bash': ['command', 'Runs scripts with this process account. Can change or delete files, use the network, and automate browsers or apps.', true],
    'builtin:stop_powershell': ['command', 'Stops a command process and its children. Unsaved work can be lost.'],
    'builtin:web_fetch': ['external', 'Fetches a URL. The destination receives the request and its URL parameters.'],
    'builtin:task': ['task', 'Starts delegated work. This selection is not a sandbox for the agent or its tools.'],
    'builtin:read_agent': ['task', 'Reads agent status and results. Results can contain private data.'],
    'builtin:list_agents': ['task', 'Lists visible agents and their work status.'],
    'builtin:write_agent': ['task', 'Sends instructions to an agent and can start or redirect its work.'],
    'builtin:skill': ['task', 'Loads workflow instructions. It does not grant permission to other tools.'],
    'custom:conversation_members': ['read', 'Lists or searches people in the current conversation cache. Does not read other conversations.'],
    'custom:report_user_risk': ['task', 'Records risk for another caller. This can affect their future access.'],
    'custom:record_authorization': ['task', 'Records verified Owner evidence. It does not execute or grant a business action.'],
    'custom:manage_schedule': ['task', 'Creates or cancels automatic tasks, subject to existing owner authorization.'],
    'custom:manage_cron_schedule': ['task', 'Changes recurring schedules, subject to existing owner authorization.'],
  };
  if (id.startsWith('mcp:')) return ['external', 'Uses the MCP server capabilities and access. Read the full description; do not assume the tool is read-only.'];
  return known[id] || ['unknown', 'Effects are not classified here. Review the full tool description before enabling; do not assume read-only access.'];
}

async function loadExternalToolMode(host, user) {
  try {
    const url = user ? `/api/twin/users/${encodeURIComponent(user.userId)}/external-tools` : '/api/twin/external-tools';
    const state = await get(url);
    if (user && state.exempt) { host.replaceChildren(h('p', {}, 'The receiving human owner always retains All tools.')); return; }
    const config = user ? state.override ?? state.effective : state;
    const presets = externalToolPresets();
    const inheritedName = user ? presets.find(preset => preset.id === externalToolPresetId(state.inherited))?.name || 'Custom' : '';
    const mode = h('select', { 'aria-label': 'External tool template' },
      ...(user ? [h('option', { value: 'inherit' }, 'Use global default')] : []),
      ...presets.map(preset => h('option', { value: preset.id }, preset.name)),
      h('option', { value: 'custom' }, 'Custom (advanced)'));
    mode.value = user && state.override === null ? 'inherit' : externalToolPresetId(config);
    const selected = new Set(config.tools || []);
    let toolsLoaded = false;
    let catalogRequested = false;
    const count = h('p', { class: 'small muted', role: 'status' }, `Selected tools: ${selected.size}`);
    const scope = user ? `-${user.userId}` : '';
    const modeHelp = h('p', { class: 'small muted', id: `external-tools-mode-help${scope}` });
    mode.setAttribute('aria-describedby', `external-tools-mode-help${scope}`);
    const enabled = h('input', { type: 'checkbox', checked: state.enabled,
      'aria-describedby': 'external-tools-feature-help external-tools-steering-warning' });
    const commandWarning = h('p', { class: 'tool-permission-warning', role: 'status' },
      'Command access is broad: scripts can read or change files, use the network, and control browsers or apps. Unchecked tool names do not restrict those scripts.');
    const catalogHost = h('div', { class: 'tool-permission-catalog' });
    const toolList = h('div', {}, h('p', { class: 'small muted' },
      'Categories explain typical effects, not authorization. No optional selection means no business-tool grant. Required host records use their own checks. Source IDs remain visible; availability still follows each conversation configuration.'), count, catalogHost);
    const advanced = h('details', { class: 'tool-permission-guide' },
      h('summary', {}, 'Choose individual tools'), toolList);
    const updateGuidance = () => {
      advanced.hidden = mode.value !== 'custom';
      count.textContent = `Selected tools: ${selected.size}`;
      modeHelp.textContent = mode.value === 'inherit'
        ? `Follows the global setting, currently ${inheritedName}. Future global changes apply until you save an override.`
        : presets.find(preset => preset.id === mode.value)?.description
        || `Custom: ${selected.size} tools selected. Expand individual tools to review or change them. Tool selection is not a file, network, or application sandbox.`;
      modeHelp.textContent += ' When exposed, required risk and verified Owner-authorization records use independent host checks.';
      const draft = mode.value === 'inherit' ? state.inherited
        : presets.find(preset => preset.id === mode.value)?.policy || { mode: 'custom', tools: [...selected] };
      commandWarning.hidden = draft.mode !== 'all'
        && !(draft.mode === 'custom' && draft.tools.some(id => externalToolGuidance(id)[2]));
    };
    mode.onchange = () => {
      const preset = presets.find(preset => preset.id === mode.value);
      if (preset) {
        selected.clear();
        for (const id of preset.policy.tools || []) selected.add(id);
      }
      advanced.open = mode.value === 'custom';
      updateGuidance();
      if (mode.value === 'custom') void loadCatalog();
    };
    advanced.ontoggle = () => { if (advanced.open && !catalogRequested) void loadCatalog(); };
    updateGuidance();
    const policyFields = h('fieldset', { class: 'tool-permission-policy', 'aria-label': 'Saved tool policy', disabled: !state.enabled },
      h('div', { class: 'users-toolbar tool-permission-controls' }, mode), modeHelp, commandWarning, advanced);
    const save = h('button', { type: 'button', class: 'secondary', disabled: !!user && !state.enabled,
      'aria-describedby': `external-tools-save-help${scope}` }, 'Save tool settings');
    enabled.onchange = () => {
      policyFields.disabled = !enabled.checked;
      save.textContent = enabled.checked !== state.enabled ? 'Save and restart workers' : 'Save tool settings';
    };
    save.onclick = async () => {
      save.disabled = true;
      try {
        if (enabled.checked && mode.value === 'custom' && catalogRequested && !toolsLoaded)
          throw new Error('Load the tool list before saving Custom.');
        if (mode.value === 'inherit') await del(url);
        else {
          const policy = presets.find(preset => preset.id === mode.value)?.policy
            || { mode: 'custom', tools: [...selected].sort() };
          await put(url, user ? policy : { ...policy, enabled: enabled.checked });
        }
        showToast(enabled.checked ? 'Tool settings saved' : 'Tool settings saved. Permission feature is off.');
        await loadExternalToolMode(host, user);
      } catch (error) { showToast(`Tool settings save failed: ${error.message}`, { error: true }); }
      finally { save.disabled = false; }
    };
    host.replaceChildren(h('h2', {}, user ? 'Identity tool access' : 'External tools'),
      h('p', { class: 'muted' }, user
        ? `Only this identity changes. Global default: ${inheritedName}. People and bots have independent settings. An override replaces the default, not admission or resource authorization.`
        : 'Default for non-owner people and bots without an override. While enabled, new calls use the saved rules. Already-started tools retain their grants.'),
      ...(!user ? [
        h('label', { class: 'tool-permission-label' }, enabled, h('span', {}, 'Enable caller-based tool permissions')),
        h('p', { id: 'external-tools-feature-help', class: 'small muted' },
          'Without a saved On/Off choice, Stable defaults off and Preview defaults on. Saved choices take priority. While off, saved rules are inactive and existing tool and steering behavior stays unchanged. A switch change restarts active conversation workers and can interrupt current work. Session history stays intact.'),
        h('p', { id: 'external-tools-steering-warning', class: 'tool-permission-warning' },
          'Participants with equal effective tool permissions keep the selected Open or Guarded steering rules, including inherited All, None or identical Custom tool sets. Different effective permissions queue separately. Guarded participant selection, sequential input and deferred notifications retain their own rules.'),
      ] : !state.enabled ? [h('p', { class: 'tool-permission-warning' },
        'The permission feature is off. These saved rules are inactive. Enable the global switch under External tools to apply them.')] : []),
      policyFields,
      h('div', { class: 'users-toolbar tool-permission-controls' }, save),
      h('p', { id: `external-tools-save-help${scope}`, class: 'small muted' },
        'A template replaces the draft tool selection. Save applies it; changes are not saved automatically.'));
    const loadCatalog = async () => {
      catalogRequested = true;
      toolsLoaded = false;
      catalogHost.replaceChildren(h('p', { role: 'status' }, 'Loading tools...'));
      try {
        const catalog = await get('/api/twin/external-tools/catalog');
        const choices = new Map(catalog.tools.map(tool => [tool.id, tool]));
        for (const id of selected) if (!choices.has(id)) choices.set(id, {
          id, name: id, description: 'Saved selection, not currently discovered. Keep it selected or uncheck to remove.', unavailable: true,
        });
        catalogHost.replaceChildren();
        for (const [category, label] of [['read', 'Read files and output'], ['write', 'Change files'],
          ['command', 'Commands and computer control'], ['external', 'Connected services and external actions'],
          ['task', 'Tasks and bot state'], ['unknown', 'Unclassified effects'], ['saved', 'Previously saved tools']]) {
          const tools = [...choices.values()].filter(tool => (tool.unavailable ? 'saved' : externalToolGuidance(tool.id)[0]) === category);
          if (!tools.length) continue;
          const grid = h('div', { class: 'tool-permission-grid' });
          for (const tool of tools) {
            const checkbox = h('input', { type: 'checkbox', checked: tool.hostBookkeeping || selected.has(tool.id),
              disabled: !!tool.hostBookkeeping, 'data-tool-id': tool.id });
            checkbox.onchange = () => {
              if (checkbox.checked) selected.add(tool.id); else selected.delete(tool.id);
              updateGuidance();
            };
            grid.appendChild(h('div', { class: 'tool-permission-choice' },
              h('label', { class: 'tool-permission-label' }, checkbox, h('span', {}, h('strong', {}, tool.name),
                h('span', { class: 'small muted' }, tool.id),
                h('span', { class: 'small tool-permission-impact' }, `${tool.hostBookkeeping ? 'Required host record; not controlled by this selection. ' : ''}Effect: ${externalToolGuidance(tool.id, tool.description)[1].split('\n')[0].slice(0, 180)}`))),
              h('details', {}, h('summary', {}, 'Full tool description'),
                h('p', { class: 'small muted' }, tool.description || 'No description provided. Review this tool before enabling it.'))));
          }
          catalogHost.appendChild(h('div', { role: 'group', 'aria-label': label },
            h('h3', {}, `${label} (${tools.length})`), grid));
        }
        if (!choices.size) catalogHost.appendChild(h('p', {}, 'No tools discovered yet. Open a conversation, then reload this list.'));
        toolsLoaded = true;
      } catch (error) {
        renderUsersError(catalogHost, 'Tool list unavailable', error, loadCatalog);
      }
    };
  } catch (error) {
    renderUsersError(host, 'External tool mode unavailable', error, () => loadExternalToolMode(host, user));
  }
}

async function loadCopilotAccountBalance(host, quotaRequest) {
  host.replaceChildren(h('h2', {}, 'GitHub Copilot included balance (advisory)'),
    h('p', { role: 'status', class: 'muted small' }, 'Checking account quota…'));
  let quota;
  try {
    quota = await (quotaRequest ?? get('/api/copilot-quota'));
  } catch (err) {
    quota = { status: 'unavailable', detail: err.message };
  }
  renderCopilotAccountBalance(host, quota);
}

function renderCopilotAccountBalance(host, quota) {
  host.replaceChildren(h('h2', {}, 'GitHub Copilot included balance (advisory)'));
  const summary = h('div');
  renderCopilotQuota(summary, quota);
  host.append(summary);
  const balance = availableCopilotCredits(quota);
  if (balance.status === 'unlimited') {
    host.append(h('p', { class: 'users-credit-balance' }, 'Included AI credits: Unlimited'));
  } else if (balance.status === 'available') {
    const format = value => value.toLocaleString(undefined, { maximumFractionDigits: 9 });
    host.append(h('p', { class: 'users-credit-balance' },
      h('strong', {}, `${format(balance.remaining)} included AI credits remaining`)),
    h('p', { class: 'small muted' },
      `${format(quota.creditsUsed)} used / ${format(quota.entitlement)} included AI credits`));
  } else {
    host.append(h('p', { class: 'bad' }, 'Remaining account quota is unavailable. No token balance can be inferred.'),
      h('p', { class: 'small muted' }, quota?.detail || 'The account did not return a usable quota sample.'));
  }
  const dateText = value => {
    const date = new Date(value);
    return typeof value === 'string' && Number.isFinite(date.getTime()) ? date.toLocaleString() : null;
  };
  const sampled = dateText(quota?.asOf);
  const reset = dateText(quota?.resetAt);
  host.append(h('p', { class: 'small muted' },
    [quota?.account ? `GitHub account: ${quota.account}` : null,
      sampled ? `Sampled: ${sampled}` : null, reset ? `Resets: ${reset}` : null].filter(Boolean).join(' · ')),
  h('p', { class: 'small muted' },
    'AI credits are account billing units, not model tokens. Recorded usage uses AI credits directly, so no token conversion is required. Costs come from service reports, not token estimates. Other clients can also consume this account quota.'));
  if (quota?.overagePermitted) host.append(h('p', { class: 'small muted' },
    h('strong', {}, 'Overage enabled — not a hard cap. '),
    'The remaining included quota is not a spending cap.'));
}

function availableCopilotCredits(quota) {
  if (quota?.status === 'unlimited') return { status: 'unlimited' };
  if (['healthy', 'risk', 'exhausted'].includes(quota?.status)
    && Number.isFinite(quota?.entitlement) && quota.entitlement > 0
    && Number.isFinite(quota?.creditsUsed) && quota.creditsUsed >= 0) {
    return { status: 'available', remaining: Math.max(0, quota.entitlement - quota.creditsUsed) };
  }
  return { status: 'unavailable' };
}

function renderInlineAccountBalance(quota) {
  const balance = availableCopilotCredits(quota);
  const amount = balance.status === 'available'
    ? balance.remaining.toLocaleString(undefined, { maximumFractionDigits: 9 })
    : balance.status === 'unlimited' ? 'Unlimited' : 'Unavailable';
  const sampled = typeof quota?.asOf === 'string' ? Date.parse(quota.asOf) : NaN;
  return h('p', { class: `users-account-remaining small${balance.status === 'unavailable' ? ' bad' : ''}`, role: 'status' },
    `Account included balance (advisory): ${amount} AI credits`,
    Number.isFinite(sampled) ? ` · Sampled ${fmtTs(sampled)}` : '',
    ' · This account balance is separate from locally recorded caller usage.');
}

async function loadUsersSettings(host, listHost) {
  try {
    const [access, config] = await Promise.all([
      get('/api/twin/user-access/config'), get('/api/twin/risk-protection/status'),
    ]);
    host.replaceChildren(h('div', { class: 'users-settings-heading' },
      h('h2', { id: 'users-settings-heading' }, 'Settings'),
      h('span', { class: 'small muted' }, 'Applies across this Twin')));
    const mode = h('select', { id: 'user-access-mode' },
      h('option', { value: 'open' }, 'Block list mode'),
      h('option', { value: 'allowlist' }, 'Allow list mode'));
    mode.value = access.mode;
    const modeHelp = h('p', { class: 'small muted' });
    const updateModeHelp = () => {
      modeHelp.textContent = mode.value === 'open'
        ? 'Allowed by default. Block selected identities.'
        : 'Blocked by default. Allow selected identities.';
    };
    mode.addEventListener('change', updateModeHelp);
    updateModeHelp();
    const saveMode = h('button', { class: 'secondary', type: 'button' }, 'Save mode');
    saveMode.addEventListener('click', async () => {
      if (mode.value === access.mode) return;
      if (!await confirmDialog(`Switch to ${mode.value === 'open' ? 'block list' : 'allow list'} mode?\n\nEach mode retains its own Allowed / Blocked states. This takes effect immediately; the human owner always retains access.`)) return;
      saveMode.disabled = true;
      try {
        await put('/api/twin/user-access/config', { mode: mode.value });
        await Promise.all([loadUsersSettings(host, listHost), loadGlobalUsers(listHost)]);
        showToast('Access mode saved');
      } catch (error) {
        showToast(`Access mode update failed: ${error.message}`, { error: true });
        saveMode.disabled = false;
      }
    });
    const enabled = h('input', {
      id: 'risk-protection-enabled', type: 'checkbox',
      'aria-describedby': 'risk-protection-help',
    });
    enabled.checked = !!config.enabled;
    const threshold = h('input', {
      id: 'risk-protection-threshold', type: 'number', min: '1', max: '1000', step: '1', required: true,
    });
    threshold.value = String(config.threshold);
    const save = h('button', { class: 'secondary', type: 'button' }, 'Save risk settings');
    save.addEventListener('click', async () => {
      if (!threshold.reportValidity()) return;
      if (!await confirmDialog(`Save risk settings?\n\nThe threshold applies to subsequent risk reports. Existing scores and access states are not cleared. ${enabled.checked !== config.enabled ? 'Changing detection restarts active conversation workers.' : 'No worker restart is needed.'}`)) return;
      save.disabled = true;
      enabled.disabled = true;
      threshold.disabled = true;
      try {
        await put('/api/twin/risk-protection/config', {
          enabled: enabled.checked, threshold: Number(threshold.value),
        });
        showToast('Risk settings saved');
        await loadUsersSettings(host, listHost);
      } catch (err) {
        showToast(`Save failed: ${err.message}`, { error: true });
        save.disabled = false;
        enabled.disabled = false;
        threshold.disabled = false;
      }
    });
    host.append(h('div', { class: 'users-settings-grid' },
      h('div', { class: 'users-setting' },
        h('label', { for: 'user-access-mode' }, h('strong', {}, 'Access mode')),
        mode, modeHelp, saveMode),
      h('div', { class: 'users-setting' },
        h('label', { class: 'users-switch', for: 'risk-protection-enabled' },
          enabled, h('strong', {}, 'Risk protection')),
        h('p', { id: 'risk-protection-help', class: 'small muted' },
          'Detects risky requests and adds points. Turning this off does not stop access enforcement or disable controls.'),
        h('label', { class: 'users-threshold', for: 'risk-protection-threshold' },
          h('strong', {}, 'Auto-block score'), threshold),
        h('p', { class: 'small muted' }, 'At the threshold, both modes block the person and all known owned bots. Reset score never changes access.'),
        save),
    ));
  } catch (err) {
    renderUsersError(host, 'Settings unavailable', err, () => loadUsersSettings(host, listHost));
  }
}

function groupUsers(users, query = '') {
  const people = users.filter(user => user.kind !== 'bot');
  const groups = new Map(people.map(user => [user.userId, { user, bots: [] }]));
  const unknown = { user: null, bots: [] };
  for (const bot of users.filter(user => user.kind === 'bot')) {
    (groups.get(bot.ownerUserId) || unknown).bots.push(bot);
  }
  const needle = query.trim().toLowerCase();
  const matches = user => [user.displayName, user.userId, user.botId, user.latestTeamsMri]
    .some(value => value?.toLowerCase().includes(needle));
  return [...groups.values(), ...(unknown.bots.length ? [unknown] : [])]
    .map(group => {
      const ownerMatches = group.user && matches(group.user);
      const bots = !needle || ownerMatches || (!group.user && 'unknown'.includes(needle))
        ? group.bots : group.bots.filter(matches);
      return { ...group, bots, searchExpanded: !!needle && !ownerMatches && bots.length > 0 };
    })
    .filter(group => group.bots.length || (group.user && matches(group.user)));
}

function paginateUserGroups(groups) {
  const pages = [[]];
  let rows = 0;
  for (const group of groups) {
    if (group.expanded === false) {
      if (rows === 100) { pages.push([]); rows = 0; }
      pages.at(-1).push({ ...group, totalBots: group.bots.length });
      rows++;
      continue;
    }
    const ownerRows = group.user ? 1 : 0;
    let offset = 0;
    do {
      if (rows + ownerRows + (offset < group.bots.length ? 1 : 0) > 100) {
        pages.push([]);
        rows = 0;
      }
      const bots = group.bots.slice(offset, offset + 100 - rows - ownerRows);
      pages.at(-1).push({ ...group, bots, totalBots: group.bots.length });
      rows += ownerRows + bots.length;
      offset += bots.length;
    } while (offset < group.bots.length);
  }
  return pages;
}

function renderUsersTableHeader(accessMode) {
  return h('div', { class: 'users-table-header' },
    h('strong', { class: 'users-head-identity' }, 'Identity'),
    h('strong', { class: 'users-head-credit' }, 'AI credits'),
    h('strong', { class: 'users-head-policy' }, accessMode === 'allowlist' ? 'Allow list policy' : 'Block list policy'),
    h('strong', { class: 'users-head-tools' }, 'Tool permissions'),
    h('strong', { class: 'users-head-updated' }, 'Updated'),
    h('span', { class: 'users-head-usage' }, 'Recorded'),
    h('span', { class: 'users-head-credit-status' }, 'Accounting'),
    h('span', { class: 'users-head-limits' }, 'Details'),
    h('span', { class: 'users-head-score' }, 'Score'),
    h('span', { class: 'users-head-access' }, 'Access'),
    h('span', { class: 'users-head-actions' }, 'Actions'));
}

async function loadGlobalUsers(host, usersRequest) {
  try {
    const result = await (usersRequest ?? get('/api/twin/users'));
    if (!Array.isArray(result?.users)) throw new Error('Invalid users response');
    const users = result.users;
    const botCredits = new Map(groupUsers(users).filter(group => group.user)
      .map(group => [group.user.userId, sumCreditUsage(group.bots)]));
    const view = host.usersView ??= { query: '', page: 0 };
    view.expandedOwners ??= new Map();
    const groupKey = group => group.user?.userId ?? 'unresolved-owners';
    host.innerHTML = '';
    host.appendChild(h('div', { class: 'users-list-heading' },
      h('div', {},
        h('h2', { id: 'global-users-heading' }, 'Users and bots'),
        h('p', { class: 'muted small' }, 'Credits stay on each identity. People show self usage and a separate subtotal for currently linked bots. Owner links use existing metadata only.'),
        h('p', { class: 'muted small' }, 'Owned bots share their owner’s score, not manual access. Unknown-owner bots are scored independently.')),
      h('span', { class: 'status-pill', id: 'users-count' }, result.accessMode === 'allowlist' ? 'Allow list mode' : 'Block list mode'),
    ));
    const search = h('input', { type: 'search', placeholder: 'Search name, user ID or bot ID', 'aria-label': 'Search users and bots' });
    search.value = view.query;
    const count = h('span', { class: 'small muted', role: 'status' });
    host.append(h('div', { class: 'users-toolbar' }, search, count),
      renderManualBlockForm(host, result));
    const rows = h('div', { class: 'users-groups' });
    const footer = h('nav', { class: 'users-pagination', 'aria-label': 'Users pagination' });
    host.append(h('div', { class: 'users-table-scroll', tabindex: '0', role: 'region',
      'aria-label': 'Users and bots columns' }, rows), footer);
    const renderPage = focusGroup => {
      const groups = groupUsers(users, view.query).map(group => ({
        ...group,
        expanded: view.expandedOwners.get(groupKey(group)) ?? group.searchExpanded,
      }));
      const pagedGroups = paginateUserGroups(groups);
      const pages = pagedGroups.length;
      if (focusGroup) {
        const targetPage = pagedGroups.findIndex(page => page.some(group => groupKey(group) === focusGroup));
        if (targetPage >= 0) view.page = targetPage;
      }
      view.page = Math.min(view.page, pages - 1);
      const matches = groups.reduce((total, group) => total + (group.user ? 1 : 0) + group.bots.length, 0);
      count.textContent = `${users.length} identities · ${matches} matching identities`;
      rows.replaceChildren(renderUsersTableHeader(result.accessMode));
      for (const group of pagedGroups[view.page]) {
        const key = groupKey(group);
        const section = h('section', { class: 'users-owner-group', 'data-owner-group': key,
          'aria-label': group.user?.displayName || group.user?.userId || 'Unknown owner' },
          group.user ? renderGlobalUserRow(group.user, host, result, false, botCredits.get(group.user.userId))
            : h('div', { class: 'users-unknown' }, h('strong', {}, 'Owner not linked'),
              h('span', { class: 'small muted' }, 'Usage stays on each bot identity; no Owner is inferred.')));
        if (group.bots.length) {
          const title = group.user ? 'Bots' : 'Unlinked bots';
          const count = group.bots.length === group.totalBots ? String(group.totalBots)
            : `${group.bots.length} of ${group.totalBots} on this page`;
          const details = h('details', { class: 'users-bots', open: group.expanded },
            h('summary', { class: 'small muted' }, `${title} (${count})`),
            ...(group.expanded ? group.bots.map(bot => renderGlobalUserRow(bot, host, result, true)) : []));
          let lastOpen = !!group.expanded;
          details.addEventListener('toggle', () => {
            if (details.open === lastOpen) return;
            lastOpen = details.open;
            view.expandedOwners.set(key, details.open);
            renderPage(key);
          });
          section.appendChild(details);
        }
        rows.appendChild(section);
      }
      if (!groups.length) rows.append(h('div', { class: 'empty-state' },
        users.length ? 'No matching identities.' : 'No identities observed yet.'));
      const previous = h('button', { class: 'secondary', type: 'button', disabled: view.page === 0 }, 'Previous');
      const next = h('button', { class: 'secondary', type: 'button', disabled: view.page === pages - 1 }, 'Next');
      previous.addEventListener('click', () => { view.page--; renderPage(); rows.scrollIntoView({ block: 'start' }); });
      next.addEventListener('click', () => { view.page++; renderPage(); rows.scrollIntoView({ block: 'start' }); });
      footer.replaceChildren(h('span', { class: 'small muted' }, '100 rows per page'),
        previous, h('span', { role: 'status' }, `${view.page + 1} / ${pages}`), next);
      if (focusGroup) rows.querySelector(`[data-owner-group="${focusGroup}"] .users-bots > summary`)?.focus();
    };
    search.addEventListener('input', () => {
      view.query = search.value; view.page = 0; view.expandedOwners.clear(); renderPage();
    });
    renderPage();
  } catch (err) {
    renderUsersError(host, 'Users unavailable', err, () => loadGlobalUsers(host));
  }
}

function renderManualBlockForm(host, { accessMode }) {
  const allow = accessMode === 'allowlist';
  const details = h('details', { class: 'users-manual' }, h('summary', {}, 'Add an identity by ID'));
  const form = h('form', { class: 'users-add-form', 'aria-label': 'Add an identity' });
  const kind = h('select', { 'aria-label': 'Identity type' },
    h('option', { value: 'user' }, 'Person'), h('option', { value: 'bot' }, 'Bot'));
  const aadId = h('input', {
    type: 'text',
    required: true,
    autocomplete: 'off',
    placeholder: 'User AAD ID or bot app ID',
    'aria-label': 'User AAD ID or bot app ID',
  });
  const displayName = h('input', {
    type: 'text',
    autocomplete: 'off',
    placeholder: 'Display name (optional)',
    'aria-label': 'Display name (optional)',
  });
  const submit = h('button', { class: allow ? 'primary' : 'danger', type: 'submit' }, allow ? 'Allow identity' : 'Block identity');
  form.append(kind, aadId, displayName, submit);
  form.addEventListener('submit', async (event) => {
    event.preventDefault();
    const id = aadId.value.trim().replace(/^bot:/i, '');
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(id)) {
      showToast('Enter a valid GUID and select Person or Bot', { error: true });
      aadId.focus();
      return;
    }
    const userId = kind.value === 'bot' || /^bot:/i.test(aadId.value.trim()) ? `bot:${id}` : id;
    if (!await confirmDialog(`${allow ? 'Allow' : 'Block'} ${displayName.value.trim() || userId}?\n\nOnly this identity in the current mode changes.`)) return;
    submit.disabled = true;
    try {
      await put(`/api/twin/users/${encodeURIComponent(userId)}/${allow ? 'allowlist' : 'block'}`, {
        ...(allow ? { allowed: true } : { blocked: true }),
        ...(displayName.value.trim() ? { displayName: displayName.value.trim() } : {}),
      });
      showToast('Identity saved');
      await loadGlobalUsers(host);
    } catch (err) {
      showToast(`Save failed: ${err.message}`, { error: true });
      submit.disabled = false;
    }
  });
  details.appendChild(form);
  return details;
}

function userAdmissionLabel(user, accessMode, ownerUserId) {
  if (ownerUserId && (user.userId === ownerUserId || user.aadOid === ownerUserId)) return 'Owner';
  const blocked = user.accessState ? user.accessState === 'blocked'
    : accessMode === 'allowlist' ? user.allowedAt == null : !!user.blocked || user.blockedAt != null;
  return blocked ? accessMode === 'allowlist' ? 'Not allowed' : 'Blocked' : 'Allowed';
}

function sumCreditUsage(users) {
  let usedNanoAiu = 0, turnCount = 0;
  for (const user of users) {
    const usage = user.creditUsage;
    if (!Number.isSafeInteger(usage?.usedNanoAiu) || usage.usedNanoAiu < 0
      || !Number.isSafeInteger(usage?.turnCount) || usage.turnCount < 0) return null;
    usedNanoAiu += usage.usedNanoAiu;
    turnCount += usage.turnCount;
    if (!Number.isSafeInteger(usedNanoAiu) || !Number.isSafeInteger(turnCount)) return null;
  }
  return { usedNanoAiu, usedCredits: usedNanoAiu / 1e9, turnCount };
}

function renderUserCreditColumns(user, botCreditUsage) {
  const usage = user.creditUsage;
  const name = user.displayName || user.userId;
  const bot = user.kind === 'bot';
  const format = value => value.toLocaleString(undefined, { maximumFractionDigits: 9 });
  const amount = usage ? format(usage.usedCredits) : 'Unknown';
  const value = h('div', { class: 'users-credit-value',
    title: 'Recorded usage for this identity in the current UTC month. Linked-bot usage is a separate UI subtotal.' },
    h('span', { class: 'small muted' }, bot ? 'Bot' : 'Self'),
    h('strong', {}, amount),
    ...(!bot ? [h('span', { class: 'small muted users-linked-bot-credits' },
      `Linked bots: ${botCreditUsage ? format(botCreditUsage.usedCredits) : 'Unavailable'}`)] : []));
  const label = !usage ? 'Unavailable' : 'Recorded';
  const status = h('div', { class: 'users-credit-status', role: 'status' },
    h('strong', { class: !usage ? 'muted' : 'ok' }, label));
  const actions = h('div', { class: 'users-credit-actions', 'data-credit-identity': user.userId });
  if (!usage) {
    actions.append(h('span', { class: 'small muted' }, 'Unavailable'));
  } else {
    const details = h('button', { type: 'button', class: 'secondary users-credit-details',
      'aria-label': `View AI credit usage for ${name}` }, 'Details');
    details.addEventListener('click', () => {
      const from = h('input', { type: 'datetime-local', 'aria-label': 'From time' });
      const to = h('input', { type: 'datetime-local', 'aria-label': 'To time (exclusive)' });
      const conversation = h('input', { type: 'text', placeholder: 'All conversations', 'aria-label': 'Conversation ID' });
      const result = h('div', { 'aria-live': 'polite' });
      const apply = h('button', { type: 'button', class: 'secondary' }, 'Apply filters');
      const load = async () => {
        const query = new URLSearchParams();
        if (from.value) query.set('from', String(new Date(from.value).getTime()));
        if (to.value) query.set('to', String(new Date(to.value).getTime()));
        if (conversation.value.trim()) query.set('conversationId', conversation.value.trim());
        apply.disabled = true;
        try {
          const data = await get(`/api/twin/user-credit-usage/${encodeURIComponent(user.userId)}?${query}`);
          result.replaceChildren(
            h('p', {}, `Recorded AI credits: ${format(data.usedCredits)} across ${data.turnCount} ${data.turnCount === 1 ? 'turn' : 'turns'}`),
            h('p', { class: 'small muted' }, 'Latest 100 turns in this range. Times use your local time zone; the To boundary is exclusive.'),
            h('div', { class: 'users-credit-table-scroll', tabindex: '0', role: 'region',
              'aria-label': 'Turn credit records' },
            h('table', { class: 'data-table users-credit-details-table' },
              h('thead', {}, h('tr', {}, ...['Turn ID', 'Completed', 'Conversation ID', 'Conversation name', 'AI credits'].map(text => h('th', {}, text)))),
              h('tbody', {}, ...data.entries.map(entry => h('tr', {},
                h('td', {}, entry.turnId),
                h('td', {}, fmtTs(entry.finishedAt)),
                h('td', {}, entry.conversationId),
                h('td', {}, entry.conversationName || 'Name unavailable'),
                h('td', {}, format(entry.creditNano / 1e9))))))));
        } catch (error) {
          result.replaceChildren(h('p', { class: 'bad', role: 'alert' }, `Credit usage query failed: ${error.message}`));
        } finally {
          apply.disabled = false;
        }
      };
      apply.addEventListener('click', load);
      openModal({
        title: `AI credits — ${name}`,
        subtitle: 'Recorded usage for this identity only. Linked-bot subtotals do not change these records.',
        bodyNode: h('div', { class: 'users-token-budget' },
          h('p', { class: 'small muted' }, 'Complete service billing amounts for completed business turns and outbound RAI checks. Rejected RAI messages can still cost credits. Missing or partial RAI amounts remain in check metadata, not these totals.'),
          h('div', { class: 'users-credit-filters' },
            h('label', {}, h('span', {}, 'From'), from),
            h('label', {}, h('span', {}, 'To (exclusive)'), to),
            h('label', {}, h('span', {}, 'Conversation ID'), conversation), apply),
          result,
          h('p', { class: 'small muted' }, 'History is retained. These filters query historical usage; monthly limits count only the current UTC month.')),
        width: '1100px', onClose: () => details.focus(),
      });
      void load();
    });
    actions.append(details);
  }
  return { value, status, actions };
}

function editUserRole(user, host, trigger) {
  const name = h('input', { type: 'text', value: user.roleName || '', maxlength: 64, required: true });
  const instructions = h('textarea', { rows: 7, maxlength: 4000, required: true }, user.roleInstructions || '');
  const status = h('p', { class: 'small', role: 'status' });
  const save = h('button', { type: 'submit' }, 'Save role');
  const remove = h('button', { type: 'button', class: 'secondary', disabled: !user.roleName }, 'Remove role');
  const persist = async role => {
    save.disabled = remove.disabled = true;
    status.textContent = 'Saving...';
    try {
      await put(`/api/twin/users/${encodeURIComponent(user.userId)}/role`, { role });
      modal.close();
      showToast(role ? 'Role saved' : 'Role removed');
      await loadGlobalUsers(host);
    } catch (error) {
      status.textContent = `Role update failed: ${error.message}`;
      status.setAttribute('role', 'alert');
      save.disabled = false;
      remove.disabled = !user.roleName;
    }
  };
  remove.addEventListener('click', () => { void persist(null); });
  const form = h('form', { class: 'tw-dialog-form', onsubmit: event => {
    event.preventDefault();
    void persist({ name: name.value.trim(), instructions: instructions.value.trim() });
  } },
    h('label', {}, 'Role name', name),
    h('label', {}, 'Instructions', instructions),
    h('p', { class: 'small muted' },
      'Owner-authored collaboration scope for this identity across this Twin instance. A title alone grants nothing. Tool permissions and required human confirmations still apply. Bots do not inherit their owner\'s role.'),
    h('p', { class: 'small muted' },
      'Changes apply to newly received messages, including existing conversations. Already queued work and history are unchanged. This does not grant access to other conversations.'),
    status,
    h('div', { class: 'tw-dialog-actions' }, remove, save));
  const modal = openModal({ title: 'Role', subtitle: user.displayName || user.userId, bodyNode: form,
    initialFocus: name, onClose: () => trigger.focus() });
}

function renderGlobalUserRow(user, host, { accessMode, ownerUserId }, nested, botCreditUsage) {
  const blocked = user.accessState === 'blocked';
  const owner = user.userId === ownerUserId;
  const stableToolIdentity = /^(?:bot:)?[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(user.userId)
    && (user.kind === 'bot') === user.userId.toLowerCase().startsWith('bot:');
  const sharedName = user.ownerDisplayName || user.ownerUserId;
  const admission = userAdmissionLabel(user, accessMode, ownerUserId);
  const credits = renderUserCreditColumns(user, botCreditUsage);
  if (!owner && user.creditLimit) {
    const formatCredits = value => value.toLocaleString(undefined, { maximumFractionDigits: 9 });
    credits.status.append(h('span', { class: 'small muted' },
      !user.creditLimit.period ? 'Monthly quota period unavailable'
        : `${user.creditLimit.period.key}: ${formatCredits(user.creditLimit.usedCredits)} used this month · ${user.creditLimit.limitCredits === null
          ? 'Unlimited' : `${formatCredits(user.creditLimit.remainingCredits)} remaining / ${formatCredits(user.creditLimit.limitCredits)} monthly limit`}`));
    const changeLimit = h('button', { type: 'button', class: 'secondary users-edit-credit-limit',
      'aria-label': `Change AI credit limit for ${user.displayName || user.userId}` }, 'Change limit');
    changeLimit.addEventListener('click', () => editCreditLimit(
      user.displayName || user.userId, `/api/twin/users/${encodeURIComponent(user.userId)}/credit-limit`,
      user.creditLimit, () => loadGlobalUsers(host), changeLimit));
    credits.actions.append(changeLimit);
  }
  const subjectName = sharedName || user.displayName || user.userId;
  const sharedNote = '\n\nThe person and all their known owned bots share this score. Their access states stay unchanged.';
  const applyOwned = h('input', { type: 'checkbox', disabled: owner });
  const allowList = accessMode === 'allowlist';
  const action = allowList ? blocked ? 'Add to allow list' : 'Remove from allow list' : blocked ? 'Allow' : 'Block';
  const blockBtn = h('button', {
    class: blocked ? 'secondary' : 'danger',
    type: 'button',
    disabled: owner,
  }, allowList ? blocked ? 'Allow' : 'Remove' : blocked ? 'Allow' : 'Block');
  blockBtn.addEventListener('click', async () => {
    if (!await confirmDialog(`${action} ${user.displayName || user.userId} in ${accessMode === 'open' ? 'block list' : 'allow list'} mode?\n\n${applyOwned.checked ? 'Also applies to all currently known owned bots.' : 'Only this identity changes.'} The other mode and shared score stay unchanged.`)) return;
    blockBtn.disabled = true;
    try {
      await put(`/api/twin/users/${encodeURIComponent(user.userId)}/${accessMode === 'allowlist' ? 'allowlist' : 'block'}`, {
        ...(accessMode === 'allowlist' ? { allowed: blocked } : { blocked: !blocked }),
        applyOwnedBots: user.kind === 'user' && applyOwned.checked,
      });
      showToast(`${action} saved`);
      await loadGlobalUsers(host);
    } catch (err) {
      showToast(`Access update failed: ${err.message}`, { error: true });
      blockBtn.disabled = false;
    }
  });

  const resetBtn = h('button', {
    class: 'secondary',
    type: 'button',
    disabled: owner || user.riskCount === 0,
  }, 'Reset score');
  resetBtn.addEventListener('click', async () => {
    if (!await confirmDialog(`Reset the risk score for ${subjectName} to 0?\n\nAccess states will not change.${user.kind === 'bot' && !user.ownerUserId ? '' : sharedNote}`)) return;
    resetBtn.disabled = true;
    try {
      await post(`/api/twin/users/${encodeURIComponent(user.userId)}/risk-reset`, {});
      showToast('Risk score reset');
      await loadGlobalUsers(host);
    } catch (err) {
      showToast(`Reset failed: ${err.message}`, { error: true });
      resetBtn.disabled = false;
    }
  });

  const latestTeamsMri = user.latestTeamsMri;
  const mriCell = latestTeamsMri
    ? h('div', { class: 'users-mri' },
        h('code', { title: latestTeamsMri }, truncate(latestTeamsMri, 26)),
        h('button', {
          class: 'secondary',
          type: 'button',
          title: 'Copy latest observed Teams MRI',
          'aria-label': 'Copy latest observed Teams MRI',
          onclick: () => { void copyToClipboard(latestTeamsMri); },
        }, 'Copy'))
    : h('span', { class: 'muted' }, '—');

  return h('div', { class: `users-identity-row${nested ? ' users-bot-row' : ''}`, 'data-user-id': user.userId },
    h('div', { class: 'users-identity' },
      h('div', { class: 'users-identity-name' },
        h('strong', {}, user.displayName || (nested ? 'Unnamed bot' : `Person ${truncate(user.userId, 12)}`)),
        h('span', { class: 'small muted' }, nested ? 'Bot' : 'Person')),
      ...(!owner && stableToolIdentity ? [h('button', {
        class: 'secondary', type: 'button', 'aria-label': `Edit role for ${user.displayName || user.userId}`,
        onclick: event => editUserRole(user, host, event.currentTarget),
      }, user.roleName ? `Role: ${user.roleName}` : 'Assign role')] : []),
      h('details', { class: 'users-identity-details' },
        h('summary', { class: 'small muted' }, 'Identity details'),
        h('code', {}, user.userId),
        h('button', { class: 'secondary', type: 'button', onclick: () => { void copyToClipboard(user.userId); } }, 'Copy ID'),
        h('span', { class: 'small muted' }, 'Latest Teams MRI'), mriCell)),
    credits.value,
    credits.status,
    credits.actions,
    h('div', { class: 'users-score', title: sharedName ? 'Shared risk score' : 'Risk score' },
      h('strong', {}, String(user.riskCount))),
    h('span', { class: `status-pill ${owner || !blocked ? 'ok' : 'bad'}`, title: 'Admission permission' },
      admission),
    h('div', { class: 'users-row-controls' },
      h('div', { class: 'users-row-buttons' }, resetBtn, blockBtn),
      ...(user.kind === 'user' ? [h('label', { class: 'users-owned-toggle small muted' },
        applyOwned, 'Apply to all owned bots')] : [])),
    h('div', { class: 'users-tool-access' },
      h('button', { class: 'secondary', type: 'button', disabled: owner || !stableToolIdentity,
        title: owner ? 'The human owner is exempt' : !stableToolIdentity
          ? 'A verified AAD or bot identity is required' : 'Configure tools for only this identity',
        onclick: () => {
          const editor = h('div');
          openModal({ title: 'Tool permissions', subtitle: user.displayName || user.userId, bodyNode: editor,
            width: 'min(1000px, calc(100vw - 32px))' });
          void loadExternalToolMode(editor, user);
        } }, owner ? 'Owner exempt' : 'Configure')),
    h('div', { class: 'users-updated small muted' },
      h('span', { title: fmtTs(user.updatedAt) }, fmtTs(user.updatedAt))),
  );
}

function editCreditLimit(name, endpoint, limit, refresh, trigger) {
  if (!limit?.period) {
    showToast('Monthly quota period unavailable. Reload after the service update.', { error: true });
    return;
  }
  const formatCredits = value => value.toLocaleString(undefined, { maximumFractionDigits: 9 });
  const unlimited = h('input', { type: 'checkbox', checked: limit.limitNano === null, 'aria-label': 'Unlimited credits' });
  const amount = h('input', { type: 'text', inputmode: 'decimal', 'aria-label': 'Credit limit', autocomplete: 'off' });
  if (limit.limitNano !== null) {
    const fraction = String(limit.limitNano % 1e9).padStart(9, '0').replace(/0+$/, '');
    amount.value = `${Math.floor(limit.limitNano / 1e9)}${fraction ? `.${fraction}` : ''}`;
  }
  amount.disabled = unlimited.checked;
  unlimited.addEventListener('change', () => { amount.disabled = unlimited.checked; });
  const error = h('p', { class: 'bad', role: 'alert' });
  const save = h('button', { type: 'submit' }, 'Save limit');
  const form = h('form', { class: 'tw-dialog-form',
    onsubmit: async event => {
      event.preventDefault();
      const value = amount.value.trim();
      if (!unlimited.checked && !/^(0|[1-9]\d*)(\.\d{1,9})?$/.test(value)) {
        error.textContent = 'Enter a nonnegative decimal with at most nine fractional digits.'; return;
      }
      if (!await confirmDialog(`Save the monthly AI-credit limit for ${name}? The allowance resets each calendar month at 00:00 UTC. Historical usage records are retained; the configured limit stays unchanged. This gates new turns only; in-flight work may exceed the limit.`)) return;
      save.disabled = true;
      try {
        await put(endpoint, { limitCredits: unlimited.checked ? null : value });
        modal.close();
        await refresh();
      } catch (failure) {
        error.textContent = `Limit save could not be confirmed: ${failure.message}. Reload before retrying.`;
      } finally { save.disabled = false; }
    },
  },
    h('p', {}, `Quota month: ${limit.period.key} (${limit.period.timeZone}). This month: ${formatCredits(limit.usedCredits)} AI credits.`),
    h('label', {}, 'Credit limit ', amount), h('label', { class: 'users-switch' }, unlimited, 'Unlimited'),
    h('p', { class: 'small muted' }, 'Calendar-month usage starts at zero on the first day of each month at 00:00 UTC. The configured limit stays unchanged. Completed-turn finish time determines the month. Historical usage records are retained and do not consume later months. Zero blocks new turns. No reservations or in-flight hard cap.'),
    error, h('div', { class: 'tw-dialog-actions' },
      h('button', { type: 'button', class: 'secondary', onclick: () => modal.close() }, 'Cancel'), save));
  const modal = openModal({
    title: `Monthly AI credit limit — ${name}`,
    bodyNode: form,
    width: '640px',
    ...(trigger ? { onClose: () => trigger.focus() } : {}),
  });
}

async function loadExternalCreditUsage(host, quotaRequest, usersRequest) {
  try {
    const [directory, accountQuota] = await Promise.all([
      usersRequest ?? get('/api/twin/users'),
      (quotaRequest ?? get('/api/copilot-quota')).catch(error => ({ status: 'unavailable', detail: error.message })),
    ]);
    if (!Array.isArray(directory?.users) || !directory.ownerUserId) throw new Error('Identity usage directory is unavailable');
    const budget = sumCreditUsage(directory.users.filter(user => user.kind === 'bot'
      ? user.ownerUserId && user.ownerUserId !== directory.ownerUserId
      : user.userId !== directory.ownerUserId));
    if (!budget) throw new Error('Identity usage totals are unavailable');
    const format = value => value.toLocaleString(undefined, { maximumFractionDigits: 9 });
    host.id = 'users-external-credit-usage';
    host.replaceChildren(
      h('h2', {}, 'Known external callers: recorded AI credit usage'),
      h('p', { class: 'muted small' },
        'This UI subtotal uses existing Owner links. This Twin’s owner and their linked bots are excluded. Unlinked bots remain separate in the list and are not classified as own or external.'),
      h('p', { class: 'muted small' },
        'Each identity is counted once. Self usage and linked-bot subtotals are display views, not additional charges.'),
      h('p', { role: 'status' },
        `Recorded external usage: ${format(budget.usedCredits)} AI credits across ${budget.turnCount} turns`),
      h('p', { class: 'muted small' },
        'These totals include completed business turns and outbound RAI checks with complete service billing data. Interrupted business turns and incomplete amounts are excluded. Historical usage rows, conversation history and settings are retained.'),
      renderInlineAccountBalance(accountQuota),
      h('p', { class: 'small muted' }, 'Displayed usage and limits use the current UTC month. Details can query retained historical records. In-flight or concurrent work may exceed a limit. Unlinked bots are not assigned to the known-external pool.'),
    );
    if (directory.externalCreditLimit) {
      const limit = directory.externalCreditLimit;
      if (!limit.period) throw new Error('Monthly quota period is unavailable. Reload after the service update.');
      const externalBtn = h('button', { type: 'button', class: 'secondary' }, 'Change external limit');
      externalBtn.addEventListener('click', () => editCreditLimit('Known external callers', '/api/twin/external-credit-limit',
        limit, () => loadExternalCreditUsage(host), externalBtn));
      host.append(h('p', { class: 'small' }, limit.limitCredits === null
        ? `Known-external monthly limit (${limit.period.key}): Unlimited · Used this month: ${format(limit.usedCredits)}`
        : `Known-external monthly limit (${limit.period.key}): ${format(limit.limitCredits)} · Used this month: ${format(limit.usedCredits)} · Remaining: ${format(limit.remainingCredits)}`),
      externalBtn);
    }
  } catch (err) {
    renderUsersError(host, 'External AI credit usage unavailable', err, () => loadExternalCreditUsage(host));
  }
}

function renderUsersError(host, title, err, retry) {
  host.innerHTML = '';
  const retryBtn = h('button', { class: 'secondary', type: 'button' }, 'Retry');
  retryBtn.addEventListener('click', retry);
  host.appendChild(h('div', { class: 'users-error', role: 'alert' },
    h('strong', {}, title),
    h('span', { class: 'small muted' }, err.message),
    retryBtn,
  ));
}

// ---- Chat detail (production + test-chat branches share one renderer) ----
//
// One page, two lanes: production (sends to Teams) and zero-or-more test
// branches (sandboxed). The branch is picked from `?branch=<testChatId>` in
// the URL — without it, production is active. The renderer pulls the right
// data + SSE channels for the active branch and renders the same shell.
//
// Test branches inherit prompts + context from production; editing context
// happens on Production only (Context tab on a test branch is read-only).

async function renderConversationDetail(id, branchId, dayKey, occurrenceId) {
  await renderChatPage(id, branchId || null, dayKey || null, occurrenceId || null);
}

/** The channel-scope id for a Teams channel thread id (strip `;messageid=…`),
 *  or null for a non-thread id. Mirror of the server-side helper. */
function channelScopeIdOf(id, kind) {
  const i = id.indexOf(';messageid=');
  return i > 0 && isChannelScopeIdOf(id.slice(0, i), kind) ? id.slice(0, i) : null;
}

function isChannelScopeIdOf(id, kind) {
  return (kind === undefined || kind === 'unknown' || kind === 'channel')
    && /^19:[^;\s]+@thread\.(?:tacv2|skype)$/i.test(id);
}

const NUMERIC_TEAMS_MESSAGE_ID_RE = /^\d+$/;
const TEAMS_CHAT_ID_RE = /^19:[^;\s]+@(?:thread\.v2|unq\.gbl\.spaces)$/i;

/** Construct a Teams deep link for a single message from conversation addressing metadata. */
function buildTeamsMessageUrl(conv, messageId, { isTest = false } = {}) {
  if (isTest || !conv || typeof conv.id !== 'string' || conv.id.startsWith('test.')) return null;
  if (typeof messageId !== 'string' || !NUMERIC_TEAMS_MESSAGE_ID_RE.test(messageId)) return null;
  const teams = conv.teams;
  if (!teams || typeof teams !== 'object') return null;
  if (conv.kind === 'channel') {
    const { channelId, rootMessageId } = teams;
    if (typeof channelId !== 'string' || !isChannelScopeIdOf(channelId, 'channel')) return null;
    if (typeof rootMessageId !== 'string' || rootMessageId.startsWith('twin.pending.') || !NUMERIC_TEAMS_MESSAGE_ID_RE.test(rootMessageId)) {
      return null;
    }
    return `https://teams.microsoft.com/l/message/${encodeURIComponent(channelId)}/${encodeURIComponent(messageId)}?parentMessageId=${encodeURIComponent(rootMessageId)}`;
  }
  if (conv.kind !== 'groupChat' && conv.kind !== 'personal') return null;
  const { chatId, rootMessageId } = teams;
  if (typeof chatId !== 'string' || !TEAMS_CHAT_ID_RE.test(chatId)) return null;
  const context = encodeURIComponent(JSON.stringify({ contextType: 'chat' }));
  if (rootMessageId) {
    if (typeof rootMessageId !== 'string' || !NUMERIC_TEAMS_MESSAGE_ID_RE.test(rootMessageId)) return null;
    return `https://teams.microsoft.com/l/message/${chatId}/${encodeURIComponent(messageId)}?parentMessageId=${encodeURIComponent(rootMessageId)}&context=${context}`;
  }
  return `https://teams.microsoft.com/l/message/${chatId}/${encodeURIComponent(messageId)}?context=${context}`;
}

function createTeamsLogoIcon() {
  const ns = 'http://www.w3.org/2000/svg';
  const svg = document.createElementNS(ns, 'svg');
  svg.setAttribute('class', 'teams-link-icon');
  svg.setAttribute('viewBox', '0 0 16 16');
  svg.setAttribute('aria-hidden', 'true');
  svg.setAttribute('focusable', 'false');
  const head = document.createElementNS(ns, 'circle');
  head.setAttribute('cx', '11.4');
  head.setAttribute('cy', '4');
  head.setAttribute('r', '2');
  head.setAttribute('fill', '#7B83EB');
  const body = document.createElementNS(ns, 'path');
  body.setAttribute('d', 'M9 6.8h4.2c.8 0 1.4.6 1.4 1.4v2.6a3.2 3.2 0 0 1-3.2 3.2h-.2A2.2 2.2 0 0 1 9 11.8V6.8z');
  body.setAttribute('fill', '#7B83EB');
  const badge = document.createElementNS(ns, 'rect');
  badge.setAttribute('x', '1.5');
  badge.setAttribute('y', '4.2');
  badge.setAttribute('width', '8.4');
  badge.setAttribute('height', '8.4');
  badge.setAttribute('rx', '1.6');
  badge.setAttribute('fill', '#5059C9');
  const letter = document.createElementNS(ns, 'path');
  letter.setAttribute('d', 'M3.5 6h4.4v1.1H6.3v3.7H5.1V7.1H3.5V6z');
  letter.setAttribute('fill', '#ffffff');
  svg.append(head, body, badge, letter);
  return svg;
}

function buildTeamsMessageLink(url, messageId) {
  const label = `Open in Teams (messageId: ${messageId})`;
  const link = h('a', {
    class: 'chip chip-link chip-teams-link',
    href: url,
    target: '_blank',
    rel: 'noopener noreferrer',
    title: label,
    'aria-label': label,
    onclick: (e) => { e.stopPropagation(); },
  }, createTeamsLogoIcon());
  wireExternalLink(link);
  return link;
}

// Fire-schedule popover for the chat-compose toolbar. Returns an empty node
// (no chrome at all) when the conv has no schedules. Otherwise: a small
// "↺ Fire schedule" details, expanded into a list of clickable schedule
// names. Clicking one POSTs to /schedules/:id/test, optionally with
// targetTestChatId when we're on a test branch — same script-run + prompt
// render in both cases; only the dispatch endpoint differs.
function buildFireScheduleControl({ convSchedules, isTest, activeTestChatId, convId }) {
  if (!convSchedules || convSchedules.length === 0) {
    // Discoverable even with zero schedules: show the control with an
    // empty-state popover that links to the new-schedule form (pre-bound to
    // this conversation) so the affordance is findable, not hidden.
    const newHref = convId
      ? `#/schedules/new?conv=${encodeURIComponent(convId)}`
      : '#/schedules/new';
    return h('details', { class: 'fire-schedule' },
      h('summary', { class: 'small ghost', title: 'No schedules yet for this conversation' }, 'Fire schedule'),
      h('div', { class: 'fire-popover' },
        h('div', { class: 'small muted', style: 'padding:4px 8px 6px' },
          'No schedules bound to this conversation yet.'),
        h('div', { style: 'padding:0 8px 8px' },
          h('a', { class: 'primary-link small', href: newHref }, '+ Create a schedule'),
        ),
      ),
    );
  }
  const list = h('div', { class: 'fire-list' });
  for (const sched of convSchedules) {
    const row = h('button', {
      class: 'fire-item',
      title: `cron: ${sched.cron}${sched.script ? ' · has script' : ''}`,
      onclick: async (e) => {
        e.preventDefault();
        const body = isTest ? { targetTestChatId: activeTestChatId } : {};
        try {
          const r = await post(`/api/twin/schedules/${encodeURIComponent(sched.id)}/test`, body);
          const targetLabel = isTest ? 'test branch' : 'production';
          showToast(`fired into ${targetLabel} · status=${r.status}`);
        } catch (err) {
          showToast(`fire failed: ${err.message}`, { error: true });
        } finally {
          // Close the popover after click.
          const det = e.target.closest('details');
          if (det) det.open = false;
        }
      },
    },
      h('span', { class: 'fire-name' }, sched.displayName || sched.id),
      h('span', { class: 'fire-cron mono small muted' }, sched.cron),
    );
    list.appendChild(row);
  }
  return h('details', { class: 'fire-schedule' },
    h('summary', { class: 'small ghost', title: `Fire one of ${convSchedules.length} schedule(s) into the active branch` }, 'Fire schedule'),
    h('div', { class: 'fire-popover' },
      h('div', { class: 'small muted', style: 'padding:4px 8px 6px' },
        isTest
          ? 'Runs the script + prompt into THIS test branch. Does not advance the cron.'
          : 'Runs the script + prompt into Production. Same as schedule detail “Test now”.',
      ),
      list,
    ),
  );
}

async function renderChatPage(convId, branchId, dayKey, occurrenceId) {
  const preservedComposerDraft =
    conversationShellHandle && main.querySelector('.chat-compose')?.dataset.mode !== 'command'
      ? main.querySelector('.chat-compose textarea')?.value ?? ''
      : '';
  // Kick off the React island import in parallel with the data fetch below
  // — by the time `renderImageBody()`/the final mount need it (well after
  // several more awaited round-trips), it's already resolved.
  const convIslandPromise = loadConvIsland();

  // ---- Load production conv + all child test branches + schedules ----
  const [conv, initialChildTestChats, allSchedules] = await Promise.all([
    get(`/api/twin/conversations/${encodeURIComponent(convId)}`),
    get(`/api/twin/conversations/${encodeURIComponent(convId)}/test-chats`).catch(() => []),
    get('/api/twin/schedules').catch(() => []),
  ]);
  let allChildTestChats = initialChildTestChats;
  const convIsland = await convIslandPromise;
  // Schedules bound to this conv. Available to fire into the active branch.
  const convSchedules = allSchedules.filter((s) => s.conversationId === convId);

  // Message threads navigate to independent conversations, never merged timelines.
  const chatParentId = conv.chatParentId || conv.parentChatId || null;
  const chatParent = chatParentId
    ? await get(`/api/twin/conversations/${encodeURIComponent(chatParentId)}`).catch(() => null)
    : null;
  const personalRootId = conv.personalScopeId || chatParent?.personalScopeId || (conv.isChatSettings ? convId : null);
  const channelRootId = personalRootId || channelScopeIdOf(convId, conv.kind)
    || (conv.kind === 'channel' || isChannelScopeIdOf(convId, conv.kind) ? convId : null);
  const threadRootId = channelRootId || chatParentId || convId;
  let channelThreads = [];
  if (threadRootId) {
    channelThreads = await get(`/api/twin/conversations/${encodeURIComponent(threadRootId)}/threads`).catch(() => []);
    if (personalRootId) {
      const rows = await get('/api/twin/conversations').catch(() => []);
      const byId = new Map(rows.map(t => [t.id, t]));
      channelThreads = channelThreads.map(t => ({
        ...t, chatParentId: t.chatParentId ?? byId.get(t.threadId || t.id)?.chatParentId,
      }));
      const mainIds = new Set(channelThreads.filter(t => !t.chatParentId).map(t => t.threadId || t.id));
      const listedIds = new Set(channelThreads.map(t => t.threadId || t.id));
      channelThreads.push(...rows.filter(t =>
        t.chatParentId && mainIds.has(t.chatParentId) && !listedIds.has(t.id)));
    } else if (!channelRootId) {
      channelThreads = channelThreads.filter(t => t.chatParentId === threadRootId || t.kind === 'schedule-occurrence');
    }
    if (channelRootId && channelRootId !== conv.id) {
      allChildTestChats = await get(
        `/api/twin/conversations/${encodeURIComponent(channelRootId)}/test-chats`,
      ).catch(() => []);
    }
  }
  const scopeConv = channelRootId && channelRootId !== conv.id
    ? await get(`/api/twin/conversations/${encodeURIComponent(channelRootId)}`).catch(() => conv)
    : chatParent || conv;
  const activeOccurrence = occurrenceId
    ? channelThreads.find((thread) => thread.occurrenceId === occurrenceId) || null
    : null;
  const activeOccurrenceId = activeOccurrence?.occurrenceId || null;
  if (activeOccurrence?.threadId != null) {
    window.location.hash = `#/conversations/${encodeURIComponent(activeOccurrence.threadId)}`;
    return;
  }
  if (occurrenceId && !activeOccurrence) {
    showToast('schedule occurrence not found — showing the channel instead', { error: true });
  }
  const activeOccurrenceSchedule = activeOccurrence?.scheduleId
    ? allSchedules.find((schedule) => schedule.id === activeOccurrence.scheduleId) || null
    : null;

  // ---- Date filtering ----
  //
  // `dayKey` (?day=YYYY-MM-DD) freezes the events log to a single UTC day.
  // When unset we're "live" and the events log auto-appends from SSE.
  //
  // The day strip + native date picker render under the chat header. The
  // strip's day metadata comes from a parallel /event-days fetch — same
  // endpoint for prod and test branches, parameterised on the active
  // subject id (conv id for prod, test-chat id for test). The "today"
  // anchor uses LOCAL date for human-friendly labels but each request
  // converts back to UTC YYYY-MM-DD when hitting the server (server stores
  // ts in UTC and partitions by UTC day).
  const dayParam = (typeof dayKey === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(dayKey)) ? dayKey : null;

  // ---- Load active-branch data ----
  let activeKind = 'prod';
  let tc = null;
  let events, subagentCalls, trackerCardsUi = [];
  const eventsQs = activeOccurrenceId
    ? `?occurrence=${encodeURIComponent(activeOccurrenceId)}`
    : dayParam
      ? `?day=${encodeURIComponent(dayParam)}`
      : '';
  if (branchId) {
    try {
      const [tcRow, evs, subs, tcards] = await Promise.all([
        get(`/api/twin/test-chats/${encodeURIComponent(branchId)}`),
        get(`/api/twin/test-chats/${encodeURIComponent(branchId)}/events${eventsQs}`).catch(() => []),
        get(`/api/twin/test-chats/${encodeURIComponent(branchId)}/subagent-calls${eventsQs}`).catch(() => []),
        get(`/api/twin/test-chats/${encodeURIComponent(branchId)}/tracker-cards`).catch(() => []),
      ]);
      if (tcRow.base?.id !== convId) {
        showToast('test branch belongs to a different conversation — switching to production', { error: true });
      } else {
        activeKind = 'test';
        tc = tcRow;
        events = evs;
        subagentCalls = subs;
        trackerCardsUi = Array.isArray(tcards) ? tcards : [];
      }
    } catch {
      showToast('test branch not found — switching to production', { error: true });
    }
  }
  if (activeKind === 'prod') {
    [events, subagentCalls, trackerCardsUi] = await Promise.all([
      get(`/api/twin/conversations/${encodeURIComponent(convId)}/events${eventsQs}`),
      get(`/api/twin/conversations/${encodeURIComponent(convId)}/subagent-calls${eventsQs}`).catch(() => []),
      activeOccurrenceId
        ? Promise.resolve([])
        : get(`/api/twin/conversations/${encodeURIComponent(convId)}/tracker-cards`).catch(() => []),
    ]);
    if (activeOccurrenceId) {
      subagentCalls = subagentCalls.filter((call) => call.occurrenceId === activeOccurrenceId);
    }
    if (!Array.isArray(trackerCardsUi)) trackerCardsUi = [];
  }

  // Map reply_event_id -> the full bot_messages row for the bot's own posted
  // messages. Powers the per-message tech footer (Teams messageId, semantic
  // ref, edit count, reactions) and the "delete from Teams" button.
  // Only prod conversations post to Teams; test chats never do (map stays empty).
  const botMsgByEventId = new Map();
  // Track which event ids have been Teams-deleted in this session, so the
  // button can flip to a "deleted" state without a reload (we KEEP the local
  // row, so a refetch would otherwise re-show the active button).
  const teamsDeletedEventIds = new Set();
  async function refreshBotMessages() {
    if (activeKind !== 'prod') return;
    try {
      const botMsgs = await get(`/api/twin/conversations/${encodeURIComponent(convId)}/bot-messages?limit=200`);
      // Rebuild fresh so removed reactions / superseded rows don't linger.
      botMsgByEventId.clear();
      for (const m of botMsgs) {
        if (m.replyEventId) botMsgByEventId.set(m.replyEventId, m);
      }
    } catch { /* non-fatal — footer/buttons just won't show */ }
  }
  await refreshBotMessages();
  // A bot message's Teams messageId is recorded a beat after its event row is
  // created (the send round-trips to Teams first). So when a fresh bot event
  // streams in over SSE its footer can't render yet — re-pull the map shortly
  // after and re-decorate. Debounced to coalesce bursts.
  let botMsgRefreshTimer = null;
  function scheduleBotMessagesRefresh() {
    if (activeKind !== 'prod') return;
    if (botMsgRefreshTimer) clearTimeout(botMsgRefreshTimer);
    botMsgRefreshTimer = setTimeout(async () => {
      botMsgRefreshTimer = null;
      await refreshBotMessages();
      redecorateBotFooters();
    }, 1500);
  }

  const isTest = activeKind === 'test';
  // A channel THREAD inherits ALL config from its channel-scope root and is
  // VIEW-ONLY here — edit on the ⚙ Channel-settings root instead, exactly like
  // a test branch is view-only against its Production base. `settingsLocked`
  // gates every config-editing affordance; `isChannelRoot` is the editable
  // channel-settings page (config-only, no chat composer).
  const isChannelThread = !!channelScopeIdOf(convId, conv.kind);
  const isChannelRoot =
    !isTest && !isChannelThread && (conv.kind === 'channel' || isChannelScopeIdOf(convId, conv.kind));
  const isChatSettings = !!conv.isChatSettings && !isTest;
  const isChannelSettings = isChannelRoot && !activeOccurrenceId;
  const isSettingsPage = isChannelSettings || isChatSettings;
  const commandsAvailable = !isTest && !isChannelRoot && !isChatSettings && !activeOccurrenceId;
  const commandRecords = new Map();
  const commandExpanded = new Map();
  let commandBefore = null;
  let commandHistoryError = '';
  let commandHistoryLoading = false;
  let commandHistoryRefreshPending = false;
  let detailDisposed = false;
  let raiModal = null;
  const settingsLocked = isTest || isChannelThread || !!conv.personalScopeId || !!chatParentId;
  // Read-only banner copy shared by the context / sub-agents / MCP sections.
  const inheritedNote = personalRootId
    ? 'Inherited from Chat settings. Open Chat settings to edit shared configuration.'
    : chatParentId
    ? 'Inherited from the parent chat. Open the parent chat to edit shared configuration.'
    : isTest
    ? 'Inherited from the Production branch. Switch to Production to edit.'
    : 'Inherited from the channel. Open ⚙ Channel settings to edit.';
  // SDK debug-panel subject id: the conv id for prod, the test-chat id for test.
  const sdkSubjectId = isTest ? tc.id : conv.id;
  const sdkApiBase = isTest
    ? `/api/twin/test-chats/${encodeURIComponent(sdkSubjectId)}`
    : `/api/twin/conversations/${encodeURIComponent(sdkSubjectId)}`;
  const eventsApiBase = sdkApiBase; // same path root for /events + /event-days + /subagent-calls
  const initialSdkSnapshot = isSettingsPage ? null : await get(`${sdkApiBase}/sdk-snapshot`).catch(() => null);

  let actors = [];
  let selectedActor = null;

  const eventsLog = h('div', { class: 'chat-events' });

  // ───── Grouped transcript renderer ──────────────────────────────────
  //
  // The transcript is rendered from the in-memory `events` + `subagentCalls`
  // arrays by a single renderTimeline() that rebuilds `eventsLog` each time.
  // This replaces incremental DOM append so we can group consecutive same-
  // sender messages under one avatar, insert day dividers, demote metadata
  // (reactions/schedules) to centered pills, and indent sub-agent activity —
  // none of which compose cleanly with append-one-node-at-a-time.
  //
  // SSE updates mutate the arrays (dedup-by-id, replace-not-ignore) then call
  // renderTimeline(). UI disclosure state (open <details>) and in-flight button
  // state live OUTSIDE the DOM (Sets below) so a full re-render doesn't reset
  // an expanded sub-agent dump, an open inspect drawer, or a "deleting…" button.
  const GROUP_WINDOW_MS = 5 * 60 * 1000;
  const openDetails = new Set();             // disclosure keys currently open
  const deletingTeamsEventIds = new Set();   // delete-from-Teams in flight
  const abortingSubcallIds = new Set();      // abort request in flight
  const seenEventIds = new Set((events || []).map((e) => e.id).filter(Boolean));
  const seenSubcallIds = new Set((subagentCalls || []).map((c) => c.id).filter(Boolean));
  let stickyToBottom = true;
  let newSinceScroll = 0;

  // <details> whose open/closed state survives re-render. Keyed by a stable id.
  function keyedDetails(key, props, ...children) {
    const det = h('details', { ...props, ...(openDetails.has(key) ? { open: '' } : {}) }, ...children);
    det.addEventListener('toggle', () => {
      if (det.open) openDetails.add(key); else openDetails.delete(key);
    });
    return det;
  }

  function senderKeyOf(ev) {
    const role = roleClsOf(ev);
    if (role === 'bot') return 'bot';                         // all Twin posts + edits = one turn group
    if (role === 'subagent') return `subagent:${ev.actorName || ev.actor_name || ''}`;
    return `${ev.source ?? ''}:${ev.actorName || ev.actor_name || ''}`;
  }
  function isTwinSubAgentSource(source) {
    return source === 'twin-subagent' || source === 'subagent';
  }
  // Role-based class for the rail dot + sender name. Distinct from
  // eventKindMeta().cls because edits are Twin's OWN messages — they should
  // wear Twin's colour (bot/gold) with just an "edited" tag, not a separate hue.
  function roleClsOf(ev) {
    if (ev.source === 'bot') return 'bot';
    if (isTwinSubAgentSource(ev.source)) return 'subagent';
    if (ev.source === 'user') return 'user';
    const cls = eventKindMeta(ev).cls;
    if (cls === 'fail') return 'fail';
    if (cls === 'edit' || cls === 'bot') return 'bot';
    if (cls === 'system' || cls === 'schedule') return 'system';
    return 'user';
  }
  function senderLabelOf(ev) {
    return ev.actorName || ev.actor_name
      || (ev.source === 'bot' ? 'Twin' : isTwinSubAgentSource(ev.source) ? 'sub-agent' : ev.source === 'system' ? 'system' : 'unknown');
  }
  function initialsOf(name) {
    if (!name) return '•';
    const parts = String(name).trim().split(/\s+/).slice(0, 2).map((p) => p[0]).join('');
    return parts.toUpperCase() || '•';
  }
  function hashHue(s) { let h = 0; for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) >>> 0; return h % 360; }

  // Local-day key + human label for date dividers. Local (not UTC) so the label
  // matches the user's wall clock; "Today"/"Yesterday" shortcuts for recency.
  function localDayKey(ts) { return new Date(ts).toLocaleDateString('en-CA'); }
  function dayLabel(ts) {
    const k = localDayKey(ts);
    const today = localDayKey(Date.now());
    const yest = localDayKey(Date.now() - 86400000);
    if (k === today) return 'Today';
    if (k === yest) return 'Yesterday';
    return new Date(ts).toLocaleDateString(undefined, { weekday: 'short', month: 'short', day: 'numeric' });
  }

  // Classify an event into a render tier. 'meta' = low-salience metadata shown
  // as a centered pill; everything else is a normal grouped message row.
  function eventTier(ev) {
    const cls = eventKindMeta(ev).cls;
    if (ev.kind === 'newSession') return 'boundary';
    if (ev.kind === 'reaction' || ev.kind === 'scheduled' || ev.kind === 'delete' || cls === 'system') return 'meta';
    return 'message';
  }

  function renderMessageRow(ev) {
    const km = eventKindMeta(ev);
    const cls = km.cls;
    const isEdit = ev.kind === 'edit';
    const filtered = ev.kind === 'botFiltered';
    const observed = ev.fedToModel === 0;
    // auto-delete monologue interim: an interstitial progress line posted live
    // to Teams while the turn ran (mode: auto-delete). The local event is kept
    // permanently; `raw.swept` flips true once the real reply landed and the
    // Teams message was auto-removed. A PROMOTED final block carries op:'send'
    // (not 'auto-delete-interim') → no tag, renders as a normal reply.
    let adRaw = null;
    if (ev.raw && typeof ev.raw === 'object') adRaw = ev.raw;
    else if (typeof ev.rawJson === 'string') { try { adRaw = JSON.parse(ev.rawJson); } catch { adRaw = null; } }
    const autoInterim = !!(adRaw && adRaw.op === 'auto-delete-interim');
    const autoRemoved = autoInterim && !!adRaw.swept;
    const delivery = ev.deliveryStatus || null;
    const queued = delivery === 'received' || delivery === 'delivered';
    const canceled = delivery === 'canceled';
    const failed = delivery === 'failed';
    const row = h('div', { class: `msg-row ${cls}${isEdit ? ' is-edit' : ''}${observed ? ' observed' : ''}${autoRemoved ? ' auto-removed' : ''}${queued ? ' queued' : ''}${canceled ? ' canceled' : ''}${failed ? ' delivery-failed' : ''}`, 'data-event-id': ev.id, 'data-ts': String(ev.ts) });
    const tagline = [];
    if (filtered) tagline.push(h('span', { class: 'filtered-tag', title: 'The model’s monologue / process narration — it produced no user-facing JSON message. The global monologue filter (on by default) kept it out of Teams. Shown here for transparency; the agent still has it in its own context.' }, '🚫 not sent to Teams · model monologue'));
    if (autoInterim && (!raiMetadata(ev) || adRaw.delivery?.state === 'sent')) {
      if (autoRemoved) tagline.push(h('span', { class: 'swept-tag', title: 'Interim progress narration shown live in Teams while the turn ran, then automatically removed once the real reply landed. Kept here for the full record.' }, '🧹 posted to Teams, then auto-removed'));
      else tagline.push(h('span', { class: 'swept-tag', title: 'Interim progress narration posted live to Teams while the turn runs. It is automatically removed once the real reply lands (and kept here for the record); if the turn ends with no visible reply it stays in Teams.' }, '📨 shown live in Teams'));
    }
    if (observed) tagline.push(h('span', { class: 'observed-tag', title: 'Recorded for thread context but not yet sent to the agent — it gets flushed into the next @mention in this thread.' }, '👁 not yet seen by agent'));
    if (delivery === 'received') tagline.push(h('span', { class: 'queued-tag', title: 'Waiting in this conversation’s FIFO until it can be admitted to Copilot.' }, '⏳ queued'));
    else if (delivery === 'delivered') tagline.push(h('span', { class: 'queued-tag', title: 'Admitted to the active Copilot turn. It resolves when that turn finishes.' }, '➡ in active turn'));
    else if (canceled) tagline.push(h('span', { class: 'canceled-tag', title: 'Stop or restart canceled this message. It will not be replayed.' }, '⛔ canceled'));
    else if (failed) tagline.push(h('span', { class: 'failed-tag', title: 'Copilot rejected this message. Twin did not silently retry it as a later turn.' }, '⚠ failed'));
    const provenance = adRaw && typeof adRaw.provenance === 'object' ? adRaw.provenance : null;
    const sessionId = isTwinSubAgentSource(ev.source)
      && (provenance?.scenario === 'progress' || provenance?.scenario === 'done')
      && typeof provenance.sessionId === 'string'
      ? provenance.sessionId
      : null;
    if (sessionId) {
      tagline.push(h('button', {
        type: 'button',
        class: 'subagent-session-link',
        title: `Open sub-agent session ${sessionId}`,
        'aria-label': `Open sub-agent session ${sessionId}`,
        onclick: () => jumpToSubAgentSession(sessionId),
      }, 'session ', h('span', { class: 'mono' }, shortId(sessionId)), ' ↗'));
    }
    if (isEdit) tagline.push(h('span', { class: 'edit-tag', title: adRaw?.proposed ? 'Proposed text; the earlier confirmed message is unchanged.' : 'This replaced an earlier message' }, adRaw?.proposed ? '✎ proposed edit' : '✎ edited'));
    if (INFORMATIVE_BADGE_KINDS.has(ev.kind)) tagline.push(h('span', { class: `kind-badge kind-${cls}` }, ev.kind));
    if (tagline.length) row.appendChild(h('div', { class: 'msg-row-tag' }, ...tagline));
    const images = imageAttachmentsFromEvent(ev);
    row.appendChild(images.length ? renderImageBody(images) : renderEventText(ev, cls));
    const footer = (cls === 'bot' || cls === 'edit' || cls === 'user') ? buildBotFooter(ev, km) : null;
    if (footer) row.appendChild(footer);
    return row;
  }

  // Reaction/schedule/delete → slim centered pill. Reactions get the emoji +
  // a jump link to the message they target.
  function renderMetaPill(ev) {
    const km = eventKindMeta(ev);
    let content;
    if (ev.kind === 'reaction') {
      let raw = null;
      if (typeof ev.rawJson === 'string') { try { raw = JSON.parse(ev.rawJson); } catch { raw = null; } }
      else if (ev.raw && typeof ev.raw === 'object') raw = ev.raw;
      const type = raw && raw.type ? String(raw.type) : null;
      const op = raw && raw.op ? raw.op : 'added';
      const known = type && /^(like|heart|laugh|surprised|sad|angry)$/.test(type);
      const target = ev.replyToEventId || ev.reply_to_event_id || null;
      content = [
        h('span', { class: 'meta-icon' }, known ? reactionEmoji(type) : '☺'),
        h('span', {}, op === 'removed' ? 'reaction removed' : (known ? `reacted ${type}` : 'reacted')),
        target ? h('a', { href: '#', onclick: (e) => { e.preventDefault(); jumpToEvent(target); } }, '↰ to message') : null,
        h('span', { class: 'when muted', title: fmtTs(ev.ts) }, formatRelative(ev.ts)),
      ].filter(Boolean);
    } else {
      content = [h('span', { class: 'meta-icon' }, km.icon), h('span', {}, ev.text || km.label),
        h('span', { class: 'when muted', title: fmtTs(ev.ts) }, formatRelative(ev.ts))];
    }
    return h('div', { class: 'meta-pill', 'data-anchor-id': ev.id, 'data-event-id': ev.id, 'data-ts': String(ev.ts) }, ...content);
  }

  function renderSessionBoundary(ev) {
    return h('div', {
      class: 'session-boundary',
      'data-anchor-id': ev.id,
      'data-event-id': ev.id,
      'data-ts': String(ev.ts),
    },
      h('span', { class: 'session-boundary-line' }),
      h('span', { class: 'session-boundary-label' }, ev.text || ''),
      h('span', { class: 'when muted', title: fmtTs(ev.ts) }, formatRelative(ev.ts)),
      h('span', { class: 'session-boundary-line' }),
    );
  }

  function renderActivityStrip(call) {
    return h('div', {
      class: 'activity-strip',
      tabindex: '-1',
      'data-anchor-id': call.id,
      'data-subcall-id': call.id,
      'aria-label': call.sessionId ? `Sub-agent session ${call.sessionId}` : `Sub-agent call ${call.id}`,
    },
      h('span', { class: 'rail-dot subagent', title: call.subAgentId || 'sub-agent' }),
      renderSubCall(call));
  }

  // Flatten events + sub-calls into one chronologically sorted unit list, with a
  // deterministic tie-break so equal-ms items never reorder across re-renders.
  // Every event (silents included) is shown in the position it was received —
  // no filtering, no merging.
  function buildOrderedUnits() {
    const units = [];
    for (const e of (events || [])) {
      if (isRaiAuxiliaryEvent(e)) continue;
      const tier = eventTier(e);
      units.push({ utype: tier, ts: e.ts, ev: e, id: e.id, rank: tier === 'meta' ? 1 : 0 });
    }
    for (const c of (subagentCalls || [])) units.push({ utype: 'subcall', ts: c.startedAt, call: c, id: c.id, rank: 2 });
    for (const t of (trackerCardsUi || [])) units.push({ utype: 'trackercard', ts: t.updatedAt || t.createdAt || 0, card: t, id: `tc-${t.sessionId}`, rank: 3 });
    for (const command of commandRecords.values()) units.push({
      utype: 'command', ts: command.createdAt, command, id: `command-${command.id}`, rank: 4,
    });
    units.sort((a, b) => (a.ts - b.ts) || (a.rank - b.rank) || String(a.id || '').localeCompare(String(b.id || '')));
    return units;
  }

  // Find the first child currently in view + its top, so we can keep the user's
  // reading position stable across a full re-render (height above can change as
  // footers/collapses settle). Only used when NOT pinned to the bottom.
  function captureAnchor() {
    if (stickyToBottom) return null;
    const ref = eventsLog.getBoundingClientRect().top;
    for (const el of eventsLog.children) {
      const r = el.getBoundingClientRect();
      if (r.bottom > ref + 4 && el.dataset && el.dataset.anchorId) return { id: el.dataset.anchorId, top: r.top };
    }
    return null;
  }
  function restoreAnchor(anchor) {
    if (!anchor) return;
    const el = eventsLog.querySelector(`[data-anchor-id="${anchor.id}"]`);
    if (!el) return;
    eventsLog.scrollTop += el.getBoundingClientRect().top - anchor.top;
  }
  function scrollToBottom() {
    eventsLog.scrollTop = eventsLog.scrollHeight;
    requestAnimationFrame(() => { eventsLog.scrollTop = eventsLog.scrollHeight; });
  }

  // A sub-agent tracker card, surfaced inline in the transcript. Same code-driven
  // Adaptive Card the tracker posts to Teams — rendered here for the owner with a
  // clear "not visible to the agent" hint. It never enters the agent's context.
  function renderTrackerCardUnit(t) {
    const card = t && t.card ? renderAdaptiveCard(t.card) : null;
    const hint = h('div', { class: 'tracker-card-hint', title: 'Code-driven card that tracks a sub-agent session. Mirrors the card posted to Teams. The agent never sees it — it is not part of the model context.' },
      '🔒 sub-agent tracker · mirrors Teams · not visible to the agent');
    return h('div', { class: 'tracker-card-unit', 'data-anchor-id': `tc-${t.sessionId}` },
      hint,
      card || h('div', { class: 'small muted' }, '(tracker card unavailable)'));
  }

  function renderTimeline(reason) {
    const anchor = captureAnchor();
    const units = buildOrderedUnits();
    eventsLog.innerHTML = '';
    eventsLog.classList.remove('empty');
    if (commandsAvailable && (commandHistoryError || commandBefore)) {
      eventsLog.appendChild(h('div', { class: 'command-history-controls' },
        commandHistoryError ? h('span', { class: 'small fail', role: 'status' }, commandHistoryError) : null,
        h('button', { type: 'button', class: 'ghost small', disabled: commandHistoryLoading,
          onclick: () => void refreshCommands(!commandHistoryError) },
        commandHistoryError ? 'Retry command history' : 'Older commands'),
      ));
    }
    if (units.length === 0) {
      if (commandHistoryError) return;
      setEmptyState(eventsLog, isChannelSettings
        ? 'Channel-settings page — config here applies to every thread. Use “Publish new post” below to start a thread, or open an existing one.'
        : 'No messages yet. Send one below — it will appear here and in Teams.');
      return;
    }
    clearEmptyState(eventsLog);
    let curBody = null, curKey = null, curLastTs = 0, curDay = null;
    for (const u of units) {
      const day = localDayKey(u.ts);
      if (day !== curDay) {
        eventsLog.appendChild(h('div', { class: 'day-divider', 'data-anchor-id': `day-${day}` }, h('span', {}, dayLabel(u.ts))));
        curDay = day; curBody = null;
      }
      if (u.utype === 'message') {
        const key = senderKeyOf(u.ev);
        const continues = curBody && key === curKey && (u.ts - curLastTs) <= GROUP_WINDOW_MS;
        if (!continues) {
          const cls = roleClsOf(u.ev);
          const group = h('div', { class: `msg-group role-${cls}`, 'data-anchor-id': u.ev.id },
            h('span', { class: `rail-dot ${cls}`, title: senderLabelOf(u.ev) }),
            h('div', { class: 'msg-group-head' },
              h('span', { class: `sender ${cls}` }, senderLabelOf(u.ev)),
              h('span', { class: 'when', title: fmtTs(u.ts) }, formatRelative(u.ts))));
          eventsLog.appendChild(group);
          curBody = group; curKey = key;
        }
        curBody.appendChild(renderMessageRow(u.ev));
        curLastTs = u.ts;
      } else if (u.utype === 'meta') {
        eventsLog.appendChild(renderMetaPill(u.ev));
        curBody = null; // keep DOM order correct — a later same-sender msg starts a fresh group
      } else if (u.utype === 'boundary') {
        eventsLog.appendChild(renderSessionBoundary(u.ev));
        curBody = null;
      } else if (u.utype === 'trackercard') {
        eventsLog.appendChild(renderTrackerCardUnit(u.card));
        curBody = null;
      } else if (u.utype === 'command') {
        eventsLog.appendChild(renderCommandRecord(u.command, copyToClipboard, {
          expanded: commandExpanded.get(u.command.id),
          onExpanded: open => commandExpanded.set(u.command.id, open),
        }));
        curBody = null;
      } else {
        eventsLog.appendChild(renderActivityStrip(u.call));
        curBody = null;
      }
    }
    if (reason === 'initial' || stickyToBottom) scrollToBottom();
    else restoreAnchor(anchor);
  }

  // SDK panel — see the section below for setup. Keep these defs out here so
  // upstream listeners (SSE handler) and downstream renderers reference them.
  const sdkLog = h('div', { class: 'sdk-events' });
  // Filters now operate on the SDK event TYPE prefix ("session", "assistant",
  // "tool", "user", "model"). "deltas" toggles the high-volume *_delta events.
  // Persisted in localStorage so the user's last toggle survives navigation.
  const SDK_FILTER_KEY = 'twin.sdk.filters';
  const SDK_DEFAULT_FILTERS = {
    session: true,    // session.start/idle/title_changed/usage_info/skills_loaded/mcp/...
    assistant: true,  // assistant.turn_start/intent/message/usage/...
    tool: true,       // tool.execution_start/_progress/_complete
    user: false,      // user.message echoes
    model: true,      // model.call_failure
    deltas: false,    // assistant.message_delta + streaming_delta + reasoning_delta
    other: true,
  };
  const sdkFilters = (() => {
    try { return { ...SDK_DEFAULT_FILTERS, ...(JSON.parse(localStorage.getItem(SDK_FILTER_KEY) || '{}')) }; }
    catch { return { ...SDK_DEFAULT_FILTERS }; }
  })();
  function saveSdkFilters() { localStorage.setItem(SDK_FILTER_KEY, JSON.stringify(sdkFilters)); }

  function setEmptyState(node, message) {
    node.classList.add('empty');
    node.innerHTML = '';
    node.appendChild(h('div', {}, message));
  }
  function clearEmptyState(node) {
    if (node.classList.contains('empty')) {
      node.classList.remove('empty');
      node.innerHTML = '';
    }
  }

  // Visual identity per event kind: { label, icon, cls }. Falls back to the
  // source when a kind isn't special-cased. Keeps the transcript scannable —
  // edits, sub-agent posts, schedules and failures each read differently
  // instead of all looking like a generic "bot" line.
  function eventKindMeta(ev) {
    const src = ev.source ?? '';
    switch (ev.kind) {
      case 'botPostFailed': return { label: 'send failed', icon: '⚠', cls: 'fail' };
      case 'turnInterrupted': return { label: 'interrupted', icon: '⛔', cls: 'fail' };
      case 'subagentFailed': return { label: 'sub-agent failed', icon: '⚠', cls: 'fail' };
      case 'edit': return { label: 'edit', icon: '✎', cls: 'edit' };
      case 'subagentDispatched': return { label: 'dispatched', icon: '⇢', cls: 'subagent' };
      case 'subagentReplied': return { label: 'sub-agent', icon: '⇠', cls: 'subagent' };
      case 'scheduled': return { label: 'scheduled', icon: '⏰', cls: 'schedule' };
      case 'reaction': return { label: 'reaction', icon: '☺', cls: 'reaction' };
      case 'delete': return { label: 'deleted', icon: '🗑', cls: 'schedule' };
      case 'newSession': return { label: 'new session', icon: '↻', cls: 'system' };
      case 'botPosted': return { label: 'Twin', icon: '🤖', cls: 'bot' };
      case 'botFiltered': return { label: 'Twin', icon: '🚫', cls: 'filtered' };
      default:
        if (src === 'bot') return { label: 'Twin', icon: '🤖', cls: 'bot' };
        if (isTwinSubAgentSource(src)) return { label: 'sub-agent', icon: '⇠', cls: 'subagent' };
        if (src === 'schedule' || src === 'system') return { label: src, icon: '•', cls: 'schedule' };
        return { label: 'user', icon: '🧑', cls: 'user' };
    }
  }

  // Pull the semantic ref + op the agent stamped on the event's raw payload.
  function eventRawInfo(ev) {
    let raw = ev.raw;
    if (!raw && typeof ev.rawJson === 'string') { try { raw = JSON.parse(ev.rawJson); } catch { raw = null; } }
    if (raw && typeof raw === 'object') return { ref: raw.ref ?? null, op: raw.op ?? null };
    return { ref: null, op: null };
  }

  function shortId(id) {
    if (!id || id.length <= 16) return id || '';
    return `${id.slice(0, 8)}…${id.slice(-4)}`;
  }

  // Build the muted technical footer under a message: semantic ref chip,
  // Teams deep-link icon (or messageId click-to-copy fallback), edit
  // indicator, reactions, and the delete-from-Teams action. Returns null
  // when there's nothing to show.
  function buildBotFooter(ev, km) {
    const info = eventRawInfo(ev);
    const botMsg = ev.source === 'bot' ? botMsgByEventId.get(ev.id) : undefined;
    const ref = (botMsg && botMsg.ref) || info.ref || null;
    const rai = raiMetadata(ev);
    const raw = rawEvent(ev);
    const botMessageId = botMsg && (!rai || (rai.state === 'pass' && raw.delivery?.state === 'sent')) ? botMsg.messageId : null;
    const actorKind = ev.actorKind || ev.actor_kind;
    const userTeamsMessageId = !botMessageId
      && ev.source === 'user'
      && actorKind === 'user'
      && ev.kind === 'message'
      && raw?.provenance?.source !== 'web-ui'
      && typeof ev.id === 'string'
      && NUMERIC_TEAMS_MESSAGE_ID_RE.test(ev.id)
      ? ev.id
      : null;
    const teamsLinkMessageId = botMessageId || userTeamsMessageId;
    const teamsUrl = teamsLinkMessageId ? buildTeamsMessageUrl(conv, teamsLinkMessageId, { isTest }) : null;
    const editCount = botMsg ? (botMsg.editCount || 0) : 0;
    const reactions = (botMsg && Array.isArray(botMsg.reactions)) ? botMsg.reactions.filter(r => !r.removedAt) : [];
    const chips = [];
    const raiChip = raiFooterChip(ev, () => {
      raiModal?.close();
      raiModal = openRaiAudit(ev, checkId => get(
        `/api/twin/conversations/${encodeURIComponent(ev.conversationId)}/message-checks/${encodeURIComponent(checkId)}`,
      ));
    });
    const deliveryChip = deliveryFooterChip(ev);
    if (raiChip) chips.push(raiChip);
    if (deliveryChip) chips.push(deliveryChip);

    if (ref) {
      chips.push(h('span', { class: 'chip chip-ref', title: 'Semantic ref the agent uses to address this message on later edits' },
        h('span', { class: 'chip-k' }, 'ref'), ref));
    }
    if (teamsUrl && teamsLinkMessageId) {
      chips.push(buildTeamsMessageLink(teamsUrl, teamsLinkMessageId));
    } else if (botMessageId) {
      chips.push(h('span', {
        class: 'chip chip-id', title: `Teams messageId — click to copy\n${botMessageId}`,
        onclick: (e) => { e.stopPropagation(); copyToClipboard(botMessageId); },
      }, h('span', { class: 'chip-k' }, 'id'), shortId(botMessageId)));
    }
    if (km.cls === 'edit') {
      const origId = ev.replyToEventId || ev.reply_to_event_id || null;
      chips.push(origId
        ? h('a', {
            class: 'chip chip-edit chip-link', href: '#',
            title: raw.proposed ? 'Jump to the previous confirmed message' : 'Jump to the message this edited',
            onclick: (e) => { e.preventDefault(); e.stopPropagation(); jumpToEvent(origId); },
          }, raw.proposed ? '✎ proposed edit ↰' : '✎ edited an earlier message ↰')
        : h('span', { class: 'chip chip-edit', title: 'This entry edited an earlier message' },
            '✎ edit of an earlier message'));
    } else if (editCount > 0) {
      const when = botMsg && botMsg.editedAt ? fmtTs(botMsg.editedAt) : '';
      chips.push(h('span', { class: 'chip chip-edit', title: when ? `last edited ${when}` : 'edited' },
        `✎ edited ×${editCount}`));
    }
    for (const r of reactions) {
      chips.push(h('span', { class: 'chip chip-reaction', title: r.userName || r.userId || 'reaction' }, reactionEmoji(r.type)));
    }
    // Delete-from-Teams: only on the bot's own posted messages we have a
    // messageId for. Teams-only — local DB row + LLM memory are kept.
    if (botMessageId && km.cls !== 'edit') {
      const deleted = teamsDeletedEventIds.has(ev.id);
      const deleting = deletingTeamsEventIds.has(ev.id);
      const delBtn = h('button', {
        class: 'event-del-teams',
        title: 'Delete this message from Teams only. Twin keeps it in the local DB and the agent still remembers it.',
        onclick: (e) => onDeleteFromTeams(e, ev.id, botMessageId),
      }, deleted ? '🗑 deleted from Teams' : deleting ? '🗑 deleting…' : '🗑 delete from Teams');
      if (deleted || deleting) delBtn.disabled = true;
      chips.push(delBtn);
    }
    if (chips.length === 0) return null;
    return h('div', { class: 'event-footer' }, ...chips);
  }

  function reactionEmoji(type) {
    const map = { like: '👍', heart: '❤️', laugh: '😄', surprised: '😮', sad: '😢', angry: '😠' };
    return map[type] || `:${type}:`;
  }

  // Kinds whose badge adds information beyond the role icon/colour. Plain
  // 'message'/'reaction'/'botPosted' read fine from the role alone, so their
  // badge is just noise and is suppressed.
  const INFORMATIVE_BADGE_KINDS = new Set([
    'subagentDispatched', 'subagentReplied', 'subagentFailed',
    'botPostFailed', 'turnInterrupted', 'scheduled', 'delete',
  ]);
  // Sub-agent results can be huge (multi-KB dumps). Collapse anything longer so
  // a single reply doesn't bury the surrounding human conversation.
  const SUBAGENT_COLLAPSE_CHARS = 600;

  // Scroll a referenced event into view and flash it (used by reaction and edit
  // back-links).
  function jumpToEvent(eventId) {
    if (!eventId) return;
    const row = eventsLog.querySelector(`[data-event-id="${eventId}"]`);
    if (!row) { showToast('original message is not loaded in this view'); return; }
    row.scrollIntoView({ block: 'center', behavior: 'smooth' });
    row.classList.remove('event-flash');
    void row.offsetWidth; // restart the animation if re-triggered
    row.classList.add('event-flash');
    setTimeout(() => row.classList.remove('event-flash'), 1300);
  }

  function jumpToSubAgentSession(sessionId) {
    const call = subagentCalls.find((candidate) => candidate.sessionId === sessionId);
    if (!call) { showToast('sub-agent session is not loaded in this view'); return; }
    const row = [...eventsLog.querySelectorAll('[data-subcall-id]')]
      .find((candidate) => candidate.dataset.subcallId === call.id);
    if (!row) { showToast('sub-agent session card is not loaded in this view'); return; }
    row.scrollIntoView({ block: 'center', behavior: 'smooth' });
    row.focus({ preventScroll: true });
    row.classList.remove('event-flash');
    void row.offsetWidth;
    row.classList.add('event-flash');
    setTimeout(() => row.classList.remove('event-flash'), 1300);
  }

  // Reactions are metadata about another message, not messages themselves. Render
  // a slim one-line note (emoji + add/remove + jump link) instead of a full card —
  // the reaction also shows as a chip on the target bot message's footer.
  function renderReactionEvent(ev) {
    let raw = null;
    if (typeof ev.rawJson === 'string') { try { raw = JSON.parse(ev.rawJson); } catch { raw = null; } }
    else if (ev.raw && typeof ev.raw === 'object') raw = ev.raw;
    const type = raw && raw.type ? String(raw.type) : null;
    const op = raw && raw.op ? raw.op : 'added';
    // Custom Teams emoji come through as opaque tokens (e.g. "nice2;0-wus-…") —
    // fall back to a generic glyph rather than printing the token.
    const known = type && /^(like|heart|laugh|surprised|sad|angry)$/.test(type);
    const emoji = known ? reactionEmoji(type) : '☺';
    const target = ev.replyToEventId || ev.reply_to_event_id || null;
    const parts = [
      h('span', { class: 'role-icon' }, emoji),
      h('span', {}, op === 'removed' ? 'reaction removed' : (known ? `reacted ${type}` : 'reacted')),
      target ? h('a', {
        class: 'reaction-jump', href: '#',
        onclick: (e) => { e.preventDefault(); jumpToEvent(target); },
      }, '↰ to message') : null,
      h('span', { class: 'when muted', title: fmtTs(ev.ts) }, formatRelative(ev.ts)),
    ].filter(Boolean);
    return h('div', { class: 'event reaction-mini', 'data-event-id': ev.id, 'data-ts': String(ev.ts) }, ...parts);
  }

  // Render the message body, collapsing oversized sub-agent dumps behind a
  // <details> with a first-line preview + char count.
  function renderEventText(ev, cls) {
    if (!ev.text) return h('div', { class: 'text muted' }, '(no text)');
    if (cls === 'subagent' && ev.text.length > SUBAGENT_COLLAPSE_CHARS) {
      const firstLine = (ev.text.split('\n').find((l) => l.trim()) || ev.text).slice(0, 140);
      return keyedDetails(`collapse:${ev.id}`, { class: 'event-collapse' },
        h('summary', {},
          h('span', { class: 'collapse-preview' }, firstLine),
          h('span', { class: 'collapse-meta muted' }, ` · ${ev.text.length.toLocaleString()} chars`)),
        h('div', { class: 'text' }, renderMarkdownNodes(ev.text)));
    }
    return h('div', { class: 'text' }, renderMarkdownNodes(ev.text));
  }

  // A botPosted event delivered by the per-chat Guild webhook carries
  // raw.postedFrom === 'guildWebhook'. These cards are shown in the chat page
  // for the owner but are NEVER added to the agent/Copilot context. Returns the
  // adaptive card object (or null for a text-only delivery) when this event came
  // from Guild, or null when it's a normal event.
  function guildCardFromEvent(ev) {
    let raw = ev.raw;
    if (!raw && typeof ev.rawJson === 'string') { try { raw = JSON.parse(ev.rawJson); } catch { raw = null; } }
    if (!raw || typeof raw !== 'object' || raw.postedFrom !== 'guildWebhook') return null;
    const att = raw.activity && Array.isArray(raw.activity.attachments) ? raw.activity.attachments[0] : null;
    const card = att && /adaptive/i.test(att.contentType || '') ? att.content : null;
    return { card };
  }

  // Plain image attachments (contentType image/*) on a botPosted activity —
  // the outbound "image is its own message" path. Returns [] for text/card
  // events so they render normally.
  function imageAttachmentsFromEvent(ev) {
    let raw = ev.raw;
    if (!raw && typeof ev.rawJson === 'string') { try { raw = JSON.parse(ev.rawJson); } catch { raw = null; } }
    const atts = raw && raw.activity && Array.isArray(raw.activity.attachments) ? raw.activity.attachments : [];
    return atts
      .filter((a) => a && typeof a.contentType === 'string' && a.contentType.toLowerCase().startsWith('image/') && a.contentUrl)
      .map((a) => ({ url: a.contentUrl, alt: (a.name || '').toString() }));
  }

  function renderImageBody(images) {
    // ImageAttachment (React) — real containment (min-width:0, capped
    // block size, object-fit: contain) + click-to-view lightbox. See
    // frontend/src/components/ImageAttachment.tsx.
    return convIsland.createImageAttachmentElement(images);
  }

  // Minimal Adaptive Card renderer — enough for the elements Guild emits
  // (TextBlock, FactSet, Container, ColumnSet, Image) plus Action.OpenUrl. Not a
  // full AdaptiveCards implementation; unknown elements degrade to their text.
  function renderAdaptiveCard(card) {
    if (!card || !Array.isArray(card.body)) return null;
    const els = card.body.map(renderAcElement).filter(Boolean);
    const actions = Array.isArray(card.actions) ? card.actions.map(renderAcAction).filter(Boolean) : [];
    return h('div', { class: 'ac-card' },
      ...els,
      actions.length ? h('div', { class: 'ac-actions' }, ...actions) : null);
  }

  function renderAcElement(el) {
    if (!el || typeof el !== 'object') return null;
    let node;
    switch (el.type) {
      case 'TextBlock': {
        const cls = ['ac-text'];
        if (el.size) cls.push(`ac-size-${String(el.size).toLowerCase()}`);
        if (el.weight) cls.push(`ac-weight-${String(el.weight).toLowerCase()}`);
        if (el.isSubtle) cls.push('ac-subtle');
        if (el.separator) cls.push('ac-sep');
        node = h('div', { class: cls.join(' ') }, renderMarkdownNodes(String(el.text ?? '')));
        break;
      }
      case 'FactSet':
        node = h('div', { class: 'ac-facts' },
          ...(el.facts || []).map((f) => h('div', { class: 'ac-fact' },
            h('span', { class: 'ac-fact-t' }, String(f.title ?? '')),
            h('span', { class: 'ac-fact-v' }, String(f.value ?? '')))));
        break;
      case 'Container':
        node = h('div', { class: 'ac-container' }, ...(el.items || []).map(renderAcElement).filter(Boolean));
        break;
      case 'ColumnSet':
        node = h('div', { class: 'ac-columns' }, ...(el.columns || []).map((col) =>
          h('div', { class: 'ac-col' }, ...((col.items) || []).map(renderAcElement).filter(Boolean))));
        break;
      case 'ActionSet':
        node = h('div', { class: 'ac-actions' }, ...(el.actions || []).map((a) => renderAcAction(a, el.id)).filter(Boolean));
        break;
      case 'Image':
        node = el.url ? h('img', { class: 'ac-image', src: el.url, alt: el.altText || '' }) : null;
        break;
      default:
        node = el.text ? h('div', { class: 'ac-text' }, renderMarkdownNodes(String(el.text))) : null;
    }
    if (node && typeof node === 'object') {
      if (el.id) node.setAttribute('data-ac-id', String(el.id));
      if (el.isVisible === false) node.classList.add('ac-hidden');
    }
    return node;
  }

  function renderAcAction(a, setId) {
    if (!a) return null;
    if (a.type === 'Action.OpenUrl' && a.url) {
      return h('a', { class: 'ac-action', href: a.url, target: '_blank', rel: 'noopener noreferrer' }, a.title || 'Open');
    }
    // ToggleVisibility — flip the `ac-hidden` class on each target id within THIS
    // card (mirrors Teams' Action.ToggleVisibility, string targets = flip).
    if (a.type === 'Action.ToggleVisibility' && Array.isArray(a.targetElements)) {
      // The ⓘ about toggle renders as a small, subtle link-button (its own line);
      // other toggles keep the normal button chrome.
      const cls = 'ac-action ac-toggle' + (setId === 'agentInfoShow' ? ' ac-toggle-sm' : '');
      const btn = h('button', { class: cls, type: 'button' }, a.title || 'Toggle');
      btn.addEventListener('click', (e) => {
        e.preventDefault();
        const root = btn.closest('.ac-card');
        if (!root) return;
        for (const t of a.targetElements) {
          const id = typeof t === 'string' ? t : (t && t.elementId);
          if (!id) continue;
          const target = root.querySelector(`[data-ac-id="${id}"]`);
          if (target) target.classList.toggle('ac-hidden');
        }
      });
      return btn;
    }
    return a.title ? h('span', { class: 'ac-action ac-action-disabled' }, a.title) : null;
  }

  function renderEvent(ev) {
    const km = eventKindMeta(ev);
    const cls = km.cls;
    if (cls === 'reaction') return renderReactionEvent(ev);
    const guild = guildCardFromEvent(ev);
    // Only show a kind badge when it adds information (edits, dispatches,
    // failures, schedules) — plain user/bot/sub-agent messages are obvious from
    // the role colour and icon.
    const showKindBadge = INFORMATIVE_BADGE_KINDS.has(ev.kind);
    const meta = h('div', { class: 'meta' },
      h('span', { class: `role ${cls}`, title: `source=${ev.source ?? '?'} kind=${ev.kind ?? '?'}` },
        h('span', { class: 'role-icon' }, km.icon), km.label),
      showKindBadge ? h('span', { class: `kind-badge kind-${cls}` }, ev.kind) : null,
      h('span', { class: 'actor' }, ev.actor_name || ev.actorName || '—'),
      h('span', { class: 'when muted', title: fmtTs(ev.ts) }, formatRelative(ev.ts)),
    );
    const footer = (cls === 'bot' || cls === 'edit' || cls === 'user') ? buildBotFooter(ev, km) : null;
    const body = guild
      ? h('div', { class: 'guild-event-body' },
          h('div', {
            class: 'guild-banner',
            title: 'Delivered by the Guild webhook for this chat. Shown here for you, but NOT added to the agent/Copilot context — the model never sees these cards.',
          }, '📋 From Guild · Copilot can’t see this message'),
          guild.card ? renderAdaptiveCard(guild.card) : renderEventText(ev, cls))
      : renderEventText(ev, cls);
    return h('div', { class: `event ${cls}${guild ? ' guild-event' : ''}`, 'data-event-id': ev.id, 'data-ts': String(ev.ts) },
      meta,
      body,
      footer,
    );
  }

  // A delayed bot-messages refresh just landed (late Teams messageId / new
  // reactions). Re-render the whole timeline so footers pick up the fresh map.
  function redecorateBotFooters() {
    renderTimeline('footer-refresh');
  }

  // Delete a bot message from Teams (Teams-only). Confirms with a clear
  // reminder that local DB + LLM memory are unaffected, then calls the
  // delete endpoint and flips the button to a disabled "deleted" state.
  async function onDeleteFromTeams(e, eventId, messageId) {
    e.preventDefault();
    e.stopPropagation();
    const ok = await confirmDialog(
      'Delete this message from Teams?\n\n' +
      'This removes ONLY the Teams-visible copy. Twin keeps the message in its ' +
      'local database and the agent still remembers it in this conversation.\n\n' +
      'This cannot be undone in Teams.'
    );
    if (!ok) return;
    deletingTeamsEventIds.add(eventId);
    renderTimeline('action');
    try {
      await post(`/api/twin/messages/${encodeURIComponent(messageId)}/delete`, {});
      teamsDeletedEventIds.add(eventId);
      showToast('deleted from Teams (kept locally)');
    } catch (err) {
      showToast(`delete failed: ${err.message}`, { error: true });
    } finally {
      deletingTeamsEventIds.delete(eventId);
      renderTimeline('action');
    }
  }

  // Machine indicator for a sub-agent. `local` (in-process on THIS host) gets an
  // accent-teal highlight; a remote terminus machine stays muted. Shared by the
  // transcript/right-panel call chips, the per-chat config allowlist, and the
  // Sub-agents history rows so `@ local` reads consistently everywhere a
  // sub-agent is listed. Returns null when the machine is unknown.
  function machineTag(machineId) {
    if (!machineId) return null;
    const isLocal = machineId === 'local';
    return h('span', {
      class: isLocal ? 'machine-tag machine-tag-local' : 'machine-tag',
      title: isLocal ? 'local — in-process on this host' : 'remote machine',
    }, isLocal ? '@ local' : `@ ${machineId}`);
  }

  function renderSubCall(call) {
    const status = call.status || 'running';
    const duration = call.finishedAt
      ? `${((call.finishedAt - call.startedAt) / 1000).toFixed(1)}s`
      : `${((Date.now() - call.startedAt) / 1000).toFixed(1)}s`;
    const icon = status === 'completed' ? '✓'
      : status === 'error' || status === 'timeout' ? '✗'
      : status === 'aborted' ? '⊘'
      : '⟳';
    const aborting = abortingSubcallIds.has(call.id);
    const abortBtn = status === 'running' && call.sessionId
      ? h('button', {
          class: 'subcall-abort',
          ...(aborting ? { disabled: '' } : {}),
          title: 'Send copilot:abort upstream. The remote SDK iterator drains and the main agent receives an aborted tool result.',
          onclick: async (e) => {
            e.preventDefault();
            e.stopPropagation();
            if (!await confirmDialog(`Abort sub-agent call to ${call.subAgentId}?\n\nThe main agent will receive an ABORTED tool result and decide how to react.`)) return;
            abortingSubcallIds.add(call.id);
            renderTimeline('action');
            try {
              await post(`/api/twin/subagent-calls/${encodeURIComponent(call.id)}/abort`, {});
              showToast('abort requested');
            } catch (err) {
              showToast(`abort failed: ${err.message}`, { error: true });
            } finally {
              abortingSubcallIds.delete(call.id);
              renderTimeline('action');
            }
          },
        }, aborting ? 'aborting…' : '× abort')
      : null;

    // Metadata chips (right-aligned in the head row) — duration first,
    // then session id (short), then machine. resumed is rare so we mark
    // it inline rather than reserving a chip slot for it.
    const chips = [
      h('span', { class: 'subcall-chip', title: 'wall-clock duration' }, status === 'running' ? `${duration} …` : duration),
      call.sessionId ? h('span', { class: 'subcall-chip', title: `sessionId ${call.sessionId}` }, `s ${call.sessionId.slice(0, 8)}`) : null,
      machineTag(call.machineId),
      call.resumeSessionId ? h('span', { class: 'subcall-chip', title: 'resumed from prior session' }, 'resumed') : null,
    ].filter(Boolean);

    // Single consolidated content block — prompt + result + error stack.
    // Disclosure state is keyed so a full re-render (frequent for a running
    // call) doesn't snap an open drawer shut while the user is reading it.
    const body = h('div', { class: 'subcall-body' },
      keyedDetails(`subcall:${call.id}:prompt`, {},
        h('summary', {}, `▸ prompt (${call.prompt.length} chars)`),
        h('div', { class: 'body' }, call.prompt),
      ),
      call.result
        ? keyedDetails(`subcall:${call.id}:result`, {},
            h('summary', {}, `▸ result (${call.result.length} chars)`),
            h('div', { class: 'body' }, call.result),
          )
        : null,
      call.error
        ? h('details', { open: '' },
            h('summary', {}, '▸ error'),
            h('div', { class: 'body' }, call.error),
          )
        : null,
    );

    // Inspect drawer — opens the per-frame timeline. Same renderer is
    // reused by the Sub-agents right-panel tab so the user sees one
    // consistent inspection UI regardless of entry point.
    const inspectBody = h('div', { class: 'subcall-inspect' },
      h('div', { class: 'subcall-inspect-meta' }, 'opening…'),
    );
    const inspectKey = `subcall:${call.id}:inspect`;
    const inspectDetails = keyedDetails(inspectKey, { class: 'subcall-inspect-wrap' },
      h('summary', {}, '▸ inspect — dispatch / ack / progress / done timeline'),
      inspectBody,
    );
    let inspector = null;
    async function openInspector() {
      if (inspector) return;
      inspector = buildSubCallInspector(call, inspectBody);
      await inspector.loadInitial();
    }
    inspectDetails.addEventListener('toggle', () => {
      if (!inspectDetails.open) { inspector = null; return; }
      openInspector();
    });
    // Created already-open (state restored across a re-render): the toggle event
    // doesn't fire for the open attribute, so kick the load manually.
    if (openDetails.has(inspectKey)) setTimeout(openInspector, 0);

    return h('div', {
      class: `subcall status-${status}`,
      'data-subcall-id': call.id,
      'data-ts': String(call.startedAt),
    },
      h('div', { class: 'subcall-head' },
        h('span', { class: 'subcall-icon' }, icon),
        h('span', { class: 'subcall-id' }, call.subAgentId),
        h('span', { class: `subcall-status ${status}` }, status),
        h('span', { class: 'subcall-meta' }, ...chips),
        abortBtn,
      ),
      body,
      inspectDetails,
    );
  }

  // Build the inspect drawer for one sub-agent call. Renders the dispatch
  // metadata header + a timeline that shows ack/progress/done frames. Now
  // history-only — no live SSE append. Caller refreshes via the refresh
  // button or the panel-wide auto-refresh poll.
  function buildSubCallInspector(call, hostNode) {
    const metaLine = h('div', { class: 'subcall-inspect-meta' });
    const timeline = h('div', { class: 'subcall-timeline' });
    const downloadHref = withBase(`/api/twin/subagent-calls/${encodeURIComponent(call.id)}/events/download`);
    const refreshBtn = h('button', {
      class: 'small ghost',
      title: 'Re-fetch the timeline from disk',
      onclick: () => loadInitial(),
    }, '↻ refresh');
    const toolbar = h('div', { class: 'subcall-inspect-toolbar' },
      h('span', { style: 'flex:1' }, 'timeline · dispatch → ack → progress frames → done · history (per-call jsonl)'),
      refreshBtn,
      h('a', { class: 'ghost-link', href: downloadHref, title: 'Download raw per-call JSONL' }, '↓ jsonl'),
    );
    hostNode.innerHTML = '';
    hostNode.appendChild(metaLine);
    hostNode.appendChild(toolbar);
    hostNode.appendChild(timeline);

    function renderFrame(frame) {
      const k = frame.kind;
      const t = frame.wallTime ? new Date(frame.wallTime).toLocaleTimeString() : '';
      return h('div', { class: `subcall-frame frame-${k}` },
        h('span', { class: 'frame-kind' }, k),
        h('span', { class: 'frame-time' }, t),
        h('div', { class: 'frame-body' }, formatFrameBody(k, frame.data || {})),
      );
    }

    function formatFrameBody(kind, data) {
      if (kind === 'dispatch') {
        const lines = [
          `cwd: ${data.cwd ?? '?'}`,
          `model: ${data.model ?? '(default)'}  ·  agentMode: ${data.agentMode ?? 'autopilot'}`,
          `prompt: ${data.promptLen ?? 0} chars`,
          data.resumeSessionId ? `resume: ${data.resumeSessionId}` : null,
          data.allowedTools ? `allowedTools: ${JSON.stringify(data.allowedTools)}` : null,
          data.disallowedTools ? `excludedTools: ${JSON.stringify(data.disallowedTools)}` : null,
        ].filter(Boolean);
        return h('pre', { class: 'mono small' }, lines.join('\n'));
      }
      if (kind === 'ack') {
        return h('pre', { class: 'mono small' }, `sessionId: ${data.sessionId}\nmachineId: ${data.machineId}`);
      }
      if (kind === 'progress') {
        const text = String(data.lastMessage || '');
        return h('div', {},
          h('div', { class: 'mono small muted' }, `msg #${data.messagesCount ?? '?'}  ·  ${data.lastMessageLen ?? 0} chars`),
          text ? h('pre', { class: 'frame-msg mono' }, text) : null,
        );
      }
      if (kind === 'done') {
        const head = `status: ${data.status}  ·  resultLen: ${data.resultLen ?? 0}` + (data.error ? `  ·  error: ${data.error}` : '');
        return h('div', {},
          h('div', { class: 'mono small' }, head),
          data.resultText ? h('pre', { class: 'frame-msg mono' }, String(data.resultText)) : null,
        );
      }
      return h('pre', { class: 'mono small' }, JSON.stringify(data, null, 2));
    }

    function renderMeta(row) {
      metaLine.innerHTML = '';
      metaLine.appendChild(h('span', {},
        h('span', { class: 'mono' }, row.subAgentId),
        ' · machine ', h('span', { class: 'mono' }, row.machineId),
        row.sessionId ? h('span', {}, ' · session ', h('span', { class: 'mono', title: row.sessionId }, row.sessionId.slice(0, 12) + '…')) : null,
      ));
    }

    async function loadInitial() {
      try {
        const r = await get(`/api/twin/subagent-calls/${encodeURIComponent(call.id)}/events`);
        renderMeta(r.call);
        timeline.innerHTML = '';
        if (!r.frames.length) {
          timeline.appendChild(h('div', { class: 'small muted', style: `padding: var(--sp-2)` },
            'No frames yet. (The dispatch frame appears immediately after launch; ack follows when the remote accepts.)'));
        } else {
          for (const f of r.frames) timeline.appendChild(renderFrame(f));
          setTimeout(() => { timeline.scrollTop = timeline.scrollHeight; }, 20);
        }
      } catch (err) {
        timeline.innerHTML = '';
        timeline.appendChild(h('div', { class: 'small fail' }, `load failed: ${err.message}`));
      }
    }

    return { loadInitial, renderMeta };
  }

  // Initial paint from the in-memory arrays via the grouped renderer.
  renderTimeline('initial');

  // Insert / replace a sub-call card, then re-render. Dedup by id so an SSE
  // reconnect or a status update (running→completed) replaces in place.
  function upsertSubCall(call) {
    const idx = subagentCalls.findIndex((c) => c.id === call.id);
    if (idx >= 0) subagentCalls[idx] = call;
    else subagentCalls.push(call);
    const isNew = !seenSubcallIds.has(call.id);
    seenSubcallIds.add(call.id);
    renderTimeline('subcall-update');
    if (isNew && !stickyToBottom) {
      newSinceScroll++;
      jumpBtn.textContent = `↓ ${newSinceScroll} new`;
      jumpBtn.classList.remove('hidden');
    }
  }

  // Sticky-to-bottom scroll: if user scrolled up, stop auto-scrolling and show
  // a "↓ N new" pill that jumps them back when clicked. (stickyToBottom /
  // newSinceScroll are declared in the render-engine block above.)
  const jumpBtn = h('button', {
    class: 'jump-to-bottom primary hidden',
    onclick: () => {
      eventsLog.scrollTop = eventsLog.scrollHeight;
      newSinceScroll = 0;
      jumpBtn.textContent = '↓';
      jumpBtn.classList.add('hidden');
    },
  }, '↓');
  eventsLog.addEventListener('scroll', () => {
    const atBottom = eventsLog.scrollHeight - eventsLog.scrollTop - eventsLog.clientHeight < 24;
    stickyToBottom = atBottom;
    if (atBottom) {
      newSinceScroll = 0;
      jumpBtn.classList.add('hidden');
    } else if (!jumpBtn.classList.contains('hidden')) {
      // already showing — leave it
    }
  });

  function appendEvent(ev) {
    const idx = events.findIndex((e) => e.id === ev.id);
    const previous = idx >= 0 ? events[idx] : null;
    if (idx >= 0) events[idx] = ev;
    else events.push(ev);
    const isNew = !seenEventIds.has(ev.id);
    seenEventIds.add(ev.id);
    if (isRaiAuxiliaryEvent(ev)) return;
    if (raiMetadata(ev) && rawEvent(ev).delivery?.state === 'sent') scheduleBotMessagesRefresh();
    if (previous && raiMetadata(ev) && previous.text === ev.text && previous.kind === ev.kind) {
      const row = [...eventsLog.querySelectorAll('[data-event-id]')].find(row => row.dataset.eventId === ev.id);
      if (row?.classList.contains('msg-row')) {
        const raw = rawEvent(ev);
        const editTag = row.querySelector('.edit-tag');
        if (editTag) {
          editTag.textContent = raw.proposed ? '✎ proposed edit' : '✎ edited';
          editTag.title = raw.proposed ? 'Proposed text; the earlier confirmed message is unchanged.' : 'This replaced an earlier message';
        }
        if (raw.op !== 'auto-delete-interim' || raw.delivery?.state !== 'sent') row.querySelector('.swept-tag')?.remove();
        const footer = buildBotFooter(ev, eventKindMeta(ev));
        const old = row.querySelector('.event-footer');
        if (old) { if (footer) old.replaceWith(footer); else old.remove(); }
        else if (footer) row.append(footer);
        return;
      }
    }
    // A freshly-posted bot message gets its Teams messageId a beat later, and
    // reactions land on bot messages too; schedule a map refresh so footers
    // (id + delete button + reaction chips) fill in.
    if ((ev.source === 'bot') && (ev.kind === 'botPosted' || ev.kind === 'edit')) {
      scheduleBotMessagesRefresh();
    } else if (ev.kind === 'reaction') {
      scheduleBotMessagesRefresh();
    }
    if (isNew && ev.kind === 'turnInterrupted') {
      if (sdkSnapshot?.turn) sdkSnapshot.turn.inFlight = false;
      void refreshSessionState();
    } else if (isNew && ev.kind !== 'newSession') markSessionLifecycleActive();
    renderTimeline('new-event');
    if (isNew && !stickyToBottom) {
      newSinceScroll++;
      jumpBtn.textContent = `↓ ${newSinceScroll} new`;
      jumpBtn.classList.remove('hidden');
    }
  }

  function upsertCommand(record) {
    if (detailDisposed || record.conversationId !== conv.id) return;
    if (dayParam && new Date(record.createdAt).toISOString().slice(0, 10) !== dayParam) return;
    const isNew = !commandRecords.has(record.id);
    mergeCommandRecords(commandRecords, [record]);
    renderTimeline('command-update');
    if (isNew && !stickyToBottom) {
      newSinceScroll++;
      jumpBtn.textContent = `↓ ${newSinceScroll} new`;
      jumpBtn.classList.remove('hidden');
    }
  }

  async function refreshCommands(older = false) {
    if (!commandsAvailable || detailDisposed) return;
    if (commandHistoryLoading) {
      commandHistoryRefreshPending ||= !older;
      return;
    }
    commandHistoryLoading = true;
    const oldestLoaded = Math.min(...[...commandRecords.values()].map(record => record.sequence));
    let before = older ? commandBefore : null;
    try {
      do {
        const query = new URLSearchParams();
        if (dayParam) query.set('day', dayParam);
        if (before) query.set('before', String(before));
        const page = await get(`${sdkApiBase}/commands?${query}`);
        if (detailDisposed) return;
        mergeCommandRecords(commandRecords, page.items);
        before = page.nextBefore;
        // On reconnect, refresh all loaded pages, including records that finished while disconnected.
      } while (!older && before && before > oldestLoaded);
      commandBefore = before;
      commandHistoryError = '';
    } catch (error) {
      commandHistoryError = `Command history unavailable: ${error.message}`;
    } finally {
      commandHistoryLoading = false;
      if (!detailDisposed) renderTimeline('command-history');
      if (commandHistoryRefreshPending && !detailDisposed) {
        commandHistoryRefreshPending = false;
        await refreshCommands();
      }
    }
  }

  // ───── SDK debug panel ──────────────────────────────────────────────
  //
  // Layout (top to bottom):
  //   1. Summary header — session id, model, turn #, ctx usage bar
  //   2. Expandable sections — MCP servers, Skills, Custom agents, Tools
  //   3. Event stream — every SDK frame, untruncated, with click-to-expand
  //
  // The shared session snapshot refreshes independently of the debug panel.
  // Full SDK history is fetched only while its panel is selected.

  const sdkSummary = h('div', { class: 'sdk-summary' });
  const sdkSections = h('div', { class: 'sdk-sections' });
  // Persist each SDK section block's open/closed state by key so the periodic
  // re-render (renderSdkSections rebuilds from scratch on each refresh) does
  // NOT auto-collapse a block the user just expanded.
  const sdkBlockOpen = Object.create(null);
  function sdkBlock(key, ...children) {
    return h('details', {
      class: 'sdk-block',
      open: !!sdkBlockOpen[key],
      onToggle: (e) => { sdkBlockOpen[key] = e.target.open; },
    }, ...children);
  }
  const sdkCliCard = h('div', { class: 'sdk-cli' });
  let sdkCliStatus = null;
  let sdkAgentStatus = null;
  let sdkSnapshot = initialSdkSnapshot || {
    sessionId: undefined,
    model: undefined,
    copilotVersion: undefined,
    reasoningEffort: undefined,
    cwd: undefined,
    repository: undefined,
    branch: undefined,
    title: undefined,
    usage: undefined,
    skills: [],
    mcpServers: [],
    customAgents: [],
    turn: { turnCount: 0, inFlight: false },
    recentTools: [],
    cumulative: { inputTokens: 0, outputTokens: 0, cacheReadTokens: 0, cacheWriteTokens: 0, reasoningTokens: 0, costUsd: 0, apiCalls: 0 },
    lastError: undefined,
    lastCompaction: undefined,
    totalEvents: 0,
  };

  function pct(num, den) {
    if (!den || den <= 0) return 0;
    return Math.max(0, Math.min(100, Math.round((num / den) * 100)));
  }

  function fmtNum(n) {
    if (n === undefined || n === null) return '—';
    if (n < 1000) return String(n);
    if (n < 1_000_000) return (n / 1000).toFixed(n < 10_000 ? 1 : 0) + 'k';
    return (n / 1_000_000).toFixed(1) + 'M';
  }

  function fmtCost(usd) {
    if (!usd || usd <= 0) return '$0';
    if (usd < 0.01) return `$${usd.toFixed(4)}`;
    if (usd < 1) return `$${usd.toFixed(3)}`;
    return `$${usd.toFixed(2)}`;
  }

  function statusClass(status) {
    // Map MCP server statuses to a colour. See generated rpc.d.ts:
    // McpServerStatus = "connected" | "failed" | "needs-auth" | "pending" | "disabled" | "not_configured"
    if (status === 'connected') return 'ok';
    if (status === 'failed' || status === 'needs-auth') return 'fail';
    if (status === 'disabled' || status === 'not_configured') return 'muted';
    return 'pending';
  }

  // Persist each SDK event frame's open/closed state too. The event log is
  // rebuilt when history or filters change, which would otherwise collapse
  // any frame the user just expanded. Key by event content (no server-side id).
  const sdkEventOpen = Object.create(null);
  function sdkEventKey(msg) {
    const base = `${msg && msg.timestamp || ''}|${msg && msg.type || ''}`;
    let str;
    try { str = JSON.stringify(msg); } catch { str = base; }
    let hash = 0;
    for (let i = 0; i < str.length; i++) { hash = ((hash << 5) - hash + str.charCodeAt(i)) | 0; }
    return `${base}|${hash}`;
  }

  // Refs to the live-session action buttons that live in the message composer
  // (left of Send). Shared session refreshes sync their enabled/armed state.
  let stopTurnBtn = null;
  let compactBtnEl = null;
  let newSessionBtnEl = null;
  let sendBtnEl = null;
  let composeTextareaEl = null;
  let newSessionPending = false;
  let sendRequestPending = false;
  let compactPending = false;
  let commandInput = null;
  let sessionRefreshInFlight = false;
  const sessionStateError = h('div', { class: 'small fail', role: 'status' });
  function syncComposeActions() {
    const inflight = !!sdkSnapshot.turn.inFlight;
    const lifecycle = sdkSnapshot.sessionLifecycle;
    const hasSession = lifecycle ? lifecycle.hasSession : !!sdkSnapshot.sessionId;
    const workerIdle = lifecycle ? lifecycle.idle : !inflight;
    if (compactBtnEl) {
      compactBtnEl.disabled = !sdkSnapshot.sessionId
        || !workerIdle
        || inflight
        || newSessionPending
        || sendRequestPending
        || compactPending;
    }
    if (newSessionBtnEl) {
      const actionPending = inflight || newSessionPending || sendRequestPending || compactPending;
      newSessionBtnEl.disabled = actionPending || !hasSession || !workerIdle;
      newSessionBtnEl.classList.toggle('pending', newSessionPending);
      newSessionBtnEl.textContent = newSessionPending ? 'Starting…' : 'Reset Copilot context';
    }
    if (sendBtnEl) {
      sendBtnEl.disabled = commandInput?.active ? commandInput.pending
        : newSessionPending || sendRequestPending || compactPending;
    }
    if (composeTextareaEl) {
      composeTextareaEl.disabled = commandInput?.active ? false : newSessionPending;
    }
    if (stopTurnBtn) {
      stopTurnBtn.disabled = !inflight || newSessionPending;
      stopTurnBtn.classList.toggle('armed', inflight);
    }
  }
  function markSessionLifecycleActive() {
    if (!sdkSnapshot.sessionLifecycle) return;
    sdkSnapshot.sessionLifecycle = {
      ...sdkSnapshot.sessionLifecycle,
      idle: false,
    };
    syncComposeActions();
  }

  async function refreshSessionState() {
    if (isSettingsPage || detailDisposed || !isConsoleVisible() || sessionRefreshInFlight) return;
    sessionRefreshInFlight = true;
    try {
      const fresh = await get(`${sdkApiBase}/sdk-snapshot`);
      if (detailDisposed) return;
      sdkSnapshot = fresh;
      sessionStateError.textContent = '';
      syncComposeActions();
      if (activeTab === 'sdk') {
        renderSdkSummary();
        renderSdkSections();
      }
    } catch (err) {
      if (!detailDisposed) sessionStateError.textContent = `Session status refresh failed: ${err.message}`;
    } finally {
      sessionRefreshInFlight = false;
    }
  }

  function renderSdkSummary() {
    const s = sdkSnapshot;
    const usage = s.usage;
    const used = usage?.currentTokens ?? 0;
    const limit = usage?.tokenLimit ?? 0;
    const usagePct = pct(used, limit);
    const sysT = usage?.systemTokens ?? 0;
    const convT = usage?.conversationTokens ?? 0;
    const toolT = usage?.toolDefinitionsTokens ?? 0;

    const sessionPill = h('span', { class: 'sdk-pill mono', title: s.sessionId || 'no session id yet' },
      h('span', { class: 'sdk-pill-k' }, 'session'),
      h('span', { class: 'sdk-pill-v' }, s.sessionId ? s.sessionId.slice(0, 8) + '…' : '—'),
    );
    const modelPill = h('span', { class: 'sdk-pill', title: s.model || 'model not reported yet' },
      h('span', { class: 'sdk-pill-k' }, 'model'),
      h('span', { class: 'sdk-pill-v' }, s.model || '—'),
    );
    const routingPill = s.autoTier
      ? h('span', { class: 'sdk-pill', title: `SDK-reported routing preference: ${s.autoTier}; inspect raw events for per-turn execution or fallback` },
          h('span', { class: 'sdk-pill-k' }, 'routing'),
          h('span', { class: 'sdk-pill-v' }, s.autoTier === 'balance' ? 'Auto (balance)'
            : s.autoTier === 'hydrafusion' ? 'Fusion High' : s.autoTier),
        )
      : null;
    const agent = sdkAgentStatus?.activeAgent;
    const activeAgentLabel = sdkAgentStatus?.error ? 'error'
      : !sdkAgentStatus?.reported ? 'not reported'
        : agent?.displayName || agent?.name || 'Default';
    const agentPill = h('span', { class: 'sdk-pill', title: agent?.description || 'SDK-reported active agent for this conversation' },
      h('span', { class: 'sdk-pill-k' }, 'agent'),
      h('span', { class: 'sdk-pill-v' }, activeAgentLabel),
    );
    const agentLine = sdkAgentStatus ? h('div', { class: 'sdk-cwd small muted' },
      `configured: ${sdkAgentStatus.configuredAgent || 'Default'}`,
      sdkAgentStatus.error ? ` · status failed: ${sdkAgentStatus.error}` : null,
      sdkAgentStatus.reported && (agent?.name ?? null) !== (sdkAgentStatus.configuredAgent ?? null)
        ? ' · active agent differs from configured selection' : null,
      agent?.source ? ` · source: ${agent.source}` : null,
      agent?.model ? ` · profile model: ${agent.model}` : null,
      agent?.toolCount != null ? ` · tools: ${agent.toolCount}` : null,
      agent?.path ? h('span', { title: agent.path }, ` · ${agent.path}`) : null,
    ) : null;
    const versionPill = s.copilotVersion
      ? h('span', { class: 'sdk-pill', title: 'Copilot CLI version' },
          h('span', { class: 'sdk-pill-k' }, 'cli'),
          h('span', { class: 'sdk-pill-v' }, s.copilotVersion),
        )
      : null;
    const turnPill = h('span', { class: `sdk-pill turn ${s.turn.inFlight ? 'inflight' : ''}`, title: s.turn.currentTurnId ? `turnId=${s.turn.currentTurnId}` : 'turn counter' },
      h('span', { class: 'sdk-pill-k' }, 'turn'),
      h('span', { class: 'sdk-pill-v' }, `${s.turn.turnCount}${s.turn.inFlight ? ' ⏵' : ''}`),
    );
    const reasoningPill = s.reasoningEffort
      ? h('span', { class: 'sdk-pill', title: 'reasoning effort' },
          h('span', { class: 'sdk-pill-k' }, 'effort'),
          h('span', { class: 'sdk-pill-v' }, s.reasoningEffort),
        )
      : null;

    const cwdLine = s.cwd
      ? h('div', { class: 'sdk-cwd mono small muted', title: s.cwd },
          'cwd: ',
          s.cwd,
          s.branch ? h('span', { class: 'sdk-cwd-git' }, ` · ${s.repository || ''}@${s.branch}`) : null,
        )
      : null;

    const ctxBar = h('div', { class: 'sdk-ctx' },
      h('div', { class: 'sdk-ctx-head' },
        h('span', { class: 'sdk-ctx-label' }, 'context window'),
        h('span', { class: 'sdk-ctx-num mono' },
          `${fmtNum(used)} / ${fmtNum(limit)}`,
          h('span', { class: 'muted small' }, ` (${usagePct}%)`),
        ),
      ),
      h('div', { class: 'sdk-ctx-bar' },
        // Stacked segments: system → conversation → tools. Falls back to a
        // single bar if the breakdown isn't reported.
        (sysT + convT + toolT > 0)
          ? [
              h('div', { class: 'sdk-ctx-seg system', style: `width:${pct(sysT, limit)}%`, title: `system: ${fmtNum(sysT)}` }),
              h('div', { class: 'sdk-ctx-seg conv',   style: `width:${pct(convT, limit)}%`, title: `conversation: ${fmtNum(convT)}` }),
              h('div', { class: 'sdk-ctx-seg tools',  style: `width:${pct(toolT, limit)}%`, title: `tool defs: ${fmtNum(toolT)}` }),
            ]
          : h('div', { class: 'sdk-ctx-seg single', style: `width:${usagePct}%` }),
      ),
      usage
        ? h('div', { class: 'sdk-ctx-foot small muted' },
            h('span', {}, `msgs: ${usage.messagesLength}`),
            sysT ? h('span', {}, ` · sys: ${fmtNum(sysT)}` ) : null,
            convT ? h('span', {}, ` · conv: ${fmtNum(convT)}` ) : null,
            toolT ? h('span', {}, ` · tools: ${fmtNum(toolT)}` ) : null,
            usage.reportedAt ? h('span', {}, ` · reported ${formatRelative(usage.reportedAt)}`) : null,
          )
        : h('div', { class: 'sdk-ctx-foot small muted' },
            // `session.usage_info` is an ephemeral event — it's not in
            // `getMessages()` history, so a warm/resumed session won't
            // populate this until the next turn fires. The header line
            // below explains how the snapshot was loaded.
            'no context-window reading yet — fires on the next turn (ephemeral event, not in SDK history)',
          ),
    );

    const cumul = s.cumulative;
    const cumulLine = (cumul.apiCalls > 0)
      ? h('div', { class: 'sdk-cumul small muted' },
          h('span', {}, `${cumul.apiCalls} API call${cumul.apiCalls === 1 ? '' : 's'}`),
          h('span', {}, ` · in ${fmtNum(cumul.inputTokens)}`),
          h('span', {}, ` · out ${fmtNum(cumul.outputTokens)}`),
          cumul.cacheReadTokens ? h('span', {}, ` · cache-r ${fmtNum(cumul.cacheReadTokens)}`) : null,
          cumul.reasoningTokens ? h('span', {}, ` · think ${fmtNum(cumul.reasoningTokens)}`) : null,
          h('span', {}, ` · ${fmtCost(cumul.costUsd)}`),
        )
      : null;

    const errLine = s.lastError
      ? h('div', { class: 'sdk-err small', title: new Date(s.lastError.at).toLocaleString() },
          h('span', { class: 'sdk-err-kind' }, s.lastError.kind),
          s.lastError.statusCode ? h('span', {}, ` ${s.lastError.statusCode}`) : null,
          s.lastError.model ? h('span', { class: 'muted' }, ` · ${s.lastError.model}`) : null,
          h('div', { class: 'sdk-err-msg' }, truncate(s.lastError.message, 240)),
        )
      : null;

    const compactionLine = s.lastCompaction
      ? h('div', { class: 'sdk-compaction small muted' },
          `compaction: ${fmtNum(s.lastCompaction.tokensBefore)} → ${fmtNum(s.lastCompaction.tokensAfter)}`,
          s.lastCompaction.trigger ? h('span', {}, ` · ${s.lastCompaction.trigger}`) : null,
          s.lastCompaction.completedAt
            ? h('span', {}, ` (${formatRelative(s.lastCompaction.completedAt)})`)
            : h('span', {}, ' (in progress)'),
          s.lastCompaction.success === false
            ? h('span', { class: 'sdk-compaction-failed' },
                ` · failed${s.lastCompaction.error ? ': ' + truncate(s.lastCompaction.error, 160) : ''}`)
            : null,
        )
      : null;

    // Hydration provenance footer — answers "why is the context empty?".
    // Shows where the snapshot data came from + how many events we've
    // ever seen + whether the SDK backfilled anything.
    const hyd = s.hydration;
    const totalEvents = s.totalEvents || 0;
    const hydLine = h('div', { class: 'sdk-hyd small muted', title: 'how this snapshot was populated' },
      h('span', {}, `events: ${fmtNum(totalEvents)}`),
      hyd?.source
        ? h('span', {}, ` · source: `,
            h('span', { class: `sdk-hyd-src src-${hyd.source}` }, hyd.source),
          )
        : null,
      hyd?.replayedEvents
        ? h('span', {}, ` · replayed ${fmtNum(hyd.replayedEvents)} from jsonl`)
        : null,
      hyd?.backfilledFromSdk
        ? h('span', {}, ` · sdk backfill +${fmtNum(hyd.backfilledFromSdk)}`)
        : null,
      hyd?.lastPersistedAt
        ? h('span', {}, ` · persisted ${formatRelative(hyd.lastPersistedAt)}`)
        : null,
      s.lastEventAt
        ? h('span', {}, ` · last event ${formatRelative(s.lastEventAt)}`)
        : null,
    );

    sdkSummary.innerHTML = '';
    sdkSummary.append(
      ...[
        h('div', { class: 'sdk-pills' }, sessionPill, modelPill, routingPill, agentPill, versionPill, turnPill, reasoningPill),
        agentLine,
        cwdLine,
        ctxBar,
        cumulLine,
        errLine,
        compactionLine,
        hydLine,
      ].filter(Boolean),
    );
  }

  // Process-wide Copilot CLI status card. Fetched on page load + on the
  // panel's refresh button + via a low-rate poll (every 15s) so the user
  // can see when the CLI dies, when `gh auth login` takes effect, etc.
  function renderSdkCli() {
    const c = sdkCliStatus;
    sdkCliCard.innerHTML = '';
    if (!c) {
      sdkCliCard.append(h('div', { class: 'sdk-cli-row small muted' }, 'CLI status: loading…'));
      return;
    }
    const stateClass = c.state === 'connected' ? 'ok'
      : c.state === 'connecting' || c.state === 'unknown' ? 'pending'
      : c.state === 'error' || (c.state === 'disconnected' && c.everStarted) ? 'fail'
      : 'muted';
    const dot = h('span', { class: `sdk-dot ${stateClass}` });
    const stateLine = h('span', { class: 'sdk-cli-state' },
      h('span', { class: 'sdk-cli-label' }, 'copilot cli'),
      dot,
      h('span', { class: 'mono' }, c.state),
      c.cliVersion ? h('span', { class: 'sdk-pill small' },
        h('span', { class: 'sdk-pill-k' }, 'v'),
        h('span', { class: 'sdk-pill-v' }, c.cliVersion),
      ) : null,
      typeof c.protocolVersion === 'number' ? h('span', { class: 'sdk-pill small' },
        h('span', { class: 'sdk-pill-k' }, 'rpc'),
        h('span', { class: 'sdk-pill-v' }, String(c.protocolVersion)),
      ) : null,
      h('span', { class: 'sdk-pill small' },
        h('span', { class: 'sdk-pill-k' }, 'node'),
        h('span', { class: 'sdk-pill-v' }, c.nodeVersion),
      ),
      h('span', { class: 'sdk-pill small' },
        h('span', { class: 'sdk-pill-k' }, 'pid'),
        h('span', { class: 'sdk-pill-v' }, String(c.twinPid)),
      ),
    );

    const auth = c.auth;
    const authClass = auth?.isAuthenticated ? 'ok' : 'fail';
    const authLine = auth
      ? h('div', { class: 'sdk-cli-row small' },
          h('span', { class: `sdk-dot ${authClass}` }),
          h('span', { class: 'sdk-cli-label' }, 'auth'),
          h('span', { class: 'mono' }, auth.isAuthenticated ? (auth.login || '(no login)') : 'not authenticated'),
          auth.authType ? h('span', { class: 'muted' }, ` · ${auth.authType}`) : null,
          auth.host ? h('span', { class: 'muted' }, ` · ${auth.host}`) : null,
          auth.statusMessage ? h('span', { class: 'muted small' }, ` · ${auth.statusMessage}`) : null,
        )
      : c.authError
        ? h('div', { class: 'sdk-cli-row small', title: new Date(c.authError.at).toLocaleString() },
            h('span', { class: 'sdk-dot fail' }),
            h('span', { class: 'sdk-cli-label' }, 'auth'),
            h('span', { class: 'mono' }, 'probe failed'),
            h('span', { class: 'muted small' }, ` · ${truncate(c.authError.message, 200)}`),
          )
        : h('div', { class: 'sdk-cli-row small muted' },
            c.state === 'unknown'
              ? 'auth: unknown (status probe failed)'
              : c.everStarted
                ? 'auth: unavailable (CLI disconnected)'
                : 'auth: unknown (CLI not connected yet)',
          );

    const uptimeMin = Math.round((c.processUptimeMs || 0) / 60_000);
    const uptimeStr = uptimeMin < 1 ? '<1m'
      : uptimeMin < 60 ? `${uptimeMin}m`
      : uptimeMin < 60 * 24 ? `${(uptimeMin / 60).toFixed(1)}h`
      : `${(uptimeMin / 60 / 24).toFixed(1)}d`;
    const upLine = h('div', { class: 'sdk-cli-row small muted' },
      h('span', { class: 'sdk-cli-label' }, 'uptime'),
      h('span', {}, `twin-main ${uptimeStr}`),
      c.connectedAt
        ? h('span', {}, ` · cli connected ${formatRelative(c.connectedAt)}`)
        : c.everStarted
          ? h('span', {}, ' · cli previously connected, now disconnected')
          : h('span', {}, ' · cli never started in this process'),
    );

    const errKind = c.state === 'disconnected' && c.everStarted
      ? 'last disconnect'
      : c.state === 'unknown'
        ? 'last status error'
        : 'last start error';
    const transportSummary = c.transport
      ? [
          c.transport.kind,
          c.transport.exitCode != null ? `code=${c.transport.exitCode}` : null,
          c.transport.signal ? `signal=${c.transport.signal}` : null,
        ].filter(Boolean).join(' ')
      : null;
    const errLine = c.lastError
      ? h('div', { class: 'sdk-cli-row sdk-cli-err small', title: new Date(c.lastError.at).toLocaleString() },
          h('span', { class: 'sdk-err-kind' }, errKind),
          h('span', { class: 'muted' }, ` · ${formatRelative(c.lastError.at)}`),
          transportSummary ? h('span', { class: 'muted mono' }, ` · ${transportSummary}`) : null,
          h('div', { class: 'sdk-err-msg' }, truncate(c.lastError.message, 280)),
        )
      : null;

    sdkCliCard.append(
      ...[
        h('div', { class: 'sdk-cli-row' }, stateLine),
        authLine,
        upLine,
        errLine,
      ].filter(Boolean),
    );
  }

  function renderSdkSections() {
    const s = sdkSnapshot;
    const mcpOk = s.mcpServers.filter((m) => m.status === 'connected').length;
    const mcpTotal = s.mcpServers.length;
    const skillsTotal = s.skills.length;
    const skillsOn = s.skills.filter((k) => k.enabled).length;
    const agentsTotal = s.customAgents.length;
    const toolsTotal = s.recentTools.length;

    function row(...children) { return h('div', { class: 'sdk-row' }, ...children); }

    const mcpDetails = sdkBlock('mcp',
      h('summary', {},
        h('span', { class: 'sdk-block-title' }, 'MCP servers'),
        h('span', { class: `sdk-block-count ${mcpOk === mcpTotal && mcpTotal > 0 ? 'ok' : mcpTotal === 0 ? 'muted' : 'warn'}` },
          mcpTotal === 0 ? 'none' : `${mcpOk}/${mcpTotal} ok`,
        ),
      ),
      mcpTotal === 0
        ? h('div', { class: 'sdk-empty' }, 'No MCP servers loaded. (Project .mcp.json + ~/.copilot/settings.json are discovered automatically.)')
        : h('div', { class: 'sdk-list' },
            ...s.mcpServers.map((m) => row(
              h('span', { class: `sdk-dot ${statusClass(m.status)}` }),
              h('span', { class: 'sdk-name mono' }, m.name),
              h('span', { class: 'sdk-meta small muted' }, m.source || ''),
              h('span', { class: 'sdk-meta small' }, m.status),
              m.error ? h('div', { class: 'sdk-err-msg small' }, truncate(m.error, 200)) : null,
            )),
          ),
    );

    const skillsDetails = sdkBlock('skills',
      h('summary', {},
        h('span', { class: 'sdk-block-title' }, 'Skills'),
        h('span', { class: `sdk-block-count ${skillsTotal === 0 ? 'muted' : 'ok'}` },
          skillsTotal === 0 ? 'none' : `${skillsOn}/${skillsTotal}`,
        ),
      ),
      skillsTotal === 0
        ? h('div', { class: 'sdk-empty' }, 'No skills loaded. (Add SKILL.md files under a skillDirectories path.)')
        : h('div', { class: 'sdk-list' },
            ...s.skills.map((k) => row(
              h('span', { class: `sdk-dot ${k.enabled ? 'ok' : 'muted'}` }),
              h('span', { class: 'sdk-name mono' }, k.name),
              h('span', { class: 'sdk-meta small muted' }, k.source || ''),
              k.userInvocable ? h('span', { class: 'sdk-tag' }, '/cmd') : null,
              h('div', { class: 'sdk-desc small muted' }, k.description || ''),
              k.path ? h('div', { class: 'sdk-path small muted mono', title: k.path }, truncate(k.path, 90)) : null,
            )),
          ),
    );

    const agentsDetails = agentsTotal === 0 ? null : sdkBlock('agents',
      h('summary', {},
        h('span', { class: 'sdk-block-title' }, 'Custom agents'),
        h('span', { class: 'sdk-block-count ok' }, String(agentsTotal)),
      ),
      h('div', { class: 'sdk-list' },
        ...s.customAgents.map((a) => row(
          h('span', { class: 'sdk-name mono' }, a.id || a.name),
          sdkAgentStatus?.activeAgent && (a.id === sdkAgentStatus.activeAgent.id || a.name === sdkAgentStatus.activeAgent.name)
            ? h('span', { class: 'sdk-tag' }, 'active') : null,
          a.model ? h('span', { class: 'sdk-tag' }, a.model) : null,
          h('span', { class: 'sdk-meta small muted' }, a.source || ''),
          h('div', { class: 'sdk-desc small muted' }, a.description || ''),
        )),
      ),
    );

    const toolsDetails = sdkBlock('tools',
      h('summary', {},
        h('span', { class: 'sdk-block-title' }, 'Tool calls'),
        h('span', { class: `sdk-block-count ${toolsTotal === 0 ? 'muted' : 'ok'}` },
          toolsTotal === 0 ? 'none yet' : `last ${toolsTotal}`,
        ),
      ),
      toolsTotal === 0
        ? h('div', { class: 'sdk-empty' }, 'No tool executions yet this session.')
        : h('div', { class: 'sdk-list' },
            ...s.recentTools.slice(0, 20).map((t) => {
              const dur = t.finishedAt ? `${((t.finishedAt - t.startedAt) / 1000).toFixed(1)}s` : '…';
              const status = t.finishedAt === undefined ? 'pending' : t.success ? 'ok' : 'fail';
              return row(
                h('span', { class: `sdk-dot ${status}` }),
                h('span', { class: 'sdk-name mono' }, t.toolName || '?'),
                t.mcpServerName ? h('span', { class: 'sdk-tag' }, `mcp:${t.mcpServerName}`) : null,
                h('span', { class: 'sdk-meta small muted' }, dur),
                t.turnId ? h('span', { class: 'sdk-meta small muted' }, `turn ${t.turnId}`) : null,
                t.errorMessage ? h('div', { class: 'sdk-err-msg small' }, truncate(t.errorMessage, 200)) : null,
              );
            }),
          ),
    );

    sdkSections.innerHTML = '';
    sdkSections.append(...[mcpDetails, skillsDetails, agentsDetails, toolsDetails].filter(Boolean));
  }

  // Event stream: full untruncated frames, click summary to expand JSON body.
  let sdkStickyBottom = true;
  sdkLog.addEventListener('scroll', () => {
    sdkStickyBottom = sdkLog.scrollHeight - sdkLog.scrollTop - sdkLog.clientHeight < 24;
  });
  setEmptyState(sdkLog, 'Waiting for SDK activity… (sending a message will populate this stream)');

  function eventClass(type) {
    if (type.startsWith('assistant.')) return 'assistant';
    if (type.startsWith('user.')) return 'user';
    if (type.startsWith('tool.')) return 'tool';
    if (type.startsWith('model.')) return 'model';
    if (type.startsWith('session.')) return 'session';
    return 'other';
  }

  function eventPassesFilter(type) {
    const cls = eventClass(type);
    if (type === 'assistant.message_delta' || type === 'assistant.streaming_delta' || type === 'assistant.reasoning_delta') {
      return !!sdkFilters.deltas;
    }
    return !!sdkFilters[cls];
  }

  function eventOneLine(msg) {
    // Short, informative summary line for the event header. We deliberately
    // pull just the most useful field per event type — the full JSON is
    // available in the expandable body below.
    const type = msg.type || '?';
    const d = msg.data || {};
    if (type === 'assistant.message') {
      const c = d.content;
      const text = typeof c === 'string' ? c
        : Array.isArray(c) ? c.filter((b) => b && b.type === 'text').map((b) => b.text || '').join('\n')
        : '';
      return text || '(no text)';
    }
    if (type === 'assistant.intent') return d.intent || '';
    if (type === 'assistant.reasoning') return truncate(d.content || '', 200);
    if (type === 'assistant.turn_start') return `turn ${d.turnId ?? '?'}${d.interactionId ? ' · ' + d.interactionId.slice(0, 8) : ''}`;
    if (type === 'assistant.turn_end') return `turn ${d.turnId ?? '?'} end`;
    if (type === 'assistant.usage') {
      return `${d.model || '?'} in=${d.inputTokens ?? 0} out=${d.outputTokens ?? 0}${d.cost ? ' $' + Number(d.cost).toFixed(4) : ''}${d.reasoningTokens ? ' think=' + d.reasoningTokens : ''}`;
    }
    if (type === 'session.usage_info') return `${fmtNum(d.currentTokens)} / ${fmtNum(d.tokenLimit)} tokens · ${d.messagesLength ?? 0} msgs`;
    if (type === 'session.start') return `session ${(d.sessionId || '').slice(0, 8)} · model ${d.selectedModel || '?'} · cli ${d.copilotVersion || '?'}`;
    if (type === 'session.resume') return `resume · ${d.eventCount ?? '?'} events · model ${d.selectedModel || '?'}`;
    if (type === 'session.title_changed') return d.title || '';
    if (type === 'session.idle') return d.aborted ? 'aborted' : 'idle';
    if (type === 'session.skills_loaded') return `${(d.skills || []).length} skills`;
    if (type === 'session.mcp_servers_loaded') return `${(d.servers || []).length} mcp servers`;
    if (type === 'session.mcp_server_status_changed') return `${d.serverName || '?'} → ${d.status || '?'}`;
    if (type === 'session.tools_updated') return `model ${d.model || '?'}`;
    if (type === 'session.custom_agents_updated') return `${(d.agents || []).length} agents`;
    if (type === 'session.error') return truncate(d.message || '', 200);
    if (type === 'session.compaction_start') return `before ${fmtNum(d.currentTokens)}${d.trigger ? ' · ' + d.trigger : ''}`;
    if (type === 'session.compaction_complete') return `${fmtNum(d.preCompactionTokens)} → ${fmtNum(d.postCompactionTokens)}${d.success === false ? ' · failed' : ''}`;
    if (type === 'model.call_failure') return `${d.model || '?'} status=${d.statusCode ?? '?'} · ${truncate(d.errorMessage || '', 160)}`;
    if (type === 'tool.execution_start') return `${d.toolName || '?'}${d.mcpServerName ? ' [mcp:' + d.mcpServerName + ']' : ''}`;
    if (type === 'tool.execution_complete') return `${(d.toolCallId || '').slice(0, 8)} · ${d.success ? 'ok' : 'fail'}${d.error ? ' · ' + truncate(d.error.message || '', 120) : ''}`;
    if (type === 'tool.execution_progress') return d.progressMessage || '';
    if (type === 'tool.shell_output') return truncate(d.text || '', 200);
    if (type === 'tool.execution_partial_result') return truncate(d.partialOutput || '', 200);
    if (type === 'user.message') {
      const c = d.content;
      if (typeof c === 'string') return truncate(c, 200);
      return '';
    }
    if (type === 'pending_messages.modified') return '(pending messages changed)';
    if (type === 'assistant.message_delta' || type === 'assistant.streaming_delta') {
      return d.deltaContent ? truncate(d.deltaContent, 120) : (d.totalResponseSizeBytes !== undefined ? `${d.totalResponseSizeBytes} B` : '');
    }
    if (type === 'assistant.reasoning_delta') return truncate(d.deltaContent || '', 120);
    return '';
  }

  function renderSdkFrame(msg) {
    if (!msg || typeof msg !== 'object') return;
    const type = msg.type || '?';
    if (!eventPassesFilter(type)) return;
    const cls = eventClass(type);
    const tsLabel = msg.timestamp ? new Date(msg.timestamp).toLocaleTimeString() : '';
    const inflight = msg.agentId ? '[sub] ' : '';

    const head = h('summary', { class: 'sdk-event-head' },
      h('span', { class: 'sdk-event-ts mono small muted' }, tsLabel),
      h('span', { class: `sdk-event-type ${cls}` }, inflight + type),
      h('span', { class: 'sdk-event-one' }, eventOneLine(msg)),
    );
    const body = h('pre', { class: 'sdk-event-raw' }, JSON.stringify(msg, null, 2));
    const key = sdkEventKey(msg);
    const node = h('details', {
      class: `sdk-event ${cls}`,
      open: !!sdkEventOpen[key],
      onToggle: (e) => { sdkEventOpen[key] = e.target.open; },
    }, head, body);
    clearEmptyState(sdkLog);
    sdkLog.appendChild(node);
    if (sdkStickyBottom) {
      setTimeout(() => { sdkLog.scrollTop = sdkLog.scrollHeight; }, 10);
    }
  }

  // Client-side snapshot reducer — mirrors src/web/sdk-event-log.ts so the
  // header/sections update from the live SSE without a round-trip to the
  // server. We deliberately do NOT call /sdk-snapshot on every event (too
  // chatty) — only on initial page load + a manual "refresh" button.
  function reduceSnapshot(msg) {
    if (!msg || typeof msg !== 'object') return false;
    if (msg.agentId) return false; // skip sub-agent events from the main panel
    const type = msg.type || '';
    const d = msg.data || {};
    const s = sdkSnapshot;
    let changed = false;
    switch (type) {
      case 'session.start':
        s.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
        if (d.sessionId) { s.sessionId = d.sessionId; changed = true; }
        if (d.copilotVersion) { s.copilotVersion = d.copilotVersion; changed = true; }
        if (d.selectedModel) { s.model = d.selectedModel; changed = true; }
        if (d.reasoningEffort) { s.reasoningEffort = d.reasoningEffort; changed = true; }
        if (d.context?.cwd) { s.cwd = d.context.cwd; changed = true; }
        if (d.context?.repository) { s.repository = d.context.repository; changed = true; }
        if (d.context?.branch) { s.branch = d.context.branch; changed = true; }
        s.turn = { turnCount: 0, inFlight: false };
        s.recentTools = [];
        changed = true;
        break;
      case 'session.resume':
        s.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
        if (d.selectedModel) { s.model = d.selectedModel; changed = true; }
        if (d.context?.cwd) { s.cwd = d.context.cwd; changed = true; }
        if (d.context?.repository) { s.repository = d.context.repository; changed = true; }
        if (d.context?.branch) { s.branch = d.context.branch; changed = true; }
        changed = true;
        break;
      case 'session.model_change':
        if (d.newModel) s.model = d.newModel;
        s.autoTier = typeof d.autoTier === 'string' ? d.autoTier : undefined;
        changed = true;
        break;
      case 'session.title_changed':
        if (d.title) { s.title = d.title; changed = true; }
        break;
      case 'session.skills_loaded':
        s.skills = Array.isArray(d.skills) ? d.skills.map((x) => ({ ...x })) : [];
        changed = true;
        break;
      case 'session.mcp_servers_loaded':
        s.mcpServers = Array.isArray(d.servers) ? d.servers.map((x) => ({ ...x })) : [];
        changed = true;
        break;
      case 'session.mcp_server_status_changed':
        if (d.serverName) {
          const existing = s.mcpServers.find((m) => m.name === d.serverName);
          if (existing) existing.status = d.status ?? existing.status;
          else s.mcpServers.push({ name: d.serverName, status: d.status ?? 'unknown' });
          changed = true;
        }
        break;
      case 'session.custom_agents_updated':
        s.customAgents = Array.isArray(d.agents) ? d.agents.map((x) => ({ ...x })) : [];
        changed = true;
        break;
      case 'session.usage_info':
        if (typeof d.currentTokens === 'number' && typeof d.tokenLimit === 'number') {
          s.usage = {
            currentTokens: d.currentTokens,
            tokenLimit: d.tokenLimit,
            conversationTokens: d.conversationTokens,
            systemTokens: d.systemTokens,
            toolDefinitionsTokens: d.toolDefinitionsTokens,
            messagesLength: d.messagesLength ?? 0,
          };
          changed = true;
        }
        break;
      case 'assistant.turn_start':
        s.turn.currentTurnId = d.turnId;
        s.turn.turnCount += 1;
        s.turn.inFlight = true;
        markSessionLifecycleActive();
        changed = true;
        break;
      case 'session.idle':
      case 'session.shutdown':
        s.turn.inFlight = false;
        changed = true;
        break;
      case 'assistant.usage':
        if (d.model) s.model = d.model;
        s.cumulative.inputTokens += d.inputTokens || 0;
        s.cumulative.outputTokens += d.outputTokens || 0;
        s.cumulative.cacheReadTokens += d.cacheReadTokens || 0;
        s.cumulative.cacheWriteTokens += d.cacheWriteTokens || 0;
        s.cumulative.reasoningTokens += d.reasoningTokens || 0;
        if (typeof d.cost === 'number') s.cumulative.costUsd += d.cost;
        s.cumulative.apiCalls += 1;
        // Successful API call → drop any sticky lastError so the panel
        // matches the server-side snapshot reducer in sdk-event-log.ts.
        if (s.lastError) s.lastError = undefined;
        changed = true;
        break;
      case 'tool.execution_start':
        if (d.toolCallId && d.toolName) {
          s.recentTools.unshift({
            toolCallId: d.toolCallId,
            toolName: d.toolName,
            mcpServerName: d.mcpServerName,
            startedAt: Date.now(),
            turnId: d.turnId,
          });
          if (s.recentTools.length > 50) s.recentTools.length = 50;
          changed = true;
        }
        break;
      case 'tool.execution_complete':
        if (d.toolCallId) {
          const t = s.recentTools.find((x) => x.toolCallId === d.toolCallId);
          if (t) {
            t.finishedAt = Date.now();
            t.success = d.success;
            t.errorMessage = d.error?.message;
            changed = true;
          }
        }
        break;
      case 'session.error':
        s.lastError = { message: d.message || '(no message)', at: Date.now(), kind: d.errorType || 'session.error' };
        changed = true;
        break;
      case 'model.call_failure':
        s.lastError = { message: d.errorMessage || '(no message)', at: Date.now(), kind: 'model.call_failure', statusCode: d.statusCode, model: d.model };
        changed = true;
        break;
      case 'session.compaction_start':
        s.lastCompaction = { startedAt: Date.now(), tokensBefore: d.currentTokens, trigger: d.trigger };
        changed = true;
        break;
      case 'session.compaction_complete': {
        // Mirrors the server reducer: record the completion even when the
        // start frame was missed, never fabricate a start time, and only
        // inherit a start that is still open — otherwise this completion
        // would borrow the previous compaction's start time and trigger.
        const open = s.lastCompaction && s.lastCompaction.completedAt === undefined ? s.lastCompaction : {};
        const errorMessage = typeof d.error === 'string' ? d.error : (d.error && d.error.message);
        s.lastCompaction = {
          ...open,
          completedAt: Date.now(),
          tokensBefore: d.preCompactionTokens != null ? d.preCompactionTokens : open.tokensBefore,
          tokensAfter: d.postCompactionTokens,
          trigger: d.trigger != null ? d.trigger : open.trigger,
          success: typeof d.success === 'boolean' ? d.success : (errorMessage ? false : undefined),
          error: errorMessage,
        };
        changed = true;
        break;
      }
    }
    return changed;
  }

  function onSdkMessage(msg) {
    const changed = reduceSnapshot(msg);
    if (changed) {
      syncComposeActions();
      renderSdkSummary();
      renderSdkSections();
    }
    renderSdkFrame(msg);
  }

  renderSdkCli();
  renderSdkSummary();
  renderSdkSections();

  // (CLI status is folded into refreshSdkAll() — no separate poll.)

  // ──── SDK panel & sub-agent panel: history-only, refresh-on-demand ────
  //
  // Per user request we do NOT auto-stream SDK / sub-agent events via SSE.
  // Instead:
  //   1. On page open we fetch the snapshot + the last N raw events from
  //      disk in one round-trip and render the full history.
  //   2. A manual ↻ refresh button re-fetches on demand.
  //   3. An "auto" checkbox (default ON) polls every 5s when active.
  //
  // The chat events log (user/bot messages) keeps its live SSE because
  // it's a chat — you want to see bot replies arrive. Only SDK + sub-agent
  // panes are history-only.

  const pendingPermissionsHost = h('div', { class: 'pending-permissions-host', style: 'display:none;' });
  const pendingPermissionConvId = isTest ? `test.${tc.id}` : conv.id;
  function renderPendingPermissions(items) {
    if (detailDisposed) return;
    const list = Array.isArray(items) ? items : [];
    const visible = list.filter((item) => item && (item.state === 'pending' || item.state === 'deciding' || item.outcomeMessage));
    pendingPermissionsHost.replaceChildren();
    if (!visible.length) {
      pendingPermissionsHost.style.display = 'none';
      return;
    }
    pendingPermissionsHost.style.display = 'flex';
    for (const item of visible) {
      const isPending = item.state === 'pending';
      const isDeciding = item.state === 'deciding';
      const statusLabel = {
        pending: 'Approval required',
        deciding: 'Submitting decision…',
        approved: 'Approved (once)',
        denied: 'Denied',
        cancelled: 'Cancelled',
        expired: 'Expired',
      }[item.state] || item.state;
      const sendDecision = async (decision, btn) => {
        btn.disabled = true;
        try {
          const r = await post(`${sdkApiBase}/pending-permissions/${encodeURIComponent(item.requestId)}/decide`, {
            botAppId: item.botAppId,
            sessionId: item.sessionId,
            operationDigest: item.operationDigest,
            decision,
          });
          if (r && r.ok) {
            showToast(decision === 'approve-once' ? 'Approved once.' : 'Denied.');
          } else {
            showToast(r?.message || 'Permission decision was not applied.', { error: true });
          }
        } catch (err) {
          showToast(err.message || 'Permission decision failed.', { error: true });
        } finally {
          void refreshPendingPermissions();
        }
      };
      const allowBtn = h('button', {
        class: 'primary',
        disabled: !isPending,
        onclick: (ev) => void sendDecision('approve-once', ev.currentTarget),
      }, 'Allow once');
      const denyBtn = h('button', {
        class: 'danger',
        disabled: !isPending,
        onclick: (ev) => void sendDecision('reject', ev.currentTarget),
      }, 'Deny');
      const card = h('div', { class: `perm-card perm-state-${item.state}` },
        h('div', { class: 'perm-card-head' },
          h('strong', {}, statusLabel),
          h('span', { class: 'small muted' }, item.summary?.kind ? `[${item.summary.kind}]` : ''),
        ),
        h('div', { class: 'perm-card-meta' },
          h('div', {}, h('strong', {}, 'Operation: '), item.summary?.operation || 'Tool operation'),
          h('div', {}, h('strong', {}, 'Target: '), h('code', { class: 'perm-target' }, item.summary?.target || '(unspecified)')),
          h('div', {}, h('strong', {}, 'Identity: '), item.summary?.executionIdentity || 'Owner session'),
          h('div', {}, h('strong', {}, 'Scope: '), item.summary?.effectiveScope || 'One-time execution in this session'),
          item.outcomeMessage ? h('div', { class: 'small muted' }, item.outcomeMessage) : null,
        ),
        (isPending || isDeciding) ? h('div', { class: 'perm-card-actions' }, allowBtn, denyBtn) : null,
      );
      pendingPermissionsHost.appendChild(card);
    }
  }
  async function refreshPendingPermissions() {
    if (detailDisposed || isChatSettings || isChannelSettings) return;
    try {
      const res = await get(`${sdkApiBase}/pending-permissions`);
      renderPendingPermissions(res?.items ?? []);
    } catch { /* ignore transient refresh error */ }
  }

  const ssePrefix = isTest ? 'test-chat-' : '';
  // Always subscribe to events + subagent-calls SSE on live views. Occurrence
  // views filter the conversation-wide streams to the active scheduled fire.
  if (!dayParam) {
    if (commandsAvailable) {
      openSse('commands', conv.id, upsertCommand, () => void refreshCommands());
    }
    openSse(`${ssePrefix}events`, sdkSubjectId, (ev) => {
      if (!activeOccurrenceId) {
        appendEvent(ev);
        return;
      }
      let raw = null;
      if (typeof ev.rawJson === 'string') {
        try { raw = JSON.parse(ev.rawJson); } catch { raw = null; }
      } else if (ev.rawJson && typeof ev.rawJson === 'object') {
        raw = ev.rawJson;
      }
      const replyToEventId = ev.replyToEventId || ev.reply_to_event_id || null;
      if (
        raw?.event?.occurrenceId === activeOccurrenceId
        || raw?.occurrenceId === activeOccurrenceId
        || (replyToEventId && seenEventIds.has(replyToEventId))
      ) {
        appendEvent(ev);
      }
    });
    openSse(`${ssePrefix}subagent-calls`, sdkSubjectId, (call) => {
      if (!activeOccurrenceId || call.occurrenceId === activeOccurrenceId) upsertSubCall(call);
    });
    if (!isChatSettings && !isChannelSettings) {
      openSse('pending-permissions', pendingPermissionConvId, (payload) => {
        renderPendingPermissions(payload?.items ?? []);
      }, () => void refreshPendingPermissions());
    }
  }
  if (commandsAvailable) void refreshCommands();
  if (!dayParam && !isChatSettings && !isChannelSettings) void refreshPendingPermissions();

  let panelPollHandle = null;
  let panelPollEnabled = true;
  const PANEL_POLL_MS = 5000;
  function refreshActivePanel() {
    if (!isConsoleVisible() || detailDisposed) return;
    if (panelPollEnabled && activeTab === 'sdk') void refreshSdkAll();
    else void refreshSessionState();
    if (panelPollEnabled && activeTab === 'subagents') void refreshSubAgentsTab();
  }
  function startPanelPoll() {
    if (panelPollHandle) clearInterval(panelPollHandle);
    panelPollHandle = setInterval(refreshActivePanel, PANEL_POLL_MS);
    if (typeof panelPollHandle.unref === 'function') panelPollHandle.unref();
  }
  function stopPanelPoll() {
    if (panelPollHandle) { clearInterval(panelPollHandle); panelPollHandle = null; }
  }

  // ----- compose
  const textarea = h('textarea', { placeholder: isTest
    ? 'Type a message — sandbox reply, never goes to Teams.'
    : 'Type a message — agent will respond in Teams + here' });
  composeTextareaEl = textarea;

  const actorSelect = h('select', {
    disabled: true,
    'aria-label': 'Send as user',
    onchange: (event) => {
      selectedActor = actors.find((actor) => actor.userId === event.target.value)
        ?? actors.find((actor) => actor.owner)
        ?? null;
    },
  }, h('option', {}, 'Loading users…'));
  const actorDirectoryStatus = h('span', {
    class: 'small muted',
    'aria-live': 'polite',
  });
  const actorRefreshBtn = h('button', {
    class: 'secondary send-as-refresh',
    type: 'button',
    title: 'Refresh global users',
  }, '↻');

  const compactAadId = (userId) =>
    userId.length > 18 ? `${userId.slice(0, 8)}…${userId.slice(-4)}` : userId;

  function rebuildActorSelect(preferredUserId) {
    actorSelect.innerHTML = '';
    actors.forEach((actor) => {
      const name = actor.displayName || 'Unknown user';
      const flags = [
        actor.owner ? 'owner' : null,
        actor.blocked ? 'Blocked' : null,
      ].filter(Boolean);
      actorSelect.appendChild(h('option', {
        value: actor.userId,
        title: `${name} · ${actor.userId}${flags.length ? ` · ${flags.join(', ')}` : ''}`,
      }, `${name} · ${compactAadId(actor.userId)}${flags.length ? ` · ${flags.join(' · ')}` : ''}`));
    });
    selectedActor =
      actors.find((actor) => actor.userId === preferredUserId)
      ?? actors.find((actor) => actor.owner)
      ?? actors[0]
      ?? null;
    if (selectedActor) actorSelect.value = selectedActor.userId;
    actorSelect.disabled = actors.length === 0;
  }

  async function refreshActorDirectory(showFeedback = false) {
    const previousUserId = selectedActor?.userId;
    actorSelect.disabled = true;
    actorRefreshBtn.disabled = true;
    actorDirectoryStatus.textContent = 'refreshing…';
    try {
      const result = await get('/api/twin/send-as-users');
      actors = Array.isArray(result?.users) ? result.users : [];
      rebuildActorSelect(previousUserId);
      const selectionRemoved =
        previousUserId && !actors.some((actor) => actor.userId === previousUserId);
      actorDirectoryStatus.textContent = selectionRemoved
        ? 'selection removed · using owner'
        : `${actors.length} available`;
      if (selectionRemoved || showFeedback) {
        showToast(selectionRemoved ? 'Selected user no longer exists; Send as reset to owner' : 'Send as users refreshed');
      }
    } catch (err) {
      actors = [];
      selectedActor = null;
      actorSelect.innerHTML = '';
      actorSelect.appendChild(h('option', {}, 'Unavailable — owner default'));
      actorSelect.disabled = true;
      actorDirectoryStatus.textContent = `load failed: ${err.message}`;
      if (showFeedback) showToast(`Send as refresh failed: ${err.message}`, { error: true });
    } finally {
      actorRefreshBtn.disabled = false;
    }
  }
  actorRefreshBtn.addEventListener('click', () => { void refreshActorDirectory(true); });
  void refreshActorDirectory();

  let occurrenceThreadPollRunning = false;
  function routeHasActiveOccurrence() {
    const route = parseHash();
    return route.name === 'conversation-detail'
      && route.params.id === channelRootId
      && route.params.occurrence === activeOccurrenceId;
  }
  async function pollForOccurrenceThread() {
    if (occurrenceThreadPollRunning || !channelRootId || !activeOccurrenceId) return;
    occurrenceThreadPollRunning = true;
    const threadsUrl = `/api/twin/conversations/${encodeURIComponent(channelRootId)}/threads`;
    const deadline = Date.now() + 90000;
    try {
      while (Date.now() < deadline) {
        await new Promise((r) => setTimeout(r, 2000));
        if (!routeHasActiveOccurrence()) return;
        const threads = (await get(threadsUrl).catch(() => [])) || [];
        if (!routeHasActiveOccurrence()) return;
        const occurrence = threads.find((thread) => thread.occurrenceId === activeOccurrenceId);
        if (occurrence?.threadId != null) {
          window.location.hash = `#/conversations/${encodeURIComponent(occurrence.threadId)}`;
          return;
        }
      }
    } finally {
      occurrenceThreadPollRunning = false;
    }
  }

  const sendBtn = h('button', { class: 'primary', onclick: async () => {
    if (commandInput?.active) { await commandInput.run(); return; }
    if (newSessionPending || sendRequestPending) return;
    const text = textarea.value.trim();
    if (!text) return;
    sendRequestPending = true;
    sendBtn.disabled = true;
    markSessionLifecycleActive();
    syncComposeActions();
    try {
      if (isTest) {
        await post(`/api/twin/test-chats/${encodeURIComponent(tc.id)}/turn`, { text });
      } else {
        await post('/api/twin/trigger', {
          conversationId: conv.id,
          text,
          sendAsUserId: selectedActor?.userId,
          provenanceSource: 'web-ui',
          occurrenceId: activeOccurrenceId || undefined,
        });
        if (activeOccurrenceId && activeOccurrence?.threadId == null) {
          void pollForOccurrenceThread();
        }
      }
      if (commandInput) commandInput.clearText(text);
      else textarea.value = '';
    } catch (err) {
      showToast(`send failed: ${err.message}`, { error: true });
      void refreshSessionState();
    } finally {
      sendRequestPending = false;
      syncComposeActions();
    }
  } }, 'Send');
  sendBtnEl = sendBtn;

  // Hard reset for a production conversation or test branch. Channel-settings
  // roots are config-only and never own a session. Confirmation happens before
  // any state change; the backend repeats the authoritative worker-idle check
  // and serializes lifecycle operations.
  newSessionBtnEl = isChannelRoot || isChatSettings ? null : h('button', {
    class: 'ghost compose-act',
    title: 'Reset model context in this conversation; does not create a new Teams session',
    onclick: async () => {
      if (newSessionPending) return;
      const confirmed = await confirmDialog(
        'Start a new Copilot/model session?\n\n'
        + 'The model will forget all earlier context. The Web UI and database history will stay unchanged; no messages or events will be deleted.'
        + '\n\nThis does not create a new Teams session. Use New session in Teams to start a separate conversation.',
      );
      if (!confirmed) return;

      newSessionPending = true;
      newSessionBtnEl.textContent = 'Starting…';
      sendBtn.disabled = true;
      textarea.disabled = true;
      syncComposeActions();
      try {
        const r = await newSessionActiveBranch();
        if (r?.boundaryEvent) appendEvent(r.boundaryEvent);
        sdkSnapshot = {
          ...sdkSnapshot,
          sessionId: undefined,
          model: undefined,
          title: undefined,
          usage: undefined,
          sessionStartedAt: undefined,
          skills: [],
          mcpServers: [],
          customAgents: [],
          turn: { turnCount: 0, inFlight: false },
          recentTools: [],
          lastError: undefined,
          lastCompaction: undefined,
          sessionLifecycle: {
            hasSession: false,
            hasWorker: false,
            idle: true,
          },
        };
        sdkAgentStatus = null;
        conv.sessionAgentName = null;
        if (refreshAgentCatalog) await refreshAgentCatalog();
        renderSdkSummary();
        renderSdkSections();
        showToast('new Copilot session ready — history kept, model context cleared');
        await refreshSessionState();
      } catch (err) {
        showToast(`new session failed: ${err.message}`, { error: true });
        await refreshSessionState();
      } finally {
        newSessionPending = false;
        syncComposeActions();
      }
    },
  }, 'Reset Copilot context');

  // Live-session actions shown in the composer, left of Send. They act on the
  // active SDK session; shared state polling keeps their enabled/armed state
  // current even when the SDK panel is closed or its auto-refresh is disabled.
  compactBtnEl = h('button', {
    class: 'ghost compose-act',
    title: 'Compact context now — summarize older turns to free tokens',
    onclick: async (ev) => {
      if (compactPending) return;
      const btn = ev.currentTarget;
      compactPending = true;
      btn.disabled = true;
      syncComposeActions();
      showToast('compacting context…');
      try {
        const r = await compactActiveBranch();
        const freed = r && typeof r.tokensRemoved === 'number' ? r.tokensRemoved : 0;
        const msgs = r && typeof r.messagesRemoved === 'number' ? r.messagesRemoved : 0;
        showToast(`compacted — freed ${fmtNum(freed)} tokens, ${msgs} msg${msgs === 1 ? '' : 's'} removed`);
        void refreshSessionState();
      } catch (err) {
        const m = /NO_WORKER/.test(err.message) ? 'no live session to compact' : err.message;
        showToast(m, { error: true });
      } finally {
        compactPending = false;
        syncComposeActions();
      }
    },
  }, 'Compact');
  stopTurnBtn = h('button', {
    class: 'ghost compose-act danger',
    title: 'Stop the current turn — same as pressing Esc twice',
    onclick: async (ev) => {
      const btn = ev.currentTarget;
      btn.disabled = true;
      try {
        const r = await abortActiveBranch();
        showToast(r && r.aborted ? 'stopping current turn…' : 'no turn in flight');
      } catch (err) {
        showToast(err.message, { error: true });
      } finally {
        syncComposeActions();
      }
    },
  },
    h('span', { class: 'compose-act-label' }, 'Stop'),
    h('span', { class: 'kbd-hint', 'aria-hidden': 'true' }, 'Esc×2'),
  );
  // Reflect current turn/session state immediately (before the first poll).
  syncComposeActions();

  textarea.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      e.preventDefault();
      sendBtn.click();
    }
  });

  // Channel-root "Publish new post" affordance. The root is config-only (no
  // thread), so instead of a chat composer it gets a focused control that
  // triggers the bot to PUBLISH a brand-new post. We inject a synthetic
  // operator turn on the ROOT id; the agent's reply is sent into the root,
  // which Teams turns into a fresh post — opSend then promotes it to a thread
  // that shows up in the thread list below.
  const channelPostTextarea = h('textarea', {
    placeholder: 'Tell the bot what to post — it publishes a NEW thread to this channel (e.g. "Post today\'s standup reminder").',
  });
  const channelPostBtn = h('button', { class: 'primary', onclick: async () => {
    const text = channelPostTextarea.value.trim();
    if (!text) return;
    const rootId = channelRootId || conv.id;
    const threadsUrl = `/api/twin/conversations/${encodeURIComponent(rootId)}/threads`;
    channelPostBtn.disabled = true;
    const origLabel = channelPostBtn.textContent;
    channelPostBtn.textContent = 'Publishing…';
    try {
      // Snapshot the thread ids that exist BEFORE we trigger, so we can spot the
      // brand-new post's thread the moment opSend promotes it.
      const before = new Set(((await get(threadsUrl).catch(() => [])) || []).map((t) => t.id));
      await post('/api/twin/trigger', {
        conversationId: rootId,
        text,
        provenanceSource: 'web-ui',
      });
      channelPostTextarea.value = '';
      showToast('Publishing a new post — redirecting to its thread once Teams returns the id…');
      // Poll the thread list for a NEW id (the promoted post). The messageId
      // comes back post-send, so this can take a few seconds.
      const deadline = Date.now() + 90000;
      let landed = null;
      while (Date.now() < deadline) {
        await new Promise((r) => setTimeout(r, 2000));
        const now = (await get(threadsUrl).catch(() => [])) || [];
        const fresh = now.find((t) => !before.has(t.id));
        if (fresh) { landed = fresh; break; }
      }
      if (landed) {
        window.location.hash = `#/conversations/${encodeURIComponent(landed.id)}`;
      } else {
        showToast('The post is taking longer than expected — check the thread list.', { error: true });
      }
    } catch (err) {
      showToast(`post failed: ${err.message}`, { error: true });
    } finally {
      channelPostBtn.disabled = false;
      channelPostBtn.textContent = origLabel;
    }
  } }, 'Publish new post');
  channelPostTextarea.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); channelPostBtn.click(); }
  });

  // Double-Esc anywhere stops the current turn (mirrors the ⏹ Stop button).
  // Two presses within 600ms; no-op when no turn is in flight. Registered per
  // detail view and removed in navigate() so it never stacks across routes.
  if (detailEscHandler) document.removeEventListener('keydown', detailEscHandler);
  let lastEscAt = 0;
  detailEscHandler = (e) => {
    if (e.key !== 'Escape') return;
    const now = Date.now();
    if (now - lastEscAt < 600) {
      lastEscAt = 0;
      if (!sdkSnapshot.turn.inFlight) return;
      void (async () => {
        try {
          const r = await abortActiveBranch();
          showToast(r && r.aborted ? 'stopping current turn… (Esc×2)' : 'no turn in flight');
        } catch (err) {
          showToast(err.message, { error: true });
        }
      })();
    } else {
      lastEscAt = now;
    }
  };
  document.addEventListener('keydown', detailEscHandler);

  const selectedObjectId = isTest ? tc.id : conv.id;
  const copyIdBtn = h('button', {
    class: 'copy-id-btn',
    title: selectedObjectId,
    onclick: () => copyToClipboard(selectedObjectId),
  }, `${truncate(selectedObjectId, 20)} 📋`);

  const renameBtn = h('button', {
    class: 'copy-id-btn',
    title: isTest ? 'Rename this test chat' : isChannelThread || chatParentId ? 'Rename this thread tab' : 'Rename this conversation',
    onclick: async () => {
      const currentName = isTest
        ? tc.displayName
        : isChannelThread || conv.personalScopeId || chatParentId
          ? conv.portalDisplayName ?? conv.displayName
          : conv.displayName;
      const newName = await promptDialog('Display name:', currentName || '');
      if (newName === null) return;
      try {
        if (isTest) {
          await patch(`/api/twin/test-chats/${encodeURIComponent(tc.id)}`, { displayName: newName });
        } else if (isChannelThread || conv.personalScopeId || chatParentId) {
          await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}/tab-name`, {
            displayName: newName.trim() || null,
          });
        } else {
          await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
            displayName: newName.trim() || null,
          });
        }
        showToast('renamed');
        navigate(); // re-render
      } catch (err) { showToast(err.message, { error: true }); }
    },
  }, '✎');

  // ----- Context tab content
  //
  // Production branch: editable textarea with Save & Restart / Save only / Restart.
  // Test branch:       read-only view of the *inherited* production context,
  //                    plus the test-chat's own Restart + Delete actions.
  // The "context" data point itself lives on the production conv — test branches
  // never own context, so editing on a test branch is forbidden by design.

  let refreshConfigNotes = () => {};
  const inheritedContext = isTest ? (tc.base?.contextPrompt ?? '') : null;
  const initialContext = isTest ? inheritedContext : (conv.contextPrompt ?? '');
  const contextTextarea = h('textarea', {
    class: 'conv-context-textarea',
    'aria-label': 'Chat prompt',
    placeholder: isTest
      ? '(no context set on the production branch)'
      : 'Additional instructions for this chat (appended to Twin\'s prompt)',
    ...(settingsLocked ? { readonly: '' } : {}),
  });
  contextTextarea.value = initialContext;
  const workspaceInput = h('input', {
    type: 'text',
    'aria-label': 'Working directory override',
    placeholder: 'Use default',
    ...(settingsLocked ? { readonly: '' } : {}),
  });
  workspaceInput.value = isTest ? (tc.base?.workspaceDir ?? '') : (conv.workspaceDir ?? '');
  const defaultWorkspace = h('span', { class: 'context-default-path mono small muted' }, 'Default: loading…');
  let botWorkspaceDir = null;
  let botMainDefaults = null;
  const botMainDefaultsPromise = get('/api/twin/agents/main/default/overrides').then((data) => {
    botMainDefaults = data.effective || {};
    botWorkspaceDir = botMainDefaults.workspaceDir;
    defaultWorkspace.textContent = `Default: ${botWorkspaceDir}`;
    defaultWorkspace.title = botWorkspaceDir;
    workspaceInput.placeholder = botWorkspaceDir;
    return botMainDefaults;
  }).catch((err) => {
    defaultWorkspace.textContent = `Default unavailable: ${err.message}`;
    return null;
  });
  const dirtyDot = h('span', { class: 'small muted', style: 'margin-left:6px' }, '');
  let refreshAgentCatalog;
  const isContextDirty = () => !settingsLocked
    && ((contextTextarea.value.trim() === '' ? '' : contextTextarea.value) !== (conv.contextPrompt ?? '')
      || workspaceInput.value.trim() !== (conv.workspaceDir ?? ''));
  const contextLength = h('span', { class: 'small muted' });
  const refreshDirty = () => {
    dirtyDot.textContent = isContextDirty() ? '● unsaved' : '';
    contextLength.textContent = `${contextTextarea.value.length} chars`;
    refreshConfigNotes();
  };
  contextTextarea.addEventListener('input', refreshDirty);
  workspaceInput.addEventListener('input', refreshDirty);
  refreshDirty();

  const browseFolderButton = h('button', {
    type: 'button', class: 'ghost small',
    ...(settingsLocked ? { disabled: '' } : {}),
    onclick: () => openFolderPicker({
      initialPath: workspaceInput.value.trim() || botWorkspaceDir || '',
      onSelect: (dir) => { workspaceInput.value = dir; refreshDirty(); },
    }),
  }, 'Browse…');
  const useDefaultButton = h('button', {
    type: 'button', class: 'ghost small',
    ...(settingsLocked ? { disabled: '' } : {}),
    onclick: () => { workspaceInput.value = ''; refreshDirty(); },
  }, 'Use default');

  // ----- Allowed sub-agents (per-chat allowlist; since schema v7)
  //
  // The per-conv `allowedSubAgents` is the source of truth. NULL means
  // "use all currently enabled sub-agents at runtime"; an explicit array
  // (even empty) overrides. Test branches show the production branch's
  // selection read-only. The allowlist lives in the Sub-agents tab with its
  // own Save buttons (see saveAllowlist()); the Context tab saves context
  // only (see saveContextOnly()).
  //
  // The "Use all enabled" toggle maps to `allowedSubAgents === null`.
  // Unchecked = the explicit per-slug checkboxes are authoritative.
  const inheritedAllowed = isTest ? (tc.base?.allowedSubAgents ?? null) : null;
  const initialAllowedFromConv = isTest ? inheritedAllowed : (conv.allowedSubAgents ?? null);
  // Local UI state. Selected = the currently chosen slugs (always a Set —
  // even when the "use all" toggle is on, we keep this populated so the
  // user can flip the toggle off without losing their last selection).
  let allowlistSelected = new Set(initialAllowedFromConv ?? []);
  let allowlistUseAll = initialAllowedFromConv === null;
  let allowlistAllSubs = [];
  let allowlistInitialKey = null;
  let allowlistSaving = false;
  // Terminus on/off (fetched alongside the master list). When the list is
  // empty AND terminus is disabled, we point the user at the Machines page
  // instead of just saying "none registered".
  let allowlistTerminusEnabled = null;

  function allowlistAsCurrentValue() {
    if (allowlistUseAll) return null;
    return Array.from(allowlistSelected).sort();
  }
  function allowlistKey(value) {
    return value === null ? '<null>' : JSON.stringify([...value].sort());
  }
  const isAllowlistDirty = () => !settingsLocked && allowlistInitialKey !== null
    && allowlistKey(allowlistAsCurrentValue()) !== allowlistInitialKey;

  const allowlistBody = h('div', { class: 'allowlist-checkboxes' });
  // Render a synchronous placeholder so the panel never looks "empty"
  // before the async master-list fetch resolves. Replaced by checkboxes
  // (or an error line) once /api/twin/agents/sub returns.
  allowlistBody.appendChild(h('div', { class: 'small muted' }, 'Loading sub-agent list…'));
  const allowlistDirtyDot = h('span', { class: 'small muted', style: 'margin-left:6px' }, '');
  function refreshAllowlistDirty() {
    allowlistDirtyDot.textContent = isAllowlistDirty() ? '● unsaved' : '';
    refreshConfigNotes();
  }

  function renderAllowlistCheckboxes() {
    allowlistBody.innerHTML = '';
    if (allowlistAllSubs.length === 0) {
      if (allowlistTerminusEnabled === false) {
        allowlistBody.appendChild(h('div', { class: 'small muted', style: 'line-height:1.5' },
          'No sub-agents available because ', h('strong', {}, 'terminus is disabled'), '. ',
          'Sub-agents are hosted on terminus-connected machines. Enable the feature on the ',
          h('a', { href: '#/machines' }, 'Machines'),
          ' page, then connect a machine to start dispatching.'));
      } else {
        allowlistBody.appendChild(h('div', { class: 'small muted', style: 'line-height:1.5' },
          'No sub-agents registered. Connect a machine and bind agents on the ',
          h('a', { href: '#/machines' }, 'Machines'),
          ' page.'));
      }
      return;
    }
    for (const sa of allowlistAllSubs) {
      const id = `allowlist-${sa.slug}-${isTest ? 't' : 'p'}`;
      // A default-on sub-agent is unioned into EVERY chat at runtime
      // (orchestrator), so it's effectively always-on here: show it checked +
      // locked regardless of the per-chat allowlist / "use all" state.
      const checked = sa.defaultOn
        ? true
        : allowlistUseAll
        ? (sa.enabled !== false)
        : allowlistSelected.has(sa.slug);
      const cb = h('input', {
        type: 'checkbox',
        id,
        ...(checked ? { checked: '' } : {}),
        ...((settingsLocked || allowlistUseAll || sa.defaultOn) ? { disabled: '' } : {}),
      });
      cb.addEventListener('change', () => {
        if (cb.checked) allowlistSelected.add(sa.slug);
        else allowlistSelected.delete(sa.slug);
        refreshAllowlistDirty();
        refreshAllowlistButtons();
      });
      const enabledLabel = sa.enabled === false ? ' · disabled' : (sa.defaultOn ? ' · always on (default-on)' : '');
      const typeTag = sa.bound
        ? h('span', {
            class: 'small',
            title: sa.adhoc ? 'Custom agent — defined in Twin, no agent file' : 'File agent — from .github/agents/*.md',
            style: `flex:0 0 auto;padding:0 6px;border-radius:999px;font-size:10px;line-height:16px;border:1px solid ${sa.adhoc ? 'var(--accent, #3b82f6)' : 'var(--border)'};color:${sa.adhoc ? 'var(--accent, #3b82f6)' : 'var(--muted, #888)'}`,
          }, sa.adhoc ? 'Custom' : 'File')
        : null;
      allowlistBody.appendChild(h('label', { class: 'allowlist-row', for: id, title: sa.description || '' },
        cb,
        h('span', { class: 'allowlist-slug', style: 'overflow:hidden;text-overflow:ellipsis' }, sa.displayName || sa.slug),
        typeTag,
        h('span', { class: 'small muted mono', style: 'flex:0 0 auto;cursor:pointer', title: 'Click to copy id\n' + sa.slug,
          onclick: (e) => { e.preventDefault(); try { navigator.clipboard.writeText(sa.slug); showToast('id copied'); } catch (_) {} } },
          sa.bound ? sa.slug.slice(0, 8) : sa.slug),
        h('span', { class: 'small muted', style: 'display:inline-flex;align-items:center;gap:4px;flex:0 0 auto;overflow:hidden;text-overflow:ellipsis' },
          machineTag(sa.machineId),
          enabledLabel ? h('span', {}, enabledLabel) : null,
        ),
      ));
    }
  }

  const useAllToggle = h('input', {
    type: 'checkbox',
    id: `allowlist-use-all-${isTest ? 't' : 'p'}`,
    ...(allowlistUseAll ? { checked: '' } : {}),
    ...(settingsLocked ? { disabled: '' } : {}),
  });
  useAllToggle.addEventListener('change', () => {
    allowlistUseAll = useAllToggle.checked;
    // Toggling "use all" off restores the explicit per-slug selection (the
    // chat's last saved set, or empty for a fresh chat) — we do NOT auto-seed
    // every enabled agent, so the opt-in default stays "none".
    renderAllowlistCheckboxes();
    refreshAllowlistDirty();
    refreshAllowlistButtons();
  });

  // Load the master sub-agent list once. Failure is non-fatal — the
  // checkbox panel just shows an error line explaining the likely cause
  // (twin-main not reachable).
  (async () => {
    try {
      const [subs, bindings, tstatus] = await Promise.all([
        get('/api/twin/agents/sub'),
        get('/api/twin/agents/bindings').catch(() => []),
        get('/api/twin/terminus/status').catch(() => null),
      ]);
      allowlistTerminusEnabled = tstatus ? !!tstatus.enabled : null;
      // Bound sub-agents (schema v9+) are selectable by their binding id —
      // that's the slug the orchestrator assigns them when merging into the
      // roster. Show the friendly displayName as the label (ad-hoc bindings
      // carry an uninformative `adhoc-XXXX` name slug; their displayName is
      // the owner-set friendly name).
      const boundItems = bindings.map((b) => ({
        slug: b.id,
        displayName: b.displayName || b.resolvedName || b.name,
        name: b.name,
        adhoc: !!b.adhoc,
        description: b.scanError || b.description || '',
        machineId: b.machineId,
        enabled: b.enabled,
        defaultOn: !!b.defaultOn,
        bound: true,
      }));
      allowlistAllSubs = [...subs, ...boundItems];
      // Prune any previously-selected slugs that no longer resolve to a known
      // sub-agent (e.g. legacy `sub.*` slugs left over from deleted disk
      // agents). Otherwise the UI would show "nothing selected" while silently
      // re-saving the stale entries on the next save.
      const knownSlugs = new Set(allowlistAllSubs.map((s) => s.slug));
      for (const slug of [...allowlistSelected]) {
        if (!knownSlugs.has(slug)) allowlistSelected.delete(slug);
      }
      allowlistInitialKey = allowlistKey(allowlistAsCurrentValue());
      renderAllowlistCheckboxes();
      refreshAllowlistButtons();
    } catch (err) {
      allowlistBody.innerHTML = '';
      const msg = err && err.message ? err.message : String(err);
      const friendly = /failed to fetch|network|networkerror/i.test(msg)
        ? 'Could not reach twin-main. Is the service running on 7321?'
        : `Failed to load sub-agent list: ${msg}`;
      allowlistBody.appendChild(h('div', { class: 'small', style: 'color:var(--danger)' }, friendly));
    }
  })();

  async function saveAllowlist() {
    if (!isAllowlistDirty()) return;
    const value = allowlistAsCurrentValue();
    await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, { allowedSubAgents: value });
    conv.allowedSubAgents = value;
    allowlistInitialKey = allowlistKey(value);
    refreshAllowlistDirty();
    refreshAllowlistButtons();
  }
  // Context Save buttons persist prompt notes and the working directory.
  async function saveContextOnly() {
    if (!isContextDirty()) return;
    const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
      contextPrompt: contextTextarea.value.trim() === '' ? null : contextTextarea.value,
      workspaceDir: workspaceInput.value.trim() || null,
    });
    conv.contextPrompt = updated.contextPrompt;
    conv.workspaceDir = updated.workspaceDir;
    refreshDirty();
    if (refreshAgentCatalog) await refreshAgentCatalog();
  }
  const hasSharedChatThreads = !isTest && !isChannelRoot && !isChatSettings && !chatParentId
    && !conv.personalScopeId && (conv.kind === 'groupChat' || conv.kind === 'personal')
    && channelThreads.some(t => t.chatParentId === conv.id);
  function saveRestartLabel() {
    return isTest ? 'Save & Restart this sandbox'
      : isChannelRoot ? 'Save & Restart all threads in this channel'
      : isChatSettings ? 'Save & Restart all sessions in this Chat'
      : (typeof hasSharedChatThreads !== 'undefined' && hasSharedChatThreads) ? 'Save & Restart this chat and its threads'
      : conv.kind === 'channel' ? 'Save & Restart this thread' : 'Save & Restart this session';
  }
  async function restartActiveBranch(channelWide = false) {
    if (isTest) {
      return post(`/api/twin/test-chats/${encodeURIComponent(tc.id)}/restart`, {});
    }
    const chatScopeWide = !isChannelRoot && !isChatSettings && channelWide && typeof hasSharedChatThreads !== 'undefined' && hasSharedChatThreads;
    if (isChatSettings && !await confirmDialog('Restart all sessions and sandboxes in this Chat? Work in progress will be interrupted; history and Copilot sessions are kept.')) return;
    if (isChannelRoot && channelWide && !await confirmDialog('Restart this bot’s root session, threads and sandboxes in this channel? Other channels and bots are not affected. Work in progress will be interrupted; history and Copilot sessions are kept.')) return;
    if (chatScopeWide && !await confirmDialog('Restart this chat, its threads and sandboxes? Work in progress will be interrupted; history and Copilot sessions are kept.')) return;
    if (!isChatSettings && !(isChannelRoot && channelWide) && !chatScopeWide) {
      const target = isChannelRoot ? 'only the channel root session, not its threads or sandboxes'
        : conv.kind === 'channel' ? 'only this thread' : 'only this session';
      if (!await confirmDialog(`Restart ${target}? Work in progress will be interrupted; history and Copilot sessions are kept.`)) return;
    }
    const body = isChannelRoot && channelWide ? { channelWide: true }
      : chatScopeWide ? { scopeWide: true }
      : {};
    return post(`/api/twin/conversations/${encodeURIComponent(conv.id)}/restart-worker`, body);
  }
  async function compactActiveBranch() {
    const base = isTest
      ? `/api/twin/test-chats/${encodeURIComponent(tc.id)}`
      : `/api/twin/conversations/${encodeURIComponent(conv.id)}`;
    return post(`${base}/compact`, {});
  }
  async function newSessionActiveBranch() {
    const base = isTest
      ? `/api/twin/test-chats/${encodeURIComponent(tc.id)}`
      : `/api/twin/conversations/${encodeURIComponent(conv.id)}`;
    return post(`${base}/new-session`, {});
  }
  async function abortActiveBranch() {
    const base = isTest
      ? `/api/twin/test-chats/${encodeURIComponent(tc.id)}`
      : `/api/twin/conversations/${encodeURIComponent(conv.id)}`;
    return post(`${base}/abort-turn`, {});
  }

  // Production-only buttons
  const saveAndRestartBtn = h('button', { class: 'primary', onclick: async () => {
    try {
      await saveContextOnly();
      showToast(`Conversation instructions saved; ${restartOutcome(await restartActiveBranch(true))}`);
    } catch (err) { showToast(err.message, { error: true }); }
  }, title: 'Save, then restart these sessions to apply changes now. Work in progress is interrupted.' }, saveRestartLabel());
  const saveOnlyBtn = h('button', { class: 'ghost', onclick: async () => {
    try {
      await saveContextOnly();
      showToast('Conversation instructions saved. Sessions were not restarted.');
    } catch (err) { showToast(err.message, { error: true }); }
  }, title: 'Save the chat context without disturbing the running worker.' }, 'Save only');

  // Collapsible config sections behave as an accordion: opening one collapses
  // the others. A single shared key remembers which section is open (or '' for
  // all-collapsed) across reloads. makeConfigSection registers each section;
  // applyConfigSections() reflects configOpenKey onto every section.
  const configOpenStorageKey = 'twin.config.openSection';
  let configOpenKey = localStorage.getItem(configOpenStorageKey); // string key, '' = all collapsed, or null = unset
  if (configOpenKey === 'subagent-tracker') {
    configOpenKey = 'subagent';
    localStorage.setItem(configOpenStorageKey, configOpenKey);
  }
  const configSectionRegistry = [];
  const configNotes = new Map();
  const configExtraStates = new Map();
  let reviewPolicyMode = null;
  let reviewPolicyError = '';
  refreshConfigNotes = () => {
    for (const [key, note] of configNotes) {
      const state = {
        source: { kind: isChannelSettings || isChannelThread || (isTest && tc.base?.kind === 'channel') ? 'channel' : 'conversation',
          detail: settingsLocked ? inheritedNote : undefined },
        ...conversationSettingState(key, isTest ? tc.base ?? {} : conv),
        ...configExtraStates.get(key),
      };
      if (key === 'message-processing') {
        state.effective = processingPolicyKnown
          ? { kind: 'resolved', value: `${effectiveProcessingMode === 'steering' ? 'Steering' : 'Sequential'}${effectiveProcessingMode === 'steering'
            ? ` · ${globalProcessingMode === 'steering-open' ? 'Open' : globalProcessingMode === 'steering-guarded' ? 'Guarded' : steeringProfile === 'open' ? 'Open' : 'Guarded'}` : ''}` }
          : { kind: processingPolicyError ? 'unavailable' : 'unknown', detail: processingPolicyError || 'Global admission policy has not been read' };
        state.source = !processingPolicyKnown ? { kind: 'unknown' } : processingModeGloballyOverridden
          ? { kind: 'bot', detail: 'Global admission policy' } : state.source;
      }
      if (key === 'reply-review') {
        const config = isTest ? tc.base ?? {} : conv;
        const known = reviewPolicyMode !== null
          && (reviewPolicyMode !== 'per-conv' || typeof config.outboundRaiEnabled === 'boolean');
        const enabled = reviewPolicyMode === 'on' || reviewPolicyMode === 'per-conv' && config.outboundRaiEnabled;
        state.effective = reviewPolicyError ? { kind: 'unavailable' } : known
          ? { kind: 'resolved', value: !enabled ? 'Off'
            : config.authorizationLedgerCheck === 'legacy-session-skipped' ? 'New session required' : 'On' }
          : { kind: 'unknown' };
        if (reviewPolicyMode === null) state.source = { kind: 'unknown' };
        else if (reviewPolicyMode !== 'per-conv') state.source = { kind: 'bot' };
      }
      if (isTest || (settingsLocked && key !== 'main-task-card')) {
        state.saved = { kind: 'inherited', detail: inheritedNote || 'Base conversation settings' };
      }
      updateConfigurationNote(note, state);
    }
  };
  function applyConfigSections() {
    for (const s of configSectionRegistry) {
      const collapsed = s.key !== configOpenKey;
      s.chevron.textContent = collapsed ? '▸' : '▾';
      s.body.style.display = collapsed ? 'none' : '';
      s.section.classList.toggle('open', !collapsed);
    }
  }
  function makeConfigSection({ key, title, dirtyDot, children, footer, defaultOpen = false }) {
    const chevron = h('span', { class: 'config-chevron' }, '');
    const headerKids = [chevron, h('span', { class: 'config-section-title' }, title)];
    if (dirtyDot) headerKids.push(dirtyDot);
    const header = h('button', { class: 'config-section-header', type: 'button' }, ...headerKids);
    const scope = isTest ? 'session' : isChannelSettings || isChannelThread ? 'channel' : 'conversation';
    const scopeName = isTest ? tc.displayName || tc.id
      : scope === 'channel' ? [scopeConv.channelMetadata?.teamName, scopeConv.channelMetadata?.channelName].filter(Boolean).join(' / ') || scopeConv.displayName || scopeConv.id
        : scopeConv.displayName || scopeConv.id;
    const applies = key === 'message-processing' ? { when: ['next-message'], detail: 'Global admission policies take priority; see the effective-mode controls below.' }
      : key === 'model' || key === 'mcp' || key === 'channel-memory' || key === 'channel-workspace' || key === 'agent'
        ? { when: ['new-worker', 'reload-worker'], detail: 'Shared settings are inherited by their threads/sessions. Use only the scoped reload described below; this form does not inspect loaded worker tools.' }
        : { when: ['next-turn'], detail: 'Follow the control’s rules below. Loaded session tools are not checked here.' };
    const botSetting = { model: 'model', 'message-processing': 'processing', 'reply-review': 'message-checks',
      'main-task-card': 'trackers', 'channel-memory': 'auto-memory',
      'channel-workspace': 'workspace', 'cross-twin': 'fleet' }[key];
    const sharedSettingsHref = '#/conversations/' + encodeURIComponent(channelRootId || chatParentId || scopeConv.id);
    const note = key === 'teams-metadata' ? null : configurationNote({ scope, scopeName, compact: true,
      controllers: {
        channel: { label: 'Channel settings', href: sharedSettingsHref },
        conversation: { label: 'Chat settings', href: sharedSettingsHref },
        ...(botSetting ? { bot: { label: `Settings › ${SETTINGS_ENTRIES[botSetting].title}`,
          href: settingsHash({ setting: botSetting }) } } : {}),
      },
      live: ['message-processing', 'reply-review', 'main-task-card', 'channel-memory', 'channel-workspace', 'skill', 'cross-twin'].includes(key),
      applies: { ...applies, sharedChat: !!personalRootId || !!chatParentId },
      source: { kind: scope === 'session' ? tc.base?.kind === 'channel' ? 'channel' : 'conversation' : scope,
        detail: settingsLocked ? inheritedNote : undefined },
      ...conversationSettingState(key, isTest ? tc.base ?? {} : conv) });
    if (note) configNotes.set(key, note);
    refreshConfigNotes();
    const bodyKids = [note, ...children].filter(Boolean);
    if (footer) bodyKids.push(footer);
    const body = h('div', { class: 'config-section-body' }, ...bodyKids);
    const section = h('div', { class: 'config-section' }, header, body);
    // First section flagged defaultOpen wins when nothing was persisted yet.
    if (configOpenKey === null && defaultOpen) configOpenKey = key;
    configSectionRegistry.push({ key, chevron, body, section });
    header.addEventListener('click', () => {
      // Accordion toggle: clicking the open section closes it; clicking any
      // other section opens it and collapses the rest.
      configOpenKey = (configOpenKey === key) ? '' : key;
      localStorage.setItem(configOpenStorageKey, configOpenKey);
      applyConfigSections();
      refreshConfigNotes();
    });
    return section;
  }

  // ----- Per-chat / per-channel Model override (schema v109)
  const modelBase = isTest ? (tc.base ?? {}) : conv;
  let savedModel = modelBase.model ?? null;
  let savedEffort = modelBase.reasoningEffort ?? null;
  let savedTier = modelBase.contextTier ?? null;
  let draftEffort = savedEffort;
  let draftTier = savedTier;
  let modelSaving = false;
  let modelClearedNotice = '';
  const convModelInput = h('input', {
    id: `conv-model-${isTest ? 't' : 'p'}`,
    type: 'text',
    class: 'sc-input mono',
    'aria-label': 'Model override for this chat or channel',
    placeholder: 'Inherit main model default',
    ...(settingsLocked ? { disabled: '' } : {}),
  });
  convModelInput.value = savedModel ?? '';
  const convTierSelect = h('select', {
    id: `conv-tier-${isTest ? 't' : 'p'}`,
    class: 'sc-input',
    'aria-label': 'Context tier override for this chat or channel',
    ...(settingsLocked ? { disabled: '' } : {}),
  });
  const convEffortSelect = h('select', {
    id: `conv-effort-${isTest ? 't' : 'p'}`,
    class: 'sc-input',
    'aria-label': 'Thinking effort override for this chat or channel',
    ...(settingsLocked ? { disabled: '' } : {}),
  });
  const convModelHint = h('div', { class: 'small muted', role: 'status' }, '');
  const modelDirtyDot = h('span', { class: 'small muted' }, '');
  const modelSaveBtn = h('button', { class: 'ghost small', disabled: '' }, 'Save');
  const modelSaveRestartBtn = h('button', { class: 'primary small', disabled: '' }, saveRestartLabel());
  const modelUseDefaultBtn = h('button', {
    type: 'button',
    class: 'ghost small',
    ...(settingsLocked ? { disabled: '' } : {}),
    onclick: () => {
      convModelInput.value = '';
      convModelInput.dispatchEvent(new Event('change', { bubbles: true }));
    },
  }, 'Use default');

  const convModelCatalog = createModelCatalogLoader(
    () => get('/api/twin/copilot-models'),
    () => renderModelControls(),
    FALLBACK_COPILOT_MODELS,
  );
  const draftModelValue = () => convModelInput.value.trim() || null;
  const hasExplicitModel = () => draftModelValue() !== null;
  const effectiveModelId = () => draftModelValue() ?? botMainDefaults?.model ?? modelBase.effectiveModel ?? null;
  const selectedConvModel = () => selectModelCapabilities(
    convModelCatalog.models, effectiveModelId(), convModelCatalog.source,
  );
  const isModelDirty = () => !settingsLocked && (
    draftModelValue() !== savedModel
    || draftEffort !== savedEffort
    || draftTier !== savedTier
  );
  function modelEmptyLabel(key, model) {
    if (key === 'reasoningEffort' && model && convModelCatalog.source === 'live' && !model.reasoningEfforts.length) {
      return '— model default only (fixed)';
    }
    if (hasExplicitModel()) {
      if (key === 'reasoningEffort' && model?.defaultReasoningEffort) {
        return `— model default (${model.defaultReasoningEffort})`;
      }
      return '— model default';
    }
    if (!botMainDefaults) return '— inherit bot default';
    const inherited = key === 'contextTier'
      ? (botMainDefaults.contextTier ?? 'sdk default')
      : (botMainDefaults.reasoningEffort ?? 'model default');
    return `— inherit bot default (${inherited})`;
  }
  function syncSelectOptions(selectEl, key, currentValue) {
    const model = selectedConvModel();
    const opts = modelSettingOptions(model, key, currentValue, modelEmptyLabel(key, model));
    selectEl.replaceChildren(...opts.map(([value, label, disabled]) => {
      const opt = document.createElement('option');
      opt.value = value;
      opt.textContent = label;
      if (disabled && convModelCatalog.source === 'live') opt.disabled = true;
      return opt;
    }));
    selectEl.value = currentValue || '';
  }
  function renderModelControls() {
    const effId = effectiveModelId();
    const model = selectedConvModel();
    const explicitModel = hasExplicitModel();
    const routerManaged = isFusionModel(effId);
    const effortUnsupported = !!model && convModelCatalog.source === 'live' && !model.reasoningEfforts.length;
    const botModelLabel = botMainDefaults?.model ? `Default: ${botMainDefaults.model}` : 'Inherit main model default';
    convModelInput.placeholder = botModelLabel;
    const currentTier = routerManaged ? '' : (draftTier ?? '');
    const currentEffort = routerManaged ? '' : (draftEffort ?? '');
    syncSelectOptions(convTierSelect, 'contextTier', currentTier);
    syncSelectOptions(convEffortSelect, 'reasoningEffort', currentEffort);
    convModelInput.disabled = settingsLocked || modelSaving;
    modelUseDefaultBtn.disabled = settingsLocked || modelSaving || !explicitModel;
    convTierSelect.disabled = settingsLocked || modelSaving || routerManaged;
    convEffortSelect.disabled = settingsLocked || modelSaving || routerManaged || (effortUnsupported && !currentEffort);
    modelDirtyDot.textContent = isModelDirty() ? '● unsaved' : '';
    modelSaveBtn.disabled = !isModelDirty() || modelSaving;
    modelSaveRestartBtn.disabled = settingsLocked || modelSaving;
    const scopeWord = isChannelSettings || isChannelThread ? 'channel' : 'chat';
    if (routerManaged) {
      convModelHint.textContent = 'Fusion sets context tier and thinking effort automatically.';
    } else if (modelClearedNotice) {
      convModelHint.textContent = modelClearedNotice;
    } else if (convModelCatalog.error) {
      convModelHint.textContent = `Using built-in model list: ${convModelCatalog.error.message}`;
    } else if (explicitModel) {
      const botModel = botMainDefaults?.model;
      convModelHint.textContent = botModel && botModel !== effId
        ? `Using ${scopeWord} model ${effId}. Context tier and thinking effort use ${effId}’s defaults unless chosen here (not inherited from bot default ${botModel}).`
        : `Using ${scopeWord} model ${effId}. Context tier and thinking effort use ${effId}’s defaults unless chosen here.`;
    } else if (botMainDefaults) {
      const defModel = botMainDefaults.model ?? 'Copilot default';
      const defEffort = botMainDefaults.reasoningEffort ?? 'model default';
      const defTier = botMainDefaults.contextTier ?? 'sdk default';
      convModelHint.textContent = `Inheriting bot default: ${defModel} (effort: ${defEffort}, tier: ${defTier}).`;
    }
    const savedEffectiveModel = savedModel ?? botMainDefaults?.model ?? modelBase.effectiveModel ?? null;
    configExtraStates.set('model', {
      effective: { kind: 'resolved', value: savedEffectiveModel ?? 'Copilot default' },
    });
    refreshConfigNotes();
  }
  function handleConvModelChange() {
    modelClearedNotice = '';
    const effId = effectiveModelId();
    if (isFusionModel(effId)) {
      draftTier = null;
      draftEffort = null;
    } else if (convModelCatalog.source === 'live') {
      const currentOverrides = {};
      if (draftEffort) currentOverrides.reasoningEffort = draftEffort;
      if (draftTier) currentOverrides.contextTier = draftTier;
      const reconciled = reconcileModelOverrides(currentOverrides, selectedConvModel());
      if (reconciled.cleared.length) {
        for (const item of reconciled.cleared) {
          if (item.key === 'reasoningEffort') draftEffort = null;
          if (item.key === 'contextTier') draftTier = null;
        }
        const labels = { reasoningEffort: 'Thinking effort', contextTier: 'Context tier' };
        modelClearedNotice = `Cleared unsupported overrides for ${effId}: `
          + reconciled.cleared.map(({ key, value }) => `${labels[key] || key} (${value})`).join(', ');
      }
    }
    renderModelControls();
  }
  convModelInput.addEventListener('input', () => { modelClearedNotice = ''; renderModelControls(); });
  convModelInput.addEventListener('change', handleConvModelChange);
  convTierSelect.addEventListener('change', () => {
    draftTier = convTierSelect.value || null;
    modelClearedNotice = '';
    renderModelControls();
  });
  convEffortSelect.addEventListener('change', () => {
    draftEffort = convEffortSelect.value || null;
    modelClearedNotice = '';
    renderModelControls();
  });

  async function saveModelSelection(restart) {
    if (modelSaving || (!isModelDirty() && !restart)) return;
    modelSaving = true;
    renderModelControls();
    try {
      if (isModelDirty()) {
        const effId = effectiveModelId();
        const payload = {
          model: draftModelValue(),
          reasoningEffort: isFusionModel(effId) ? null : draftEffort,
          contextTier: isFusionModel(effId) ? null : draftTier,
        };
        const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, payload);
        conv.model = updated.model;
        conv.reasoningEffort = updated.reasoningEffort;
        conv.contextTier = updated.contextTier;
        conv.effectiveModel = updated.effectiveModel;
        conv.effectiveReasoningEffort = updated.effectiveReasoningEffort;
        conv.effectiveContextTier = updated.effectiveContextTier;
        savedModel = updated.model ?? null;
        savedEffort = updated.reasoningEffort ?? null;
        savedTier = updated.contextTier ?? null;
        draftEffort = savedEffort;
        draftTier = savedTier;
        convModelInput.value = savedModel ?? '';
        modelClearedNotice = '';
      }
      renderModelControls();
      showToast(restart
        ? `Model settings saved; ${restartOutcome(await restartActiveBranch(true))}`
        : 'Model settings saved. Restart existing sessions to switch.');
    } catch (err) {
      showToast(err.message, { error: true });
    } finally {
      modelSaving = false;
      renderModelControls();
    }
  }
  modelSaveBtn.onclick = () => void saveModelSelection(false);
  modelSaveRestartBtn.onclick = () => void saveModelSelection(true);

  const convModelPickerTag = settingsLocked ? null : buildModelPickerTag(convModelInput, convModelCatalog);
  const modelBlock = makeConfigSection({
    key: 'model',
    title: SETTING_LABELS.model,
    dirtyDot: modelDirtyDot,
    children: [
      h('p', { class: 'small muted' }, 'Override the AI model, context tier, or thinking effort for this chat or channel. Leave Model blank to inherit the bot default; setting a model uses that model’s own defaults for unset tier and effort.'),
      h('label', { class: 'allowlist-use-all', for: convModelInput.id },
        h('span', {}, 'Model'),
        h('span', { class: 'sc-input-row' }, convModelInput, convModelPickerTag, settingsLocked ? null : modelUseDefaultBtn),
      ),
      h('label', { class: 'allowlist-use-all', for: convTierSelect.id }, h('span', {}, 'Context tier'), convTierSelect),
      h('label', { class: 'allowlist-use-all', for: convEffortSelect.id }, h('span', {}, 'Thinking effort'), convEffortSelect),
      convModelHint,
    ],
    footer: settingsLocked ? null : h('div', { class: 'config-section-footer' },
      modelSaveBtn, modelSaveRestartBtn),
  });
  registerUnsavedForm(modelBlock, isModelDirty);
  // Populate initial selections and load catalog + bot defaults.
  syncSelectOptions(convTierSelect, 'contextTier', savedTier ?? '');
  syncSelectOptions(convEffortSelect, 'reasoningEffort', savedEffort ?? '');
  renderModelControls();
  void botMainDefaultsPromise.then(() => renderModelControls());
  void convModelCatalog.load();

  const agentSourceId = isTest ? (tc.base?.id ?? conv.id) : conv.id;
  const agentSelect = h('select', {
    id: `copilot-agent-${isTest ? 't' : 'p'}`,
    'aria-label': 'Copilot agent for this chat or channel',
    disabled: '',
  });
  const agentStatus = h('div', { class: 'small muted', role: 'status' }, 'Loading available agents…');
  const agentToolsNotice = h('div', { id: `${agentSelect.id}-tools`, class: 'small muted', role: 'status' });
  agentSelect.setAttribute('aria-describedby', agentToolsNotice.id);
  const sessionAgentToolsNotice = h('div', { id: `${agentSelect.id}-session-tools`, class: 'small muted', role: 'status' });
  let agentCatalog = null;
  let agentConfigLoaded = false;
  let agentSaving = false;
  function updateAgentToolsNotices() {
    const render = (notice, name) => {
      const setting = agentCatalog?.agents?.find(a => a.name === name)?.toolsSetting;
      notice.textContent = setting === 'restricted'
          ? 'This agent’s tools setting can hide Twin-provided tools. Allow Twin-provided tools in the agent’s tools setting to keep them available.'
          : '';
    };
    render(agentToolsNotice, agentSelect.value || agentCatalog?.defaultName);
    // Session inheritance uses the saved channel selection, not an unsaved dropdown edit.
    render(sessionAgentToolsNotice, sessionAgentSelect?.value === '@inherit' ? agentCatalog?.name
      : sessionAgentSelect?.value.startsWith('agent:') ? sessionAgentSelect.value.slice(6) : null);
  }
  const agentDirtyDot = h('span', { class: 'small muted' }, '');
  const agentSaveBtn = h('button', { class: 'ghost small', disabled: '' }, 'Save');
  const agentSaveRestartBtn = h('button', { class: 'primary small', disabled: '' }, saveRestartLabel());
  let configuredAgentName = conv.agentName ?? null;
  const currentAgentName = () => isTest ? (tc.base?.agentName ?? null) : configuredAgentName;
  const sessionAgentSelect = isChannelThread && !isTest
    ? h('select', { 'aria-label': 'Copilot agent for this channel session',
      'aria-describedby': sessionAgentToolsNotice.id, disabled: '' }) : null;
  const sessionAgentSaveBtn = sessionAgentSelect
    ? h('button', { class: 'primary small', disabled: '' }, 'Apply to session') : null;
  const sessionAgentStatus = sessionAgentSelect
    ? h('p', { class: 'small muted', role: 'status' })
    : null;
  const sessionAgentNote = sessionAgentSelect ? configurationNote({
    scope: 'session', scopeName: conv.displayName || conv.id, compact: true,
    applies: { when: ['live', 'next-turn'], detail: 'Only this thread’s Copilot session. A live switch is reported only when confirmed; otherwise the saved choice applies on the next turn.' },
  }) : null;
  function refreshSessionAgentNote(running = { kind: 'not-checked' }) {
    if (!sessionAgentNote) return;
    updateConfigurationNote(sessionAgentNote, {
      saved: conv.sessionAgentName === undefined ? { kind: 'unknown' }
        : conv.sessionAgentName === null ? { kind: 'inherited', detail: 'Channel agent' }
          : { kind: 'explicit', value: conv.sessionAgentName || 'No custom agent' },
      effective: conv.effectiveAgentName === undefined ? { kind: 'unknown' }
        : { kind: 'resolved', value: conv.effectiveAgentName ?? 'Default Copilot agent' },
      source: { kind: conv.sessionAgentName == null ? 'channel' : 'session' },
      running,
    });
  }
  refreshSessionAgentNote();
  const sessionValue = () => conv.sessionAgentName == null ? '@inherit'
    : conv.sessionAgentName === '' ? '@none' : `agent:${conv.sessionAgentName}`;
  if (sessionAgentSelect) {
    sessionAgentSelect.addEventListener('change', () => {
      sessionAgentSaveBtn.disabled = sessionAgentSelect.value === sessionValue();
      updateAgentToolsNotices();
    });
    sessionAgentSaveBtn.onclick = async () => {
      const value = sessionAgentSelect.value === '@inherit' ? null
        : sessionAgentSelect.value === '@none' ? '' : sessionAgentSelect.value.slice(6);
      sessionAgentSaveBtn.disabled = true;
      try {
        const result = await put(`/api/twin/conversations/${encodeURIComponent(conv.id)}/session-agent`, { agentName: value });
        conv.sessionAgentName = result.agentName;
        conv.effectiveAgentName = result.effectiveAgentName;
        refreshSessionAgentNote(result.appliedLive
          ? { kind: 'observed', target: conv.displayName || conv.id, value: result.effectiveAgentName ?? 'Default Copilot agent' }
          : { kind: 'not-checked', detail: 'The service did not confirm live application; saved for the next turn' });
        sessionAgentStatus.textContent = result.appliedLive
          ? 'Switched for this thread. The channel default and other threads are unchanged.'
          : 'Saved for this thread’s next reply; not confirmed yet. The channel default and other threads are unchanged.';
        showToast(result.appliedLive ? 'Copilot agent switched for this thread' : 'Copilot agent saved for this thread’s next reply');
      } catch (err) {
        sessionAgentSaveBtn.disabled = false;
        showToast(err.message, { error: true });
      }
    };
  }
  const agentDirty = () => !settingsLocked && (agentSelect.value || null) !== currentAgentName();
  function updateAgentButtons() {
    agentDirtyDot.textContent = agentDirty() ? '● unsaved' : '';
    agentSelect.disabled = settingsLocked || !agentConfigLoaded || agentSaving;
    agentSaveBtn.disabled = !agentDirty() || !agentConfigLoaded || agentSaving;
    agentSaveRestartBtn.disabled = settingsLocked || !agentConfigLoaded || agentSaving;
    updateAgentToolsNotices();
    refreshConfigNotes();
  }
  agentSelect.addEventListener('change', updateAgentButtons);
  refreshAgentCatalog = async () => {
    const draftAgent = agentConfigLoaded && agentDirty() ? agentSelect.value : null;
    const draftSessionAgent = sessionAgentSelect && !sessionAgentSelect.disabled
      && sessionAgentSelect.value !== sessionValue() ? sessionAgentSelect.value : null;
    agentConfigLoaded = false;
    updateAgentButtons();
    agentSelect.disabled = true;
    try {
      const catalog = await get(`/api/twin/conversations/${encodeURIComponent(agentSourceId)}/agents`);
      agentCatalog = catalog;
      configuredAgentName = catalog.configuredName;
      refreshConfigNotes();
      refreshSessionAgentNote();
      const chosen = draftAgent ?? currentAgentName() ?? '';
      agentSelect.replaceChildren(
        h('option', { value: '' }, catalog.defaultName
          ? `Inherit local channel default (${catalog.defaultName})` : 'Default Copilot agent'),
        ...(catalog.agents ?? []).map((a) => h('option', { value: a.name }, `${a.name} (${a.source})`)),
        ...(chosen && !(catalog.agents ?? []).some((a) => a.name === chosen)
          ? [new Option(`${chosen} (unavailable in this workspace)`, chosen)]
          : []),
      );
      agentSelect.value = chosen;
      if (sessionAgentSelect) {
        const sessionChoice = draftSessionAgent ?? sessionValue();
        sessionAgentSelect.replaceChildren(
          h('option', { value: '@inherit' }, `Inherit channel (${catalog.name ?? 'Default Copilot agent'})`),
          h('option', { value: '@none' }, 'No custom agent (default Copilot)'),
          ...(catalog.agents ?? []).map((a) => h('option', { value: `agent:${a.name}` }, `${a.name} (${a.source})`)),
          ...(sessionChoice.startsWith('agent:')
            && !(catalog.agents ?? []).some((a) => `agent:${a.name}` === sessionChoice)
            ? [new Option(`${sessionChoice.slice(6)} (unavailable)`, sessionChoice)]: []),
        );
        sessionAgentSelect.value = sessionChoice;
        sessionAgentSelect.disabled = false;
      }
      agentStatus.textContent = '';
      agentConfigLoaded = true;
      agentSelect.disabled = settingsLocked;
      updateAgentButtons();
    } catch (err) {
      agentStatus.textContent = `Could not load Copilot agents: ${err.message}`;
      showToast(err.message, { error: true });
    }
  };
  async function saveAgentSelection(restart) {
    if (agentSaving || !agentConfigLoaded || (!agentDirty() && !restart)) return;
    agentSaving = true;
    updateAgentButtons();
    try {
      if (agentDirty()) {
        const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
          agentName: agentSelect.value || null,
        });
        conv.agentName = updated.agentName;
        conv.effectiveAgentName = updated.effectiveAgentName;
        configuredAgentName = agentSelect.value || null;
      }
      updateAgentButtons();
      showToast(restart ? `Copilot agent saved; ${restartOutcome(await restartActiveBranch(true))}` : 'Copilot agent saved. Restart existing sessions to switch.');
    } catch (err) { showToast(err.message, { error: true }); }
    finally { agentSaving = false; updateAgentButtons(); }
  }
  agentSaveBtn.onclick = () => void saveAgentSelection(false);
  agentSaveRestartBtn.onclick = () => void saveAgentSelection(true);
  const agentBlock = makeConfigSection({
    key: 'agent',
    title: SETTING_LABELS.agent,
    defaultOpen: true,
    dirtyDot: agentDirtyDot,
    children: [
      h('p', { class: 'small muted' }, 'Choose a predefined Copilot agent. Existing sessions switch after a restart.'),
      h('label', { class: 'allowlist-use-all', for: agentSelect.id }, h('span', {}, 'Copilot agent'), agentSelect),
      agentToolsNotice,
      agentStatus,
      ...(sessionAgentSelect ? [
        h('label', { class: 'allowlist-use-all' }, h('span', {}, 'Session agent'), sessionAgentSelect),
        sessionAgentToolsNotice,
        sessionAgentNote,
        sessionAgentStatus,
        sessionAgentSaveBtn,
      ] : []),
    ],
    footer: settingsLocked ? null : h('div', { class: 'config-section-footer' },
      agentSaveBtn, agentSaveRestartBtn),
  });
  registerUnsavedForm(agentBlock, () => (agentConfigLoaded && agentDirty())
    || (sessionAgentSelect && !sessionAgentSelect.disabled && sessionAgentSelect.value !== sessionValue()));
  void refreshAgentCatalog();

  // Message admission is read fresh for each inbound message. Changing it does
  // not reset the Copilot session and does not require a worker restart.
  const inheritedProcessingMode = isTest
    ? (tc.base?.messageProcessingMode ?? 'steering')
    : null;
  let processingMode = inheritedProcessingMode ?? conv.messageProcessingMode ?? 'steering';
  let effectiveProcessingMode = processingMode;
  let globalProcessingMode = 'per-conv';
  let processingModeGloballyOverridden = false;
  let processingPolicyKnown = false;
  let processingPolicyError = '';
  const processingModeSelect = h('select', {
    id: `message-processing-mode-${isTest ? 't' : 'p'}`,
    ...(settingsLocked ? { disabled: '' } : {}),
  },
    h('option', { value: 'sequential' }, 'Sequential'),
    h('option', { value: 'steering' }, 'Steering'),
  );
  processingModeSelect.value = processingMode;
  const processingStatus = h('div', { class: 'small muted', style: 'margin-top:6px;line-height:1.5' });
  const processingOverrideNote = h('div', { class: 'small', style: 'margin-top:4px;color:var(--bot);display:none' }, '');
  (async () => {
    try {
      const global = await get('/api/twin/message-processing/status');
      if (!['per-conv', 'sequential', 'steering', 'steering-open', 'steering-guarded'].includes(global?.mode)) {
        throw new Error('Global admission policy was not reported');
      }
      processingPolicyKnown = true;
      if (global.mode !== 'per-conv') {
        globalProcessingMode = global.mode;
        processingModeGloballyOverridden = true;
        effectiveProcessingMode = global.mode === 'steering-open' || global.mode === 'steering-guarded'
          ? 'steering' : global.mode;
        processingModeSelect.disabled = true;
        processingOverrideNote.style.display = '';
        processingOverrideNote.replaceChildren('Bot settings override this choice; your saved choice is kept. ',
          h('a', { href: settingsHash({ setting: 'processing' }) }, 'Change bot settings'));
        renderProcessingStatus();
        updateSteeringProfileVisibility();
      }
      refreshConfigNotes();
    } catch (err) {
      processingPolicyKnown = false;
      processingPolicyError = err.message;
      processingModeSelect.disabled = true;
      steeringProfileSelect.disabled = true;
      refreshConfigNotes();
    }
  })();
  const inheritedSteeringProfile = isTest
    ? (tc.base?.steeringProfile ?? 'guarded')
    : null;
  let steeringProfile = inheritedSteeringProfile ?? conv.steeringProfile ?? 'guarded';
  const steeringProfileSelect = h('select', {
    id: `steering-profile-${isTest ? 't' : 'p'}`,
    ...(settingsLocked ? { disabled: '' } : {}),
  },
    h('option', { value: 'open' }, 'Open'),
    h('option', { value: 'guarded' }, 'Guarded'),
  );
  steeringProfileSelect.value = steeringProfile;
  const steeringProfileStatus = h('div', { class: 'small muted', style: 'margin-top:6px;line-height:1.5' });
  function renderSteeringProfileStatus() {
    steeringProfileStatus.textContent = steeringProfile === 'guarded'
      ? 'Only the original requester or the owner can add messages to the active reply. Send exactly `/stop` to stop.'
      : 'Any eligible user message joins the active Copilot turn immediately.';
  }
  const steeringProfileBlock = h('div', {},
    h('label', { class: 'allowlist-use-all', for: steeringProfileSelect.id },
      h('span', {}, 'Steering profile'),
      steeringProfileSelect,
    ),
    steeringProfileStatus,
  );
  function updateSteeringProfileVisibility() {
    steeringProfileBlock.style.display = effectiveProcessingMode === 'steering'
      && globalProcessingMode !== 'steering-open' && globalProcessingMode !== 'steering-guarded' ? '' : 'none';
  }
  function renderProcessingStatus() {
    processingStatus.textContent = effectiveProcessingMode === 'steering'
      ? globalProcessingMode === 'steering-guarded'
        ? 'Only the requester or owner can add messages to the active reply.'
        : globalProcessingMode === 'steering-open'
          ? 'Any eligible user can add messages to the active reply.'
          : 'Adds user messages to the active reply; scheduled tasks and sub-agent updates still wait.'
      : 'Queues each message for a separate reply.';
    refreshConfigNotes();
  }
  steeringProfileSelect.addEventListener('change', async () => {
    const previous = steeringProfile;
    const next = steeringProfileSelect.value;
    if (settingsLocked || (next !== 'open' && next !== 'guarded')) return;
    steeringProfileSelect.disabled = true;
    try {
      const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
        steeringProfile: next,
      });
      steeringProfile = updated.steeringProfile;
      conv.steeringProfile = steeringProfile;
      steeringProfileSelect.value = steeringProfile;
      renderSteeringProfileStatus();
      renderProcessingStatus();
      showToast(`steering profile set to ${steeringProfile}`);
    } catch (err) {
      steeringProfile = previous;
      steeringProfileSelect.value = previous;
      showToast(`failed: ${err.message}`, { error: true });
    } finally {
      steeringProfileSelect.disabled = settingsLocked;
    }
  });
  processingModeSelect.addEventListener('change', async () => {
    const previous = processingMode;
    const next = processingModeSelect.value;
    if (settingsLocked || (next !== 'sequential' && next !== 'steering')) return;
    processingModeSelect.disabled = true;
    try {
      const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
        messageProcessingMode: next,
      });
      processingMode = updated.messageProcessingMode;
      effectiveProcessingMode = processingMode;
      conv.messageProcessingMode = processingMode;
      processingModeSelect.value = processingMode;
      renderProcessingStatus();
      updateSteeringProfileVisibility();
      showToast(`${SETTING_LABELS.processing} saved.`);
    } catch (err) {
      processingMode = previous;
      effectiveProcessingMode = previous;
      processingModeSelect.value = previous;
      showToast(`failed: ${err.message}`, { error: true });
    } finally {
      processingModeSelect.disabled = settingsLocked || processingModeGloballyOverridden;
    }
  });
  renderProcessingStatus();
  renderSteeringProfileStatus();
  updateSteeringProfileVisibility();
  const raiToggle = h('input', {
    id: 'conversation-outbound-rai', type: 'checkbox', checked: !!conv.outboundRaiEnabled,
    disabled: settingsLocked || reviewPolicyMode !== 'per-conv',
  });
  raiToggle.addEventListener('change', async () => {
    const previous = !!conv.outboundRaiEnabled;
    const next = raiToggle.checked;
    raiToggle.disabled = true;
    try {
      if (next && !await confirmDialog('Approve the configured outbound review inputs and additional Copilot costs with this business session’s actual model?')) {
        raiToggle.checked = previous;
        return;
      }
      const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
        outboundRaiEnabled: next, acknowledgeProcessingAndCost: next,
      });
      conv.outboundRaiEnabled = updated.outboundRaiEnabled;
      raiToggle.checked = !!updated.outboundRaiEnabled;
      refreshConfigNotes();
      showToast(`${SETTING_LABELS.review} saved.`);
    } catch (err) {
      raiToggle.checked = previous;
      showToast(`failed: ${err.message}`, { error: true });
    } finally { raiToggle.disabled = settingsLocked || reviewPolicyMode !== 'per-conv'; }
  });
  const processingModeBlock = makeConfigSection({
    key: 'message-processing',
    title: SETTING_LABELS.processing,
    defaultOpen: true,
    children: [
      processingOverrideNote,
      h('label', { class: 'allowlist-use-all', for: processingModeSelect.id },
        h('span', {}, 'Mode'),
        processingModeSelect,
      ),
      processingStatus,
      steeringProfileBlock,
    ],
  });
  const reviewPolicyNote = h('p', { class: 'small muted', role: 'status' }, 'Loading bot settings...');
  const reviewScopeHint = h('p', { class: 'small muted' },
    'Applies only when ', h('a', { href: settingsHash({ setting: 'message-checks' }) }, `Settings › ${SETTING_LABELS.review}`),
    ` is set to ${SETTING_LABELS.perChat}. Messages sent to the owner’s verified 1:1 chat skip review.`);
  const replyReviewBlock = makeConfigSection({
    key: 'reply-review',
    title: SETTING_LABELS.review,
    children: [
      reviewPolicyNote,
      h('label', { for: raiToggle.id }, raiToggle, ` ${SETTING_LABELS.review}`),
      ...(conv.authorizationLedgerCheck === 'legacy-session-skipped' ? [h('p', { role: 'status', class: 'small muted' },
        'This session is not eligible for review. Start a new session after enabling review.')] : []),
      reviewScopeHint,
    ],
  });
  (async () => {
    try {
      const { config } = await get('/api/twin/message-checks/status');
      if (!['on', 'off', 'per-conv'].includes(config?.mode)) throw new Error('Reply review policy was not reported');
      reviewPolicyMode = config.mode;
      raiToggle.disabled = settingsLocked || config.mode !== 'per-conv';
      reviewPolicyNote.textContent = config.mode === 'per-conv' ? '' : 'Bot settings override this choice; your saved choice is kept.';
      if (config.mode !== 'per-conv') reviewScopeHint.textContent = 'Messages sent to the owner’s verified 1:1 chat skip review.';
    } catch (error) {
      reviewPolicyError = error.message;
      reviewPolicyNote.textContent = '';
      raiToggle.disabled = true;
    }
    refreshConfigNotes();
  })();

  // Dispatch permissions are read live; the worker's prompt roster is a snapshot.
  const allowlistSaveBtn = !settingsLocked ? h('button', { class: 'ghost small', disabled: 'disabled', onclick: async () => {
    allowlistSaving = true; refreshAllowlistButtons();
    try { await saveAllowlist(); showToast('Twin sub-agents saved. Restart existing sessions to update the list Copilot sees.'); }
    catch (err) { showToast(err.message, { error: true }); }
    finally { allowlistSaving = false; refreshAllowlistButtons(); }
  }, title: 'Save without interrupting existing sessions.' }, 'Save') : null;
  const allowlistSaveRestartBtn = !settingsLocked ? h('button', { class: 'primary small', disabled: 'disabled', onclick: async () => {
    allowlistSaving = true; refreshAllowlistButtons();
    try { await saveAllowlist(); showToast(`Twin sub-agents saved; ${restartOutcome(await restartActiveBranch(true))}`); }
    catch (err) { showToast(err.message, { error: true }); }
    finally { allowlistSaving = false; refreshAllowlistButtons(); }
  }, title: 'Save, then restart existing sessions to update their sub-agent list.' }, saveRestartLabel()) : null;
  function refreshAllowlistButtons() {
    const dirty = isAllowlistDirty();
    if (allowlistSaveBtn) allowlistSaveBtn.disabled = !dirty || allowlistSaving;
    if (allowlistSaveRestartBtn) allowlistSaveRestartBtn.disabled = allowlistInitialKey === null || allowlistSaving;
  }

  // ----- Built-in MCP servers (per-chat toggle; since schema v16) -----------
  // Curated MCP servers shipped in the bundle (config/builtin-mcp-servers.json).
  // The per-conv `enabledBuiltinMcp` array (registry ids) is the source of
  // truth; null/[] both mean "none enabled". New chats snapshot the bot default.
  // At worker spawn
  // Twin merges the enabled built-ins with the user's global MCP config
  // (user-global wins on a name collision). Test branches inherit the
  // production branch's selection read-only. Mirrors the allowlist UI above.
  const inheritedMcp = isTest ? (tc.base?.enabledBuiltinMcp ?? null) : null;
  const initialMcpFromConv = isTest ? inheritedMcp : (conv.enabledBuiltinMcp ?? null);
  let mcpSelected = new Set(initialMcpFromConv ?? []);
  let mcpAllServers = [];
  let mcpInitialKey = null;
  let mcpSaving = false;

  function mcpAsCurrentValue() {
    return Array.from(mcpSelected).sort();
  }
  function mcpKey(value) {
    return JSON.stringify([...value].sort());
  }
  const isMcpDirty = () => !settingsLocked && mcpInitialKey !== null
    && mcpKey(mcpAsCurrentValue()) !== mcpInitialKey;

  const mcpBody = h('div', { class: 'allowlist-checkboxes' });
  mcpBody.appendChild(h('div', { class: 'small muted' }, 'Loading built-in MCP servers…'));
  const mcpDirtyDot = h('span', { class: 'small muted', style: 'margin-left:6px' }, '');
  function refreshMcpDirty() {
    mcpDirtyDot.textContent = isMcpDirty() ? '● unsaved' : '';
    refreshConfigNotes();
  }

  function renderMcpCheckboxes() {
    mcpBody.innerHTML = '';
    if (mcpAllServers.length === 0) {
      mcpBody.appendChild(h('div', { class: 'small muted' }, 'No built-in MCP servers shipped.'));
      return;
    }
    for (const s of mcpAllServers) {
      const id = `mcp-${s.id}-${isTest ? 't' : 'p'}`;
      const checked = mcpSelected.has(s.id);
      const cb = h('input', {
        type: 'checkbox',
        id,
        ...(checked ? { checked: '' } : {}),
        ...(settingsLocked ? { disabled: '' } : {}),
      });
      cb.addEventListener('change', () => {
        if (cb.checked) mcpSelected.add(s.id);
        else mcpSelected.delete(s.id);
        refreshMcpDirty();
        refreshMcpButtons();
      });
      mcpBody.appendChild(h('label', { class: 'allowlist-row mcp-row', for: id, title: s.description || '' },
        cb,
        h('span', { class: 'allowlist-slug mcp-name' }, s.displayName || s.id),
        h('span', { class: 'small muted mcp-desc' }, s.description || ''),
      ));
    }
  }

  (async () => {
    try {
      const reg = await get('/api/twin/builtin-mcp');
      mcpAllServers = (reg && reg.servers) || [];
      // Prune stale ids that no longer resolve to a shipped server.
      const knownIds = new Set(mcpAllServers.map((s) => s.id));
      for (const id of [...mcpSelected]) {
        if (!knownIds.has(id)) mcpSelected.delete(id);
      }
      mcpInitialKey = mcpKey(mcpAsCurrentValue());
      renderMcpCheckboxes();
      refreshMcpButtons();
    } catch (err) {
      mcpBody.innerHTML = '';
      const msg = err && err.message ? err.message : String(err);
      const friendly = /failed to fetch|network|networkerror/i.test(msg)
        ? 'Could not reach twin-main. Is the service running on 7321?'
        : `Failed to load built-in MCP list: ${msg}`;
      mcpBody.appendChild(h('div', { class: 'small', style: 'color:var(--danger)' }, friendly));
    }
  })();

  async function saveMcp() {
    if (!isMcpDirty()) return;
    const value = mcpAsCurrentValue();
    await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, { enabledBuiltinMcp: value });
    conv.enabledBuiltinMcp = value;
    mcpInitialKey = mcpKey(value);
    refreshMcpDirty();
    refreshMcpButtons();
  }

  // Per-section Save / Save & Restart for built-in MCP (production only).
  const mcpSaveBtn = !settingsLocked ? h('button', { class: 'ghost small', disabled: 'disabled', onclick: async () => {
    mcpSaving = true; refreshMcpButtons();
    try { await saveMcp(); showToast('MCP tools saved. Restart existing sessions to apply.'); }
    catch (err) { showToast(err.message, { error: true }); }
    finally { mcpSaving = false; refreshMcpButtons(); }
  }, title: 'Save the built-in MCP selection. Restart the worker to apply.' }, 'Save') : null;
  const mcpSaveRestartBtn = !settingsLocked ? h('button', { class: 'primary small', disabled: 'disabled', onclick: async () => {
    mcpSaving = true; refreshMcpButtons();
    try { await saveMcp(); showToast(`MCP tools saved; ${restartOutcome(await restartActiveBranch(true))}`); }
    catch (err) { showToast(err.message, { error: true }); }
    finally { mcpSaving = false; refreshMcpButtons(); }
  }, title: 'Save, then restart existing sessions to load the MCP tools.' }, saveRestartLabel()) : null;
  function refreshMcpButtons() {
    const dirty = isMcpDirty();
    if (mcpSaveBtn) mcpSaveBtn.disabled = !dirty || mcpSaving;
    if (mcpSaveRestartBtn) mcpSaveRestartBtn.disabled = mcpInitialKey === null || mcpSaving;
    mcpBody.querySelectorAll('input').forEach(input => { input.disabled = settingsLocked || mcpSaving; });
  }

  const mcpBlock = makeConfigSection({
    key: 'mcp',
    title: SETTING_LABELS.mcp,
    dirtyDot: mcpDirtyDot,
    defaultOpen: false,
    children: [
      h('p', { class: 'small muted' }, 'Choose MCP tools. Existing sessions get changes after a restart.'),
      mcpBody,
    ],
    footer: settingsLocked ? null : h('div', { class: 'config-section-footer' }, mcpSaveBtn, mcpSaveRestartBtn),
  });
  registerUnsavedForm(mcpBlock, isMcpDirty);

  const channelWorkspaceBlock = (conv.kind === 'channel' || isChannelThread || isChannelRoot) ? (() => {
    const base = isTest ? tc.base : conv;
    const selection = value => value == null ? 'default' : value ? 'on' : 'off';
    let initial = selection(base?.channelWorkspaceOverride);
    let restartPending = false;
    let saving = false;
    const toggle = h('select', {
      id: 'channel-workspace-mode',
      ...(settingsLocked ? { disabled: '' } : {}),
    }, h('option', { value: 'default' }, 'Follow bot setting'),
    h('option', { value: 'on' }, 'On'), h('option', { value: 'off' }, 'Off'));
    toggle.value = initial;
    const dirtyDot = h('span', { class: 'small muted', style: 'margin-left:6px' }, '');
    const isDirty = () => !settingsLocked && toggle.value !== initial;
    registerUnsavedForm(toggle, isDirty);
    async function saveWorkspace() {
      if (!isDirty()) return;
      const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
        channelWorkspaceEnabled: toggle.value === 'default' ? null : toggle.value === 'on',
      });
      initial = selection(updated.channelWorkspaceOverride);
      conv.channelWorkspaceEnabled = updated.channelWorkspaceEnabled;
      conv.channelWorkspaceOverride = updated.channelWorkspaceOverride;
      conv.workspaceMasterEnabled = updated.workspaceMasterEnabled;
      toggle.value = initial;
      restartPending = true;
      refreshButtons();
      refreshConfigNotes();
    }
    const saveBtn = settingsLocked ? null : h('button', {
      class: 'ghost small', disabled: '',
      onclick: async () => {
        saving = true; refreshButtons();
        try {
          await saveWorkspace();
          showToast(`${SETTING_LABELS.files} saved. Restart existing sessions to update their tools.`);
        } catch (err) { showToast(err.message, { error: true }); }
        finally { saving = false; refreshButtons(); }
      },
    }, 'Save');
    const restartBtn = settingsLocked ? null : h('button', {
      class: 'primary small',
      onclick: async () => {
        saving = true; refreshButtons();
        try {
          await saveWorkspace();
          const result = await restartActiveBranch(true);
          if (result) restartPending = false;
          refreshButtons();
          showToast(`${SETTING_LABELS.files} saved; ${restartOutcome(result)}`);
        } catch (err) { showToast(err.message, { error: true }); }
        finally { saving = false; refreshButtons(); }
      },
    }, saveRestartLabel());
    function refreshButtons() {
      dirtyDot.textContent = isDirty() ? '● unsaved' : restartPending ? 'Saved; restart pending' : '';
      workspaceNotice.textContent = base?.workspaceMasterEnabled === false
        ? 'Workspace is off in bot settings. This channel choice is kept.'
        : toggle.value === 'off' && initial !== 'off' ? 'Off blocks file access when saved; shared files are kept.' : '';
      toggle.disabled = settingsLocked || saving;
      if (saveBtn) saveBtn.disabled = !isDirty() || saving;
      if (restartBtn) restartBtn.disabled = saving;
    }
    const workspaceNotice = h('p', { class: 'small muted', role: 'status' });
    toggle.addEventListener('change', refreshButtons);
    refreshButtons();
    return makeConfigSection({
      key: 'channel-workspace', title: SETTING_LABELS.files, dirtyDot,
      children: [
        h('label', { class: 'small', for: 'channel-workspace-mode' }, 'This channel ', toggle),
        h('p', { class: 'small muted' }, 'Lets Copilot work with files in this channel’s shared SharePoint folder.'),
        workspaceNotice,
      ],
      footer: settingsLocked ? null : h('div', { class: 'config-section-footer' }, saveBtn, restartBtn),
    });
  })() : null;

  const channelMemoryBlock = (conv.kind === 'channel' || isChannelThread || isChannelRoot) ? (() => {
    const base = isTest ? tc.base : conv;
    const selection = value => value == null ? 'default' : value ? 'on' : 'off';
    let initial = selection(base?.channelMemoryOverride);
    let restartPending = false;
    let saving = false;
    const mode = h('select', {
      id: 'channel-memory-mode',
      ...(settingsLocked ? { disabled: '' } : {}),
    }, h('option', { value: 'default' }, 'Follow bot setting'),
    h('option', { value: 'on' }, 'On'), h('option', { value: 'off' }, 'Off'));
    mode.value = initial;
    registerUnsavedForm(mode, () => !settingsLocked && mode.value !== initial);
    const memoryDirtyDot = h('span', { class: 'small muted' });
    const effective = h('div', { class: 'small muted', role: 'status' });
    const renderMemoryNotice = () => {
      effective.textContent = mode.value === 'off' && initial !== 'off'
        ? 'Turning off preserves memory files and chat history.'
        : initial !== 'off' && base?.channelMemoryEnabled === false
        ? 'Auto memory is off in bot settings, so this channel can’t use it.'
        : restartPending ? 'Saved. Memory tools and guidance refresh at the next turn. No restart is necessary.' : '';
    };
    renderMemoryNotice();
    async function applyMemory(restart) {
      if (saving) return;
      saving = true;
      refreshMemoryButtons();
      try {
        if (mode.value !== initial) {
          const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, {
            channelMemoryEnabled: mode.value === 'default' ? null : mode.value === 'on',
          });
          initial = selection(updated.channelMemoryOverride);
          conv.channelMemoryEnabled = updated.channelMemoryEnabled;
          conv.channelMemoryOverride = updated.channelMemoryOverride;
          mode.value = initial;
          restartPending = true;
          refreshConfigNotes();
        }
        if (restart) {
          const result = await restartActiveBranch(true);
          if (result) restartPending = false;
          showToast(`${SETTING_LABELS.memory} saved; ${restartOutcome(result)}`);
        } else showToast(`${SETTING_LABELS.memory} saved without restarting sessions.`);
      } catch (err) { showToast(err.message, { error: true }); }
      finally {
        saving = false;
        refreshMemoryButtons();
        renderMemoryNotice();
      }
    }
    const saveBtn = settingsLocked ? null : h('button', {
      class: 'ghost small', disabled: '',
      onclick: () => applyMemory(false),
    }, 'Save');
    const restartBtn = settingsLocked ? null : h('button', {
      class: 'primary small', onclick: () => applyMemory(true),
    }, saveRestartLabel());
    function refreshMemoryButtons() {
      memoryDirtyDot.textContent = !settingsLocked && mode.value !== initial ? '● unsaved' : '';
      mode.disabled = settingsLocked || saving;
      if (saveBtn) saveBtn.disabled = mode.value === initial || saving;
      if (restartBtn) restartBtn.disabled = saving;
    }
    mode.addEventListener('change', () => {
      renderMemoryNotice();
      refreshMemoryButtons();
    });
    return makeConfigSection({
      key: 'channel-memory', title: SETTING_LABELS.memory, dirtyDot: memoryDirtyDot,
      children: [
        h('label', { class: 'small', for: 'channel-memory-mode' }, 'This channel ', mode),
        effective,
        h('p', { class: 'small muted' }, 'Uses bot-wide and channel memory. Additions from participants or other bots need owner approval.'),
      ],
      footer: settingsLocked ? null : h('div', { class: 'config-section-footer' }, saveBtn, restartBtn),
    });
  })() : null;

  // Shared: Restart current branch
  const restartScopeLabel = isTest ? 'this sandbox'
    : isChatSettings ? 'all sessions in this Chat'
    : isChannelRoot ? 'channel root session only'
    : conv.kind === 'channel' ? 'this thread' : 'this session';
  const restartBranchBtn = h('button', { class: 'ghost', onclick: async () => {
    try {
      const r = await restartActiveBranch();
      showToast(restartOutcome(r));
    } catch (err) { showToast(err.message, { error: true }); }
  }, title: `Restart ${restartScopeLabel} to load saved settings. Work in progress is interrupted.` }, `Restart ${restartScopeLabel}`);

  // Test-only: Delete this test branch
  const deleteTestBranchBtn = !isTest ? null : h('button', { class: 'danger', onclick: async () => {
    if (!await confirmDialog(`Delete test branch "${tc.displayName}"? Transcript will be lost.`)) return;
    try {
      await del(`/api/twin/test-chats/${encodeURIComponent(tc.id)}`);
      showToast('test branch deleted');
      window.location.hash = `#/conversations/${encodeURIComponent(conv.id)}`;
    } catch (err) { showToast(err.message, { error: true }); }
  }, title: 'Delete this test branch and its transcript. Production is unaffected.' }, '× Delete branch');

  // ----- right panel: tabbed (SDK / Context)
  //
  // The SDK pane is rebuilt to surface what's actually happening inside the
  // copilot-sdk session: model+session id, context-window usage with a stacked
  // bar, MCP server pills, skill list, custom-agent list, recent tool calls,
  // and a full untruncated raw event stream. Every frame is also persisted
  // server-side to data/sdk-events/<conv>/<day>.jsonl; the "download jsonl"
  // link grabs today's file directly.
  const todayKey = (() => {
    const d = new Date();
    const yyyy = d.getUTCFullYear();
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(d.getUTCDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  })();
  function shortConvId(id) {
    if (!id) return '?';
    return id.length <= 24 ? id : `${id.slice(0, 10)}…${id.slice(-6)}`;
  }
  let sdkRefreshInFlight = false;
  let sdkHistoryCursor = null;
  let sdkHistoryItems = [];
  const sdkHistoryStatus = h('div', { class: 'small muted', role: 'status' });
  function renderSdkHistory() {
    sdkLog.innerHTML = '';
    for (const it of sdkHistoryItems.slice().reverse()) {
      renderSdkFrame(it && it.event ? it.event : it);
    }
    if (!sdkLog.childElementCount) {
      setEmptyState(sdkLog, sdkHistoryItems.length
        ? 'No SDK events match the selected filters.'
        : 'No SDK activity recorded yet. Send a message to populate this log.');
    }
  }
  async function refreshSdkAll(opts = {}) {
    const snapshotRefresh = refreshSessionState();
    if (isSettingsPage || detailDisposed || !isConsoleVisible() || sdkRefreshInFlight
      || activeTab !== 'sdk') return snapshotRefresh;
    sdkRefreshInFlight = true;
    const tasks = [
      snapshotRefresh,
      get(`${sdkApiBase}/sdk-agent`).then((status) => {
        sdkAgentStatus = status;
        renderSdkSummary();
        renderSdkSections();
      }).catch((err) => {
        sdkAgentStatus = { error: err.message, configuredAgent: null, reported: false };
        renderSdkSummary();
        if (opts.toast) showToast(`agent status failed: ${err.message}`, { error: true });
      }),
      get('/api/twin/sdk-cli-status').then((cli) => {
        sdkCliStatus = cli;
        renderSdkCli();
      }).catch((err) => { if (opts.toast) showToast(`cli-status failed: ${err.message}`, { error: true }); }),
      get(`${sdkApiBase}/sdk-events?limit=300${sdkHistoryCursor ? `&after=${encodeURIComponent(sdkHistoryCursor)}` : ''}`).then((evs) => {
        if (detailDisposed) return;
        sdkHistoryStatus.textContent = '';
        const reset = !sdkHistoryCursor || evs.resetRequired;
        sdkHistoryCursor = evs.cursor || null;
        if (!reset && evs.items?.length === 0) return;
        sdkHistoryItems = (reset ? evs.items || [] : [...(evs.items || []), ...sdkHistoryItems]).slice(0, 300);
        renderSdkHistory();
      }).catch((err) => {
        sdkHistoryStatus.textContent = `SDK history failed: ${err.message}`;
        if (opts.toast) showToast(sdkHistoryStatus.textContent, { error: true });
      }),
    ];
    try { await Promise.all(tasks); } finally { sdkRefreshInFlight = false; }
  }

  const sdkBody = h('div', { class: 'tab-pane sdk-pane' },
    sdkCliCard,
    sdkSummary,
    sdkSections,
    h('div', { class: 'sdk-filters' },
      h('span', { class: 'small muted', style: 'flex:1' }, 'event filter'),
      ...['session', 'assistant', 'tool', 'user', 'model', 'deltas', 'other'].map((k) =>
        h('label', {},
          h('input', {
            type: 'checkbox',
            checked: sdkFilters[k],
            onchange: (e) => { sdkFilters[k] = e.target.checked; saveSdkFilters(); renderSdkHistory(); },
          }),
          k,
        ),
      ),
    ),
    h('div', { class: 'sdk-toolbar' },
      h('span', { class: 'small muted', style: 'flex:1' },
        `history view · persisted to data/sdk-events/${shortConvId(sdkSubjectId)}/`,
      ),
      h('label', { class: 'small muted', title: 'Refresh visible SDK panel every 5s; append only new events' },
        h('input', {
          type: 'checkbox',
          checked: panelPollEnabled,
          onchange: (e) => { panelPollEnabled = !!e.target.checked; },
        }),
        'auto',
      ),
      h('a', {
        class: 'ghost-link',
        href: withBase(`${sdkApiBase}/sdk-events/download?day=${todayKey}`),
        title: `Download today's raw JSONL (UTC ${todayKey})`,
      }, '↓ jsonl'),
      h('button', {
        class: 'ghost small',
        title: 'Refresh snapshot, CLI status and new SDK events',
        onclick: () => void refreshSdkAll({ toast: true }),
      }, '↻ refresh'),
    ),
    sdkHistoryStatus,
    sdkLog,
  );

  // ----- Sub-agents tab (new) — inventory of every dispatch this
  //       conversation has made, with inline inspect drawers.
  //       Scope: this conversation (production or test branch), all-time.
  //       History-only — refresh button + auto checkbox shared with SDK.
  const subagentsList = h('div', { class: 'subagents-list' });
  const subagentsToolbar = h('div', { class: 'subagents-toolbar' },
    h('span', {}, 'Twin sub-agent sessions for this conversation'),
    h('span', { class: 'spacer' }),
    h('label', { title: 'Auto-refresh every 5s (shared with SDK panel)' },
      h('input', {
        type: 'checkbox',
        checked: panelPollEnabled,
        onchange: (e) => { panelPollEnabled = !!e.target.checked; },
      }),
      'auto',
    ),
    h('button', {
      class: 'ghost small',
      title: 'Re-fetch the list',
      onclick: () => void refreshSubAgentsTab({ toast: true }),
    }, '↻ refresh'),
  );
  // ── Per-chat Twin sub-agent allowlist and tracking ──
  // Choose which Twin sub-agents THIS chat may dispatch. Default is none (opt-in):
  // tick the ones to enable, or flip "Use all currently enabled Twin sub-agents"
  // to track the global enabled set automatically.
  let trackerEnabledLocal = !!conv.subagentTrackerEnabled;
  const trackerToggle = h('input', {
    type: 'checkbox', id: 'subagent-tracker-toggle',
    ...(trackerEnabledLocal ? { checked: '' } : {}),
    ...(settingsLocked ? { disabled: '' } : {}),
  });
  const trackerText = (enabled) => enabled
    ? 'Posts a Teams card for each local Twin sub-agent task. Remote sub-agents are not tracked.' : '';
  const trackerStatusLine = h('div', { class: 'small muted', style: 'margin-top:4px' },
    trackerText(trackerEnabledLocal));
  const trackerOverrideNote = h('div', { class: 'small', style: 'margin-top:4px;color:var(--bot);display:none' }, '');
  (async () => {
    try {
      const g = await get('/api/twin/subagent-tracker/status');
      if (!settingsLocked && g && g.mode && g.mode !== 'per-conv') {
        trackerToggle.disabled = true;
        trackerOverrideNote.style.display = '';
        trackerStatusLine.textContent = g.mode === 'on' ? trackerText(true) : '';
        trackerOverrideNote.replaceChildren(`Tracking is ${g.mode === 'on' ? 'On' : 'Off'} in bot settings. `,
          h('a', { href: settingsHash({ setting: 'trackers' }) }, 'Change bot settings'));
      }
    } catch { /* non-fatal */ }
  })();
  trackerToggle.addEventListener('change', async () => {
    const want = trackerToggle.checked;
    try {
      const r = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, { subagentTracker: want });
      conv.subagentTrackerEnabled = !!r.subagentTrackerEnabled;
      trackerEnabledLocal = conv.subagentTrackerEnabled;
      trackerStatusLine.textContent = trackerText(trackerEnabledLocal);
      showToast(`${SETTING_LABELS.twinTracking} ${trackerEnabledLocal ? 'enabled' : 'disabled'}`);
    } catch (err) {
      trackerToggle.checked = !want;
      showToast(`failed: ${err.message}`, { error: true });
    }
  });
  const allowlistBlock = makeConfigSection({
    key: 'subagent',
    title: SETTING_LABELS.subagents,
    dirtyDot: allowlistDirtyDot,
    children: [
      h('p', { class: 'small muted' }, 'Choose which Twin sub-agents can be used here. Copilot sub-agents are set separately.'),
      h('label', { class: 'allowlist-use-all', for: useAllToggle.id },
        useAllToggle,
        h('span', {}, ' Use all currently enabled Twin sub-agents'),
      ),
      allowlistBody,
      // The allowlist Save / Save & Restart buttons live inline here (not in the
      // section footer) so they sit right under the controls they apply — the
      // dispatch-history list below is just a read-only log.
      settingsLocked ? null : h('div', { class: 'config-section-footer' }, allowlistSaveBtn, allowlistSaveRestartBtn),
      h('label', { class: 'allowlist-use-all', for: trackerToggle.id },
        trackerToggle,
        h('span', {}, ` ${SETTING_LABELS.twinTracking}`)),
      trackerStatusLine,
      trackerOverrideNote,
      // Sub-agent dispatch history for this conversation (filled lazily by
      // refreshSubAgentsTab). Moved in here so everything sub-agent-related
      // lives in this one section.
      subagentsToolbar,
      subagentsList,
    ],
    footer: null,
  });
  registerUnsavedForm(allowlistBlock, isAllowlistDirty);

  const isThreadScope = isChannelThread || !!conv.personalScopeId || !!chatParentId;
  const mainCardBase = isTest ? (tc.base ?? {}) : conv;
  const isOwnerPersonalChat = !!mainCardBase.isOwnerPersonal;
  let mainCardOwnEnabled = mainCardBase.mainAgentTrackerOwnEnabled ?? null;
  let mainCardOwnVis = mainCardBase.mainAgentTrackerOwnVisibility ?? null;
  let mainCardInhEnabled = mainCardBase.mainAgentTrackerInheritedEnabled ?? null;
  let mainCardInhVis = mainCardBase.mainAgentTrackerInheritedVisibility ?? null;
  let mainCardBotEnabled = mainCardBase.botMainAgentTrackerEnabled ?? false;
  let mainCardBotVis = mainCardBase.botMainAgentTrackerVisibility ?? 'owner';
  const mainCardParentLabel = isChannelThread ? 'channel' : 'chat';
  const mainCardVisLabel = v => v === 'public' ? 'Everyone in conversation' : 'Owner only';
  const mainCardEnabledSelect = h('select', { id: `main-card-enabled-${isTest ? 't' : 'p'}`, ...(isTest ? { disabled: '' } : {}) });
  const mainCardVisSelect = isOwnerPersonalChat
    ? null
    : h('select', { id: `main-card-visibility-${isTest ? 't' : 'p'}`, ...(isTest ? { disabled: '' } : {}) });
  const mainCardStatus = h('div', { class: 'small muted', style: 'margin-top:6px;line-height:1.5' });
  const renderMainCardControls = () => {
    const fallbackEnabled = isThreadScope && typeof mainCardInhEnabled === 'boolean' ? mainCardInhEnabled : mainCardBotEnabled;
    const fallbackEnabledFrom = isThreadScope && typeof mainCardInhEnabled === 'boolean' ? mainCardParentLabel : 'bot default';
    const fallbackVis = isThreadScope && mainCardInhVis ? mainCardInhVis : mainCardBotVis;
    const fallbackVisFrom = isThreadScope && mainCardInhVis ? mainCardParentLabel : 'bot default';
    mainCardEnabledSelect.replaceChildren(
      h('option', { value: 'inherit' }, `Inherit ${fallbackEnabledFrom} (${fallbackEnabled ? 'On' : 'Off'})`),
      h('option', { value: 'on' }, 'On'),
      h('option', { value: 'off' }, 'Off'),
    );
    mainCardEnabledSelect.value = mainCardOwnEnabled === null ? 'inherit' : mainCardOwnEnabled ? 'on' : 'off';
    if (mainCardVisSelect) {
      mainCardVisSelect.replaceChildren(
        h('option', { value: 'inherit' }, `Inherit ${fallbackVisFrom} (${mainCardVisLabel(fallbackVis)})`),
        h('option', { value: 'owner' }, 'Owner only'),
        h('option', { value: 'public' }, 'Everyone in conversation'),
      );
      mainCardVisSelect.value = mainCardOwnVis ?? 'inherit';
    }
    const effEnabled = mainCardOwnEnabled ?? fallbackEnabled;
    const effVis = isOwnerPersonalChat ? 'owner' : (mainCardOwnVis ?? fallbackVis);
    mainCardStatus.replaceChildren(
      isOwnerPersonalChat
        ? `Effective here: ${effEnabled ? 'On' : 'Off'}. Applies on the next turn. `
        : `Effective here: ${effEnabled ? 'On' : 'Off'} · ${mainCardVisLabel(effVis)}. Applies on the next turn. `,
      h('a', { href: settingsHash({ setting: 'trackers' }) }, 'Bot default settings'),
    );
    refreshConfigNotes();
  };
  let mainCardSaving = false;
  const saveMainCardOverride = async (patchBody) => {
    if (isTest || mainCardSaving) return;
    mainCardSaving = true;
    mainCardEnabledSelect.disabled = true;
    if (mainCardVisSelect) mainCardVisSelect.disabled = true;
    try {
      const updated = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, patchBody);
      mainCardOwnEnabled = updated.mainAgentTrackerOwnEnabled ?? null;
      mainCardOwnVis = updated.mainAgentTrackerOwnVisibility ?? null;
      mainCardInhEnabled = updated.mainAgentTrackerInheritedEnabled ?? null;
      mainCardInhVis = updated.mainAgentTrackerInheritedVisibility ?? null;
      mainCardBotEnabled = updated.botMainAgentTrackerEnabled ?? mainCardBotEnabled;
      mainCardBotVis = updated.botMainAgentTrackerVisibility ?? mainCardBotVis;
      Object.assign(conv, {
        mainAgentTrackerEnabled: updated.mainAgentTrackerEnabled,
        mainAgentTrackerVisibility: updated.mainAgentTrackerVisibility,
        mainAgentTrackerOwnEnabled: mainCardOwnEnabled,
        mainAgentTrackerOwnVisibility: mainCardOwnVis,
        mainAgentTrackerInheritedEnabled: mainCardInhEnabled,
        mainAgentTrackerInheritedVisibility: mainCardInhVis,
        botMainAgentTrackerEnabled: mainCardBotEnabled,
        botMainAgentTrackerVisibility: mainCardBotVis,
        effectiveMainAgentTrackerEnabled: updated.effectiveMainAgentTrackerEnabled,
        effectiveMainAgentTrackerVisibility: updated.effectiveMainAgentTrackerVisibility,
      });
      renderMainCardControls();
      showToast('Task progress saved for the next turn.');
    } catch (err) {
      renderMainCardControls();
      showToast(`failed: ${err.message}`, { error: true });
    } finally {
      mainCardSaving = false;
      mainCardEnabledSelect.disabled = isTest;
      if (mainCardVisSelect) mainCardVisSelect.disabled = isTest;
    }
  };
  mainCardEnabledSelect.addEventListener('change', () => void saveMainCardOverride({
    mainAgentTrackerEnabled: mainCardEnabledSelect.value === 'inherit' ? null : mainCardEnabledSelect.value === 'on',
  }));
  mainCardVisSelect?.addEventListener('change', () => void saveMainCardOverride({
    mainAgentTrackerVisibility: mainCardVisSelect.value === 'inherit' ? null : mainCardVisSelect.value,
  }));
  const mainTaskCardBlock = makeConfigSection({
    key: 'main-task-card',
    title: SETTING_LABELS.taskProgress,
    children: [
      h('p', { class: 'small muted' }, isThreadScope
        ? `Override main-agent task cards for this thread alone, or inherit from the ${mainCardParentLabel} / bot default.`
        : 'Override main-agent task cards for this conversation (threads inherit unless overridden), or inherit the bot default.'),
      h('label', { class: 'allowlist-use-all', for: mainCardEnabledSelect.id },
        h('span', {}, 'Main agent card'), mainCardEnabledSelect),
      ...(mainCardVisSelect ? [
        h('label', { class: 'allowlist-use-all', for: mainCardVisSelect.id },
          h('span', {}, 'Visible to'), mainCardVisSelect),
      ] : []),
      mainCardStatus,
    ],
  });
  renderMainCardControls();

  // The Config tab is a single scrollable column of collapsible accordion
  // sections — MCP, Skills (Guild webhook, inserted later for production
  // chats), Twin Sub-Agent (allowlist + tracker + dispatch history). Opening one collapses
  // the others.
  const configSections = h('div', { class: 'config-sections' },
    modelBlock,
    agentBlock,
    processingModeBlock,
    replyReviewBlock,
    mainTaskCardBlock,
    mcpBlock,
    channelWorkspaceBlock,
    channelMemoryBlock,
    allowlistBlock,
  );
  if (!isTest) {
    const crossBody = h('div');
    const crossValue = h('span', { class: 'small muted' }, 'Loading...');
    configSections.appendChild(makeConfigSection({
      key: 'cross-twin', title: SETTING_LABELS.fleet,
      dirtyDot: h('span', {}, h('span', { class: 'status-pill' }, 'Experimental')),
      children: [crossBody],
    }));
    void renderCrossTwinSettings(crossBody, convId, (value, state) => {
      crossValue.textContent = value;
      if (state) configExtraStates.set('cross-twin', state);
      refreshConfigNotes();
    });
  }
  const subagentsBody = h('div', { class: 'tab-pane subagents-pane' },
    configSections,
  );

  function renderSubAgentsRow(call, heldSet) {
    const status = call.status || 'running';
    const held = !!(call.sessionId && heldSet && heldSet.has(call.sessionId));
    const duration = call.finishedAt
      ? `${((call.finishedAt - call.startedAt) / 1000).toFixed(1)}s`
      : `${((Date.now() - call.startedAt) / 1000).toFixed(1)}s …`;
    const inspectBody = h('div', { class: 'subcall-inspect' },
      h('div', { class: 'subcall-inspect-meta' }, 'opening…'),
    );
    const inspectDetails = h('details', { class: 'subcall-inspect-wrap' },
      h('summary', {}, '▸ inspect — dispatch / ack / progress / done timeline'),
      inspectBody,
    );
    let inspector = null;
    inspectDetails.addEventListener('toggle', async () => {
      if (!inspectDetails.open) { inspector = null; return; }
      if (inspector) return;
      inspector = buildSubCallInspector(call, inspectBody);
      await inspector.loadInitial();
    });
    const heldBadge = held
      ? h('span', { class: 'row-held', title: 'twin is holding this local Copilot session open in memory — Close to release its lock (stays resumable)',
          style: 'flex:0 0 auto;padding:0 6px;border-radius:999px;font-size:10px;line-height:16px;border:1px solid var(--border);color:var(--text-secondary);margin-left:6px' }, '⏺ held')
      : null;
    // Close only when held AND not running: releasing a FINISHED session's hold
    // is the point (a running one is legitimately in use — abort via inspect).
    const closeBtn = (held && status !== 'running')
      ? h('button', { class: 'row-close-btn',
          title: 'Release twin\'s hold on this local session (disconnect — preserves on-disk state, resumable)',
          style: 'flex:0 0 auto;margin-left:6px;font-size:11px;padding:1px 8px;cursor:pointer',
          onclick: async (e) => {
            e.preventDefault(); e.stopPropagation();
            const btn = e.currentTarget; btn.disabled = true;
            try { await post(`/api/twin/subagent-calls/${encodeURIComponent(call.id)}/close`); showToast('session hold released'); await refreshSubAgentsTab(); }
            catch (err) { showToast(`close failed: ${err.message}`, { error: true }); btn.disabled = false; }
          } }, 'Close')
      : null;
    return h('div', { class: `subagents-row status-${status}`, 'data-subcall-id': call.id },
      h('div', { class: 'row-head' },
        h('span', { class: 'row-id' }, call.subAgentId),
        h('span', { class: `row-status ${status}` }, status),
        heldBadge,
        closeBtn,
        h('span', { class: 'row-meta' },
          machineTag(call.machineId),
          call.machineId ? ' · ' : '',
          h('span', { class: 'row-time', title: new Date(call.startedAt).toLocaleString() }, formatRelative(call.startedAt)),
          ' · ', duration,
          call.sessionId ? ` · s ${call.sessionId.slice(0, 8)}` : '',
        ),
      ),
      inspectDetails,
    );
  }

  let subAgentsLastCount = -1;
  let subAgentsRefreshInFlight = false;
  async function refreshSubAgentsTab(opts = {}) {
    if (detailDisposed || !isConsoleVisible() || subAgentsRefreshInFlight
      || (activeTab !== 'subagents' && !opts.toast)) return;
    subAgentsRefreshInFlight = true;
    try {
      const url = isTest
        ? `/api/twin/test-chats/${encodeURIComponent(sdkSubjectId)}/subagent-calls`
        : `/api/twin/conversations/${encodeURIComponent(sdkSubjectId)}/subagent-calls`;
      const [calls, holdsResp] = await Promise.all([
        get(url),
        get('/api/twin/subagent-holds').catch(() => ({ held: [] })),
      ]);
      // Which LOCAL sessions twin is holding open right now (in-memory runs).
      const heldSet = new Set((holdsResp.held || []).map((hh) => hh.sessionId));
      // Skip a no-op repaint when nothing changed (count + status + held-state
      // fingerprint). Prevents the auto-poll from collapsing an open <details>
      // by re-rendering an identical row tree.
      const fingerprint = `${calls.length}|${calls.map((c) => c.id + ':' + c.status + ':' + (c.sessionId || '') + ':' + (c.sessionId && heldSet.has(c.sessionId) ? 'H' : '')).join(',')}`;
      if (fingerprint === subAgentsLastCount) {
        if (opts.toast) showToast('no changes');
        return;
      }
      subAgentsLastCount = fingerprint;
      // Sort newest first; group "running" to the top, then completed/aborted/error.
      const running = calls.filter((c) => c.status === 'running').sort((a, b) => b.startedAt - a.startedAt);
      const past = calls.filter((c) => c.status !== 'running').sort((a, b) => b.startedAt - a.startedAt);
      subagentsList.innerHTML = '';
      if (calls.length === 0) {
        subagentsList.appendChild(h('div', { class: 'subagents-empty' },
          'No sub-agent dispatches yet.',
          h('div', { class: 'small muted', style: 'margin-top:4px' }, 'Run a prompt that triggers dispatch_sub_agent and rows will appear here.'),
        ));
        if (opts.toast) showToast('no sub-agent sessions');
        return;
      }
      if (running.length > 0) {
        subagentsList.appendChild(h('div', { class: 'subagents-section-label' }, `In flight (${running.length})`));
        for (const c of running) subagentsList.appendChild(renderSubAgentsRow(c, heldSet));
      }
      if (past.length > 0) {
        subagentsList.appendChild(h('div', { class: 'subagents-section-label' }, `History (${past.length})`));
        for (const c of past) subagentsList.appendChild(renderSubAgentsRow(c, heldSet));
      }
      if (opts.toast) showToast(`${calls.length} session(s)`);
    } catch (err) {
      if (opts.toast) showToast(`refresh failed: ${err.message}`, { error: true });
    } finally {
      subAgentsRefreshInFlight = false;
    }
  }

  const contextBody = h('div', { class: 'tab-pane context-pane' },
    h('div', { class: 'context-heading' },
      h('strong', {}, 'Working directory'),
      defaultWorkspace,
    ),
    settingsLocked ? h('div', { class: 'small muted' }, inheritedNote) : null,
    h('div', { class: 'context-folder-row' }, workspaceInput,
      settingsLocked ? null : browseFolderButton,
      settingsLocked ? null : useDefaultButton),
    h('div', { class: 'context-heading' },
      h('strong', {}, 'Chat prompt'),
      h('span', { style: 'flex:1' }),
      dirtyDot, contextLength),
    contextTextarea,
    h('div', { class: 'context-actions' },
      ...(settingsLocked
        ? (isTest ? [restartBranchBtn, deleteTestBranchBtn] : [restartBranchBtn])
        : [saveAndRestartBtn, saveOnlyBtn, restartBranchBtn]),
    ),
  );
  registerUnsavedForm(contextBody, isContextDirty);

  let membersBody = null;
  if (!isTest) {
    const rosterUrl = `/api/twin/conversations/${encodeURIComponent(conv.id)}/members`;
    const rosterStatus = h('div', { class: 'small muted', role: 'status', 'aria-live': 'polite' }, 'Loading cached members…');
    const rosterList = h('div', { class: 'conversation-roster-list' });
    const rosterRefresh = h('button', { class: 'secondary', type: 'button', 'data-action': 'refresh-conversation-members' }, 'Update members from Teams');
    const describeRosterError = (message) => String(message).includes('Connector returned HTTP 404')
      ? `${message}. Teams cannot find this conversation for the bot; it may no longer exist or be accessible. Check the current Teams conversation and bot access.`
      : message;
    const describeRosterRefresh = (result) => {
      if (!result?.memberPage) return typeof result?.merged === 'number' ? `Applied ${result.merged} member rows${result.limited ? ' (remote list limited)' : ''}.` : '';
      const page = result.memberPage;
      return `Received ${page.received} rows${page.considered < page.received ? ` (checked first ${page.considered})` : ''}; applied ${result.merged ?? 0}; skipped ${page.skipped}`
        + (page.bots ? `; ignored ${page.bots} bot rows` : '')
        + `.${result.limited ? ' More members may remain.' : ''}`;
    };
    const rosterPanel = h('section', { class: 'card conversation-roster', 'data-conversation-id': conv.id },
      rosterRefresh, rosterStatus, rosterList,
    );
    const loadRoster = async () => {
      const data = await get(rosterUrl);
      rosterList.replaceChildren();
      const source = data.source === 'global'
        ? 'Local global fallback — these users are not confirmed members of this conversation.'
        : data.memberConversationId !== data.conversationId
          ? 'Cached for this channel (shared by its posts).'
          : 'Cached for this chat or channel.';
      rosterStatus.textContent = `${source} ${data.members.length} ${data.source === 'global' ? 'global identities shown' : 'cached identities'}. Last successful update: ${data.fetchedAt ? fmtTs(data.fetchedAt) : 'never'}.`
        + (data.refreshing ? ' Updating…' : '')
        + (data.lastRefresh ? ` ${describeRosterRefresh(data.lastRefresh)}` : '')
        + (data.error ? ` ${data.error.code}: ${describeRosterError(data.error.message)}` : '');
      if (!data.members.length) {
        rosterList.appendChild(h('p', { class: 'small muted' }, 'No cached identities.'));
        return;
      }
      const body = h('tbody');
      for (const member of data.members) {
        body.appendChild(h('tr', {},
          h('td', {},
            h('div', {}, member.displayName || 'Unknown', ' ',
              h('span', { class: 'status-pill muted' }, member.kind === 'bot' ? 'Bot' : 'Person')),
            ...(member.kind === 'bot' ? [h('div', { class: 'small muted', title: member.ownerUserId || '' },
              member.ownerUserId ? `Owner: ${member.ownerDisplayName || member.ownerUserId}` : 'Owner unknown')] : [])),
          h('td', { class: 'mono small' }, member.botId || member.aadOid || member.mri || '—'),
          h('td', {}, member.riskCount == null ? '—' : String(member.riskCount)),
          h('td', {}, userAdmissionLabel(member, data.accessMode, data.ownerUserId)),
          h('td', {}, member.blocked === true ? 'Blocked' : member.blocked === false ? 'Not blocked' : 'Policy identity unknown'),
        ));
      }
      rosterList.appendChild(h('table', { class: 'data-table' },
        h('thead', {}, h('tr', {}, h('th', {}, 'Name'), h('th', {}, 'Identity'), h('th', {}, 'Risk score'), h('th', {}, 'Admission'), h('th', {}, 'This Twin’s policy'))), body));
    };
    rosterRefresh.addEventListener('click', async () => {
      rosterRefresh.disabled = true;
      rosterStatus.textContent = 'Updating members from Teams…';
      try {
        const result = await post(`${rosterUrl}/refresh`, {});
        await loadRoster();
        showToast(describeRosterRefresh(result));
      } catch (error) {
        rosterStatus.textContent = `Update failed; previous cached members were kept. ${describeRosterError(error.message)}`;
        showToast(rosterStatus.textContent, { error: true });
      } finally {
        rosterRefresh.disabled = false;
      }
    });
    membersBody = h('div', { class: 'tab-pane members-pane' }, rosterPanel);
    // Opening the view reads only the local cache; only the button POST fetches Teams.
    void loadRoster().catch((error) => { rosterStatus.textContent = `Cached members unavailable: ${error.message}`; });
  }

  const transcriptProps = { apiUrl: withBase(`${sdkApiBase}/transcript`), renderMarkdown };
  const nativeTranscript = isSettingsPage ? null : convIsland.createTranscriptElement({ ...transcriptProps, active: false });
  const transcriptBody = nativeTranscript ? h('div', { class: 'tab-pane transcript-pane' }, nativeTranscript) : null;

  // ----- Skills (per-chat) — production only. Currently one skill: a Guild
  //       webhook. Enabling generates an unguessable token-bearing URL; the
  //       agent gets a guild_webhook_url tool + instruction on the next worker
  //       restart. Guild events POSTed to the URL render as cards in this chat
  //       WITHOUT entering the agent's context. Mirrors the MCP / Sub-agents
  //       sections: local toggle state + per-section Save / Save & Restart.
  if (!settingsLocked && !isChatSettings) {
    let guildEnabledLocal = !!conv.guildWebhookEnabled;
    const isGuildDirty = () => guildEnabledLocal !== !!conv.guildWebhookEnabled;
    const guildDirtyDot = h('span', { class: 'small muted', style: 'margin-left:6px' }, '');

    const guildToggle = h('input', {
      type: 'checkbox',
      id: 'guild-webhook-toggle',
      ...(guildEnabledLocal ? { checked: '' } : {}),
    });
    const guildStatusLine = h('div', { class: 'small muted', style: 'margin-top:4px' }, '');
    const guildUrlInput = h('input', {
      type: 'text', readonly: '',
      style: 'width:100%;font-family:monospace;font-size:11px;margin-top:6px',
    });
    const guildCopyBtn = h('button', { class: 'ghost small' }, 'Copy URL');
    const guildRotateBtn = h('button', { class: 'ghost small' }, 'Rotate token');
    const guildSaveBtn = h('button', { class: 'ghost small', disabled: 'disabled' }, 'Save');
    const guildSaveRestartBtn = h('button', { class: 'primary small' }, isChannelRoot ? saveRestartLabel() : 'Save & Restart this session');
    let guildSaving = false;

    function refreshGuildButtons() {
      const dirty = isGuildDirty();
      guildDirtyDot.textContent = dirty ? '● unsaved' : '';
      guildToggle.disabled = guildSaving;
      guildRotateBtn.disabled = guildSaving;
      guildSaveBtn.disabled = !dirty || guildSaving;
      guildSaveRestartBtn.disabled = guildSaving;
    }
    function renderGuildWebhook() {
      const saved = !!conv.guildWebhookEnabled;
      guildToggle.checked = guildEnabledLocal;
      guildUrlInput.value = conv.guildWebhookUrl || '';
      guildUrlInput.style.display = saved ? '' : 'none';
      guildCopyBtn.style.display = saved ? '' : 'none';
      guildRotateBtn.style.display = saved ? '' : 'none';
      guildStatusLine.textContent = saved
        ? 'Subscribe: guild events subscribe --issue <id> --via-daemon --platform teams --webhook-url <this URL>'
        : (guildEnabledLocal
          ? 'Save & Restart to create the webhook and load its tool.' : '');
      refreshGuildButtons();
      refreshConfigNotes();
    }
    // Enabling is idempotent server-side (keeps the existing token). Only the
    // Rotate button passes { rotate: true } to force a fresh token — that is the
    // sole path that changes an already-enabled chat's token.
    async function setGuild(enabled, rotate = false) {
      const body = rotate ? { guildWebhook: enabled, rotate: true } : { guildWebhook: enabled };
      const r = await patch(`/api/twin/conversations/${encodeURIComponent(conv.id)}`, body);
      conv.guildWebhookEnabled = !!r.guildWebhookEnabled;
      conv.guildWebhookUrl = r.guildWebhookUrl || null;
      guildEnabledLocal = conv.guildWebhookEnabled;
      renderGuildWebhook();
    }
    guildToggle.addEventListener('change', () => {
      guildEnabledLocal = guildToggle.checked;
      renderGuildWebhook();
    });
    guildSaveBtn.onclick = async () => {
      guildSaving = true; refreshGuildButtons();
      try { if (isGuildDirty()) await setGuild(guildEnabledLocal); showToast('Guild events saved. Restart existing sessions to apply.'); }
      catch (err) { showToast(err.message, { error: true }); }
      finally { guildSaving = false; refreshGuildButtons(); }
    };
    guildSaveRestartBtn.onclick = async () => {
      guildSaving = true; refreshGuildButtons();
      try {
        if (isGuildDirty()) await setGuild(guildEnabledLocal);
        showToast(`Guild events saved; ${restartOutcome(await restartActiveBranch(isChannelRoot))}`);
      } catch (err) { showToast(err.message, { error: true }); }
      finally { guildSaving = false; refreshGuildButtons(); }
    };
    guildCopyBtn.onclick = async () => {
      try { await navigator.clipboard.writeText(conv.guildWebhookUrl || ''); showToast('URL copied'); }
      catch { guildUrlInput.select(); }
    };
    guildRotateBtn.onclick = async () => {
      if (!await confirmDialog('Rotate the token? The current webhook URL stops working immediately.')) return;
      guildSaving = true; refreshGuildButtons();
      try { await setGuild(true, true); showToast('token rotated — update the Guild subscription'); }
      catch (err) { showToast(err.message, { error: true }); }
      finally { guildSaving = false; refreshGuildButtons(); }
    };

    const skillBlock = makeConfigSection({
      key: 'skill',
      title: SETTING_LABELS.guild,
      dirtyDot: guildDirtyDot,
      children: [
        h('p', { class: 'small muted' }, 'Shows Guild issue cards here. Copilot does not see them.'),
        h('label', { class: 'allowlist-use-all', for: guildToggle.id },
          guildToggle,
          h('span', {}, ' Receive Guild events'),
        ),
        guildStatusLine,
        guildUrlInput,
        h('div', { class: 'context-actions', style: 'margin-top:6px' }, guildCopyBtn, guildRotateBtn),
      ],
      footer: h('div', { class: 'config-section-footer' }, guildSaveBtn, guildSaveRestartBtn),
    });
    registerUnsavedForm(skillBlock, () => !settingsLocked && isGuildDirty());
    // Order in the Config tab: MCP, Skills, Twin Sub-Agent.
    configSections.insertBefore(skillBlock, allowlistBlock);
    renderGuildWebhook();
  }

  if (conv.kind === 'channel') {
    const metadata = conv.channelMetadata ?? scopeConv.channelMetadata;
    configSections.prepend(makeConfigSection({
      key: 'teams-metadata',
      title: 'Teams team / channel / thread',
      defaultOpen: true,
      children: [
        h('div', {}, `Team: ${metadata?.teamName || 'Unknown'}`),
        h('div', {}, `Channel: ${metadata?.channelName || (metadata?.channelNameStatus === 'default'
          ? 'Default channel (Teams did not return its name)' : 'Unknown')}`),
        ...(isChannelThread ? [h('div', {}, `Thread: ${conv.threadTitle || 'Root post title not observed'}`),
          h('div', { class: 'small muted' }, conv.threadTitleSource === 'subject'
            ? '' : conv.threadTitleSource === 'root-message'
              ? 'Thread name is taken from a preview of the first post.' : 'Teams did not provide a thread title.')] : []),
        ...(!metadata ? [h('p', { class: 'small muted' }, 'Names update on the next Teams message.')] : []),
      ],
    }));
  }

  // Reflect the persisted accordion state now that every section (incl. the
  // production-only Skills block) is registered.
  applyConfigSections();

  // Tab switcher — the tab BUTTONS are now a real Fluent v9 TabList (see
  // DetailsPanel.tsx / ConversationLayout.tsx). This function keeps the
  // side effects that must stay outside React: localStorage persistence,
  // the shared `.tab-pane.active` visibility toggle (so a pane's live
  // state — SDK stream, sub-agent poll — survives a tab switch
  // untouched instead of being torn down/rebuilt), and the on-activate
  // sub-agents refresh.
  const TAB_KEY = 'twin.conv.tab';
  let activeTab = localStorage.getItem(TAB_KEY) || 'subagents';
  const tabBodies = {
    subagents: subagentsBody,
    ...(transcriptBody ? { transcript: transcriptBody } : {}),
    sdk: sdkBody,
    context: contextBody,
    ...(membersBody ? { members: membersBody } : {}),
  };
  // On the channel-root (config-only) page there are no Transcript / SDK tabs.
  if (!tabBodies[activeTab] || (isSettingsPage && (activeTab === 'transcript' || activeTab === 'sdk'))) activeTab = 'subagents';
  function activateTab(id) {
    if (!tabBodies[id] || (isSettingsPage && (id === 'transcript' || id === 'sdk'))) id = 'subagents';
    activeTab = id;
    localStorage.setItem(TAB_KEY, id);
    networkDiagnostics.contextChanged();
    for (const [k, body] of Object.entries(tabBodies)) body.classList.toggle('active', k === id);
    nativeTranscript?.setProps({ ...transcriptProps, active: id === 'transcript' && isConsoleVisible() });
    if (isConsoleVisible()) {
      if (id === 'sdk') void refreshSdkAll();
      if (id === 'subagents') void refreshSubAgentsTab();
    }
  }

  function onDetailVisibilityChange() {
    nativeTranscript?.setProps({ ...transcriptProps, active: activeTab === 'transcript' && isConsoleVisible() });
    refreshActivePanel();
  }
  for (const event of ['visibilitychange', CONSOLE_VISIBILITY_EVENT]) {
    document.addEventListener(event, onDetailVisibilityChange);
  }
  startPanelPoll();

  // ----- Branch/thread pills (typed data for the React ThreadRail — see
  // ConversationLayout.tsx / ThreadRail.tsx). Same three lanes as before:
  // production (or channel-root + threads) · test branches · "+ new test".
  // Clicking a pill updates the URL (with ?branch=<id>), which re-renders
  // the page on that branch; "+ new test" POSTs first, then navigates.
  const isChannelConv =
    !!personalRootId || conv.kind === 'channel' || isChannelScopeIdOf(convId, conv.kind) || !!channelScopeIdOf(convId, conv.kind);
  const branchBaseId = isChannelConv ? channelRootId : conv.id;
  const daySuffix = dayParam ? `day=${encodeURIComponent(dayParam)}` : '';
  const threadHref = (tid) =>
    `#/conversations/${encodeURIComponent(tid)}${daySuffix ? `?${daySuffix}` : ''}`;
  const branchHrefProd =
    `#/conversations/${encodeURIComponent(branchBaseId)}${daySuffix ? `?${daySuffix}` : ''}`;
  const branchHrefTest = (tid, baseId = branchBaseId) =>
    `#/conversations/${encodeURIComponent(baseId)}?branch=${encodeURIComponent(tid)}`
      + (daySuffix ? `&${daySuffix}` : '');
  async function createNewTestBranch() {
    try {
      const r = await post('/api/twin/test-chats', { baseConversationId: branchBaseId });
      window.location.hash = branchHrefTest(r.id);
    } catch (err) { showToast(err.message, { error: true }); }
  }
  async function deleteTestBranch(testChat) {
    if (!await confirmDialog(`Delete test branch "${testChat.displayName}"? Transcript will be lost.`)) return;
    try {
      await del(`/api/twin/test-chats/${encodeURIComponent(testChat.id)}`);
      showToast('test branch deleted');
      if (isTest && testChat.id === tc.id) window.location.hash = branchHrefProd;
      else await navigate();
    } catch (err) { showToast(err.message, { error: true }); }
  }
  async function renameTestBranch(testChat) {
    const newName = await promptDialog('Test chat tab name:', testChat.displayName || '');
    if (newName === null) return;
    try {
      await patch(`/api/twin/test-chats/${encodeURIComponent(testChat.id)}`, { displayName: newName });
      showToast('test chat tab renamed');
      await navigate();
    } catch (err) { showToast(err.message, { error: true }); }
  }
  async function renameThread(thread) {
    const newName = await promptDialog(personalRootId ? 'Session tab name:' : 'Thread tab name:', thread.displayName || '');
    if (newName === null) return;
    try {
      await patch(`/api/twin/conversations/${encodeURIComponent(thread.threadId || thread.id)}/tab-name`, { displayName: newName });
      showToast('thread tab renamed');
      await navigate();
    } catch (err) { showToast(err.message, { error: true }); }
  }
  async function refreshChannelMetadata() {
    try {
      const result = await post(`/api/twin/conversations/${encodeURIComponent(conv.id)}/metadata/refresh`, {});
      const metadata = result.conversation?.channelMetadata;
      showToast(metadata?.teamName && metadata.channelNameStatus !== 'missing'
        ? 'Teams metadata refreshed. Channel title updated when a name is available; thread titles use received root posts.'
        : 'Refresh completed; some names remain unavailable.');
      await navigate();
    } catch (err) { showToast(`Metadata refresh failed: ${err.message}`, { error: true }); }
  }
  const threadPills = channelThreads.map((t) => {
    const threadId = t.threadId || (personalRootId || !channelRootId ? t.id : null);
    const pending = !threadId;
    const occurrenceHref =
      `#/conversations/${encodeURIComponent(channelRootId)}?occurrence=${encodeURIComponent(t.occurrenceId)}`;
    return {
      id: personalRootId && threadId ? threadId : t.key || t.placeholderKey || threadId,
      kind: personalRootId ? 'personal-session' : pending ? 'thread-pending' : 'thread',
      label: t.displayName || 'thread',
      href: pending ? occurrenceHref : threadHref(threadId),
      title: personalRootId
        ? `${t.displayName || 'Personal session'}\nConversation ID: ${threadId}\nReplies stay in this session`
        : pending
        ? `${t.displayName || 'scheduled run'}\nFire: ${t.occurrenceId}\nTeams thread id: (empty)\nOpen this fire's transcript`
        : `${t.displayName || 'thread'}\nPlaceholder: ${t.placeholderKey || '(none)'}\nTeams thread id: ${threadId}\n${formatRelative(t.lastEventAt)} · replies go to Teams`,
      active: pending
        ? activeOccurrenceId === t.occurrenceId
        : threadId === convId && !isTest,
      updatedAt: t.lastEventAt || t.createdAt,
      relativeUpdatedAt: t.hasSession ? formatRelative(t.lastEventAt || t.createdAt) : null,
      eventCount: t.eventCount,
      pendingDepth: t.pendingDepth,
      hasSession: t.hasSession,
      latestMessage: t.latestMessage ? {
        ...t.latestMessage,
        relativeTime: formatRelative(t.latestMessage.ts),
      } : null,
      placeholderKey: t.placeholderKey,
      threadId,
      chatParentId: t.chatParentId,
      collaborationParentId: t.collaborationParentId,
      collaborationPeerId: t.collaborationPeerId,
      collaborationPeerName: t.collaborationPeerName,
      onRename: pending ? undefined : () => renameThread(t),
    };
  });
  // Channel settings and personal Chat settings keep their shared scope;
  // other chats keep Production as their selectable parent conversation.
  const leadingPills = isChannelConv
    ? [
        {
          id: 'channel-root',
          kind: personalRootId ? 'chat-root' : 'channel-root',
          label: personalRootId ? 'Chat settings' : 'Channel setting',
          href: `#/conversations/${encodeURIComponent(channelRootId)}`,
          title: personalRootId ? 'Chat settings - shared by every personal session.' : 'Channel settings — config here applies to every thread.',
          active: convId === channelRootId && !isTest,
          updatedAt: scopeConv.lastEventAt,
          relativeUpdatedAt: scopeConv.hasSession ? formatRelative(scopeConv.lastEventAt) : null,
          eventCount: scopeConv.eventCount,
          pendingDepth: scopeConv.pendingDepth,
          hasSession: scopeConv.hasSession,
          latestMessage: scopeConv.latestMessage ? {
            ...scopeConv.latestMessage,
            relativeTime: formatRelative(scopeConv.latestMessage.ts),
          } : null,
          onRename: () => renameParent(scopeConv),
          onRefresh: isTest ? undefined : refreshChannelMetadata,
        },
        ...threadPills,
      ]
    : [
        {
          id: 'prod',
          kind: 'prod',
          label: 'Production',
          href: threadHref(chatParentId || conv.id),
          title: 'Production: replies go to Teams.',
          onRename: () => renameParent(scopeConv),
          active: !isTest && !chatParentId,
          updatedAt: scopeConv.lastEventAt,
          relativeUpdatedAt: scopeConv.hasSession ? formatRelative(scopeConv.lastEventAt) : null,
          eventCount: scopeConv.eventCount,
          pendingDepth: scopeConv.pendingDepth,
          hasSession: scopeConv.hasSession,
          latestMessage: scopeConv.latestMessage ? {
            ...scopeConv.latestMessage,
            relativeTime: formatRelative(scopeConv.latestMessage.ts),
          } : null,
        },
        ...threadPills,
      ];
  const branchPills = [
    ...leadingPills,
    ...[...allChildTestChats]
      .sort((a, b) => Date.parse(a.createdAt || a.lastEventAt || '') - Date.parse(b.createdAt || b.lastEventAt || ''))
      .map((t) => ({
      id: t.id,
      kind: 'test',
      label: t.displayName || 'test branch',
      href: branchHrefTest(t.id, personalRootId ? t.baseConversationId : branchBaseId),
      title: `${t.displayName || 'test branch'}\nTest branch · ${formatRelative(t.lastEventAt)} · sandbox`,
      active: isTest && t.id === tc.id,
      updatedAt: t.lastEventAt || t.createdAt,
      relativeUpdatedAt: t.hasSession ? formatRelative(t.lastEventAt || t.createdAt) : null,
      eventCount: t.eventCount,
      pendingDepth: t.pendingDepth,
      hasSession: t.hasSession,
      latestMessage: t.latestMessage ? {
        ...t.latestMessage,
        relativeTime: formatRelative(t.latestMessage.ts),
      } : null,
      onRename: () => renameTestBranch(t),
      onClose: () => deleteTestBranch(t),
    })),
    {
      id: 'new-test',
      kind: 'new-test',
      label: personalRootId ? 'New chat sandbox' : isChannelConv ? 'New channel sandbox' : 'New test chat',
      title: personalRootId ? 'Create a sandbox inheriting Chat settings; no Teams session is created.' : isChannelConv
        ? 'Creates a sandbox Test chat from Channel settings; no Teams channel is created.'
        : 'Create a sandbox Test chat.',
      active: false,
      onActivate: createNewTestBranch,
    },
  ];

  // ----- Header bits — compact, single row. Title + meta on left,
  //       conversation-id chip + rename on right. Sandbox label is a
  //       small inline pill prefixed on the meta line.
  const headerMeta = activeOccurrenceId
    ? h('span', { class: 'chat-header-meta' },
        `${events.length} events · scheduled fire · ${fmtTs(activeOccurrence.createdAt)}`,
      )
    : isTest
    ? h('span', { class: 'chat-header-meta' },
        h('span', { class: 'sandbox-pill' }, 'sandbox'),
        'sandbox reply only',
      )
    : h('span', { class: 'chat-header-meta' });

  // ----- Date selector -----
  //   - When empty, we're on the LIVE view (auto-append from SSE).
  //   - When set to a YYYY-MM-DD, we freeze the events log to that UTC day.
  //   - A small pill next to the input states whether we're live or frozen.
  function urlForDay(d) {
    const base = isTest
      ? `#/conversations/${encodeURIComponent(conv.id)}?branch=${encodeURIComponent(tc.id)}`
      : `#/conversations/${encodeURIComponent(conv.id)}`;
    if (!d) return base;
    return `${base}${isTest ? '&' : '?'}day=${encodeURIComponent(d)}`;
  }
  const dayPickerInput = h('input', {
    type: 'date',
    class: 'date-picker',
    value: dayParam || '',
    title: 'Pick a UTC date to view its events. Clear to return to the live view.',
    onchange: (e) => {
      const v = e.target.value;
      window.location.hash = v ? urlForDay(v) : urlForDay(null);
    },
  });
  const liveOrFrozenPill = dayParam
    ? h('a', { class: 'date-pill frozen', href: urlForDay(null), title: 'Click to return to the live view' },
        h('span', { class: 'date-pill-k' }, '◯'),
        h('span', { class: 'date-pill-v' }, 'frozen'),
      )
    : h('span', { class: 'date-pill live', title: 'Live — new messages auto-append' },
        h('span', { class: 'date-pill-k' }, '●'),
        h('span', { class: 'date-pill-v' }, 'live'),
      );
  const dateStrip = h('div', { class: 'date-strip' },
    h('span', { class: 'strip-label' }, 'date'),
    dayPickerInput,
    liveOrFrozenPill,
  );
  const occurrenceStrip = activeOccurrenceId
    ? h('div', { class: 'date-strip' },
        h('span', { class: 'strip-label' }, 'scheduled fire'),
        h('span', { class: 'mono small' }, activeOccurrenceId),
        activeOccurrenceSchedule
          ? h('a', {
              href: `#/schedules/${encodeURIComponent(activeOccurrenceSchedule.id)}`,
              title: 'Open the schedule that produced this fire',
            }, activeOccurrenceSchedule.displayName || activeOccurrenceSchedule.id)
          : null,
        h('a', {
          href: `#/conversations/${encodeURIComponent(channelRootId)}`,
          title: 'Return to channel settings',
        }, 'Back to channel'),
      )
    : null;

  // ----- Compose bar (channel-root publishes a NEW post; everything else
  // replies in the active branch) — unchanged legacy node, mounted as a
  // slot into ConversationLayout's composer region.
  const textMeta = h('div', { class: 'send-meta' },
    ...(isTest
      ? [h('span', { class: 'small muted' }, 'sandbox · reply stays here · sub-agent sessions isolated')]
      : [
          h('label', {}, 'Send as:'), actorSelect, actorRefreshBtn, actorDirectoryStatus,
          h('span', { class: 'small muted' }, 'provenance: web-ui · reply also goes to Teams'),
        ]),
  );
  const composeHint = h('span', { class: 'small muted', style: 'flex:1' }, 'Ctrl+Enter to send');
  const textActions = h('div', { class: 'compose-text-actions' },
    buildFireScheduleControl({ convSchedules, isTest, activeTestChatId: isTest ? tc.id : null, convId: conv.id }),
    newSessionBtnEl, compactBtnEl, stopTurnBtn,
  );
  if (commandsAvailable) {
    commandInput = mountCommandInput({
      textarea, sendButton: sendBtn, textMeta, textActions, hint: composeHint, enabled: !dayParam,
      submit: body => post(`${sdkApiBase}/commands`, body),
      onRecord: upsertCommand,
      onError: error => {
        if (detailDisposed) return;
        showToast(`Command submission uncertain or rejected: ${error.message}. Check history; retry uses the same request ID.`, { error: true });
        void refreshCommands();
      },
      sync: syncComposeActions,
    });
  }
  const composerNode = isChatSettings
    ? h('div', { class: 'chat-compose' }, 'Select a session to send a message. Create new sessions in Teams.')
    : isChannelSettings
    ? h('div', { class: 'chat-compose channel-root-post' },
        h('div', { class: 'send-meta' },
          h('span', { class: 'small muted' },
            'Publish a NEW post to this channel — the bot\'s reply starts a fresh thread (appears below once Teams returns its id).')),
        channelPostTextarea,
        h('div', { class: 'row', style: 'justify-content:flex-end; margin-top:6px;' },
          h('span', { class: 'small muted', style: 'flex:1' }, 'Posts as a new channel thread · Ctrl+Enter'),
          buildFireScheduleControl({ convSchedules, isTest: false, activeTestChatId: null, convId: conv.id }),
          channelPostBtn,
        ),
      )
    : h('div', { class: 'chat-compose' },
      pendingPermissionsHost,
      commandInput?.switcher, textMeta, sessionStateError, commandInput?.commandMeta,
      commandInput?.inputNode ?? textarea,
      h('div', { class: 'row', style: 'justify-content:flex-end; margin-top:6px;' },
        composeHint, textActions,
        sendBtn,
      ),
    );
  const nextComposer = composerNode.querySelector('textarea');
  if (nextComposer && preservedComposerDraft && !nextComposer.value) {
    nextComposer.value = preservedComposerDraft;
  }

  // ----- Main transcript region — either the channel-root config-only
  // intro text, or the live/frozen transcript (unchanged legacy nodes,
  // contained by MessageViewport — see ConversationLayout.tsx).
  const mainRegion = isChatSettings
    ? { mode: 'intro', introText: 'Chat settings - shared by every session with this person. Settings were initialized once from the latest known conversation. Session histories and Copilot contexts remain separate. Save & Restart applies runtime changes to all sessions and sandboxes.' }
    : isChannelSettings
    ? {
        mode: 'intro',
        introText:
          'Channel settings · this page configures the channel and publishes new posts. ' +
          'Conversations (the bot\'s posts and their replies) live in their own threads below — ' +
          'open a thread to see its transcript and live SDK activity.',
      }
    : { mode: 'events', eventsLogNode: eventsLog, jumpButtonNode: jumpBtn };

  // ----- Details-panel tabs (Config / SDK / Context) — bodies are
  // unchanged legacy nodes; the TABS themselves are a real Fluent TabList.
  const tabsForPanel = [
    { id: 'subagents', label: 'Capabilities & behavior', bodyNode: subagentsBody },
    ...(isSettingsPage ? [] : [
      { id: 'transcript', label: 'Execution record', bodyNode: transcriptBody },
      { id: 'sdk', label: 'Advanced diagnostics (SDK)', bodyNode: sdkBody },
    ]),
    { id: 'context', label: 'Conversation instructions', bodyNode: contextBody },
    ...(membersBody && !isChatSettings ? [{ id: 'members', label: 'Members', bodyNode: membersBody }] : []),
  ];

  const selectedTitle = activeOccurrenceId
    ? activeOccurrenceSchedule?.displayName || 'Scheduled fire'
    : isTest
      ? tc.displayName || 'Test chat'
      : isChatSettings
        ? 'Chat settings'
      : isChannelSettings
        ? 'Channel setting'
        : isChannelThread || conv.personalScopeId || chatParentId
          ? conv.portalDisplayName ?? conv.displayName ?? (chatParentId ? 'Thread' : 'Channel Thread')
          : 'Production';
  const islandProps = {
    parentTitle: conversationTitle(scopeConv) || `${scopeConv.kind} conversation`,
    title: selectedTitle,
    headerActionNodes:
      isSettingsPage || (!isChannelConv && !isTest)
        ? [copyIdBtn, renameBtn]
        : [renameBtn, copyIdBtn],
    headerMetaNode: headerMeta,
    branchPills,
    dateStripNode: occurrenceStrip || dateStrip,
    main: mainRegion,
    composerNode,
    tabs: tabsForPanel,
    initialActiveTabId: activeTab,
    onTabChange: activateTab,
  };
  if (conversationShellHandle && conversationShellHost?.isConnected) {
    conversationShellHandle.update(islandProps);
  } else {
    main.innerHTML = '';
    conversationShellHost = h('div', {
      class: 'conv-island-host',
      style: 'height:100%;min-height:0;display:contents;',
    });
    main.appendChild(conversationShellHost);
    conversationShellHandle = convIsland.mountConversationShell(conversationShellHost, islandProps);
  }
  conversationDetailCleanup = () => {
    detailDisposed = true;
    raiModal?.close();
    commandInput?.dispose();
    stopPanelPoll();
    for (const event of ['visibilitychange', CONSOLE_VISIBILITY_EVENT]) {
      document.removeEventListener(event, onDetailVisibilityChange);
    }
    if (botMsgRefreshTimer) clearTimeout(botMsgRefreshTimer);
  };
  activateTab(activeTab);
}

// ---- Schedules list -------------------------------------------------

// The schedules table stores agentId in `agent.<slug>` form (the v2 binding,
// see db.ts migration v2). The /agents endpoint was split into /agents/main
// and /agents/sub in the agent-files refactor; reshape main rows into the
// { id, displayName } pair the form expects.
async function listAgentsForSchedule() {
  const mains = await get('/api/twin/agents/main');
  return mains.map((m) => ({ id: `agent.${m.slug}`, displayName: m.displayName }));
}

function isScheduleNotFoundError(err) {
  return !!(err && (err.status === 404 || err.code === 'NOT_FOUND'));
}

async function confirmDeleteSchedule(schedule) {
  const name = typeof schedule?.displayName === 'string' ? schedule.displayName.trim() : '';
  const target = name && name !== schedule.id
    ? `schedule "${name}" (${schedule.id})`
    : `schedule ${schedule.id}`;
  return await confirmDialog(`Delete ${target}?`, {
    title: 'Delete schedule?',
    confirmLabel: 'Delete',
    danger: true,
  });
}

async function renderSchedulesList() {
  const rows = await get('/api/twin/schedules');
  main.innerHTML = '';
  const page = h('div', { class: 'page console-page schedules-page' },
    h('h1', {}, 'Schedules'),
    h('div', { class: 'page-actions' },
      h('a', { href: '#/schedules/new', class: 'primary-link' }, '+ New schedule'),
    ),
    rows.length === 0
      ? h('div', { class: 'empty-state' }, 'No schedules yet.')
      : h('table', { class: 'console-table schedules-table' },
          h('thead', {}, h('tr', {},
            h('th', { class: 'col-primary' }, 'Name'),
            h('th', { class: 'col-frequency' }, 'Frequency'),
            h('th', { class: 'col-id' }, 'Agent'),
            h('th', { class: 'col-status col-script' }, 'Script'),
            h('th', { class: 'col-status' }, 'Enabled'),
            h('th', { class: 'col-status col-last-status' }, 'Last'),
            h('th', { class: 'col-time' }, 'Next'),
            h('th', { class: 'col-actions' }, ''),
          )),
          h('tbody', {},
            ...rows.map((s) => {
              let deleting = false;
              let confirmingDelete = false;
              const testBtn = h('button', {
                type: 'button',
                onclick: async () => {
                  if (deleting) return;
                  try {
                    const r = await post(`/api/twin/schedules/${encodeURIComponent(s.id)}/test`);
                    const tgt = r.target && r.target.firesAsNewPost ? ' → new channel post' : '';
                    showToast(`Test: ${r.status}${tgt}${r.script ? ` (exit=${r.script.exitCode}, ${r.script.durationMs}ms)` : ''}`);
                    navigate();
                  } catch (err) { showToast(err.message, { error: true }); }
                },
              }, 'Test now');
              const toggleBtn = h('button', {
                type: 'button',
                onclick: async () => {
                  if (deleting) return;
                  try {
                    await patch(`/api/twin/schedules/${encodeURIComponent(s.id)}`, { enabled: !s.enabled });
                    navigate();
                  } catch (err) { showToast(err.message, { error: true }); }
                },
              }, s.enabled ? 'Disable' : 'Enable');
              const deleteBtn = h('button', {
                type: 'button',
                class: 'danger',
                onclick: async () => {
                  if (deleting || confirmingDelete) return;
                  confirmingDelete = true;
                  let confirmed = false;
                  try {
                    confirmed = await confirmDeleteSchedule(s);
                  } finally {
                    confirmingDelete = false;
                  }
                  if (!confirmed || deleting) return;
                  deleting = true;
                  const rowButtons = [testBtn, toggleBtn, deleteBtn];
                  const prevDisabled = rowButtons.map((btn) => [btn, btn.disabled]);
                  for (const [btn] of prevDisabled) btn.disabled = true;
                  let removed = false;
                  try {
                    await del(`/api/twin/schedules/${encodeURIComponent(s.id)}`);
                    removed = true;
                    showToast('Schedule deleted');
                    navigate();
                  } catch (err) {
                    showToast(err.message, { error: true });
                    if (isScheduleNotFoundError(err)) {
                      removed = true;
                      navigate();
                    }
                  } finally {
                    if (!removed) {
                      deleting = false;
                      for (const [btn, wasDisabled] of prevDisabled) btn.disabled = wasDisabled;
                    }
                  }
                },
              }, 'Delete');
              return h('tr', {},
                h('td', { class: 'col-primary' },
                  h('a', { href: `#/schedules/${encodeURIComponent(s.id)}` }, s.displayName || s.id),
                  s.firesAsNewPost
                    ? h('span', { class: 'sched-badge new-post', title: 'Each fire posts a brand-new thread to the channel' }, '↗ new post')
                    : null,
                  s.coalesceLatest
                    ? h('span', { class: 'sched-badge reply', title: 'Retains only the latest queued fire while busy' }, 'coalesce')
                    : null,
                ),
                h('td', { class: 'schedule-freq col-frequency', title: s.cron },
                  h('div', { class: 'freq-human' }, cronToEnglish(s.cron)),
                  h('div', { class: 'freq-cron mono small muted' }, s.cron),
                ),
                h('td', { class: 'mono small col-id' }, s.agentId || '—'),
                h('td', { class: 'small col-status col-script' }, s.script ? '✓' : 'pure-cron'),
                h('td', { class: 'col-status' }, s.enabled ? '✓' : h('span', { class: 'muted' }, 'off')),
                h('td', { class: 'col-status col-last-status' }, s.lastStatus
                  ? h('span', { class: `status-cell ${s.lastStatus}` }, s.lastStatus)
                  : h('span', { class: 'muted' }, '—')),
                h('td', { class: 'small muted col-time' }, fmtTs(s.nextFireAt)),
                h('td', { class: 'row-actions col-actions' }, testBtn, toggleBtn, deleteBtn),
              );
            }),
          ),
        ),
  );
  main.appendChild(page);
}

// ----- cron → human-readable -------------------------------------------
//
// Best-effort translator for standard 5-field cron expressions:
//   min hour day-of-month month day-of-week
// Covers the patterns Twin schedules actually use (weekday loops, hourly
// ticks, daily/weekly digest cadences). Falls back to "cron: <expr>" for
// anything exotic so the operator still has a fingerprint.

function cronToEnglish(cron) {
  if (!cron || typeof cron !== 'string') return '—';
  const parts = cron.trim().split(/\s+/);
  if (parts.length !== 5) return `cron: ${cron}`;
  const [min, hour, dom, mon, dow] = parts;

  const time = formatCronTime(min, hour);
  const dayClause = formatCronDay(dom, mon, dow);
  // "every N minutes/hours" already implies "all day every day" — dropping
  // a redundant "daily" prefix.
  const timeIsInterval = /^every /.test(time);
  if (time && dayClause && !(timeIsInterval && dayClause === 'daily')) {
    return `${dayClause}, ${time}`;
  }
  if (time) return time;
  if (dayClause) return dayClause;
  return `cron: ${cron}`;
}

function formatCronTime(min, hour) {
  // Both wildcard
  if (min === '*' && hour === '*') return 'every minute';
  // Every N minutes
  const everyMin = /^\*\/(\d+)$/.exec(min);
  if (everyMin && hour === '*') return `every ${everyMin[1]} minutes`;
  // Every N hours
  const everyHour = /^\*\/(\d+)$/.exec(hour);
  if (min === '0' && everyHour) return `every ${everyHour[1]} hours`;
  if (hour === '*' && /^\d+$/.test(min)) return `${min} minutes past every hour`;
  // Specific time HH:MM
  if (/^\d+$/.test(min) && /^\d+$/.test(hour)) {
    const h = String(hour).padStart(2, '0');
    const m = String(min).padStart(2, '0');
    return `at ${h}:${m}`;
  }
  return '';
}

function formatCronDay(dom, mon, dow) {
  const allWild = dom === '*' && mon === '*' && dow === '*';
  if (allWild) return 'daily';
  if (dom === '*' && mon === '*' && dow !== '*') {
    return formatDow(dow);
  }
  if (dom !== '*' && mon === '*' && dow === '*') {
    return `day ${dom} of each month`;
  }
  if (dom !== '*' && mon !== '*' && dow === '*') {
    return `${monthName(mon)} ${dom}`;
  }
  // Fallback for combined / complex patterns
  return '';
}

function formatDow(dow) {
  const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const full = ['Sundays', 'Mondays', 'Tuesdays', 'Wednesdays', 'Thursdays', 'Fridays', 'Saturdays'];
  // Range like 1-5
  const range = /^(\d+)-(\d+)$/.exec(dow);
  if (range) {
    const a = Number(range[1]) % 7, b = Number(range[2]) % 7;
    if (a === 1 && b === 5) return 'weekdays';
    if (a === 0 && b === 6) return 'every day';
    return `${days[a]}–${days[b]}`;
  }
  // List like 1,3,5
  if (dow.includes(',')) {
    const items = dow.split(',').map((x) => days[Number(x) % 7]).filter(Boolean);
    if (items.length === 2 && items.includes('Sat') && items.includes('Sun')) return 'weekends';
    return items.join('/');
  }
  // Single value — full day name reads naturally ("Mondays" not "Mons")
  if (/^\d+$/.test(dow)) return full[Number(dow) % 7];
  return `dow=${dow}`;
}

function monthName(mon) {
  const months = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  if (/^\d+$/.test(mon)) return months[Number(mon)] || `month ${mon}`;
  return `month ${mon}`;
}

async function renderScheduleDetail(id) {
  const [row, conversations, agents] = await Promise.all([
    get(`/api/twin/schedules`).then((rows) => rows.find((r) => r.id === id)),
    get('/api/twin/conversations'),
    listAgentsForSchedule(),
  ]);
  if (!row) {
    main.innerHTML = '';
    main.appendChild(h('div', { class: 'page console-page schedule-form' }, h('div', { class: 'empty-state' }, 'Schedule not found')));
    return;
  }
  renderScheduleForm(row, conversations, agents);
}

function renderScheduleForm(existing, conversations = null, agents = null, prefillConvId = null) {
  (async () => {
    if (conversations === null) conversations = await get('/api/twin/conversations');
    conversations = conversations.filter(c => !c.isChatSettings);
    if (agents === null) agents = await listAgentsForSchedule();
    const isNew = !existing;
    const v = existing || {
      conversationId: prefillConvId || conversations[0]?.id || '',
      agentId: agents[0]?.id || 'agent.default',
      displayName: '',
      cron: '0 9 * * 1-5',
      prompt: 'Daily reminder fired at {{ts}}.\nWhat should I focus on today?',
      script: '',
      scriptShell: 'pwsh',
      scriptCwd: '',
      scriptTimeoutMs: 30000,
      skipIfEmpty: 1,
      skipIfFailed: 1,
      coalesceLatest: 0,
      enabled: 1,
      postMode: 'default',
    };

    main.innerHTML = '';
    const hasScript = !!(v.script && v.script.trim());

    // ---- channel new-post vs reply-in-thread target ----
    const isThreadId = (id) => typeof id === 'string' && channelScopeIdOf(id) !== null;
    const convKindOf = (id) => (conversations.find((c) => c.id === id) || {}).kind || 'unknown';
    const isChatTarget = (id) => ['personal', 'groupChat'].includes(convKindOf(id));
    let chatPostModeChanged = false;
    const chatPostModeSelect = h('select', { name: 'chatPostMode' },
      ...[
        ['current', 'Selected conversation'],
        ['main', 'Main chat'],
        ['new_thread', 'New message thread each fire'],
      ].map(([value, label]) => h('option', {
        value, ...(value === (v.chatPostMode || 'current') ? { selected: '' } : {}),
      }, label)),
    );
    const chatPostModeField = field('Chat posting mode', chatPostModeSelect);
    chatPostModeField.style.display = isChatTarget(v.conversationId) ? '' : 'none';
    const convLabel = (c) => {
      const name = c.displayName || `(unnamed ${c.kind})`;
      if (c.kind === 'channel') {
        if (isThreadId(c.id)) {
          const mid = c.id.split(';messageid=')[1] || '';
          return `↳ thread ${mid.slice(-6)} · ${name}`;
        }
        return `# ${name} (channel root)`;
      }
      if (c.chatParentId || c.parentChatId) return `↳ ${name} (message thread)`;
      return name;
    };
    // Saving retains a tool-configured new-post override, even for thread targets.
    const postTargetHint = (convId) => {
      const kind = convKindOf(convId);
      if (kind === 'channel') {
        if (!isThreadId(convId) || v.postMode === 'new_post') {
          return h('div', { class: 'post-target-hint' },
            h('span', { class: 'sched-badge new-post' }, '↗ new post'),
            h('span', { class: 'small muted' }, ' Each fire starts a brand-new post (a fresh thread) in this channel.'),
          );
        }
        return h('div', { class: 'post-target-hint' },
          h('span', { class: 'sched-badge reply' }, '↳ reply'),
          h('span', { class: 'small muted' }, ' Each fire replies into this existing thread.'),
        );
      }
      if (isChatTarget(convId) && chatPostModeSelect.value !== 'current') {
        return h('div', { class: 'post-target-hint' },
          h('span', { class: 'small muted' }, chatPostModeSelect.value === 'new_thread'
            ? 'Each fire starts a new message thread in this chat.'
            : 'Each fire posts into the main chat for this conversation.'),
        );
      }
      if (isChatTarget(convId) && conversations.some(c => c.id === convId && (c.chatParentId || c.parentChatId))) {
        return h('div', { class: 'post-target-hint' },
          h('span', { class: 'small muted' }, 'Each fire replies into this message thread.'),
        );
      }
      return h('div', { class: 'post-target-hint' },
        h('span', { class: 'small muted' },
          kind === 'personal' ? 'Posts into this 1:1 session each time it fires.'
          : kind === 'groupChat' ? 'Posts into this group chat each time it fires.'
          : 'Posts into this conversation each time it fires.'),
      );
    };
    const postTargetSlot = h('div', { class: 'post-target-slot' }, postTargetHint(v.conversationId));

    const page = h('div', { class: 'page form console-page schedule-form' },
      h('h1', {}, isNew ? 'New schedule' : (v.displayName || 'Schedule')),

      field('Display name',
        h('input', { type: 'text', name: 'displayName', value: v.displayName || '', placeholder: 'Short label shown in lists' })),

      h('div', { class: 'field-row' },
        field('Conversation', h('select', { name: 'conversationId' },
          ...conversations.map((c) => h('option', {
            value: c.id,
            ...(c.id === v.conversationId ? { selected: '' } : {}),
          }, convLabel(c))),
        )),
        field('Agent', h('select', { name: 'agentId' },
          ...agents.map((a) => h('option', {
            value: a.id,
            ...(a.id === v.agentId ? { selected: '' } : {}),
          }, a.displayName)),
        )),
      ),

      field('Where it posts', postTargetSlot,
        v.postMode === 'new_post'
          ? 'Stored new-post mode is retained when saving. Channel targets start a new post even when a thread is selected.'
          : 'Determined by the conversation above — pick the channel root for a new post, or a thread to reply in it.'),
      chatPostModeField,

      (() => {
        const cronInput = h('input', {
          type: 'text', name: 'cron', value: v.cron, class: 'mono', placeholder: '0 9 * * 1-5',
        });
        const preview = h('div', { class: 'cron-preview small' }, cronToEnglish(v.cron));
        cronInput.addEventListener('input', () => { preview.textContent = cronToEnglish(cronInput.value); });
        return field('Cron expression', cronInput,
          h('div', {},
            preview,
            h('div', { class: 'small muted', style: 'margin-top:2px;' },
              '5 fields: min hour dom mon dow · examples: `* * * * *` every minute, `0 9 * * 1-5` weekdays 9am'),
          ),
        );
      })(),

      field('Prompt template',
        h('textarea', { name: 'prompt' }, v.prompt),
        'Substitutions: {{output}} (script stdout), {{stderr}}, {{exit_code}}, {{ts}}, {{schedule_name}}'),

      h('details', { class: 'script-gate', ...(hasScript ? { open: '' } : {}) },
        h('summary', {},
          'Optional script gate',
          h('span', { class: 'gate-hint' }, hasScript ? '(configured)' : '— skip dispatch unless a shell command succeeds / emits output'),
        ),
        field('Shell command',
          h('textarea', { name: 'script', placeholder: 'Get-Random -Min 1 -Max 100' }, v.script || ''),
          'Stdout fills {{output}} in the prompt template. Useful for conditional dispatch.'),
        h('div', { class: 'field-row-3' },
          field('Shell', h('select', { name: 'scriptShell' },
            ...['pwsh', 'cmd', 'bash', 'sh'].map((sh) =>
              h('option', { value: sh, ...(sh === v.scriptShell ? { selected: '' } : {}) }, sh),
            ),
          )),
          field('Cwd', h('input', { type: 'text', name: 'scriptCwd', value: v.scriptCwd || '', placeholder: 'defaults to home' })),
          field('Timeout (ms)', h('input', { type: 'number', name: 'scriptTimeoutMs', value: v.scriptTimeoutMs, min: 1000, step: 1000 })),
        ),
        h('div', { class: 'check-row' },
          h('label', { class: 'check' },
            h('input', { type: 'checkbox', name: 'skipIfEmpty', ...(v.skipIfEmpty ? { checked: '' } : {}) }),
            h('span', {}, 'Skip dispatch when script output is empty'),
          ),
          h('label', { class: 'check' },
            h('input', { type: 'checkbox', name: 'skipIfFailed', ...(v.skipIfFailed ? { checked: '' } : {}) }),
            h('span', {}, 'Skip dispatch when script exits non-zero'),
          ),
        ),
      ),

      h('div', { class: 'check-row', style: 'margin-top:8px;' },
        h('label', { class: 'check' },
          h('input', { type: 'checkbox', name: 'coalesceLatest', ...(v.coalesceLatest ? { checked: '' } : {}) }),
          h('span', {}, 'Coalesce queued fires while busy (retain only latest successor; scriptless existing conversations only)'),
        ),
      ),

      h('p', { class: 'small muted' },
        'Saving authorizes the displayed task content as Owner. List Enable/Disable does not change tool authority.'),
      h('div', { class: 'form-footer' },
        h('label', { class: 'check' },
          h('input', { type: 'checkbox', name: 'enabled', ...(v.enabled ? { checked: '' } : {}) }),
          h('span', {}, 'Enabled'),
        ),
        h('div', { class: 'form-actions' },
          !isNew && h('button', { class: 'danger', onclick: () => deleteIt() }, 'Delete'),
          h('a', { href: '#/schedules', class: 'small' }, 'cancel'),
          !isNew && h('button', { class: 'secondary', onclick: () => testNow() }, 'Test now'),
          h('button', { class: 'primary', onclick: () => save() }, isNew ? 'Create' : 'Save'),
        ),
      ),

      existing && existing.lastStatus && h('div', { style: 'margin-top:24px' },
        h('h3', {}, 'Last run'),
        h('div', { class: 'small' }, `Status: `, h('span', { class: `status-cell ${existing.lastStatus}` }, existing.lastStatus)),
        h('div', { class: 'small' }, `Fired at: ${fmtTs(existing.lastFiredAt)}`),
        existing.lastOutput && h('div', {},
          h('div', { class: 'small muted' }, 'Last stdout:'),
          h('div', { class: 'code-block' }, existing.lastOutput),
        ),
        existing.lastError && h('div', {},
          h('div', { class: 'small muted' }, 'Last error:'),
          h('div', { class: 'code-block' }, existing.lastError),
        ),
      ),
    );
    main.appendChild(page);
    let savedDraft;
    let saving = false;
    let deleting = false;
    const draftStatus = h('span', { class: 'small muted', role: 'status' });
    const isDirty = () => saving || JSON.stringify(collect()) !== savedDraft;
    const refreshDraft = () => { draftStatus.textContent = isDirty() ? '● unsaved' : ''; };
    page.querySelector('.form-footer').appendChild(draftStatus);
    page.addEventListener('input', refreshDraft);
    page.addEventListener('change', refreshDraft);
    registerUnsavedForm(page, isDirty);

    // Re-render the derived post-target hint when the selected conversation
    // changes, so the new-post / reply / chat label matches the picked target.
    const convSelectEl = main.querySelector('[name=conversationId]');
    const scriptEl = main.querySelector('[name=script]');
    const coalesceEl = main.querySelector('[name=coalesceLatest]');
    const refreshCoalesceControl = () => {
      if (!coalesceEl) return;
      const selectedConvId = convSelectEl ? convSelectEl.value : v.conversationId;
      const kind = convKindOf(selectedConvId);
      const isNewPostTarget = (kind === 'channel' && (!isThreadId(selectedConvId) || v.postMode === 'new_post'));
      const isNewThreadTarget = isChatTarget(selectedConvId) && chatPostModeSelect.value === 'new_thread';
      const hasCurrentScript = !!(scriptEl && typeof scriptEl.value === 'string' && scriptEl.value.trim());
      const supported = !isNewPostTarget && !isNewThreadTarget && !hasCurrentScript;
      coalesceEl.disabled = !supported;
      if (!supported) coalesceEl.checked = false;
    };
    const refreshPostTarget = () => {
      chatPostModeField.style.display = isChatTarget(convSelectEl.value) ? '' : 'none';
      postTargetSlot.replaceChildren(postTargetHint(convSelectEl.value));
      refreshCoalesceControl();
    };
    if (convSelectEl) {
      convSelectEl.addEventListener('change', () => {
        chatPostModeChanged = true;
        refreshPostTarget();
      });
    }
    chatPostModeSelect.addEventListener('change', () => {
      chatPostModeChanged = true;
      refreshPostTarget();
    });
    if (scriptEl && typeof scriptEl.addEventListener === 'function') scriptEl.addEventListener('input', refreshCoalesceControl);
    refreshCoalesceControl();
    savedDraft = JSON.stringify(collect());

    function collect() {
      const form = page;
      const selectedConvId = form.querySelector('[name=conversationId]').value;
      const coalesceInput = form.querySelector('[name=coalesceLatest]');
      return {
        conversationId: selectedConvId,
        agentId: form.querySelector('[name=agentId]').value,
        displayName: form.querySelector('[name=displayName]').value,
        cron: form.querySelector('[name=cron]').value.trim(),
        prompt: form.querySelector('[name=prompt]').value,
        script: form.querySelector('[name=script]').value,
        scriptShell: form.querySelector('[name=scriptShell]').value,
        scriptCwd: form.querySelector('[name=scriptCwd]').value,
        scriptTimeoutMs: Number(form.querySelector('[name=scriptTimeoutMs]').value),
        skipIfEmpty: form.querySelector('[name=skipIfEmpty]').checked,
        skipIfFailed: form.querySelector('[name=skipIfFailed]').checked,
        coalesceLatest: !!(coalesceInput && !coalesceInput.disabled && coalesceInput.checked),
        enabled: form.querySelector('[name=enabled]').checked,
        ...(chatPostModeChanged && isChatTarget(selectedConvId)
          ? { chatPostMode: chatPostModeSelect.value } : {}),
        ...(selectedConvId !== v.conversationId && !isChatTarget(selectedConvId) && v.postMode === 'new_thread'
          ? { postMode: 'default' } : {}),
        ...(existing ? { toolAuthorizationVersion: existing.toolAuthorizationVersion } : {}),
      };
    }

    async function save() {
      if (saving || deleting) return;
      const body = collect();
      let saved = false;
      saving = true;
      const controls = [...page.querySelectorAll('input, select, textarea, button')].map(control => [control, control.disabled]);
      for (const [control] of controls) control.disabled = true;
      try {
        if (isNew) await post('/api/twin/schedules', body);
        else await patch(`/api/twin/schedules/${encodeURIComponent(existing.id)}`, body);
        savedDraft = JSON.stringify(body);
        saved = true;
        showToast(`saved`);
      } catch (err) { showToast(err.message, { error: true }); }
      finally {
        saving = false;
        for (const [control, disabled] of controls) control.disabled = disabled;
        refreshDraft();
      }
      if (saved && page.isConnected) window.location.hash = '#/schedules';
    }
    async function testNow() {
      if (saving || deleting) return;
      try {
        const r = await post(`/api/twin/schedules/${encodeURIComponent(existing.id)}/test`);
        const tgt = r.target && r.target.firesAsNewPost ? ' → new channel post' : '';
        showToast(`status=${r.status}${tgt}${r.script ? ` (exit=${r.script.exitCode}, ${r.script.durationMs}ms)` : ''}`);
      } catch (err) { showToast(err.message, { error: true }); }
    }
    async function deleteIt() {
      if (saving || deleting) return;
      deleting = true;
      let confirmed = false;
      try {
        confirmed = await confirmDeleteSchedule(existing);
      } finally {
        if (!confirmed) deleting = false;
      }
      if (!confirmed) return;
      const controls = [...page.querySelectorAll('input, select, textarea, button')].map(control => [control, control.disabled]);
      for (const [control] of controls) control.disabled = true;
      let removed = false;
      try {
        await del(`/api/twin/schedules/${encodeURIComponent(existing.id)}`);
        removed = true;
        savedDraft = JSON.stringify(collect());
        refreshDraft();
        showToast('Schedule deleted');
        if (page.isConnected) window.location.hash = '#/schedules';
      } catch (err) {
        showToast(err.message, { error: true });
        if (isScheduleNotFoundError(err)) {
          removed = true;
          savedDraft = JSON.stringify(collect());
          refreshDraft();
          if (page.isConnected) window.location.hash = '#/schedules';
        }
      } finally {
        if (!removed) {
          deleting = false;
          for (const [control, disabled] of controls) control.disabled = disabled;
        }
      }
    }
  })();
}


function restartOutcome(result) {
  if (!result) return 'restart cancelled. Existing workers still need a restart to apply settings.';
  if (!result.hadRunningWorker) return 'no running worker; the next message will use the saved settings.';
  const interrupted = Array.isArray(result.interrupted)
    ? result.interrupted.length
    : (Number(result.interruptedCount) || 0);
  if (interrupted > 0) {
    const nativeCount = Array.isArray(result.interrupted)
      ? result.interrupted.filter(item => item && item.native).length
      : 0;
    const detail = nativeCount > 0
      ? `${interrupted} active turn${interrupted === 1 ? '' : 's'} interrupted (${nativeCount} native follow-up${nativeCount === 1 ? '' : 's'}; not auto-resumed)`
      : `${interrupted} active turn${interrupted === 1 ? '' : 's'} interrupted (not auto-resumed)`;
    return `worker(s) restarted; ${detail}`;
  }
  return 'worker(s) restarted';
}

// ---- Form field helper ------------------------------------------------

let nextFieldId = 0;
function field(label, control, help) {
  const labelable = control.matches('input, select, textarea');
  if (labelable && !control.id) control.id = `form-field-${++nextFieldId}`;
  const helpId = labelable && help ? `${control.id}-help` : null;
  if (helpId) control.setAttribute('aria-describedby', [control.getAttribute('aria-describedby'), helpId].filter(Boolean).join(' '));
  return h('div', { class: 'field' },
    label && (labelable ? h('label', { for: control.id }, label) : h('div', {}, label)),
    control,
    help && h('div', { class: 'help', ...(helpId ? { id: helpId } : {}) }, help),
  );
}

// ---- Agents (FS-backed, sidebar + cached Monaco shell) ---------------

const NEW_SUB_AGENT_TEMPLATE = `---
slug: __SLUG__
displayName: New sub-agent
description: One sentence describing what this sub-agent specializes in.
machineId: REPLACE-WITH-MACHINE-ID
workspaceDir: C:/path/to/workspace
model: claude-opus-4-7
agentMode: autopilot
oneshot: false
enabled: true
skills: []
---

# Identity

You are ... (describe what this sub-agent does).

## Constraints

- Cite sources for every fact.
- Be concise.
`;

async function renderAgentSubNew() {
  disposeAgentsShell();
  main.innerHTML = '';
  main.appendChild(h('div', { class: 'page form console-page agent-form-page' },
    h('h1', {}, 'New sub-agent'),
    h('div', { class: 'small muted', style: 'margin-bottom:12px' },
      'The slug is the filename (without .md) and the id main agent uses when dispatching. ',
      'Lowercase, dots/dashes/underscores. Example: ',
      h('code', {}, 'sub.calendar-q'),
    ),
    field('Slug',
      h('input', { type: 'text', id: 'new-sub-slug', class: 'mono', placeholder: 'sub.your-slug' }),
      'Will create agents/sub/<slug>.md'),
    h('div', { class: 'form-actions' },
      h('button', { class: 'primary', onclick: async () => {
        const slug = document.getElementById('new-sub-slug').value.trim();
        if (!slug || !/^[a-zA-Z0-9._-]+$/.test(slug)) {
          showToast('slug must be alphanumeric/./-/_ only', { error: true });
          return;
        }
        const probe = await fetch(withBase(`/api/twin/agents/sub/${encodeURIComponent(slug)}`));
        if (probe.ok) {
          showToast('that slug already exists', { error: true });
          return;
        }
        const raw = NEW_SUB_AGENT_TEMPLATE.replace('__SLUG__', slug);
        try {
          await api('PUT', `/api/twin/agents/sub/${encodeURIComponent(slug)}`, { raw });
          showToast('created — edit and save');
          window.location.hash = `#/agents/sub/${encodeURIComponent(slug)}`;
        } catch (err) {
          showToast(err.message, { error: true });
        }
      } }, 'Create'),
      h('a', { href: '#/agents', class: 'small', style: 'margin-left:auto' }, 'cancel'),
    ),
  ));
}

// Bindings management page. A binding pins a portable Copilot custom-agent
// profile (.github/agents/<name>.md) living on a remote machine+folder to the
// dynamic (machineId, workspaceDir) coordinates Twin owns. Profiles are
// authored and maintained OUTSIDE Twin (in the owning repos); Twin only scans
// a folder over terminus to DETECT and PICK profiles, binds a discovered one,
// and toggles/deletes existing bindings. It never authors profile files.
async function renderAgentBindings() {
  disposeAgentsShell();
  main.innerHTML = '';
  const page = h('div', { class: 'page console-page bindings-page' });
  main.appendChild(page);
  page.appendChild(h('h1', {}, 'Bound sub-agents'));
  page.appendChild(h('div', { class: 'small muted', style: 'margin-bottom:12px' },
    'Bind a portable ', h('code', {}, '.github/agents/<name>.md'), ' profile (on any terminus machine) ',
    'to a working directory. Twin scans the folder, merges discovered profiles into the sub-agent roster, ',
    'and you allow them per-chat like any other sub-agent.'));

  async function reload() {
    const [machines, bindings] = await Promise.all([
      get('/api/twin/terminus/machines').then((r) => r.machines || []).catch(() => []),
      get('/api/twin/agents/bindings').catch(() => []),
    ]);
    renderBody(machines, bindings);
  }

  function renderBody(machines, bindings) {
    page.querySelectorAll('.bindings-body').forEach((n) => n.remove());
    const body = h('div', { class: 'bindings-body' });
    page.appendChild(body);

    // ---- existing bindings table ----
    body.appendChild(h('h3', {}, 'Existing bindings ',
      h('button', { class: 'small', style: 'margin-left:8px', onclick: async () => {
        try { await api('POST', '/api/twin/agents/bindings/refresh'); showToast('re-scanned'); await reload(); }
        catch (err) { showToast(err.message, { error: true }); }
      } }, '↻ Re-scan')));
    if (bindings.length === 0) {
      body.appendChild(h('div', { class: 'small muted' }, '(none yet)'));
    } else {
      const rows = bindings.map((b) => h('tr', {},
        h('td', { class: 'col-primary' }, b.name),
        h('td', { class: 'mono small col-id', style: 'cursor:pointer', title: 'Click to copy binding id\n' + b.id,
          onclick: () => { try { navigator.clipboard.writeText(b.id); showToast('id copied'); } catch (_) {} } }, b.id),
        h('td', { class: 'mono small col-id' }, b.machineId),
        h('td', { class: 'mono small col-id' }, b.workspaceDir),
        h('td', { class: 'mono small col-id' }, b.model || '—'),
        h('td', { class: 'col-status' }, h('span', { class: 'status-pill ' + (b.scanState === 'resolved' ? 'ok' : b.scanState === 'error' ? 'bad' : ''), title: b.scanError || '' }, b.scanState)),
        h('td', { class: 'col-status' }, h('button', {
          class: 'small',
          style: b.defaultOn ? 'background:var(--ok-bg);color:var(--ok-fg);border-color:var(--ok-fg)' : '',
          title: b.defaultOn
            ? 'Default-on: this sub-agent is available in every chat without a per-chat opt-in. Click to make it opt-in only.'
            : 'Opt-in only. Click to make default-on — available in every chat with no per-chat allowlist step.',
          onclick: async () => {
            try { await api('PATCH', `/api/twin/agents/bindings/${encodeURIComponent(b.id)}`, { defaultOn: !b.defaultOn }); await reload(); }
            catch (err) { showToast(err.message, { error: true }); }
          },
        }, b.defaultOn ? 'On' : 'Off')),
        h('td', { class: 'row-actions col-actions' },
          h('button', { class: 'small', onclick: async () => {
            try { await api('PATCH', `/api/twin/agents/bindings/${encodeURIComponent(b.id)}`, { enabled: !b.enabled }); await reload(); }
            catch (err) { showToast(err.message, { error: true }); }
          } }, b.enabled ? 'Disable' : 'Enable'),
          h('button', { class: 'small danger', style: 'margin-left:6px', onclick: async () => {
            if (!await confirmDialog(`Delete binding "${b.name}"? The .md file is not touched.`)) return;
            try { await api('DELETE', `/api/twin/agents/bindings/${encodeURIComponent(b.id)}`); await reload(); }
            catch (err) { showToast(err.message, { error: true }); }
          } }, 'Delete'),
        ),
      ));
      body.appendChild(h('table', { class: 'data-table console-table bindings-table' },
        h('thead', {}, h('tr', {},
          h('th', { class: 'col-primary' }, 'Profile'), h('th', { class: 'col-id' }, 'Id'), h('th', { class: 'col-id' }, 'Machine'), h('th', { class: 'col-id' }, 'Folder'),
          h('th', { class: 'col-id' }, 'Model'), h('th', { class: 'col-status' }, 'Scan'), h('th', { class: 'col-status', title: 'Available in every chat without a per-chat opt-in' }, 'Default'), h('th', { class: 'col-actions' }, ''))),
        h('tbody', {}, ...rows)));
    }

    // ---- create binding: scan a folder ----
    body.appendChild(h('h3', { style: 'margin-top:24px' }, 'Bind a profile from a folder'));
    if (machines.length === 0) {
      body.appendChild(h('div', { class: 'small muted' }, 'No terminus machines available (is terminus enabled?).'));
      return;
    }
    const machineSel = h('select', { class: 'mono' }, ...machines.map((m) =>
      h('option', { value: m.machineId }, `${m.identity?.name || m.hostname || m.machineId}${m.online === false ? ' (offline)' : ''}`)));
    const folderInput = h('input', { type: 'text', class: 'mono', placeholder: 'C:/path/to/workspace', style: 'width:340px' });
    const scanResults = h('div', { class: 'scan-results', style: 'margin-top:10px' });

    body.appendChild(h('div', { class: 'form-row' }, h('label', {}, 'Machine'), machineSel));
    body.appendChild(h('div', { class: 'form-row' }, h('label', {}, 'Folder'), folderInput,
      h('button', { class: 'primary', style: 'margin-left:8px', onclick: async () => {
        const machineId = machineSel.value;
        const cwd = folderInput.value.trim();
        if (!cwd) { showToast('enter a folder', { error: true }); return; }
        scanResults.innerHTML = '';
        scanResults.appendChild(h('div', { class: 'small muted' }, 'scanning…'));
        try {
          const r = await get(`/api/twin/terminus/agents?machineId=${encodeURIComponent(machineId)}&cwd=${encodeURIComponent(cwd)}`);
          renderScan(machineId, cwd, r.agents || []);
        } catch (err) {
          scanResults.innerHTML = '';
          scanResults.appendChild(h('div', { class: 'small', style: 'color:var(--danger)' }, err.message));
        }
      } }, 'Scan')));
    body.appendChild(scanResults);

    function renderScan(machineId, cwd, agents) {
      scanResults.innerHTML = '';
      scanResults.appendChild(h('div', { class: 'small muted' }, `${agents.length} profile(s) in ${cwd}/.github/agents`));
      for (const a of agents) {
        scanResults.appendChild(h('div', { class: 'scan-row', style: 'margin:6px 0' },
          h('span', { class: 'mono' }, a.name || a.slug),
          a.description && h('span', { class: 'small muted', style: 'margin-left:8px' }, a.description),
          h('button', { class: 'small', style: 'margin-left:10px', onclick: async () => {
            try {
              const res = await api('POST', '/api/twin/agents/bindings', { name: a.slug, machineId, workspaceDir: cwd });
              showToast(res.scanError ? `bound (scan warning: ${res.scanError})` : 'bound', { error: !!res.scanError });
              await reload();
            } catch (err) { showToast(err.message, { error: true }); }
          } }, 'Bind')));
      }
    }
  }

  await reload();
}

// section: 'index' | 'main' | 'sub-contract' | 'sub'
// slug: required for 'main' and 'sub'
async function renderAgents({ section, slug }) {
  const hash = location.hash;
  // Build the shell once and cache. Sidebar reflects current section/slug.
  if (!agentsShell) {
    main.innerHTML = '';
    const [monaco, { renderSourceMarkdown }] = await Promise.all([
      window.loadMonaco(),
      import('./source-markdown.js'),
    ]);
    if (hash !== location.hash) return;
    if (!agentsShell) {
      agentsShell = buildAgentsShell(monaco, renderSourceMarkdown);
      main.appendChild(agentsShell.container);
    }
  }
  const shell = agentsShell;
  await refreshAgentsSidebar({ section, slug });
  if (agentsShell !== shell || hash !== location.hash) return;
  await loadAgentEditor({ section, slug });
}

// ---- main-agent "Session config" override form ------------------------
//
// The agents/main/<slug>.md frontmatter holds the DEFAULTS (hand-editable in
// the Monaco buffer next to this form). This form edits a SEPARATE per-slug
// OVERRIDE layer via GET/PUT /api/twin/agents/main/:slug/overrides — it never
// touches the .md buffer. Each control is tri-state: "— inherit" (no override;
// the default shown in the hint applies) vs an explicit override value. The
// `effective` value the worker uses = default with the override layered on
// top. Changes PUT immediately; onSaved() surfaces the restart reminder.

// Field descriptors. `kind` drives the control + (de)serialization of the
// override value. Keep the key set in sync with OVERRIDABLE_MAIN_KEYS
// (server: agent-files/index.ts). Keep `workspaceDir` first and `model` second
// inside the first group so tests and muscle memory stay stable.
const SESSION_CONFIG_GROUPS = [
  { title: 'Workspace & model', fields: [
    { key: 'workspaceDir', kind: 'dir' },
    { key: 'model', kind: 'text', placeholder: 'opus / sonnet / haiku or full id' },
    { key: 'agentMode', kind: 'enum', values: ['interactive', 'plan', 'autopilot', 'shell'] },
    { key: 'contextTier', kind: 'model-enum' },
    { key: 'reasoningEffort', kind: 'model-enum' },
  ] },
  { title: 'Tools & schedules', fields: [
    { key: 'manageScheduleEnabled', kind: 'bool' },
    { key: 'availableTools', kind: 'list' },
    { key: 'excludedTools', kind: 'list' },
  ] },
  { title: 'Scope & discovery', fields: [
    { key: 'enableConfigDiscovery', kind: 'bool' },
    { key: 'skillDirectories', kind: 'list' },
    { key: 'instructionDirectories', kind: 'list' },
    { key: 'disabledSkills', kind: 'list' },
    { key: 'configDir', kind: 'text' },
  ] },
];

// Load the live catalog before rendering model choices. The text input remains
// available if discovery fails, so an owner can still enter a model id manually.
async function openModelPickerModal(inputEl, modelCatalog) {
  let handle;
  const useModel = (id) => {
    inputEl.value = id;
    inputEl.dispatchEvent(new Event('change', { bubbles: true }));
    handle?.close();
  };
  const body = h('div', { class: 'model-picker' }, h('div', { class: 'small muted' }, 'Loading from Copilot CLI…'));
  handle = openModal({
    title: 'Available Copilot models',
    subtitle: 'Live model, context-tier, and reasoning-effort capabilities for the authenticated Copilot account.',
    bodyNode: body,
    width: '680px',
  });
  try {
    const models = await modelCatalog.load();
    const fallbackNotice = modelCatalog.source === 'fallback'
      ? h('div', { class: 'small', style: 'color:var(--warn);margin-bottom:8px' },
          `Live catalog unavailable; showing the built-in fallback. ${modelCatalog.error.message}`)
      : null;
    body.replaceChildren(...(fallbackNotice ? [fallbackNotice] : []), h('div', { class: 'mp-list' },
      ...models.map((model) => h('button', {
          type: 'button',
          class: 'mp-item',
          title: `Use ${model.id}`,
          onclick: () => useModel(model.id),
        },
        h('span', { class: 'mp-id mono' }, model.id),
        h('span', { class: 'mp-label' }, model.name),
        h('span', { class: 'mp-meta muted' }, modelCapabilitySummary(model)))),
    ));
  } catch (err) {
    body.replaceChildren(h('div', { class: 'small', style: 'color:var(--danger)' },
      `Unable to load models: ${err.message}`));
  }
  return handle;
}

// The inline "ⓘ models" affordance shown next to the Session-config model box.
function buildModelPickerTag(inputEl, modelCatalog) {
  const open = (e) => {
    e.preventDefault();
    e.stopPropagation();
    void openModelPickerModal(inputEl, modelCatalog);
  };
  return h('button', {
    class: 'sc-model-help', type: 'button',
    title: 'Browse models available from Copilot CLI',
    onclick: open,
  }, 'ⓘ models');
}

function fmtDefault(v) {
  if (v === undefined || v === null) return '(unset)';
  if (Array.isArray(v)) return v.length ? '[' + v.join(', ') + ']' : '(empty)';
  if (typeof v === 'object') return JSON.stringify(v);
  return String(v);
}

// Build the "Session config" override form. Supports `presentation: 'inline'`
// (used inside Settings and standalone forms) and `presentation: 'drawer'`
// (slide-over drawer on desktop, bottom sheet on mobile in System Prompt).
// Returns { details, panel, load(slug), setVisible(bool), open(), close(), dispose() }.
function buildSessionConfigForm({ onSaved, onState, groups = SESSION_CONFIG_GROUPS, title = 'Main session settings', allowClearAll = true, presentation = 'inline' }) {
  const isDrawer = presentation === 'drawer';
  const instanceId = `sc-${(buildSessionConfigForm._seq = (buildSessionConfigForm._seq || 0) + 1)}`;
  const fieldLabels = {
    workspaceDir: 'Workspace folder',
    model: 'Model',
    agentMode: 'Agent mode',
    contextTier: 'Context tier',
    reasoningEffort: 'Thinking effort',
    manageScheduleEnabled: 'Self-scheduled reminders',
    availableTools: 'Allowed tools',
    excludedTools: 'Excluded tools',
    enableConfigDiscovery: 'Config discovery',
    skillDirectories: 'Skill directories',
    instructionDirectories: 'Instruction directories',
    disabledSkills: 'Disabled skills',
    configDir: 'Copilot config directory',
  };
  const labelFor = (field) => field.label || fieldLabels[field.key] || field.key;
  const state = {
    slug: null,
    defaults: {},
    overrides: {},
    ready: false,
    saving: false,
  };
  let loadVersion = 0;
  let savingDone = Promise.resolve();
  const controls = {}; // key -> { el, inputEl, render(), renderMeta(), row }
  const modelCatalog = createModelCatalogLoader(
    () => get('/api/twin/copilot-models'),
    () => renderAll(),
    FALLBACK_COPILOT_MODELS,
  );
  const allFields = groups.flatMap((g) => g.fields);

  function selectedModel() {
    const id = state.overrides.model ?? state.defaults.model;
    return selectModelCapabilities(modelCatalog.models, id, modelCatalog.source);
  }

  function modelOptions(key) {
    const current = state.overrides[key] === undefined ? '' : String(state.overrides[key]);
    return modelSettingOptions(selectedModel(), key, current);
  }

  // Persist a single key change (value === undefined clears the override).
  async function commit(key, value) {
    if (!state.slug || !state.ready || state.saving) return;
    let cleared = [];
    await persist(current => {
      const next = { ...current };
      if (value === undefined) delete next[key];
      else next[key] = value;
      if (key === 'model' && modelCatalog.source === 'live') {
        const targetModelId = next.model ?? state.defaults.model;
        const targetModel = selectModelCapabilities(modelCatalog.models, targetModelId, 'live');
        const reconciled = reconcileModelOverrides(next, targetModel, state.defaults);
        cleared = reconciled.cleared;
        return reconciled.overrides;
      }
      return next;
    }, () => {
      const base = value === undefined ? 'Reset to default' : 'Saved';
      if (!cleared.length) return base;
      const labels = { reasoningEffort: 'Thinking effort', contextTier: 'Context tier' };
      const summary = cleared.map(({ key: fieldKey, value: fieldVal }) => `${labels[fieldKey] || fieldKey} (${fieldVal})`).join(', ');
      return `${base} — cleared unsupported ${summary}`;
    });
  }

  async function persist(selection, message) {
    if (!state.slug || !state.ready || state.saving) return;
    const version = loadVersion;
    const slug = state.slug;
    let finishSave;
    savingDone = new Promise(resolve => { finishSave = resolve; });
    state.saving = true;
    body.disabled = true;
    if (clearBtn) clearBtn.disabled = true;
    try {
      const resp = await updateMainOverrides(slug, selection, () => version === loadVersion);
      if (!resp || version !== loadVersion) return;
      state.defaults = resp.defaults || {};
      state.overrides = resp.overrides || {};
      const resolvedMessage = typeof message === 'function' ? message() : message;
      showToast(resolvedMessage);
      onSaved?.();
      loadStatus.textContent = `${resolvedMessage}. New sessions use it. Use Restart Copilot to update existing main sessions; this interrupts work in progress.`;
      loadStatus.hidden = false;
      loadStatus.setAttribute('role', 'status');
      syncDrawerStatus();
    } catch (err) {
      showToast(err.message, { error: true });
      loadStatus.textContent = `Not saved: ${err.message}. Try the change again.`;
      loadStatus.hidden = false;
      loadStatus.setAttribute('role', 'alert');
      syncDrawerStatus();
    } finally {
      state.saving = false;
      body.disabled = !state.ready;
      renderAll();
      finishSave();
    }
  }

  function makeControl(field, inputId) {
    const { key, kind } = field;
    let el;
    let inputEl;
    let render;
    if (kind === 'text' || kind === 'dir') {
      const input = h('input', { id: inputId, type: 'text', class: 'sc-input mono' });
      input.addEventListener('change', () => {
        const v = input.value.trim();
        commit(key, v === '' ? undefined : v);
      });
      inputEl = input;
      if (kind === 'dir') {
        // Same picker the Context tab and Settings use; selecting commits
        // straight away, like typing a path and leaving the field.
        const browse = h('button', { type: 'button', class: 'small ghost' }, 'Browse…');
        browse.addEventListener('click', () => openFolderPicker({
          initialPath: input.value.trim() || String(state.defaults[key] ?? ''),
          onSelect: (dir) => { input.value = dir; commit(key, dir); },
        }));
        el = h('span', { class: 'sc-dir' }, input, browse);
      } else {
        el = input;
      }
      render = () => {
        const ov = state.overrides[key];
        input.value = ov === undefined ? '' : String(ov);
        input.placeholder = field.placeholder || fmtDefault(state.defaults[key]);
      };
    } else if (kind === 'enum' || kind === 'bool' || kind === 'model-enum') {
      el = h('select', { id: inputId, class: 'sc-input' });
      inputEl = el;
      el.addEventListener('change', () => {
        const sel = el.value;
        if (sel === '') { commit(key, undefined); return; }
        if (kind === 'bool') commit(key, sel === 'true');
        else commit(key, sel);
      });
      render = () => {
        const ov = state.overrides[key];
        const opts = kind === 'bool'
          ? [['', '— inherit'], ['true', 'true'], ['false', 'false']]
          : (kind === 'model-enum'
            ? modelOptions(key)
            : [['', '— inherit'], ...field.values.map((v) => [v, v])]);
        el.replaceChildren(...opts.map(([value, label, disabled]) => h('option', {
          value, disabled: !!disabled && modelCatalog.source === 'live',
        }, label)));
        if (ov === undefined) el.value = '';
        else if (kind === 'bool') el.value = String(ov);
        else el.value = String(ov);
      };
    } else { // list
      el = h('textarea', { id: inputId, class: 'sc-input sc-area mono', rows: '2', placeholder: 'One entry per line to override' });
      inputEl = el;
      el.addEventListener('change', () => {
        const items = el.value.split('\n').map((s) => s.trim()).filter(Boolean);
        commit(key, items.length ? items : undefined);
      });
      render = () => {
        const ov = state.overrides[key];
        el.value = Array.isArray(ov) ? ov.join('\n') : '';
      };
    }
    return { el, inputEl, render };
  }

  function makeRow(field) {
    const inputId = `${instanceId}-${field.key}`;
    const ctl = makeControl(field, inputId);
    ctl.el.setAttribute('data-config-key', field.key);
    const hint = h('span', { class: 'sc-hint muted small' });
    const badge = h('span', { class: 'sc-badge' }, 'custom');
    const labelText = labelFor(field);
    const resetBtn = h('button', {
      type: 'button',
      class: 'sc-reset ghost',
      hidden: true,
      title: `Reset ${labelText} to default`,
      onclick: (e) => {
        e.preventDefault();
        e.stopPropagation();
        void commit(field.key, undefined);
      },
    }, 'Reset');
    // The `model` field gets an inline "ⓘ models" tag beside the box that
    // opens a modal of Copilot-SDK models; clicking one fills the box.
    const fieldInner = field.key === 'model'
      ? h('span', { class: 'sc-input-row' }, ctl.el, buildModelPickerTag(ctl.el, modelCatalog))
      : ctl.el;
    const keyTag = isDrawer && labelText !== field.key
      ? h('code', { class: 'sc-key' }, field.key)
      : null;
    const row = h('div', { class: 'sc-row' },
      h('div', { class: 'sc-label-row' },
        h('label', { class: 'sc-label', for: inputId }, labelText),
        keyTag,
        badge,
        resetBtn),
      h('div', { class: 'sc-field' }, fieldInner, hint),
    );
    controls[field.key] = {
      ...ctl,
      row,
      renderMeta() {
        const overridden = state.overrides[field.key] !== undefined;
        const routerManaged = field.kind === 'model-enum'
          && isFusionModel(state.overrides.model ?? state.defaults.model);
        if (field.kind === 'model-enum') ctl.inputEl.disabled = routerManaged;
        if (routerManaged) {
          hint.textContent = 'Fusion sets this automatically; your choice is not used.';
        } else if (field.kind === 'model-enum' && modelCatalog.error) {
          hint.textContent = `using built-in fallback: ${modelCatalog.error.message}`;
        } else if (field.kind === 'model-enum' && !selectedModel()) {
          hint.textContent = `default: ${fmtDefault(state.defaults[field.key])} · model not in live catalog`;
        } else {
          hint.textContent = !overridden && state.defaults[field.key] !== undefined
            ? `Default: ${fmtDefault(state.defaults[field.key])}` : '';
        }
        row.classList.toggle('sc-overridden', overridden);
        resetBtn.hidden = !overridden;
      },
    };
    return row;
  }

  let triggerCount = null;
  let footerSummary = null;
  let drawerSubtitle = null;
  let drawerStatusBar = null;
  function syncDrawerStatus() {
    if (!drawerStatusBar) return;
    const hasStatus = !loadStatus.hidden && Boolean(loadStatus.textContent);
    const hasError = !loadError.hidden;
    drawerStatusBar.hidden = !hasStatus && !hasError;
    drawerStatusBar.classList.toggle('has-error', hasError || loadStatus.getAttribute('role') === 'alert');
  }

  function renderAll() {
    for (const k of Object.keys(controls)) {
      controls[k].render();
      controls[k].renderMeta();
    }
    const overrideCount = allFields.filter((f) => state.overrides[f.key] !== undefined).length;
    if (clearBtn) clearBtn.disabled = !state.ready || state.saving || overrideCount === 0;
    if (triggerCount) {
      triggerCount.textContent = String(overrideCount);
      triggerCount.hidden = !state.ready || overrideCount === 0;
    }
    if (footerSummary) {
      footerSummary.textContent = !state.ready
        ? (loadError.hidden ? 'Loading…' : 'Unable to load settings')
        : overrideCount > 0
          ? `${overrideCount} custom override${overrideCount === 1 ? '' : 's'}`
          : 'Using agent defaults';
    }
    const describe = values => allFields.map(field =>
      `${field.label || field.key}: ${values[field.key] === undefined ? 'inherit' : fmtDefault(values[field.key])}`).join('; ');
    updateConfigurationNote(configNote, {
      scopeName: configurationBotName,
      saved: state.ready ? { kind: overrideCount > 0 ? 'explicit' : 'inherited', value: describe(state.overrides) }
        : { kind: 'unavailable', detail: Object.keys(state.overrides).length ? `Last confirmed snapshot: ${describe(state.overrides)}` : 'Configuration has not been read' },
      effective: state.ready ? { kind: 'resolved', value: describe({ ...state.defaults, ...state.overrides }) } : { kind: 'unknown' },
      source: state.ready ? [{ kind: 'agent-default' }, ...(overrideCount > 0 ? [{ kind: 'bot' }] : [])]
        : { kind: 'unknown' },
    });
    onState?.({ ready: state.ready, defaults: state.defaults, overrides: state.overrides,
      error: loadError.hidden ? '' : loadError.firstChild.textContent });
  }

  const clearBtn = allowClearAll
    ? h('button', { type: 'button', class: 'small ghost', disabled: true }, 'Clear all overrides')
    : null;
  clearBtn?.addEventListener('click', async (e) => {
    e.preventDefault();
    await persist({}, 'Main session settings reset to default');
  });

  const body = h('fieldset', { class: 'sc-fields', disabled: true, style: 'border:0;margin:0;min-width:0' },
    ...groups.map((g) => h('section', { class: 'sc-group' },
      h('h3', { class: 'sc-group-title' }, g.title),
      h('div', { class: 'sc-group-fields' }, ...g.fields.map(makeRow)))),
    !isDrawer && clearBtn ? h('div', { class: 'sc-actions' }, clearBtn) : null,
  );
  const loadStatus = h('p', { class: 'small muted sc-status', role: 'status' }, 'Loading settings…');

  const loadError = h('div', { class: 'sc-error', role: 'alert', hidden: true },
    h('span', {}),
    h('button', { type: 'button', onclick: () => load(state.slug) }, 'Retry'));
  const configNote = configurationNote({ scope: 'bot', scopeName: configurationBotName,
    applies: { when: ['new-worker', 'restart-copilot'], detail: 'Main sessions only. Changes save automatically; existing workers must be reloaded to use newly resolved configuration.' } });

  let wrapper;
  let panel;
  let openDrawer = () => {};
  let closeDrawer = () => {};
  let dispose = () => {};

  if (isDrawer) {
    const titleId = `${instanceId}-title`;
    const descId = `${instanceId}-desc`;
    triggerCount = h('span', { class: 'sc-trigger-count', hidden: true });
    const gearSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    for (const [k, v] of [['viewBox', '0 0 16 16'], ['width', '15'], ['height', '15'], ['fill', 'none'], ['stroke', 'currentColor'], ['stroke-width', '1.5'], ['stroke-linecap', 'round'], ['stroke-linejoin', 'round']]) {
      gearSvg.setAttribute(k, v);
    }
    const gearCircle = document.createElementNS('http://www.w3.org/2000/svg', 'circle');
    gearCircle.setAttribute('cx', '8'); gearCircle.setAttribute('cy', '8'); gearCircle.setAttribute('r', '2.5');
    const gearPath = document.createElementNS('http://www.w3.org/2000/svg', 'path');
    gearPath.setAttribute('d', 'M8 1.75v1.5M8 12.75v1.5M1.75 8h1.5M12.75 8h1.5M3.58 3.58l1.06 1.06M11.36 11.36l1.06 1.06M12.42 3.58l-1.06 1.06M4.64 11.36l-1.06 1.06');
    gearSvg.append(gearCircle, gearPath);
    const gearIcon = h('span', {
      class: 'sc-trigger-icon',
      'aria-hidden': 'true',
    }, gearSvg);
    const triggerBtn = h('button', {
      type: 'button',
      class: 'sc-trigger',
      'aria-haspopup': 'dialog',
      'aria-expanded': 'false',
      'aria-label': title,
      title: 'Configure global Copilot session overrides for main sessions',
      onclick: () => openDrawer(),
    }, gearIcon, h('span', { class: 'sc-trigger-label' }, title), h('span', { class: 'sc-trigger-label-short', 'aria-hidden': 'true' }, 'Settings'), triggerCount);

    drawerSubtitle = h('div', { class: 'tw-drawer-sub small muted', id: descId }, 'Saved automatically · overrides agent frontmatter defaults');
    footerSummary = h('span', { class: 'sc-footer-summary small muted' }, 'Loading…');
    drawerStatusBar = h('div', { class: 'tw-drawer-status' }, loadStatus, loadError);
    syncDrawerStatus();
    const doneBtn = h('button', { type: 'button', class: 'primary', onclick: () => closeDrawer() }, 'Done');

    const dialog = h('dialog', {
      class: 'tw-drawer session-config-drawer',
      'aria-labelledby': titleId,
      'aria-describedby': descId,
      oncancel: (e) => { e.preventDefault(); closeDrawer(); },
      onkeydown: (e) => { e.stopPropagation(); },
      onclick: (e) => {
        if (e.target !== dialog) return;
        const rect = dialog.getBoundingClientRect();
        if (e.clientX < rect.left || e.clientX > rect.right || e.clientY < rect.top || e.clientY > rect.bottom) closeDrawer();
      },
    },
      h('div', { class: 'tw-drawer-head' },
        h('div', { class: 'tw-drawer-heading' },
          h('div', { class: 'tw-drawer-title', id: titleId }, title),
          drawerSubtitle),
        h('button', { type: 'button', class: 'tw-modal-x', 'aria-label': 'Close', onclick: () => closeDrawer() }, '\u00d7')),
      h('div', { class: 'tw-drawer-body sc-body' },
        drawerStatusBar,
        h('div', { class: 'tw-drawer-scroll' },
          configNote,
          body)),
      h('div', { class: 'tw-drawer-foot' },
        footerSummary,
        h('div', { class: 'sc-actions' }, clearBtn, doneBtn)),
    );

    openDrawer = () => {
      if (!dialog.isConnected) return;
      if (!dialog.open) dialog.showModal();
      triggerBtn.setAttribute('aria-expanded', 'true');
    };
    closeDrawer = () => {
      if (dialog.open) dialog.close();
      triggerBtn.setAttribute('aria-expanded', 'false');
    };
    dialog.addEventListener('close', () => {
      triggerBtn.setAttribute('aria-expanded', 'false');
    });
    dispose = () => {
      closeDrawer();
    };
    panel = {
      get open() { return dialog.open; },
      set open(v) { if (v) openDrawer(); else closeDrawer(); },
      scrollIntoView() {},
    };
    wrapper = h('div', { class: 'session-config-wrap session-config-drawer-wrap' }, triggerBtn, dialog);
  } else {
    const details = h('details', { class: 'frontmatter-help session-config' },
      h('summary', { class: 'session-config-highlight' }, title),
      h('div', { class: 'sc-body small' },
        configNote,
        loadStatus, loadError, body),
    );
    openDrawer = () => { details.open = true; };
    closeDrawer = () => { details.open = false; };
    panel = details;
    wrapper = h('div', { class: 'session-config-wrap' }, details);
  }

  async function load(slug) {
    const version = ++loadVersion;
    if (slug !== state.slug) {
      state.defaults = {};
      state.overrides = {};
    }
    state.slug = slug;
    if (drawerSubtitle) {
      drawerSubtitle.textContent = `Overrides for ${slug}.md · saved automatically`;
    }
    state.ready = false;
    loadStatus.textContent = 'Loading settings…';
    loadStatus.hidden = false;
    loadStatus.setAttribute('role', 'status');
    body.disabled = true;
    loadError.hidden = true;
    syncDrawerStatus();
    renderAll();
    const modelsReady = modelCatalog.load().catch(() => []);
    try {
      await savingDone;
      if (version !== loadVersion) return;
      const resp = await get(`/api/twin/agents/main/${encodeURIComponent(slug)}/overrides`);
      if (version !== loadVersion) return;
      state.defaults = resp.defaults || {};
      state.overrides = resp.overrides || {};
      state.ready = true;
      loadStatus.textContent = '';
      loadStatus.hidden = true;
      loadStatus.setAttribute('role', 'status');
      syncDrawerStatus();
    } catch (err) {
      if (version !== loadVersion) return;
      loadError.firstChild.textContent = `Could not load settings: ${err.message}. Editing is off until a retry succeeds. `;
      loadError.hidden = false;
      loadStatus.textContent = 'Could not load settings. Editing is off until a retry succeeds.';
      loadStatus.hidden = isDrawer;
      syncDrawerStatus();
    }
    await modelsReady;
    if (version !== loadVersion) return;
    body.disabled = !state.ready || state.saving;
    renderAll();
  }

  function setVisible(v) {
    wrapper.hidden = !v;
    if (!v) closeDrawer();
  }

  return { details: wrapper, panel, load, setVisible, open: openDrawer, close: closeDrawer, dispose };
}

function buildAgentsShell(monaco, renderSourceMarkdown) {
  // Columns: file list | source editor | preview.
  // On mobile/tablet `.agents-pane-switch` switches active panes cleanly.
  const container = h('div', { class: 'agents-shell' });

  // ---- toolbar (top of source editor) ----
  const filePathEl = h('span', { class: 'agents-filepath mono small muted' }, '—');
  const validityEl = h('span', { class: 'prompt-validity ok' }, '·');
  const saveBtn = h('button', { class: 'primary' }, 'Save');
  const reloadBtn = h('button', {}, 'Reload');
  const openInCodeBtn = h('button', { class: 'agents-vscode-btn' }, 'VS Code');
  const frontmatterHelp = h('details', { class: 'frontmatter-help' },
    h('summary', { class: 'small muted' }, 'Frontmatter ▾'),
    h('div', { class: 'fm-popover small' },
      h('div', { class: 'fm-popover-head' },
        h('span', { class: 'fm-popover-title' }, 'Frontmatter reference'),
        h('button', { type: 'button', class: 'tw-modal-x', 'aria-label': 'Close', onclick: () => {
          const restore = frontmatterHelp.contains(document.activeElement);
          frontmatterHelp.open = false;
          if (restore) frontmatterHelp.querySelector('summary')?.focus();
        } }, '\u00d7')),
      h('div', { class: 'fm-section-title' }, 'model'),
      h('div', { class: 'fm-note muted' }, 'Open Main session settings → ⓘ models for the live Copilot CLI model list, context tiers, and reasoning-effort values. Twin also accepts a manually entered model id.'),
      h('div', { class: 'fm-section-title' }, 'agentMode'),
      h('table', { class: 'fm-enum' },
        h('tr', {}, h('td', { class: 'mono' }, 'autopilot'),   h('td', { class: 'muted' }, 'non-interactive, full owner authority (default — worker auto-approves)')),
        h('tr', {}, h('td', { class: 'mono' }, 'interactive'), h('td', { class: 'muted' }, 'would prompt a human — hangs unattended')),
        h('tr', {}, h('td', { class: 'mono' }, 'plan'),        h('td', { class: 'muted' }, 'plan mode — no writes')),
        h('tr', {}, h('td', { class: 'mono' }, 'shell'),       h('td', { class: 'muted' }, 'shell loop')),
      ),
      h('div', { class: 'fm-note muted' }, 'The worker always auto-approves permission requests (server-side, no UI). The owner-vs-others access-control prompt is the protective layer — there is no permissionMode knob.'),
      h('div', { class: 'fm-section-title' }, 'session config'),
      h('table', { class: 'fm-enum' },
        h('tr', {}, h('td', { class: 'mono' }, 'enableConfigDiscovery'), h('td', { class: 'muted' }, 'bool — pick up project .mcp.json / .vscode/mcp.json / skill dirs')),
        h('tr', {}, h('td', { class: 'mono' }, 'reasoningEffort'),       h('td', { class: 'muted' }, 'model-dependent — live values shown in Main session settings')),
        h('tr', {}, h('td', { class: 'mono' }, 'contextTier'),          h('td', { class: 'muted' }, 'model-dependent — live tiers and prompt limits shown in Main session settings')),
        h('tr', {}, h('td', { class: 'mono' }, 'configDir'),            h('td', { class: 'muted' }, 'advanced — relocates Copilot config/state dir')),
        h('tr', {}, h('td', { class: 'mono' }, 'manageScheduleEnabled'), h('td', { class: 'muted' }, 'bool (default true) — expose the CLI manage_schedule tool for self-scheduled reminders ("remind me in 2 min"). If availableTools is set, it must include manage_schedule.')),
      ),
      h('div', { class: 'fm-section-title' }, 'skill / instruction dirs'),
      h('table', { class: 'fm-enum' },
        h('tr', {}, h('td', { class: 'mono' }, 'skillDirectories'),       h('td', { class: 'muted' }, 'extra dirs to load SKILL.md skills from')),
        h('tr', {}, h('td', { class: 'mono' }, 'instructionDirectories'), h('td', { class: 'muted' }, 'extra dirs to search for custom instruction files')),
        h('tr', {}, h('td', { class: 'mono' }, 'disabledSkills'),         h('td', { class: 'muted' }, 'skill names to turn off')),
      ),
      h('div', { class: 'fm-note muted' }, 'YAML string lists, e.g. `skillDirectories:` then `  - C:\\src\\shared\\.copilot\\skills`. Merged with dirs auto-discovered from workspaceDir. Forwarded to the SDK SessionConfig; takes effect on the next turn (or after “↻ Restart running instance”). The values here are DEFAULTS — use “Main session settings” in the top bar to override them at runtime without editing this file.'),
    ),
  );
  const sessionConfigSlot = h('span', { class: 'session-config-slot' });
  const toolbar = h('div', { class: 'agents-toolbar' },
    h('div', { class: 'agents-pathrow' }, h('span', { class: 'zone-title' }, 'Source editor'), filePathEl, validityEl),
    h('div', { class: 'agents-actions' },
      saveBtn, reloadBtn, openInCodeBtn, h('span', { class: 'spacer' }), frontmatterHelp),
  );

  // Restart reminder shown after saving the main agent. Per-conversation
  // workers each hold their own SDK session, so there is no single global
  // restart — the user restarts each running worker (or opens a fresh chat).
  const restartReminderDismiss = h('button', { class: 'small ghost' }, 'Dismiss');
  const restartReminder = h('div', { class: 'restart-reminder hidden' },
    h('span', {}, '↻ Saved. Restart each running conversation / test chat worker (conv detail → “↻ Restart running instance”) to apply — new chats pick up the change automatically.'),
    restartReminderDismiss,
  );
  restartReminderDismiss.onclick = () => restartReminder.classList.add('hidden');

  // ---- workspace context and preview options ----
  const sidebar = h('aside', { class: 'agents-sidebar' });
  const agentSelect = h('select', { 'aria-label': 'Agent prompt context' },
    h('option', { value: '#/agents/main/default' }, 'Twin main prompt'),
    h('option', { value: '#/agents/sub-contract' }, 'Sub-agent contract'));
  agentSelect.onchange = () => { location.hash = agentSelect.value; };
  const contractOptions = h('div');
  const previewOptions = h('details', { class: 'frontmatter-help agents-preview-options' },
    h('summary', { class: 'small', 'aria-label': 'Preview options' },
      h('span', { class: 'agents-options-full' }, 'Preview options'),
      h('span', { class: 'agents-options-short', 'aria-hidden': 'true' }, 'Options')),
    h('div', { class: 'fm-popover' },
      h('div', { class: 'fm-popover-head' },
        h('span', { class: 'fm-popover-title' }, 'Preview options'),
        h('button', { type: 'button', class: 'tw-modal-x', 'aria-label': 'Close', onclick: () => {
          const restore = previewOptions.contains(document.activeElement);
          previewOptions.open = false;
          if (restore) previewOptions.querySelector('summary')?.focus();
        } }, '\u00d7')),
      sidebar, contractOptions));
  const workspaceHeader = h('div', { class: 'agents-workspace-header' },
    h('label', { class: 'agents-agent-picker small muted' },
      h('span', { class: 'agents-agent-label' }, 'Agent'),
      agentSelect),
    previewOptions,
    sessionConfigSlot);

  // ---- mobile/tablet pane switcher (hidden on desktop > 1120px) ----
  const paneSwitchFilesBtn = h('button', {
    type: 'button', class: 'pane-switch-btn', 'data-pane': 'files', 'aria-pressed': 'false',
    onclick: () => agentsShell?.setActivePane?.('files'),
  }, 'Files');
  const paneSwitchEditorBtn = h('button', {
    type: 'button', class: 'pane-switch-btn active', 'data-pane': 'editor', 'aria-pressed': 'true',
    onclick: () => agentsShell?.setActivePane?.('editor'),
  }, 'Editor');
  const paneSwitchPreviewBtn = h('button', {
    type: 'button', class: 'pane-switch-btn', 'data-pane': 'preview', 'aria-pressed': 'false',
    onclick: () => agentsShell?.setActivePane?.('preview'),
  }, 'Preview');
  const paneSwitch = h('div', { class: 'agents-pane-switch', role: 'group', 'aria-label': 'System Prompt panes' },
    paneSwitchFilesBtn, paneSwitchEditorBtn, paneSwitchPreviewBtn);

  // ---- Monaco host ----
  const editorHost = h('div', { class: 'monaco-host' });

  const leftZone = h('div', { class: 'agents-zone agents-left' },
    toolbar,
    restartReminder,
    h('div', { class: 'agents-left-row' }, editorHost),
  );

  // ---- file navigation ----
  const middleSummary = h('span', { class: 'small muted' }, '');
  const refreshPreviewBtn = h('button', { class: 'small ghost' }, 'Refresh');
  refreshPreviewBtn.hidden = true;
  const previewScenario = h('select', { 'aria-label': 'Mock conversation for prompt preview', class: 'small' },
    h('option', { value: 'channel' }, 'Example: channel thread'),
    h('option', { value: 'chat' }, 'Example: personal chat'),
    h('option', { value: 'sandbox' }, 'Example: sandbox'));
  previewScenario.hidden = true;
  previewScenario.onchange = () => agentsShell?.handlers.refreshPreview();
  const middleHeader = h('div', { class: 'zone-header' },
    h('span', { class: 'zone-title' }, 'Sources'),
    middleSummary,
  );
  const middleBody = h('nav', { class: 'middle-body', 'aria-label': 'Prompt source files' });
  const middleZone = h('div', { class: 'agents-zone agents-middle' }, middleHeader, middleBody);

  // ---- current-file preview, with saved composition as a secondary view ----
  const rightSummary = h('span', { class: 'small muted' }, '');
  const previewMode = h('select', { 'aria-label': 'Preview content' },
    h('option', { value: 'file' }, 'Current file'),
    h('option', { value: 'full' }, 'Full prompt'));
  previewMode.onchange = () => updatePreviewMode();
  const rightHeader = h('div', { class: 'zone-header' },
    h('span', { class: 'zone-title' }, 'Preview (read-only)'),
    previewMode,
    previewScenario,
    refreshPreviewBtn,
    rightSummary,
  );
  const sourcePreviewPath = h('div', { class: 'source-preview-path small mono muted' });
  const sourcePreview = h('div', { class: 'source-preview', tabindex: '0', 'aria-label': 'Current file rendered preview' });
  const rightBody = h('div', { class: 'right-body hidden' });
  const rightZone = h('div', { class: 'agents-zone agents-right' },
    rightHeader, sourcePreviewPath, sourcePreview, rightBody);

  container.appendChild(workspaceHeader);
  container.appendChild(paneSwitch);
  container.appendChild(middleZone);
  container.appendChild(leftZone);
  container.appendChild(rightZone);

  // Phones and tablets: no minimap, compact gutter, soft-wrap and readable font size.
  const narrowQuery = globalThis.matchMedia?.('(max-width: 1024px)') ?? null;
  const editorOptionsForWidth = (narrow) => ({
    minimap: { enabled: !narrow, renderCharacters: false, maxColumn: 80 },
    wordWrap: narrow ? 'on' : 'off',
    fontSize: narrow ? 14 : 13,
    lineNumbersMinChars: narrow ? 3 : 5,
    glyphMargin: !narrow,
    folding: !narrow,
    stickyScroll: { enabled: !narrow },
    scrollbar: {
      useShadows: false,
      verticalScrollbarSize: narrow ? 6 : 10,
      horizontalScrollbarSize: narrow ? 6 : 10,
    },
  });
  const editor = monaco.editor.create(editorHost, {
    value: '',
    language: 'markdown',
    theme: document.documentElement.dataset.theme === 'light' ? 'vs' : 'vs-dark',
    automaticLayout: true,
    ...editorOptionsForWidth(narrowQuery?.matches ?? false),
    fontLigatures: true,
    scrollBeyondLastLine: false,
    foldingStrategy: 'indentation',
    showFoldingControls: 'mouseover',
    bracketPairColorization: { enabled: true },
    guides: { indentation: true, bracketPairs: true },
    autoClosingBrackets: 'always',
    autoClosingQuotes: 'always',
    autoIndent: 'full',
    formatOnPaste: true,
    formatOnType: false,
    tabSize: 2,
    insertSpaces: true,
    detectIndentation: true,
    renderWhitespace: 'selection',
    renderLineHighlight: 'all',
    cursorBlinking: 'smooth',
    cursorSmoothCaretAnimation: 'on',
    smoothScrolling: true,
    mouseWheelZoom: true,
    multiCursorModifier: 'alt',
    matchBrackets: 'always',
    occurrencesHighlight: 'singleFile',
    suggestOnTriggerCharacters: true,
    quickSuggestions: { other: true, comments: false, strings: false },
  });

  let layoutRaf = null;
  function scheduleEditorLayout() {
    if (layoutRaf !== null) cancelAnimationFrame(layoutRaf);
    layoutRaf = requestAnimationFrame(() => {
      layoutRaf = null;
      editor.layout();
    });
  }

  const onNarrowChange = (e) => {
    editor.updateOptions(editorOptionsForWidth(e.matches));
    scheduleEditorLayout();
  };
  narrowQuery?.addEventListener?.('change', onNarrowChange);

  const mobilePaneQuery = globalThis.matchMedia?.('(max-width: 768px)') ?? null;
  const onMobilePaneChange = (e) => {
    // Leaving single-pane mobile while `Files` is active: tablet always shows `Files`,
    // so normalize the toggle to `Editor` so one visible tab stays active.
    if (!e.matches && container.classList.contains('show-files')) setActivePane('editor');
  };
  mobilePaneQuery?.addEventListener?.('change', onMobilePaneChange);

  const paneButtons = {
    files: paneSwitchFilesBtn,
    editor: paneSwitchEditorBtn,
    preview: paneSwitchPreviewBtn,
  };
  function setActivePane(pane) {
    const next = Object.hasOwn(paneButtons, pane) ? pane : 'editor';
    container.classList.remove('show-files', 'show-editor', 'show-preview');
    container.classList.add(`show-${next}`);
    for (const [key, btn] of Object.entries(paneButtons)) {
      const active = key === next;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-pressed', active ? 'true' : 'false');
    }
    if (next === 'editor') scheduleEditorLayout();
  }
  setActivePane('editor');

  function closePopover(pop, restoreFocus = false) {
    if (!pop.open) return;
    const shouldRestore = restoreFocus && pop.contains(document.activeElement);
    pop.open = false;
    if (shouldRestore) pop.querySelector('summary')?.focus();
  }
  // Dismiss open <details> popovers (Frontmatter / Preview options) on outside click or Escape.
  const onDocClick = (e) => {
    for (const pop of [frontmatterHelp, previewOptions]) {
      if (pop.open && !pop.contains(e.target)) closePopover(pop, false);
    }
  };
  const onDocKeydown = (e) => {
    if (e.key !== 'Escape') return;
    for (const pop of [frontmatterHelp, previewOptions]) {
      if (pop.open) { closePopover(pop, true); e.stopPropagation(); }
    }
  };
  document.addEventListener('click', onDocClick);
  document.addEventListener('keydown', onDocKeydown);

  // Main session settings drawer lives in the workspace header (bot-global scope,
  // independent of which .md file is open). Edits runtime overrides via the API
  // without touching the Monaco buffer.
  const sessionConfig = buildSessionConfigForm({
    presentation: 'drawer',
    onSaved: () => { restartReminder.classList.remove('hidden'); },
  });
  sessionConfigSlot.appendChild(sessionConfig.details);

  // Ctrl/Cmd+S → save. The browser's default Save Page is blocked by Monaco
  // because the editor has focus; if focus is elsewhere in the page (sidebar,
  // composition pane) the default may still trigger — accept that tradeoff,
  // it's a soft fallback to clicking the Save button.
  editor.addCommand(monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyS, () => {
    agentsShell?.handlers?.save?.();
  });

  // ---- validity + dirty indicator ----
  let validateTimer = null;
  let lastLoadedRaw = '';
  let savingInProgress = false;
  function setValidity(state, msg) {
    validityEl.classList.remove('ok', 'bad', 'warn');
    validityEl.classList.add(state);
    validityEl.textContent = msg;
    // Save only enabled when not invalid AND there are unsaved changes.
    refreshSaveEnabled(state);
  }
  function isDirty() {
    return editor.getValue() !== lastLoadedRaw;
  }
  function refreshSaveEnabled(state) {
    const validityState = state ?? Array.from(validityEl.classList).find((c) => ['ok', 'warn', 'bad'].includes(c));
    saveBtn.disabled = !agentsShell?.current?.putUrl || savingInProgress || validityState === 'bad' || !isDirty();
  }
  function updateDirty() {
    const dirty = isDirty();
    filePathEl.classList.toggle('dirty', dirty);
    paneSwitchEditorBtn.classList.toggle('dirty', dirty);
    refreshSaveEnabled();
    // Reflect in document title so the browser tab also shows the marker.
    if (dirty) {
      if (!document.title.startsWith('● ')) document.title = '● ' + document.title.replace(/^● /, '');
    } else {
      document.title = document.title.replace(/^● /, '');
    }
  }
  function validate() {
    const raw = editor.getValue();
    const scope = agentsShell?.current?.scope;
    if (scope === 'sub-contract' || scope === 'part' || scope === 'custom-main') {
      setValidity('ok', `${raw.length} chars`);
      return;
    }
    const m = raw.match(/^---\r?\n([\s\S]*?)\r?\n---/);
    if (!m) { setValidity('bad', '✗ missing frontmatter'); return; }
    const yaml = m[1];
    const required = scope === 'main'
      ? ['displayName', 'model', 'workspaceDir']
      : ['slug', 'displayName', 'machineId', 'workspaceDir'];
    const missing = required.filter((k) => !new RegExp('^' + k + ':', 'm').test(yaml));
    if (missing.length > 0) { setValidity('warn', '! missing: ' + missing.join(', ')); return; }
    setValidity('ok', '✓ frontmatter present');
  }
  editor.onDidChangeModelContent(() => {
    updateDirty();                                       // immediate
    renderFilePreview();
    clearTimeout(validateTimer);
    validateTimer = setTimeout(validate, 200);           // debounced
  });

  // ---- composition rendering ----
  let lastComposition = null;
  let activeSectionId = null;
  let previewVersion = 0;
  let treeRoute = null;
  // Section selection highlights the saved composition, not another source file.
  const sectionRefs = new Map();

  function selectSection(id) {
    activeSectionId = id;
    for (const [secId, refs] of sectionRefs) {
      const isActive = secId === id;
      refs.fullSec.classList.toggle('active', isActive);
    }
    const refs = sectionRefs.get(id);
    if (refs && previewMode.value === 'full') refs.fullSec.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  function renderFilePreview() {
    const cur = agentsShell?.current;
    reloadBtn.disabled = !cur && !agentsShell?.loadError;
    openInCodeBtn.disabled = !cur?.filePath;
    sourcePreviewPath.textContent = cur?.filePath
      ? (typeof promptSourceTreePath === 'function'
        ? promptSourceTreePath(cur.filePath, cur.scope === 'custom-main')
        : cur.filePath)
      : '';
    sourcePreviewPath.title = cur?.filePath ?? '';
    if (!cur) {
      sourcePreview.replaceChildren(h('div', { class: 'zone-empty small muted' },
        agentsShell?.loadError ? `Load failed: ${agentsShell.loadError}` : 'Select a file to preview.'));
      return;
    }
    try {
      const raw = editor.getValue();
      sourcePreview.innerHTML = renderSourceMarkdown(raw);
      if (!raw.trim()) sourcePreview.appendChild(h('div', { class: 'zone-empty small muted' }, '(empty file)'));
      if (previewMode.value !== 'full') rightSummary.textContent = `${raw.length} chars · ${isDirty() ? 'unsaved draft' : 'saved source'}`;
    } catch (err) {
      sourcePreview.replaceChildren(h('div', { class: 'zone-empty small err' }, `File preview failed: ${err.message}`));
      showToast(`File preview failed: ${err.message}`, { error: true });
    }
  }

  function updatePreviewMode() {
    const full = previewMode.value === 'full';
    sourcePreview.classList.toggle('hidden', full);
    sourcePreviewPath.classList.toggle('hidden', full);
    rightBody.classList.toggle('hidden', !full);
    refreshPreviewBtn.hidden = !full;
    const mainPreview = ['main', 'part', 'custom-main'].includes(agentsShell?.current?.scope);
    previewScenario.hidden = !full || !mainPreview;
    rightSummary.textContent = full && typeof lastComposition?.composed === 'string'
      ? `${lastComposition.sections.length} sections · ${lastComposition.composed.length} chars${mainPreview ? ' · mock conversation, saved prompt' : ''}`
      : '';
    renderFilePreview();
  }

  function setMiddleMessage(msg, kind = 'muted') {
    middleBody.innerHTML = '';
    middleBody.appendChild(h('div', { class: `zone-empty small ${kind}` }, msg));
  }
  function setRightMessage(msg, kind = 'muted') {
    rightBody.innerHTML = '';
    rightBody.appendChild(h('div', { class: `zone-empty small ${kind}` }, msg));
  }

  function renderComposition() {
    rightBody.innerHTML = '';
    sectionRefs.clear();
    contractOptions.replaceChildren();
    updatePreviewMode();
    const cur = agentsShell?.current;
    if (!cur) {
      middleBody.replaceChildren();
      middleSummary.textContent = '';
      rightSummary.textContent = '';
      if (agentsShell?.loadError) setMiddleMessage(`Load failed: ${agentsShell.loadError}`, 'err');
      return;
    }
    if (!cur.previewUrl) {
      middleSummary.textContent = '';
      if (cur.scope === 'sub-contract') {
        setRightMessage('This is the shared contract prepended to every sub-agent. No local sub-agent is available to compose it into. Add a definition under agents/sub/ to preview, or edit the contract in the source editor. External bindings are managed in Machines.');
      } else {
        setRightMessage('This file is a shared part injected into other prompts. Open a main or sub-agent to see its full composed prompt.');
      }
      renderFileTree([]);
      return;
    }
    if (!lastComposition) {
      renderFileTree([]);
      setRightMessage('Loading…');
      return;
    }
    if (lastComposition.error) {
      renderFileTree([]);
      setRightMessage(`Preview failed: ${lastComposition.error}`, 'err');
      return;
    }

    const { sections } = lastComposition;
    const sourceFiles = new Map();
    const contextSections = [];
    const mainPreview = ['main', 'part', 'custom-main'].includes(cur.scope);
    if (mainPreview) rightBody.appendChild(h('p', { class: 'prompt-preview-note small muted' },
      'Example output from the runtime composer. Addressing IDs are fictional; actual sessions use their own metadata. Save edits, then Refresh to preview them.'));

    // Sub-agent contract is shared rules with no standalone composition — show
    // it folded into one concrete sub-agent so the author has context, and let
    // them switch which exemplar without reloading (and discarding) their edits.
    if (cur.scope === 'sub-contract' && agentsShell.contractSubs?.length) {
      const sel = h('select', { class: 'contract-exemplar-select' });
      agentsShell.contractSubs.forEach((s) => {
        const o = h('option', { value: s.slug }, s.displayName || s.slug);
        if (s.slug === agentsShell.contractExemplarSlug) o.selected = true;
        sel.appendChild(o);
      });
      sel.onchange = () => {
        agentsShell.contractExemplarSlug = sel.value;
        cur.previewUrl = `/api/twin/agents/sub/${encodeURIComponent(sel.value)}/preview`;
        agentsShell.handlers?.refreshPreview?.();
      };
      contractOptions.appendChild(h('div', { class: 'contract-exemplar-row' },
        h('label', { class: 'small muted' }, 'Previewed inside'),
        sel,
        h('div', { class: 'small muted', style: 'margin-top:4px' },
          'You\'re editing the shared contract; this shows how it composes into one sub-agent.')));
    }

    sections.forEach((sec, idx) => {
      const sectionTitle = sec.id === 'custom-overlay' ? `✏️ ${sec.title}` : sec.title;

      // Only local editable sources belong in the file tree.
      // The 'sub-body' section points at a per-sub editor route that only
      // exists for legacy local sub files — bound sub-agents are remote
      // profiles with no local editor. In the contract preview it's context,
      // not an edit target, so keep it highlight-only.
      const navRoute = (sec.origin.kind === 'file' || sec.origin.kind === 'data')
        && sec.id !== 'sub-body'
        && typeof sec.origin.editRoute === 'string'
        && sec.origin.editRoute.startsWith('#/agents/')
        ? sec.origin.editRoute : null;
      const editLabel = navRoute ? 'Edit source' : 'Open Conversations';
      const onEdit = (e) => {
        e.stopPropagation();
        if (navRoute && typeof setActivePane === 'function') setActivePane('editor');
        if (navRoute && location.hash === navRoute) editor.focus();
      };

      const originRow = h('div', { class: 'section-card-origin-row' });
      if (sec.origin.kind === 'file' && sec.id === 'sub-body') {
        // Sub-agent body: authored & owned on the sub-agent's own machine. Not
        // editable from here — show machine + path as a pointer, never content.
        if (sec.origin.machineId) {
          originRow.appendChild(h('span', {
            class: 'section-card-origin computed',
            title: 'Machine hosting the sub-agent definition',
          }, sec.origin.machineId));
        }
        originRow.appendChild(h('span', {
          class: 'section-card-origin file',
          title: sec.origin.path,
        }, shortenPath(sec.origin.path)));
      } else if (sec.origin.kind === 'file') {
        originRow.appendChild(h('a', {
          class: 'section-card-origin file',
          href: sec.origin.editRoute,
          title: sec.origin.path,
          onclick: onEdit,
        }, shortenPath(sec.origin.path)));
        originRow.appendChild(h('a', {
          class: 'section-card-edit',
          href: sec.origin.editRoute,
          onclick: onEdit,
        }, editLabel));
      } else if (sec.origin.kind === 'data') {
        if (sec.id !== 'custom-overlay') originRow.appendChild(h('a', {
          class: 'section-card-origin data',
          href: sec.origin.editRoute,
          title: sec.origin.hint,
          onclick: onEdit,
        }, 'per-chat data'));
        originRow.appendChild(h('a', {
          class: 'section-card-edit',
          href: sec.origin.editRoute,
          onclick: onEdit,
        }, editLabel));
      } else {
        originRow.appendChild(h('span', {
          class: 'section-card-origin computed',
          title: sec.origin.explanation,
        }, 'computed'));
      }
      if (navRoute) {
        if (!sourceFiles.has(navRoute)) {
          const path = sec.origin.path
            || (navRoute === cur.editRoute ? cur.filePath : 'custom-main-prompt.md');
          sourceFiles.set(navRoute, {
            path: promptSourceTreePath(path, sec.origin.kind === 'data'),
            route: navRoute,
            title: [path, sectionTitle, sec.origin.hint].filter(Boolean).join('\n'),
            descriptions: new Set(), onEdit,
          });
        }
        if (sec.description) sourceFiles.get(navRoute).descriptions.add(sec.description);
      } else {
        contextSections.push(sec);
      }

      // Right: section block inside the full-prompt stack.
      const fullSec = h('div', { class: `prompt-section prompt-section-${sec.id}` });
      fullSec.appendChild(h('div', { class: 'prompt-section-tag' },
        h('span', { class: 'prompt-section-num' }, String(idx + 1)),
        h('span', { class: 'prompt-section-name' }, sectionTitle)));
      fullSec.appendChild(originRow);
      fullSec.appendChild(h('div', { class: 'section-card-desc small muted' }, sec.description));
      if (sec.id === 'custom-overlay') fullSec.appendChild(h('div', { class: 'custom-prompt-guide small' },
        'Customize Twin’s instructions across conversations in the source editor.'));
      fullSec.appendChild(h('pre', { class: 'prompt-section-body' }, sec.body || '(empty)'));
      fullSec.onclick = () => selectSection(sec.id);
      rightBody.appendChild(fullSec);

      sectionRefs.set(sec.id, { fullSec });
    });
    renderFileTree([...sourceFiles.values()], contextSections);

    // Auto-highlight the section corresponding to the file currently being
    // edited. Falls back to a manual prior selection if still valid.
    const target = cur.highlightSectionId && sectionRefs.has(cur.highlightSectionId)
      ? cur.highlightSectionId
      : (activeSectionId && sectionRefs.has(activeSectionId) ? activeSectionId : null);
    if (target) selectSection(target);
  }

  function renderFileTree(files, contextSections = []) {
    const cur = agentsShell?.current;
    if (!cur) return;
    if (!files.some(file => file.route === cur.editRoute)) files.push({
      path: promptSourceTreePath(cur.filePath, cur.scope === 'custom-main'),
      route: cur.editRoute, title: cur.filePath,
      onEdit: (e) => { agentsShell?.setActivePane?.('editor'); if (location.hash === cur.editRoute) { e.preventDefault(); editor.focus(); } },
    });
    const collapsed = new Set(Array.from(middleBody.querySelectorAll('details:not([open])'),
      folder => folder.dataset.path));
    const reveal = treeRoute !== cur.editRoute;
    treeRoute = cur.editRoute;
    const selectedPath = files.find(file => file.route === cur.editRoute).path;
    const roots = new Map();
    for (const file of files) {
      const parts = file.path.split('/');
      let children = roots;
      for (let i = 0; i < parts.length - 1; i++) {
        if (!children.has(parts[i])) children.set(parts[i], {
          path: parts.slice(0, i + 1).join('/'), children: new Map(),
        });
        children = children.get(parts[i]).children;
      }
      children.set(parts.at(-1), { file });
    }
    function render(children) {
      return [...children].sort(([a, av], [b, bv]) =>
        Number(!!bv.children) - Number(!!av.children) || a.localeCompare(b)).map(([name, node]) => {
        if (node.file) return h('a', {
          class: 'prompt-file' + (node.file.route === cur.editRoute ? ' active' : ''),
          href: node.file.route,
          title: [...(node.file.descriptions ?? []), node.file.title].filter(Boolean).join('\n'),
          onclick: node.file.onEdit,
          ...(node.file.route === cur.editRoute ? { 'aria-current': 'page' } : {}),
        }, h('span', { class: 'prompt-file-name' }, name));
        return h('details', {
          class: 'prompt-folder', 'data-path': node.path,
          open: !collapsed.has(node.path) || (reveal && selectedPath.startsWith(node.path + '/')),
        }, h('summary', {}, name), h('div', { class: 'prompt-folder-children' }, ...render(node.children)));
      });
    }
    middleBody.replaceChildren(...render(roots));
    middleSummary.textContent = `${files.length} file${files.length === 1 ? '' : 's'}`;
    if (contextSections.length) {
      middleBody.appendChild(h('details', {
        class: 'prompt-folder', 'data-path': 'runtime-context', open: !collapsed.has('runtime-context'),
      }, h('summary', {}, 'Runtime context'),
      h('div', { class: 'prompt-folder-children' },
        ...contextSections.map(sec => h('button', {
          type: 'button', class: 'prompt-context-item',
          title: [sec.description, sec.origin.explanation, sec.origin.hint, sec.origin.machineId, sec.origin.path]
            .filter(Boolean).join('\n'),
          onclick: () => { previewMode.value = 'full'; updatePreviewMode(); agentsShell?.setActivePane?.('preview'); selectSection(sec.id); },
        }, h('span', { class: 'prompt-file-name' }, `${sec.title} · Read-only`))))));
    }
  }

  const handlers = {
    save: async () => {
      const cur = agentsShell?.current;
      if (!cur?.putUrl) return;
      if (!isDirty()) return;                            // nothing to save
      savingInProgress = true;
      refreshSaveEnabled();
      try {
        const raw = editor.getValue();
        const res = await api('PUT', cur.putUrl, { raw });
        showToast('saved');
        if (agentsShell?.current !== cur) return;
        const persisted = (res?.raw ?? raw);
        if (editor.getValue() === raw && persisted !== raw) editor.setValue(persisted);
        lastLoadedRaw = persisted;
        updateDirty();
        renderFilePreview();
        if (cur.scope === 'main') {
          restartReminder.classList.remove('hidden');
          sessionConfig.load(cur.slug);   // refresh override hints against new defaults
        }
        await handlers.refreshPreview();
      } catch (err) {
        showToast(err.message, { error: true });
      } finally {
        savingInProgress = false;
        refreshSaveEnabled();
      }
    },
    reload: async () => {
      const shell = agentsShell;
      const cur = shell?.current;
      if (!cur?.getUrl) {
        if (agentsShell?.loadError) await navigate();
        return;
      }
      if (isDirty() && !await confirmDialog('Discard unsaved changes and reload from disk?')) return;
      if (agentsShell !== shell || shell.current !== cur) return;
      const version = shell.reloadVersion = (shell.reloadVersion ?? 0) + 1;
      const raw = editor.getValue();
      try {
        const r = await get(cur.getUrl);
        if (agentsShell !== shell || shell.current !== cur || version !== shell.reloadVersion || editor.getValue() !== raw) return;
        editor.setValue(r.raw);
        lastLoadedRaw = r.raw;
        updateDirty();
        showToast('reloaded');
        await handlers.refreshPreview();
      } catch (err) {
        if (agentsShell !== shell || shell.current !== cur || version !== shell.reloadVersion) return;
        showToast(err.message, { error: true });
      }
    },
    openInCode: async () => {
      const cur = agentsShell?.current;
      if (!cur?.filePath) return;
      try {
        await post('/api/twin/util/open-in-editor', { path: cur.filePath });
        showToast('opened in VS Code');
      } catch (err) {
        showToast(err.message, { error: true });
      }
    },
    refreshPreview: async () => {
      const cur = agentsShell?.current;
      const version = ++previewVersion;
      if (!cur) { renderComposition(); return; }
      if (!cur.previewUrl) { lastComposition = null; renderComposition(); return; }
      try {
        const body = {
          ...(agentsShell?.previewIncludeSlugs ? { includeSlugs: agentsShell.previewIncludeSlugs } : {}),
          ...(['main', 'part', 'custom-main'].includes(cur.scope) ? { previewScenario: previewScenario.value } : {}),
        };
        const r = await post(cur.previewUrl, body);
        if (version !== previewVersion || agentsShell?.current !== cur) return;
        lastComposition = { composed: r.composed || '', sections: r.sections || [] };
      } catch (err) {
        if (version !== previewVersion || agentsShell?.current !== cur) return;
        lastComposition = { error: err.message };
      }
      renderComposition();
    },
  };
  saveBtn.onclick = handlers.save;
  reloadBtn.onclick = handlers.reload;
  openInCodeBtn.onclick = handlers.openInCode;
  refreshPreviewBtn.onclick = handlers.refreshPreview;

  function setLoaded(raw) {
    lastLoadedRaw = raw;
    editor.updateOptions({ readOnly: !agentsShell?.current });
    if (editor.getValue() !== raw) editor.setValue(raw);
    updateDirty();
    renderFilePreview();
    syncSelection();
  }

  function syncSelection() {
    const cur = agentsShell?.current;
    if (!cur) return;
    const route = cur.scope === 'sub' ? cur.editRoute
      : cur.scope === 'sub-contract' ? '#/agents/sub-contract' : '#/agents/main/default';
    for (const option of Array.from(agentSelect.options)) {
      if (option.value.startsWith('#/agents/sub/')) option.remove();
    }
    if (cur.scope === 'sub') agentSelect.appendChild(h('option', { value: route }, `Sub-agent: ${cur.slug}`));
    agentSelect.value = route;
  }

  function dispose() {
    if (layoutRaf !== null) {
      cancelAnimationFrame(layoutRaf);
      layoutRaf = null;
    }
    clearTimeout(validateTimer);
    validateTimer = null;
    narrowQuery?.removeEventListener?.('change', onNarrowChange);
    mobilePaneQuery?.removeEventListener?.('change', onMobilePaneChange);
    document.removeEventListener('click', onDocClick);
    document.removeEventListener('keydown', onDocKeydown);
    sessionConfig.dispose?.();
  }

  return {
    container, sidebar, toolbar, editor, agentSelect,
    filePathEl, validityEl, saveBtn, reloadBtn, openInCodeBtn,
    validate, handlers,
    renderComposition,
    isDirty, setLoaded, syncSelection, setActivePane, dispose,
    sessionConfig, restartReminder,
    current: null,
  };
}

function shortenPath(p) {
  if (!p) return '';
  // Show last 2 segments — enough to identify the file.
  const parts = p.replace(/\\/g, '/').split('/').filter(Boolean);
  if (parts.length <= 2) return p;
  return '…/' + parts.slice(-2).join('/');
}

function promptSourceTreePath(path, dataSource = false) {
  const parts = path.replace(/\\/g, '/').split('/').filter(Boolean);
  if (dataSource) return 'Bot data/' + parts.at(-1);
  const root = parts.findLastIndex(part => part.toLowerCase() === 'agents');
  return parts.slice(root < 0 ? 0 : root).join('/');
}

async function refreshAgentsSidebar({ section, slug }) {
  const shell = agentsShell;
  const hash = location.hash;
  const bindings = await get('/api/twin/agents/bindings').catch(() => []);
  if (agentsShell !== shell || hash !== location.hash) return;
  const sidebar = shell.sidebar;
  sidebar.innerHTML = '';

  function groupEl(title, items, hint) {
    return h('div', { class: 'sidebar-group' },
      h('h4', {}, title),
      hint && h('div', { class: 'sidebar-group-hint small muted' }, hint),
      ...items,
    );
  }

  const isMainCtx = ['index', 'main', 'part', 'custom-main'].includes(section);

  sidebar.appendChild(groupEl('Prompt context', [
    h('div', { class: 'sidebar-group-hint small muted' }, isMainCtx
      ? 'The Twin prompt is separate from each chat or channel’s selected Copilot agent.'
      : section === 'sub' ? 'This legacy local definition supplies one sub-agent prompt.'
      : 'The shared contract is prepended to every sub-agent prompt.'),
    h('div', { class: 'sidebar-group-hint small muted', style: 'margin-top:6px' },
      'Select a file on the left to edit it. Full prompt shows composed sections and their sources. Enable & configure sub-agents in ',
      h('a', { href: '#/machines' }, 'Machines'), '.'),
  ], null));

  // ---- Group 2: Preview sub-agents (only meaningful for the main prompt) ----
  // Scopes which enabled sub-agents are folded into the composed preview on the
  // right — specifically the "Sub-agent registry" and dispatch-tools sections.
  // Boxes default to CHECKED = all enabled (matches the runtime default).
  // Unchecking a sub removes it from the preview; unchecking ALL yields an
  // empty registry (and the dispatch-tools section drops out).
  if (isMainCtx) {
    const resolved = bindings.filter((b) => b.scanState === 'resolved');
    // null (untouched) means "all enabled" → render every box checked. Once the
    // user toggles anything we persist the explicit set (possibly empty).
    const selected = new Set(
      shell.previewIncludeSlugs ?? resolved.map((b) => b.id),
    );
    const previewItems = resolved.length === 0
      ? [h('div', { class: 'sidebar-empty small muted' }, '(no enabled sub-agents)')]
      : resolved.map((b) => {
          const lbl = h('label', { class: 'sidebar-item', style: 'display:flex;align-items:center;gap:8px;cursor:pointer' });
          const cb = h('input', { type: 'checkbox' });
          if (selected.has(b.id)) cb.checked = true;
          cb.addEventListener('change', () => {
            if (cb.checked) selected.add(b.id); else selected.delete(b.id);
            // Always persist an explicit array (even empty) so unchecking truly
            // removes — never fall back to the "all enabled" sentinel.
            shell.previewIncludeSlugs = [...selected];
            shell.handlers?.refreshPreview?.();
          });
          lbl.appendChild(cb);
          lbl.appendChild(h('span', { class: 'sidebar-item-label' }, b.displayName || b.name));
          return lbl;
        });
    sidebar.appendChild(groupEl('Sub-agents in preview', [
      ...previewItems,
      h('div', { class: 'sidebar-group-hint small muted', style: 'margin-top:6px' },
        'Scopes the “Sub-agent registry” & dispatch-tools sections in Full prompt. Uncheck to drop a sub from the preview.'),
    ], null));
  }
}

async function loadAgentEditor({ section, slug }) {
  const shell = agentsShell;
  const hash = location.hash;
  const version = shell.loadVersion = (shell.loadVersion ?? 0) + 1;
  const isCurrent = () => agentsShell === shell && version === shell.loadVersion && hash === location.hash;
  // File preview follows the buffer; Full prompt retains its agent context.
  let scope, getUrl, putUrl, previewUrl, highlightSectionId = null;

  // What's the file in the editor?
  if (section === 'index') {
    const mains = await get('/api/twin/agents/main').catch(() => []);
    if (!isCurrent()) return;
    if (mains.some((m) => m.slug === 'default')) {
      scope = 'main'; slug = 'default';
      getUrl = `/api/twin/agents/main/${encodeURIComponent(slug)}`;
      highlightSectionId = 'persona';
    } else {
      scope = 'sub-contract';
      getUrl = '/api/twin/agents/sub-contract';
      highlightSectionId = 'sub-contract';
    }
  } else if (section === 'main') {
    scope = 'main';
    getUrl = `/api/twin/agents/main/${encodeURIComponent(slug)}`;
    highlightSectionId = 'persona';
  } else if (section === 'sub-contract') {
    scope = 'sub-contract';
    getUrl = '/api/twin/agents/sub-contract';
    highlightSectionId = 'sub-contract';
  } else if (section === 'custom-main') {
    scope = 'custom-main';
    getUrl = '/api/twin/agents/custom-main-prompt';
    highlightSectionId = 'custom-overlay';
  } else if (section === 'part') {
    scope = 'part';
    getUrl = `/api/twin/agents/parts/${encodeURIComponent(slug)}`;
    highlightSectionId = slug; // part names map 1:1 to section ids
  } else if (section === 'sub') {
    scope = 'sub';
    getUrl = `/api/twin/agents/sub/${encodeURIComponent(slug)}`;
    highlightSectionId = 'sub-body';
  }
  putUrl = getUrl;

  // Which agent supplies the saved composition and source-file list?
  // - main / part → Default Twin's main composition
  // - sub → that sub-agent's composition
  // - sub-contract → first available sub-agent (so the user sees how the
  //   contract gets injected). If no subs exist, no composition.
  if (scope === 'main' || scope === 'part') {
    const mainSlug = scope === 'main' ? slug : await defaultMainSlug();
    if (!isCurrent()) return;
    previewUrl = mainSlug ? `/api/twin/agents/main/${encodeURIComponent(mainSlug)}/preview` : null;
  } else if (scope === 'custom-main') {
    const mainSlug = await defaultMainSlug();
    if (!isCurrent()) return;
    previewUrl = mainSlug ? `/api/twin/agents/main/${encodeURIComponent(mainSlug)}/preview` : null;
  } else if (scope === 'sub') {
    previewUrl = `/api/twin/agents/sub/${encodeURIComponent(slug)}/preview`;
  } else if (scope === 'sub-contract') {
    // The contract is shared rules with no standalone composition — preview it
    // folded into one concrete sub-agent. Sub-agents normally live as external
    // bound profiles (resolved via scan), so the exemplar list is the resolved
    // bindings; local file-based subs (legacy) are included too if present.
    const [localSubs, bindings] = await Promise.all([
      get('/api/twin/agents/sub').catch(() => []),
      get('/api/twin/agents/bindings').catch(() => []),
    ]);
    if (!isCurrent()) return;
    const subs = [
      ...localSubs.map((s) => ({ slug: s.slug, displayName: s.displayName || s.slug })),
      ...bindings
        .filter((b) => b.scanState === 'resolved')
        .map((b) => ({ slug: b.id, displayName: b.displayName || b.name })),
    ];
    shell.contractSubs = subs;
    const exemplar = subs.find((s) => s.slug === shell.contractExemplarSlug) || subs[0];
    shell.contractExemplarSlug = exemplar?.slug ?? null;
    previewUrl = exemplar ? `/api/twin/agents/sub/${encodeURIComponent(exemplar.slug)}/preview` : null;
  } else {
    shell.contractSubs = [];
  }

  let data;
  try {
    data = await get(getUrl);
  } catch (err) {
    if (!isCurrent()) return;
    shell.current = null;
    shell.loadError = err.message;
    shell.setLoaded(`Load failed: ${err.message}`);
    shell.filePathEl.textContent = '(load failed)';
    shell.filePathEl.setAttribute('title', '(load failed)');
    shell.renderComposition();
    return;
  }
  if (!isCurrent()) return;

  shell.loadError = null;
  shell.current = {
    scope, slug, getUrl, putUrl, previewUrl,
    editRoute: getUrl.replace('/api/twin/', '#/'),
    filePath: data.filePath,
    highlightSectionId,
  };
  shell.setLoaded(data.raw);
  const pathParts = String(data.filePath || '').replace(/\\/g, '/').split('/').filter(Boolean);
  const agentsIdx = pathParts.findLastIndex((part) => part.toLowerCase() === 'agents');
  shell.filePathEl.textContent = agentsIdx >= 0
    ? pathParts.slice(agentsIdx).join('/')
    : (pathParts.slice(-2).join('/') || data.filePath);
  shell.filePathEl.setAttribute('title', data.filePath);
  // Session config override form + restart reminder only apply to the main agent.
  const hasMainConfig = ['main', 'part', 'custom-main'].includes(scope);
  shell.sessionConfig.setVisible(hasMainConfig);
  shell.restartReminder.classList.add('hidden');
  if (hasMainConfig) {
    const mainSlug = scope === 'main' ? slug : await defaultMainSlug();
    if (!isCurrent()) return;
    shell.sessionConfig.load(mainSlug);
  }
  if (section !== 'index' && !pendingSessionConfigOpen) shell.editor.focus();
  // Arriving from the Settings shortcut: open the form the link promised and
  // scroll it into view, instead of dropping the user on a collapsed toolbar.
  if (pendingSessionConfigOpen && hasMainConfig) {
    pendingSessionConfigOpen = false;
    shell.sessionConfig.panel.open = true;
    shell.sessionConfig.panel.scrollIntoView({ block: 'center' });
  }
  shell.validate();
  await shell.handlers.refreshPreview();
}

async function defaultMainSlug() {
  return 'default';
}

// Set by the Settings "Open Session config →" link, consumed on the next
// agents render.
let pendingSessionConfigOpen = false;

/** Browse this laptop's folders and hand the chosen one back.
 *
 *  Shared by every place that asks for a working directory — the conversation
 *  Context tab, the Settings Bot card, and the Session config form — so they
 *  cannot drift apart. `onSelect` receives an absolute path. */
function openFolderPicker({ title = 'Select working directory', initialPath = '', onSelect }) {
  const pathInput = h('input', { type: 'text', class: 'mono', 'aria-label': 'Folder path' });
  const status = h('div', { class: 'small muted', role: 'status' }, 'Choose a folder on this laptop.');
  const folders = h('div', { class: 'context-folder-list' });
  const up = h('button', { type: 'button', class: 'ghost small', disabled: '' }, '↑ Up');
  const choose = h('button', { type: 'button', class: 'primary small', disabled: '' }, 'Select folder');
  let current = null;
  let parent = null;
  let requestId = 0;
  async function browse(path) {
    const id = ++requestId;
    choose.disabled = true;
    folders.replaceChildren();
    status.textContent = 'Loading folders…';
    try {
      const result = await get(`/api/twin/folders?path=${encodeURIComponent(path)}`);
      // A slower earlier request must not overwrite a newer one's result.
      if (id !== requestId) return;
      current = result.path;
      parent = result.parent;
      pathInput.value = current;
      up.disabled = !parent;
      choose.disabled = false;
      status.textContent = `${result.folders.length} folder(s)`;
      folders.replaceChildren(...(result.folders.length
        ? result.folders.map((folder) => h('button', {
            type: 'button', class: 'context-folder-item', title: folder.path,
            onclick: () => void browse(folder.path),
          }, `📁 ${folder.name}`))
        : [h('div', { class: 'small muted' }, 'No subfolders.')]));
    } catch (err) {
      if (id !== requestId) return;
      current = null;
      status.textContent = `Cannot browse: ${err.message}`;
    }
  }
  const go = h('button', { type: 'button', class: 'ghost small', onclick: () => void browse(pathInput.value.trim()) }, 'Go');
  up.onclick = () => { if (parent) void browse(parent); };
  pathInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); void browse(pathInput.value.trim()); }
  });
  const body = h('div', { class: 'context-folder-picker' },
    h('div', { class: 'context-folder-row' }, up, pathInput, go),
    status, folders,
    h('div', { class: 'context-folder-actions' }, choose),
  );
  const modal = openModal({ title, bodyNode: body });
  choose.onclick = () => {
    if (!current) return;
    onSelect?.(current);
    modal.close();
  };
  pathInput.value = initialPath || '';
  if (pathInput.value) void browse(pathInput.value);
  else status.textContent = 'Enter an absolute local drive path to browse.';
  pathInput.focus();
  return modal;
}

// ---- Test chats: list + detail ---------------------------------------

async function renderTestChatsList() {
  let rows;
  try {
    rows = await get('/api/twin/test-chats');
  } catch (err) {
    let page = main.querySelector('.test-chats-page');
    if (!page) {
      page = h('div', { class: 'page console-page test-chats-page' }, h('h1', {}, 'Test chats'));
      main.replaceChildren(page);
    }
    page.querySelector('.test-chats-error')?.remove();
    page.prepend(h('div', { class: 'test-chats-error', role: 'alert' },
      h('p', {}, `Unable to load test chats: ${err.message}. Previously displayed history may be out of date.`),
      h('button', { type: 'button', onclick: renderTestChatsList }, 'Retry')));
    return;
  }
  main.innerHTML = '';
  const page = h('div', { class: 'page console-page test-chats-page' },
    h('h1', {}, 'Test chats'),
    h('div', { class: 'small muted', style: 'margin-bottom:12px' },
      'Sandbox conversations. Inherit prompts + context from a base conversation. ',
      'Never post to Teams. Sub-agent sessions are isolated. ',
      'To create one, open a conversation detail page and click ',
      h('code', {}, '+ Open test chat'), '.',
    ),
    rows.length === 0
      ? h('div', { class: 'empty-state' }, 'No test chats yet.')
      : h('table', { class: 'console-table test-chats-table' },
          h('thead', {}, h('tr', {},
            h('th', { class: 'col-primary' }, 'Display name'),
            h('th', { class: 'col-id' }, 'Base conv'),
            h('th', { class: 'col-number' }, 'Events'),
            h('th', { class: 'col-time' }, 'Last activity'),
            h('th', { class: 'col-actions' }),
          )),
          h('tbody', {},
            ...rows.map((r) =>
              h('tr', {
                  style: 'cursor:pointer',
                  onclick: (e) => {
                    if (e.target.tagName === 'BUTTON') return;
                    // Test chats now live as branches under their base conv.
                    window.location.hash = `#/conversations/${encodeURIComponent(r.baseConversationId)}?branch=${encodeURIComponent(r.id)}`;
                  },
                },
                h('td', { class: 'col-primary' }, r.displayName),
                h('td', { class: 'small mono muted col-id', title: r.baseConversationId },
                  truncate(r.baseConversationId, 24)),
                h('td', { class: 'col-number' }, String(r.eventCount)),
                h('td', { class: 'small muted col-time' }, formatRelative(r.lastEventAt)),
                h('td', { class: 'col-actions' },
                  h('button', {
                    class: 'small ghost',
                    onclick: async (e) => {
                      e.stopPropagation();
                      if (!await confirmDialog(`Delete test chat "${r.displayName}"?`)) return;
                      try {
                        await del(`/api/twin/test-chats/${encodeURIComponent(r.id)}`);
                        showToast('deleted');
                        navigate();
                      } catch (err) { showToast(err.message, { error: true }); }
                    },
                  }, '× delete'),
                ),
              ),
            ),
          ),
        ),
  );
  main.appendChild(page);
}

// Legacy URL — pre-merge `#/test-chats/<id>` pages now redirect into the
// merged conv-detail page on the matching branch.
async function renderTestChatDetail(id) {
  try {
    const tc = await get(`/api/twin/test-chats/${encodeURIComponent(id)}`);
    if (!tc?.base?.id) {
      main.innerHTML = '';
      main.appendChild(h('div', { class: 'page console-page test-chats-page' },
        h('div', { class: 'empty-state' },
          'This test chat\'s base conversation has been deleted. ',
          h('a', { href: '#/test-chats' }, 'Back to the test-chat list'), '.',
        ),
      ));
      return;
    }
    window.location.replace(`#/conversations/${encodeURIComponent(tc.base.id)}?branch=${encodeURIComponent(id)}`);
  } catch (err) {
    showToast(`failed to load test chat: ${err.message}`, { error: true });
  }
}

// ---- Settings page ---------------------------------------------------
//
// One stop for: onboarding (bundle upload), bot identity (read-only),
// connection status, and the maintenance actions (Reconnect / Reset).
// Reads /api/status (always-on) so it works whether or not the
// orchestrator bundle is mounted.

// A collapsible "how to set up terminus" guide for the Machines page. Twin only
// lists machines that a terminus hub reports; if a user has none, they need the
// install/serve/connect/wire steps. Copy is mirrored from terminus' README
// (install scripts, `terminus-agent serve`/`connect`, hub on port 9000) plus
// Twin's own local-overrides.json terminus wiring.
function renderTerminusGuide() {
  const details = h('details', { class: 'card', style: 'margin-bottom:14px' });
  details.appendChild(h('summary', { style: 'cursor:pointer;user-select:none;font-weight:600' },
    'Remote machine agents (not bundled in source-only TwinX)'));
  details.appendChild(h('p', { class: 'small muted', style: 'margin-top:8px' },
    'Core Teams chat and Copilot native sub-agents run locally without an external hub.'));
  return details;
}

async function renderMachines(mode) {
  const LOCAL = mode === 'local';
  // Canonical LOCAL folder path — mirror of the server's normalizeLocalWorkspaceDir
  // (forward slashes, collapsed, upper-cased drive letter, no trailing slash) so
  // `c:/src/twin` and `C:\src\twin` resolve to one folder node + one binding.
  // Local page only; remote dirs may target another OS and pass through verbatim.
  const canonDir = (d) => {
    if (!LOCAL || !d) return d;
    let p = String(d).trim().replace(/\\/g, '/').replace(/\/{2,}/g, '/');
    p = p.replace(/^([a-zA-Z]):/, (_, x) => x.toUpperCase() + ':');
    if (p.length > 3 && p.endsWith('/')) p = p.replace(/\/+$/, '');
    return p;
  };
  main.innerHTML = '';
  const page = h('div', { class: 'page console-page machines-page' });

  // Page header toolbar: title + live machine count on the left, Refresh on the
  // right. Built with explicit flex (the `.form-row` flex rule is card-scoped,
  // so a bare form-row here would stack the button awkwardly on the left).
  const countEl = h('span', { class: 'small muted', style: 'font-weight:400' }, '');
  const refreshBtn = h('button', { class: 'small', title: 'Reload', onclick: () => load() }, '↻ Refresh');
  page.appendChild(h('div', { style: 'display:flex;justify-content:space-between;align-items:flex-end;gap:12px;flex-wrap:wrap' },
    h('h1', { style: 'margin:0;display:flex;align-items:baseline;gap:10px' },
      h('span', {}, LOCAL ? 'Sub-agent (local)' : 'Sub-agent (remote)'), countEl),
    refreshBtn));
  page.appendChild(LOCAL
    ? h('p', { class: 'muted', style: 'margin-top:6px' },
        'Sub-agents that run in-process on this machine, each in its own folder — fast streaming, no setup. ',
        h('strong', {}, 'Use local when: '), 'cross-directory work on this laptop. For other machines see ',
        h('a', { href: '#/machines' }, 'Sub-agent (remote)'), '.')
    : h('p', { class: 'muted', style: 'margin-top:6px' },
        'Terminus-connected machines that can host sub-agents. Sourced live from the hub (',
        h('code', {}, 'listMachines'), '). ',
        h('strong', {}, 'Use remote when: '), 'the sub must run on another machine — needs terminus + that machine online. For a sub on THIS host, see ',
        h('a', { href: '#/local-subs' }, 'Sub-agent (local)'), '.'));

  // Global terminus control bar: a live "is the hub running" status pill + an
  // on/off toggle. The toggle persists terminus.enabled to local-overrides.json
  // and takes effect on the next restart (the client is wired at boot), so we
  // surface a clear "restart to apply" hint when the desired state differs from
  // what's currently running.
  const statusPill = h('span', { class: 'status-pill' }, 'checking…');
  const toggle = h('input', { type: 'checkbox', id: 'terminus-enabled' });
  const toggleLabel = h('label', { for: 'terminus-enabled', class: 'small', style: 'display:flex;align-items:center;gap:6px;cursor:pointer' },
    toggle, h('span', {}, 'Terminus enabled'));
  const hubInfo = h('span', { class: 'small muted mono' }, '');
  const restartNote = h('span', { class: 'small', style: 'color:var(--bot);display:none' }, '');
  const controlBar = h('div', { class: 'card', style: 'display:flex;align-items:center;gap:14px;flex-wrap:wrap;margin-bottom:12px;padding:10px 12px' },
    h('strong', { class: 'small' }, 'Hub status'),
    statusPill, hubInfo, toggleLabel, restartNote);
  if (!LOCAL) page.appendChild(controlBar);

  let statusBusy = false;
  async function loadStatus() {
    try {
      const s = await get('/api/twin/terminus/status');
      toggle.checked = !!s.enabled;
      hubInfo.textContent = s.httpBase ? `${s.httpBase}${s.userId ? ' · ' + s.userId : ''}` : '';
      // Status pill: disabled (grey) / running (green) / unreachable (red).
      statusPill.className = 'status-pill ' + (!s.enabled ? '' : (s.running ? 'ok' : 'bad'));
      statusPill.textContent = !s.enabled ? 'disabled'
        : (s.running ? 'hub running' : 'hub unreachable');
      // If enabled in config but no client wired this process (or vice versa),
      // a restart is pending.
      if (s.enabled !== s.clientActive) {
        restartNote.style.display = '';
        restartNote.textContent = '⚠ restart Twin to apply';
      } else {
        restartNote.style.display = 'none';
      }
    } catch (err) {
      statusPill.className = 'status-pill bad';
      statusPill.textContent = 'status error';
      hubInfo.textContent = err.message;
    }
  }
  toggle.addEventListener('change', async () => {
    if (statusBusy) return;
    statusBusy = true;
    toggle.disabled = true;
    const desired = toggle.checked;
    try {
      const r = await put('/api/twin/terminus/config', { enabled: desired });
      showToast(`terminus ${desired ? 'enabled' : 'disabled'} — saved to local-overrides.json`);
      if (r.restartRequired) {
        restartNote.style.display = '';
        restartNote.textContent = `⚠ restart Twin to ${desired ? 'connect' : 'disconnect'}`;
      } else {
        restartNote.style.display = 'none';
      }
    } catch (err) {
      toggle.checked = !desired; // revert on failure
      showToast(`failed to save: ${err.message}`, { error: true });
    } finally {
      toggle.disabled = false;
      statusBusy = false;
    }
  });

  // ── Tree view: Machine ▸ Folder ▸ Sub-agent ───────────────────────────
  // The whole hierarchy lives in a slim, filterable, collapsible tree on the
  // left; the big detail/editor panel on the right renders only for the node
  // you select. Selection + expansion persist across reloads (and page
  // navigations) via the module-level `machinesTreeState`.
  const body = h('div', { class: 'machines-body' });
  const guide = renderTerminusGuide();
  if (!LOCAL) page.appendChild(guide);
  page.appendChild(body);
  main.appendChild(page);

  const state = machinesTreeState;
  let machines = [];
  let defaultModel = '';
  // machineId -> { dirs, bindings:Map, profiles, metaLoaded, profilesLoaded, error, profileError }
  const dataByMachine = new Map();
  const scanningProfiles = new Set(); // machines whose remote profile scan is in flight
  let treeBody = null;
  let detailBox = null;

  const kMachine = (mid) => `m:${mid}`;
  const kFolder = (mid, dir) => `f:${mid}|${dir}`;
  const kAgent = (mid, dir, kind, id) => `a:${mid}|${dir}|${kind}:${id}`;
  const kGroup = (mid, dir, label) => `g:${mid}|${dir}|${label}`;
  const toggleExpand = (k) => { if (state.expanded.has(k)) state.expanded.delete(k); else state.expanded.add(k); };
  const entryFor = (mid) => {
    let e = dataByMachine.get(mid);
    if (!e) { e = { dirs: [], bindings: new Map(), profiles: [], metaLoaded: false, profilesLoaded: false, error: null, profileError: null }; dataByMachine.set(mid, e); }
    return e;
  };

  // Fast, hub-local phase: this machine's folders + bindings. These never
  // dispatch to the remote machine, so they return quickly even over a tunnel —
  // we render folders from this alone, before the slow profile scan returns.
  async function loadMachineMeta(m) {
    const mid = m.machineId;
    const entry = entryFor(mid);
    try {
      const [dirs, bindings] = await Promise.all([
        get(`/api/twin/terminus/machines/${encodeURIComponent(mid)}/workspace-dirs`).then((r) => r.workspaceDirs || []),
        get('/api/twin/agents/bindings').then((l) => l || []).catch(() => []),
      ]);
      entry.dirs = dirs;
      entry.bindings = new Map(bindings.filter((b) => b.machineId === mid).map((b) => [b.id, b]));
      entry.error = null;
    } catch (err) {
      entry.error = err.message;
    }
    entry.metaLoaded = true;
  }

  // Slow phase: the remote .github/agents scan. This dispatches to the machine
  // and can be slow (or hang) — so it runs per-machine and NEVER blocks the
  // others or the initial tree paint.
  async function loadMachineProfiles(m) {
    const mid = m.machineId;
    const entry = entryFor(mid);
    scanningProfiles.add(mid);
    // The remote .github/agents scan is dispatched to the machine and is
    // intermittently flaky (transient 502 from terminus). Retry once before
    // surfacing the error — folders already render from the meta phase, so this
    // only affects the agent groups under each folder.
    let lastErr = null;
    for (let attempt = 0; attempt < 2; attempt++) {
      try {
        entry.profiles = await get(`/api/twin/machines/${encodeURIComponent(mid)}/profiles`).then((r) => r.profiles || []);
        entry.profileError = null;
        lastErr = null;
        break;
      } catch (err) {
        lastErr = err.message;
        if (attempt === 0) await new Promise((r) => setTimeout(r, 900));
      }
    }
    if (lastErr) entry.profileError = lastErr;
    entry.profilesLoaded = true;
    scanningProfiles.delete(mid);
  }

  // Full reload of one machine (meta + profiles), then repaint in place.
  async function reloadMachine(m) {
    await loadMachineMeta(m);
    paintTree();
    paintDetail();
    await loadMachineProfiles(m);
    paintTree();
    paintDetail();
  }

  // ---- derived helpers over the loaded data ----
  function agentItems(m, dir) {
    const d = dataByMachine.get(m.machineId);
    const inDir = (d?.profiles || []).filter((p) => p.workspaceDir === dir);
    const real = inDir.filter((p) => !p.scanError);
    const errs = inDir.filter((p) => p.scanError);
    const adhocs = [...(d?.bindings.values() || [])]
      .filter((b) => b.adhoc && b.workspaceDir === dir)
      .sort((a, b) => (a.displayName || '').localeCompare(b.displayName || ''));
    const picked = real.filter((p) => p.bound);
    const available = real.filter((p) => !p.bound);
    return { adhocs, picked, available, errs };
  }
  function folderCounts(m, dir) {
    const it = agentItems(m, dir);
    const total = it.adhocs.length + it.picked.length + it.available.length;
    return { c: it.adhocs.length, p: it.picked.length, a: it.available.length, total };
  }
  function machineCounts(m) {
    const d = dataByMachine.get(m.machineId);
    let c = 0; let p = 0; let a = 0;
    for (const dir of (d?.dirs || [])) { const f = folderCounts(m, dir); c += f.c; p += f.p; a += f.a; }
    return { c, p, a };
  }
  function isDrift(m, p) {
    if (!p.bound) return false;
    const b = dataByMachine.get(m.machineId)?.bindings.get(p.bindingId);
    return (p.description || '').trim() !== (b?.description || '').trim();
  }
  function selKey() {
    const s = state.sel; if (!s) return null;
    if (s.type === 'machine') return kMachine(s.mid);
    if (s.type === 'folder') return kFolder(s.mid, s.dir);
    if (s.type === 'agent') return kAgent(s.mid, s.dir, s.kind, s.id);
    return null;
  }

  // ---- membership / folder / custom-agent actions ----
  async function findBindingId(m, p) {
    if (p.bindingId) return p.bindingId;
    const want = canonDir(p.workspaceDir);
    const b = [...(dataByMachine.get(m.machineId)?.bindings.values() || [])]
      .find((x) => !x.adhoc && canonDir(x.workspaceDir) === want && x.name === p.name);
    return b?.id || null;
  }
  async function doPick(m, p) {
    const cwd = canonDir(p.workspaceDir);
    await post('/api/twin/agents/bindings', { name: p.name, machineId: m.machineId, workspaceDir: cwd, description: p.description || undefined, enabled: true, runtime: LOCAL ? 'local' : 'remote' });
    showToast(`picked ${p.name}`);
    state.sel = { type: 'agent', mid: m.machineId, dir: cwd, kind: 'disk', id: p.name };
    await reloadMachine(m);
  }
  async function doSetEnabled(m, p, enabled) {
    const id = await findBindingId(m, p);
    if (!id) { showToast('no binding found', { error: true }); return; }
    await patch(`/api/twin/agents/bindings/${encodeURIComponent(id)}`, { enabled });
    showToast(`${enabled ? 'enabled' : 'disabled'} ${p.name}`);
    await reloadMachine(m);
  }
  async function doSetDefaultOn(m, p, defaultOn) {
    const id = await findBindingId(m, p);
    if (!id) { showToast('no binding found', { error: true }); return; }
    await patch(`/api/twin/agents/bindings/${encodeURIComponent(id)}`, { defaultOn });
    showToast(`${p.name}: ${defaultOn ? 'default-on (every chat)' : 'opt-in only'}`);
    await reloadMachine(m);
  }
  async function doResync(m, p) {
    const id = await findBindingId(m, p);
    if (!id) { showToast('no binding found', { error: true }); return; }
    await patch(`/api/twin/agents/bindings/${encodeURIComponent(id)}`, { description: p.description || '' });
    showToast(`re-synced ${p.name}`);
    await reloadMachine(m);
  }
  async function doUnpick(m, p) {
    const id = await findBindingId(m, p);
    if (!id) return;
    await del(`/api/twin/agents/bindings/${encodeURIComponent(id)}`);
    showToast(`un-picked ${p.name}`);
    state.sel = { type: 'agent', mid: m.machineId, dir: p.workspaceDir, kind: 'disk', id: p.name };
    await reloadMachine(m);
  }
  async function doAddFolder(m, dir) {
    dir = canonDir(dir);
    await post(`/api/twin/terminus/machines/${encodeURIComponent(m.machineId)}/workspace-dirs`, { workspaceDir: dir });
    showToast('folder added');
    state.expanded.add(kFolder(m.machineId, dir));
    state.seenFolders.add(kFolder(m.machineId, dir));
    state.sel = { type: 'folder', mid: m.machineId, dir };
    await reloadMachine(m);
  }
  async function doRemoveFolder(m, dir) {
    await api('DELETE', `/api/twin/terminus/machines/${encodeURIComponent(m.machineId)}/workspace-dirs`, { workspaceDir: dir });
    showToast('folder removed');
    state.sel = { type: 'machine', mid: m.machineId };
    await reloadMachine(m);
  }
  async function doAddAdhoc(m, dir) {
    dir = canonDir(dir);
    const r = await api('POST', '/api/twin/agents/adhoc', { machineId: m.machineId, workspaceDir: dir, displayName: 'New custom agent', description: '', body: '', enabled: true, runtime: LOCAL ? 'local' : 'remote' });
    if (r && r.id) state.sel = { type: 'agent', mid: m.machineId, dir, kind: 'adhoc', id: r.id };
    showToast('added custom agent');
    await reloadMachine(m);
  }
  async function doSetAdhocEnabled(m, a, enabled) {
    await patch(`/api/twin/agents/bindings/${encodeURIComponent(a.id)}`, { enabled });
    showToast(enabled ? 'enabled' : 'disabled');
    await reloadMachine(m);
  }
  async function doDeleteAdhoc(m, a) {
    await api('DELETE', `/api/twin/agents/bindings/${encodeURIComponent(a.id)}`);
    showToast('deleted');
    state.sel = { type: 'folder', mid: m.machineId, dir: a.workspaceDir };
    await reloadMachine(m);
  }

  // ---- action bars surfaced in the detail header ----
  function fileActionBar(m, p) {
    const bar = h('div', { class: 'sa-actionbar' });
    if (!p.bound) {
      const pick = h('button', { class: 'small primary', title: 'Pick this sub-agent' }, '+ Pick');
      pick.addEventListener('click', async () => { pick.disabled = true; try { await doPick(m, p); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); pick.disabled = false; } });
      bar.appendChild(pick);
      return bar;
    }
    const cb = h('input', { type: 'checkbox', ...(p.enabled ? { checked: 'checked' } : {}) });
    cb.addEventListener('change', async () => { cb.disabled = true; try { await doSetEnabled(m, p, cb.checked); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); cb.checked = !cb.checked; cb.disabled = false; } });
    bar.appendChild(h('label', { class: 'small', style: 'display:flex;align-items:center;gap:6px;cursor:pointer' }, cb, h('span', {}, 'Enabled for dispatch')));
    const dcb = h('input', { type: 'checkbox', ...(dataByMachine.get(m.machineId)?.bindings.get(p.bindingId)?.defaultOn ? { checked: 'checked' } : {}) });
    dcb.addEventListener('change', async () => { dcb.disabled = true; try { await doSetDefaultOn(m, p, dcb.checked); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); dcb.checked = !dcb.checked; dcb.disabled = false; } });
    bar.appendChild(h('label', { class: 'small', title: 'Default-on: available in every chat with no per-chat opt-in (unioned into the allowlist at runtime).', style: 'display:flex;align-items:center;gap:6px;cursor:pointer' }, dcb, h('span', {}, 'Default-on')));
    if (isDrift(m, p)) {
      const rb = h('button', { class: 'small', title: 'On-disk description changed — re-sync the stored copy' }, '↻ Re-sync');
      rb.addEventListener('click', async () => { rb.disabled = true; try { await doResync(m, p); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); rb.disabled = false; } });
      bar.appendChild(rb);
    }
    const xb = h('button', { class: 'small danger', title: 'Un-pick (remove + forget config)' }, '✕ Un-pick');
    xb.addEventListener('click', async () => { if (!await confirmDialog(`Un-pick "${p.name}"? This removes it and its saved model / mode / skills config.`)) return; xb.disabled = true; try { await doUnpick(m, p); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); xb.disabled = false; } });
    bar.appendChild(xb);
    return bar;
  }
  function adhocActionBar(m, a) {
    const bar = h('div', { class: 'sa-actionbar' });
    const cb = h('input', { type: 'checkbox', ...(a.enabled ? { checked: 'checked' } : {}) });
    cb.addEventListener('change', async () => { cb.disabled = true; try { await doSetAdhocEnabled(m, a, cb.checked); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); cb.checked = !cb.checked; cb.disabled = false; } });
    bar.appendChild(h('label', { class: 'small', style: 'display:flex;align-items:center;gap:6px;cursor:pointer' }, cb, h('span', {}, 'Enabled for dispatch')));
    const dcb = h('input', { type: 'checkbox', ...(a.defaultOn ? { checked: 'checked' } : {}) });
    dcb.addEventListener('change', async () => { dcb.disabled = true; try { await patch(`/api/twin/agents/bindings/${encodeURIComponent(a.id)}`, { defaultOn: dcb.checked }); showToast(dcb.checked ? 'default-on (every chat)' : 'opt-in only'); await reloadMachine(m); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); dcb.checked = !dcb.checked; dcb.disabled = false; } });
    bar.appendChild(h('label', { class: 'small', title: 'Default-on: available in every chat with no per-chat opt-in.', style: 'display:flex;align-items:center;gap:6px;cursor:pointer' }, dcb, h('span', {}, 'Default-on')));
    const xb = h('button', { class: 'small danger', title: 'Delete this custom agent' }, '✕ Delete');
    xb.addEventListener('click', async () => { if (!await confirmDialog(`Delete custom agent "${a.displayName || '(unnamed)'}"?`)) return; xb.disabled = true; try { await doDeleteAdhoc(m, a); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); xb.disabled = false; } });
    bar.appendChild(xb);
    return bar;
  }

  // ---- detail panels (one card each; detailBox is a plain column) ----
  function renderMachinePanel(m) {
    const online = m.online !== false;
    const name = LOCAL ? 'Current machine' : (m.identity?.name || m.hostname || m.machineId);
    const mc = machineCounts(m);
    const d = dataByMachine.get(m.machineId);
    const card = h('div', { class: 'card', style: 'padding:14px' });
    card.appendChild(h('div', { class: 'form-row', style: 'justify-content:space-between;align-items:center;gap:10px' },
      h('div', { style: 'display:flex;align-items:center;gap:8px;font-weight:700;font-size:16px;min-width:0' },
        h('span', {}, LOCAL ? '💻' : (m.identity?.emoji || '🖥️')), h('span', { style: 'overflow:hidden;text-overflow:ellipsis' }, name)),
      LOCAL ? null : h('div', { style: 'display:flex;align-items:center;gap:8px;white-space:nowrap' },
        h('span', { class: `status-pill ${online ? 'ok' : 'bad'}` }, online ? 'online' : 'offline'),
        ...(m.isServer ? [h('span', { class: 'mini-pill hub' }, 'hub host')] : []))));
    const dl = h('dl', { class: 'kv', style: 'margin-top:10px' });
    const row = (k, v) => { dl.appendChild(h('dt', {}, k)); dl.appendChild(h('dd', {}, v ?? '—')); };
    if (!LOCAL) {
      if (m.identity?.description) card.appendChild(h('p', { class: 'muted small', style: 'margin-top:8px' }, m.identity.description));
      row('Machine ID', h('span', { class: 'mono' }, m.machineId));
      row('Hostname', h('span', { class: 'mono' }, m.hostname || '—'));
      row('Role', m.isServer ? 'server (hub host)' : 'agent');
      row('Platform', `${m.platform || '—'} · agent ${m.agentVersion || '—'}`);
      if (Array.isArray(m.shells) && m.shells.length) row('Shells', h('span', { class: 'mono' }, m.shells.join(', ')));
      if (Array.isArray(m.identity?.tags) && m.identity.tags.length) row('Tags', m.identity.tags.join(', '));
      if (m.lastHeartbeat) row('Last heartbeat', h('span', { title: new Date(m.lastHeartbeat).toLocaleString() }, formatRelative(m.lastHeartbeat)));
      if (m.connectedAt) row('Connected', h('span', { title: new Date(m.connectedAt).toLocaleString() }, formatRelative(m.connectedAt)));
    }
    row('Sub-agents', `${mc.c} custom · ${mc.p} picked · ${mc.a} available · ${(d?.dirs?.length || 0)} folder(s)`);
    card.appendChild(dl);
    if (d?.error) card.appendChild(h('div', { class: 'small err', style: 'margin-top:8px' }, `scan failed: ${d.error}`));
    card.appendChild(h('div', { class: 'sa-section-title' }, 'Folders'));
    const dirInput = h('input', { type: 'text', class: 'mono', placeholder: 'C:/src/your-repo', style: 'flex:1' });
    const addBtn = h('button', { class: 'small primary' }, '+ Add folder');
    addBtn.addEventListener('click', async () => { const dir = dirInput.value.trim(); if (!dir) return; addBtn.disabled = true; try { await doAddFolder(m, dir); } catch (e) { showToast(`add failed: ${e.message}`, { error: true }); addBtn.disabled = false; } });
    card.appendChild(h('div', { class: 'form-row', style: 'gap:6px;margin-top:4px' }, dirInput, addBtn));
    card.appendChild(h('div', { class: 'small muted', style: 'margin-top:8px' }, 'Add a folder containing ', h('code', {}, '.github/agents/*.md'), ' profiles to discover sub-agents.'));
    return card;
  }
  function renderFolderPanel(m, dir) {
    const it = agentItems(m, dir);
    const total = it.adhocs.length + it.picked.length + it.available.length;
    const card = h('div', { class: 'card', style: 'padding:14px' });
    const rescanBtn = h('button', { class: 'small', title: 'Re-scan this folder for profiles' }, '↻ Re-scan');
    rescanBtn.addEventListener('click', async () => { rescanBtn.disabled = true; try { await reloadMachine(m); } finally { rescanBtn.disabled = false; } });
    const removeBtn = h('button', { class: 'small danger', title: 'Remove this folder' }, '✕ Remove');
    removeBtn.addEventListener('click', async () => { if (!await confirmDialog(`Remove folder "${dir}"? Picked sub-agents here will be forgotten.`)) return; removeBtn.disabled = true; try { await doRemoveFolder(m, dir); } catch (e) { showToast(`remove failed: ${e.message}`, { error: true }); removeBtn.disabled = false; } });
    card.appendChild(h('div', { class: 'form-row', style: 'justify-content:space-between;align-items:center;gap:10px' },
      h('div', { style: 'display:flex;align-items:center;gap:8px;font-weight:700;font-size:15px;min-width:0' },
        h('span', {}, '📁'), h('span', { style: 'overflow:hidden;text-overflow:ellipsis' }, folderBase(dir))),
      h('div', { style: 'display:flex;gap:6px;white-space:nowrap' }, rescanBtn, removeBtn)));
    card.appendChild(h('div', { class: 'small mono muted', style: 'margin-top:6px;word-break:break-all' }, dir));
    const dl = h('dl', { class: 'kv', style: 'margin-top:10px' });
    dl.appendChild(h('dt', {}, 'Machine')); dl.appendChild(h('dd', {}, `${m.identity?.emoji || '🖥️'} ${m.identity?.name || m.machineId}`));
    dl.appendChild(h('dt', {}, 'Profiles')); dl.appendChild(h('dd', {}, `${total} (${it.adhocs.length} custom · ${it.picked.length} picked · ${it.available.length} available)`));
    card.appendChild(dl);
    for (const e of it.errs) card.appendChild(h('div', { class: 'small err', style: 'margin-top:6px' }, `scan error: ${e.scanError}`));
    const addBtn = h('button', { class: 'small primary', style: 'margin-top:12px' }, '+ Add custom agent');
    addBtn.addEventListener('click', async () => { addBtn.disabled = true; try { await doAddAdhoc(m, dir); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); addBtn.disabled = false; } });
    card.appendChild(addBtn);
    return card;
  }

  function paintDetail() {
    if (!detailBox) return;
    detailBox.innerHTML = '';
    const s = state.sel;
    if (!s) { detailBox.appendChild(h('div', { class: 'empty-state small' }, 'Select a machine, folder, or sub-agent on the left.')); return; }
    const m = machines.find((x) => x.machineId === s.mid);
    if (!m) { detailBox.appendChild(h('div', { class: 'empty-state small' }, 'Machine not found — refresh.')); return; }
    if (s.type === 'machine') { detailBox.appendChild(renderMachinePanel(m)); return; }
    if (s.type === 'folder') { detailBox.appendChild(renderFolderPanel(m, s.dir)); return; }
    if (s.kind === 'adhoc') {
      const a = [...(dataByMachine.get(m.machineId)?.bindings.values() || [])].find((b) => b.adhoc && b.id === s.id);
      if (!a) { detailBox.appendChild(h('div', { class: 'empty-state small' }, 'Custom agent not found — it may have been removed.')); return; }
      detailBox.appendChild(renderAdhocDetail(a, s.dir, () => reloadMachine(m), adhocActionBar(m, a)));
      return;
    }
    const p = (dataByMachine.get(m.machineId)?.profiles || []).find((x) => x.workspaceDir === s.dir && x.name === s.id);
    if (!p) { detailBox.appendChild(h('div', { class: 'empty-state small' }, 'Definition not found — re-scan the folder.')); return; }
    const binding = dataByMachine.get(m.machineId)?.bindings.get(p.bindingId);
    detailBox.appendChild(renderProfileDetail(m.machineId, p, () => reloadMachine(m), defaultModel, binding, fileActionBar(m, p), LOCAL));
  }

  function paintTree() {
    if (!treeBody) return;
    const q = (state.filter || '').trim().toLowerCase();
    const match = (s) => !q || String(s || '').toLowerCase().includes(q);
    const cur = selKey();
    treeBody.innerHTML = '';

    const mkRow = (cls, indent, opts) => {
      const kids = [h('span', { class: 'mtree-tw' }, opts.twist || '')];
      if (opts.dot) kids.push(opts.dot);
      kids.push(h('span', { class: 'mtree-nm' }, opts.label));
      kids.push(h('span', { class: 'mtree-right' }, ...(opts.right || [])));
      const row = h('div', { class: `mtree-row ${cls}${opts.sel ? ' sel' : ''}${opts.off ? ' off' : ''}`, style: `padding-left:${indent}px`, ...(opts.onclick ? { onclick: opts.onclick } : {}) }, ...kids);
      return row;
    };

    for (const m of machines) {
      const mid = m.machineId;
      const d = dataByMachine.get(mid);
      const online = m.online !== false;
      const name = m.identity?.name || m.hostname || mid;
      let descMatch = false;
      for (const dir of (d?.dirs || [])) {
        if (match(folderBase(dir)) || match(dir)) { descMatch = true; break; }
        const it = agentItems(m, dir);
        if ([...it.adhocs, ...it.picked, ...it.available].some((x) => match(x.displayName || x.name))) { descMatch = true; break; }
      }
      if (!(match(name) || match(mid) || descMatch)) continue;
      const mexp = LOCAL ? true : state.expanded.has(kMachine(mid));
      treeBody.appendChild(mkRow('machine', 8, {
        twist: mexp ? '▾' : '▸',
        dot: h('span', { class: `mtree-dot ${online ? 'ok' : 'off'}` }),
        label: LOCAL ? '💻 Current machine' : `${m.identity?.emoji || '🖥️'} ${name}`,
        right: LOCAL ? [] : [h('span', { class: `mini-pill ${online ? 'ok' : 'bad'}` }, online ? 'online' : 'offline'), ...(m.isServer ? [h('span', { class: 'mini-pill hub' }, 'hub')] : [])],
        sel: cur === kMachine(mid),
        onclick: () => { toggleExpand(kMachine(mid)); state.sel = { type: 'machine', mid }; paintTree(); paintDetail(); },
      }));
      if (!mexp) continue;
      if (!d || !d.metaLoaded) { treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:24px' }, h('span', { class: 'small muted' }, '⋯ loading folders…'))); continue; }
      if (d.error) { treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:24px' }, h('span', { class: 'small err' }, `load failed: ${d.error}`))); continue; }
      if ((d.dirs || []).length === 0) { treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:24px' }, h('span', { class: 'small muted' }, LOCAL ? 'no folders — select Current machine to add one' : 'no folders — select the machine to add one'))); continue; }
      for (const dir of (d?.dirs || [])) {
        const it = agentItems(m, dir);
        const fHasAgent = [...it.adhocs, ...it.picked, ...it.available].some((x) => match(x.displayName || x.name));
        if (!(match(folderBase(dir)) || match(dir) || fHasAgent || match(name))) continue;
        const fk = kFolder(mid, dir);
        const fexp = state.expanded.has(fk);
        const fc = folderCounts(m, dir);
        treeBody.appendChild(mkRow('folder', 22, {
          twist: fexp ? '▾' : '▸',
          label: `📁 ${folderBase(dir)}`,
          right: [h('span', { class: 'mtree-count', title: 'picked+custom / total' }, `${fc.c + fc.p}/${fc.total}`)],
          sel: cur === fk,
          onclick: () => { toggleExpand(fk); state.sel = { type: 'folder', mid, dir }; paintTree(); paintDetail(); },
        }));
        if (!fexp) continue;
        if (!d.profilesLoaded) {
          treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:46px' }, h('span', { class: 'small muted' }, scanningProfiles.has(mid) ? '⋯ scanning agents…' : '⋯ pending scan…')));
        }
        if (d.profileError) treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:46px' }, h('span', { class: 'small err' }, `scan failed: ${d.profileError}`)));
        for (const e of it.errs) treeBody.appendChild(h('div', { class: 'mtree-row', style: 'padding-left:46px' }, h('span', { class: 'small err' }, `scan error: ${e.scanError}`)));
        const groups = [['Custom', it.adhocs, true], ['Picked', it.picked, false], ['Available', it.available, false]];
        for (const [glabel, list, isAdhocGroup] of groups) {
          const shown = list.filter((x) => match(x.displayName || x.name) || match(name) || match(folderBase(dir)));
          if (!isAdhocGroup && shown.length === 0) continue;
          const gk = kGroup(mid, dir, glabel);
          // Default: Custom / Picked expanded, Available collapsed — applied once
          // per group so a manual toggle afterwards sticks.
          if (!state.seenGroups.has(gk)) { state.seenGroups.add(gk); if (glabel !== 'Available') state.expanded.add(gk); }
          // An active filter force-expands groups so matches inside a collapsed
          // (e.g. Available) group are still visible.
          const gexp = q ? true : state.expanded.has(gk);
          treeBody.appendChild(h('div', { class: 'mtree-row grp', style: 'padding-left:28px', onclick: () => { toggleExpand(gk); paintTree(); } },
            h('span', { class: 'mtree-tw' }, gexp ? '▾' : '▸'),
            h('span', { class: 'mtree-nm' }, glabel),
            h('span', { class: 'mtree-count' }, String(list.length))));
          if (!gexp) continue;
          for (const x of shown) {
            const id = isAdhocGroup ? x.id : x.name;
            const off = isAdhocGroup ? !x.enabled : (x.bound && !x.enabled);
            const ak = kAgent(mid, dir, isAdhocGroup ? 'adhoc' : 'disk', id);
            const right = [];
            if (!isAdhocGroup && isDrift(m, x)) right.push(h('span', { class: 'mtree-drift', title: 'on-disk description changed — re-sync' }, '↻'));
            right.push(agentStateBadge(isAdhocGroup ? 'adhoc' : (x.bound ? (x.enabled ? 'picked' : 'disabled') : 'available')));
            treeBody.appendChild(mkRow('agent', 48, {
              label: `${isAdhocGroup ? '✨' : '📄'} ${isAdhocGroup ? (x.displayName || '(unnamed)') : x.name}`,
              right, off,
              sel: cur === ak,
              onclick: () => { state.sel = { type: 'agent', mid, dir, kind: isAdhocGroup ? 'adhoc' : 'disk', id }; paintTree(); paintDetail(); },
            }));
          }
          if (isAdhocGroup) {
            const addRow = h('div', { class: 'mtree-row add', style: 'padding-left:48px' }, '+ Add custom agent');
            addRow.addEventListener('click', async () => { addRow.style.pointerEvents = 'none'; try { await doAddAdhoc(m, dir); } catch (e) { showToast(`failed: ${e.message}`, { error: true }); addRow.style.pointerEvents = ''; } });
            treeBody.appendChild(addRow);
          }
        }
      }
    }
    if (!treeBody.childElementCount) treeBody.appendChild(h('div', { class: 'small muted', style: 'padding:12px' }, 'No matches.'));
  }

  async function load() {
    refreshBtn.disabled = true;
    if (!LOCAL) loadStatus();
    body.innerHTML = '';
    body.appendChild(h('div', { class: 'small muted' }, 'loading…'));
    let failed = null;
    if (LOCAL) {
      machines = [{ machineId: 'local', identity: { name: 'This host', emoji: '💻' }, online: true, isServer: true }];
    } else {
      try {
        const r = await get('/api/twin/terminus/machines');
        machines = r.machines || [];
      } catch (err) { failed = err.message; machines = []; }
    }
    defaultModel = await get('/api/twin/agents/main').then((mains) => mains?.[0]?.model || '').catch(() => '');
    countEl.textContent = failed ? '' : (LOCAL ? 'this host' : `${machines.length} machine(s)`);
    refreshBtn.disabled = false;
    body.innerHTML = '';

    if (failed) {
      guide.open = true;
      const disabled = /enabled is not true/i.test(failed);
      body.appendChild(h('div', { class: 'empty-state' },
        disabled
          ? 'Terminus is disabled. Flip the “Terminus enabled” toggle above, then restart Twin.'
          : `Failed to reach the hub: ${failed}. Check the hub status above and that the terminus agent is running.`));
      return;
    }
    if (machines.length === 0) {
      guide.open = true;
      body.appendChild(h('div', { class: 'empty-state' },
        'No terminus machines available. Check the hub status above, then make sure a terminus agent is connected (see the setup guide).'));
      return;
    }

    // Default-expand each machine the first time we see it.
    for (const m of machines) {
      if (!state.seen.has(m.machineId)) { state.expanded.add(kMachine(m.machineId)); state.seen.add(m.machineId); }
    }
    // Drop a stale selection (machine/folder/agent no longer present).
    if (state.sel && !machines.some((x) => x.machineId === state.sel.mid)) state.sel = null;
    if (!state.sel) state.sel = { type: 'machine', mid: machines[0].machineId };

    // Collapse / expand the CURRENTLY SELECTED item itself:
    //   machine → that machine; folder → that folder; agent → the group it
    //   belongs to (Custom / Picked / Available). Acts only on the selection,
    //   so the highlighted node is always the one that toggles.
    function toggleSelectedNode() {
      const s = state.sel;
      if (!s) { showToast('select a machine, folder, or agent first'); return; }
      let key = null;
      if (s.type === 'machine') key = kMachine(s.mid);
      else if (s.type === 'folder') key = kFolder(s.mid, s.dir);
      else if (s.type === 'agent') {
        let group = 'Available';
        if (s.kind === 'adhoc') group = 'Custom';
        else {
          const p = (dataByMachine.get(s.mid)?.profiles || []).find((x) => x.workspaceDir === s.dir && x.name === s.id);
          group = p && p.bound ? 'Picked' : 'Available';
        }
        key = kGroup(s.mid, s.dir, group);
        state.seenGroups.add(key);
      }
      if (!key) return;
      toggleExpand(key);
      paintTree();
      paintDetail();
    }

    // Two-column layout — painted IMMEDIATELY (before any per-machine data) so
    // machines are visible at once. Each machine's folders/agents then stream in
    // independently; a single slow/hanging machine never blocks the rest.
    body.innerHTML = '';
    const wrap = h('div', { class: 'machines-tree-wrap' });
    const treeCard = h('div', { class: 'card machines-tree' });
    const filterInput = h('input', { type: 'text', class: 'small', placeholder: 'filter machines / folders / agents…', style: 'flex:1' });
    filterInput.value = state.filter || '';
    filterInput.addEventListener('input', () => { state.filter = filterInput.value; paintTree(); });
    const collapseSelBtn = h('button', { class: 'small', title: 'Collapse / expand the selected item' }, '⇕');
    collapseSelBtn.addEventListener('click', () => toggleSelectedNode());
    const expandAllBtn = h('button', { class: 'small', title: 'Expand everything' }, '⤢');
    expandAllBtn.addEventListener('click', () => {
      for (const m of machines) {
        state.expanded.add(kMachine(m.machineId));
        for (const dir of (dataByMachine.get(m.machineId)?.dirs || [])) {
          state.expanded.add(kFolder(m.machineId, dir));
          for (const g of ['Custom', 'Picked', 'Available']) { const gk = kGroup(m.machineId, dir, g); state.seenGroups.add(gk); state.expanded.add(gk); }
        }
      }
      paintTree();
    });
    const collapseAllBtn = h('button', { class: 'small', title: 'Collapse everything' }, '⤡');
    collapseAllBtn.addEventListener('click', () => { state.expanded.clear(); paintTree(); });
    treeCard.appendChild(h('div', { class: 'machines-tree-head' }, filterInput, collapseSelBtn, expandAllBtn, collapseAllBtn));
    treeBody = h('div', { class: 'machines-tree-body' });
    treeCard.appendChild(treeBody);
    detailBox = h('div', { class: 'machines-detail' });
    wrap.appendChild(treeCard);
    wrap.appendChild(detailBox);
    body.appendChild(wrap);

    paintTree();
    paintDetail();

    // Stream each machine's data in independently. Phase 1 (meta: folders +
    // bindings) is hub-local and fast — folders appear right away. Phase 2
    // (profiles) is the slow remote scan and fills the agent groups when it
    // lands. Errors are isolated per machine.
    for (const m of machines) {
      loadMachineMeta(m).then(() => {
        for (const dir of (dataByMachine.get(m.machineId)?.dirs || [])) {
          const fk = kFolder(m.machineId, dir);
          if (!state.seenFolders.has(fk)) { state.expanded.add(fk); state.seenFolders.add(fk); }
        }
        paintTree();
        if (state.sel && state.sel.mid === m.machineId) paintDetail();
        return loadMachineProfiles(m);
      }).then(() => {
        paintTree();
        if (state.sel && state.sel.mid === m.machineId) paintDetail();
      }).catch((err) => {
        // Defensive: loaders already swallow their own errors, but never let a
        // single machine's failure reject silently.
        const e = entryFor(m.machineId); e.error = e.error || String(err); e.metaLoaded = true; e.profilesLoaded = true;
        paintTree();
      });
    }
  }
  await load();
}

// ── Machines tree-view state (persists across reloads + page navigations) ──
// expanded: keys (kMachine/kFolder) currently open. seen / seenFolders: nodes
// we've already auto-expanded once (so manual collapses stick). sel: the
// currently selected node. filter: the live filter string.
const machinesTreeState = {
  expanded: new Set(),
  seen: new Set(),
  seenFolders: new Set(),
  seenGroups: new Set(),
  sel: null,
  filter: '',
};

// Basename of a workspace dir, for the tree label (full path stays in detail).
function folderBase(dir) {
  if (!dir) return '(folder)';
  const parts = String(dir).replace(/[\\/]+$/, '').split(/[\\/]/);
  return parts[parts.length - 1] || dir;
}

// Tiny right-aligned state badge for an agent row in the tree.
function agentStateBadge(state) {
  const map = {
    adhoc: { label: 'custom', color: 'var(--accent, #3b82f6)' },
    picked: { label: 'on', color: 'var(--ok, #5ec795)' },
    disabled: { label: 'off', color: 'var(--muted, #888)' },
    available: { label: 'available', color: 'var(--muted, #888)' },
  };
  const m = map[state] || map.available;
  return h('span', { class: 'mini-pill', style: `border-color:${m.color};color:${m.color}` }, m.label);
}

// Small colored pill identifying the agent TYPE: "Custom" (Twin-authored, no
// agent file) vs "File" (from a .github/agents/*.md profile on the machine).
function agentTypeBadge(kind) {
  const isCustom = kind === 'adhoc';
  return h('span', {
    class: 'small',
    title: isCustom ? 'Custom agent — defined here in Twin, no agent file' : 'File agent — discovered from .github/agents/*.md',
    style: `flex:0 0 auto;padding:0 7px;border-radius:999px;font-size:11px;line-height:17px;white-space:nowrap;border:1px solid ${isCustom ? 'var(--accent, #3b82f6)' : 'var(--border)'};color:${isCustom ? 'var(--accent, #3b82f6)' : 'var(--muted, #888)'}`,
  }, isCustom ? 'Custom' : 'File');
}

// Detail-panel editor for one Custom (ad-hoc) agent: editable displayName +
// "when to use" description (both read by the main agent) + body (the
// sub-agent's own system prompt, composed with the sub-contract on the remote
// Copilot session). No drift / no re-sync — the definition is Twin-authored,
// not synced from a remote file. Enable / delete live on the list row.
function renderAdhocDetail(adhoc, dir, reload, headerActions) {
  const wrap = h('div', { class: 'card', style: 'padding:14px' });

  const meta = adhoc.enabled ? { label: 'Enabled', color: 'var(--accent, #3b82f6)' } : { label: 'Disabled', color: 'var(--muted, #888)' };
  wrap.appendChild(h('div', { class: 'form-row', style: 'justify-content:space-between;align-items:center;gap:10px' },
    h('div', { style: 'display:flex;align-items:center;gap:8px;min-width:0;font-weight:700;font-size:15px' },
      h('span', { title: 'custom agent' }, '✨'),
      h('span', { style: 'overflow:hidden;text-overflow:ellipsis' }, adhoc.displayName || '(unnamed)')),
    h('div', { style: 'display:flex;align-items:center;gap:8px;white-space:nowrap' },
      agentTypeBadge('adhoc'),
      h('span', { class: 'small', style: `padding:2px 9px;border-radius:999px;border:1px solid ${meta.color};color:${meta.color}` }, meta.label))));
  if (headerActions) wrap.appendChild(headerActions);

  const nameInput = h('input', {
    type: 'text', value: adhoc.displayName || '', placeholder: 'Agent name',
    style: 'width:100%;box-sizing:border-box;margin-top:10px',
  });
  const descInput = h('textarea', {
    rows: '3', placeholder: 'When should the main agent dispatch this agent? (read by the main agent)',
    style: 'width:100%;box-sizing:border-box;margin-top:6px;resize:vertical',
  });
  descInput.value = adhoc.description || '';
  const bodyInput = h('textarea', {
    rows: '8', placeholder: 'Sub-agent system prompt — persona & instructions (composed with the sub-contract for the dispatched session)',
    style: 'width:100%;box-sizing:border-box;margin-top:6px;resize:vertical;font-family:var(--mono, monospace)',
  });
  bodyInput.value = adhoc.body || '';
  wrap.appendChild(h('label', { class: 'small muted', style: 'display:block;margin-top:10px' }, 'Name (shown to the main agent)'));
  wrap.appendChild(nameInput);
  wrap.appendChild(h('label', { class: 'small muted', style: 'display:block;margin-top:8px' }, 'When to use (main-agent-facing)'));
  wrap.appendChild(descInput);
  wrap.appendChild(h('label', { class: 'small muted', style: 'display:block;margin-top:8px' }, 'System prompt (sub-agent body)'));
  wrap.appendChild(bodyInput);

  const saveBtn = h('button', { class: 'small primary', disabled: 'disabled' }, 'Save');
  const status = h('span', { class: 'small muted' }, '');
  const baseline = { n: nameInput.value, d: descInput.value, b: bodyInput.value };
  const refreshDirty = () => {
    saveBtn.disabled = nameInput.value === baseline.n && descInput.value === baseline.d && bodyInput.value === baseline.b;
  };
  nameInput.addEventListener('input', refreshDirty);
  descInput.addEventListener('input', refreshDirty);
  bodyInput.addEventListener('input', refreshDirty);
  saveBtn.addEventListener('click', async () => {
    saveBtn.disabled = true; status.textContent = 'saving…';
    try {
      await patch(`/api/twin/agents/bindings/${encodeURIComponent(adhoc.id)}`, {
        displayName: nameInput.value.trim(),
        description: descInput.value,
        body: bodyInput.value,
      });
      status.textContent = 'saved ✓';
      if (reload) await reload();
    } catch (err) { status.textContent = ''; showToast(`failed: ${err.message}`, { error: true }); saveBtn.disabled = false; }
  });
  wrap.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:10px' }, saveBtn, status));
  wrap.appendChild(h('div', { class: 'small mono muted', style: 'margin-top:8px;word-break:break-all' }, `dispatches with cwd = ${dir}`));
  return wrap;
}

// Sub-agent (local) page = the EXACT remote page in local mode: same tree,
// custom editor, pick/enable, config card. Only the machine layer is masked
// (one implicit "Current machine", no terminus). See renderMachines(mode).
async function renderLocalSubs() { return renderMachines('local'); }




// (membership badge, description, workspace dir, drift/disabled hints) plus the
// dynamic-config form. All membership actions (pick / enable / re-sync /
// un-pick) live on the list rows; the only button here is Save config.
function renderProfileDetail(machineId, profile, reload, defaultModel, binding, headerActions, localMode) {
  const wrap = h('div', { class: 'card', style: 'padding:14px' });

  if (profile.scanError) {
    wrap.appendChild(h('div', { class: 'small err' }, `scan error: ${profile.scanError}`));
    return wrap;
  }

  const meta = !profile.bound ? { label: 'Available', color: 'var(--muted, #888)' }
    : profile.enabled ? { label: 'Enabled', color: 'var(--accent, #3b82f6)' }
      : { label: 'Disabled', color: 'var(--muted, #888)' };

  wrap.appendChild(h('div', { class: 'form-row', style: 'justify-content:space-between;align-items:center;gap:10px' },
    h('div', { style: 'font-weight:700;font-size:15px' }, profile.name || '(unnamed)'),
    h('div', { style: 'display:flex;align-items:center;gap:8px;white-space:nowrap' },
      agentTypeBadge('disk'),
      h('span', { class: 'small', style: `padding:2px 9px;border-radius:999px;border:1px solid ${meta.color};color:${meta.color}` }, meta.label))));
  if (headerActions) wrap.appendChild(headerActions);

  if (profile.description) {
    wrap.appendChild(h('div', { class: 'small muted', style: 'margin-top:8px;max-height:130px;overflow:auto;white-space:pre-wrap;line-height:1.45' }, profile.description));
  }
  wrap.appendChild(h('div', { class: 'small mono muted', style: 'margin-top:6px;word-break:break-all' }, profile.workspaceDir));

  // Informational hints only (the re-sync / pick / enable controls live in the
  // panel header above).
  const diskDesc = (profile.description || '').trim();
  const storedDesc = (binding?.description || '').trim();
  const descDrifted = profile.bound && diskDesc !== storedDesc;
  if (!profile.bound) {
    wrap.appendChild(h('div', { class: 'small muted', style: 'margin-top:10px' }, localMode ? 'Pick it (above) to set model / context tier / skills.' : 'Pick it (above) to set model / mode / skills.'));
  } else if (descDrifted) {
    wrap.appendChild(h('div', { class: 'small', style: 'margin-top:10px;color:var(--warn, #d08700)' }, '↻ On-disk description changed — use “Re-sync” above to update the stored copy.'));
  } else if (!profile.enabled) {
    wrap.appendChild(h('div', { class: 'small muted', style: 'margin-top:10px' }, 'Disabled: config saved, not active in chats.'));
  }

  // --- Config form (only when bound — definitions have no binding) ---
  if (profile.bound) {
    wrap.appendChild(renderConfigForm(profile, defaultModel, binding, !profile.enabled, localMode));
  }

  return wrap;
}

// The model / mode / skill-dirs form for a bound (picked or parked) sub-agent.
function renderConfigForm(profile, defaultModel, binding, dimmed, localMode) {
  const box = h('div', { style: `margin-top:14px;border-top:1px solid var(--border);padding-top:12px;${dimmed ? 'opacity:0.75' : ''}` });
  box.appendChild(h('div', { class: 'small muted', style: 'font-weight:600;margin-bottom:8px' }, 'Configuration'));

  const effectiveModel = profile.model || defaultModel || '';
  const DEFAULT_MODE = 'autopilot'; // terminus copilot dispatch default

  const modelInput = h('input', { type: 'text', class: 'mono', style: 'flex:1', value: binding?.model || effectiveModel });
  const modelHint = h('span', { class: 'small muted', style: 'white-space:nowrap' },
    binding?.model ? 'override' : (profile.model ? 'from profile' : 'global default'));
  const modeSelect = h('select', { value: binding?.agentMode || DEFAULT_MODE },
    h('option', { value: 'interactive' }, 'interactive'),
    h('option', { value: 'plan' }, 'plan'),
    h('option', { value: 'autopilot' }, 'autopilot'),
    h('option', { value: 'shell' }, 'shell'));
  const modeHint = h('span', { class: 'small muted', style: 'white-space:nowrap' }, binding?.agentMode ? 'override' : 'default');
  // inherit (empty) = use the sub-agent default (long_context / 1M). Persisted to binding.contextTier.
  const tierSelect = h('select', { value: binding?.contextTier || '' },
    h('option', { value: '' }, '— inherit (long_context)'),
    h('option', { value: 'default' }, 'default (200k)'),
    h('option', { value: 'long_context' }, 'long_context (1M)'));
  const tierHint = h('span', { class: 'small muted', style: 'white-space:nowrap' }, binding?.contextTier ? 'override' : 'default');
  const skillsInput = h('input', { type: 'text', class: 'mono', style: 'flex:1', placeholder: '(none) — comma-separated paths', value: (binding?.skillDirectories || []).join(', ') });
  // Local-only: launch the attended ui-server with --allow-all-paths so the sub
  // can read/write/run OUTSIDE its cwd (e.g. touch a sibling repo). Off by default.
  const allowPathsCb = h('input', { type: 'checkbox', ...(binding?.allowAllPaths ? { checked: '' } : {}) });
  const saveBtn = h('button', { class: 'small primary', disabled: 'disabled' }, 'Save config');
  const cfgStatus = h('span', { class: 'small muted' }, '');

  // Baseline = the values as first rendered. Save stays disabled until one of
  // the fields actually diverges from this baseline ("a real change").
  let baseline = { model: modelInput.value, mode: modeSelect.value, tier: tierSelect.value, skills: skillsInput.value, paths: allowPathsCb.checked };
  function refreshDirty() {
    const dirty = modelInput.value !== baseline.model
      || (!localMode && modeSelect.value !== baseline.mode)
      || tierSelect.value !== baseline.tier
      || skillsInput.value !== baseline.skills
      || (localMode && allowPathsCb.checked !== baseline.paths);
    saveBtn.disabled = !dirty;
  }

  modelInput.addEventListener('input', () => {
    modelHint.textContent = modelInput.value.trim() === effectiveModel ? (profile.model ? 'from profile' : 'global default') : 'override';
    refreshDirty();
  });
  modeSelect.addEventListener('change', () => {
    modeHint.textContent = modeSelect.value === DEFAULT_MODE ? 'default' : 'override';
    refreshDirty();
  });
  tierSelect.addEventListener('change', () => {
    tierHint.textContent = tierSelect.value ? 'override' : 'default';
    refreshDirty();
  });
  skillsInput.addEventListener('input', refreshDirty);
  allowPathsCb.addEventListener('change', refreshDirty);

  box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center' },
    h('span', { class: 'small', style: 'width:80px' }, 'Model'), modelInput, modelHint));
  if (!localMode) box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:6px' },
    h('span', { class: 'small', style: 'width:80px' }, 'Mode'), modeSelect, modeHint));
  box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:6px' },
    h('span', { class: 'small', style: 'width:80px' }, 'Context tier'), tierSelect, tierHint));
  box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:6px' },
    h('span', { class: 'small', style: 'width:80px' }, 'Skill dirs'), skillsInput));
  if (localMode) box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:6px' },
    h('span', { class: 'small', style: 'width:80px' }, 'All paths'), allowPathsCb,
    h('span', { class: 'small muted' }, 'let this sub read/write/run OUTSIDE its folder (e.g. sibling repos)')));
  box.appendChild(h('div', { class: 'form-row', style: 'gap:8px;align-items:center;margin-top:10px' }, saveBtn, cfgStatus));

  saveBtn.addEventListener('click', async () => {
    const id = profile.bindingId;
    if (!id) { showToast('pick the sub-agent first', { error: true }); return; }
    saveBtn.disabled = true;
    cfgStatus.textContent = 'saving…';
    const skillDirectories = skillsInput.value.split(',').map((s) => s.trim()).filter(Boolean);
    try {
      await patch(`/api/twin/agents/bindings/${encodeURIComponent(id)}`, {
        model: modelInput.value.trim() || null,
        agentMode: localMode ? null : (modeSelect.value || null),
        contextTier: tierSelect.value || null,
        skillDirectories,
        ...(localMode ? { allowAllPaths: allowPathsCb.checked } : {}),
      });
      baseline = { model: modelInput.value, mode: modeSelect.value, tier: tierSelect.value, skills: skillsInput.value, paths: allowPathsCb.checked };
      cfgStatus.textContent = 'saved ✓';
      setTimeout(() => { cfgStatus.textContent = ''; }, 2000);
    } catch (err) {
      cfgStatus.textContent = '';
      showToast(`save failed: ${err.message}`, { error: true });
      refreshDirty();
    }
  });

  return box;
}

async function renderCrossTwinSettings(container, conversationId, setValue) {
  container.replaceChildren(h('p', { class: 'muted' }, 'Loading...'));
  try {
    const cfg = await get('/api/twin/cross-twin' + (conversationId ? '?conversationId=' + encodeURIComponent(conversationId) : ''));
    const inherited = conversationId && cfg.channelScoped && cfg.scopeId !== conversationId;
    const updateValue = () => setValue(!cfg.enabled ? 'Off'
      : !conversationId ? 'On' : `${inherited ? 'Inherited · ' : ''}${cfg.permissions.length ? cfg.permissions.length + ' permissions' : 'Reply only'}`, {
      saved: conversationId && cfg.permissions !== undefined ? { kind: inherited ? 'inherited' : 'explicit',
        value: cfg.permissions.length ? cfg.permissions.join(', ') : 'Reply only' } : { kind: 'unknown' },
      effective: { kind: 'resolved', value: !cfg.enabled ? 'Inactive — bot-wide Fleet access is off'
        : conversationId ? 'The saved shared-scope permissions apply; replies to received messages remain allowed'
          : 'This bot is available to its owner’s other enabled bots' },
      source: { kind: !conversationId ? 'unknown' : !cfg.enabled ? 'bot' : cfg.channelScoped ? 'channel' : 'conversation',
        detail: !conversationId ? 'The service does not distinguish a saved Fleet choice from its default' : undefined },
      running: { kind: 'observed', target: 'Fleet admission policy', value: cfg.enabled ? 'On' : 'Off',
        detail: 'Loaded Copilot guidance has not been checked' },
    });
    updateValue();
    const note = h('p', { class: 'muted' });
    const result = h('p', { role: 'status', 'aria-live': 'polite' });
    const controls = [];
    const rows = [];
    if (!conversationId) {
      const toggle = h('input', { type: 'checkbox', id: 'cross-twin-enabled', checked: cfg.enabled });
      const explain = () => {
        note.textContent = toggle.checked
          ? 'This bot can be discovered and contacted by your other enabled bots. Choose what each chat or channel may initiate in its configuration.'
          : 'This bot is hidden from Twin Fleet discovery. Twin Fleet tools, messages, replies and extension API access are blocked. Normal Teams conversations are unaffected.';
      };
      toggle.addEventListener('change', async () => {
        toggle.disabled = true;
        try {
          const saved = await put('/api/twin/cross-twin', { enabled: toggle.checked });
          cfg.enabled = saved.enabled;
          updateValue();
          result.textContent = 'Access updated. Tools and guidance refresh at the next conversation turn.';
        } catch (err) {
          result.textContent = 'Could not save: ' + err.message;
          showToast(result.textContent, { error: true });
        } finally {
          toggle.checked = cfg.enabled;
          toggle.disabled = false;
          explain();
        }
      });
      explain();
      rows.push(h('label', {}, toggle, ' Enable Twin Fleet'));
    } else {
      note.textContent = !cfg.enabled
        ? 'Enable Twin Fleet in bot settings to use these permissions.'
        : 'Choose what this Chat may ask your other bots to do; replies to received Fleet messages stay allowed.';
      for (const [key, title, detail] of [
        ['view', 'View', 'Read bot status, conversations, messages and schedules.'],
        ['send', 'Send messages', 'Continue conversations on your other bots.'],
        ['schedules', 'Manage schedules', 'Create, change, enable, disable or delete schedules on your other bots.'],
      ]) {
        const checkbox = h('input', { type: 'checkbox', checked: cfg.permissions.includes(key), disabled: !cfg.enabled || inherited });
        controls.push([key, checkbox]);
        rows.push(h('div', { style: 'margin:10px 0' }, h('label', {}, checkbox, ' ' + title), h('div', { class: 'small muted' }, detail)));
      }
      if (inherited) rows.push(h('p', { class: 'muted' }, 'Inherited from shared settings. ',
        h('a', { href: '#/conversations/' + encodeURIComponent(cfg.scopeId) }, cfg.channelScoped ? 'Edit channel configuration' : 'Open Chat settings')));
    }
    const save = conversationId && !inherited ? h('button', { class: 'btn btn-primary', disabled: !cfg.enabled, onclick: async () => {
      save.disabled = true;
      try {
        const permissions = controls.filter(([, control]) => control.checked).map(([key]) => key);
        await put('/api/twin/cross-twin', { conversationId: cfg.scopeId, permissions });
        cfg.permissions = permissions;
        updateValue();
        result.textContent = 'Saved.';
      } catch (err) { result.textContent = 'Could not save: ' + err.message; }
      finally { save.disabled = false; }
    } }, 'Save') : null;
    container.replaceChildren(...[note, ...rows, save, result].filter(Boolean));
    if (save) registerUnsavedForm(container, () => controls.some(([key, control]) => control.checked !== cfg.permissions.includes(key)));
  } catch (err) {
    setValue('Unavailable', { saved: { kind: 'unavailable' }, effective: { kind: 'unknown' },
      source: { kind: 'unknown', detail: 'Fleet configuration could not be read' } });
    container.replaceChildren(h('p', { role: 'alert' }, 'Could not load: ' + err.message));
  }
}

function settingsCard(title, value = 'Loading...', open = false, setting = null) {
  return h('details', { class: 'card settings-card', open, 'data-setting': setting },
    h('summary', {}, h('span', { class: 'settings-title' }, title), ' ',
      h('span', { class: 'settings-value muted' }, value)));
}

function setSettingsValue(card, value, state = {}) {
  card.querySelector('.settings-value').textContent = value;
  const unavailable = /^(loading|unavailable|configuration error)/i.test(value);
  setSettingState(card, {
    saved: { kind: unavailable ? 'unavailable' : 'unknown', detail: unavailable ? 'Configuration could not be read' : 'The status endpoint does not report the explicit saved choice' },
    effective: unavailable ? { kind: 'unknown' } : { kind: 'resolved', value },
    source: { kind: 'unknown', detail: unavailable ? 'Configuration request failed' : 'The status endpoint does not distinguish an override from a default' },
    running: { kind: 'not-checked' },
    ...state,
  });
}

function renderCopilotQuota(container, quota) {
  container.innerHTML = '';
  const labels = {
    healthy: 'On track',
    risk: 'May run out',
    exhausted: 'Quota used',
    unlimited: 'Unlimited',
    unavailable: 'Unavailable',
  };
  const status = Object.hasOwn(labels, quota?.status) ? quota.status : 'unavailable';
  const validDate = (value) => {
    const date = typeof value === 'string' ? new Date(value) : null;
    return date && Number.isFinite(date.getTime()) ? date : null;
  };
  const tooltipId = `copilot-quota-tip-${Math.random().toString(36).slice(2)}`;
  const detail = [];
  if (quota?.account) detail.push(`GitHub account: ${quota.account}.`);
  if (Number.isFinite(quota?.creditsUsed) && Number.isFinite(quota?.entitlement)) {
    detail.push(`${quota.creditsUsed.toLocaleString()} of ${quota.entitlement.toLocaleString()} premium AI credits used.`);
  }
  const asOf = validDate(quota?.asOf);
  const resetAt = validDate(quota?.resetAt);
  const forecastAt = validDate(quota?.forecastAt);
  if (asOf) detail.push(`Usage sampled ${asOf.toLocaleString()}.`);
  if (resetAt) detail.push(`Quota resets ${resetAt.toLocaleString()}.`);
  if (forecastAt) detail.push('Forecast uses average usage over the elapsed UTC billing month.');
  if (quota?.detail) detail.push(quota.detail);

  const widget = h('div', {
    class: `copilot-quota ${status}`,
    tabindex: '0',
    'aria-label': `GitHub Copilot monthly quota: ${labels[status]}`,
    'aria-describedby': tooltipId,
  });
  const percent = Number.isFinite(quota?.percentUsed) ? quota.percentUsed : null;
  const compactPercent = percent == null ? '—' : `${Math.round(percent)}%`;
  const forecast = status === 'risk' && forecastAt
    ? `Forecast ${forecastAt.toLocaleDateString(undefined, { month: 'short', day: 'numeric', timeZone: 'UTC' })}`
    : labels[status];
  widget.style.setProperty('--quota-used', `${Math.min(100, Math.max(0, percent || 0))}%`);
  widget.append(
    h('div', { class: 'copilot-quota-ring', 'aria-hidden': 'true' },
      h('strong', {}, status === 'unlimited' ? '∞' : compactPercent)),
    h('div', { class: 'copilot-quota-copy' },
      h('div', { class: 'copilot-quota-title' }, 'Copilot AI credits'),
      h('div', { class: 'copilot-quota-forecast' }, forecast)),
    h('span', { class: 'copilot-quota-info', 'aria-hidden': 'true' }, 'ⓘ'),
    h('span', { class: 'copilot-quota-tooltip', id: tooltipId, role: 'tooltip' },
      detail.join(' ') || 'GitHub Copilot quota could not be loaded.'),
  );
  container.appendChild(widget);
}

function createOnboardNewBotButton({ id, className = 'btn' } = {}) {
  const label = 'Onboard a new bot';
  const btn = h('button', {
    type: 'button',
    ...(id ? { id } : {}),
    class: className,
    title: 'Launch twin start --onboard to add another bot on this machine',
  }, label);
  btn.addEventListener('click', async () => {
    if (btn.disabled) return;
    btn.disabled = true;
    btn.textContent = 'Starting…';
    try {
      const res = await fetch(withBase('/api/onboard-new-bot'), {
        method: 'POST',
        headers: { accept: 'application/json' },
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || data.message || `HTTP ${res.status}`);
      showToast(BASE_PREFIX
        ? 'Started twin start --onboard on the bot’s machine. Open the new local Console on that machine to finish onboarding.'
        : 'Started onboarding for a new bot — a new Console window will open shortly.');
      setTimeout(() => {
        btn.disabled = false;
        btn.textContent = label;
      }, 2000);
    } catch (err) {
      btn.disabled = false;
      btn.textContent = label;
      showToast(`Could not start new-bot onboarding: ${err.message}`, { error: true });
    }
  });
  return btn;
}

// Minimalist onboarding screen when no bot is configured yet:
// inline cloud bot picker (no modal) plus secondary zip/folder options.
function renderOnboardingView(status) {
  const page = h('div', { class: 'page console-page onboarding-page' });
  const card = h('section', { class: 'onboarding-card', 'aria-labelledby': 'onboarding-title' });
  const list = h('div', { class: 'cloud-onboard-list', id: 'onboarding-bot-list' });
  const refreshBtn = h('button', { type: 'button', class: 'small ghost', id: 'onboarding-refresh-btn' }, 'Refresh');
  const portalUrl = portalUrlFromStatus(status);
  let connecting = false;

  card.appendChild(h('div', { class: 'onboarding-head' },
    h('div', {},
      h('h1', { id: 'onboarding-title' }, 'Connect a bot'),
      h('p', { class: 'muted onboarding-sub' }, 'Bots registered to your account, newest first.')),
    refreshBtn));
  card.appendChild(list);

  const setConnectButtonsDisabled = (disabled) => {
    list.querySelectorAll('button').forEach((button) => { button.disabled = disabled; });
    refreshBtn.disabled = disabled;
  };

  const connect = async (bot, btn) => {
    if (connecting) return;
    connecting = true;
    setConnectButtonsDisabled(true);
    btn.textContent = 'Connecting…';
    try {
      const res = await fetch(withBase('/api/cloud-onboard'), {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'accept': 'application/json' },
        body: JSON.stringify({ botAppId: bot.botAppId, relayBaseUrl: bot.relayBaseUrl }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      setUnconfiguredChrome(false);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      await applyInstanceLabel(data.status);
      showToast(`connected to ${bot.displayName}`);
      if (data.shortcuts?.length) showToast('desktop shortcut created');
      await renderSettings();
      void refreshStatus();
    } catch (err) {
      connecting = false;
      setConnectButtonsDisabled(false);
      btn.textContent = 'Connect';
      showToast(`connect failed: ${err.message}`, { error: true });
    }
  };

  // Secondary onboarding options: collapsed by default when cloud bots load,
  // auto-expanded when cloud bootstrap is not configured (standard self-hosted OSS flow).
  const alternatives = h('div', { class: 'onboarding-alternatives' });

  const zipDetails = h('details', { class: 'onboarding-alt', id: 'onboarding-zip-section' },
    h('summary', {}, 'Or import a bundle zip'));
  const zipBody = h('div', { class: 'onboarding-alt-body' });
  const portalLabel = portalUrl
    ? h('a', { href: portalUrl, target: '_blank', rel: 'noopener' }, 'relay portal')
    : 'relay portal';
  if (portalUrl && portalLabel instanceof HTMLElement) wireExternalLink(portalLabel);
  zipBody.appendChild(h('p', {},
    'Select the ', h('code', {}, 'twin-bundle.zip'),
    ' you downloaded from the ', portalLabel,
    ' to connect this agent to your bot.'));
  const fileInput = h('input', { type: 'file', accept: '.zip,application/zip', id: 'settings-bundle-input' });
  const submitBtn = h('button', { type: 'button', class: 'primary', disabled: true }, 'Import bundle');
  fileInput.addEventListener('change', () => {
    submitBtn.disabled = !fileInput.files?.length;
  });
  submitBtn.addEventListener('click', async () => {
    if (!fileInput.files?.[0]) return;
    submitBtn.disabled = true;
    submitBtn.textContent = 'Importing…';
    try {
      const fd = new FormData();
      fd.append('bundle', fileInput.files[0]);
      const res = await fetch(withBase('/api/onboard'), {
        method: 'POST',
        headers: { 'accept': 'application/json' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      setUnconfiguredChrome(false);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      await applyInstanceLabel(data.status);
      showToast('bundle imported');
      await renderSettings();
      void refreshStatus();
    } catch (err) {
      submitBtn.disabled = false;
      submitBtn.textContent = 'Import bundle';
      showToast(`onboard failed: ${err.message}`, { error: true });
    }
  });
  zipBody.appendChild(h('div', { class: 'form-row' }, fileInput, submitBtn));
  zipDetails.appendChild(zipBody);
  alternatives.appendChild(zipDetails);

  const migrateDetails = h('details', { class: 'onboarding-alt', id: 'onboarding-migrate-section' },
    h('summary', {}, 'Or migrate from an existing data folder'));
  const migrateBody = h('div', { class: 'onboarding-alt-body' });
  migrateBody.appendChild(h('p', {},
    'Moving from another checkout? Enter the path to your old data folder (e.g. ',
    h('code', {}, 'C:\\path\\to\\data'),
    ') and Twin will copy every bot\u2019s config and database into this install.'));
  const pathInput = h('input', {
    type: 'text',
    placeholder: 'C:\\path\\to\\data',
    id: 'settings-import-path',
    style: 'flex:1;min-width:16rem',
  });
  const importBtn = h('button', { type: 'button', class: 'primary', disabled: true }, 'Import from folder');
  pathInput.addEventListener('input', () => {
    importBtn.disabled = !pathInput.value.trim();
  });
  importBtn.addEventListener('click', async () => {
    const sourcePath = pathInput.value.trim();
    if (!sourcePath) return;
    importBtn.disabled = true;
    importBtn.textContent = 'Importing…';
    try {
      const res = await fetch(withBase('/api/import-data-dir'), {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'accept': 'application/json' },
        body: JSON.stringify({ sourcePath }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      const lines = (data.imported || []).map((b) => `${b.displayName || b.botAppId.slice(0, 8)}: ${b.status}`);
      showToast(`import: ${lines.join('; ') || 'nothing'}`);
      if (data.note) showToast(data.note);
      if (data.status?.cfgLoaded) {
        setUnconfiguredChrome(false);
        await applyInstanceLabel(data.status);
      }
      await renderSettings();
      void refreshStatus();
    } catch (err) {
      importBtn.disabled = false;
      importBtn.textContent = 'Import from folder';
      showToast(`import failed: ${err.message}`, { error: true });
    }
  });
  migrateBody.appendChild(h('div', { class: 'form-row' }, pathInput, importBtn));
  migrateDetails.appendChild(migrateBody);
  alternatives.appendChild(migrateDetails);

  const loadBots = async () => {
    refreshBtn.disabled = true;
    list.replaceChildren(h('p', { class: 'muted' }, 'Looking up your bots…'));
    let data;
    try {
      data = await get('/api/cloud-bots');
    } catch (err) {
      if (!list.isConnected) return;
      list.replaceChildren(
        h('p', { class: 'bad' }, `Could not reach the relay: ${err.message}`),
        h('p', { class: 'muted small' },
          'Set ', h('code', {}, 'TWIN_RELAY_BOOTSTRAP_URL'), ' and ', h('code', {}, 'TWIN_PORTAL_SCOPE'), ' and click Refresh, or import a bundle zip below.'),
      );
      zipDetails.open = true;
      refreshBtn.disabled = false;
      return;
    }
    if (!list.isConnected) return;
    list.replaceChildren();
    for (const relayError of data.relayErrors || []) {
      list.appendChild(h('p', { class: 'bad small' },
        `${relayError.baseUrl} unavailable — ${relayError.error}`));
    }
    if (!data.bots?.length) {
      const portalLink = portalUrl
        ? h('a', { href: portalUrl, target: '_blank', rel: 'noopener' }, 'relay portal')
        : 'relay portal';
      if (portalUrl && portalLink instanceof HTMLElement) wireExternalLink(portalLink);
      list.appendChild(h('p', { class: 'muted' },
        'No bots are registered to your account yet. Create one in the ', portalLink, ' first.'));
      refreshBtn.disabled = false;
      return;
    }
    for (const bot of data.bots) {
      const created = bot.createdAt ? new Date(bot.createdAt).toLocaleDateString() : null;
      const btn = h('button', { type: 'button', class: 'primary' }, 'Connect');
      btn.addEventListener('click', () => connect(bot, btn));
      list.appendChild(h('div', { class: 'cloud-onboard-row' },
        h('div', {},
          h('div', { class: 'cloud-onboard-name' }, bot.displayName,
            bot.online ? h('span', { class: 'cloud-onboard-inuse' }, 'in use') : null),
          h('div', { class: 'muted small' },
            h('code', {}, bot.botAppId.slice(0, 8)),
            created ? ` · created ${created}` : '',
            ` · ${new URL(bot.relayBaseUrl).hostname}`)),
        btn));
    }
    refreshBtn.disabled = false;
  };
  refreshBtn.addEventListener('click', () => void loadBots());

  card.appendChild(alternatives);
  page.appendChild(card);
  main.appendChild(page);
  void loadBots();
}

function buildSettingsModeShortcut() {
  const endpoint = '/api/twin/agents/main/default/overrides';
  const card = h('section', { class: 'card settings-mode-card', 'aria-labelledby': 'settings-mode-title', 'data-setting': 'agent-mode' });
  const configLink = h('a', { href: '#/settings?setting=model', class: 'small' }, 'Model & runtime →');
  card.appendChild(h('div', { class: 'settings-mode-heading' },
    h('h2', { id: 'settings-mode-title' }, 'Agent mode'), configLink));
  const choices = h('div', { class: 'settings-mode-choices', role: 'group', 'aria-label': 'Agent mode' });
  const hint = h('div', { class: 'small muted', role: 'status', 'aria-live': 'polite' }, 'Loading mode…');
  const reset = h('button', { type: 'button', class: 'small ghost', disabled: true }, 'Use agent default');
  let snapshot;
  let busy = true;
  const buttons = ['autopilot', 'interactive'].map((mode) => {
    const button = h('button', {
      type: 'button', class: `settings-mode-choice ${mode}`, disabled: true,
      'aria-pressed': 'false',
    },
    h('span', { class: 'settings-mode-symbol', 'aria-hidden': 'true' }),
    h('span', {},
      h('strong', {}, mode === 'autopilot' ? 'Autopilot' : 'Interactive'),
      h('span', { class: 'settings-mode-caption' }, mode === 'autopilot' ? 'Run autonomously' : 'Work step by step')),
    h('span', { class: 'settings-mode-indicator', 'aria-hidden': 'true' }));
    button.addEventListener('click', () => save(mode));
    choices.appendChild(button);
    return button;
  });

  function sync() {
    const effective = snapshot?.effective.agentMode;
    buttons.forEach((button, index) => {
      const selected = effective === ['autopilot', 'interactive'][index];
      button.setAttribute('aria-pressed', String(selected));
      button.disabled = busy || selected;
    });
    reset.disabled = busy || snapshot?.overrides.agentMode === undefined;
    if (snapshot) {
      const inherited = snapshot.overrides.agentMode === undefined;
      hint.textContent = `${inherited ? 'Using agent default' : 'Saved choice'}: ${effective}.`;
      setSettingState(card, {
        saved: inherited ? { kind: 'inherited', detail: 'Agent default' } : { kind: 'explicit', value: snapshot.overrides.agentMode },
        effective: { kind: 'resolved', value: effective },
        source: { kind: inherited ? 'agent-default' : 'bot' },
      });
    }
  }

  async function save(mode) {
    if (busy) return;
    busy = true;
    sync();
    try {
      snapshot = await updateMainOverrides('default', current => {
        const next = { ...current };
        if (mode === undefined) delete next.agentMode;
        else next.agentMode = mode;
        return next;
      });
      showToast(mode === undefined ? 'Agent mode reset to default' : 'mode saved');
    } catch (err) {
      showToast(`save failed: ${err.message}`, { error: true });
    } finally {
      busy = false;
      sync();
    }
  }

  reset.addEventListener('click', () => save(undefined));
  card.appendChild(choices);
  card.appendChild(h('div', { class: 'settings-mode-footer' }, hint, reset));
  get(endpoint).then((resp) => {
    snapshot = resp;
    busy = false;
    sync();
  }, (err) => {
    hint.textContent = `Mode unavailable: ${err.message}`;
    setSettingState(card, { saved: { kind: 'unavailable' }, effective: { kind: 'unavailable' } });
  });
  return card;
}

function buildThemeCard() {
  const theme = window.__twinTheme;
  const card = settingsCard('Theme', '', true, 'theme');
  const mode = h('select', { id: 'console-theme' },
    h('option', { value: 'dark' }, 'Dark'),
    h('option', { value: 'light' }, 'Light'));
  const accent = h('input', { type: 'color', id: 'console-accent', class: 'theme-color' });
  const avatarIcon = h('img', { class: 'theme-avatar-icon', alt: '', 'aria-hidden': 'true', hidden: true });
  const useAvatar = h('button', {
    type: 'button',
    id: 'console-accent-avatar',
    class: 'theme-avatar-btn',
    hidden: true,
    onclick: () => {
      const avatar = theme.getAvatar?.();
      if (avatar?.accent) save(avatar.accent);
    },
  }, avatarIcon, 'Use bot avatar color');
  const sync = () => {
    const value = theme.get();
    const avatar = theme.getAvatar?.() ?? null;
    mode.value = value.mode;
    const displayedAccent = value.accent
      || getComputedStyle(document.documentElement).getPropertyValue('--brand-bg').trim();
    accent.value = displayedAccent;
    const suffix = value.accent && avatar && value.accent === avatar.accent ? ' (bot avatar)' : '';
    card.querySelector('.settings-value').textContent = `${value.mode === 'light' ? 'Light' : 'Dark'} \u00b7 ${displayedAccent}${suffix}`;
    useAvatar.hidden = !avatar;
    useAvatar.disabled = !avatar || value.accent === avatar.accent;
    if (avatar) {
      if (avatar.url) {
        avatarIcon.src = avatar.url;
        avatarIcon.hidden = false;
      } else {
        avatarIcon.hidden = true;
        avatarIcon.removeAttribute?.('src');
      }
      useAvatar.title = value.accent === avatar.accent
        ? `Currently using this bot's avatar color (${avatar.accent})`
        : `Use the dominant color from this bot's avatar (${avatar.accent})`;
    }
  };
  const save = (color = theme.get().accent) => {
    void persistConsoleTheme({ mode: mode.value, accent: color });
    sync();
  };
  mode.addEventListener('change', () => save());
  accent.addEventListener('input', () => save(accent.value));
  const reset = h('button', {
    type: 'button',
    id: 'console-theme-reset',
    onclick: () => {
      void persistConsoleTheme(null);
      sync();
    },
  }, 'Reset to default');
  const onThemeChange = () => {
    if (!card.isConnected) {
      window.removeEventListener('twin-theme-change', onThemeChange);
      return;
    }
    sync();
  };
  window.addEventListener('twin-theme-change', onThemeChange);
  card.append(
    h('div', { class: 'form-row' },
      h('label', { class: 'row', for: 'console-theme' }, 'Theme', mode),
      h('label', { class: 'row', for: 'console-accent' }, 'Accent color', accent),
      useAvatar,
      reset),
    h('p', { class: 'small muted' }, 'Applies immediately and is saved for this bot across browsers. Defaults to Teams purple; pick a custom color or your bot\u2019s avatar color. Accent shades adjust to keep text readable.'),
  );
  sync();
  return card;
}

async function renderSettings() {
  settingsNavigation?.dispose();
  settingsNavigation = null;
  let status;
  try {
    status = await get('/api/status');
  } catch (err) {
    main.innerHTML = '';
    main.appendChild(h('div', { class: 'page console-page settings-page' },
      h('h1', {}, 'Settings'),
      h('div', { class: 'empty-state' }, `Failed to load status: ${err.message}`),
    ));
    return;
  }

  main.innerHTML = '';
  setUnconfiguredChrome(!status.cfgLoaded);
  if (!status.cfgLoaded) {
    renderOnboardingView(status);
    return;
  }

  configurationBotName = status.displayName || status.botAppId;
  const page = h('div', { class: 'page console-page settings-page' });
  page.appendChild(h('h1', {}, 'Settings'));
  page.appendChild(h('p', { class: 'muted settings-lede' },
    `Twin local console — port ${status.port} · configured`));
  page.appendChild(buildThemeCard());

  page.appendChild(buildSettingsModeShortcut());
  {
    const runtime = settingsCard('Model & runtime', 'Settings for main sessions', true, 'model');
    const fields = SESSION_CONFIG_GROUPS.flatMap(group => group.fields);
    const labels = { model: 'Main model', contextTier: 'Context tier', reasoningEffort: 'Thinking effort' };
    const form = buildSessionConfigForm({
      groups: [{ title: 'Model choices', fields: fields.filter(field => Object.hasOwn(labels, field.key))
        .map(field => ({ ...field, label: labels[field.key] })) }],
      title: 'Model, context & thinking',
      allowClearAll: false,
      onState: ({ ready, defaults, overrides, error }) => {
        const selected = { ...defaults, ...overrides };
        setSettingOverview(runtime, { model: {
          value: ready ? String(selected.model ?? 'Copilot default') : error ? 'Unavailable' : 'Loading…',
          source: ready ? overrides.model === undefined ? 'Agent default' : 'Saved choice' : '',
          detail: ready ? isFusionModel(selected.model) ? 'Context and thinking are managed by Fusion.'
            : `Context: ${selected.contextTier ?? 'Copilot default'} · Thinking: ${selected.reasoningEffort ?? 'Copilot default'}` : '',
          note: ready ? 'Running main session not checked.' : error ? 'Open Main model to retry.' : '',
        } });
      },
    });
    form.panel.open = true;
    runtime.appendChild(form.details);
    const advanced = h('a', { href: '#/agents', class: 'small' }, 'Advanced session settings in System Prompt');
    advanced.addEventListener('click', () => { pendingSessionConfigOpen = true; });
    runtime.appendChild(advanced);
    page.appendChild(runtime);
    void form.load('default');

    const knowledge = settingsCard(SETTINGS_ENTRIES.knowledge.title, 'Choose a channel', false, 'knowledge');
    knowledge.append(h('p', { class: 'small muted' }, 'Choose a channel to override its Memory or Workspace setting.'),
      h('a', { href: '#/conversations' }, 'Choose a channel in Conversations'));
    page.appendChild(knowledge);
    const conversationTools = settingsCard('Tools for a conversation', 'Choose a chat or channel', false, 'conversation-tools');
    conversationTools.append(h('p', {}, `Select a chat or channel, then open Capabilities & behavior for ${SETTING_LABELS.agent}, ${SETTING_LABELS.mcp} and ${SETTING_LABELS.subagents}.`),
      h('a', { href: '#/conversations' }, 'Choose a conversation'));
    page.appendChild(conversationTools);
    const access = settingsCard('Access, tools & credits', 'Permissions and usage', false, 'access');
    access.appendChild(h('a', { href: '#/users' }, 'Open access & credits'));
    page.appendChild(access);
  }

  // --- BOT IDENTITY CARD ----------------------------------------------
  if (status.cfgLoaded) {
    const bot = settingsCard('Bot', status.displayName || 'Configured', false, 'bot');
    const dl = h('dl', { class: 'kv' });
    const row = (k, v) => {
      dl.appendChild(h('dt', {}, k));
      dl.appendChild(h('dd', {}, v ?? '—'));
    };
    dl.appendChild(h('dt', {}, 'Display name'));
    dl.appendChild(h('dd', { 'data-bot-detail': 'displayName' }, status.displayName ?? '—'));
    row('Bot app id', h('code', {}, status.botAppId || '—'));
    row('Owner', status.ownerUpn);
    row('Relay', h('code', {}, status.relayUrl || '—'));

    // Working directory. This is the same main-agent `workspaceDir` override
    // the Session config form on #/agents writes — same endpoint, same
    // inherit-vs-override semantics — surfaced here because it is the one
    // setting new users look for and would not think to open the prompt
    // editor to find.
    const wsInput = h('input', { type: 'text', class: 'mono', 'aria-label': 'Working directory', style: 'flex:1;min-width:0', placeholder: 'loading…', disabled: true });
    const wsBrowse = h('button', { class: 'small ghost' }, 'Browse…');
    const wsSave = h('button', { class: 'small', disabled: true }, 'Save');
    const wsHint = h('div', { class: 'small muted' }, '');
    let wsDefault = '';
    const showWorkspace = (resp) => setSettingOverview(page.querySelector('[data-setting="model"]'), {
      workspaceDir: {
        value: resp.overrides?.workspaceDir ?? resp.defaults?.workspaceDir ?? 'Not reported',
        source: resp.overrides?.workspaceDir === undefined ? 'Agent default' : 'Saved choice',
        detail: 'Used by new sessions.', note: 'Running sessions not checked.',
      },
    });
    const wsSync = () => {
      const v = wsInput.value.trim();
      const inherited = v === '' ;
      wsSave.disabled = v === (wsInput.dataset.saved ?? '');
      wsDirty.textContent = wsSave.disabled ? '' : '● unsaved';
      wsHint.textContent = inherited
        ? `Inherits ${wsDefault || 'the agent file default'}`
        : 'Replaces the default folder. Restart Copilot to apply it to existing main sessions.';
    };
    wsInput.addEventListener('input', wsSync);
    wsBrowse.addEventListener('click', () => openFolderPicker({
      initialPath: wsInput.value.trim() || wsDefault,
      onSelect: (dir) => { wsInput.value = dir; wsSync(); },
    }));
    get('/api/twin/agents/main/default/overrides').then((resp) => {
      wsDefault = (resp.defaults || {}).workspaceDir || '';
      const override = (resp.overrides || {}).workspaceDir;
      wsInput.value = override ?? '';
      wsInput.dataset.saved = wsInput.value;
      wsInput.placeholder = wsDefault || 'inherit';
      wsInput.disabled = false;
      wsSync();
      showWorkspace(resp);
    }, (err) => {
      wsInput.placeholder = `unavailable: ${err.message}`;
      wsHint.textContent = '';
      setSettingOverview(page.querySelector('[data-setting="model"]'), {
        workspaceDir: { value: 'Unavailable', note: 'Could not read the working directory. Refresh this page to retry.' },
      });
    });
    wsSave.addEventListener('click', async () => {
      wsSave.disabled = true;
      const v = wsInput.value.trim();
      try {
        const resp = await updateMainOverrides('default', current => {
          const next = { ...current };
          // Empty means inherit, not an empty working directory.
          if (v) next.workspaceDir = v;
          else delete next.workspaceDir;
          return next;
        });
        wsInput.dataset.saved = v;
        wsDefault = resp.defaults?.workspaceDir || '';
        wsInput.placeholder = wsDefault || 'inherit';
        showWorkspace(resp);
        showToast('workspace directory saved');
        wsSync();
      } catch (err) {
        wsSave.disabled = false;
        showToast(`save failed: ${err.message}`, { error: true });
      }
    });
    const wsOpen = h('a', { href: '#/agents', class: 'small' }, 'Advanced tools, skills & session settings →');
    wsOpen.addEventListener('click', () => { pendingSessionConfigOpen = true; });
    const wsDirty = h('span', { class: 'small muted', role: 'status' });
    registerUnsavedForm(wsInput, () => !wsInput.disabled && wsInput.value.trim() !== (wsInput.dataset.saved ?? ''));
    page.querySelector('[data-setting="model"]').appendChild(h('section', {},
      h('h3', {}, 'Working directory'),
      h('div', { class: 'form-row' }, wsInput, wsBrowse, wsSave, wsDirty),
      wsHint,
      h('div', { class: 'small', style: 'margin-top:4px' }, wsOpen),
    ));

    const botIdentityHost = h('div', { class: 'bi-card-host' });
    bot.appendChild(botIdentityHost);
    mountBotIdentityEditor(botIdentityHost, {
      status,
      withBase,
      apiFetch: get,
      wireExternalLink,
      showToast,
      onOpenUploadSteps: (latestStatus) => openTeamsAppUploadGuide(latestStatus ?? status),
      onSaved: (updatedStatus) => {
        if (!updatedStatus) return;
        applyInstanceLabel(updatedStatus);
        setSettingsValue(bot, updatedStatus.displayName || 'Configured');
        const pkgEl = document.getElementById('settings-bot-teams-package');
        if (pkgEl) pkgEl.textContent = teamsAppSummaryText(updatedStatus.teamsApp);
        const nameDd = bot.querySelector('[data-bot-detail="displayName"]');
        if (nameDd) nameDd.textContent = updatedStatus.displayName || '—';
      },
    });
    bot.appendChild(h('hr', { class: 'bi-divider' }));
    dl.appendChild(h('dt', {}, 'Teams package'));
    dl.appendChild(h('dd', { id: 'settings-bot-teams-package' }, teamsAppSummaryText(status.teamsApp)));
    bot.appendChild(dl);
    const portalActions = h('div', { class: 'settings-portal-actions' }, ...teamsAppSettingsActions(status, 'settings'));
    portalActions.appendChild(createOnboardNewBotButton({ id: 'settings-bot-onboard-new-bot', className: 'btn' }));
    for (const [task, label] of [['profile', 'Manage this bot in Portal ↗'], ['capability', 'Edit this bot’s capability card ↗']]) {
      const url = portalBotUrlFromStatus(status, task);
      if (!url) continue;
      const link = h('a', { href: url, target: '_blank', rel: 'noopener', class: 'btn' }, label);
      wireExternalLink(link);
      portalActions.appendChild(link);
    }
    bot.appendChild(portalActions);
    bot.appendChild(h('p', { class: 'small muted' }, portalActions.childElementCount
      ? `Links open Portal for ${status.displayName || 'this bot'} (${status.botAppId}). After editing name or avatar above, download and upload the updated Teams zip to show it in Teams — Teams may still cache the old bot name on message headers and existing 1:1 chats for 24+ hours (see Upload steps for refresh tips). Capability cards stay in Portal under Network > this bot.`
      : 'Portal links are unavailable: this bot needs a valid relay public URL and bot ID.'));
    page.appendChild(bot);
  }

  // --- STATUS CARD ----------------------------------------------------
  if (status.cfgLoaded) {
    const relayStarting = !status.relayConnected && status.relayStarting === true;
    const relayReconnecting = !status.relayConnected && !relayStarting && status.relayReconnecting === true;
    const relayCardSummary = status.relayConnected
      ? 'Connected'
      : relayStarting
        ? 'Starting…'
        : relayReconnecting
          ? 'Reconnecting…'
          : 'Offline';
    const sc = settingsCard('Status', relayCardSummary, false, 'status');
    sc.classList.add('settings-status-card');
    const quotaBox = h('div', { class: 'copilot-quota-wrap', role: 'status', 'aria-live': 'polite' });
    renderCopilotQuota(quotaBox, { status: 'unavailable', detail: 'Checking GitHub Copilot quota…' });
    get('/api/copilot-quota').then(
      (quota) => renderCopilotQuota(quotaBox, quota),
      (err) => renderCopilotQuota(quotaBox, { status: 'unavailable', detail: `Check failed: ${err.message}` }),
    );
    const sdl = h('dl', { class: 'kv' });
    const signedIn = status.signedInAs;
    sdl.appendChild(h('dt', {}, 'Sign-in'));
    const signinValue = h('dd', {}, signedIn
      ? h('span', { class: 'status-pill ok' }, '● ', signedIn)
      : h('span', { class: 'status-pill bad' }, 'not signed in'));
    sdl.appendChild(signinValue);
    sdl.appendChild(h('dt', {}, 'Relay connection'));
    const relayPill = h('span', {
      class: `status-pill ${status.relayConnected ? 'ok' : (relayStarting || relayReconnecting) ? 'warn' : 'bad'}`,
      id: 'settings-relay-status',
    }, status.relayConnected ? 'connected' : relayStarting ? 'starting' : relayReconnecting ? 'reconnecting' : 'offline');
    sdl.appendChild(h('dd', { class: 'relay-connection-actions' },
      relayPill, relayReconnectButton()));
    sdl.appendChild(h('dt', {}, 'Replies sent'));
    sdl.appendChild(h('dd', {}, String(status.replyCount ?? 0)));

    // --- Environment readiness (#32): Copilot CLI / GitHub / Azure login.
    // Azure reflects real token health, not just whether `az` is installed.
    const mkReadyDd = () => h('dd', {}, h('span', { class: 'status-pill' }, 'checking…'));
    const copilotDd = mkReadyDd();
    const githubDd = mkReadyDd();
    const azureDd = mkReadyDd();
    const localSubagentDd = mkReadyDd();
    sdl.appendChild(h('dt', {}, 'Copilot CLI'));
    sdl.appendChild(copilotDd);
    sdl.appendChild(h('dt', {}, 'GitHub'));
    sdl.appendChild(githubDd);
    sdl.appendChild(h('dt', {}, 'Azure login'));
    sdl.appendChild(azureDd);
    sdl.appendChild(h('dt', {}, 'Local sub-agents'));
    sdl.appendChild(localSubagentDd);
    const fillReady = (dd, check) => {
      dd.innerHTML = '';
      if (!check) { dd.appendChild(h('span', { class: 'status-pill bad' }, 'unknown')); return; }
      dd.appendChild(h('span', { class: `status-pill ${check.ok ? 'ok' : 'bad'}` }, check.ok ? 'ready' : 'action needed'));
      if (check.detail) dd.appendChild(h('span', { class: 'small muted', style: 'margin-left:8px' }, check.detail));
      // Copy-pasteable recovery command (issue #42): when a check reports a
      // self-service fix (e.g. a failed Copilot CLI install), render it as a
      // click-to-copy code block so the user can recover without hunting the log.
      if (check.recover) {
        const code = h('code', {
          class: 'mono',
          style: 'display:block;margin-top:6px;padding:6px 8px;background:var(--bg-elev2);border-radius:4px;cursor:pointer;white-space:pre-wrap',
          title: 'Click to copy',
        }, check.recover);
        code.addEventListener('click', () => {
          navigator.clipboard?.writeText(check.recover).then(
            () => showToast('Recovery command copied'),
            () => {},
          );
        });
        dd.appendChild(code);
      }
    };
    (async () => {
      try {
        const r = await get('/api/env-readiness');
        fillReady(copilotDd, r.copilot);
        fillReady(githubDd, r.github);
        fillReady(azureDd, r.azure);
        fillReady(localSubagentDd, r.localSubagent);
      } catch (err) {
        [copilotDd, githubDd, azureDd, localSubagentDd].forEach((dd) => {
          dd.innerHTML = '';
          dd.appendChild(h('span', { class: 'status-pill bad' }, `check failed: ${err.message}`));
        });
      }
    })();

    // --- Shortcut + start on login. These live in the Status card so they
    // inherit its pill colouring and so the card's summary can report them
    // alongside the relay state.
    const shortcutDd = h('dd', {}, h('span', { class: 'status-pill' }, 'checking…'));
    const startupDd = h('dd', {}, h('span', { class: 'status-pill' }, 'checking…'));
    const autoStartDd = h('dd', {}, h('span', { class: 'status-pill' }, 'checking…'));
    sdl.appendChild(h('dt', {}, 'Desktop shortcut'));
    sdl.appendChild(shortcutDd);
    sdl.appendChild(h('dt', {}, 'Startup entry'));
    sdl.appendChild(startupDd);
    sdl.appendChild(h('dt', {}, 'Start at sign-in'));
    sdl.appendChild(autoStartDd);
    get('/api/shortcuts').then((info) => {
      shortcutDd.innerHTML = '';
      startupDd.innerHTML = '';
      autoStartDd.innerHTML = '';
      if (!info.supported) {
        for (const dd of [shortcutDd, startupDd, autoStartDd]) {
          dd.appendChild(h('span', { class: 'small muted' }, 'Windows only'));
        }
        setSettingsShortcutSummary('');
        return;
      }
      const createShortcuts = async (btn) => {
        const label = btn.textContent;
        btn.disabled = true;
        btn.textContent = 'Creating…';
        try {
          const res = await fetch(withBase('/api/shortcuts'), { method: 'POST', headers: { accept: 'application/json' } });
          const data = await res.json().catch(() => ({}));
          if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
          showToast('shortcuts created');
          await renderSettings();
        } catch (err) {
          btn.disabled = false;
          btn.textContent = label;
          showToast(`shortcut failed: ${err.message}`, { error: true });
        }
      };
      const mkBtn = (present) => {
        const btn = h('button', { class: 'small' }, present ? 'Recreate' : 'Create');
        btn.addEventListener('click', () => createShortcuts(btn));
        return btn;
      };
      shortcutDd.appendChild(h('span', { class: `status-pill ${info.desktop ? 'ok' : 'bad'}` },
        info.desktop ? 'present' : 'missing'));
      shortcutDd.appendChild(mkBtn(info.desktop));

      const autoBox = h('input', { type: 'checkbox', id: 'settings-autostart' });
      autoBox.checked = !!info.autoStart;
      autoBox.addEventListener('change', async () => {
        const enabled = autoBox.checked;
        autoBox.disabled = true;
        try {
          const res = await fetch(withBase('/api/autostart'), {
            method: 'POST',
            headers: { 'content-type': 'application/json', accept: 'application/json' },
            body: JSON.stringify({ enabled }),
          });
          const data = await res.json().catch(() => ({}));
          if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
          await renderSettings();
        } catch (err) {
          autoBox.checked = !enabled;
          showToast(`auto start failed: ${err.message}`, { error: true });
        } finally {
          autoBox.disabled = false;
        }
      });
      // The entry's presence and the preference are reported separately:
      // "present" is about the file Windows runs, not about whether this bot
      // opted in, and one can be true while the other is false.
      startupDd.appendChild(h('span', { class: `status-pill ${info.startup ? 'ok' : 'bad'}` },
        info.startup ? 'present' : 'missing'));
      startupDd.appendChild(mkBtn(info.startup));

      autoStartDd.appendChild(h('span', { class: `status-pill ${info.autoStart ? 'ok' : 'bad'}` },
        info.autoStart ? 'on' : 'off'));
      autoStartDd.appendChild(h('label', { class: 'small', for: 'settings-autostart' },
        autoBox, h('span', {}, ' start this bot when I sign in')));
      // Toggle on with no entry is the silent failure: the switch reads on,
      // but Windows has nothing to run.
      if (info.autoStart && !info.startup) {
        autoStartDd.appendChild(h('div', { class: 'small err' },
          'Startup entry is missing — this bot will NOT start at sign-in.'));
      }
      setSettingsShortcutSummary([
        info.desktop ? 'shortcut ✓' : 'shortcut ✗',
        !info.autoStart ? 'startup off' : info.startup ? 'startup ✓' : 'startup ✗',
      ].join(' · '));
    }, (err) => {
      shortcutDd.innerHTML = '';
      startupDd.innerHTML = '';
      shortcutDd.appendChild(h('span', { class: 'status-pill bad' }, `check failed: ${err.message}`));
    });

    const relayNoteLabel = h('dt', { id: 'settings-relay-note-label', hidden: true });
    const relayNoteValue = h('dd', { id: 'settings-relay-note', hidden: true });
    sdl.append(relayNoteLabel, relayNoteValue);
    renderRelayStatusNote({
      connected: !!status.relayConnected,
      reconnecting: relayReconnecting,
      starting: relayStarting,
      relayError: status.lastConnectError || null,
      labelEl: relayNoteLabel,
      valueEl: relayNoteValue,
    });
    sc.append(quotaBox, sdl);
    setSettingOverview(sc, { relay: relayPill, signin: signinValue, copilot: copilotDd });
    page.appendChild(sc);
  }

  // --- WORKIQ DEFAULT -------------------------------------------------
  {
    const card = settingsCard('WorkIQ default', 'Loading...', false, 'workiq');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    (async () => {
      try {
        const config = await get('/api/twin/workiq/config');
        let enabled = config.enabled;
        let savedConfirmed = false;
        const toggle = h('input', { type: 'checkbox', id: 'workiq-default-enabled' });
        toggle.checked = enabled;
        const showWorkIqState = () => setSettingsValue(card, enabled ? 'On' : 'Off', {
          ...(savedConfirmed ? { saved: { kind: 'explicit', value: enabled ? 'On' : 'Off' }, source: { kind: 'bot' } } : {}),
          effective: { kind: 'resolved', value: enabled ? 'On' : 'Off', detail: 'Newly created conversations only; existing conversations are unchanged' },
          running: { kind: 'not-checked', detail: 'Loaded WorkIQ tools in existing sessions were not queried' },
        });
        showWorkIqState();
        toggle.addEventListener('change', async () => {
          toggle.disabled = true;
          try {
            const result = await put('/api/twin/workiq/config', { enabled: toggle.checked });
            enabled = result.enabled;
            savedConfirmed = true;
            showWorkIqState();
            showToast(`WorkIQ default: ${enabled ? 'on' : 'off'}`);
          } catch (err) {
            showToast(`Failed to save WorkIQ default: ${err.message}`, { error: true });
          } finally {
            toggle.checked = enabled;
            toggle.disabled = false;
          }
        });
        const workiqChildren = [
          h('label', { for: 'workiq-default-enabled' }, toggle, ' Turn on WorkIQ by default for new conversations'),
        ];
        if (config.externalSource) {
          const src = config.externalSource;
          const label = src.source === 'plugin'
            ? `Copilot CLI plugin${src.sourcePlugin ? ` (${src.sourcePlugin})` : ''}`
            : 'user-global MCP config';
          const transport = src.transport ? `, ${src.transport}` : '';
          workiqChildren.push(h('p', { id: 'workiq-external-source-notice', class: 'small muted' },
            `Using ${label}${transport} instead of Twin's built-in stdio WorkIQ. Per-conversation switches still apply.`));
        }
        workiqChildren.push(h('p', { class: 'small muted' }, `WorkIQ is off by default for new conversations unless enabled here or per conversation (and falls back to disabled for the session if startup fails). For existing chats and channels, turn WorkIQ on or off in their ${SETTING_LABELS.mcp}.`));
        body.replaceChildren(...workiqChildren);
      } catch (err) {
        setSettingsValue(card, 'Unavailable');
        body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`));
      }
    })();
  }

  const taskProgressCard = settingsCard(SETTING_LABELS.taskProgress, 'Loading...', false, 'trackers');
  const taskProgressValues = { main: 'Loading...', twin: 'Loading...', copilot: 'Loading...' };
  const visibilityLabels = { owner: 'Only you', public: 'Everyone' };
  const visibilityOptions = [['owner', 'Only you'], ['public', 'Everyone in the conversation']];
  page.appendChild(taskProgressCard);
  taskProgressCard.appendChild(h('p', { class: 'muted small' },
    'Public cards show progress metadata, not private sub-agent conversation history. Visibility changes apply to new cards.'));
  const updateTaskProgressSummary = () => setSettingsValue(taskProgressCard,
    `Main ${taskProgressValues.main} · Twin ${taskProgressValues.twin} · Copilot ${taskProgressValues.copilot}`);

  const refreshMainAgentTracker = (() => {
    const card = taskProgressCard;
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading...'));
    let revision = 0;
    let saving = false;
    card.appendChild(body);
    const render = s => {
      const enabled = s.configured.enabled;
      const saved = typeof s.stored?.enabled === 'boolean';
      const visibility = s.configured.visibility;
      taskProgressValues.main = `${enabled ? 'On' : 'Off'} · ${visibilityLabels[visibility]}`;
      updateTaskProgressSummary();
      const select = h('select', { id: 'main-agent-tracker-enabled' },
        h('option', { value: 'default' }, 'Default'),
        h('option', { value: 'on' }, 'On'),
        h('option', { value: 'off' }, 'Off'));
      select.value = saved ? (s.stored.enabled ? 'on' : 'off') : 'default';
      const audience = h('select', { id: 'main-agent-tracker-visibility' },
        ...visibilityOptions.map(([value, text]) => h('option', { value }, text)));
      audience.value = visibility;
      const save = async patch => {
        if (saving) return;
        revision++;
        saving = true;
        select.disabled = audience.disabled = true;
        try {
          render(await put('/api/twin/main-agent-tracker/config', patch));
          showToast('Task progress saved for the next turn.');
        } catch (err) {
          render(s);
          showToast(err.message, { error: true });
        } finally { saving = false; }
      };
      select.addEventListener('change', () => save({
        enabled: select.value === 'default' ? null : select.value === 'on',
      }));
      audience.addEventListener('change', () => save({ visibility: audience.value }));
      body.replaceChildren(
        h('label', { for: select.id, class: 'small' }, 'Main agent ', select),
        h('label', { for: audience.id, class: 'small', style: 'margin-left:12px' }, 'Visible to ', audience),
        h('p', { class: 'muted small' }, 'After a quiet stretch (35 seconds with tool work, or 50 seconds without), show current activity and recent execution steps, collapsing on completion and removing earlier completed cards when a newer one is posted.'),
        h('p', { class: 'muted small' }, 'Preview defaults On; Stable defaults Off. Your choice takes precedence.'));
    };
    const refresh = async () => {
      if (saving) return;
      const current = ++revision;
      try {
        const status = await get('/api/twin/main-agent-tracker/status');
        if (current === revision) render(status);
      } catch (err) {
        if (current === revision) {
          taskProgressValues.main = 'Unavailable';
          updateTaskProgressSummary();
          body.replaceChildren(h('p', {}, `Failed to load: ${err.message}`));
        }
      }
    };
    void refresh();
    return refresh;
  })();

  // --- SUB-AGENT TRACKERS (GLOBAL DEFAULTS) ----------------------------
  {
    const stc = taskProgressCard;
    const stBody = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    stc.appendChild(stBody);
    let twinMode = 'per-conv';
    let copilotMode = 'off';
    let twinVisibility = 'owner';
    let copilotVisibility = 'owner';
    let trackerSaving = false;
    const labels = { on: 'On', off: 'Off', 'per-conv': SETTING_LABELS.perChat };
    const selector = (label, id, mode, endpoint, options, field = 'mode') => {
      const select = h('select', { id, style: 'max-width:100%' }, ...options.map(([value, text]) => h('option', { value }, text)));
      select.value = mode;
      select.addEventListener('change', async () => {
        if (trackerSaving) return;
        trackerSaving = true;
        stBody.querySelectorAll('select').forEach(control => { control.disabled = true; });
        try {
          const result = await put(endpoint, { [field]: select.value });
          if (id.startsWith('subagent-tracker-')) {
            twinMode = result.mode;
            twinVisibility = result.visibility;
          } else {
            copilotMode = result.mode;
            copilotVisibility = result.visibility;
          }
          renderSt();
          showToast(`${label}: ${field === 'visibility' ? visibilityLabels[result.visibility] : labels[result.mode]}`);
        } catch (err) {
          select.value = mode;
          stBody.querySelectorAll('select').forEach(control => { control.disabled = false; });
          showToast(`failed: ${err.message}`, { error: true });
        } finally { trackerSaving = false; }
      });
      return h('label', { for: id, class: 'small', style: 'display:flex;flex-wrap:wrap;align-items:center;gap:8px' },
        h('span', {}, label), select);
    };
    const renderSt = () => {
      taskProgressValues.twin = `${labels[twinMode]} · ${visibilityLabels[twinVisibility]}`;
      taskProgressValues.copilot = `${labels[copilotMode]} · ${visibilityLabels[copilotVisibility]}`;
      updateTaskProgressSummary();
      stBody.replaceChildren(
        h('p', { class: 'muted small' }, `On or Off applies to every chat. With ${SETTING_LABELS.perChat}, each chat or channel sets ${SETTING_LABELS.twinTracking} under ${SETTING_LABELS.subagents}.`),
        selector(SETTING_LABELS.twinTracking, 'subagent-tracker-mode', twinMode, '/api/twin/subagent-tracker/config', [
          ['on', 'On — every chat'], ['off', 'Off — no chats'], ['per-conv', `${SETTING_LABELS.perChat} — each chat or channel decides`],
        ]),
        selector('Twin sub-agent cards visible to', 'subagent-tracker-visibility', twinVisibility,
          '/api/twin/subagent-tracker/config', visibilityOptions, 'visibility'),
        h('p', { class: 'muted small' }, `Bot-wide only; separate from ${SETTING_LABELS.twinTracking}.`),
        selector(SETTING_LABELS.copilotTracking, 'copilot-subagent-tracker-mode', copilotMode, '/api/twin/copilot-subagent-tracker/config', [
          ['on', 'On — every chat'], ['off', 'Off — no chats (default)'],
        ]),
        selector('Copilot sub-agent cards visible to', 'copilot-subagent-tracker-visibility', copilotVisibility,
          '/api/twin/copilot-subagent-tracker/config', visibilityOptions, 'visibility'),
      );
    };
    (async () => {
      try {
        const copilot = await get('/api/twin/copilot-subagent-tracker/status');
        twinMode = 'off';
        copilotMode = copilot.mode;
        twinVisibility = 'owner';
        copilotVisibility = copilot.visibility;
        renderSt();
      } catch (err) {
        taskProgressValues.copilot = 'Unavailable';
        updateTaskProgressSummary();
        stBody.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`));
      }
    })();
  }

  // --- MESSAGE PROCESSING (GLOBAL DEFAULT) CARD --------------------------
  {
    const card = settingsCard(SETTING_LABELS.review, 'Loading...', false, 'message-checks');
    const body = h('div', {});
    card.appendChild(body);
    page.appendChild(card);
    void mountMessageChecks(body, { get, put, onStatus: value => setSettingsValue(card, value), onConfig: config => {
      const label = { off: 'Off', on: 'On', 'per-conv': SETTING_LABELS.perChat }[config.mode];
      setSettingsValue(card, label, {
        saved: config.defaultedFromDogfood ? { kind: 'inherited', detail: 'Preview default; no explicit override' }
          : { kind: 'unknown', detail: config.requiresAuthorizationConsent ? 'Previous saved choice is not reported; approval is required' : 'Explicit saved provenance is not reported' },
        effective: { kind: 'resolved', value: label, detail: 'Current policy for eligible review checks, including existing marked sessions; old unmarked sessions and verified owner 1:1 delivery stay exempt' },
        source: config.defaultedFromDogfood ? { kind: 'release-default', detail: 'Preview' }
          : config.mode === 'per-conv' ? { kind: 'conversation', detail: 'Each selected chat/channel’s review choice' } : { kind: 'unknown' },
        running: { kind: 'not-checked', detail: 'Review eligibility and loaded state were not queried for a specific session' },
      });
    } });
  }

  // Global steering selects the profile as well as the processing mode.
  {
    const card = settingsCard(SETTING_LABELS.processing, 'Loading...', false, 'processing');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const labels = {
      'per-conv': SETTING_LABELS.perChat,
      sequential: 'Sequential',
      steering: 'Steering (legacy)',
      'steering-open': 'Steering (open)',
      'steering-guarded': 'Steering (guarded)',
    };
    const render = (s) => {
      const mode = s?.mode ?? 'steering-guarded';
      const reported = Object.hasOwn(labels, s?.mode);
      setSettingsValue(card, labels[mode], {
        effective: reported ? { kind: 'resolved', value: labels[mode], detail: mode === 'per-conv' ? 'Each conversation’s saved mode/profile decides admission' : 'Overrides conversation choices' } : { kind: 'unknown' },
        source: mode === 'per-conv' ? { kind: 'conversation', detail: 'Admission is delegated to each conversation' } : { kind: 'unknown', detail: 'The service does not report explicit/default provenance' },
        running: reported ? { kind: 'observed', target: 'Bot admission service', value: labels[mode] } : { kind: 'not-checked' },
      });
      body.replaceChildren(h('p', { class: 'muted small', style: 'margin:0 0 8px' },
        h('b', {}, 'Sequential'), ' / ', h('b', {}, 'Steering (open or guarded)'), ' override every existing and future chat. ',
        h('b', {}, SETTING_LABELS.perChat), ` uses each chat or channel’s ${SETTING_LABELS.processing} choice. Changes apply to the next message; no restart is needed.`));
      const select = h('select', { id: 'global-message-processing-mode', style: 'max-width:100%' },
        h('option', { value: 'per-conv' }, `${SETTING_LABELS.perChat} — each chat or channel decides`),
        h('option', { value: 'sequential' }, 'Sequential — every chat queues messages'),
        h('option', { value: 'steering-open' }, 'Steering (open) — anyone eligible can steer'),
        h('option', { value: 'steering-guarded' }, 'Steering (guarded) — requester or owner can steer (default)'),
        ...(mode === 'steering' ? [h('option', { value: 'steering' }, 'Steering (legacy) — use each chat’s profile')] : []));
      select.value = mode;
      select.addEventListener('change', async () => {
        select.disabled = true;
        try {
          const result = await put('/api/twin/message-processing/config', { mode: select.value });
          render(result);
          showToast(`Message processing: ${labels[result.mode]}`);
        } catch (err) {
          select.value = mode;
          select.disabled = false;
          showToast(`Failed: ${err.message}`, { error: true });
        }
      });
      body.appendChild(h('label', { for: 'global-message-processing-mode', class: 'small', style: 'display:flex;flex-wrap:wrap;align-items:center;gap:8px' },
        h('span', {}, 'Mode:'), select));
    };
    (async () => {
      try { render(await get('/api/twin/message-processing/status')); }
      catch (err) { setSettingsValue(card, 'Unavailable'); body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  {
    const card = settingsCard('Auto-disable inactive conversations', 'Loading...', false, 'inactivity');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const render = (config) => {
      setSettingsValue(card, config.enabled ? `On · ${config.idleDays} days` : 'Off');
      const enabled = h('input', { type: 'checkbox', id: 'inactive-conversations-enabled' });
      enabled.checked = config.enabled;
      const days = h('input', {
        type: 'number', id: 'inactive-conversations-days', min: '1', max: '3650',
        step: '1', value: String(config.idleDays), required: true,
        style: 'width:100px',
      });
      const save = h('button', { type: 'submit', class: 'btn' }, 'Save');
      const form = h('form', {},
        h('p', { class: 'muted small' },
          'On by default: disable chats and channels after 30 days without locally observed activity. ',
          'Checked at startup and hourly. Messages, scheduled turns and successful bot posts count; ',
          'all posts/sessions share their channel/chat clock. Running or queued tasks are skipped. ',
          'History is kept. Re-enable manually to start a fresh idle window; turning this off does not re-enable chats.'),
        h('label', { for: enabled.id, class: 'small', style: 'display:flex;align-items:center;gap:8px;margin-bottom:8px' },
          enabled, 'Automatically disable inactive chats and channels'),
        h('label', { for: days.id, class: 'small', style: 'display:flex;align-items:center;gap:8px;margin-bottom:8px' },
          'Inactive days:', days),
        save);
      form.addEventListener('submit', async (event) => {
        event.preventDefault();
        if (!form.reportValidity()) return;
        enabled.disabled = days.disabled = save.disabled = true;
        try {
          render(await put('/api/twin/inactive-conversations/config', {
            enabled: enabled.checked, idleDays: Number(days.value),
          }));
          showToast('Inactivity settings saved');
        } catch (err) {
          enabled.disabled = days.disabled = save.disabled = false;
          showToast(`Failed: ${err.message}`, { error: true });
        }
      });
      body.replaceChildren(form);
    };
    (async () => {
      try { render(await get('/api/twin/inactive-conversations/status')); }
      catch (err) {
        setSettingsValue(card, 'Unavailable');
        body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`));
      }
    })();
  }

  {
    const card = settingsCard('Auto-evict idle conversation workers', 'Loading...', false, 'idle-workers');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const render = (status) => {
      setSettingsValue(card, status.enabled
        ? `On · max ${status.maxLoadedWorkers} · ${status.loadedWorkers} loaded`
        : `Off · ${status.loadedWorkers} loaded`);
      const enabled = h('input', { type: 'checkbox', id: 'idle-worker-eviction-enabled' });
      enabled.checked = status.enabled;
      const maxWorkers = h('input', {
        type: 'number', id: 'idle-worker-eviction-max-workers', min: '1', max: '500',
        step: '1', value: String(status.maxLoadedWorkers), required: true,
        style: 'width:100px',
      });
      const save = h('button', { type: 'submit', class: 'btn' }, 'Save');
      const form = h('form', {},
        h('p', { class: 'muted small' },
          `On by default: when more than ${status.maxLoadedWorkers} conversations are loaded, `,
          `Twin unloads the oldest idle ones down to ${status.maxLoadedWorkers} before opening a new conversation and during background checks. `,
          'Channels stay enabled; active turns, queued messages, pending approvals, active schedules and background tasks are never unloaded.'),
        h('label', { for: enabled.id, class: 'small', style: 'display:flex;align-items:center;gap:8px;margin-bottom:8px' },
          enabled, 'Automatically evict idle conversation workers'),
        h('label', { for: maxWorkers.id, class: 'small', style: 'display:flex;align-items:center;gap:8px;margin-bottom:4px' },
          'Max loaded workers:', maxWorkers, h('span', { class: 'muted small' }, 'Default: 20 (range 1–500)')),
        h('p', { class: 'muted small', style: 'margin:0 0 8px' },
          'Maximum number of idle conversations kept warm in the background. ',
          'Lower this (e.g., 5–10) if you have many local MCP servers or limited memory/threads; ',
          'raise it only when frequently switching across many conversations. ',
          'Unloaded conversations keep their history and resume automatically on the next message.'),
        save,
        h('p', { class: 'muted small', style: 'margin-top:8px' },
          `Currently loaded workers: ${status.loadedWorkers}`
          + (status.totalEvictedCount > 0 ? ` · Evicted since startup: ${status.totalEvictedCount}` : '')),
      );
      form.addEventListener('submit', async (event) => {
        event.preventDefault();
        if (!form.reportValidity()) return;
        enabled.disabled = maxWorkers.disabled = save.disabled = true;
        try {
          const saved = await put('/api/twin/idle-worker-eviction/config', {
            enabled: enabled.checked,
            maxLoadedWorkers: Number(maxWorkers.value),
          });
          render(saved);
          showToast(saved.enabled
            ? `Idle worker eviction saved (max ${saved.maxLoadedWorkers})`
            : 'Idle worker eviction turned off');
        } catch (err) {
          enabled.disabled = maxWorkers.disabled = save.disabled = false;
          showToast(`Failed: ${err.message}`, { error: true });
        }
      });
      body.replaceChildren(form);
    };
    (async () => {
      try { render(await get('/api/twin/idle-worker-eviction/status')); }
      catch (err) {
        setSettingsValue(card, 'Unavailable');
        body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`));
      }
    })();
  }

  {
    const card = settingsCard('Working hours', 'Loading...', false, 'working-hours');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const render = async (status) => {
      setSettingsValue(card, workingHoursSummary(status));
      body.replaceChildren(workingHoursPanel({
        status,
        loadPeople: () => get('/api/twin/working-hours/people'),
        loadBots: () => get('/api/twin/working-hours/bots'),
        saveConfig: payload => put('/api/twin/working-hours/config', payload),
        loadQueue: () => get('/api/twin/working-hours/queue'),
        dismissQueueItem: async (id) => {
          await post(`/api/twin/working-hours/queue/${encodeURIComponent(id)}/dismiss`, {});
          await render(await get('/api/twin/working-hours/status'));
        },
        showToast,
        onSaved: render,
      }));
    };
    (async () => {
      try { await render(await get('/api/twin/working-hours/status')); }
      catch (err) {
        setSettingsValue(card, 'Unavailable');
        const msg = h('p', { class: 'muted' });
        msg.textContent = `Failed to load: ${err.message}`;
        body.replaceChildren(msg);
      }
    })();
  }

  // --- MESSAGE EDITING (GLOBAL DEFAULT) CARD --------------------------
  // When ON, the "editing earlier messages" instructions are appended to the
  // prompt so the agent may revise messages it already sent; when OFF (default)
  // it only sends new messages. Persisted to local-overrides.json; applies live.
  {
    const mec = settingsCard('Editing earlier replies', 'Loading...', false, 'editing');
    const meBody = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    mec.appendChild(meBody);
    page.appendChild(mec);
    const renderMe = (s) => {
      setSettingsValue(mec, s.enabled ? 'On' : 'Off');
      meBody.innerHTML = '';
      meBody.appendChild(h('p', { class: 'muted small', style: 'margin:0 0 8px' },
        'Whether the agent may ', h('b', {}, 'edit'), ' its earlier Teams messages. ',
        h('b', {}, 'Off'), ' (default) — always send a NEW message. ',
        h('b', {}, 'On'), ' — append the edit-format instructions so it can revise prior replies.'));
      const sel = h('select', { id: 'message-editing-enabled', value: s.enabled ? 'on' : 'off' },
        h('option', { value: 'off' }, 'Off — always send new messages (default)'),
        h('option', { value: 'on' }, 'On — allow editing earlier messages'));
      sel.value = s.enabled ? 'on' : 'off';
      const error = h('div', { id: 'message-editing-error', role: 'alert' });
      sel.setAttribute('aria-describedby', error.id);
      const save = async (enabled) => {
        if (sel.disabled) return;
        sel.disabled = true;
        try { const r = await put('/api/twin/message-editing/config', { enabled }); showToast(`message editing: ${r.enabled ? 'on' : 'off'}`); renderMe(r); }
        catch (err) {
          sel.value = s.enabled ? 'on' : 'off';
          sel.disabled = false;
          error.replaceChildren(`Save not confirmed: ${err.message}. Showing the last confirmed value. `,
            h('button', { type: 'button', onclick: () => save(enabled) }, 'Retry'));
        }
      };
      sel.addEventListener('change', () => save(sel.value === 'on'));
      meBody.appendChild(h('label', { for: 'message-editing-enabled', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
        h('span', {}, 'Default:'), sel));
      meBody.appendChild(error);
    };
    (async () => {
      try { renderMe(await get('/api/twin/message-editing/status')); }
      catch (err) { setSettingsValue(mec, 'Unavailable'); meBody.innerHTML = ''; meBody.appendChild(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  const refreshLocalHistory = (() => {
    const card = settingsCard('Local chat history', 'Loading...', false, 'local-history');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading...'));
    let revision = 0;
    let saving = false;
    card.appendChild(body);
    page.appendChild(card);
    const render = s => {
      const enabled = s.configured.enabled;
      const saved = typeof s.stored?.enabled === 'boolean';
      const channel = s.updateChannel === 'preview' ? 'Preview' : 'Stable';
      const choice = saved ? 'Saved choice' : `${channel} default`;
      setSettingsValue(card, enabled ? 'On' : 'Off', {
        saved: saved ? { kind: 'explicit', value: s.stored.enabled ? 'On' : 'Off' } : { kind: 'inherited', detail: choice },
        effective: { kind: 'resolved', value: enabled ? 'On' : 'Off' },
        source: { kind: saved ? 'bot' : 'release-default', detail: choice },
      });
      const select = h('select', { id: 'local-history-enabled' },
        h('option', { value: 'default' }, 'Default'),
        h('option', { value: 'on' }, 'On'),
        h('option', { value: 'off' }, 'Off'));
      select.value = saved ? (s.stored.enabled ? 'on' : 'off') : 'default';
      select.addEventListener('change', async () => {
        if (saving) return;
        revision++;
        saving = true;
        select.disabled = true;
        try {
          const result = await put('/api/twin/local-history/config', {
            enabled: select.value === 'default' ? null : select.value === 'on',
          });
          render(result);
          showToast(result.configured.enabled
            ? 'History folder metadata and guidance will be available next turn; no restart is needed.'
            : 'History folder metadata and guidance are removed next turn. Saved files and native file permissions are unchanged.');
        } catch (err) {
          render(s);
          showToast(err.message, { error: true });
        } finally { saving = false; }
      });
      body.replaceChildren(
        h('label', { for: 'local-history-enabled', class: 'small' }, 'Local chat history ', select),
        h('p', { class: 'muted small' }, 'Search and retrieve locally recorded chat history for proactive collaboration in every conversation.'),
        h('p', { class: 'muted small' }, 'Preview defaults On; otherwise Off. Your choice takes precedence.'));
    };
    const refresh = async () => {
      if (saving) return;
      const current = ++revision;
      try {
        const status = await get('/api/twin/local-history/status');
        if (current === revision) render(status);
      } catch (err) {
        if (current === revision) {
          setSettingsValue(card, 'Unavailable');
          body.replaceChildren(h('p', {}, `Failed to load: ${err.message}`));
        }
      }
    };
    void refresh();
    return refresh;
  })();

  // --- OWNER 1:1 MESSAGE THREADS (BOT-GLOBAL OPT-IN) ------------------
  {
    const card = settingsCard('Owner 1:1 message threads', 'Loading...', false, 'personal-threads');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const render = (s) => {
      setSettingsValue(card, s.enabled ? 'On' : 'Off');
      body.replaceChildren(h('p', { class: 'muted small', style: 'margin:0 0 8px' },
        h('b', {}, 'Off'), ' (default) — owner messages and replies share the main 1:1 Copilot session. ',
        h('b', {}, 'On'), ' — each new top-level owner message gets a Teams reply thread and independent Copilot session; follow-ups in that thread stay there.'));
      const select = h('select', { id: 'personal-threads-enabled' },
        h('option', { value: 'off' }, 'Off — use one shared owner 1:1 session (default)'),
        h('option', { value: 'on' }, 'On — thread each new owner query'));
      select.value = s.enabled ? 'on' : 'off';
      select.addEventListener('change', async () => {
        select.disabled = true;
        try {
          const result = await put('/api/twin/personal-threads/config', { enabled: select.value === 'on' });
          render(result);
          showToast(`Owner 1:1 message threads: ${result.enabled ? 'on' : 'off'}`);
        } catch (err) {
          select.disabled = false;
          showToast(`Failed: ${err.message}`, { error: true });
        }
      });
      body.appendChild(h('label', { for: 'personal-threads-enabled', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
        h('span', {}, 'Threading:'), select));
    };
    (async () => {
      try { render(await get('/api/twin/personal-threads/status')); }
      catch (err) { setSettingsValue(card, 'Unavailable'); body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  // --- TWIN PEER NETWORK (BOT-GLOBAL OPT-IN) --------------------------
  {
    const card = settingsCard('Twin Peer Network', 'Loading...', false, 'peer');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    card.appendChild(body);
    page.appendChild(card);
    const render = (s) => {
      card.hidden = s.eligible !== true;
      if (card.hidden) return;
      setSettingsValue(card, s.enabled ? 'On' : 'Off');
      const select = h('select', { id: 'twin-peer-network-enabled' },
        h('option', { value: 'off' }, 'Off — ordinary Teams and Twin Fleet behavior'),
        h('option', { value: 'on' }, 'On (default) — enable Peer discovery, mentions and tasks'));
      select.value = s.enabled ? 'on' : 'off';
      select.addEventListener('change', async () => {
        select.disabled = true;
        try {
          const result = await put('/api/twin/peer-network/config', { enabled: select.value === 'on' });
          render(result);
          showToast(`Twin Peer Network: ${result.enabled ? 'on' : 'off'} · refreshed ${result.restartedWorkers} worker(s)`);
        } catch (err) {
          select.value = s.enabled ? 'on' : 'off';
          select.disabled = false;
          showToast(`failed: ${err.message}`, { error: true });
        }
      });
      body.replaceChildren(
        h('p', { class: 'muted small' }, 'Controls Peer prompt guidance, tools, directory enrichment, inbound handling and mention forwarding for this bot. Reception on the Relay is a separate setting.'),
        h('label', { for: 'twin-peer-network-enabled', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
          h('span', {}, 'Mode:'), select));
    };
    const load = async () => {
      setSettingsValue(card, 'Loading...');
      body.replaceChildren(h('p', { class: 'muted' }, 'Loading…'));
      try { render(await get('/api/twin/peer-network/status')); }
      catch (err) {
        card.hidden = false;
        setSettingsValue(card, 'Unavailable');
        body.replaceChildren(h('p', { role: 'alert' }, `Peer Network settings unavailable: ${err.message}`),
          h('button', { type: 'button', onclick: load }, 'Retry'));
      }
    };
    void load();
  }

  {
    const card = settingsCard('Channel Peer collaboration (2.0 PoC)', 'Loading...', false, 'peer-v2');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading...'));
    card.appendChild(body);
    page.appendChild(card);
    const render = (s) => {
      setSettingsValue(card, s.restartRequired ? 'Restart Twin to apply' : !s.peerNetworkEnabled ? 'Peer Network off' : s.runningEnabled ? '2.0' : '1.0', {
        effective: { kind: 'resolved', value: !s.peerNetworkEnabled ? 'Inactive' : s.enabled ? '2.0' : '1.0', detail: 'Peer Network is the master switch' },
        source: { kind: 'unknown', detail: 'The service reports the selected version, but not explicit/default provenance' },
        running: typeof s.runningEnabled === 'boolean'
          ? { kind: s.restartRequired ? 'pending' : 'observed', target: 'Twin Peer service', value: s.runningEnabled ? '2.0' : '1.0',
            detail: s.restartRequired ? `Resolved ${s.enabled ? '2.0' : '1.0'} requires Restart Twin` : undefined }
          : { kind: 'not-checked' },
      });
      const select = h('select', { id: 'twin-peer-v2-enabled' },
        h('option', { value: 'off' }, '1.0 (default) - ordinary Peer messages and Tasks'),
        h('option', { value: 'on' }, '2.0 (PoC) - channel collaboration sessions; chats use 1.0'));
      select.value = s.enabled ? 'on' : 'off';
      select.addEventListener('change', async () => {
        select.disabled = true;
        try {
          const result = await put('/api/twin/peer-v2/config', { enabled: select.value === 'on' });
          render(result);
          showToast(result.restartRequired ? 'Saved. Restart this Twin instance to apply.' : 'Twin Peer 2.0 setting saved.');
        } catch (err) {
          render(s);
          showToast(`failed: ${err.message}`, { error: true });
        }
      });
      body.replaceChildren(
        h('p', { class: 'muted small' }, '2.0 applies only to channels; personal and group chats automatically use 1.0, including ordinary Peer messages and Tasks. Channel sessions use a list-only directory and separate collaboration threads paired with one peer. The other bot needs no 2.0 setting. Twin Peer Network remains the master switch.'),
        h('label', { for: 'twin-peer-v2-enabled', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
          h('span', {}, 'Mode:'), select),
        h('p', { class: 'muted small' }, s.restartRequired
          ? `Saved ${s.enabled ? '2.0' : '1.0'}; running ${s.runningEnabled ? '2.0' : '1.0'}. Restart this Twin instance to apply (not just Restart Copilot).`
          : !s.peerNetworkEnabled ? 'Twin Peer Network is off; Peer 2.0 is inactive.'
            : 'Changes require a Twin instance restart. In 2.0, use a fresh channel-post session to enable native session management. Switching to 1.0 blocks old 2.0 threads without removing pairing or history. Fleet is unchanged.'));
    };
    (async () => {
      try { render(await get('/api/twin/peer-v2/status')); }
      catch (err) {
        setSettingsValue(card, 'Unavailable');
        body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`));
      }
    })();
  }

  {
    const card = settingsCard('Suggested replies', 'Loading...', false, 'suggestions');
    const body = h('div', {}, h('p', { class: 'muted' }, 'Loading...'));
    card.appendChild(body);
    page.appendChild(card);
    const labels = { off: 'Off', at: 'Mention shortcut only', ai: 'AI suggestions (default)' };
    const render = (s) => {
      setSettingsValue(card, labels[s.mode]);
      body.replaceChildren(h('p', { class: 'muted small' },
        'AI mode adds 0-2 suggested replies in all chats. Group chats and channels also add @bot and a mention-only shortcut; personal chats do not. ',
        'Clicking fills your draft, never sends it. Applies to new replies; prompt guidance refreshes on the next turn.'));
      const select = h('select', { id: 'suggested-actions-mode' },
        ...Object.entries(labels).map(([value, label]) => h('option', { value }, label)));
      select.value = s.mode;
      select.addEventListener('change', async () => {
        select.disabled = true;
        try {
          const result = await put('/api/twin/suggested-actions/config', { mode: select.value });
          render(result);
          showToast(`Suggested actions: ${labels[result.mode]}`);
        } catch (err) {
          select.value = s.mode;
          select.disabled = false;
          showToast(`Failed: ${err.message}`, { error: true });
        }
      });
      body.appendChild(h('label', { for: 'suggested-actions-mode', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
        h('span', {}, 'Mode:'), select));
    };
    (async () => {
      try { render(await get('/api/twin/suggested-actions/status')); }
      catch (err) { setSettingsValue(card, 'Unavailable'); body.replaceChildren(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  // --- MONOLOGUE MODE (GLOBAL DEFAULT) CARD -------------------
  // The main agent's raw output sometimes carries monologue / process
  // narration as plain prose instead of a validated JSON response envelope.
  // Tri-state: On (filter interim monologue, deliver only the final block —
  // the default), Off (post every prose block as-is and keep it), or
  // Auto-delete (post interim monologue live so the user sees the progress
  // trail, then sweep it once the turn's real reply lands). Replies that DO
  // contain one or more valid JSON envelopes are always delivered regardless
  // of the mode. Persisted to local-overrides.json; applies live.
  {
    const monoCard = settingsCard('Process message display', 'Loading...', false, 'progress');
    const monoBody = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    monoCard.appendChild(monoBody);
    page.appendChild(monoCard);
    const monoModeOf = (s) => (s && (s.mode === 'on' || s.mode === 'off' || s.mode === 'auto-delete'))
      ? s.mode : (s && s.enabled === false ? 'off' : 'on');
    const renderMono = (s) => {
      setSettingsValue(monoCard, { on: 'Final reply only', off: 'Keep progress messages', 'auto-delete': 'Remove progress after completion' }[monoModeOf(s)]);
      monoBody.innerHTML = '';
      monoBody.appendChild(h('p', { class: 'muted small', style: 'margin:0 0 8px' },
        'Choose what happens to progress messages Copilot writes while working. ',
        h('b', {}, 'Final reply only'), ' shows only the final reply; progress is saved for audit. ',
        h('b', {}, 'Keep progress messages'), ' posts every progress message and keeps it. ',
        h('b', {}, 'Remove progress after completion'), ' shows progress while working, then deletes it when the final reply arrives. Structured replies are always delivered as usual.'));
      const mode = monoModeOf(s);
      const sel = h('select', { id: 'monologue-filter-mode' },
        h('option', { value: 'on' }, 'Final reply only — hide progress messages (default)'),
        h('option', { value: 'off' }, 'Keep progress messages — post and keep them'),
        h('option', { value: 'auto-delete' }, 'Remove progress after completion — show it while working'));
      sel.value = mode;
      const error = h('div', { id: 'monologue-filter-error', role: 'alert' });
      sel.setAttribute('aria-describedby', error.id);
      const save = async (next) => {
        if (sel.disabled) return;
        sel.disabled = true;
        try { const r = await put('/api/twin/monologue-filter/config', { mode: next }); showToast(`Monologue mode: ${r.mode}`); renderMono(r); }
        catch (err) {
          sel.value = mode;
          sel.disabled = false;
          error.replaceChildren(`Save not confirmed: ${err.message}. Showing the last confirmed value. `,
            h('button', { type: 'button', onclick: () => save(next) }, 'Retry'));
        }
      };
      sel.addEventListener('change', () => save(sel.value));
      monoBody.appendChild(h('label', { for: 'monologue-filter-mode', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
        h('span', {}, 'Default:'), sel));
      monoBody.appendChild(error);
    };
    (async () => {
      try { renderMono(await get('/api/twin/monologue-filter/status')); }
      catch (err) { setSettingsValue(monoCard, 'Unavailable'); monoBody.innerHTML = ''; monoBody.appendChild(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  // --- REACTION ACK (GLOBAL DEFAULT) CARD --------------------------
  // twin-main auto-adds an emoji reaction to each genuine new inbound Teams
  // message as a pure-code receipt, fired BEFORE and independent of the LLM
  // turn. Two knobs: mode (where to ack) + emoji (which reaction / random).
  // Persisted to local-overrides.json (reactionAck) + applied live via the
  // orchestrator (no restart) — same mechanism as Monologue mode above.
  {
    const rxCard = settingsCard('Receipt reactions', 'Loading...', false, 'receipts');
    const rxBody = h('div', {}, h('p', { class: 'muted' }, 'Loading…'));
    rxCard.appendChild(rxBody);
    page.appendChild(rxCard);
    const rxModeOf = (s) => (s && (s.mode === 'always' || s.mode === 'off' || s.mode === 'chat' || s.mode === 'channel')) ? s.mode : 'always';
    const renderRx = (s) => {
      setSettingsValue(rxCard, rxModeOf(s));
      rxBody.innerHTML = '';
      const catalog = Array.isArray(s && s.catalog) ? s.catalog : [];
      const randomValue = (s && s.randomValue) || 'random';
      rxBody.appendChild(h('p', { class: 'muted small', style: 'margin:0 0 8px' },
        'Immediately reacts to each genuine new inbound message with an emoji — pure code, fired ', h('b', {}, 'before'), ' the LLM turn (no model involved). ',
        h('b', {}, 'Mode'), ': where to ack — Always (default, chats + channels), Off, Chat-only, or Channel-only. ',
        h('b', {}, 'Emoji'), ': which reaction, or Random to pick uniformly from the catalog on each ack (default). Bot/self messages, reactions, edits and system events are always skipped.'));
      const modeSel = h('select', { id: 'reaction-ack-mode' },
        h('option', { value: 'always' }, 'Always — ack in chats AND channels (default)'),
        h('option', { value: 'off' }, 'Off — never ack'),
        h('option', { value: 'chat' }, 'Chat — ack only in 1:1 / group chats'),
        h('option', { value: 'channel' }, 'Channel — ack only in channels'));
      modeSel.value = rxModeOf(s);
      const emojiSel = h('select', { id: 'reaction-ack-emoji' },
        h('option', { value: randomValue }, 'Random — pick uniformly from the catalog on each ack (default)'));
      for (const e of catalog) emojiSel.appendChild(h('option', { value: e.type }, `${e.emoji}  ${e.type}`));
      emojiSel.value = (s && s.emoji) || randomValue;
      const error = h('div', { id: 'reaction-ack-error', role: 'alert' });
      modeSel.setAttribute('aria-describedby', error.id);
      emojiSel.setAttribute('aria-describedby', error.id);
      const putRx = async (patch) => {
        if (modeSel.disabled || emojiSel.disabled) return;
        modeSel.disabled = emojiSel.disabled = true;
        try { const r = await put('/api/twin/reaction-ack/config', patch); showToast(`Reaction ack: ${r.mode} · ${r.emoji}`); renderRx({ ...r, catalog, randomValue }); }
        catch (err) {
          modeSel.value = rxModeOf(s);
          emojiSel.value = s.emoji || randomValue;
          modeSel.disabled = emojiSel.disabled = false;
          error.replaceChildren(`Save not confirmed: ${err.message}. Showing the last confirmed values. `,
            h('button', { type: 'button', onclick: () => putRx(patch) }, 'Retry'));
        }
      };
      modeSel.addEventListener('change', () => putRx({ mode: modeSel.value }));
      emojiSel.addEventListener('change', () => putRx({ emoji: emojiSel.value }));
      rxBody.appendChild(h('label', { for: 'reaction-ack-mode', class: 'small', style: 'display:flex;align-items:center;gap:8px;margin-bottom:6px' },
        h('span', {}, 'Mode:'), modeSel));
      rxBody.appendChild(h('label', { for: 'reaction-ack-emoji', class: 'small', style: 'display:flex;align-items:center;gap:8px' },
        h('span', {}, 'Emoji:'), emojiSel));
      rxBody.appendChild(error);
    };
    (async () => {
      try { renderRx(await get('/api/twin/reaction-ack/status')); }
      catch (err) { setSettingsValue(rxCard, 'Unavailable'); rxBody.innerHTML = ''; rxBody.appendChild(h('p', { class: 'muted' }, `Failed to load: ${err.message}`)); }
    })();
  }

  // --- STALE LOCAL DEV-AGENT WINDOW REAPER CARD -----------------------
  // --- ACTIONS CARD ----------------------------------------------------
  if (status.cfgLoaded) {
    const ac = settingsCard('Updates & maintenance', '', false, 'updates');
    const autoUpdateBox = h('input', { type: 'checkbox', id: 'settings-auto-update', disabled: true });
    const updateChannel = h('select', { id: 'settings-update-channel', 'aria-label': 'Automatic update channel', disabled: true },
      h('option', { value: 'stable' }, 'Stable — releases only'),
      h('option', { value: 'preview' }, 'Preview — pre-release builds'));
    const publishedVersions = h('div', { class: 'small muted' });
    const autoUpdateNote = h('div', { class: 'muted', role: 'status', 'aria-live': 'polite' });
    const updateDiagnostics = h('div', { id: 'automatic-update-diagnostics' });
    const idleBlockersSummary = h('summary', {}, 'Active items blocking idle (0)');
    const idleBlockersBody = h('div', { class: 'update-idle-blockers-list' });
    const idleBlockersBox = h('details', { id: 'update-idle-blockers', class: 'update-idle-blockers', hidden: true },
      idleBlockersSummary, idleBlockersBody);
    const stoppingBlockerKeys = new Set();
    const updateTimes = h('div', { class: 'small muted' });
    const updatePaths = h('div', { class: 'small muted' });
    const checkNow = h('button', { disabled: true }, 'Check now');
    const updateHistory = h('details', {}, h('summary', {}, 'Update history and diagnostics'));
    const updateHistoryBody = h('div');
    const saveUpdateSettingsButton = h('button', { disabled: true, 'aria-label': 'Save automatic update settings' }, 'Save');
    let savedUpdateSettings = null;
    let savingUpdateSettings = false;
    let updateSettingsRevision = 0;
    const hasUpdateSettingsChanges = () => savedUpdateSettings !== null
      && (autoUpdateBox.checked !== savedUpdateSettings.enabled || updateChannel.value !== savedUpdateSettings.channel);
    const updateDirty = h('span', { class: 'small muted', role: 'status' });
    registerUnsavedForm(ac, hasUpdateSettingsChanges);
    const updateSaveButton = () => {
      saveUpdateSettingsButton.disabled = savingUpdateSettings || !hasUpdateSettingsChanges();
      updateDirty.textContent = hasUpdateSettingsChanges() ? '● unsaved' : '';
    };
    updateHistory.appendChild(updateHistoryBody);
    ac.appendChild(h('label', { for: 'settings-auto-update', class: 'form-row' },
      autoUpdateBox, 'Automatically install updates and restart when idle'));
    ac.appendChild(h('label', { class: 'form-row', for: 'settings-update-channel' }, 'Update channel', updateChannel));
    ac.appendChild(h('div', { class: 'form-row' }, saveUpdateSettingsButton, updateDirty));
    ac.appendChild(h('p', { class: 'small muted' },
      'Installing an update also updates this machine’s shared launcher. Other bots keep running; their next launch uses the installed version, regardless of their update channel or automatic-update setting.'));
    ac.appendChild(h('p', { class: 'small muted' },
      'If not set, Preview turns on AI reply review with one retry, and caller-based tool permissions. Review can read the full session history and uses extra Copilot credits. Saved settings, including Off, always win. These defaults load when Twin starts, so restart this bot after changing the channel. Automatic installation is a separate setting.'));
    ac.appendChild(h('p', { class: 'small muted' },
      'Saving the update channel also changes the Auto memory and Channel files defaults right away, if they are not set: on in Preview, off in Stable. Local chat history follows the same defaults and updates its folder metadata and guidance next turn without a restart. Saved choices take priority over these defaults. When Auto memory is Off for the bot, channels can still save On but cannot use memory; chats follow the bot setting. Memory tools and guidance refresh at the next turn without a worker restart.'));
    updateDiagnostics.appendChild(autoUpdateNote);
    updateDiagnostics.appendChild(idleBlockersBox);
    updateDiagnostics.appendChild(updateTimes);
    updateDiagnostics.appendChild(publishedVersions);
    updateDiagnostics.appendChild(h('div', { class: 'form-row' }, checkNow,
      h('a', { href: withBase('/api/update/events'), target: '_blank', rel: 'noopener' }, 'Open structured log')));
    updateDiagnostics.appendChild(updateHistory);
    updateDiagnostics.appendChild(updatePaths);
    ac.appendChild(updateDiagnostics);
    const phaseNames = {
      disabled: 'Automatic updates paused', checking: 'Checking for new versions',
      detected: 'New version detected', 'waiting-idle': 'Waiting for idle',
      'waiting-install': 'Waiting for another automatic installation',
      downloading: 'Downloading', verifying: 'Verifying SHA256', installing: 'Installing',
      preparing: 'Preparing runtime', installed: 'Installed; checking restart conditions',
      restarting: 'Restarting', current: 'Package up to date', skipped: 'Skipped', error: 'Update failed',
    };
    const timeLabel = value => value ? new Date(value).toLocaleString() : 'Not checked yet';
    const renderAutomaticUpdate = (u, events) => {
      if (!u.automatic) return;
      const automatic = u.automatic;
      const activation = u.activation;
      const failedActivation = activation?.status === 'failed'
        || (!activation && u.lastAutomaticResult?.ok === false && u.lastAutomaticResult.version === u.running);
      const recoveredActivation = activation?.status === 'recovered';
      const runtimeNotReady = !!activation && !activation.ready && !!activation.liveError;
      const runningDetail = failedActivation
        ? `Activation failed (package phase: ${automatic.phase})`
        : recoveredActivation
          ? `Recovered after activation failure (package phase: ${automatic.phase})`
          : runtimeNotReady
            ? `Not ready (package phase: ${automatic.phase})`
            : `Update phase: ${automatic.phase}`;
      setSettingsValue(ac, `${automatic.enabled ? 'On' : 'Off'} · ${automatic.channel || 'stable'}`, {
        effective: { kind: 'resolved', value: `${automatic.channel || 'stable'} feed; automatic installation ${automatic.enabled ? 'enabled' : 'disabled'}` },
        source: { kind: 'unknown', detail: 'Explicit/default provenance of update preferences is not reported' },
        running: u.running ? { kind: 'observed', target: 'Twin instance', value: u.running, detail: runningDetail } : { kind: 'not-checked' },
      });
      const selfUpdateSupported = u.supported !== false;
      if (!savingUpdateSettings && !hasUpdateSettingsChanges()) {
        autoUpdateBox.checked = automatic.enabled;
        updateChannel.value = automatic.channel || 'stable';
        savedUpdateSettings = { enabled: automatic.enabled, channel: updateChannel.value, supported: selfUpdateSupported };
      } else if (savedUpdateSettings) {
        savedUpdateSettings = { ...savedUpdateSettings, supported: selfUpdateSupported };
      }
      autoUpdateBox.disabled = savingUpdateSettings || !selfUpdateSupported;
      updateChannel.disabled = savingUpdateSettings;
      updateSaveButton();
      const stableLabel = u.versions?.errors?.stable ? `Unavailable (${u.versions.errors.stable})` : u.versions?.stable?.version || u.promoted || 'Unavailable';
      const previewLabel = u.versions?.errors?.preview ? `Unavailable (${u.versions.errors.preview})` : u.versions?.preview?.version || 'Not published';
      publishedVersions.textContent = selfUpdateSupported
        ? `Latest Stable: ${stableLabel} · Latest Preview: ${previewLabel}`
        : 'Self-update disabled (source-only mode) — upgrade via git pull and npm run build';
      checkNow.disabled = !selfUpdateSupported || !automatic.enabled || ['checking', 'waiting-install', 'downloading', 'verifying', 'installing', 'preparing', 'restarting'].includes(automatic.phase);
      const baseNote = `${phaseNames[automatic.phase] || automatic.phase}${automatic.candidate ? ` · ${automatic.candidate}` : ''} — ${automatic.reason || ''}${events.error ? ` · ${events.error}` : ''}`;
      if (failedActivation) {
        const activationDetail = activation?.liveError || activation?.error || u.lastAutomaticResult?.error || 'activation failed';
        autoUpdateNote.className = 'err';
        autoUpdateNote.textContent = `${baseNote} · Activation failed for ${u.running}: ${activationDetail}`;
      } else if (recoveredActivation) {
        autoUpdateNote.className = 'muted';
        autoUpdateNote.textContent = `${baseNote} · Initial activation for ${u.running} failed, but this instance recovered and is connected`;
      } else if (runtimeNotReady) {
        autoUpdateNote.className = 'err';
        autoUpdateNote.textContent = `${baseNote} · Instance not ready: ${activation.liveError}`;
      } else {
        autoUpdateNote.className = 'muted';
        autoUpdateNote.textContent = baseNote;
      }
      const blockers = Array.isArray(u.idleBlockers) ? u.idleBlockers : [];
      idleBlockersBox.hidden = blockers.length === 0;
      idleBlockersSummary.textContent = `Active items blocking idle (${blockers.length})`;
      idleBlockersBody.innerHTML = '';
      for (const item of blockers) {
        const key = `${item.kind}:${item.id}`;
        const titleEl = item.consolePath
          ? h('a', { href: item.consolePath, class: 'update-idle-blocker-title', title: item.title || item.id }, item.title || item.id)
          : h('span', { class: 'update-idle-blocker-title', title: item.title || item.id }, item.title || item.id);
        const metaChildren = [h('span', { class: 'small muted' }, item.detail || 'Busy')];
        if (item.teamsThreadUrl) {
          const teamsLink = h('a', { href: item.teamsThreadUrl, target: '_blank', rel: 'noopener noreferrer', class: 'small' }, 'Open in Teams ↗');
          wireExternalLink(teamsLink);
          metaChildren.push(
            h('span', { class: 'small muted' }, ' · '),
            teamsLink,
          );
        }
        const stopEndpoint = item.canStop
          ? item.kind === 'test-chat'
            ? `/api/twin/test-chats/${encodeURIComponent(item.id)}/abort-turn`
            : item.kind === 'conversation'
              ? `/api/twin/conversations/${encodeURIComponent(item.id)}/abort-turn`
              : null
          : null;
        const rowChildren = [
          h('div', { class: 'update-idle-blocker-info' }, titleEl, h('div', { class: 'update-idle-blocker-meta' }, ...metaChildren)),
        ];
        if (stopEndpoint) {
          const stopping = stoppingBlockerKeys.has(key);
          const stopBtn = h('button', {
            type: 'button',
            class: 'small',
            disabled: stopping,
            onClick: async () => {
              if (stoppingBlockerKeys.has(key)) return;
              stoppingBlockerKeys.add(key);
              stopBtn.disabled = true;
              stopBtn.textContent = 'Stopping…';
              try {
                const res = await fetch(withBase(stopEndpoint), { method: 'POST', headers: { accept: 'application/json' } });
                const body = await res.json().catch(() => ({}));
                if (!res.ok) throw new Error(body.message || body.error || `HTTP ${res.status}`);
                showToast(body.aborted === false ? `Already idle: ${item.title || item.id}` : `Stop requested: ${item.title || item.id}`);
              } catch (error) {
                showToast(`Stop failed: ${error.message}`, { error: true });
              } finally {
                stoppingBlockerKeys.delete(key);
                await refreshAutomaticUpdate(false);
              }
            },
          }, stopping ? 'Stopping…' : 'Stop');
          rowChildren.push(stopBtn);
        }
        idleBlockersBody.appendChild(h('div', { class: 'update-idle-blocker-row' }, ...rowChildren));
      }
      updateTimes.textContent = `Running ${u.running} · Last check: ${timeLabel(automatic.checkedAt)} · Next check: ${automatic.enabled ? timeLabel(automatic.nextCheckAt) : 'Paused'}`;
      if (automatic.waitingSince) {
        updateTimes.textContent += ` · Waiting ${Math.floor((Date.now() - automatic.waitingSince) / 60000)} min`;
      }
      updatePaths.textContent = `Lifecycle log: ${automatic.logPath || 'Unavailable'} · Installer output: ${automatic.installerLogPath || 'Unavailable'}`;
      updateHistoryBody.innerHTML = '';
      const error = automatic.error || automatic.journalError || events.error
        || (failedActivation ? (activation?.liveError || activation?.error || u.lastAutomaticResult?.error) : '')
        || (u.lastAutomaticResult?.ok === false ? u.lastAutomaticResult.error : '');
      if (error) updateHistoryBody.appendChild(h('p', { class: 'error' }, error));
      if (u.lastAutomaticResult) {
        const resultLabel = u.lastAutomaticResult.ok
          ? 'Succeeded'
          : recoveredActivation && u.lastAutomaticResult.version === u.running
            ? 'Failed (recovered later)'
            : 'Failed';
        updateHistoryBody.appendChild(h('p', { class: 'small' },
          `Last activation: ${u.lastAutomaticResult.version} · ${resultLabel} · ${timeLabel(u.lastAutomaticResult.at)}`));
      }
      const rows = h('tbody');
      for (const event of (events.events || []).slice(-30).reverse()) {
        rows.appendChild(h('tr', {}, h('td', {}, timeLabel(event.at)),
          h('td', {}, phaseNames[event.phase] || event.phase),
          h('td', {}, event.version || '—'), h('td', {}, event.reason)));
      }
      updateHistoryBody.appendChild(h('table', { class: 'small', style: 'width:100%;text-align:left' },
        h('thead', {}, h('tr', {}, ...['Time', 'Stage', 'Version', 'Reason'].map(label => h('th', {}, label)))), rows));
      if (!events.events?.length) updateHistoryBody.appendChild(h('p', { class: 'muted' }, 'No recorded update events yet.'));
      renderManualUpdate(u);
    };
    checkNow.onclick = async () => {
      checkNow.disabled = true;
      try {
        const response = await fetch(withBase('/api/update/check'), { method: 'POST' });
        if (!response.ok) throw new Error(`HTTP ${response.status}`);
      } catch (error) { showToast(`Update check failed: ${error.message}`, { error: true }); }
    };
    const readUpdateHistory = async () => {
      try { return await get('/api/update/events'); }
      catch (error) { return { events: [], error: `Update history unavailable: ${error.message}` }; }
    };
    const refreshAutomaticUpdate = async (reschedule = true) => {
      if (!updateDiagnostics.isConnected) return;
      const revision = updateSettingsRevision;
      try {
        const [u, events] = await Promise.all([get('/api/update/status'), readUpdateHistory()]);
        if (updateDiagnostics.isConnected && revision === updateSettingsRevision) renderAutomaticUpdate(u, events);
      } catch (error) {
        if (revision === updateSettingsRevision) {
          autoUpdateNote.textContent = `Update diagnostics unavailable: ${error.message}. The client may be restarting.`;
          setSettingOverview(ac, { version: 'Unavailable', automaticUpdates: 'Unavailable' });
        }
      }
      if (reschedule && updateDiagnostics.isConnected) setTimeout(refreshAutomaticUpdate, 5000);
    };
    setTimeout(refreshAutomaticUpdate, 5000);
    const saveUpdateSettings = async () => {
      if (savingUpdateSettings || !hasUpdateSettingsChanges()) return;
      updateSettingsRevision++;
      savingUpdateSettings = true;
      autoUpdateBox.disabled = true;
      updateChannel.disabled = true;
      updateSaveButton();
      try {
        const response = await fetch(withBase('/api/update/automatic'), {
          method: 'POST', headers: { 'content-type': 'application/json' },
          body: JSON.stringify({ enabled: autoUpdateBox.checked, channel: updateChannel.value }),
        });
        const result = await response.json();
        if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
        updateSettingsRevision++;
        savedUpdateSettings = { enabled: result.enabled, channel: result.channel, supported: savedUpdateSettings?.supported !== false };
        autoUpdateBox.checked = result.enabled;
        updateChannel.value = result.channel;
        syncSuperSessionVisibility(result.channel);
        showToast('Automatic update settings saved');
        await Promise.all([refreshAutomaticUpdate(false), refreshLocalHistory(), refreshMainAgentTracker()]);
      } catch (error) {
        showToast(`Automatic update setting failed: ${error.message}`, { error: true });
      } finally {
        savingUpdateSettings = false;
        autoUpdateBox.disabled = savedUpdateSettings?.supported === false;
        updateChannel.disabled = false;
        updateSaveButton();
      }
    };
    autoUpdateBox.onchange = updateSaveButton;
    updateChannel.onchange = updateSaveButton;
    saveUpdateSettingsButton.onclick = saveUpdateSettings;

    // Install/reuse a verified newer package in the saved channel, then
    // restart only this bot. Explicit CLI rollback remains separate.
    const updateRow = h('div', { class: 'form-row', style: 'align-items:center;gap:10px;flex-wrap:wrap' });
    const updateBtn = h('button', { disabled: true }, 'Update');
    let manualUpdateTarget = '';
    let manualUpdateInProgress = false;
    const updateNote = h('span', { class: 'muted' }, 'checking for updates…');
    updateRow.appendChild(updateBtn);
    updateRow.appendChild(updateNote);
    ac.appendChild(updateRow);

    const teamsSection = h('div', { class: 'teams-app-section', 'data-testid': 'updates-teams-app-section' },
      h('h3', {}, 'Teams app package (.zip)'),
      h('p', { class: 'small muted' },
        `${teamsAppSummaryText(status.teamsApp)}. Updating the Teams zip enables new Teams manifest features or branding changes and is separate from local Twin updates.`),
    );
    const teamsRow = h('div', { class: 'form-row', style: 'align-items:center;gap:8px;flex-wrap:wrap' },
      ...teamsAppSettingsActions(status, 'updates'));
    if (!teamsRow.childElementCount) {
      teamsRow.appendChild(h('span', { class: 'small muted' }, 'Teams package download link unavailable: relay public URL or bot ID is missing.'));
    }
    teamsSection.appendChild(teamsRow);
    ac.appendChild(teamsSection);

    const pollUpdateReturn = expectedVersion => {
      const started = Date.now();
      const tick = async () => {
        if (Date.now() - started > 600000) {   // 10 min — matches the portal poll timeout
          updateNote.textContent = 'restart is taking a while — refresh this page manually once Twin is back.';
          return;
        }
        try {
          const hz = await fetch(withBase('/api/healthz'), { headers: { accept: 'application/json' } });
          if (hz.ok) {
            const body = await hz.json().catch(() => ({}));
            if (body.version === expectedVersion) {
              const connectErr = body.restartError || body.lastConnectError;
              if (connectErr) {
                showToast(`Twin started on ${body.version}, but connection failed: ${connectErr}`, { error: true });
                await renderSettings();
                return;
              }
              if (body.ready !== false) {
                showToast(`Twin is back on ${body.version}`);
                await renderSettings();
                return;
              }
            }
          }
        } catch { /* server still restarting — keep polling */ }
        setTimeout(tick, 3000);
      };
      setTimeout(tick, 5000);
    };

    const doUpdate = async () => {
      if (manualUpdateInProgress) return;
      if (!await confirmDialog(`Update this Twin to ${manualUpdateTarget} and restart it now? The console will drop briefly and reload on the new version.`)) return;
      manualUpdateInProgress = true;
      updateBtn.disabled = true;
      updateNote.textContent = 'installing verified update…';
      try {
        const res = await fetch(withBase('/api/update'), { method: 'POST', headers: { accept: 'application/json' } });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.error || data.message || `HTTP ${res.status}`);
        showToast('Update started — reconnecting after restart…');
        pollUpdateReturn(data.version);
      } catch (err) {
        manualUpdateInProgress = false;
        showToast(`update failed: ${err.message}`, { error: true });
        updateNote.textContent = `update failed: ${err.message}`;
        updateBtn.disabled = false;
      }
    };
    updateBtn.onclick = doUpdate;

    const renderManualUpdate = u => {
      const selectedChannel = u.automatic?.channel;
      setSettingOverview(ac, {
        version: typeof u.running === 'string' && u.running ? u.running : 'Unavailable',
        automaticUpdates: `${typeof u.automatic?.enabled === 'boolean' ? u.automatic.enabled ? 'On' : 'Off' : 'Unavailable'} · ${selectedChannel === 'preview' ? 'Preview' : selectedChannel === 'stable' ? 'Stable' : 'Channel not reported'}`,
      });
      if (manualUpdateInProgress) return;
      const running = u.running || '(unknown)';
      const channel = u.automatic?.channel === 'preview' ? 'Preview' : 'Stable';
      manualUpdateTarget = `${channel} ${u.targetVersion || ''}`;
      if (u.supported === false) {
        updateBtn.disabled = true;
        updateNote.textContent = `on ${running} · self-update disabled (upgrade via git pull and rebuild)`;
      } else if (u.targetVersion == null) {
        updateBtn.disabled = true;
        updateNote.textContent = `on ${running} · ${channel} version unavailable`;
      } else if (u.updateAvailable) {
        updateBtn.disabled = false;
        updateBtn.classList.add('primary');
        updateNote.textContent = `update available: ${running} → ${u.targetVersion} (${channel})`;
      } else {
        updateBtn.disabled = true;
        updateNote.textContent = `up to date (${running})`;
      }
    };
    (async () => {
      const revision = updateSettingsRevision;
      try {
        const u = await get('/api/update/status');
        const events = await readUpdateHistory();
        if (revision !== updateSettingsRevision) return;
        if (u.automatic) renderAutomaticUpdate(u, events);
        else renderManualUpdate(u);
      } catch (err) {
        if (revision !== updateSettingsRevision) return;
        updateBtn.disabled = true;
        updateNote.textContent = `update check failed: ${err.message}`;
        setSettingOverview(ac, { version: 'Unavailable', automaticUpdates: 'Unavailable' });
      }
    })();

    const buttons = h('div', { class: 'form-row' });

    const doPost = async (path, label, confirmMsg) => {
      if (confirmMsg && !await confirmDialog(confirmMsg)) return;
      let restarting = false;
      try {
        const res = await fetch(withBase(path), {
          method: 'POST',
          headers: { 'accept': 'application/json' },
        });
        const data = await res.json().catch(() => ({}));
        if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
        if (data.restarting) {
          restarting = true;
          main.replaceChildren(h('p', { role: 'status' }, 'Bot forgotten. Restarting Twin...'));
          await waitForForgetRestart(withBase('/api/healthz'), data.previousPid);
          window.location.hash = '#/settings';
          window.location.reload();
          return;
        }
        if (data.status) await applyInstanceLabel(data.status);
        showToast(`${label} ok`);
        await renderSettings();
      } catch (err) {
        if (restarting) main.replaceChildren(h('p', { role: 'alert' }, err.message));
        showToast(`${label} failed: ${err.message}`, { error: true });
      }
    };

    buttons.appendChild(relayReconnectButton());
    buttons.appendChild(h('button', {
      class: 'danger',
      onClick: () => doPost('/api/reset', 'reset',
        'Forget this bot and restart Twin? Running tasks will be interrupted. Local history and login caches are kept. You will need to re-import a bundle.'),
    }, 'Reset / Forget bot'));
    ac.appendChild(buttons);

    // Re-import (replace bundle) — useful if relay URL or scopes change.
    const reimport = h('details', { class: 'reimport' });
    reimport.appendChild(h('summary', {}, 'Re-import a different bundle'));
    reimport.appendChild(h('p', { class: 'muted' },
      'To swap to a different bot, click Reset first, then re-import. ',
      'Imports for the same bot are rejected as 409.'));
    ac.appendChild(reimport);
    page.appendChild(ac);
  }

  main.appendChild(page);
  settingsNavigation = mountSettingsNavigation(page, window.location, window.history, {
    headerAction: createOnboardNewBotButton({ id: 'settings-header-onboard-new-bot', className: 'settings-header-action' }),
  });
}

// ---- Boot -------------------------------------------------------------

(async () => {
  if (window.__twinTheme.error) showToast(window.__twinTheme.error, { error: true });
  // refreshStatus may auto-redirect to #/settings on first boot if there's
  // no config. Await it so the hash is set BEFORE navigate() routes and
  // we avoid a spurious /api/twin/conversations 404 on a fresh install.
  await refreshStatus();
  applyHomeTabRedirect();
  navigate();
})();

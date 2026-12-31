// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared presentation for the owner list, bot details and identity forms.
const paths = {
  bots: 'M3 3h7v7H3zM14 3h7v7h-7zM3 14h7v7H3zM14 14h7v7h-7z',
  list: 'M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01',
  more: 'M5 12h.01M12 12h.01M19 12h.01',
  network: 'M15 5a3 3 0 1 1-6 0 3 3 0 1 1 6 0M8 18a3 3 0 1 1-6 0 3 3 0 1 1 6 0M22 18a3 3 0 1 1-6 0 3 3 0 1 1 6 0M10 8l-4 7m8-7 4 7M8 18h8',
  sun: 'M16 12a4 4 0 1 1-8 0 4 4 0 1 1 8 0M12 2v2m0 16v2M2 12h2m16 0h2M5 5l1.5 1.5m11 11L19 19M5 19l1.5-1.5m11-11L19 5',
  moon: 'M20.7 14.7A9 9 0 0 1 9.3 3.3a9 9 0 1 0 11.4 11.4Z',
  bell: 'M5.5 10a6.5 6.5 0 1 1 13 0c0 3 1 5 2 7h-17c1-2 2-4 2-7ZM10 20q2 3 4 0',
  search: 'M17.5 10.5a7 7 0 1 1-14 0 7 7 0 1 1 14 0M16 16l5 5',
  back: 'M20 12H4m7-7-7 7 7 7', right: 'M9 6l6 6-6 6', down: 'M6 9l6 6 6-6',
  plus: 'M12 5v14M5 12h14', up: 'M12 20V4m-6 6 6-6 6 6', jump: 'M6 18 18 6M6 6h12v12',
  edit: 'M15 5l4 4M4 16 17 3a1.6 1.6 0 0 1 2 0l2 2a1.6 1.6 0 0 1 0 2L8 20l-5 1z',
  controls: 'M3 6h4m4 0h10M3 17h10m4 0h4M11.5 6a2.5 2.5 0 1 1-5 0 2.5 2.5 0 1 1 5 0M17.5 17a2.5 2.5 0 1 1-5 0 2.5 2.5 0 1 1 5 0',
  info: 'M21 12a9 9 0 1 1-18 0 9 9 0 1 1 18 0M12 11v5m0-9v.2',
  power: 'M12 2v9M6 5a9 9 0 1 0 12 0',
  trash: 'M4 6h16m-14 0 1 15h10l1-15M9 6V3h6v3m-5 4v7m4-7v7',
  history: 'M4 6a9 9 0 1 1-1 10M3 3v5h5M12 7v5l4 2',
  shield: 'M12 2 4 5v7q0 6 8 10 8-4 8-10V5Z M8.5 12l2.5 2.5 4.5-5',
} as const;

export function glyph(name: keyof typeof paths): string {
  return `<svg class="glyph" aria-hidden="true" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round"><path d="${paths[name]}"/></svg>`;
}

export function botSearch(): string {
  return `<label class="bot-search">${glyph('search')}<input type="search" placeholder="Find a bot" aria-label="Find a bot" autocomplete="off"></label>`;
}

export const themePicker = `<div class="themes" role="group" aria-label="Color theme">
  <button type="button" data-theme="light" aria-label="Light" aria-pressed="true">${glyph('sun')}<span>Light</span></button>
  <button type="button" data-theme="dark" aria-label="Dark" aria-pressed="false">${glyph('moon')}<span>Dark</span></button>
</div>`;

export const portalHeaderScript = String.raw`
function selectTheme(theme) {
  document.documentElement.dataset.theme = theme;
  document.querySelectorAll('button[data-theme]').forEach(btn => btn.setAttribute('aria-pressed', String(btn.dataset.theme === theme)));
  document.dispatchEvent(new Event('portal:theme'));
}
try { selectTheme(localStorage.getItem('twinx.portal.theme') === 'dark' ? 'dark' : 'light'); }
catch { selectTheme('light'); }
document.querySelectorAll('button[data-theme]').forEach(btn => btn.addEventListener('click', () => {
  selectTheme(btn.dataset.theme);
  try { localStorage.setItem('twinx.portal.theme', btn.dataset.theme); }
  catch { console.warn('The theme will apply only to this page.'); }
}));
const menu = document.getElementById('portal-menu');
menu.addEventListener('click', e => { if (e.target.closest('a,button')) menu.hidePopover?.(); });
document.querySelector('[data-open-admin]')?.addEventListener('click', () => document.getElementById('admin-instance-open').click());
function tintAvatars(root = document) {
  const probe = document.createElement('canvas');
  probe.width = 16; probe.height = 16;
  const ctx = probe.getContext('2d', { willReadFrequently: true });
  if (!ctx) return;
  const analyze = img => {
    const box = img.closest('.bot-avatar');
    if (!box || !img.naturalWidth || !img.naturalHeight) return;
    try {
      ctx.clearRect(0, 0, 16, 16);
      ctx.drawImage(img, 0, 0, 16, 16);
      const { data } = ctx.getImageData(0, 0, 16, 16);
      const corners = [0, 15, 240, 255];
      let alphaSum = 0, lightCorners = 0;
      for (const idx of corners) {
        const o = idx * 4;
        alphaSum += data[o + 3];
        if (data[o + 3] > 200 && data[o] > 235 && data[o + 1] > 235 && data[o + 2] > 235) lightCorners++;
      }
      const opaque = alphaSum / 4 >= 180;
      box.dataset.iconKind = opaque ? 'framed' : 'cutout';
      if (opaque && lightCorners >= 3) box.dataset.iconBg = 'light';
      else delete box.dataset.iconBg;
      const buckets = new Float32Array(36);
      const hueSum = new Float32Array(36);
      for (let i = 0; i < data.length; i += 4) {
        const a = data[i + 3];
        if (a < 96) continue;
        const r = data[i] / 255, g = data[i + 1] / 255, b = data[i + 2] / 255;
        const max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min;
        const l = (max + min) / 2;
        if (d < 0.08 || l > 0.9 || l < 0.1) continue;
        const s = d / (1 - Math.abs(2 * l - 1));
        if (s < 0.16) continue;
        let h = max === r ? ((g - b) / d + (g < b ? 6 : 0)) : max === g ? ((b - r) / d + 2) : ((r - g) / d + 4);
        h = (h * 60) % 360;
        const bucket = Math.floor(h / 10) % 36;
        const w = s * (1 - Math.abs(l - 0.52) * 1.1) * (a / 255);
        buckets[bucket] += w;
        hueSum[bucket] += h * w;
      }
      let best = -1, bestW = 0;
      for (let b = 0; b < 36; b++) {
        const score = buckets[b] + 0.35 * (buckets[(b + 35) % 36] + buckets[(b + 1) % 36]);
        if (buckets[b] > 0 && score > bestW) { bestW = score; best = b; }
      }
      const hue = best >= 0 ? Math.round(hueSum[best] / buckets[best]) : 222;
      const sat = best >= 0 ? '78%' : '18%';
      box.style.setProperty('--hue', String(hue));
      box.style.setProperty('--tint-sat', sat);
      const host = box.closest('.bot-card, .bot-hero, .network-detail-hero');
      if (host) {
        host.style.setProperty('--hue', String(hue));
        host.style.setProperty('--tint-sat', sat);
      }
    } catch { /* cross-origin or unreadable image keeps default neutral tint */ }
  };
  root.querySelectorAll('.bot-avatar img').forEach(img => {
    if (img.complete && img.naturalWidth) analyze(img);
    else img.addEventListener('load', () => analyze(img), { once: true });
  });
}
tintAvatars();
document.addEventListener('portal:tint', e => tintAvatars(e.target instanceof Element ? e.target : document));
`;

export const workspaceScript = String.raw`
const ui = document.querySelector('.bot-workspace');
const rail = ui.querySelector('.bot-rail');
const search = ui.querySelector('.bot-search input');
const listEl = ui.querySelector('.bot-list');
const rows = [...ui.querySelectorAll('[data-roster-item]')];
const filters = ui.querySelectorAll('[data-status-filter]');
const empty = ui.querySelector('.bot-empty');
const viewButtons = ui.querySelectorAll('button[data-bots-view]');
function selectBotsView(mode) {
  if (!listEl || !viewButtons.length) return;
  const resolved = mode === 'cards' ? 'cards' : 'list';
  listEl.dataset.view = resolved;
  viewButtons.forEach(btn => btn.setAttribute('aria-pressed', String(btn.dataset.botsView === resolved)));
}
if (viewButtons.length) {
  try { selectBotsView(localStorage.getItem('twin.portal.botsView') === 'cards' ? 'cards' : 'list'); }
  catch { selectBotsView('list'); }
  viewButtons.forEach(btn => btn.addEventListener('click', () => {
    selectBotsView(btn.dataset.botsView);
    try { localStorage.setItem('twin.portal.botsView', btn.dataset.botsView); }
    catch { /* storage disabled */ }
  }));
}
document.addEventListener('click', event => {
  document.querySelectorAll('details.card-menu[open]').forEach(menu => {
    if (!menu.contains(event.target)) menu.open = false;
  });
});
function filter() {
  const state = ui.querySelector('[data-status-filter][aria-pressed="true"]')?.dataset.statusFilter;
  const term = search.value.trim().toLocaleLowerCase();
  rows.forEach(row => {
    row.hidden = !!(state && row.dataset.rosterItem !== state) || !row.dataset.search.toLocaleLowerCase().includes(term);
  });
  const activeScope = listEl?.dataset.view === 'cards'
    ? [...ui.querySelectorAll('.bot-cards [data-roster-item]')]
    : [...ui.querySelectorAll('.owner-bots [data-roster-item], .bot-rail [data-roster-item]')];
  if (empty) empty.hidden = activeScope.some(row => !row.hidden);
}
search?.addEventListener('input', filter);
filters.forEach(btn => btn.addEventListener('click', () => {
  filters.forEach(other => other.setAttribute('aria-pressed', String(btn === other)));
  filter();
}));
empty?.querySelector('button').addEventListener('click', () => {
  search.value = '';
  if (filters.length) filters[0].click(); else filter();
  search.focus();
});
const sort = ui.querySelector('[data-sort-created]');
sort?.addEventListener('click', () => {
  const ascending = sort.parentElement.getAttribute('aria-sort') !== 'ascending';
  sort.parentElement.setAttribute('aria-sort', ascending ? 'ascending' : 'descending');
  const body = ui.querySelector('.owner-bots tbody');
  const tableRows = [...ui.querySelectorAll('.owner-bots tbody [data-roster-item]')];
  tableRows.sort((a,b) => (Number(a.dataset.created) - Number(b.dataset.created)) * (ascending ? 1 : -1));
  body.append(...tableRows);
  const cardsWrap = ui.querySelector('.bot-cards');
  if (cardsWrap) {
    const cards = [...cardsWrap.querySelectorAll('[data-roster-item]')];
    cards.sort((a,b) => (Number(a.dataset.created) - Number(b.dataset.created)) * (ascending ? 1 : -1));
    cardsWrap.append(...cards);
  }
});
(function initBotsAutoRefresh() {
  const refreshUrl = listEl?.dataset.botsRefreshUrl;
  if (!refreshUrl || typeof fetch !== 'function') return;
  const statusEl = listEl.querySelector('[data-bots-refresh-status]');
  const BASE_POLL_MS = 15000;
  const IDLE_POLL_MS = 30000;
  const MAX_BACKOFF_MS = 120000;
  const FETCH_TIMEOUT_MS = 10000;
  const FOCUS_DEBOUNCE_MS = 250;
  const FOCUS_MIN_GAP_MS = 3000;
  const MAX_PAGES = 10;
  const IDLE_STREAK_THRESHOLD = 2;
  const SVG_NS = 'http://www.w3.org/2000/svg';
  const PATH_RIGHT = 'M9 6l6 6-6 6';
  let pollTimer = null;
  let focusTimer = null;
  let activeController = null;
  let abortedByHide = false;
  let inFlight = false;
  let stopped = false;
  let consecutiveErrors = 0;
  let unchangedStreak = 0;
  let lastAttemptAt = Date.now();

  function makeGlyph(pathD) {
    const svg = document.createElementNS(SVG_NS, 'svg');
    svg.setAttribute('class', 'glyph');
    svg.setAttribute('aria-hidden', 'true');
    svg.setAttribute('viewBox', '0 0 24 24');
    svg.setAttribute('fill', 'none');
    svg.setAttribute('stroke', 'currentColor');
    svg.setAttribute('stroke-width', '1.75');
    svg.setAttribute('stroke-linecap', 'round');
    svg.setAttribute('stroke-linejoin', 'round');
    const path = document.createElementNS(SVG_NS, 'path');
    path.setAttribute('d', pathD);
    svg.appendChild(path);
    return svg;
  }

  function humanizeAge(ms) {
    if (ms < 60000) return Math.round(ms / 1000) + 's';
    if (ms < 3600000) return Math.round(ms / 60000) + 'm';
    if (ms < 86400000) return Math.round(ms / 3600000) + 'h';
    return Math.round(ms / 86400000) + 'd';
  }

  function resolveState(bot) {
    if (bot.online) return 'online';
    return typeof bot.lastSeenAt === 'number' && Number.isFinite(bot.lastSeenAt) && bot.lastSeenAt > 0 ? 'offline' : 'new';
  }

  function formatStateLabel(state, connectedSince, nowMs) {
    const base = state === 'new' ? 'Not connected' : state === 'online' ? 'Online' : 'Offline';
    if (state === 'online' && typeof connectedSince === 'number' && Number.isFinite(connectedSince) && connectedSince > 0) {
      return base + ' \u00b7 ' + humanizeAge(Math.max(0, nowMs - connectedSince));
    }
    return base;
  }

  function clearTimers() {
    if (pollTimer !== null) { clearTimeout(pollTimer); pollTimer = null; }
    if (focusTimer !== null) { clearTimeout(focusTimer); focusTimer = null; }
  }

  function abortInFlight(forHide) {
    if (!activeController) return;
    if (forHide) abortedByHide = true;
    try { activeController.abort(); } catch { /* ignore */ }
  }

  function setStatusBanner(kind) {
    if (!statusEl) return;
    if (!kind) {
      statusEl.hidden = true;
      statusEl.removeAttribute('data-kind');
      statusEl.replaceChildren();
      return;
    }
    statusEl.hidden = false;
    statusEl.dataset.kind = kind;
    const msg = document.createElement('span');
    const btn = document.createElement('button');
    btn.type = 'button';
    if (kind === 'auth') {
      msg.textContent = 'Session expired \u2014 automatic status refresh paused.';
      btn.textContent = 'Reload page';
      btn.addEventListener('click', () => window.location.reload());
    } else {
      msg.textContent = 'Connection status may be out of date \u2014 retrying automatically.';
      btn.textContent = 'Retry now';
      btn.addEventListener('click', () => { void pollNow(); });
    }
    statusEl.replaceChildren(msg, btn);
  }

  function patchCard(card, bot, state, labelText) {
    const prevState = card.dataset.rosterItem || '';
    const displayName = card.dataset.botName || bot.displayName || '';
    const nextSearch = displayName + ' ' + (bot.machineName || '');
    const changed = prevState !== state || card.dataset.search !== nextSearch;
    card.dataset.rosterItem = state;
    card.dataset.search = nextSearch;
    const badge = card.querySelector('.bot-card-sub .agent-state');
    if (badge) {
      badge.className = 'agent-state ' + state;
      badge.textContent = labelText;
    }
    const action = card.querySelector('.bot-card-action');
    if (action) {
      action.className = 'bot-card-action ' + state;
      action.removeAttribute('target');
      action.removeAttribute('rel');
      if (state === 'online') {
        action.setAttribute('href', '/portal/bots/' + encodeURIComponent(bot.botAppId));
        action.replaceChildren(document.createTextNode('Bot details '), makeGlyph(PATH_RIGHT));
      } else {
        action.setAttribute('href', '/portal/bots/' + encodeURIComponent(bot.botAppId) + '#connection-setup');
        action.replaceChildren(document.createTextNode(state === 'offline' ? 'Setup guide ' : 'Finish setup '), makeGlyph(PATH_RIGHT));
      }
    }
    return changed;
  }

  function patchRow(row, bot, state, labelText) {
    const prevState = row.dataset.rosterItem || '';
    const displayName = row.dataset.botName || bot.displayName || '';
    const nextSearch = displayName + ' ' + (bot.machineName || '');
    const changed = prevState !== state || row.dataset.search !== nextSearch;
    row.dataset.rosterItem = state;
    row.dataset.search = nextSearch;
    const agentCell = row.children && row.children[2];
    if (agentCell) {
      const badge = agentCell.querySelector('.agent-state');
      if (badge) {
        badge.className = 'agent-state ' + state;
        badge.textContent = labelText;
      }
      const existingSub = agentCell.querySelector('.cell-sub');
      if (bot.machineName) {
        const sub = existingSub || document.createElement('div');
        sub.className = 'cell-sub';
        const sr = document.createElement('span');
        sr.className = 'sr-only';
        const icon = document.createElement('span');
        const hostLabel = state === 'online' ? 'Hosting machine' : 'Last reported hosting machine';
        icon.setAttribute('role', 'img');
        icon.setAttribute('aria-label', hostLabel);
        icon.setAttribute('title', hostLabel);
        icon.textContent = '\uD83D\uDDA5\uFE0F';
        sr.appendChild(icon);
        sub.replaceChildren(sr, document.createTextNode(bot.machineName));
        if (!existingSub) agentCell.appendChild(sub);
      } else if (existingSub) {
        existingSub.remove();
      }
    }
    const actionsWrap = row.querySelector('.actions');
    if (actionsWrap) {
      const existingSetup = actionsWrap.querySelector('.setup-link');
      if (state === 'online') {
        if (existingSetup) existingSetup.remove();
      } else {
        const action = existingSetup || document.createElement('a');
        action.className = 'setup-link';
        action.setAttribute('href', '/portal/bots/' + encodeURIComponent(bot.botAppId) + '#connection-setup');
        action.removeAttribute('target');
        action.removeAttribute('rel');
        action.setAttribute('aria-label', 'Setup guide for ' + displayName);
        action.removeAttribute('title');
        action.replaceChildren(document.createTextNode(state === 'offline' ? 'Setup guide ' : 'Set up '), makeGlyph(PATH_RIGHT));
        if (!existingSetup) {
          actionsWrap.prepend(action);
        }
      }
    }
    return changed;
  }

  function updateFilterCounts() {
    const primaryItems = [...ui.querySelectorAll('.owner-bots tbody [data-roster-item]')];
    const items = primaryItems.length ? primaryItems : [...ui.querySelectorAll('.bot-cards [data-roster-item]')];
    const counts = { '': items.length, online: 0, offline: 0, new: 0 };
    for (const item of items) {
      const s = item.dataset.rosterItem;
      if (s === 'online' || s === 'offline' || s === 'new') counts[s]++;
    }
    filters.forEach(btn => {
      const key = btn.dataset.statusFilter || '';
      const countEl = btn.querySelector('[data-filter-count]');
      if (countEl && key in counts) countEl.textContent = String(counts[key]);
    });
  }

  function applySnapshot(bots) {
    const nowMs = Date.now();
    const cardsById = new Map();
    const rowsById = new Map();
    ui.querySelectorAll('.bot-cards [data-bot-id]').forEach(el => cardsById.set(el.dataset.botId, el));
    ui.querySelectorAll('.owner-bots tbody [data-bot-id]').forEach(el => rowsById.set(el.dataset.botId, el));
    let anyChanged = false;
    for (const bot of bots) {
      if (!bot || typeof bot.botAppId !== 'string') continue;
      const card = cardsById.get(bot.botAppId);
      const row = rowsById.get(bot.botAppId);
      if (!card && !row) continue;
      const state = resolveState(bot);
      const labelText = formatStateLabel(state, bot.connectedSince, nowMs);
      if (card && patchCard(card, bot, state, labelText)) anyChanged = true;
      if (row && patchRow(row, bot, state, labelText)) anyChanged = true;
    }
    updateFilterCounts();
    filter();
    return anyChanged;
  }

  function nextDelayMs() {
    if (consecutiveErrors > 0) {
      return Math.min(MAX_BACKOFF_MS, BASE_POLL_MS * Math.pow(2, consecutiveErrors));
    }
    return unchangedStreak >= IDLE_STREAK_THRESHOLD ? IDLE_POLL_MS : BASE_POLL_MS;
  }

  function scheduleNext(overrideDelayMs) {
    if (stopped || document.hidden || inFlight) return;
    if (pollTimer !== null) clearTimeout(pollTimer);
    const delay = typeof overrideDelayMs === 'number' ? Math.max(0, overrideDelayMs) : nextDelayMs();
    pollTimer = setTimeout(() => {
      pollTimer = null;
      void pollNow();
    }, delay);
  }

  async function fetchAllBots() {
    const all = [];
    let offset = 0;
    for (let page = 0; page < MAX_PAGES; page++) {
      const url = offset > 0 ? refreshUrl + '?offset=' + offset : refreshUrl;
      const controller = typeof AbortController === 'function' ? new AbortController() : null;
      activeController = controller;
      const reqTimer = controller ? setTimeout(() => { try { controller.abort(); } catch { /* ignore */ } }, FETCH_TIMEOUT_MS) : null;
      let data;
      try {
        const res = await fetch(url, {
          credentials: 'same-origin',
          cache: 'no-store',
          headers: { Accept: 'application/json' },
          ...(controller ? { signal: controller.signal } : {}),
        });
        if (res.status === 401 || res.status === 403) {
          const err = new Error('AUTH_EXPIRED');
          err.status = res.status;
          throw err;
        }
        if (!res.ok) {
          const err = new Error('HTTP_' + res.status);
          err.status = res.status;
          throw err;
        }
        data = await res.json();
      } finally {
        if (reqTimer !== null) clearTimeout(reqTimer);
        if (activeController === controller) activeController = null;
      }
      if (!data || !Array.isArray(data.bots)) {
        throw new Error('INVALID_PAYLOAD');
      }
      all.push(...data.bots);
      if (typeof data.nextOffset === 'number' && data.nextOffset > offset) {
        offset = data.nextOffset;
      } else {
        break;
      }
    }
    return all;
  }

  async function pollNow() {
    if (inFlight || stopped) return;
    if (pollTimer !== null) { clearTimeout(pollTimer); pollTimer = null; }
    inFlight = true;
    abortedByHide = false;
    try {
      const bots = await fetchAllBots();
      const anyChanged = applySnapshot(bots);
      consecutiveErrors = 0;
      unchangedStreak = anyChanged ? 0 : unchangedStreak + 1;
      lastAttemptAt = Date.now();
      setStatusBanner(null);
    } catch (err) {
      if (abortedByHide) return;
      lastAttemptAt = Date.now();
      if (err && (err.status === 401 || err.status === 403)) {
        stopped = true;
        clearTimers();
        setStatusBanner('auth');
        return;
      }
      consecutiveErrors++;
      unchangedStreak = 0;
      setStatusBanner('stale');
    } finally {
      inFlight = false;
      abortedByHide = false;
      if (!stopped && !document.hidden) scheduleNext();
    }
  }

  function requestFocusRefresh() {
    if (stopped || document.hidden) return;
    if (focusTimer !== null) clearTimeout(focusTimer);
    focusTimer = setTimeout(() => {
      focusTimer = null;
      if (stopped || document.hidden || inFlight) return;
      const elapsed = Date.now() - lastAttemptAt;
      const minGap = consecutiveErrors > 0 ? nextDelayMs() : FOCUS_MIN_GAP_MS;
      if (elapsed < minGap) {
        if (pollTimer === null) scheduleNext(minGap - elapsed);
        return;
      }
      void pollNow();
    }, FOCUS_DEBOUNCE_MS);
  }

  document.addEventListener('visibilitychange', () => {
    if (document.hidden) {
      clearTimers();
      abortInFlight(true);
    } else {
      requestFocusRefresh();
    }
  });
  window.addEventListener('focus', requestFocusRefresh);
  window.addEventListener('pagehide', () => { clearTimers(); abortInFlight(true); });
  if (!document.hidden) scheduleNext();
})();
function previewRegistration() {
  const form = document.getElementById('autoForm');
  const name = form.elements.displayName;
  const label = form.querySelector('[data-preview-name]');
  const picture = form.querySelector('[data-preview-icon]');
  const avatar = form.querySelector('.avatar-canvas');
  const preset = form.querySelector('.iconColorPreview');
  const upload = form.querySelector('.uploadColorPreview');
  function updateName() { label.textContent = name.value.trim() || 'Your bot'; }
  function updateIcon() {
    const mode = form.elements['iconMode-auto'].value;
    const source = mode === 'avatar' ? avatar : mode === 'preset' ? preset : upload;
    const ctx = picture.getContext('2d');
    ctx.clearRect(0, 0, picture.width, picture.height);
    if (!source || source.hidden || (source !== avatar && !source.naturalWidth)) return;
    const w = source.naturalWidth || source.width, h = source.naturalHeight || source.height;
    const edge = Math.min(w,h);
    ctx.drawImage(source, (w-edge)/2, (h-edge)/2, edge, edge, 0, 0, picture.width, picture.height);
  }
  updateName(); updateIcon();
  name.addEventListener('input', updateName);
  form.addEventListener('change', updateIcon);
  form.addEventListener('load', updateIcon, true);
  form.addEventListener('avatar-drawn', updateIcon);
}
if (!rail) return;
const panel = ui.querySelector('.bot-page');
const picker = rail.querySelector('details');
const phone = matchMedia('(max-width:760px)');
function sizeRail() { picker.open = !phone.matches; }
phone.addEventListener('change', sizeRail);
sizeRail();
function setCurrentRoute(pathname) {
  let selected;
  const normalized = pathname.replace(/\/edit$/, '');
  for (const link of rail.querySelectorAll('a[data-bot-link]')) {
    const current = link.pathname === normalized;
    if (current) { link.setAttribute('aria-current','page'); selected = link; }
    else link.removeAttribute('aria-current');
  }
  return selected;
}
function showRoute() {
  const selected = setCurrentRoute(location.pathname);
  if (selected?.hidden) { search.value = ''; filter(); }
  const title = panel.querySelector('h2');
  rail.querySelector('summary span').textContent = title?.textContent || 'Your bots';
  if (phone.matches) picker.open = false;
  const target = location.hash && document.getElementById(location.hash.slice(1));
  if (target?.tagName === 'DETAILS') target.open = true;
  if (target) target.scrollIntoView();
}
showRoute();
let pending;
const drafts = new Map();
function releaseDraft(key) {
  drafts.get(key)?.querySelectorAll('[data-object-url]').forEach(img => URL.revokeObjectURL(img.dataset.objectUrl));
  drafts.delete(key);
}
function clearLoading() {
  delete panel.dataset.loading;
  panel.removeAttribute('aria-busy');
}
function loadPage(url, restoring) {
  pending?.abort();
  setCurrentRoute(url.pathname);
  panel.dataset.loading = 'true';
  panel.setAttribute('aria-busy', 'true');
  const request = pending = new XMLHttpRequest();
  request.open('GET', url.href);
  request.responseType = 'document';
  request.timeout = 15000;
  const fallback = () => { clearLoading(); return restoring ? location.replace(url.href) : location.assign(url.href); };
  request.onerror = request.ontimeout = fallback;
  request.onabort = () => { if (pending === request) clearLoading(); };
  request.onload = () => {
    const doc = request.response;
    const next = doc?.querySelector('.bot-workspace');
    const incoming = next?.querySelector('.bot-page');
    if (request.status !== 200 || !incoming || request.responseURL !== url.href.split('#')[0] ||
        incoming.dataset.route !== url.pathname || next.dataset.scope !== ui.dataset.scope) return fallback();
    // Only adopt server-rendered markup. Never evaluate scripts from the response.
    incoming.querySelectorAll('script').forEach(script => script.remove());
    const form = panel.querySelector('#autoForm, #editBotForm');
    if (form && form.querySelector('button[type=submit]').disabled) {
      clearLoading();
      showRoute();
      if (restoring) history.replaceState(null,'',panel.dataset.route);
      return;
    }
    if (form && form.dataset.dirty) drafts.set(panel.dataset.route, panel.firstElementChild);
    const cached = drafts.get(url.pathname);
    const key = el => el.querySelector('input[name=revision]')?.value;
    const useDraft = cached && key(cached) === key(incoming) && incoming.querySelector('#autoForm, #editBotForm');
    if (cached && !useDraft) releaseDraft(url.pathname);
    try {
      if (!restoring) history.pushState(null,'',url);
      panel.classList.remove('panel-enter');
      panel.replaceChildren(useDraft ? cached : document.importNode(incoming.firstElementChild, true));
      drafts.delete(url.pathname);
      panel.dataset.route = url.pathname;
      document.title = doc.title;
      clearLoading();
      void panel.offsetWidth;
      panel.classList.add('panel-enter');
      tintAvatars(panel);
      if (!useDraft) initBotPanel();
      window.scrollTo(0,0);
      showRoute();
      const heading = panel.querySelector('h2');
      if (heading) { heading.tabIndex = -1; heading.focus({preventScroll:true}); }
    } catch (error) {
      clearLoading();
      console.error('Portal navigation failed; reloading.', error);
      location.replace(url.href);
    }
  };
  request.send();
}
panel.addEventListener('input', e => {
  const form = e.target.closest('#autoForm,#editBotForm');
  if (form) form.dataset.dirty = 'true';
});
document.addEventListener('click', event => {
  if (event.target.closest('.preset-thumb,.avatar-choice,.avatar-reset')) {
    const form = event.target.closest('#autoForm,#editBotForm');
    if (form) form.dataset.dirty = 'true';
  }
  const a = event.target.closest('a');
  if (!a || event.defaultPrevented || event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey ||
      event.altKey || a.target || a.hasAttribute('download') || a.origin !== location.origin) return;
  if (a.hash === '#connection-setup' && a.pathname === location.pathname) {
    panel.querySelector('#connection-setup').open = true;
  }
  const cancel = a.closest('#editBotForm,#autoForm');
  if (cancel && a.matches('.btn-neutral')) delete cancel.dataset.dirty;
  if (!a.matches('[data-bot-link]') || a.hash || a.search) return;
  event.preventDefault();
  if (a.pathname === location.pathname) { pending?.abort(); showRoute(); return; }
  loadPage(new URL(a.href), false);
});
window.addEventListener('popstate', () => {
  if (location.pathname === panel.dataset.route) { pending?.abort();showRoute();return; }
  loadPage(new URL(location.href),true);
});
window.addEventListener('hashchange', showRoute);
`;

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h } from './presentation.js';

const DAY_LABELS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DAY_FULL = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const COMMON_TZ = ['UTC', 'Asia/Shanghai', 'America/Los_Angeles', 'America/New_York', 'Europe/London', 'Europe/Berlin', 'Asia/Kolkata', 'Asia/Tokyo', 'Australia/Sydney'];
const TZ_ALIASES = {
  UTC: 'coordinated universal time gmt zulu', 'Asia/Shanghai': 'china beijing suzhou cst prc',
  'Asia/Hong_Kong': 'hkt hong kong', 'Asia/Taipei': 'taiwan',
  'America/Los_Angeles': 'pacific time pt pst pdt seattle redmond san francisco',
  'America/Denver': 'mountain time mt', 'America/Chicago': 'central time ct',
  'America/New_York': 'eastern time et est edt', 'Europe/London': 'uk britain gmt bst',
  'Europe/Berlin': 'germany cet cest', 'Europe/Dublin': 'ireland',
  'Asia/Kolkata': 'india ist bangalore hyderabad', 'Asia/Tokyo': 'japan jst',
  'Asia/Seoul': 'korea kst', 'Asia/Singapore': 'sgt', 'Australia/Sydney': 'aest aedt',
};

const LOCAL_TZ = (() => { try { return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC'; } catch { return 'UTC'; } })();
const ALL_TZ = (() => {
  let list = [];
  try { list = typeof Intl.supportedValuesOf === 'function' ? Intl.supportedValuesOf('timeZone') : []; } catch { list = []; }
  const set = new Set(list.length ? list : COMMON_TZ);
  set.add('UTC'); if (LOCAL_TZ) set.add(LOCAL_TZ);
  return Array.from(set);
})();
const dtfCache = new Map();
let cachedTzIndex = null;

const SVG_NS = 'http://www.w3.org/2000/svg';
const textEl = (tag, attrs, text) => { const el = h(tag, attrs); el.textContent = String(text); return el; };
function svgIcon([size, viewBox, shapes, strokeWidth = 1.4], cls = 'wh-ico') {
  const svg = document.createElementNS(SVG_NS, 'svg');
  for (const [k, v] of Object.entries({ width: size, height: size, viewBox, fill: 'none', stroke: 'currentColor', 'stroke-width': strokeWidth, 'aria-hidden': 'true' })) svg.setAttribute(k, String(v));
  for (const [tag, attrs] of shapes) {
    const node = document.createElementNS(SVG_NS, tag);
    for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v));
    svg.appendChild(node);
  }
  return h('span', { class: cls, 'aria-hidden': 'true' }, svg);
}
const ICO_SAVE = [15, '0 0 16 16', [['path', { d: 'M3 2.5h8l2.5 2.5v8.5H2.5v-11z', 'stroke-linejoin': 'round' }], ['path', { d: 'M5 2.5v3.5h5V2.5M5 13.5v-4h6v4' }]], 1.5];
const ICO_CAL = [15, '0 0 16 16', [['rect', { x: 2, y: 3, width: 12, height: 11, rx: 2 }], ['path', { d: 'M2 6.5h12M5.5 1.5v3M10.5 1.5v3' }]], 1.3];
const ICO_SHIELD = [15, '0 0 16 16', [['path', { d: 'M8 1.5l5.5 2v4c0 3.3-2.3 5.9-5.5 7-3.2-1.1-5.5-3.7-5.5-7v-4l5.5-2z', 'stroke-linejoin': 'round' }], ['path', { d: 'M5.5 8l1.8 1.8L10.8 6.3', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' }]], 1.3];
const ICO_LOCATE = [14, '0 0 16 16', [['circle', { cx: 8, cy: 8, r: 3 }], ['path', { d: 'M8 1v2.5M8 12.5V15M1 8h2.5M12.5 8H15', 'stroke-linecap': 'round' }]], 1.4];
const ICO_CLOCK = [15, '0 0 16 16', [['circle', { cx: 8, cy: 8, r: 6.5 }], ['path', { d: 'M8 4.5V8l2.5 1.5', 'stroke-linecap': 'round' }]], 1.3];
const ICO_SEARCH = [14, '0 0 16 16', [['circle', { cx: 7, cy: 7, r: 4.5 }], ['path', { d: 'M10.5 10.5L14 14', 'stroke-linecap': 'round' }]], 1.5];
const ICO_BOT = [15, '0 0 16 16', [['rect', { x: 2.5, y: 5, width: 11, height: 8.5, rx: 2 }], ['path', { d: 'M8 2.5V5M6 9h.01M10 9h.01', 'stroke-linecap': 'round', 'stroke-width': 1.8 }]], 1.4];
const ICO_USER = [15, '0 0 16 16', [['circle', { cx: 8, cy: 5.5, r: 3 }], ['path', { d: 'M2.5 14c.6-2.8 2.8-4.5 5.5-4.5s4.9 1.7 5.5 4.5', 'stroke-linecap': 'round' }]], 1.3];
const ICO_CHEV = [12, '0 0 12 12', [['path', { d: 'M2.5 4.5L6 8l3.5-3.5', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' }]], 1.5];

function partsIn(tz, date = new Date()) {
  let fmt = dtfCache.get(tz);
  if (!fmt) {
    fmt = new Intl.DateTimeFormat('en-US', {
      timeZone: tz, hourCycle: 'h23', weekday: 'short',
      year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit',
    });
    dtfCache.set(tz, fmt);
  }
  const out = {};
  for (const p of fmt.formatToParts(date)) out[p.type] = p.value;
  return out;
}

export function isValidIanaZone(tz) {
  if (typeof tz !== 'string') return false;
  const trimmed = tz.trim();
  if (!trimmed || /^(?:GMT|UTC)?[+-]\d/i.test(trimmed)) return false;
  try { new Intl.DateTimeFormat('en-US', { timeZone: trimmed }); return true; } catch { return false; }
}

export function canonicalIanaZone(tz) {
  const t = String(tz || '').trim();
  return ALL_TZ.find(z => z.toLowerCase() === t.toLowerCase()) || t;
}
function offsetMinutes(tz, date = new Date()) {
  const p = partsIn(tz, date);
  const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, (+p.hour) % 24, +p.minute, +p.second);
  return Math.round((asUtc - Math.floor(date.getTime() / 1000) * 1000) / 60000);
}
const formatOffset = mins => `UTC${mins < 0 ? '−' : '+'}${String(Math.floor(Math.abs(mins) / 60)).padStart(2, '0')}:${String(Math.abs(mins) % 60).padStart(2, '0')}`;
function nowInZone(tz) {
  const p = partsIn(tz);
  const hh = (+p.hour) % 24;
  return { wd: DAY_LABELS.indexOf(p.weekday), min: hh * 60 + (+p.minute), hhmm: `${String(hh).padStart(2, '0')}:${p.minute}`, weekday: p.weekday };
}
function getTzIndex() {
  if (cachedTzIndex) return cachedTzIndex;
  const now = new Date();
  cachedTzIndex = ALL_TZ.map(id => {
    let off = 0; try { off = offsetMinutes(id, now); } catch { /* ignore */ }
    const city = id.split('/').pop().replace(/_/g, ' ');
    const offLabel = formatOffset(off);
    return { id, city, off, offLabel, hay: `${id} ${id.replace(/[_/]/g, ' ')} ${offLabel} ${offLabel.replace('−', '-')} ${TZ_ALIASES[id] || ''}`.toLowerCase() };
  }).sort((a, b) => a.off - b.off || a.id.localeCompare(b.id));
  return cachedTzIndex;
}
export function searchTimeZones(query) {
  const q = String(query || '').trim().toLowerCase();
  const idx = getTzIndex();
  if (!q) return null;
  const offMatch = /^(?:utc|gmt)?\s*([+\-−])\s*(\d{1,2})(?::?(\d{2}))?$/.exec(q);
  if (offMatch) {
    const sign = offMatch[1] === '+' ? 1 : -1;
    const exact = idx.filter(z => z.off === sign * ((+offMatch[2]) * 60 + (+(offMatch[3] || 0))));
    return exact.length || offMatch[3] ? exact : idx.filter(z => Math.trunc(z.off / 60) === sign * (+offMatch[2]));
  }
  const tokens = q.split(/\s+/);
  const scored = [];
  for (const z of idx) {
    const city = z.city.toLowerCase();
    let s = z.id.toLowerCase() === q ? 1000 : city === q ? 900 : city.startsWith(q) ? 700 : z.id.toLowerCase().startsWith(q) ? 600 : z.hay.includes(q) ? 400 : tokens.every(t => z.hay.includes(t)) ? 250 : 0;
    if (s) scored.push([s + (COMMON_TZ.includes(z.id) ? 30 : 0) + (z.id === LOCAL_TZ ? 40 : 0), z]);
  }
  return scored.sort((a, b) => b[0] - a[0] || a[1].off - b[1].off).map(x => x[1]);
}
const toMinutes = t => { const m = /^(\d{1,2}):(\d{2})$/.exec(t || ''); return m ? (+m[1]) * 60 + (+m[2]) : NaN; };
const formatDuration = m => `${Math.floor(m / 60) ? `${Math.floor(m / 60)}h` : ''}${m % 60 ? `${Math.floor(m / 60) ? ' ' : ''}${m % 60}m` : ''}` || '0m';
const initialsOf = n => String(n || '').replace(/\(.*?\)/g, '').trim().split(/\s+/).filter(Boolean).map(w => w[0]).slice(0, 2).join('').toUpperCase() || '?';
const shortGuid = id => (id && id.length > 14 ? `${id.slice(0, 8)}…${id.slice(-4)}` : (id || ''));
const splitLines = raw => String(raw || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
const entryKey = line => line.split(/\s+/)[0].toLowerCase();
function daysSummary(days) {
  const set = new Set(days);
  if (set.size === 7) return 'Every day';
  if (set.size === 0) return 'No days';
  if (set.size === 5 && [1, 2, 3, 4, 5].every(d => set.has(d))) return 'Mon–Fri';
  const runs = []; let cur = null;
  for (const d of [1, 2, 3, 4, 5, 6, 0]) { if (set.has(d)) { if (cur) cur.push(d); else runs.push(cur = [d]); } else cur = null; }
  return runs.map(r => (r.length >= 3 ? `${DAY_LABELS[r[0]]}–${DAY_LABELS[r[r.length - 1]]}` : r.map(d => DAY_LABELS[d]).join(', '))).join(', ');
}
export const parsePeopleLines = raw => splitLines(raw).map(line => {
  const [pair, ...rest] = line.split(/\s+/);
  const [tenantId, aadId] = (pair || '').split(':');
  return { tenantId: tenantId || '', aadId: aadId || '', ...(rest.length ? { label: rest.join(' ') } : {}) };
});
export const parseBotLines = raw => splitLines(raw).map(line => {
  const [botId, ...rest] = line.split(/\s+/);
  return { botId: botId || '', ...(rest.length ? { label: rest.join(' ') } : {}) };
});
const formatPeopleLines = list => (list || []).map(p => `${p.tenantId}:${p.aadId}${p.label ? ' ' + p.label : ''}`).join('\n');
const formatBotLines = list => (list || []).map(b => `${b.botId}${b.label ? ' ' + b.label : ''}`).join('\n');

export function workingHoursSummary(status) {
  const cfg = status.config;
  if (!cfg.enabled) return 'Off';
  if (status.invalidError) return 'Invalid (closed)';
  const parts = [`${status.windowOpen ? 'Open' : 'Closed'} · ${daysSummary(cfg.days || [])} ${cfg.start}–${cfg.end} ${cfg.timeZone}`];
  const np = (cfg.allowedPeople || []).length;
  const nb = (cfg.allowedBots || []).length;
  if (np || nb) {
    const exc = [np && `${np} ${np === 1 ? 'person' : 'people'}`, nb && `${nb} ${nb === 1 ? 'bot' : 'bots'}`].filter(Boolean);
    parts.push(`${exc.join(', ')} always-on`);
  }
  return parts.join(' · ');
}

export function evaluateWorkingHoursUiState({ invalidError, enabled, scheduleErrors, windowOpen }) {
  if (invalidError) return { pillClass: 'wh-pill bad', pillText: 'Invalid (closed)', failClosed: true };
  if (!enabled) return { pillClass: 'wh-pill off', pillText: 'Off', failClosed: false };
  if (scheduleErrors?.tz || scheduleErrors?.win || scheduleErrors?.days) {
    return { pillClass: 'wh-pill bad', pillText: 'Invalid (closed)', failClosed: true };
  }
  return { pillClass: windowOpen ? 'wh-pill ok' : 'wh-pill warn', pillText: windowOpen ? 'Open now' : 'Closed now', failClosed: false };
}

export function isBotCoveredViaOwner(bot, selectedPeoplePairs, knownPeople) {
  const ownerId = bot?.ownerUserId?.toLowerCase();
  if (!ownerId || !selectedPeoplePairs?.size || !Array.isArray(knownPeople)) return false;
  return knownPeople.some(p => p?.tenantId && p?.aadId?.toLowerCase() === ownerId
    && selectedPeoplePairs.has(`${p.tenantId}:${p.aadId}`.toLowerCase()));
}

function buildPickerTab({
  panelId, tabId, hidden, searchId, searchPlaceholder, searchAriaLabel,
  listLabel, retryLabel, manualId, manualPlaceholder, manualHint, initialText,
}) {
  const manual = h('textarea', { id: manualId, rows: '3', placeholder: manualPlaceholder });
  manual.value = initialText;
  const search = h('input', { type: 'search', id: searchId, placeholder: searchPlaceholder, 'aria-label': searchAriaLabel });
  const selOnly = h('input', { type: 'checkbox' });
  const msg = h('span', { class: 'small muted', role: 'status', 'aria-live': 'polite' });
  const retry = h('button', { type: 'button', class: 'secondary', hidden: true }, retryLabel);
  const results = h('div', { class: 'wh-pick-list', 'aria-label': listLabel });
  const adv = h('details', { class: 'wh-adv' },
    h('summary', {}, 'Advanced manual entry'),
    h('div', { class: 'wh-adv-body' }, h('label', { for: manualId, class: 'small muted' }, manualHint), manual));
  const panel = h('div', { class: 'wh-tabpanel', role: 'tabpanel', id: panelId, 'aria-labelledby': tabId, hidden },
    h('div', { class: 'wh-search-row' },
      h('div', { class: 'wh-search-wrap' }, svgIcon(ICO_SEARCH, 'wh-search-ico'), search),
      h('label', { class: 'wh-filter-check' }, selOnly, 'Selected only'),
      msg, retry),
    results, adv);
  search.addEventListener('keydown', event => { if (event.key === 'Enter') event.preventDefault(); });
  return { panel, search, selOnly, msg, retry, results, manual };
}

export function workingHoursPanel({
  status, loadPeople, loadBots, saveConfig, loadQueue, dismissQueueItem, showToast, onSaved,
}) {
  const cfg = status.config;
  const saved = {
    enabled: !!cfg.enabled,
    timeZone: cfg.timeZone || 'UTC',
    start: cfg.start || '09:00',
    end: cfg.end === '24:00' ? '23:59' : (cfg.end || '18:00'),
    days: Array.isArray(cfg.days) ? [...cfg.days].sort((a, b) => a - b) : [1, 2, 3, 4, 5],
    peopleText: formatPeopleLines(cfg.allowedPeople),
    botsText: formatBotLines(cfg.allowedBots),
  };

  let daysSet = new Set(saved.days);
  let people = [];
  let peopleLoaded = false;
  let bots = [];
  let botsLoaded = false;
  let queueExpanded = (status.queue?.needsOwner ?? 0) > 0;
  let queueItems = null;
  let saving = false;

  // ---- Top sticky action bar ----
  const enabled = h('input', { type: 'checkbox', role: 'switch', id: 'working-hours-enabled' });
  enabled.checked = saved.enabled;
  const statusPill = h('span', { class: 'wh-pill off', role: 'status', 'aria-live': 'polite' });
  const saveState = h('span', { class: 'wh-save-state clean', 'aria-live': 'polite' });
  const resetBtn = h('button', { type: 'button', class: 'wh-btn-subtle', hidden: true, title: 'Discard unsaved changes' }, 'Reset');
  const saveLabel = h('span', {}, 'Save');
  const saveBtn = h('button', { type: 'submit', class: 'primary wh-save-btn', title: 'Save working hours (Ctrl+S)' }, svgIcon(ICO_SAVE), saveLabel);
  const actionBar = h('div', { class: 'wh-action-bar' },
    h('div', { class: 'wh-ab-left' }, h('label', { class: 'wh-switch' }, enabled, h('span', {}, 'Enable working hours')), statusPill),
    h('div', { class: 'wh-ab-right' }, saveState, resetBtn, saveBtn));

  const invalidFixBtn = h('button', { type: 'button', class: 'secondary' }, 'Fix now');
  const invalidBar = status.invalidError
    ? h('div', { class: 'wh-mbar bad', role: 'alert' },
        h('div', { class: 'wh-mbar-text' },
          h('span', { class: 'wh-mbar-title' }, 'Configuration error (failing closed)'),
          textEl('span', {}, status.invalidError)),
        invalidFixBtn)
    : null;

  // ---- Schedule & time zone ----
  const offNote = h('div', { class: 'wh-off-note' },
    'Working hours are off — this Twin replies 24/7. You can pre-configure a schedule below; it takes effect once enabled and saved.');
  const tzInput = h('input', {
    type: 'text', id: 'working-hours-timezone', value: saved.timeZone,
    role: 'combobox', spellcheck: 'false', autocomplete: 'off', required: true,
    'aria-autocomplete': 'list', 'aria-expanded': 'false', 'aria-controls': 'working-hours-tz-list',
    placeholder: 'Search city, region, IANA or +08:00',
  });
  const tzOffset = h('span', { class: 'wh-combo-offset', 'aria-hidden': 'true' });
  const tzToggle = h('button', { type: 'button', class: 'wh-combo-toggle', tabindex: '-1', 'aria-label': 'Show time zones' }, svgIcon(ICO_CHEV));
  const tzList = h('ul', { class: 'wh-listbox', id: 'working-hours-tz-list', role: 'listbox', 'aria-label': 'Time zones', hidden: true });
  const tzLocalBtn = h('button', { type: 'button', class: 'secondary wh-tz-local' }, svgIcon(ICO_LOCATE), h('span', {}, 'Use local'));
  const tzErr = h('div', { class: 'wh-inline-err', hidden: true });
  const startInput = h('input', { type: 'time', id: 'working-hours-start', value: saved.start, required: true });
  const endInput = h('input', { type: 'time', id: 'working-hours-end', value: saved.end, required: true });
  const durBadge = h('span', { class: 'wh-dur', 'aria-live': 'polite' });
  const winErr = h('div', { class: 'wh-inline-err', hidden: true });

  const dayButtons = DAY_LABELS.map((label, idx) => {
    const btn = h('button', { type: 'button', class: 'wh-day', 'aria-label': DAY_FULL[idx], 'aria-pressed': String(daysSet.has(idx)) }, label);
    btn.addEventListener('click', () => { daysSet.has(idx) ? daysSet.delete(idx) : daysSet.add(idx); syncScheduleUi(); });
    return { idx, btn };
  });
  const quickWeekdays = h('button', { type: 'button', 'aria-pressed': 'false' }, 'Weekdays');
  const quickAll = h('button', { type: 'button', 'aria-pressed': 'false' }, 'Every day');
  quickWeekdays.addEventListener('click', () => { daysSet = new Set([1, 2, 3, 4, 5]); syncScheduleUi(); });
  quickAll.addEventListener('click', () => { daysSet = new Set([0, 1, 2, 3, 4, 5, 6]); syncScheduleUi(); });
  const daysErr = h('div', { class: 'wh-inline-err', hidden: true });
  const previewMain = h('div', { class: 'wh-preview-main' });

  const scheduleSection = h('section', { class: 'wh-section' },
    h('div', { class: 'wh-section-head' }, svgIcon(ICO_CAL), h('h3', {}, 'Schedule & time zone')),
    h('div', { class: 'wh-section-body' },
      offNote,
      h('div', { class: 'wh-sched-grid' },
        h('div', {},
          h('label', { class: 'wh-field-label', for: 'working-hours-timezone' }, 'Time zone'),
          h('div', { class: 'wh-tz-row' }, h('div', { class: 'wh-combo' }, tzInput, tzOffset, tzToggle, tzList), tzLocalBtn),
          tzErr),
        h('div', {},
          h('span', { class: 'wh-field-label' }, 'Working window'),
          h('div', { class: 'wh-window-row' }, startInput, h('span', { class: 'muted', 'aria-hidden': 'true' }, '–'), endInput, durBadge),
          winErr),
        h('div', { class: 'wh-span-2' },
          h('span', { class: 'wh-field-label' }, 'Working days'),
          h('div', { class: 'wh-days-row' },
            h('div', { class: 'wh-day-pills', role: 'group', 'aria-label': 'Working days' }, ...dayButtons.map(d => d.btn)),
            h('span', { class: 'wh-quick' }, quickWeekdays, quickAll)),
          daysErr)),
      h('div', { class: 'wh-preview', 'aria-live': 'polite' }, svgIcon(ICO_CLOCK), previewMain)));

  // ---- Always-on exceptions (People & Bots) ----
  const chipTotal = h('b', {}, '0');
  const clearAllBtn = h('button', { type: 'button', class: 'wh-btn-link', hidden: true }, 'Clear all');
  const selectedPeopleEl = h('div', { class: 'wh-chips-group', 'aria-label': 'Selected always-on people' });
  const selectedBotsEl = h('div', { class: 'wh-chips-group', 'aria-label': 'Selected always-on bots' });
  const chipsEmptyEl = h('span', { class: 'small muted' }, 'No always-on people or bots selected.');
  const coveredNoteEl = h('div', { class: 'wh-covered-note', hidden: true });
  const peopleCountBadge = h('span', { class: 'wh-count' }, '0');
  const botsCountBadge = h('span', { class: 'wh-count' }, '0');
  const peopleTabBtn = h('button', { type: 'button', class: 'wh-tab', role: 'tab', id: 'wh-tab-people', 'aria-controls': 'wh-panel-people', 'aria-selected': 'true' }, svgIcon(ICO_USER), 'People ', peopleCountBadge);
  const botsTabBtn = h('button', { type: 'button', class: 'wh-tab', role: 'tab', id: 'wh-tab-bots', 'aria-controls': 'wh-panel-bots', 'aria-selected': 'false' }, svgIcon(ICO_BOT), 'Bots ', botsCountBadge);

  const pTab = buildPickerTab({
    panelId: 'wh-panel-people', tabId: 'wh-tab-people', hidden: false,
    searchId: 'working-hours-people-search', searchPlaceholder: 'Search name or identity ID',
    searchAriaLabel: 'Search existing people', listLabel: 'Existing people', retryLabel: 'Retry loading people',
    manualId: 'working-hours-allowed-people', manualPlaceholder: 'tenantGuid:aadOid [optional label] (one per line)',
    manualHint: 'tenantId:aadId [optional label], one per line. Saved identities remain here even when absent from search.',
    initialText: saved.peopleText,
  });
  const bTab = buildPickerTab({
    panelId: 'wh-panel-bots', tabId: 'wh-tab-bots', hidden: true,
    searchId: 'working-hours-bots-search', searchPlaceholder: 'Search bot name, owner, or App ID',
    searchAriaLabel: 'Search existing bots', listLabel: 'Existing bots', retryLabel: 'Retry loading bots',
    manualId: 'working-hours-allowed-bots', manualPlaceholder: 'botAppGuid [optional label] (one per line)',
    manualHint: 'botAppGuid [optional label], one per line.',
    initialText: saved.botsText,
  });

  const selectTab = (tab) => {
    const isP = tab === 'people';
    peopleTabBtn.setAttribute('aria-selected', String(isP));
    botsTabBtn.setAttribute('aria-selected', String(!isP));
    pTab.panel.hidden = !isP;
    bTab.panel.hidden = isP;
  };
  peopleTabBtn.addEventListener('click', () => selectTab('people'));
  botsTabBtn.addEventListener('click', () => selectTab('bots'));

  const alwaysOnSection = h('section', { class: 'wh-section' },
    h('div', { class: 'wh-section-head' }, svgIcon(ICO_SHIELD), h('h3', {}, 'Always-on exceptions (24/7)')),
    h('div', { class: 'wh-section-body' },
      h('p', { class: 'small muted', style: 'margin:0' },
        'Always-on people (and bots owned by them) plus always-on bots can reach this Twin 24/7. Access rules and blocklists still apply. Changes apply only on Save.'),
      h('div', { class: 'wh-chips-box' },
        h('div', { class: 'wh-chips-head' }, h('span', {}, chipTotal, ' selected'), clearAllBtn),
        h('div', { class: 'wh-chips-groups' }, selectedPeopleEl, selectedBotsEl, chipsEmptyEl),
        coveredNoteEl),
      h('div', {},
        h('div', { class: 'wh-tabs', role: 'tablist', 'aria-label': 'Always-on type' }, peopleTabBtn, botsTabBtn),
        pTab.panel, bTab.panel)));

  // ---- Queue strip ----
  const queueStrip = h('div', { class: 'wh-queue-strip' });
  const queueList = h('ul', { class: 'wh-queue-list', hidden: true });
  const queueBox = h('div', { class: 'wh-queue' }, queueStrip, queueList);
  const fields = h('fieldset', { class: 'wh-fieldset' },
    actionBar, ...(invalidBar ? [invalidBar] : []), h('div', { class: 'wh-sections' }, scheduleSection, alwaysOnSection), queueBox);
  const form = h('form', { class: 'wh-root', novalidate: true, autocomplete: 'off' }, fields);

  // ---- State & validation ----
  const currentDays = () => [...daysSet].sort((a, b) => a - b);
  const changedCount = () => {
    let n = 0;
    if (enabled.checked !== saved.enabled) n++;
    if (tzInput.value.trim() !== saved.timeZone) n++;
    if (startInput.value !== saved.start || endInput.value !== saved.end) n++;
    if (currentDays().join(',') !== saved.days.join(',')) n++;
    if (splitLines(pTab.manual.value).join('\n') !== splitLines(saved.peopleText).join('\n')) n++;
    if (splitLines(bTab.manual.value).join('\n') !== splitLines(saved.botsText).join('\n')) n++;
    return n;
  };
  const scheduleErrors = () => {
    const errs = {};
    const tz = tzInput.value.trim();
    if (!isValidIanaZone(tz)) errs.tz = tz ? `"${tz}" is not a valid IANA time zone.` : 'Choose an IANA time zone.';
    const s = toMinutes(startInput.value);
    const e = toMinutes(endInput.value);
    if (Number.isNaN(s) || Number.isNaN(e)) errs.win = 'Enter valid start and end times (HH:MM).';
    else if (s >= e) errs.win = 'End time must be later than Start time.';
    if (daysSet.size === 0) errs.days = 'Select at least one working day.';
    return errs;
  };

  const renderActionBar = () => {
    const errs = scheduleErrors();
    const dirty = changedCount();
    const hasInvalid = !!status.invalidError;
    let windowOpen = false;
    if (!hasInvalid && enabled.checked && !errs.tz && !errs.win && !errs.days) {
      const now = nowInZone(canonicalIanaZone(tzInput.value));
      windowOpen = daysSet.has(now.wd) && now.min >= toMinutes(startInput.value) && now.min < toMinutes(endInput.value);
    }
    const uiState = evaluateWorkingHoursUiState({ invalidError: status.invalidError, enabled: enabled.checked, scheduleErrors: errs, windowOpen });
    statusPill.className = uiState.pillClass;
    statusPill.replaceChildren(...[
      h('span', { class: 'wh-dot' }), h('span', {}, uiState.pillText),
      dirty && (enabled.checked || hasInvalid) ? h('span', { class: 'wh-pill-draft' }, '· draft') : null,
    ].filter(Boolean));
    if (saving) { saveState.className = 'wh-save-state'; saveState.textContent = 'Saving…'; }
    else if (dirty > 0) { saveState.className = 'wh-save-state dirty'; saveState.replaceChildren(h('span', { class: 'wh-dot' }), `Unsaved changes · ${dirty}`); }
    else if (hasInvalid) { saveState.className = 'wh-save-state dirty'; saveState.replaceChildren(h('span', { class: 'wh-dot' }), 'Saved config invalid · Save to repair'); }
    else { saveState.className = 'wh-save-state clean'; saveState.textContent = '✓ All changes saved'; }
    resetBtn.hidden = dirty === 0 || saving;
    saveBtn.classList.toggle('is-dirty', (dirty > 0 || hasInvalid) && !saving);
    saveLabel.textContent = saving ? 'Saving…' : 'Save';
  };

  const renderPreview = () => {
    const errs = scheduleErrors();
    if (errs.tz) {
      previewMain.replaceChildren(h('span', { class: 'wh-state-bad' }, 'Cannot preview'), ' — choose a valid IANA time zone.');
      return;
    }
    const tz = canonicalIanaZone(tzInput.value);
    const now = nowInZone(tz);
    const winLabel = `${daysSummary(currentDays())} ${startInput.value}–${endInput.value}`;
    const nodes = [
      'Current time in ', textEl('strong', {}, tz), ': ', textEl('strong', {}, `${now.weekday} ${now.hhmm}`), ' ',
      textEl('span', { class: 'mono small muted' }, formatOffset(offsetMinutes(tz))), ' · ',
    ];
    let sub = '';
    if (status.invalidError) {
      nodes.push(h('span', { class: 'wh-state-bad' }, 'Invalid saved config (failing closed)'), ' ', textEl('span', { class: 'muted' }, `(${winLabel})`));
      sub = (errs.win || errs.days)
        ? 'Fix the schedule errors above and click Save.'
        : `Saved configuration is failing closed. Click Save to apply this valid schedule${enabled.checked ? '.' : ' (Off).'}`;
    } else if (errs.win || errs.days) nodes.push(h('span', { class: 'wh-state-bad' }, 'Window invalid (closed)'));
    else {
      const s = toMinutes(startInput.value);
      const e = toMinutes(endInput.value);
      const open = daysSet.has(now.wd) && now.min >= s && now.min < e;
      if (!enabled.checked) nodes.push(h('span', { class: 'wh-state-off' }, 'Off'), ` (would be ${open ? 'open' : 'closed'}) `);
      else nodes.push(h('span', { class: open ? 'wh-state-open' : 'wh-state-closed' }, open ? 'Window open' : 'Window closed'), ' ');
      nodes.push(textEl('span', { class: 'muted' }, `(${winLabel})`));
      if (enabled.checked) {
        if (open) sub = `Closes ${endInput.value} (in ${formatDuration(e - now.min)}).`;
        else {
          for (let d = 0; d < 8; d++) {
            const wd = (now.wd + d) % 7;
            if (!daysSet.has(wd) || (d === 0 && now.min >= s)) continue;
            sub = `Opens ${d === 0 ? 'today' : d === 1 ? 'tomorrow' : DAY_LABELS[wd]} ${startInput.value} (in ${formatDuration(d * 1440 + s - now.min)}).`;
            break;
          }
        }
      }
    }
    if (tz !== LOCAL_TZ) {
      try { const loc = nowInZone(LOCAL_TZ); sub = `${sub ? sub + ' · ' : ''}Your time (${LOCAL_TZ}): ${loc.weekday} ${loc.hhmm}`; } catch { /* ignore */ }
    }
    previewMain.replaceChildren(...[...nodes, sub ? textEl('span', { class: 'wh-preview-sub' }, sub) : null].filter(Boolean));
  };

  const syncScheduleUi = () => {
    const errs = scheduleErrors();
    offNote.hidden = enabled.checked;
    const validTz = isValidIanaZone(tzInput.value);
    tzOffset.textContent = validTz ? formatOffset(offsetMinutes(canonicalIanaZone(tzInput.value))) : '';
    tzInput.setAttribute('aria-invalid', String(!!errs.tz));
    tzErr.textContent = errs.tz || ''; tzErr.hidden = !errs.tz;
    const isLocal = validTz && canonicalIanaZone(tzInput.value) === LOCAL_TZ;
    tzLocalBtn.disabled = isLocal;
    tzLocalBtn.title = isLocal ? `Already using local time zone (${LOCAL_TZ})` : `Use local time zone (${LOCAL_TZ})`;
    const s = toMinutes(startInput.value);
    const e = toMinutes(endInput.value);
    startInput.setAttribute('aria-invalid', String(!!errs.win));
    endInput.setAttribute('aria-invalid', String(!!errs.win));
    durBadge.textContent = (!Number.isNaN(s) && !Number.isNaN(e) && e > s) ? `${formatDuration(e - s)} / day` : 'Invalid';
    durBadge.className = (!Number.isNaN(s) && !Number.isNaN(e) && e > s) ? 'wh-dur' : 'wh-dur bad';
    winErr.textContent = errs.win || ''; winErr.hidden = !errs.win;
    for (const d of dayButtons) d.btn.setAttribute('aria-pressed', String(daysSet.has(d.idx)));
    const sorted = currentDays();
    quickWeekdays.setAttribute('aria-pressed', String(sorted.join(',') === '1,2,3,4,5'));
    quickAll.setAttribute('aria-pressed', String(sorted.length === 7));
    daysErr.textContent = errs.days || ''; daysErr.hidden = !errs.days;
    renderActionBar();
    renderPreview();
  };

  // ---- Timezone combobox ----
  let tzOpts = [];
  let tzActive = -1;
  const closeTz = () => { tzList.hidden = true; tzInput.setAttribute('aria-expanded', 'false'); tzInput.removeAttribute('aria-activedescendant'); tzActive = -1; };
  const setTzActive = (idx, center = false) => {
    tzList.querySelector('.wh-lb-opt.active')?.classList.remove('active');
    tzActive = idx;
    if (idx < 0) { tzInput.removeAttribute('aria-activedescendant'); return; }
    const node = tzList.querySelector(`[data-tz-idx="${idx}"]`);
    if (!node) return;
    node.classList.add('active');
    tzInput.setAttribute('aria-activedescendant', node.id);
    if (center) tzList.scrollTop = node.offsetTop - tzList.clientHeight / 2 + node.offsetHeight / 2;
    else if (node.offsetTop < tzList.scrollTop) tzList.scrollTop = node.offsetTop - 4;
    else if (node.offsetTop + node.offsetHeight > tzList.scrollTop + tzList.clientHeight) tzList.scrollTop = node.offsetTop + node.offsetHeight - tzList.clientHeight + 4;
  };
  const chooseTz = (id) => { closeTz(); tzInput.value = id; syncScheduleUi(); };
  const openTz = (query) => {
    const matches = searchTimeZones(query);
    const allIdx = getTzIndex();
    const byId = new Map(allIdx.map(z => [z.id, z]));
    const rows = matches === null
      ? [{ group: 'Suggested' }, ...[LOCAL_TZ, ...COMMON_TZ.filter(z => z !== LOCAL_TZ)].map(id => byId.get(id)).filter(Boolean).map(z => ({ z })), { group: `All time zones (${allIdx.length})` }, ...allIdx.map(z => ({ z }))]
      : [...(matches.length ? [{ group: `${matches.length} match${matches.length === 1 ? '' : 'es'}` }] : []), ...matches.slice(0, 150).map(z => ({ z }))];
    tzOpts = [];
    const cur = canonicalIanaZone(tzInput.value);
    const items = rows.map(row => {
      if (row.group !== undefined) return h('li', { class: 'wh-lb-group', role: 'presentation' }, row.group);
      const i = tzOpts.push(row.z.id) - 1;
      let tStr = '';
      try { const n = nowInZone(row.z.id); tStr = `${n.weekday} ${n.hhmm}`; } catch { /* ignore */ }
      return h('li', { class: 'wh-lb-opt', role: 'option', id: `wh-tz-opt-${i}`, 'data-tz-idx': String(i), 'aria-selected': String(row.z.id === cur) },
        h('span', { class: 'wh-lb-name' }, row.z.city, row.z.id === LOCAL_TZ ? h('span', { class: 'wh-lb-tag' }, 'Local') : null),
        h('span', { class: 'wh-lb-id' }, row.z.id),
        h('span', { class: 'wh-lb-right' }, h('span', { class: 'wh-lb-off' }, row.z.offLabel), h('span', { class: 'wh-lb-time' }, tStr)));
    });
    if (matches && !matches.length) items.push(textEl('li', { class: 'wh-lb-empty', role: 'presentation' }, `No time zone matches "${query}".`));
    tzList.replaceChildren(...items);
    tzList.hidden = false;
    tzInput.setAttribute('aria-expanded', 'true');
    const selIdx = tzOpts.indexOf(cur);
    setTzActive(matches === null ? (selIdx >= 0 ? selIdx : 0) : (tzOpts.length ? 0 : -1), true);
  };

  tzInput.addEventListener('click', () => { if (tzList.hidden) openTz(''); });
  tzInput.addEventListener('input', () => { syncScheduleUi(); openTz(tzInput.value); });
  tzInput.addEventListener('keydown', e => {
    const isOpen = !tzList.hidden;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      if (!isOpen) return openTz('');
      if (tzOpts.length) setTzActive(e.key === 'ArrowDown' ? Math.min(tzActive + 1, tzOpts.length - 1) : Math.max(tzActive - 1, 0));
    } else if ((e.key === 'PageDown' || e.key === 'PageUp') && isOpen && tzOpts.length) {
      e.preventDefault();
      setTzActive(Math.max(0, Math.min(tzOpts.length - 1, tzActive + (e.key === 'PageDown' ? 8 : -8))));
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (isOpen && tzActive >= 0) chooseTz(tzOpts[tzActive]);
      else if (isValidIanaZone(tzInput.value)) chooseTz(canonicalIanaZone(tzInput.value));
    } else if (e.key === 'Escape' && isOpen) { e.preventDefault(); closeTz(); }
    else if (e.key === 'Tab') closeTz();
  });
  tzInput.addEventListener('blur', () => setTimeout(() => {
    if (document.activeElement === tzInput) return;
    closeTz();
    const canon = canonicalIanaZone(tzInput.value);
    if (canon !== tzInput.value && isValidIanaZone(canon)) { tzInput.value = canon; syncScheduleUi(); }
  }, 120));
  tzList.addEventListener('mousedown', e => { e.preventDefault(); const o = e.target.closest('.wh-lb-opt'); if (o) chooseTz(tzOpts[Number(o.dataset.tzIdx)]); });
  tzList.addEventListener('mousemove', e => { const o = e.target.closest('.wh-lb-opt'); if (o && Number(o.dataset.tzIdx) !== tzActive) setTzActive(Number(o.dataset.tzIdx)); });
  tzToggle.addEventListener('mousedown', e => e.preventDefault());
  tzToggle.addEventListener('click', () => { if (tzList.hidden) { tzInput.focus(); openTz(''); } else closeTz(); });
  tzLocalBtn.addEventListener('click', () => chooseTz(LOCAL_TZ));

  // ---- Always-on people & bots rendering ----
  const personIdentity = p => `${p.tenantId}:${p.aadId}`;
  const selectedPeoplePairs = () => new Set(splitLines(pTab.manual.value).map(entryKey));
  const selectedBotIds = () => new Set(splitLines(bTab.manual.value).map(entryKey));

  const renderChipList = (container, tab, entries, renderMeta) => {
    container.replaceChildren(...entries.map((line, index) => {
      const [idPart, ...labelParts] = line.split(/\s+/);
      const { display, meta, metaMono, known, isBot, title, removeLabel } = renderMeta(idPart || '', labelParts.join(' '), line);
      const remove = h('button', { type: 'button', class: 'wh-chip-x', 'aria-label': removeLabel }, '×');
      remove.addEventListener('click', () => {
        tab.manual.value = splitLines(tab.manual.value).filter((_, i) => i !== index).join('\n');
        syncExceptionsUi();
        const remaining = container.querySelectorAll('button');
        (remaining[Math.min(index, remaining.length - 1)] || tab.search).focus();
      });
      return h('span', { class: `wh-chip${isBot ? ' bot' : ''}${known ? '' : ' manual'}`, title },
        isBot ? svgIcon(ICO_BOT, 'wh-bot-ico')
          : textEl('span', { class: 'wh-avatar', 'aria-hidden': 'true' }, initialsOf(display)),
        textEl('span', { class: 'wh-chip-label' }, display),
        meta ? textEl('span', { class: `wh-chip-meta${metaMono ? ' mono' : ''}` }, meta) : null,
        remove);
    }));
  };

  const renderSelectedChips = () => {
    const pLines = splitLines(pTab.manual.value);
    const bLines = splitLines(bTab.manual.value);
    const knownPeople = new Map(people.filter(p => p.tenantId).map(p => [personIdentity(p).toLowerCase(), p]));
    const knownBots = new Map(bots.map(b => [b.botId.toLowerCase(), b]));
    const nameCounts = {};
    for (const p of people) { const n = p.displayName || 'Unnamed person'; nameCounts[n] = (nameCounts[n] || 0) + 1; }

    renderChipList(selectedPeopleEl, pTab, pLines, (pair, label, line) => {
      const known = knownPeople.get(pair.toLowerCase());
      const display = label || known?.displayName || 'Saved identity';
      const aadPart = pair.split(':')[1] || pair;
      return {
        display, known: !!known, isBot: false, title: pair, removeLabel: `Remove ${line}`,
        meta: (!known || nameCounts[display] > 1) ? shortGuid(aadPart) : '', metaMono: true,
      };
    });
    renderChipList(selectedBotsEl, bTab, bLines, (botId, label, line) => {
      const known = knownBots.get(botId.toLowerCase());
      const display = label || known?.displayName || 'Saved bot';
      return {
        display, known: !!known, isBot: true, title: botId, removeLabel: `Remove bot ${line}`,
        meta: known?.ownerDisplayName ? `Owner: ${known.ownerDisplayName}` : shortGuid(botId), metaMono: !known?.ownerDisplayName,
      };
    });

    const total = pLines.length + bLines.length;
    chipTotal.textContent = String(total);
    clearAllBtn.hidden = total === 0;
    chipsEmptyEl.hidden = total > 0;
    peopleCountBadge.textContent = String(pLines.length); peopleCountBadge.classList.toggle('has', pLines.length > 0);
    botsCountBadge.textContent = String(bLines.length); botsCountBadge.classList.toggle('has', bLines.length > 0);
    const selPeople = selectedPeoplePairs();
    const selBots = selectedBotIds();
    const covered = bots.filter(b => isBotCoveredViaOwner(b, selPeople, people) && !selBots.has(b.botId.toLowerCase()));
    coveredNoteEl.hidden = covered.length === 0;
    if (covered.length > 0) {
      coveredNoteEl.replaceChildren(
        textEl('span', { class: 'wh-tag ok' }, `+${covered.length} bot${covered.length > 1 ? 's' : ''}`),
        document.createTextNode(` also covered via owner: ${covered.map(b => b.displayName || shortGuid(b.botId)).join(', ')}`));
    }
  };

  const syncChecks = (container, keys) => {
    for (const cb of container.querySelectorAll('input[type=checkbox]')) {
      const on = keys.has(cb.value.toLowerCase());
      cb.checked = on;
      cb.closest('.wh-pick')?.classList.toggle('is-on', on);
    }
  };

  const renderPeopleList = () => {
    if (!peopleLoaded) return;
    const keys = new Set(splitLines(pTab.manual.value).map(entryKey));
    const q = pTab.search.value.trim().toLowerCase();
    const nameCounts = {};
    const tenants = new Set();
    for (const p of people) { const n = p.displayName || 'Unnamed person'; nameCounts[n] = (nameCounts[n] || 0) + 1; if (p.tenantId) tenants.add(p.tenantId); }
    const multiTenant = tenants.size > 1;
    const matches = people.filter(p => (!pTab.selOnly.checked || (p.tenantId && keys.has(personIdentity(p).toLowerCase())))
      && `${p.displayName || ''} ${p.aadId} ${p.tenantId || ''}`.toLowerCase().includes(q));
    pTab.msg.textContent = !people.length ? 'No existing human users yet. Advanced manual entry is available.'
      : !matches.length ? 'No matching people.' : `${matches.length} matching ${matches.length === 1 ? 'person' : 'people'}.`;
    pTab.results.replaceChildren(...matches.map(person => {
      const id = personIdentity(person);
      const disabled = !person.tenantId;
      const checked = !disabled && keys.has(id.toLowerCase());
      const name = person.displayName || 'Unnamed person';
      const cb = h('input', { type: 'checkbox', value: id, disabled });
      cb.checked = checked;
      cb.addEventListener('change', () => {
        const remaining = splitLines(pTab.manual.value).filter(l => entryKey(l) !== cb.value.toLowerCase());
        const label = (person.displayName || '').replace(/\s+/g, ' ').trim().slice(0, 120);
        if (cb.checked) remaining.push(`${id}${label ? ' ' + label : ''}`);
        pTab.manual.value = remaining.join('\n');
        syncExceptionsUi();
      });
      const subText = disabled ? `${person.aadId} - Tenant identity unavailable; use verified manual IDs.`
        : (multiTenant ? `Tenant ${shortGuid(person.tenantId)} · ${person.aadId}` : person.aadId);
      return h('label', { class: `wh-pick${checked ? ' is-on' : ''}${disabled ? ' is-disabled' : ''}`, title: disabled ? person.aadId : id },
        cb, textEl('span', { class: 'wh-avatar', 'aria-hidden': 'true' }, initialsOf(name)),
        h('span', { class: 'wh-pick-main' },
          h('span', { class: 'wh-pick-name' }, document.createTextNode(name), nameCounts[name] > 1 ? h('span', { class: 'wh-tag' }, 'Same name') : null),
          textEl('span', { class: `wh-pick-sub${disabled ? ' warn' : ' mono'}` }, subText)));
    }));
  };

  const renderBotsList = () => {
    if (!botsLoaded) return;
    const keys = selectedBotIds();
    const selPeople = selectedPeoplePairs();
    const q = bTab.search.value.trim().toLowerCase();
    const matches = bots.filter(b => (!bTab.selOnly.checked || keys.has(b.botId.toLowerCase()))
      && `${b.displayName || ''} ${b.botId} ${b.ownerDisplayName || ''} ${b.ownerUserId || ''}`.toLowerCase().includes(q));
    bTab.msg.textContent = !bots.length ? 'No known bots yet. Advanced manual entry is available.'
      : !matches.length ? 'No matching bots.' : `${matches.length} matching ${matches.length === 1 ? 'bot' : 'bots'}.`;
    bTab.results.replaceChildren(...matches.map(bot => {
      const checked = keys.has(bot.botId.toLowerCase());
      const covered = isBotCoveredViaOwner(bot, selPeople, people);
      const name = bot.displayName || 'Unnamed bot';
      const cb = h('input', { type: 'checkbox', value: bot.botId });
      cb.checked = checked;
      cb.addEventListener('change', () => {
        const remaining = splitLines(bTab.manual.value).filter(l => entryKey(l) !== cb.value.toLowerCase());
        const label = (bot.displayName || '').replace(/\s+/g, ' ').trim().slice(0, 120);
        if (cb.checked) remaining.push(`${bot.botId}${label ? ' ' + label : ''}`);
        bTab.manual.value = remaining.join('\n');
        syncExceptionsUi();
      });
      const ownerTxt = bot.ownerDisplayName ? `Owner: ${bot.ownerDisplayName}` : (bot.ownerUserId ? `Owner: ${shortGuid(bot.ownerUserId)}` : 'Owner unknown');
      return h('label', { class: `wh-pick${checked ? ' is-on' : ''}`, title: `App ID: ${bot.botId}` },
        cb, svgIcon(ICO_BOT, 'wh-bot-ico'),
        h('span', { class: 'wh-pick-main' },
          h('span', { class: 'wh-pick-name' }, document.createTextNode(name), covered ? h('span', { class: 'wh-tag ok' }, 'Covered via owner') : null),
          h('span', { class: 'wh-pick-sub' }, document.createTextNode(`${ownerTxt} · `), textEl('span', { class: 'mono' }, bot.botId))));
    }));
  };

  const syncExceptionsUi = () => {
    renderSelectedChips();
    syncChecks(pTab.results, new Set(splitLines(pTab.manual.value).map(entryKey)));
    if (botsLoaded) renderBotsList(); else syncChecks(bTab.results, selectedBotIds());
    renderActionBar();
  };

  const loadDirectory = async (tab, kind, loader, field, failHint, onLoaded) => {
    if (!loader) return;
    tab.retry.hidden = true; tab.msg.textContent = `Loading existing ${kind}...`; tab.results.replaceChildren();
    try {
      const res = await loader();
      if (!Array.isArray(res?.[field])) throw new Error(`Invalid ${kind} response.`);
      onLoaded(res[field]); renderSelectedChips();
    } catch (err) {
      tab.msg.textContent = `Could not load ${kind}: ${err.message} ${failHint}`; tab.retry.hidden = false;
    }
  };
  const doLoadPeople = () => { peopleLoaded = false; return loadDirectory(pTab, 'people', loadPeople, 'people', 'Your selections are unchanged.', list => { people = list; peopleLoaded = true; renderPeopleList(); if (botsLoaded) renderBotsList(); }); };
  const doLoadBots = () => { botsLoaded = false; return loadDirectory(bTab, 'bots', loadBots, 'bots', 'Manual entry is still available.', list => { bots = list; botsLoaded = true; renderBotsList(); }); };

  // ---- Queue footer ----
  const renderQueue = () => {
    const q = status.queue || {};
    const review = queueItems ? queueItems.length : (q.needsOwner ?? 0);
    queueBox.className = `wh-queue${review > 0 ? ' alert' : ''}`;
    const toggleBtn = review > 0 ? h('button', { type: 'button', class: 'secondary', style: 'margin-inline-start:auto' }, queueExpanded ? 'Hide' : 'Review') : null;
    toggleBtn?.addEventListener('click', () => { queueExpanded = !queueExpanded; renderQueue(); });
    queueStrip.replaceChildren(...[
      h('span', {}, 'Queue: ', h('b', {}, String(q.queued ?? 0)), ' held (', h('b', {}, String(q.queuedInbound ?? 0)), ' in, ', h('b', {}, String(q.queuedOutbound ?? 0)), ' out)'),
      review > 0 ? h('span', {}, '· ', h('b', {}, String(review)), ` need${review === 1 ? 's' : ''} owner review`) : null,
      toggleBtn,
    ].filter(Boolean));
    if (review > 0 && queueExpanded && Array.isArray(queueItems) && queueItems.length > 0) {
      queueList.hidden = false;
      queueList.replaceChildren(...queueItems.map(item => {
        const dismiss = h('button', { type: 'button', class: 'secondary' }, 'Dismiss');
        dismiss.addEventListener('click', async () => {
          dismiss.disabled = true;
          try { await dismissQueueItem(item.id); }
          catch (err) { dismiss.disabled = false; showToast(`Failed: ${err.message}`, { error: true }); }
        });
        return h('li', { class: 'wh-queue-item' },
          textEl('span', {}, `${item.direction}/${item.sourceType} (${item.actorName || item.senderKey}): ${item.errorText || 'interrupted'}`), dismiss);
      }));
    } else { queueList.hidden = true; queueList.replaceChildren(); }
  };

  // ---- Wire listeners ----
  enabled.addEventListener('change', syncScheduleUi);
  startInput.addEventListener('input', syncScheduleUi);
  endInput.addEventListener('input', syncScheduleUi);
  pTab.search.addEventListener('input', renderPeopleList);
  pTab.selOnly.addEventListener('change', renderPeopleList);
  pTab.manual.addEventListener('input', syncExceptionsUi);
  pTab.retry.addEventListener('click', doLoadPeople);
  bTab.search.addEventListener('input', renderBotsList);
  bTab.selOnly.addEventListener('change', renderBotsList);
  bTab.manual.addEventListener('input', syncExceptionsUi);
  bTab.retry.addEventListener('click', doLoadBots);
  clearAllBtn.addEventListener('click', () => { pTab.manual.value = ''; bTab.manual.value = ''; syncExceptionsUi(); });
  resetBtn.addEventListener('click', () => {
    enabled.checked = saved.enabled; tzInput.value = saved.timeZone; startInput.value = saved.start; endInput.value = saved.end;
    daysSet = new Set(saved.days); pTab.manual.value = saved.peopleText; bTab.manual.value = saved.botsText;
    closeTz(); syncScheduleUi(); syncExceptionsUi();
  });
  invalidFixBtn.addEventListener('click', () => {
    const errs = scheduleErrors();
    if (errs.tz) { tzInput.focus(); openTz(''); } else if (errs.win) startInput.focus(); else saveBtn.focus();
  });
  form.addEventListener('keydown', e => { if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); form.requestSubmit(); } });
  form.addEventListener('submit', async e => {
    e.preventDefault();
    if (saving) return;
    const errs = scheduleErrors();
    if (errs.tz || errs.win || errs.days) {
      syncScheduleUi(); showToast(errs.tz || errs.win || errs.days, { error: true });
      (errs.tz ? tzInput : errs.win ? startInput : dayButtons[0].btn).focus();
      return;
    }
    saving = true; fields.disabled = true; renderActionBar();
    try {
      const updated = await saveConfig({
        enabled: enabled.checked, timeZone: canonicalIanaZone(tzInput.value), days: currentDays(),
        start: startInput.value, end: endInput.value,
        allowedPeople: parsePeopleLines(pTab.manual.value), allowedBots: parseBotLines(bTab.manual.value),
      });
      showToast('Working hours saved');
      await onSaved(updated);
    } catch (err) {
      saving = false; fields.disabled = false; renderActionBar(); showToast(`Failed: ${err.message}`, { error: true });
    }
  });

  syncScheduleUi();
  renderSelectedChips();
  renderQueue();
  void doLoadPeople();
  void doLoadBots();
  if ((status.queue?.needsOwner ?? 0) > 0 && loadQueue) {
    loadQueue().then(q => { queueItems = (q?.items || []).filter(i => i.status === 'needs_owner'); renderQueue(); }).catch(() => {});
  }
  const tick = setInterval(() => { if (!form.isConnected) clearInterval(tick); else { renderPreview(); renderActionBar(); } }, 30_000);
  return form;
}

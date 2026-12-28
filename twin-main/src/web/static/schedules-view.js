// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Twin Local Console — Schedules list (table + timeline/calendar), detail, form, and cron helpers.
import { h, fmtTs } from './presentation.js';
import { confirmDialog as defaultConfirmDialog } from './dialogs.js';

// ----- cron → human-readable & lightweight occurrence expander ---------
//
// Best-effort translator + local-time occurrence expander for standard
// 5-field cron expressions:
//   min hour day-of-month month day-of-week

export function cronToEnglish(cron) {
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
  if (min === '*' && hour === '*') return 'every minute';
  const everyMin = /^\*\/(\d+)$/.exec(min);
  if (everyMin && hour === '*') return `every ${everyMin[1]} minutes`;
  const everyHour = /^\*\/(\d+)$/.exec(hour);
  if (min === '0' && everyHour) return `every ${everyHour[1]} hours`;
  if (hour === '*' && /^\d+$/.test(min)) return `${min} minutes past every hour`;
  if (/^\d+$/.test(min) && /^\d+$/.test(hour)) {
    const hh = String(hour).padStart(2, '0');
    const mm = String(min).padStart(2, '0');
    return `at ${hh}:${mm}`;
  }
  if (/^\d+$/.test(min) && /^\d+(?:,\d+)+$/.test(hour)) {
    const mm = String(min).padStart(2, '0');
    const times = hour.split(',').map((hr) => `${String(hr).padStart(2, '0')}:${mm}`);
    return `at ${times.join(', ')}`;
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
  return '';
}

function formatDow(dow) {
  const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
  const full = ['Sundays', 'Mondays', 'Tuesdays', 'Wednesdays', 'Thursdays', 'Fridays', 'Saturdays'];
  const range = /^(\d+)-(\d+)$/.exec(dow);
  if (range) {
    const a = Number(range[1]) % 7, b = Number(range[2]) % 7;
    if (a === 1 && b === 5) return 'weekdays';
    if (a === 0 && b === 6) return 'every day';
    return `${days[a]}–${days[b]}`;
  }
  if (dow.includes(',')) {
    const items = dow.split(',').map((x) => days[Number(x) % 7]).filter(Boolean);
    if (items.length === 2 && items.includes('Sat') && items.includes('Sun')) return 'weekends';
    return items.join('/');
  }
  if (/^\d+$/.test(dow)) return full[Number(dow) % 7];
  return `dow=${dow}`;
}

function monthName(mon) {
  const months = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  if (/^\d+$/.test(mon)) return months[Number(mon)] || `month ${mon}`;
  return `month ${mon}`;
}

const CRON_PRESETS = [
  { label: 'Weekdays 09:00', cron: '0 9 * * 1-5' },
  { label: 'Daily 09:00', cron: '0 9 * * *' },
  { label: 'Fridays 16:00', cron: '0 16 * * 5' },
  { label: 'Hourly', cron: '0 * * * *' },
  { label: 'Every 30m', cron: '*/30 * * * *' },
];

const SCHEDULE_ACCENTS = [
  '#7f85f5', '#2ea885', '#d9822b', '#c7649e', '#3c99dc', '#9b7be6', '#3ea76a', '#d66853',
];

function scheduleAccentColor(id) {
  let hash = 0;
  const key = String(id || '');
  for (let i = 0; i < key.length; i += 1) {
    hash = ((hash * 31) + key.charCodeAt(i)) | 0;
  }
  return SCHEDULE_ACCENTS[Math.abs(hash) % SCHEDULE_ACCENTS.length];
}

function parseCronField(expr, min, max, isDow = false) {
  const values = new Set();
  const isWildcard = expr === '*';
  for (const rawPart of expr.split(',')) {
    const part = rawPart.trim();
    if (!part) return null;
    const slashParts = part.split('/');
    if (slashParts.length > 2) return null;
    const base = slashParts[0];
    const step = slashParts.length === 2 ? Number(slashParts[1]) : 1;
    if (!Number.isInteger(step) || step <= 0) return null;

    let start;
    let end;
    if (base === '*') {
      start = min;
      end = max;
    } else if (base.includes('-')) {
      if (!/^\d+-\d+$/.test(base)) return null;
      const [a, b] = base.split('-');
      start = Number(a);
      end = Number(b);
    } else {
      if (!/^\d+$/.test(base)) return null;
      start = Number(base);
      end = slashParts.length === 2 ? max : start;
    }
    const maxBound = isDow ? 7 : max;
    if (start < min || end > maxBound || start > end) return null;
    for (let v = start; v <= end; v += step) {
      values.add(isDow && v === 7 ? 0 : v);
    }
  }
  if (values.size === 0) return null;
  return {
    isWildcard,
    values: [...values].sort((a, b) => a - b),
    set: values,
  };
}

function parseCron5(cron) {
  if (!cron || typeof cron !== 'string') return null;
  const parts = cron.trim().split(/\s+/);
  if (parts.length !== 5) return null;
  const min = parseCronField(parts[0], 0, 59);
  const hour = parseCronField(parts[1], 0, 23);
  const dom = parseCronField(parts[2], 1, 31);
  const mon = parseCronField(parts[3], 1, 12);
  const dow = parseCronField(parts[4], 0, 6, true);
  if (!min || !hour || !dom || !mon || !dow) return null;
  return { min, hour, dom, mon, dow };
}

function cronDayMatches(parsed, domNum, dowNum) {
  const domOk = parsed.dom.set.has(domNum);
  const dowOk = parsed.dow.set.has(dowNum);
  if (!parsed.dom.isWildcard && !parsed.dow.isWildcard) return domOk || dowOk;
  return domOk && dowOk;
}

function expandCronOccurrences(cron, rangeStartMs, rangeEndMs, maxCount = 200) {
  const parsed = parseCron5(cron);
  if (!parsed || rangeEndMs < rangeStartMs || maxCount <= 0) return [];
  const results = [];
  const startDay = new Date(rangeStartMs);
  startDay.setHours(0, 0, 0, 0);
  const endDay = new Date(rangeEndMs);
  endDay.setHours(23, 59, 59, 999);

  const cursor = new Date(startDay.getTime());
  // Guard at most 400 days so pathological crons (e.g. Feb 30) terminate fast.
  for (let dayGuard = 0; dayGuard < 400 && cursor.getTime() <= endDay.getTime(); dayGuard += 1) {
    const monNum = cursor.getMonth() + 1;
    if (parsed.mon.set.has(monNum) && cronDayMatches(parsed, cursor.getDate(), cursor.getDay())) {
      const y = cursor.getFullYear();
      const m = cursor.getMonth();
      const d = cursor.getDate();
      for (const hr of parsed.hour.values) {
        for (const mn of parsed.min.values) {
          const ts = new Date(y, m, d, hr, mn, 0, 0).getTime();
          if (ts < rangeStartMs) continue;
          if (ts > rangeEndMs) return results;
          results.push(ts);
          if (results.length >= maxCount) return results;
        }
      }
    }
    cursor.setDate(cursor.getDate() + 1);
  }
  return results;
}

function isFrequentCron(cron) {
  const parsed = parseCron5(cron);
  if (!parsed) return false;
  return (parsed.min.values.length * parsed.hour.values.length) > 24;
}

function formatCountdown(ts, nowMs = Date.now()) {
  if (!ts || !Number.isFinite(ts)) return '';
  const diffSec = Math.round((ts - nowMs) / 1000);
  if (diffSec <= 0) return 'due now';
  if (diffSec < 60) return `in ${diffSec}s`;
  const diffMin = Math.round(diffSec / 60);
  if (diffMin < 60) return `in ${diffMin}m`;
  const hours = Math.floor(diffMin / 60);
  const mins = diffMin % 60;
  if (hours < 24) return mins > 0 ? `in ${hours}h ${mins}m` : `in ${hours}h`;
  const days = Math.floor(hours / 24);
  const remHours = hours % 24;
  return remHours > 0 ? `in ${days}d ${remHours}h` : `in ${days}d`;
}

function formatShortTime(ts) {
  const d = new Date(ts);
  return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
}

function formatUpcomingRow(ts) {
  const d = new Date(ts);
  const dow = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'][d.getDay()];
  const mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][d.getMonth()];
  return `${dow}, ${mon} ${d.getDate()} · ${formatShortTime(ts)}`;
}

function shortAgentName(agentId) {
  if (!agentId) return '—';
  return String(agentId).replace(/^agent\./, '');
}

function statusLabelOf(status) {
  if (status === 'skipped_no_output') return 'skipped (empty)';
  if (status === 'skipped_failed') return 'skipped (failed)';
  return status || '—';
}

function startOfWeekMonday(date) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate(), 0, 0, 0, 0);
  const offset = (d.getDay() + 6) % 7; // Mon=0 ... Sun=6
  d.setDate(d.getDate() - offset);
  return d;
}

function sameLocalDay(a, b) {
  return a.getFullYear() === b.getFullYear()
    && a.getMonth() === b.getMonth()
    && a.getDate() === b.getDate();
}

export function createSchedulesView({
  channelScopeIdOf,
  get,
  post,
  patch,
  del,
  field,
  navigate,
  registerUnsavedForm,
  showToast,
  main,
  confirmDialog = defaultConfirmDialog,
}) {
  // Persisted UI state across list refreshes in the current console session.
  let viewMode = 'table'; // 'table' | 'timeline'
  let timelineGranularity = 'week'; // 'week' | 'day'
  let timelineAnchorDate = new Date();
  let timelineShowPaused = true;
  let statusFilter = 'all'; // 'all' | 'enabled' | 'paused'
  let searchQuery = '';

  function isNotFoundError(err) {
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

  // The schedules table stores agentId in `agent.<slug>` form (the v2 binding,
  // see db.ts migration v2). The /agents endpoint was split into /agents/main
  // and /agents/sub in the agent-files refactor; reshape main rows into the
  // { id, displayName } pair the form expects.
  async function listAgentsForSchedule() {
    const mains = await get('/api/twin/agents/main');
    return mains.map((m) => ({ id: `agent.${m.slug}`, displayName: m.displayName }));
  }

  function conversationNameMap(conversations) {
    const map = new Map();
    for (const c of conversations || []) {
      if (!c || !c.id) continue;
      map.set(c.id, {
        name: c.displayName || `(unnamed ${c.kind || 'chat'})`,
        kind: c.kind || 'unknown',
      });
    }
    return map;
  }

  function targetLabelFor(s, convMap) {
    const info = convMap.get(s.targetConversationId) || convMap.get(s.conversationId);
    if (!info) return null;
    const prefix = info.kind === 'channel' ? '# ' : '';
    return `${prefix}${info.name}`;
  }

  async function renderSchedulesList() {
    const [rows, conversations] = await Promise.all([
      get('/api/twin/schedules'),
      get('/api/twin/conversations').catch(err => {
        showToast(`Could not load schedule destinations: ${err.message}`, { error: true });
        return [];
      }),
    ]);
    const convMap = conversationNameMap(conversations);
    const activeCount = rows.filter((r) => r.enabled).length;
    const pausedCount = rows.length - activeCount;
    const now = Date.now();
    const nextUpcoming = rows
      .filter((r) => r.enabled)
      .map((r) => ({
        row: r,
        ts: (typeof r.nextFireAt === 'number' && r.nextFireAt > 0)
          ? r.nextFireAt
          : (expandCronOccurrences(r.cron, now + 1000, now + 60 * 86_400_000, 1)[0] || null),
      }))
      .filter((item) => item.ts)
      .sort((a, b) => a.ts - b.ts)[0] || null;

    main.replaceChildren();
    const page = h('div', { class: 'page console-page schedules-page' });
    const contentSlot = h('div', { class: 'sched-content-slot' });

    const tableIcon = h('span', { class: 'sched-view-icon', 'aria-hidden': 'true' }, '☰');
    const timelineIcon = h('span', { class: 'sched-view-icon', 'aria-hidden': 'true' }, '▦');

    const tableBtn = h('button', {
      type: 'button',
      class: `sched-seg-btn${viewMode === 'table' ? ' active' : ''}`,
      'aria-pressed': String(viewMode === 'table'),
      onclick: () => {
        viewMode = 'table';
        syncToolbar();
        paintContent();
      },
    }, tableIcon, 'Table');
    const timelineBtn = h('button', {
      type: 'button',
      class: `sched-seg-btn${viewMode === 'timeline' ? ' active' : ''}`,
      'aria-pressed': String(viewMode === 'timeline'),
      onclick: () => {
        viewMode = 'timeline';
        syncToolbar();
        paintContent();
      },
    }, timelineIcon, 'Timeline');

    const filterBtns = [
      ['all', `All (${rows.length})`],
      ['enabled', `Active (${activeCount})`],
      ['paused', `Paused (${pausedCount})`],
    ].map(([key, label]) => {
      const btn = h('button', {
        type: 'button',
        class: `conversation-filter${statusFilter === key ? ' active' : ''}`,
        'aria-pressed': String(statusFilter === key),
        onclick: () => {
          statusFilter = key;
          syncToolbar();
          paintContent();
        },
      }, label);
      return { key, btn };
    });

    const searchInput = h('input', {
      type: 'search',
      class: 'sched-search',
      placeholder: 'Filter schedules…',
      'aria-label': 'Filter schedules',
      value: searchQuery,
    });
    searchInput.addEventListener('input', () => {
      searchQuery = searchInput.value;
      paintContent();
    });

    function syncToolbar() {
      tableBtn.className = `sched-seg-btn${viewMode === 'table' ? ' active' : ''}`;
      tableBtn.setAttribute('aria-pressed', String(viewMode === 'table'));
      timelineBtn.className = `sched-seg-btn${viewMode === 'timeline' ? ' active' : ''}`;
      timelineBtn.setAttribute('aria-pressed', String(viewMode === 'timeline'));
      for (const item of filterBtns) {
        item.btn.className = `conversation-filter${statusFilter === item.key ? ' active' : ''}`;
        item.btn.setAttribute('aria-pressed', String(statusFilter === item.key));
      }
    }

    function filteredRows() {
      const q = searchQuery.trim().toLowerCase();
      return rows.filter((s) => {
        if (statusFilter === 'enabled' && !s.enabled) return false;
        if (statusFilter === 'paused' && s.enabled) return false;
        if (!q) return true;
        const target = targetLabelFor(s, convMap) || '';
        const haystack = `${s.displayName || ''} ${s.id || ''} ${s.cron || ''} ${cronToEnglish(s.cron)} ${s.agentId || ''} ${target}`.toLowerCase();
        return haystack.includes(q);
      });
    }

    function buildEmptySchedules(mode) {
      if (rows.length > 0) {
        const resetBtn = h('button', {
          type: 'button',
          class: 'secondary',
          onclick: () => {
            statusFilter = 'all';
            searchQuery = '';
            searchInput.value = '';
            syncToolbar();
            paintContent();
          },
        }, 'Reset filters');
        return h('section', { class: 'empty-state empty-state-card', 'aria-labelledby': 'schedules-empty-title' },
          h('h2', { id: 'schedules-empty-title', class: 'empty-state-title' }, 'No matching schedules'),
          h('p', { class: 'empty-state-body' }, 'No schedules match the current status filter or search query.'),
          h('div', { class: 'empty-state-actions' }, resetBtn),
        );
      }
      const description = mode === 'timeline'
        ? 'Create a recurring schedule to run prompts or local script gates on a cron cadence and see upcoming runs on the timeline.'
        : 'Automate recurring prompts or local script gates on a cron cadence for any registered Teams chat or channel.';
      return h('section', { class: 'empty-state empty-state-card', 'aria-labelledby': 'schedules-empty-title' },
        h('h2', { id: 'schedules-empty-title', class: 'empty-state-title' }, 'No schedules yet'),
        h('p', { class: 'empty-state-body' }, description),
        h('div', { class: 'empty-state-actions' },
          h('a', { href: '#/schedules/new', class: 'primary-link' }, '+ New schedule'),
          h('a', { href: '#/conversations', class: 'empty-state-secondary-link' }, 'Browse conversations'),
        ),
      );
    }

    function buildTableView(list) {
      if (list.length === 0) {
        return buildEmptySchedules('table');
      }
      return h('table', { class: 'console-table schedules-table' },
        h('thead', {}, h('tr', {},
          h('th', { class: 'col-primary' }, 'Schedule'),
          h('th', { class: 'col-frequency' }, 'Cadence'),
          h('th', { class: 'col-id' }, 'Agent'),
          h('th', { class: 'col-status col-script' }, 'Gate'),
          h('th', { class: 'col-status' }, 'Status'),
          h('th', { class: 'col-status col-last-status' }, 'Last run'),
          h('th', { class: 'col-time' }, 'Next run'),
          h('th', { class: 'col-actions' }, h('span', { class: 'sr-only' }, 'Actions')),
        )),
        h('tbody', {},
          ...list.map((s) => {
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
                  if (isNotFoundError(err)) {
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
            const targetName = targetLabelFor(s, convMap);
            const accent = scheduleAccentColor(s.id);
            const effectiveNext = s.enabled
              ? (s.nextFireAt || expandCronOccurrences(s.cron, now + 1000, now + 60 * 86_400_000, 1)[0] || null)
              : null;
            const nextCountdown = effectiveNext ? formatCountdown(effectiveNext, now) : '';
            const lastTitle = s.lastError
              ? `Error: ${String(s.lastError).slice(0, 200)}`
              : s.lastOutput
                ? `Output: ${String(s.lastOutput).slice(0, 200)}`
                : '';
            return h('tr', { class: s.enabled ? '' : 'sched-row-paused' },
              h('td', { class: 'col-primary' },
                h('div', { class: 'sched-name-row' },
                  h('span', { class: 'sched-color-dot', style: `background:${accent}`, 'aria-hidden': 'true' }),
                  h('a', { class: 'sched-name-link', href: `#/schedules/${encodeURIComponent(s.id)}` }, s.displayName || s.id),
                  s.firesAsNewPost
                    ? h('span', { class: 'sched-badge new-post', title: 'Each fire posts a brand-new thread to the channel' }, '↗ new post')
                    : null,
                  s.coalesceLatest
                    ? h('span', { class: 'sched-badge reply', title: 'Retains only the latest queued fire while busy' }, 'coalesce')
                    : null,
                ),
                targetName
                  ? h('div', { class: 'sched-target-sub small muted', title: s.conversationId }, targetName)
                  : null,
              ),
              h('td', { class: 'schedule-freq col-frequency', title: s.cron },
                h('div', { class: 'freq-human' }, cronToEnglish(s.cron)),
                h('div', { class: 'freq-cron mono small muted' }, s.cron),
              ),
              h('td', { class: 'mono small col-id', title: s.agentId || '' },
                h('span', { class: 'sched-agent-chip' }, shortAgentName(s.agentId))),
              h('td', { class: 'small col-status col-script' },
                s.script
                  ? h('span', { class: 'sched-gate-pill script', title: s.script }, 'script')
                  : h('span', { class: 'muted' }, 'cron')),
              h('td', { class: 'col-status' },
                h('span', { class: `sched-state-pill ${s.enabled ? 'active' : 'paused'}` }, s.enabled ? 'Active' : 'Paused')),
              h('td', { class: 'col-status col-last-status', title: lastTitle },
                s.lastStatus
                  ? h('div', { class: 'sched-last-cell' },
                      h('span', { class: `status-cell ${s.lastStatus}` }, statusLabelOf(s.lastStatus)),
                      s.lastFiredAt ? h('span', { class: 'small muted sched-sub-ts' }, fmtTs(s.lastFiredAt)) : null,
                    )
                  : h('span', { class: 'muted' }, '—')),
              h('td', { class: 'col-time' },
                effectiveNext
                  ? h('div', { class: 'sched-next-cell' },
                      h('div', { class: 'small' }, fmtTs(effectiveNext)),
                      nextCountdown ? h('div', { class: 'sched-countdown' }, nextCountdown) : null,
                    )
                  : h('span', { class: 'small muted' }, s.enabled ? '—' : 'Paused')),
              h('td', { class: 'row-actions col-actions' }, testBtn, toggleBtn, deleteBtn),
            );
          }),
        ),
      );
    }

    function buildTimelineView(list) {
      if (list.length === 0) {
        return buildEmptySchedules('timeline');
      }
      const visible = list.filter((s) => timelineShowPaused || s.enabled);
      const frequent = visible.filter((s) => isFrequentCron(s.cron));
      const calendarSchedules = visible.filter((s) => !isFrequentCron(s.cron));
      const today = new Date();
      const monthShort = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
      const weekdayShort = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

      let periodStart;
      let periodEnd;
      let rangeLabel;
      if (timelineGranularity === 'week') {
        periodStart = startOfWeekMonday(timelineAnchorDate);
        periodEnd = new Date(periodStart.getFullYear(), periodStart.getMonth(), periodStart.getDate() + 6, 23, 59, 59, 999);
        const sameMonth = periodStart.getMonth() === periodEnd.getMonth();
        rangeLabel = sameMonth
          ? `${monthShort[periodStart.getMonth()]} ${periodStart.getDate()} – ${periodEnd.getDate()}, ${periodEnd.getFullYear()}`
          : `${monthShort[periodStart.getMonth()]} ${periodStart.getDate()} – ${monthShort[periodEnd.getMonth()]} ${periodEnd.getDate()}, ${periodEnd.getFullYear()}`;
      } else {
        periodStart = new Date(timelineAnchorDate.getFullYear(), timelineAnchorDate.getMonth(), timelineAnchorDate.getDate(), 0, 0, 0, 0);
        periodEnd = new Date(timelineAnchorDate.getFullYear(), timelineAnchorDate.getMonth(), timelineAnchorDate.getDate(), 23, 59, 59, 999);
        rangeLabel = `${weekdayShort[periodStart.getDay()]}, ${monthShort[periodStart.getMonth()]} ${periodStart.getDate()}, ${periodStart.getFullYear()}`;
      }

      const stepDays = timelineGranularity === 'week' ? 7 : 1;
      const moveAnchor = (delta) => {
        timelineAnchorDate = new Date(
          timelineAnchorDate.getFullYear(),
          timelineAnchorDate.getMonth(),
          timelineAnchorDate.getDate() + delta,
        );
        paintContent();
      };

      const showPausedCb = h('input', {
        type: 'checkbox',
        ...(timelineShowPaused ? { checked: '' } : {}),
      });
      showPausedCb.addEventListener('change', () => {
        timelineShowPaused = showPausedCb.checked;
        paintContent();
      });

      const subBar = h('div', { class: 'sched-tl-toolbar' },
        h('div', { class: 'sched-tl-nav' },
          h('button', { type: 'button', class: 'small', 'aria-label': 'Previous period', onclick: () => moveAnchor(-stepDays) }, '‹'),
          h('button', {
            type: 'button',
            class: 'small',
            onclick: () => { timelineAnchorDate = new Date(); paintContent(); },
          }, 'Today'),
          h('button', { type: 'button', class: 'small', 'aria-label': 'Next period', onclick: () => moveAnchor(stepDays) }, '›'),
          h('span', { class: 'sched-tl-range' }, rangeLabel),
        ),
        h('div', { class: 'sched-tl-controls' },
          h('label', { class: 'sched-tl-check small muted' }, showPausedCb, 'Show paused'),
          h('div', { class: 'sched-seg', role: 'group', 'aria-label': 'Timeline range' },
            h('button', {
              type: 'button',
              class: `sched-seg-btn${timelineGranularity === 'week' ? ' active' : ''}`,
              'aria-pressed': String(timelineGranularity === 'week'),
              onclick: () => { timelineGranularity = 'week'; paintContent(); },
            }, 'Week'),
            h('button', {
              type: 'button',
              class: `sched-seg-btn${timelineGranularity === 'day' ? ' active' : ''}`,
              'aria-pressed': String(timelineGranularity === 'day'),
              onclick: () => { timelineGranularity = 'day'; paintContent(); },
            }, '24h Day'),
          ),
        ),
      );

      const container = h('div', { class: 'sched-timeline' }, subBar);

      if (frequent.length > 0) {
        container.appendChild(h('div', { class: 'sched-frequent-strip' },
          h('span', { class: 'sched-frequent-label small muted' }, 'High-frequency'),
          h('div', { class: 'sched-frequent-pills' },
            ...frequent.map((s) => h('a', {
              href: `#/schedules/${encodeURIComponent(s.id)}`,
              class: `sched-frequent-pill${s.enabled ? '' : ' paused'}`,
              style: `--sched-accent:${scheduleAccentColor(s.id)}`,
              title: `${s.displayName || s.id}\n${cronToEnglish(s.cron)} (${s.cron})${s.enabled ? '' : ' · Paused'}`,
            },
              h('span', { class: 'sched-color-dot', style: `background:${scheduleAccentColor(s.id)}` }),
              h('span', { class: 'sched-frequent-name' }, s.displayName || s.id),
              h('span', { class: 'small muted' }, cronToEnglish(s.cron)),
              !s.enabled ? h('span', { class: 'sched-badge reply' }, 'paused') : null,
            )),
          ),
        ));
      }

      // Expand occurrences for calendar-cadence schedules across [periodStart, periodEnd].
      const allOccs = [];
      for (const s of calendarSchedules) {
        const times = expandCronOccurrences(s.cron, periodStart.getTime(), periodEnd.getTime(), 250);
        for (const ts of times) {
          allOccs.push({ ts, schedule: s });
        }
      }
      allOccs.sort((a, b) => a.ts - b.ts || (a.schedule.displayName || a.schedule.id).localeCompare(b.schedule.displayName || b.schedule.id));

      if (timelineGranularity === 'week') {
        const days = [];
        for (let i = 0; i < 7; i += 1) {
          const d = new Date(periodStart.getFullYear(), periodStart.getMonth(), periodStart.getDate() + i, 0, 0, 0, 0);
          days.push({ date: d, occs: [] });
        }
        const weekStartUtc = Date.UTC(periodStart.getFullYear(), periodStart.getMonth(), periodStart.getDate());
        for (const occ of allOccs) {
          const occDate = new Date(occ.ts);
          const occUtc = Date.UTC(occDate.getFullYear(), occDate.getMonth(), occDate.getDate());
          const idx = Math.round((occUtc - weekStartUtc) / 86_400_000);
          if (idx >= 0 && idx < 7) days[idx].occs.push(occ);
        }

        const grid = h('div', { class: 'sched-week-grid' },
          ...days.map(({ date, occs }) => {
            const isToday = sameLocalDay(date, today);
            const headBtn = h('button', {
              type: 'button',
              class: 'sched-day-col-head-btn',
              title: 'Open 24h timeline for this day',
              onclick: () => {
                timelineAnchorDate = date;
                timelineGranularity = 'day';
                paintContent();
              },
            },
              h('span', { class: 'sched-day-dow' }, weekdayShort[date.getDay()]),
              h('span', { class: `sched-day-num${isToday ? ' today' : ''}` }, String(date.getDate())),
              occs.length > 0
                ? h('span', { class: 'sched-day-count' }, String(occs.length))
                : null,
            );
            return h('div', { class: `sched-day-col${isToday ? ' is-today' : ''}` },
              h('div', { class: 'sched-day-col-head' }, headBtn),
              h('div', { class: 'sched-day-col-body' },
                ...(occs.length === 0
                  ? [h('div', { class: 'sched-day-empty small muted' }, '—')]
                  : occs.map(({ ts, schedule: s }) => {
                      const target = targetLabelFor(s, convMap);
                      const accent = scheduleAccentColor(s.id);
                      const isPast = ts < now;
                      return h('a', {
                        href: `#/schedules/${encodeURIComponent(s.id)}`,
                        class: `sched-cal-card${s.enabled ? '' : ' paused'}${isPast ? ' past' : ''}`,
                        style: `--sched-accent:${accent}`,
                        title: `${formatShortTime(ts)} · ${s.displayName || s.id}\n${cronToEnglish(s.cron)} (${s.cron})${target ? `\nTarget: ${target}` : ''}${s.enabled ? '' : '\nPaused'}`,
                      },
                        h('div', { class: 'sched-cal-card-top' },
                          h('span', { class: 'sched-cal-time mono' }, formatShortTime(ts)),
                          s.firesAsNewPost ? h('span', { class: 'sched-cal-tag', title: 'New post' }, '↗') : null,
                          s.script ? h('span', { class: 'sched-cal-tag', title: 'Script gate' }, '⚡') : null,
                          !s.enabled ? h('span', { class: 'sched-cal-tag muted' }, 'paused') : null,
                        ),
                        h('div', { class: 'sched-cal-name' }, s.displayName || s.id),
                        target ? h('div', { class: 'sched-cal-target small muted' }, target) : null,
                      );
                    })),
              ),
            );
          }),
        );
        container.appendChild(grid);
      } else {
        // 24-hour vertical day timeline with a live "now" marker on Today.
        const isToday = sameLocalDay(periodStart, today);
        const nowHour = today.getHours();
        const nowMinute = today.getMinutes();
        const byHour = Array.from({ length: 24 }, () => []);
        for (const occ of allOccs) {
          byHour[new Date(occ.ts).getHours()].push(occ);
        }

        const timelineList = h('div', { class: 'sched-day-timeline' },
          ...byHour.map((occs, hour) => {
            const label = `${String(hour).padStart(2, '0')}:00`;
            const isCurrentHour = isToday && hour === nowHour;
            return h('div', { class: `sched-hour-row${isCurrentHour ? ' is-now' : ''}${occs.length > 0 ? ' has-events' : ''}` },
              h('div', { class: 'sched-hour-label mono small muted' },
                label,
                isCurrentHour ? h('span', { class: 'sched-now-badge' }, `Now ${formatShortTime(today.getTime())}`) : null,
              ),
              h('div', { class: 'sched-hour-lane' },
                isCurrentHour
                  ? h('div', { class: 'sched-now-line', style: `top:${Math.round((nowMinute / 60) * 100)}%`, 'aria-hidden': 'true' })
                  : null,
                ...(occs.length === 0
                  ? []
                  : occs.map(({ ts, schedule: s }) => {
                      const target = targetLabelFor(s, convMap);
                      const accent = scheduleAccentColor(s.id);
                      return h('a', {
                        href: `#/schedules/${encodeURIComponent(s.id)}`,
                        class: `sched-hour-chip${s.enabled ? '' : ' paused'}`,
                        style: `--sched-accent:${accent}`,
                        title: `${formatShortTime(ts)} · ${s.displayName || s.id}\n${cronToEnglish(s.cron)} (${s.cron})`,
                      },
                        h('span', { class: 'sched-cal-time mono' }, formatShortTime(ts)),
                        h('span', { class: 'sched-hour-chip-name' }, s.displayName || s.id),
                        target ? h('span', { class: 'small muted sched-hour-chip-target' }, target) : null,
                        s.firesAsNewPost ? h('span', { class: 'sched-badge new-post' }, '↗ new post') : null,
                        s.script ? h('span', { class: 'sched-gate-pill script' }, 'script') : null,
                        !s.enabled ? h('span', { class: 'sched-badge reply' }, 'paused') : null,
                      );
                    })),
              ),
            );
          }),
        );
        container.appendChild(timelineList);
      }

      return container;
    }

    function paintContent() {
      const list = filteredRows();
      const view = viewMode === 'timeline' ? buildTimelineView(list) : buildTableView(list);
      contentSlot.replaceChildren(view);
    }

    const summaryStats = h('div', { class: 'sched-summary-stats' },
      h('span', { class: 'sched-stat-chip active' }, `${activeCount} active`),
      pausedCount > 0 ? h('span', { class: 'sched-stat-chip paused' }, `${pausedCount} paused`) : null,
      nextUpcoming
        ? h('span', { class: 'sched-stat-chip next', title: `Next run: ${nextUpcoming.row.displayName || nextUpcoming.row.id} at ${fmtTs(nextUpcoming.ts)}` },
            `Next: ${nextUpcoming.row.displayName || nextUpcoming.row.id} · ${formatCountdown(nextUpcoming.ts, now)}`)
        : null,
    );

    const headerBar = h('div', { class: 'sched-page-header' },
      h('div', { class: 'sched-page-title-group' },
        h('h1', {}, 'Schedules'),
        rows.length > 0 ? summaryStats : null,
      ),
      h('div', { class: 'sched-page-actions' },
        h('div', { class: 'sched-seg', role: 'group', 'aria-label': 'Schedule view' }, tableBtn, timelineBtn),
        h('a', { href: '#/schedules/new', class: 'primary-link' }, '+ New schedule'),
      ),
    );

    page.appendChild(headerBar);
    if (rows.length > 0) {
      page.appendChild(h('div', { class: 'sched-filter-bar' },
        h('div', { class: 'conversation-filters', role: 'group', 'aria-label': 'Filter schedules by status' },
          ...filterBtns.map((f) => f.btn)),
        searchInput,
      ));
    }
    page.appendChild(contentSlot);
    main.appendChild(page);
    paintContent();
  }

  async function renderScheduleDetail(id) {
    const [row, conversations, agents] = await Promise.all([
      get(`/api/twin/schedules`).then((rows) => rows.find((r) => r.id === id)),
      get('/api/twin/conversations'),
      listAgentsForSchedule(),
    ]);
    if (!row) {
      main.replaceChildren();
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

      main.replaceChildren();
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

      // Live upcoming-runs sidebar list synced to the cron input.
      const upcomingList = h('ul', { class: 'sched-upcoming-list' });
      const cronPreview = h('div', { class: 'cron-preview small' }, cronToEnglish(v.cron));
      const refreshUpcoming = (cronExpr) => {
        cronPreview.textContent = cronToEnglish(cronExpr);
        const nowMs = Date.now();
        const horizonEnd = nowMs + 60 * 86_400_000;
        const nextRuns = expandCronOccurrences(cronExpr, nowMs + 1000, horizonEnd, 5);
        if (nextRuns.length === 0) {
          upcomingList.replaceChildren(h('li', { class: 'small muted' }, 'No upcoming fires parsed for this cron expression.'));
          return;
        }
        upcomingList.replaceChildren(...nextRuns.map((ts, idx) => h('li', { class: 'sched-upcoming-item' },
          h('span', { class: 'sched-upcoming-time' }, formatUpcomingRow(ts)),
          idx === 0 ? h('span', { class: 'sched-countdown' }, formatCountdown(ts, nowMs)) : null,
        )));
      };

      const cronInput = h('input', {
        type: 'text', name: 'cron', value: v.cron, class: 'mono', placeholder: '0 9 * * 1-5',
      });
      cronInput.addEventListener('input', () => { refreshUpcoming(cronInput.value); });
      refreshUpcoming(v.cron);

      let refreshDraft = () => {};
      const presetBar = h('div', { class: 'sched-presets', role: 'group', 'aria-label': 'Cron presets' },
        ...CRON_PRESETS.map((preset) => h('button', {
          type: 'button',
          class: 'sched-preset-btn small',
          title: preset.cron,
          onclick: () => {
            cronInput.value = preset.cron;
            refreshUpcoming(preset.cron);
            refreshDraft();
          },
        }, preset.label)),
      );

      const headerStrip = h('div', { class: 'sched-detail-header' },
        h('div', { class: 'sched-detail-crumb' },
          h('a', { href: '#/schedules', class: 'small' }, '← Schedules'),
          !isNew && existing.id ? h('span', { class: 'mono small muted' }, existing.id) : null,
        ),
        h('div', { class: 'sched-detail-title-row' },
          h('h1', {}, isNew ? 'New schedule' : (v.displayName || 'Schedule')),
          !isNew
            ? h('span', { class: `sched-state-pill ${v.enabled ? 'active' : 'paused'}` }, v.enabled ? 'Active' : 'Paused')
            : h('span', { class: 'sched-badge reply' }, 'Draft'),
          v.firesAsNewPost ? h('span', { class: 'sched-badge new-post' }, '↗ new post') : null,
          v.coalesceLatest ? h('span', { class: 'sched-badge reply' }, 'coalesce') : null,
        ),
      );

      const basicsCard = h('section', { class: 'sched-card' },
        h('h2', { class: 'sched-card-title' }, 'Basics & destination'),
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
      );

      const cadenceCard = h('section', { class: 'sched-card' },
        h('h2', { class: 'sched-card-title' }, 'Cadence'),
        presetBar,
        field('Cron expression', cronInput,
          h('div', {},
            cronPreview,
            h('div', { class: 'small muted', style: 'margin-top:2px;' },
              '5 fields: min hour dom mon dow · examples: `* * * * *` every minute, `0 9 * * 1-5` weekdays 9am'),
          ),
        ),
      );

      const promptCard = h('section', { class: 'sched-card' },
        h('h2', { class: 'sched-card-title' }, 'Prompt & execution'),
        field('Prompt template',
          h('textarea', { name: 'prompt', class: 'sched-prompt-area' }, v.prompt),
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
      );

      const upcomingCard = h('section', { class: 'sched-card sched-side-card' },
        h('h2', { class: 'sched-card-title' }, 'Upcoming runs'),
        upcomingList,
        !isNew && existing.nextFireAt
          ? h('div', { class: 'small muted sched-side-note' }, `Scheduled next fire: ${fmtTs(existing.nextFireAt)}`)
          : null,
      );

      const lastRunCard = !isNew
        ? h('section', { class: 'sched-card sched-side-card' },
            h('h2', { class: 'sched-card-title' }, 'Last run'),
            existing.lastStatus
              ? h('div', { class: 'sched-lastrun-body' },
                  h('div', { class: 'sched-lastrun-meta' },
                    h('span', { class: `status-cell ${existing.lastStatus}` }, statusLabelOf(existing.lastStatus)),
                    h('span', { class: 'small muted' }, fmtTs(existing.lastFiredAt)),
                  ),
                  existing.lastOutput
                    ? h('div', { class: 'sched-lastrun-block' },
                        h('div', { class: 'small muted' }, 'Last stdout'),
                        h('div', { class: 'code-block' }, existing.lastOutput),
                      )
                    : null,
                  existing.lastError
                    ? h('div', { class: 'sched-lastrun-block' },
                        h('div', { class: 'small muted' }, 'Last error'),
                        h('div', { class: 'code-block' }, existing.lastError),
                      )
                    : null,
                )
              : h('div', { class: 'small muted' }, 'No runs recorded yet.'),
          )
        : null;

      const page = h('div', { class: 'page form console-page schedule-form' },
        headerStrip,
        h('div', { class: 'sched-detail-grid' },
          h('div', { class: 'sched-detail-main' },
            basicsCard,
            cadenceCard,
            promptCard,
            h('p', { class: 'small muted sched-auth-note' },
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
          ),
          h('aside', { class: 'sched-detail-side' },
            upcomingCard,
            lastRunCard,
          ),
        ),
      );
      main.appendChild(page);
      let savedDraft;
      let saving = false;
      let deleting = false;
      const draftStatus = h('span', { class: 'small muted', role: 'status' });
      const isDirty = () => saving || JSON.stringify(collect()) !== savedDraft;
      refreshDraft = () => { draftStatus.textContent = isDirty() ? '● unsaved' : ''; };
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
          if (isNotFoundError(err)) {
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

  return { renderSchedulesList, renderScheduleDetail, renderScheduleForm };
}

export { expandCronOccurrences, isFrequentCron };

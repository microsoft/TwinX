// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h } from './presentation.js';
import { openModal } from './dialogs.js';

export function diagnosticPath(value, baseUrl) {
  const url = new URL(value, baseUrl);
  if (!['http:', 'https:'].includes(url.protocol)) return null;
  const path = url.pathname
    .replace(/\/(conversations|test-chats|users|subagent-calls)\/[^/]+/g, '/$1/<id>');
  const keys = [...url.searchParams.keys()].filter(key => ['after', 'limit', 'offset', 'day'].includes(key)).sort();
  return path + (keys.length ? `?${keys.join('&')}` : '');
}

export function createNetworkStats({ baseUrl, readContext, now = () => performance.now(), capacity = 120 }) {
  let since = 0;
  let enabled = true;
  let generation = 0;
  let contextKey = '';
  let totals;
  const rows = new Map();
  const events = [];
  const pending = new Set();
  function clear() {
    since = now();
    generation++;
    totals = { resources: 0, transferBytes: 0, fetchStarts: 0, fetchFailures: 0, hiddenFetchStarts: 0, cacheLike: 0 };
    rows.clear();
    events.length = 0;
    pending.clear();
    contextKey = '';
  }
  clear();
  since = 0;
  function event(kind, fields = {}) {
    events.push({ atMs: Math.round(now()), kind, ...readContext(), ...fields });
    if (events.length > capacity) events.shift();
  }
  function row(path) {
    const key = rows.has(path) || rows.size < 60 ? path : '[other paths]';
    if (!rows.has(key)) rows.set(key, { path: key, resources: 0, transferBytes: 0, durationMs: 0, fetchStarts: 0, fetchFailures: 0, cacheLike: 0 });
    return rows.get(key);
  }
  function contextChanged() {
    if (!enabled) return;
    const key = JSON.stringify(readContext());
    if (key !== contextKey) {
      contextKey = key;
      event('context');
    }
  }
  return {
    contextChanged,
    reset() { clear(); contextChanged(); },
    setEnabled(value) {
      enabled = !!value;
      generation++;
      pending.clear();
      event(enabled ? 'capture-resumed' : 'capture-paused');
    },
    beginFetch(url, method = 'GET') {
      const path = diagnosticPath(url, baseUrl);
      if (!enabled || !path) return () => {};
      const token = Symbol();
      const epoch = generation;
      const start = now();
      const startedVisible = readContext().visible;
      pending.add(token);
      totals.fetchStarts++;
      row(path).fetchStarts++;
      if (!startedVisible) totals.hiddenFetchStarts++;
      return (status, failed = false) => {
        pending.delete(token);
        if (!enabled || epoch !== generation) return;
        if (failed || status >= 400) {
          totals.fetchFailures++;
          row(path).fetchFailures++;
        }
        event('fetch', { path, method, status, headersMs: Math.round(now() - start), startedVisible, failed });
      };
    },
    resource(entry) {
      if (!enabled || entry.startTime < since) return;
      const path = diagnosticPath(entry.name, baseUrl);
      if (!path) return;
      const bytes = Math.max(0, Number(entry.transferSize) || 0);
      const sameOrigin = new URL(entry.name, baseUrl).origin === new URL(baseUrl).origin;
      // Cached bodies can retain encodedBodySize; only transferSize counts toward network bytes.
      const cacheLike = sameOrigin && entry.encodedBodySize > 0
        && (bytes === 0 || bytes < entry.encodedBodySize);
      const target = row(path);
      target.resources++;
      target.transferBytes += bytes;
      target.durationMs += Math.max(0, entry.duration || 0);
      target.cacheLike += Number(cacheLike);
      totals.resources++;
      totals.transferBytes += bytes;
      totals.cacheLike += Number(cacheLike);
      event('resource', { path, transferBytes: bytes, durationMs: Math.round(entry.duration || 0), cacheLike });
    },
    snapshot() {
      const elapsedMs = Math.max(0, now() - since);
      return {
        enabled, elapsedMs: Math.round(elapsedMs), context: readContext(),
        totals: { ...totals, inFlight: pending.size },
        rows: [...rows.values()].map(value => ({ ...value })).sort((a, b) => b.transferBytes - a.transferBytes),
        events: events.map(value => ({ ...value })),
        limits: { paths: 61, events: capacity },
        note: 'Browser Resource Timing transferSize estimates, not exact wire bytes. Cache-like is an estimate; fetch status 200 may represent revalidated data. Open SSE/WS, worker-internal traffic and TCP/TLS overhead are excluded. No bodies, headers, query values or conversation IDs are recorded.',
      };
    },
  };
}

export function installNetworkDiagnostics(readContext) {
  const stats = createNetworkStats({ baseUrl: location.href, readContext });
  const fetchBeforeDiagnostics = window.fetch.bind(window);
  window.fetch = async (input, init) => {
    const finish = stats.beginFetch(typeof input === 'string' || input instanceof URL ? String(input) : input.url, init?.method || input?.method || 'GET');
    try {
      const response = await fetchBeforeDiagnostics(input, init);
      finish(response.status);
      return response;
    } catch (error) {
      finish(0, true);
      throw error;
    }
  };
  if (typeof PerformanceObserver === 'function') {
    new PerformanceObserver(list => list.getEntries().forEach(entry => stats.resource(entry)))
      .observe({ type: 'resource', buffered: true });
  }
  for (const entry of performance.getEntriesByType('navigation')) stats.resource(entry);
  for (const type of ['visibilitychange', 'twin-console-visibilitychange', 'hashchange']) {
    (type === 'hashchange' ? window : document).addEventListener(type, stats.contextChanged);
  }
  stats.contextChanged();
  return stats;
}

function bytes(value) {
  return value < 1024 ? `${value} B` : value < 1024 * 1024 ? `${(value / 1024).toFixed(1)} KiB` : `${(value / 1024 / 1024).toFixed(2)} MiB`;
}

export function openNetworkDiagnostics(stats) {
  const summary = h('div', { class: 'network-diag-summary', 'aria-live': 'polite' });
  const table = h('tbody');
  const log = h('textarea', { class: 'network-diag-log', readonly: true, 'aria-label': 'Network diagnostic JSON' });
  const feedback = h('span', { class: 'small muted', role: 'status' });
  let lastLog = '';
  function render() {
    const data = stats.snapshot();
    const minutes = Math.max(data.elapsedMs / 60000, 1 / 60);
    summary.textContent = [
      data.context.mode, data.context.visible ? 'visible' : 'hidden',
      `build ${window.__twinStaticBase || 'unversioned'}`,
      `${(data.elapsedMs / 1000).toFixed(0)}s`,
      `${data.totals.fetchStarts} fetch starts (${(data.totals.fetchStarts / minutes).toFixed(1)}/min)`,
      `${bytes(data.totals.transferBytes)} browser transfer (${bytes(Math.round(data.totals.transferBytes / minutes))}/min)`,
      `${data.totals.cacheLike} cache-like`, `${data.totals.hiddenFetchStarts} fetch starts while hidden`,
      `${data.totals.inFlight} in flight`, `${data.totals.fetchFailures} failures`,
    ].join(' · ');
    table.replaceChildren(...data.rows.slice(0, 15).map(item => h('tr', {},
      h('td', { class: 'mono' }, item.path),
      h('td', {}, item.fetchStarts), h('td', {}, item.resources),
      h('td', {}, bytes(item.transferBytes)), h('td', {}, item.cacheLike),
      h('td', {}, item.resources ? `${Math.round(item.durationMs / item.resources)} ms` : 'n/a'))));
    const json = JSON.stringify(data, null, 2);
    if (json !== lastLog && document.activeElement !== log) {
      log.value = json;
      lastLog = json;
    }
  }
  const controls = h('div', { class: 'network-diag-controls' },
    h('label', {}, h('input', {
      type: 'checkbox', checked: stats.snapshot().enabled,
      onchange: event => { stats.setEnabled(event.target.checked); render(); },
    }), 'Capture'),
    h('button', { type: 'button', class: 'ghost', onclick: () => { stats.reset(); render(); } }, 'Reset window'),
    h('button', { type: 'button', class: 'ghost', onclick: render }, 'Refresh'),
    h('button', { type: 'button', class: 'ghost', onclick: async () => {
      log.value = JSON.stringify(stats.snapshot(), null, 2);
      try {
        if (!navigator.clipboard?.writeText) throw new Error('Clipboard is unavailable');
        await navigator.clipboard.writeText(log.value);
        feedback.textContent = 'Copied';
      } catch (error) {
        log.focus();
        log.select();
        feedback.textContent = `Copy unavailable (${error.message}); select and copy the JSON below.`;
      }
    } }, 'Copy JSON'),
    feedback);
  render();
  const timer = setInterval(() => { if (stats.snapshot().context.visible) render(); }, 1000);
  openModal({
    title: 'Network diagnostics',
    subtitle: 'Temporary, local-only measurement. No reporting requests are sent.',
    width: 'min(1040px, calc(100vw - 24px))',
    bodyNode: h('div', { class: 'network-diag' }, controls, summary,
      h('div', { class: 'small muted' }, stats.snapshot().note),
      h('div', { class: 'network-diag-table' }, h('table', { class: 'data-table' },
        h('thead', {}, h('tr', {}, ...['Path', 'Fetch starts', 'Completed resources', 'Transfer estimate', 'Cache-like', 'Mean complete time'].map(text => h('th', {}, text)))), table)),
      h('details', {}, h('summary', {}, 'Recent events / JSON'), log)),
    onClose: () => clearInterval(timer),
  });
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { LOCAL_TIMESTAMP_FORMATTER } from './local-timestamp.js';

export const PRESENCE_TOAST_HTML = '<div class="presence-toast" data-presence-toast role="status" aria-live="polite" aria-atomic="true"></div>';

/** Shared by owner list controls and owner/admin detail history. */
export const PRESENCE_PANEL_SCRIPT = `
(() => {
const toast = document.querySelector('[data-presence-toast]');
let toastTimer;
function showToast(message, isError = false) {
  clearTimeout(toastTimer);
  toast.textContent = message;
  toast.setAttribute('data-kind', isError ? 'error' : 'success');
  toast.setAttribute('data-visible', 'true');
  toastTimer = setTimeout(() => toast.setAttribute('data-visible', 'false'), isError ? 8000 : 3200);
}
document.querySelectorAll('[data-presence-panel]').forEach(panel => {
  const toggle = panel.dataset.canEdit === 'true' ? panel.querySelector('[data-presence-toggle]') : null;
  const bell = panel.querySelector('[data-presence-bell]');
  const saveStatus = panel.querySelector('[data-presence-save-status]');
  const disabledHint = panel.querySelector('[data-presence-disabled]');
  const list = panel.querySelector('[data-presence-events]');
  const historyStatus = panel.querySelector('[data-presence-history-status]');
  const more = panel.querySelector('[data-presence-more]');
  const availability = document.querySelector('[data-presence-availability]');
  const availabilityButton = availability?.querySelector('button');
  const availabilityRevision = availability?.querySelector('[name="revision"]');
  const preferenceUrl = panel.dataset.preferenceUrl;
  const historyUrl = panel.dataset.historyUrl;
  let saved = toggle?.checked;
  let revision = panel.dataset.revision;
  let adminEnabled = panel.dataset.adminEnabled === 'true';
  let saving = false;
  let loading = false;
  let cursor;
  let finished = false;
  const seen = new Set();
  const cursors = new Set();
  availability?.addEventListener('submit', event => {
    if (availabilityButton?.disabled) event.preventDefault();
  });
  ${LOCAL_TIMESTAMP_FORMATTER}
  function applyPreference(data) {
    if (typeof data.enabled !== 'boolean' || typeof data.adminEnabled !== 'boolean'
      || typeof data.revision !== 'string') throw new Error('Invalid settings response.');
    saved = data.enabled;
    adminEnabled = data.adminEnabled;
    revision = data.revision;
    if (availabilityRevision) availabilityRevision.value = revision;
    if (availabilityButton) availabilityButton.disabled = false;
    toggle.checked = saved;
    toggle.disabled = !adminEnabled;
    disabledHint.hidden = adminEnabled;
    updateBell();
  }
  function updateBell() {
    if (!bell || !toggle) return;
    bell.title = !adminEnabled ? 'Disabled by administrator. Your preference is unchanged.'
      : 'Online/offline notifications: ' + (saved ? 'on. Click to turn off.' : 'off. Click to turn on.')
        + ' Add this bot to your personal chat to receive notifications.';
  }
  updateBell();
  async function json(url, options) {
    const response = await fetch(url, { credentials: 'same-origin', ...options,
      headers: { Accept: 'application/json', ...options?.headers } });
    const data = await response.json();
    if (!response.ok) throw new Error(data.message || 'Request failed (HTTP ' + response.status + ').');
    return data;
  }
  toggle?.addEventListener('change', async () => {
    if (saving || !adminEnabled) { toggle.checked = saved; return; }
    const requested = toggle.checked;
    toggle.checked = saved;
    saving = true;
    bell?.classList.remove('presence-animate');
    bell?.setAttribute('aria-busy', 'true');
    if (availabilityButton) availabilityButton.disabled = true;
    toggle.disabled = true;
    saveStatus.textContent = '';
    try {
      applyPreference(await json(preferenceUrl, {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ enabled: requested, revision })
      }));
      bell?.classList.add('presence-animate');
      showToast(panel.dataset.botName + ' · ' + (saved ? 'Notifications on.' : 'Notifications off.'));
    } catch (error) {
      toggle.checked = saved;
      try {
        applyPreference(await json(preferenceUrl));
        saveStatus.textContent = error.message;
      } catch {
        adminEnabled = false;
        toggle.disabled = true;
        saveStatus.textContent = 'Could not confirm settings. Reload this page.';
      }
      showToast(panel.dataset.botName + ' · ' + saveStatus.textContent, true);
    } finally {
      saving = false;
      toggle.disabled = !adminEnabled;
      bell?.removeAttribute('aria-busy');
    }
  });
  async function loadHistory() {
    if (loading || finished) return;
    loading = true;
    more.disabled = true;
    historyStatus.textContent = 'Loading…';
    try {
      const url = historyUrl + '?limit=25' + (cursor ? '&cursor=' + encodeURIComponent(cursor) : '');
      const data = await json(url);
      if (!Array.isArray(data.events) || (data.cursor !== undefined && typeof data.cursor !== 'string')) {
        throw new Error('Invalid history response.');
      }
      if (data.cursor && (data.cursor === cursor || cursors.has(data.cursor))) {
        throw new Error('History changed. Reload this page.');
      }
      for (const event of data.events) {
        if (typeof event.id !== 'string' || !['online', 'offline'].includes(event.state)
          || !Number.isFinite(event.confirmedAt) || !Number.isFinite(new Date(event.confirmedAt).getTime())) {
          throw new Error('Invalid history record.');
        }
      }
      for (const event of data.events) {
        if (seen.has(event.id)) continue;
        seen.add(event.id);
        const row = document.createElement('li');
        const status = document.createElement('span');
        status.className = 'badge ' + event.state;
        status.textContent = event.state === 'online' ? 'Online' : 'Offline';
        const time = document.createElement('time');
        time.dateTime = new Date(event.confirmedAt).toISOString();
        time.textContent = format(event.confirmedAt);
        row.append(status, time);
        list.append(row);
      }
      cursor = data.cursor || undefined;
      if (cursor) cursors.add(cursor);
      finished = !cursor;
      historyStatus.textContent = seen.size ? '' : 'No online/offline records yet.';
      more.hidden = finished;
      more.textContent = 'Load more';
    } catch (error) {
      historyStatus.textContent = 'Could not load history. ' + error.message;
      more.hidden = false;
      more.textContent = 'Retry';
    } finally {
      loading = false;
      more.disabled = false;
    }
  }
  if (more && historyUrl) {
    more.addEventListener('click', loadHistory);
    loadHistory();
  }
});
})();
`;

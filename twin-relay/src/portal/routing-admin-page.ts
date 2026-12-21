// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PortalSession } from './auth.js';
import { csrfInput } from './csrf.js';
import { shell, esc, renderAdminTabs } from './pages.js';
import type { RoutingInstance, RoutingSettings } from './routing-store.js';

export interface RouteDisplay {
  key: string;
  userOid?: string;
  userUpn?: string;
  displayName?: string;
  instanceId: string;
  revision: string;
  createdAt?: string;
  source?: string;
  isAdmin?: boolean;
  bypassed?: boolean;
}

export interface BypassDisplay {
  key: string;
  userOid?: string;
  userUpn?: string;
  displayName?: string;
  revision: string;
  createdAt?: string;
  source?: string;
  isAdmin?: boolean;
  bypassed?: boolean;
}

export interface RoutingPageData {
  instanceId: string;
  settings: RoutingSettings | null;
  instances: RoutingInstance[];
  routes: RouteDisplay[];
  bypass: BypassDisplay[];
  filters: { q: string; instanceId: string };
  pagination: { page: number; total: number; totalPages: number };
  bypassPagination: { page: number; total: number; totalPages: number };
  currentUserOid: string;
  saved?: boolean;
}

const base = '/portal/admin/routing';

function instanceOptions(instances: RoutingInstance[], selected: string, placeholder: string): string {
  return `<option value="">${esc(placeholder)}</option>${instances.map(instance =>
    `<option value="${esc(instance.instanceId)}"${instance.instanceId === selected ? ' selected' : ''}>Instance ${esc(instance.instanceId)}</option>`).join('')}
    ${selected && !instances.some(instance => instance.instanceId === selected)
      ? `<option selected value="${esc(selected)}">Instance ${esc(selected)} (unavailable)</option>` : ''}`;
}

export function renderRoutingAdminPage(session: PortalSession, data: RoutingPageData, showNetwork?: boolean): string {
  const { settings, instances, filters, pagination, bypassPagination } = data;
  const defaultInstanceId = settings && instances.some(instance => instance.instanceId === settings.defaultInstanceId)
    ? settings.defaultInstanceId : '';
  const testInstance = instances.find(instance => instance.instanceId === data.instanceId);
  const testUrl = testInstance ? new URL('/portal?forceRouting=true', testInstance.baseUrl).href : null;
  const instanceUrls = JSON.stringify(Object.fromEntries(instances.map(instance => [instance.instanceId,
    new URL('/portal?forceRouting=true', instance.baseUrl).href]))).replace(/</g, '\\u003c');
  const pageUrl = (page: number, bypassPage: number) => esc(`${base}?${new URLSearchParams({
    q: filters.q, instanceId: filters.instanceId, page: String(page), bypassPage: String(bypassPage),
  })}`);
  const pager = (kind: 'routes' | 'bypass', paging: typeof pagination) => {
    const link = (page: number) => kind === 'routes' ? pageUrl(page, bypassPagination.page) : pageUrl(pagination.page, page);
    return `<nav class="list-pager" aria-label="${kind === 'routes' ? 'User routes' : 'Bypass'} pages"><span>${paging.total} user${paging.total === 1 ? '' : 's'} · Page ${paging.page} of ${paging.totalPages}</span>
      <span class="pager-links">${paging.page > 1 ? `<a href="${link(paging.page - 1)}">← Previous</a>` : ''}${paging.page < paging.totalPages ? `<a href="${link(paging.page + 1)}">Next →</a>` : ''}</span></nav>`;
  };
  const identity = (user: RouteDisplay | BypassDisplay) => `<div class="cell-title">${esc(user.displayName || user.userUpn || 'Name unavailable')}</div>${user.displayName && user.userUpn ? `<div class="cell-sub">${esc(user.userUpn)}</div>` : ''}`;
  return shell('Routing settings', session, `
    ${renderAdminTabs('routing')}
    <div id="routing-page">
      <section class="card" aria-labelledby="routing-settings-title">
      <div class="routing-heading"><h2 id="routing-settings-title">Routing settings</h2><span class="muted">Current instance ${esc(data.instanceId)}</span></div>
      ${settings ? `<form id="routing-settings" class="routing-bar" method="POST" action="${base}/settings">
        ${csrfInput(session.csrfToken)}
        <input type="hidden" name="revision" value="${esc(settings.revision)}">
        <label>Routing<select name="enabled"><option value="true"${settings.enabled ? ' selected' : ''}>Enabled</option><option value="false"${settings.enabled ? '' : ' selected'}>Disabled</option></select></label>
        <label>Default for new users<select name="defaultInstanceId" required>${instanceOptions(instances, settings.defaultInstanceId, 'Choose an instance')}</select></label>
        <button type="submit" class="btn-neutral">Save settings</button>
        <span id="routing-settings-result" role="status"></span>
      </form>` : '<p class="flash info">Routing is not available yet. You can still use admin tools on this instance.</p>'}
      <div class="routing-bar routing-test-row">
        <label>Open instance<select id="routing-test-instance">${instanceOptions(instances, testInstance?.instanceId ?? '', 'Choose an instance')}</select></label>
        <a id="routing-test-link" class="btn btn-neutral" target="_blank" rel="noopener noreferrer"${testUrl ? ` href="${esc(testUrl)}"` : ' aria-disabled="true"'}>Test routing</a>
      </div>
      </section>
      <section class="card" aria-labelledby="routing-users-title">
        <div class="routing-heading">
          <h2 id="routing-users-title">User routes <span class="routing-count">${pagination.total}</span></h2>
          <button id="routing-add" type="button" class="btn" aria-haspopup="dialog"${settings ? '' : ' disabled'}>Add route</button>
        </div>
        <form id="routing-filters" class="routing-bar routing-filters" method="GET" action="${base}">
          <label class="routing-search">Name or email<input type="search" name="q" value="${esc(filters.q)}" placeholder="Search users"></label>
          <label>Route instance<select name="instanceId">${instanceOptions(instances, filters.instanceId, 'All instances')}</select></label>
          <button type="submit" class="btn-neutral">Search</button>
          ${filters.q || filters.instanceId ? `<a href="${base}">Clear</a>` : ''}
        </form>
        ${data.saved ? '<p class="routing-success" role="status">Changes applied.</p>' : ''}
        <div class="table-scroll" role="region" aria-label="User routes" tabindex="0">
          <table class="dense-admin" aria-labelledby="routing-users-title"><thead><tr><th scope="col">Name / email</th><th scope="col">Destination</th><th scope="col" class="col-actions">Actions</th></tr></thead><tbody>
            ${data.routes.map(rule => `<tr>
              <td>${identity(rule)}</td>
              <td class="nowrap">Instance ${esc(rule.instanceId)}</td>
              <td class="col-actions"><button type="button" class="btn-neutral routing-edit" data-key="${esc(rule.key)}" aria-label="Edit route for ${esc(rule.displayName || rule.userUpn || 'user')}" aria-haspopup="dialog"${settings ? '' : ' disabled'}>Edit</button>
                <button type="button" class="btn-neutral routing-delete" data-key="${esc(rule.key)}" data-revision="${esc(rule.revision)}"
                  data-email="${esc(rule.userUpn || rule.displayName || 'this user')}" aria-label="Delete route for ${esc(rule.userUpn || rule.displayName || 'user')}" aria-haspopup="dialog"${settings ? '' : ' disabled'}>Delete</button></td>
            </tr>`).join('') || '<tr><td colspan="3" class="routing-empty">No matching routes. Use Add route to configure someone.</td></tr>'}
          </tbody></table>
        </div>
        ${pager('routes', pagination)}
      </section>
      <section class="card" aria-labelledby="routing-bypass-title">
        <div class="routing-heading">
          <h2 id="routing-bypass-title">Bypass <span class="routing-count">${bypassPagination.total}</span></h2>
          <button id="routing-add-bypass" type="button" class="btn" aria-haspopup="dialog"${settings ? '' : ' disabled'}>Add bypass</button>
        </div>
        <p class="help">Admins bypass routing automatically. Test routing also applies routing to admins and bypass-listed users.</p>
        <div class="table-scroll" role="region" aria-label="Bypass" tabindex="0">
          <table class="dense-admin" aria-labelledby="routing-bypass-title"><thead><tr><th scope="col">Name / email</th><th scope="col" class="col-actions">Actions</th></tr></thead><tbody>
            ${data.bypass.map(user => `<tr><td>${identity(user)}</td><td class="col-actions"><button type="button" class="btn-neutral routing-remove"
              data-key="${esc(user.key)}" data-revision="${esc(user.revision)}" data-email="${esc(user.userUpn || user.displayName || 'this user')}"
              aria-label="Remove bypass for ${esc(user.userUpn || user.displayName || 'user')}" aria-haspopup="dialog"${settings ? '' : ' disabled'}>Remove</button></td></tr>`).join('') ||
              '<tr><td colspan="2" class="routing-empty">No matching bypass entries. Use Add bypass to add someone.</td></tr>'}
          </tbody></table>
        </div>
        ${pager('bypass', bypassPagination)}
      </section>
      <dialog id="routing-dialog" aria-labelledby="routing-dialog-title">
        <div class="routing-heading"><h2 id="routing-dialog-title">Add route</h2></div>
        <p id="routing-dialog-error" class="routing-error" role="alert"></p>
        <button id="routing-edit-existing" class="btn-neutral" type="button" hidden>Edit existing</button>
        <form id="routing-rule-form">
          <fieldset id="routing-fields">
          <input id="routing-user-oid" type="hidden">
          <label for="routing-name">Display name</label>
          <input id="routing-name" name="displayName" type="text" autocomplete="off" required>
          <label for="routing-email">Sign-in email (UPN)</label>
          <input id="routing-email" name="userUpn" type="email" autocomplete="off" required>
          <details id="routing-picker">
          <summary>Find existing user <span class="muted">(optional)</span></summary>
          <label for="routing-user-search">Name or email</label>
          <input id="routing-user-search" type="search" placeholder="Name or email" autocomplete="off">
          <p id="routing-search-status" class="help" role="status" aria-live="polite"></p>
          <ul id="routing-results" aria-label="Matching users"></ul>
          <nav id="routing-user-pages" class="list-pager" aria-label="User search pages" hidden>
            <button id="routing-users-prev" class="btn-neutral btn-sm" type="button">Previous</button>
            <span id="routing-users-page"></span><button id="routing-users-next" class="btn-neutral btn-sm" type="button">Next</button>
          </nav>
          </details>
          <div id="routing-destination">
            <label for="routing-target">Destination</label>
            <select id="routing-target">${instanceOptions(instances, defaultInstanceId, 'Choose an instance')}</select>
          </div>
          </fieldset>
          <p id="routing-confirmation" class="help">Applies to subsequent portal requests.</p>
          <div class="routing-dialog-actions"><button id="routing-save" type="submit">Save</button><button id="routing-cancel" type="button" class="btn-neutral">Cancel</button></div>
        </form>
      </dialog>
    </div>
    <style>
      #routing-page { max-width:960px; }
      #routing-page .routing-heading { display:flex; align-items:center; justify-content:space-between; gap:12px; margin-bottom:14px; }
      #routing-page h2 { margin:0; }
      #routing-page .routing-heading > .muted { font-size:12px; }
      #routing-page .routing-bar { display:flex; align-items:end; gap:12px; flex-wrap:wrap; }
      #routing-page #routing-settings { margin-bottom:14px; }
      #routing-page .routing-test-row { justify-content:space-between; }
      #routing-page .routing-test-row label { min-width:160px; }
      #routing-page label { margin:0; font-size:12px; }
      #routing-page select, #routing-page input[type=search] { display:block; box-sizing:border-box; width:100%; min-height:var(--ctl-h,38px); margin-top:5px; padding:6px 10px; border:1px solid var(--edge,#d0d7de); border-radius:var(--ctl-r,9px); background:var(--paper,#fff); color:var(--text,#1f2328); font:inherit; font-size:14px; }
      #routing-page select:focus-visible { outline:2px solid var(--blue,#0969da); outline-offset:2px; }
      #routing-page button:disabled { opacity:.55; cursor:not-allowed; }
      #routing-page .routing-filters { margin-bottom:14px; }
      #routing-page fieldset { border:0; padding:0; margin:0; min-width:0; }
      #routing-page input[type=text], #routing-page input[type=email] { display:block; box-sizing:border-box; width:100%; min-height:var(--ctl-h,38px); margin-top:5px; padding:6px 10px; border:1px solid var(--edge,#d0d7de); border-radius:var(--ctl-r,9px); font:inherit; font-size:14px; }
      #routing-page :is(input, button, summary, a):focus-visible { outline:2px solid #0969da; outline-offset:2px; }
      #routing-page details { margin-top:14px; }
      #routing-page summary { cursor:pointer; font-size:13px; }
      #routing-page .routing-search { flex:1 1 210px; }
      #routing-page .routing-count { color:#57606a; background:#eaeef2; border-radius:12px; padding:2px 7px; font-size:12px; margin-left:5px; }
      #routing-page .routing-delete { margin-left:6px; color:#cf222e; }
      #routing-page .routing-empty { padding:24px 12px; color:#57606a; }
      #routing-page td:first-child { overflow-wrap:anywhere; }
      #routing-page .routing-success, #routing-page #routing-settings-result { font-size:13px; color:#1a7f37; }
      #routing-page .routing-error, #routing-page #routing-settings-result.routing-error { color:#cf222e; font-size:13px; }
      #routing-page dialog { width:min(440px, calc(100vw - 64px)); max-height:80vh; overflow:auto; padding:20px; border:1px solid #d0d7de; border-radius:8px; color:#1f2328; box-shadow:0 16px 48px #1f232833; }
      #routing-page dialog::backdrop { background:#1f232866; }
      #routing-page dialog label { display:block; margin-top:14px; }
      #routing-page .routing-dialog-actions { display:flex; gap:8px; margin-top:20px; }
      #routing-page #routing-results { list-style:none; padding:0; margin:8px 0; max-height:240px; overflow:auto; }
      #routing-page #routing-results button { display:block; text-align:left; width:100%; padding:10px; background:#fff; color:#1f2328; border:1px solid #d0d7de; margin-bottom:5px; }
      #routing-page #routing-results button:hover { background:#f6f8fa; }
      #routing-page #routing-results small { display:block; margin-top:3px; color:#57606a; overflow-wrap:anywhere; }
      #routing-page [hidden] { display:none !important; }
      @media(max-width:600px) {
        #routing-page .routing-bar { align-items:stretch; flex-direction:column; gap:10px; }
        #routing-page .routing-search { flex:auto; }
        #routing-page .routing-heading { flex-wrap:wrap; }
        #routing-page th, #routing-page td { padding:8px; }
      }
    </style>
    <script>
    (() => {
      // Keep routing failures in the dialog, not the shell's mismatch-navigation handler.
      const routingFetch = window.fetch.bind(window);
      const root = document.getElementById('routing-page');
      const get = id => document.getElementById('routing-' + id);
      const dialog = get('dialog'), picker = get('picker'), form = get('rule-form');
      const error = get('dialog-error'), target = get('target'), fields = get('fields');
      const instanceUrls = ${instanceUrls};
      let defaultInstanceId = ${JSON.stringify(defaultInstanceId)};
      const isRemoval = kind => kind === 'remove' || kind === 'delete';
      get('test-instance').addEventListener('change', event => {
        const url = instanceUrls[event.target.value];
        const link = get('test-link');
        if (url) { link.href = url; link.removeAttribute('aria-disabled'); }
        else { link.removeAttribute('href'); link.setAttribute('aria-disabled', 'true'); }
      });
      let selected = null, opener = null, requestId = 0, timer, searchPage = 1, saving = false, operation = 'route', existingKey = '', existingUpn = '';
      async function json(url, options = {}) {
        const response = await routingFetch(url, { ...options, credentials:'same-origin', redirect:'error',
          headers:{ Accept:'application/json', ...options.headers } });
        let body;
        try { body = await response.json(); } catch { throw new Error('Could not read the response. Please try again.'); }
        if (!response.ok || body.ok === false) {
          const failure = new Error(body.message || body.error || (response.status === 409 ? 'This entry already exists or was changed. Please try again.' : 'Could not save. Please try again.'));
          failure.status = response.status;
          failure.body = body;
          throw failure;
        }
        return body;
      }
      function reload() {
        const query = new URLSearchParams(new FormData(get('filters')));
        query.set('page', '${pagination.page}');
        query.set('bypassPage', '${bypassPagination.page}');
        query.set('saved', '1');
        window.location.assign('${base}?' + query);
      }
      function fillIdentity(user) {
        get('name').value = user.displayName || '';
        get('email').value = user.userUpn || '';
        get('user-oid').value = user.userOid || '';
      }
      function selectUser(user) {
        ++requestId;
        clearTimeout(timer);
        fillIdentity(user);
        picker.open = false;
        get('results').replaceChildren();
        get('name').focus();
      }
      async function search(page = 1) {
        const id = ++requestId;
        searchPage = page;
        get('results').replaceChildren();
        get('user-pages').hidden = true;
        get('search-status').textContent = 'Searching…';
        error.textContent = '';
        try {
          const result = await json('${base}/users?' + new URLSearchParams({q:get('user-search').value, page:String(page)}));
          if (id !== requestId || !dialog.open) return;
          get('search-status').textContent = result.total ? result.total + ' users found. Select a user.' : 'No matching users on this instance.';
          for (const rule of result.users) {
            const li = document.createElement('li'), button = document.createElement('button');
            button.type = 'button';
            button.textContent = rule.displayName || rule.userUpn || 'Name unavailable';
            if (rule.displayName && rule.userUpn) {
              const email = document.createElement('small');
              email.textContent = rule.userUpn;
              button.append(email);
            }
            button.addEventListener('click', () => selectUser(rule));
            li.append(button);
            get('results').append(li);
          }
          searchPage = result.page;
          get('user-pages').hidden = result.totalPages <= 1;
          get('users-page').textContent = 'Page ' + result.page + ' of ' + result.totalPages;
          get('users-prev').disabled = result.page <= 1;
          get('users-next').disabled = result.page >= result.totalPages;
        } catch (e) {
          if (id !== requestId || !dialog.open) return;
          get('search-status').textContent = '';
          error.textContent = e.message;
        }
      }
      function open(button, kind) {
        ++requestId;
        clearTimeout(timer);
        opener = button;
        operation = kind;
        selected = null;
        existingKey = '';
        existingUpn = '';
        form.reset();
        fields.hidden = isRemoval(kind);
        fields.disabled = isRemoval(kind);
        picker.hidden = false;
        picker.open = false;
        get('email').readOnly = false;
        get('user-oid').value = '';
        get('results').replaceChildren();
        get('search-status').textContent = '';
        get('user-pages').hidden = true;
        get('edit-existing').hidden = true;
        error.textContent = '';
        target.value = defaultInstanceId;
        if (kind === 'route' && !defaultInstanceId) error.textContent = 'The default instance is unavailable. Choose a destination.';
        get('destination').hidden = kind !== 'route';
        target.disabled = kind !== 'route';
        target.required = kind === 'route';
        get('save').disabled = false;
        get('save').textContent = kind === 'delete' ? 'Delete' : kind === 'remove' ? 'Remove' : 'Save';
        get('dialog-title').textContent = kind === 'delete' ? 'Delete route' : kind === 'remove' ? 'Remove bypass' : kind === 'bypass' ? 'Add bypass' : 'Add route';
        get('confirmation').textContent = 'Applies to subsequent portal requests.';
        dialog.showModal();
        (isRemoval(kind) ? get('cancel') : get('name')).focus();
      }
      async function loadRoute(key, userUpn) {
        const id = ++requestId;
        fields.disabled = true;
        get('save').disabled = true;
        error.textContent = 'Loading route…';
        try {
          const route = await json('${base}/route?' + new URLSearchParams(key ? {key} : {userUpn}));
          if (id !== requestId || !dialog.open) return;
          selected = route;
          fillIdentity(route);
          get('dialog-title').textContent = 'Edit route';
          get('email').readOnly = true;
          picker.hidden = true;
          if (!Array.from(target.options).some(option => option.value === route.instanceId)) {
            target.add(new Option('Instance ' + route.instanceId + ' (unavailable)', route.instanceId));
          }
          target.value = route.instanceId;
          error.textContent = '';
          get('edit-existing').hidden = true;
          fields.disabled = false;
          get('save').disabled = false;
          target.focus();
        } catch (e) { if (id === requestId && dialog.open) error.textContent = e.message; }
      }
      get('add').addEventListener('click', event => open(event.currentTarget, 'route'));
      get('add-bypass').addEventListener('click', event => open(event.currentTarget, 'bypass'));
      root.querySelectorAll('.routing-edit').forEach(button => button.addEventListener('click', () => {
        open(button, 'route');
        loadRoute(button.dataset.key);
      }));
      root.querySelectorAll('.routing-remove').forEach(button => button.addEventListener('click', () => {
        open(button, 'remove');
        selected = {key:button.dataset.key, revision:button.dataset.revision};
        get('confirmation').textContent = 'Remove bypass for ' + button.dataset.email + '?';
      }));
      root.querySelectorAll('.routing-delete').forEach(button => button.addEventListener('click', () => {
        open(button, 'delete');
        selected = {key:button.dataset.key, revision:button.dataset.revision};
        get('confirmation').textContent = 'Delete route for ' + button.dataset.email + '? Next routed visit will use the default instance.';
      }));
      get('edit-existing').addEventListener('click', () => loadRoute(existingKey, existingUpn));
      get('email').addEventListener('input', () => { get('user-oid').value = ''; });
      get('user-search').addEventListener('input', () => {
        clearTimeout(timer);
        ++requestId;
        get('results').replaceChildren();
        get('user-pages').hidden = true;
        get('search-status').textContent = 'Searching…';
        timer = setTimeout(() => search(), 200);
      });
      get('users-prev').addEventListener('click', () => search(searchPage - 1));
      get('users-next').addEventListener('click', () => search(searchPage + 1));
      get('cancel').addEventListener('click', () => { if (!saving) dialog.close(); });
      dialog.addEventListener('cancel', event => { if (saving) event.preventDefault(); });
      dialog.addEventListener('keydown', event => {
        if (event.key === 'Escape') {
          event.preventDefault();
          if (!saving) dialog.close();
        }
      });
      dialog.addEventListener('close', () => { ++requestId; clearTimeout(timer); opener?.focus(); });
      form.addEventListener('submit', async event => {
        event.preventDefault();
        if (saving || get('save').disabled || !form.reportValidity()) return;
        const body = isRemoval(operation) ? {key:selected.key, revision:selected.revision} :
          {userUpn:get('email').value.trim(), displayName:get('name').value.trim()};
        if (!isRemoval(operation) && get('user-oid').value) body.userOid = get('user-oid').value;
        if (operation === 'route') {
          body.instanceId = target.value;
          if (selected) { body.key = selected.key; body.revision = selected.revision; }
        }
        saving = true;
        ++requestId;
        clearTimeout(timer);
        error.textContent = '';
        get('edit-existing').hidden = true;
        get('save').disabled = true;
        get('save').textContent = 'Saving…';
        fields.disabled = true;
        try {
          const endpoint = operation === 'delete' ? 'route/delete' : operation === 'remove' ? 'bypass/remove' : operation;
          await json('${base}/' + endpoint, {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(body)});
          reload();
        } catch (e) {
          error.textContent = e.message;
          if (operation === 'route' && !selected && e.status === 409) {
            error.textContent = e.body.code === 'ROUTE_EXISTS' || e.body.route || e.body.existing ? 'A route already exists for this user.' : e.message;
            existingKey = e.body.route?.key || e.body.existing?.key || e.body.existingKey || '';
            existingUpn = body.userUpn.toLowerCase();
            get('edit-existing').hidden = !existingKey && !existingUpn;
          }
        } finally {
          saving = false;
          get('save').disabled = false;
          get('save').textContent = operation === 'delete' ? 'Delete' : operation === 'remove' ? 'Remove' : 'Save';
          fields.disabled = isRemoval(operation);
        }
      });
      get('settings')?.addEventListener('submit', async event => {
        event.preventDefault();
        const settingsForm = event.currentTarget, button = settingsForm.querySelector('button');
        const result = get('settings-result'), fields = new FormData(settingsForm);
        button.disabled = true;
        result.className = '';
        result.textContent = 'Saving…';
        try {
          const response = await json('${base}/settings', {method:'POST', headers:{'Content-Type':'application/json'},
            body:JSON.stringify({enabled:fields.get('enabled') === 'true', defaultInstanceId:fields.get('defaultInstanceId'), revision:fields.get('revision')})});
          settingsForm.elements.revision.value = response.settings.revision;
          defaultInstanceId = instanceUrls[response.settings.defaultInstanceId] ? response.settings.defaultInstanceId : '';
          result.textContent = 'Saved.';
        } catch (e) { result.className = 'routing-error'; result.textContent = e.message; }
        finally { button.disabled = false; }
      });
    })();
    </script>`, { isAdmin: true, role: 'admin', showNetwork });
}

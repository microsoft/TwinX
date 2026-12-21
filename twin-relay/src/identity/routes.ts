// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Router, json, urlencoded, type Request, type Response } from 'express';
import type { PortalSession } from '../portal/auth.js';
import { csrfInput } from '../portal/csrf.js';
import { esc, renderAdminTabs, shell } from '../portal/pages.js';
import { log } from '../shared/log.js';
import { sanitizeErrorMessage } from '../shared/safe-error.js';
import { parseAzureResourceId, SITE_RESOURCE_TYPE } from '../shared/azure-resource-id.js';
import { IdentityError } from './store.js';
import type { IdentityManager, MigrationAction } from './manager.js';

export const identityFormBody = urlencoded({ extended: false, limit: '64kb' });

function revisionOf(req: Request): string {
  const revision = req.get('if-match') ?? req.body?.revision;
  if (typeof revision !== 'string' || !revision || revision === '*') throw new IdentityError('An exact catalog revision is required', 428);
  return revision;
}
function formMeta(revision: string, session: PortalSession) {
  return csrfInput(session.csrfToken) + `<input type="hidden" name="revision" value="${esc(revision)}"><input type="hidden" name="format" value="html">`;
}
const IDENTITY_CSS = `<style>
  .idp-header,.idp-actions{display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}
  .idp-note{border-left:4px solid #0969da;background:#fff;padding:14px 18px;margin:16px 0}
  .idp-sub{color:#57606a;font-size:13px;line-height:1.55}
  .idp-editor{max-width:800px;margin:20px auto}.idp-editor fieldset{border:0;margin:0;padding:0}
  .idp-editor legend{font-weight:600;margin:22px 0 10px;font-size:15px}
  .idp-editor label{display:block;font-size:13px;font-weight:600;margin-bottom:6px}
  .idp-editor input:not([type=checkbox]):not([type=hidden]){width:100%;box-sizing:border-box;min-height:42px;padding:10px 12px;border:1px solid #b8c1cc;border-radius:6px;font:inherit;font-size:14px;background:#fff}
  .idp-editor input:read-only{background:#f6f8fa!important;color:#57606a}
  .idp-editor input:focus-visible{outline:2px solid #0969da;outline-offset:2px}
  .idp-editor .settings-toggle,.idp-selection .settings-toggle{display:flex;align-items:center;gap:8px;font-weight:500}
  .idp-grid{display:grid;grid-template-columns:1fr 1fr;gap:18px}.idp-wide{grid-column:1/-1}
  .idp-editor .idp-actions{justify-content:flex-end;border-top:1px solid #d0d7de;margin-top:24px;padding-top:18px}
  .idp-warning{color:#7d4e00;background:#fff8c5;border:1px solid #eac54f;border-radius:5px;padding:3px 7px;font-size:12px}
  .idp-delete{background:none;color:#b42318;border:1px solid #d0d7de;padding:5px 9px;font-size:12px}
  .idp-error{background:#fff1f0;border:1px solid #ffb4ab;padding:12px;border-radius:6px;margin:12px 0}
  @media(max-width:640px){.idp-grid{grid-template-columns:1fr}.idp-editor{margin:12px 0}}
</style>`;
function editor(session: PortalSession, revision: string, raw: Record<string, unknown>, showNetwork: boolean, editing = false, bound = false, error?: string) {
  const text = (key: string) => typeof raw[key] === 'string' || typeof raw[key] === 'number' ? String(raw[key]) : '';
  const enabled = raw.enabled === true || raw.enabled === 'on';
  return shell(editing ? 'Edit provider' : 'Add provider', session, `${IDENTITY_CSS}${renderAdminTabs('identity')}
    <div class="card idp-editor">
      <a href="/portal/admin/identity">&larr; Provider configurations</a>
      <h2 style="font-size:22px;margin:16px 0 8px">${editing ? 'Edit provider configuration' : 'Add provider configuration'}</h2>
      <p class="idp-note"><strong>Configuration only.</strong> Saving writes this relay's database. It does not create, update, deploy or restart an Azure service, and does not contact the provider.</p>
      ${error ? `<div class="idp-error" role="alert">${esc(error)}</div>` : ''}
      <form method="post" action="/portal/admin/identity/providers">
        ${formMeta(revision, session)}<input type="hidden" name="editing" value="${editing ? '1' : '0'}"><input type="hidden" name="bound" value="${bound ? '1' : '0'}">
        <fieldset><legend>Identity and Azure location</legend><div class="idp-grid">
          <div><label for="provider-id">Provider ID</label><input id="provider-id" name="id" value="${esc(text('id'))}" pattern="[a-z][a-z0-9-]{0,62}" required ${editing ? 'readonly' : ''} autocomplete="off"><p class="idp-sub">Stable ID used by bot assignments. Lowercase letters, digits and hyphens.</p></div>
          <div><label for="provider-warning">Warning threshold (optional)</label><input id="provider-warning" name="maxIdentities" type="number" min="1" step="1" value="${esc(text('maxIdentities'))}"><p class="idp-sub">Display a warning at this count. Never blocks creation. Leave empty for no warning.</p></div>
          <div class="idp-wide"><label for="provider-resource">App Service resource ID</label><input id="provider-resource" name="resourceId" value="${esc(text('resourceId'))}" required ${bound ? 'readonly' : ''} autocomplete="off" placeholder="/subscriptions/.../resourceGroups/.../providers/Microsoft.Web/sites/...">
          <p class="idp-sub">${bound ? 'This Azure resource is referenced by bots or creation reservations. Use a new configuration for a different App Service.' : 'Selects the RG for newly created bot resources. The RG and App Service are provisioned separately.'}</p><p class="idp-sub" id="provider-rg"></p></div>
        </div></fieldset>
        <fieldset><legend>Connection</legend><div class="idp-grid">
          <div><label for="provider-url">Provider HTTPS URL</label><input id="provider-url" name="url" type="url" value="${esc(text('url'))}" required placeholder="https://provider.azurewebsites.net"><p class="idp-sub">The App Service HTTPS origin. No path or credentials.</p></div>
          <div><label for="provider-audience">API audience / client ID</label><input id="provider-audience" name="audience" value="${esc(text('audience'))}" required autocomplete="off"><p class="idp-sub">Must match the deployed provider's API audience. Saving does not change that service's settings.</p></div>
        </div></fieldset>
        <fieldset><legend>New bot selection</legend>
          <label class="settings-toggle"><input name="enabled" type="checkbox" ${enabled ? 'checked' : ''}> Available for new bots</label>
          <p class="idp-sub">Existing bots keep their assignment. Remove a group from the random candidate list or default before disabling it.</p>
        </fieldset>
        <div class="idp-actions"><a class="btn btn-neutral" href="/portal/admin/identity">Cancel</a><button type="submit">Save configuration</button></div>
      </form>
    </div>
    <script>
    (() => {
      const resource=document.getElementById('provider-resource'), url=document.getElementById('provider-url'), hint=document.getElementById('provider-rg');
      function update() {
        const match=resource.value.match(/\\/resourceGroups\\/([^/]+)\\/providers\\/Microsoft\\.Web\\/sites\\/([^/]+)$/i);
        hint.textContent=match ? 'Creation resource group: '+match[1] : '';
        if(match && !url.value) url.value='https://'+match[2].toLowerCase()+'.azurewebsites.net';
      }
      resource.addEventListener('input',update); update();
    })();
    </script>`, { isAdmin: true, showNetwork });
}
function respond(req: Request, res: Response, result: unknown) {
  if (req.body?.format === 'html') res.redirect(303, '/portal/admin/identity');
  else res.json(result);
}

export function identityRouter(manager: IdentityManager, showNetwork: (session: PortalSession) => boolean = () => false): Router {
  const router = Router();
  router.use(json({ limit: '64kb' }), identityFormBody);
  router.use((req, _res, next) => {
    log.info('[identity] admin request', { method: req.method, path: req.path, actorOid: (req as { session?: PortalSession }).session?.oid });
    next();
  });
  router.get('/providers/new', async (req, res) => {
    const state = await manager.snapshot();
    const session = (req as { session?: PortalSession }).session!;
    res.send(editor(session, state.revision, { enabled: true }, showNetwork(session)));
  });
  router.get('/providers/:id/edit', async (req, res) => {
    const state = await manager.snapshot();
    const p = state.value.providers.find(p => p.id === req.params.id);
    if (!p) throw new IdentityError('Provider configuration not found', 404);
    const bound = state.bindings.some(b => b.providerId === p.id || b.migration?.source === p.id || b.migration?.target === p.id) ||
      (state.creations ?? []).some(c => !c.botAppId && c.providerId === p.id);
    const session = (req as { session?: PortalSession }).session!;
    res.send(editor(session, state.revision, { ...p }, showNetwork(session), true, bound));
  });
  router.get('/', async (req, res) => {
    const state = await manager.snapshot();
    res.set('Cache-Control', 'no-store');
    if (req.query.format === 'json' || req.get('accept')?.includes('application/json')) {
      res.json(state);
      return;
    }
    const session = (req as { session?: PortalSession }).session!;
    const rows = state.bindings.map(b => `<tr><td><code>${esc(b.botAppId)}</code></td><td>${esc(b.providerId ?? 'Local relay')}</td><td>${esc(b.resourceGroup ?? 'Legacy')}</td><td>${esc(b.migration?.phase ?? 'Assigned')}${state.running.includes(b.botAppId) ? ' (running)' : ''}</td><td>${esc(b.lastError ?? '')}</td></tr>`).join('');
    const providerRows = state.value.providers.map(p => {
      const used = state.bindings.filter(b => b.providerId === p.id).length;
      const rg = parseAzureResourceId(p.resourceId, SITE_RESOURCE_TYPE).resourceGroup;
      const warning = typeof p.maxIdentities === 'number' && used >= p.maxIdentities;
      const candidate = state.value.randomProviderIds?.includes(p.id);
      const reserved = (state.creations ?? []).some(c => !c.botAppId && c.providerId === p.id);
      return `<tr><td><strong>${esc(p.id)}</strong>${state.value.defaultProviderId === p.id ? ' <span class="badge">Default</span>' : ''}${candidate ? ' <span class="badge">Random candidate</span>' : ''}<br><a href="${esc(p.url)}/api/health" target="_blank" rel="noopener">Health</a></td>
        <td>${esc(rg)}</td><td>${p.enabled ? 'Available for new bots' : 'Existing bots only'}</td>
        <td><a href="/portal/admin/bots?provider=${encodeURIComponent(p.id)}">${used} assigned</a><br><span class="idp-sub">${p.maxIdentities ? `Warning at ${p.maxIdentities}` : 'No warning threshold'}</span>${warning ? '<br><span class="idp-warning">Threshold reached &middot; creation allowed</span>' : ''}</td>
        <td><div class="idp-actions"><a class="btn btn-neutral" href="/portal/admin/identity/providers/${encodeURIComponent(p.id)}/edit">Edit</a>
        <form method="post" action="/portal/admin/identity/providers/${encodeURIComponent(p.id)}/retire" data-confirm="Remove this database configuration and completed rollback references? No Azure resources will be deleted.">${formMeta(state.revision, session)}
        <button class="idp-delete" type="submit" ${used || state.value.defaultProviderId === p.id || candidate || reserved ? 'disabled' : ''} title="Remove default/candidate selection, assignments and unfinished reservations first">Delete configuration</button></form></div></td></tr>`;
    }).join('');
    res.send(shell('Identity providers', session, `
      ${IDENTITY_CSS}${renderAdminTabs('identity')}
      <div class="idp-header"><h2>Identity providers</h2><a class="btn" href="/portal/admin/identity/providers/new">Add provider</a></div>
      <p><strong>${esc(state.scope?.environment ?? 'local').toUpperCase()} / instance ${esc(state.scope?.instanceId ?? '0')}</strong>
      &mdash; independent provider configuration. Other environments and relay instances do not share this catalog.</p>
      <p class="idp-note">This page edits database configuration only. It does not provision Azure resources or change a provider's deployed settings. One group per RG; compute Plans can be shared.</p>
      <div style="overflow-x:auto"><table><thead><tr><th>Provider</th><th>Resource group</th><th>New bots</th><th>Assignments / advisory</th><th>Configuration</th></tr></thead>
      <tbody>${providerRows || '<tr><td colspan="5">No provider groups. Existing bots use the local relay.</td></tr>'}</tbody></table></div>
      <section class="card">
        <h3>Default for new bots</h3>
        <form method="post" action="/portal/admin/identity/default">${formMeta(state.revision, session)}
          <label for="identity-default">Default provider</label><select id="identity-default" name="providerId">
          <option value="" ${state.value.defaultProviderId === null ? 'selected' : ''}>Local relay</option>
          ${state.value.providers.filter(p => p.enabled).map(p => `<option value="${esc(p.id)}" ${state.value.defaultProviderId === p.id ? 'selected' : ''}>${esc(p.id)}</option>`).join('')}
          </select><button type="submit">Save default without restart</button>
        </form><p>Used when random selection is off. Changing the default does not move existing bots.</p>
      </section>
      <section class="card idp-selection">
        <h3>Random selection for new identities</h3>
        <form method="post" action="/portal/admin/identity/selection">${formMeta(state.revision, session)}
          <label class="settings-toggle"><input type="checkbox" name="randomSelection" ${state.value.randomProviderIds !== undefined ? 'checked' : ''}> Choose uniformly from the selected providers</label>
          <fieldset><legend>Explicit candidate list</legend>
            ${state.value.providers.filter(p => p.enabled).map(p => `<label class="settings-toggle"><input type="checkbox" name="candidateProviderIds" value="${esc(p.id)}" ${state.value.randomProviderIds?.includes(p.id) ? 'checked' : ''}> ${esc(p.id)}</label>`).join('') || '<p>No enabled providers. Add one before enabling random selection.</p>'}
          </fieldset><button type="submit">Save selection without restart</button>
        </form>
        <p>At least one enabled candidate is required when switched on. Only new identities are distributed; existing bots and in-flight reservations stay pinned. This is not per-request token balancing or cross-relay selection.</p>
        ${(state.creations ?? []).some(c => !c.botAppId) ? `<h4>Unfinished creation reservations</h4><ul>${state.creations.filter(c => !c.botAppId).map(c => `<li><code>${esc(c.uamiName)}</code> &rarr; ${esc(c.providerId ?? 'Local relay')}</li>`).join('')}</ul><p>Retry the same resource names to resume. These reservations protect their provider configuration.</p>` : ''}
      </section>
      <details class="card"><summary>Advanced: per-bot identity migration (changes Azure attachments)</summary>
        <h3>Staged migration</h3>
        <p>Prepare attaches and probes; commit changes token routing; finish removes the old attachment after delivery is confirmed.
        Rollback restores the source. These actions do not move UAMI or Azure Bot resources between RGs.</p>
        <form method="post" action="/portal/admin/identity/migrations" data-confirm="This is an explicit Azure identity operation, not a configuration edit. Continue?">
          ${csrfInput(session.csrfToken)}
          <input type="hidden" name="format" value="html">
          <label for="identity-bot">Bot App ID</label><input id="identity-bot" name="botAppId" required>
          <label for="identity-target">Prepare target</label><select id="identity-target" name="targetProviderId"><option value="">Local relay</option>${state.value.providers.filter(p => p.enabled).map(p => `<option value="${esc(p.id)}">${esc(p.id)}</option>`).join('')}</select>
          <label for="identity-action">Action</label><select id="identity-action" name="action"><option>prepare</option><option>commit</option><option>finish</option><option>rollback</option></select>
          <button type="submit">Run selected step</button>
        </form>
      <h3>Assignments and migration checkpoints</h3>
      <p><a href="/portal/admin/identity">Refresh status</a>. Retiring an unused group clears completed rollback checkpoints; it does not delete Azure resources.</p>
      <div style="overflow-x:auto"><table><thead><tr><th>Bot</th><th>Current provider</th><th>Creation RG</th><th>Phase</th><th>Last error</th></tr></thead><tbody>${rows || '<tr><td colspan="5">No assignments yet.</td></tr>'}</tbody></table></div></details>`,
    { isAdmin: true, showNetwork: showNetwork(session) }));
  });
  router.post('/providers', async (req, res) => {
    const p = req.body;
    const clean = (value: unknown) => typeof value === 'string' ? value.trim() : value;
    const threshold = clean(p?.maxIdentities);
    respond(req, res, await manager.upsertProvider({
      id: clean(p?.id), resourceId: clean(p?.resourceId), url: clean(p?.url), audience: clean(p?.audience),
      enabled: p?.enabled === true || p?.enabled === 'on',
      maxIdentities: threshold === '' || threshold == null ? undefined : Number(threshold),
    }, revisionOf(req)));
  });
  router.post('/default', async (req, res) => {
    const id = req.body?.providerId;
    if (id !== null && typeof id !== 'string') throw new IdentityError('Provider selection required');
    respond(req, res, await manager.setDefaultProvider(id || null, revisionOf(req)));
  });
  router.post('/selection', async (req, res) => {
    let ids = req.body?.randomProviderIds;
    if (req.body?.format === 'html') {
      const selected = req.body.candidateProviderIds;
      ids = req.body.randomSelection === 'on' ? (Array.isArray(selected) ? selected : selected === undefined ? [] : [selected]) : null;
    }
    respond(req, res, await manager.setRandomProviders(ids, revisionOf(req)));
  });
  router.post('/providers/:id/retire', async (req, res) => {
    respond(req, res, await manager.retireProvider(String(req.params.id), revisionOf(req)));
  });
  router.post('/providers/:id/check', async (req, res) => {
    res.json(await manager.checkProvider(String(req.params.id)));
  });
  router.post('/probe', async (req, res) => { res.json(await manager.probe(req.body?.botAppId)); });
  // Machine API retained; the management UI never exposes a JSON editor.
  router.post('/catalog', async (req, res) => { respond(req, res, await manager.saveCatalog(req.body, revisionOf(req))); });
  router.post('/migrations', async (req, res) => {
    const target = req.body?.targetProviderId === '' ? null : req.body?.targetProviderId;
    manager.startMigration(req.body?.botAppId, req.body?.action as MigrationAction, target);
    if (req.body?.format === 'html') res.redirect(303, '/portal/admin/identity');
    else res.status(202).json({ botAppId: req.body.botAppId, action: req.body.action, status: 'accepted', statusUrl: '/portal/admin/identity?format=json' });
  });
  router.use((error: unknown, req: Request, res: Response, _next: import('express').NextFunction) => {
    log.error('[identity] admin request failed', { error: sanitizeErrorMessage(error) });
    const message = error instanceof IdentityError ? error.message : 'Identity service unavailable; inspect correlated server logs';
    res.status(error instanceof IdentityError ? error.status : 503);
    if (req.body?.format === 'html') {
      const session = (req as { session?: PortalSession }).session!;
      if (req.path === '/providers') {
        res.send(editor(session, String(req.body.revision ?? ''), req.body, showNetwork(session),
          req.body.editing === '1', req.body.bound === '1', message));
        return;
      }
      res.send(shell('Identity configuration error', session,
        `<h2>Configuration not saved</h2><p>${esc(message)}</p><a href="/portal/admin/identity">Return to provider management</a>`, { isAdmin: true, showNetwork: showNetwork(session) }));
    } else res.json({ error: message });
  });
  return router;
}

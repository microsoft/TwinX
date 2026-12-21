// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import express, { type Router } from 'express';
import { join } from 'node:path';
import type { AdminSettingsStore } from './admin-settings.js';
import type { PortalSession } from './auth.js';
import { shell, renderAdminTabs } from './pages.js';
import { defaultTeamsManifestTemplate, ManifestTemplateValidationError } from './teams-manifest-template.js';
import { ManifestVersionError } from './manifest-versions.js';
import { log } from '../shared/log.js';
import { applyRelayCsp } from '../http.js';

export function registerManifestEditor(router: Router, store: AdminSettingsStore, options: {
  isAdmin: (session: PortalSession) => boolean; publicDir: string; origin: () => string;
  showNetwork?: (session: PortalSession) => boolean;
  onActivated?: (templateVersion: string) => void | Promise<void>;
}): void {
  const root = '/admin/manifest-templates';
  router.use(root, (req, res, next) => {
    const session = (req as typeof req & { session: PortalSession }).session;
    if (!options.isAdmin(session)) { res.status(403).json({ error: 'ADMIN_ONLY' }); return; }
    if (req.method !== 'GET' && req.method !== 'HEAD'
      && (req.get('sec-fetch-site') === 'cross-site' || (req.get('origin') && req.get('origin') !== options.origin()))) {
      res.status(403).json({ error: 'SAME_ORIGIN_REQUIRED' }); return;
    }
    res.setHeader('Cache-Control', 'no-store');
    next();
  });
  router.use(`${root}/assets/worker.js`, (_req, res, next) => {
    applyRelayCsp(res, 'monaco-worker');
    next();
  });
  router.use(`${root}/assets`, express.static(join(options.publicDir, 'manifest-editor'), { fallthrough: false }));
  router.get(root, (req, res) => {
    const session = (req as typeof req & { session: PortalSession }).session;
    res.send(renderManifestEditor(session, options.showNetwork?.(session)));
  });
  router.get(`${root}/api`, async (_req, res, next) => {
    try {
      const [head, versions] = await Promise.all([store.manifestVersions.head(), store.manifestVersions.list()]);
      res.json({ ...head, versions, defaultTemplate: defaultTeamsManifestTemplate() });
    } catch (err) { next(err); }
  });
  router.get(`${root}/api/:id`, async (req, res, next) => {
    try { res.json(await store.manifestVersions.get(req.params.id)); } catch (err) { next(err); }
  });
  router.post(`${root}/api`, express.json({ limit: '40kb' }), async (req, res, next) => {
    try {
      const session = (req as typeof req & { session: PortalSession }).session;
      const version = await store.manifestVersions.save(req.body ?? {}, session.upn);
      log.info('[portal-audit] manifest revision saved', { versionId: version.id, actorOid: session.oid });
      res.status(201).json(version);
    } catch (err) { next(err); }
  });
  router.post(`${root}/api/:id/activate`, express.json(), async (req, res, next) => {
    try {
      const revision = req.body?.revision;
      if (typeof revision !== 'string') throw new ManifestVersionError(400, 'An active revision is required.');
      const head = await store.manifestVersions.activate(req.params.id, revision);
      log.info('[portal-audit] manifest revision enabled', {
        versionId: head.activeVersionId, actorOid: (req as typeof req & { session: PortalSession }).session.oid,
      });
      const templateVersion = head.activeVersionId.replace(/^v-/, '');
      void Promise.resolve(options.onActivated?.(templateVersion)).catch((err) => {
        log.warn('[manifest-editor] post-activation notify failed', {
          versionId: head.activeVersionId, err: err instanceof Error ? err.message : String(err),
        });
      });
      res.json(head);
    } catch (err) { next(err); }
  });
  router.use(root, (err: Error, _req: express.Request, res: express.Response, _next: express.NextFunction) => {
    const status = err instanceof ManifestVersionError ? err.status : err instanceof ManifestTemplateValidationError ? 400 : 500;
    if (status === 500) log.error('[manifest-editor] request failed', { err: err.stack ?? err.message });
    res.status(status).json({ error: status === 500 ? 'Template storage unavailable. Try again.' : err.message });
  });
}

export function renderManifestEditor(session: PortalSession, showNetwork?: boolean): string {
  return shell('Manifest templates', session, `${renderAdminTabs('settings')}
    <link rel="stylesheet" href="/portal/admin/manifest-templates/assets/editor.css?v=2">
    <section class="manifest-studio" aria-label="Manifest template studio">
      <header class="studio-heading">
        <div><a class="studio-back" href="/portal/admin/settings">Admin settings /</a>
          <h2>Manifest templates</h2></div>
        <div class="studio-live"><span class="live-dot"></span><span id="active-summary">Loading enabled version...</span></div>
      </header>
      <div class="studio-workspace">
        <aside class="studio-sidebar" aria-label="Template versions">
          <div class="sidebar-heading"><strong>Versions</strong><button id="refresh-versions" type="button" title="Refresh version history">Refresh</button></div>
          <label class="sr-only" for="filter-versions">Filter versions</label>
          <input id="filter-versions" placeholder="Filter versions..." type="search">
          <div id="versions" class="version-list"></div>
        </aside>
        <div class="studio-main">
          <div class="editor-tabs">
            <div class="editor-tab-buttons" role="tablist" aria-label="Editor mode">
              <button id="mode-edit" role="tab" aria-selected="true" aria-controls="editor-host" type="button">JSON <span id="dirty-dot" aria-label="Unsaved changes" hidden>●</span></button>
              <button id="mode-diff" role="tab" aria-selected="false" aria-controls="editor-host" type="button">Compare</button>
            </div>
            <span id="selected-summary"></span>
          </div>
          <div class="editor-toolbar">
            <label for="compare-base">Compare with</label><select id="compare-base"></select>
            <button id="edit-new-version" type="button" disabled>Edit as new version</button>
            <button id="format-json" type="button">Format JSON</button>
            <span id="validation-state" role="status"></span>
          </div>
          <div class="diff-captions" id="diff-captions" hidden><span id="base-caption">Baseline</span><span>Selected version</span></div>
          <div id="editor-host" aria-label="Manifest JSON editor"><p class="editor-loading">Loading local Monaco editor...</p></div>
          <div id="problems" role="alert" hidden></div>
          <div class="studio-footer">
            <div class="revision-input"><label for="revision-label">Change note</label><input id="revision-label" maxlength="100" placeholder="e.g. Updated privacy links" disabled></div>
            <button id="save-revision" class="save-revision" type="button" disabled>Save new version</button>
            <button id="enable-revision" class="enable-revision" type="button" disabled>Enable selected version</button>
          </div>
          <div class="studio-status"><span id="operation-status" role="status">Loading...</span><span id="app-version"></span></div>
        </div>
      </div>
      <details class="studio-help"><summary>Help &amp; variables</summary>
        <p><code>{{manifestId}}</code> <code>{{botId}}</code> <code>{{ownerName}}</code>
        <code>{{ownerUpnLocal}}</code> <code>{{displayName}}</code> <code>{{displayNameShort}}</code> <code>{{botHostname}}</code></p>
        <p>Template version = Teams app <code>version</code>. Editing automatically increments it; saved versions are read-only.
        Saving does not enable a version. Enabling affects new ZIP downloads, not installed apps.
        Removing session support cannot restore the original single-chat experience.</p>
      </details>
    </section>
    <script src="/portal/admin/manifest-templates/assets/vs/loader.js"></script>
    <script src="/portal/admin/manifest-templates/assets/editor.js?v=4"></script>`,
  { isAdmin: true, role: 'admin', showNetwork });
}

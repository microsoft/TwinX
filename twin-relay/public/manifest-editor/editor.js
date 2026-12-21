// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

/* global require, monaco */
(() => {
  'use strict';
  const API = '/portal/admin/manifest-templates/api';
  const $ = id => document.getElementById(id);
  const cache = new Map();
  let data, selected = null, editor, sourceModel, baselineModel;
  let savedText = '', busy = false, mode = 'edit', loading = true, sequence = 0, editing = false;
  const dirty = () => !!sourceModel && sourceModel.getValue() !== savedText;
  const status = message => { $('operation-status').textContent = message; };
  function problem(message) { $('problems').textContent = message || ''; $('problems').hidden = !message; }
  async function api(path = '', body) {
    const response = await fetch(API + path, {
      method: body === undefined ? 'GET' : 'POST',
      headers: { accept: 'application/json', ...(body === undefined ? {} : { 'content-type': 'application/json' }) },
      body: body === undefined ? undefined : JSON.stringify(body),
    });
    const text = await response.text();
    let result;
    try { result = JSON.parse(text); } catch { throw new Error(`Request failed (${response.status}). Sign in or refresh the page.`); }
    if (!response.ok) throw new Error(result.error || `Request failed (${response.status})`);
    return result;
  }
  async function version(id) {
    if (!cache.has(id)) cache.set(id, await api('/' + encodeURIComponent(id)));
    return cache.get(id);
  }
  function validity() {
    try {
      const text = sourceModel.getValue();
      if (text.length > 16000) throw new Error('Template exceeds 16000 characters.');
      const json = JSON.parse(text);
      if (!json || Array.isArray(json) || typeof json !== 'object') throw new Error('Template must be a JSON object.');
      if (json.id !== '{{manifestId}}' || json.bots?.[0]?.botId !== '{{botId}}') throw new Error('Keep the manifestId and botId identity placeholders.');
      $('validation-state').textContent = '';
      $('validation-state').classList.remove('invalid');
      $('app-version').textContent = json.version ? `v${json.version}` : 'Version missing';
      if ((dirty() || !selected) && data?.versions.some(v => v.appVersion === json.version)) {
        $('validation-state').textContent = 'Use a new version number to save';
        $('validation-state').classList.add('invalid');
        return false;
      }
      return true;
    } catch (err) {
      $('validation-state').textContent = 'Invalid JSON or template';
      $('validation-state').classList.add('invalid');
      $('app-version').textContent = '';
      return false;
    }
  }
  function buttons() {
    const valid = sourceModel && validity();
    $('dirty-dot').hidden = !dirty();
    $('save-revision').disabled = busy || loading || !editing || !valid || !$('revision-label').value.trim();
    $('enable-revision').disabled = busy || loading || !selected || dirty() || selected.id === data?.activeVersionId;
    $('enable-revision').textContent = selected?.id === data?.activeVersionId ? 'Currently enabled' : 'Enable selected version';
    $('refresh-versions').disabled = busy || loading;
    $('format-json').disabled = busy || loading || !sourceModel;
    $('format-json').disabled ||= !editing;
    $('edit-new-version').disabled = busy || loading || editing || !selected;
    $('revision-label').disabled = busy || loading || !editing;
    $('compare-base').disabled = busy || loading;
    $('selected-summary').textContent = editing ? 'Draft' : 'Read-only';
  }
  function renderList() {
    const q = $('filter-versions').value.toLowerCase();
    const list = $('versions');
    list.replaceChildren();
    for (const v of data.versions.filter(v => `${v.label} ${v.appVersion} ${v.createdBy}`.toLowerCase().includes(q))) {
      const row = document.createElement('button');
      row.type = 'button'; row.className = 'version-row'; row.disabled = busy || loading;
      row.setAttribute('aria-current', String(selected?.id === v.id));
      const title = document.createElement('strong'); title.textContent = `v${v.appVersion} · ${v.label}`;
      const meta = document.createElement('small');
      meta.textContent = v.createdAt ? new Date(v.createdAt).toLocaleString() : 'Imported';
      row.title = `${v.label}\n${meta.textContent}\n${v.createdBy}`;
      row.append(title, meta);
      if (v.id === data.activeVersionId) {
        const badge = document.createElement('span'); badge.className = 'active-badge'; badge.textContent = 'Enabled'; row.append(badge);
      }
      row.addEventListener('click', () => select(v.id).catch(fail));
      list.append(row);
    }
  }
  function renderBases() {
    const current = $('compare-base').value || 'active';
    $('compare-base').replaceChildren();
    for (const [value, text] of [
      ['active', 'Currently enabled'], ['default', 'Code default'],
      ...data.versions.map(v => [v.id, `v${v.appVersion} · ${v.label}`]),
    ]) {
      const option = document.createElement('option'); option.value = value; option.textContent = text; $('compare-base').append(option);
    }
    $('compare-base').value = [...$('compare-base').options].some(o => o.value === current) ? current : 'active';
    const active = data.versions.find(v => v.id === data.activeVersionId);
    $('active-summary').textContent = active ? `Enabled v${active.appVersion}` : 'Active version unavailable';
  }
  let baselineSequence = 0;
  async function updateBaseline() {
    const seq = ++baselineSequence;
    const id = $('compare-base').value;
    const text = id === 'default' ? data.defaultTemplate : (await version(id === 'active' ? data.activeVersionId : id)).template;
    if (seq !== baselineSequence) return;
    baselineModel.setValue(text);
    $('base-caption').textContent = $('compare-base').selectedOptions[0].textContent;
  }
  const editorTheme = () => document.documentElement.dataset.theme === 'dark' ? 'vs-dark' : 'vs';
  function mountEditor() {
    editor?.dispose();
    $('editor-host').replaceChildren();
    const options = {
      theme: editorTheme(), automaticLayout: true, fontSize: 13,
      fontFamily: 'Cascadia Code, Consolas, monospace', minimap: { enabled: false },
      scrollBeyondLastLine: false, tabSize: 2, padding: { top: 16 }, wordWrap: 'off', readOnly: !editing || busy,
    };
    if (mode === 'diff') {
      editor = monaco.editor.createDiffEditor($('editor-host'), {
        ...options, renderSideBySide: window.innerWidth > 850, originalEditable: false,
        enableSplitViewResizing: true, renderIndicators: true,
      });
      editor.setModel({ original: baselineModel, modified: sourceModel });
    } else editor = monaco.editor.create($('editor-host'), { ...options, model: sourceModel, ariaLabel: 'Manifest JSON template editor' });
    $('diff-captions').hidden = mode !== 'diff';
    $('mode-edit').setAttribute('aria-selected', String(mode === 'edit'));
    $('mode-diff').setAttribute('aria-selected', String(mode === 'diff'));
  }
  async function select(id) {
    if (busy || (dirty() && !confirm('Discard unsaved template edits?'))) return;
    const seq = ++sequence; loading = true; buttons(); renderList();
    try {
      const v = id ? await version(id) : null;
      if (seq !== sequence) return;
      selected = v;
      editing = false;
      savedText = v?.template ?? data.defaultTemplate;
      sourceModel.setValue(savedText);
      editor.updateOptions({ readOnly: true });
      $('revision-label').value = '';
      problem('');
      status('');
      await updateBaseline();
    } finally { if (seq === sequence) { loading = false; buttons(); renderList(); } }
  }
  function fail(err) { problem(err.message); status('Not saved. Edits kept.'); }
  function nextVersion() {
    const values = data.versions.map(v => v.appVersion);
    const sorted = values.map(v => v.split('.').map(Number)).sort((a, b) => b[0] - a[0] || b[1] - a[1] || b[2] - a[2]);
    const [major, minor, patch] = sorted[0];
    if (![major, minor, patch + 1].every(Number.isSafeInteger)) throw new Error('Version number is too large to increment.');
    return `${major}.${minor}.${patch + 1}`;
  }
  async function newVersion() {
    if (busy || loading || (dirty() && !confirm('Discard this unsaved draft?'))) return;
    loading = true; buttons();
    try {
      // Refresh the highest saved version before reserving a number in the draft.
      data = await api();
      const template = JSON.parse(selected.template);
      template.version = nextVersion();
      selected = null; editing = true; savedText = '';
      sourceModel.setValue(JSON.stringify(template, null, 2));
      editor.updateOptions({ readOnly: false });
      $('revision-label').value = '';
      renderBases(); await updateBaseline(); problem('');
      status(`Draft v${template.version}`);
    } finally { loading = false; buttons(); renderList(); }
  }
  async function run(action) {
    if (busy) return;
    busy = true; editor?.updateOptions({ readOnly: true }); buttons(); renderList(); problem('');
    try { await action(); } catch (err) { fail(err); }
    finally { busy = false; editor?.updateOptions({ readOnly: !editing }); buttons(); renderList(); }
  }
  $('save-revision').addEventListener('click', () => run(async () => {
    const captured = sourceModel.getValue();
    const v = await api('', { label: $('revision-label').value, template: captured });
    cache.set(v.id, v); selected = v; savedText = v.template; editing = false;
    // Do not overwrite edits made while the save was in flight.
    if (sourceModel.getValue() === captured) sourceModel.setValue(v.template);
    data = await api(); renderBases(); await updateBaseline();
    status('Saved. Not enabled.');
  }));
  $('enable-revision').addEventListener('click', () => {
    if (dirty() || !selected) return;
    const removesSessions = JSON.parse(selected.template).bots?.[0]?.supportsSessions !== true;
    if (!confirm(`Enable v${selected.appVersion} for new ZIP downloads? Installed apps are unchanged.${removesSessions ? '\n\nWarning: this version disables sessions; the original single-chat experience cannot be restored.' : ''}`)) return;
    run(async () => {
      const id = selected.id;
      const head = await api('/' + encodeURIComponent(id) + '/activate', { revision: data.revision });
      data = { ...data, ...head }; renderBases(); await updateBaseline();
      status(`Enabled v${selected.appVersion}.`);
    });
  });
  $('refresh-versions').addEventListener('click', () => run(async () => {
    data = await api(); renderBases(); await updateBaseline(); status('Refreshed.');
  }));
  $('edit-new-version').addEventListener('click', () => newVersion().catch(fail));
  $('filter-versions').addEventListener('input', () => data && renderList());
  $('revision-label').addEventListener('input', buttons);
  $('compare-base').addEventListener('change', () => updateBaseline().catch(fail));
  $('format-json').addEventListener('click', () => {
    try { sourceModel.setValue(JSON.stringify(JSON.parse(sourceModel.getValue()), null, 2)); problem(''); }
    catch (err) { problem(err.message); }
  });
  for (const value of ['edit', 'diff']) $('mode-' + value).addEventListener('click', () => {
    if (!sourceModel) return; mode = value; mountEditor();
  });
  window.addEventListener('beforeunload', event => { if (dirty()) { event.preventDefault(); event.returnValue = ''; } });
  if (typeof require !== 'function') { fail(new Error('Local Monaco assets failed to load. Refresh the page.')); return; }
  const assetsPrefix = '/portal/admin/manifest-templates/assets/';
  const cspNonce = document.currentScript?.nonce || '';
  const monacoPolicy = window.trustedTypes?.createPolicy?.('twin-monaco', {
    createHTML: value => value,
    createScriptURL: value => {
      const resolved = new URL(value, window.location.origin);
      if (resolved.origin !== window.location.origin || !resolved.pathname.startsWith(assetsPrefix)) {
        throw new TypeError('Blocked unexpected Monaco script URL');
      }
      return resolved.href;
    },
  });
  window.MonacoEnvironment = {
    getWorkerUrl: () => `${window.location.origin}${assetsPrefix}worker.js`,
    ...(monacoPolicy ? { createTrustedTypesPolicy: () => monacoPolicy } : {}),
  };
  require.config({
    paths: { vs: window.location.origin + `${assetsPrefix}vs` },
    ...(cspNonce ? { cspNonce } : {}),
    ...(monacoPolicy ? { trustedTypesPolicy: monacoPolicy } : {}),
  });
  require(['vs/editor/editor.main'], async () => {
    try {
      monaco.languages.json.jsonDefaults.setDiagnosticsOptions({ validate: true, enableSchemaRequest: false, schemaRequest: 'ignore', schemas: [] });
      sourceModel = monaco.editor.createModel('', 'json');
      baselineModel = monaco.editor.createModel('', 'json');
      sourceModel.onDidChangeContent(buttons);
      document.addEventListener('portal:theme', () => monaco.editor.setTheme(editorTheme()));
      mountEditor();
      data = await api(); renderBases();
      loading = false;
      await select(data.activeVersionId);
    } catch (err) { fail(err); }
  }, err => fail(new Error('Monaco editor could not load: ' + err.message)));
})();

// Twin Console — Bot identity (name, persona and avatar) editor for Settings.
import { h } from './presentation.js';

const PAGE_SIZE = 96;
const MAX_UPLOAD_BYTES = 8 * 1024 * 1024;
const DEFAULT_MAX_NAME = 30;
const DEFAULT_MAX_PERSONA = 4000;
const ALLOWED_UPLOAD_MIME = new Set(['image/png', 'image/jpeg', 'image/webp']);

function safeImageSrc(src) {
  if (typeof src !== 'string' || !src) return '';
  if (src.startsWith('data:image/png;base64,')) return src;
  if (src.startsWith('/') && !src.startsWith('//')) return src;
  return '';
}

function makeTextEl(tag, className, text) {
  const el = tag === 'strong' ? document.createElement('strong') : tag === 'p' ? document.createElement('p') : document.createElement('span');
  if (className) el.className = className;
  el.textContent = String(text ?? '');
  return el;
}

async function renderImagePreviewDataUrl(file) {
  const bmp = await createImageBitmap(file);
  try {
    const canvas = Object.assign(document.createElement('canvas'), { width: 192, height: 192 });
    const ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas unavailable');
    const scale = Math.min(192 / bmp.width, 192 / bmp.height);
    const w = Math.max(1, Math.round(bmp.width * scale));
    const hPx = Math.max(1, Math.round(bmp.height * scale));
    ctx.drawImage(bmp, Math.round((192 - w) / 2), Math.round((192 - hPx) / 2), w, hPx);
    return canvas.toDataURL('image/png');
  } finally { bmp.close(); }
}

const fmtBytes = (n) => !Number.isFinite(n) || n <= 0 ? '0 B' : n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(1)} KB` : `${(n / 1048576).toFixed(2)} MB`;

export function mountBotIdentityEditor(container, opts) {
  const { status: initialStatus, withBase, apiFetch, onSaved, onOpenUploadSteps, onDirtyChange, wireExternalLink, showToast } = opts;
  const root = h('div', { class: 'bi-root', 'data-testid': 'bot-identity-editor' });
  container.appendChild(root);

  let currentStatus = initialStatus || {}, serverData = null, serverLoadError = '', maxNameLen = DEFAULT_MAX_NAME;
  let draftName = currentStatus.displayName || '', activeTab = 'preset', selectedPreset = null;
  let uploadColorFile = null, uploadColorUrl = '', uploadOutlineFile = null;
  let selectedAvatarId = null, selectedAvatarUrl = '', saving = false, saveNotice = null;
  let savedPersona = '', draftPersona = '', maxPersonaLen = DEFAULT_MAX_PERSONA;
  let personaLoaded = false, personaSaving = false, personaNotice = null;
  let searchQuery = '', activeGroup = '';
  let avatarsLoaded = false, avatarsLoading = false, avatarsError = '', avatarItems = [], avatarNext = null, avatarStudioUrl = null;
  const revokeUploadUrl = () => { uploadColorUrl = ''; };

  const isPortalTunneled = /^\/portal\/agent\/[^/]+\/$/.test(withBase('/'));
  const presetIconUrl = (slug, size192 = false) => isPortalTunneled
    ? `/portal/preset-icons/${encodeURIComponent(slug)}/${size192 ? 'color-192.png' : 'color-thumb.png'}`
    : withBase(`/api/bot-identity/preset-icon/${encodeURIComponent(slug)}${size192 ? '?size=192' : ''}`);

  const currentIconSrc = () => {
    if (activeTab === 'upload' && uploadColorUrl) return uploadColorUrl;
    if (activeTab === 'avatar' && selectedAvatarUrl) return selectedAvatarUrl;
    if (activeTab === 'preset' && selectedPreset && selectedPreset !== serverData?.presetSlug) return presetIconUrl(selectedPreset, true);
    if (currentStatus.iconUrl) return withBase(String(currentStatus.iconUrl));
    if (serverData?.presetSlug) return presetIconUrl(serverData.presetSlug, true);
    return '';
  };

  const resolvedIconMode = () => {
    if (activeTab === 'upload' && (uploadColorFile || uploadOutlineFile)) return 'upload';
    if (activeTab === 'avatar' && selectedAvatarId) return 'avatar';
    if (activeTab === 'preset' && selectedPreset && selectedPreset !== (serverData?.presetSlug ?? null)) return 'preset';
    return 'keep';
  };

  const hasNameChange = () => draftName.trim() !== (serverData?.displayName ?? currentStatus.displayName ?? '');
  const hasPersonaChange = () => personaLoaded && draftPersona.trim() !== savedPersona;
  const isAppearanceDirty = () => Boolean(serverData?.supported) && (hasNameChange() || resolvedIconMode() !== 'keep');
  const isDirty = () => isAppearanceDirty() || hasPersonaChange();
  const personaValidationError = () => {
    if (draftPersona.trim().length > maxPersonaLen) return `Bot persona must be ${maxPersonaLen} characters or fewer.`;
    return '';
  };
  const canSavePersona = () => personaLoaded && !personaSaving && !personaValidationError() && hasPersonaChange();
  const nameValidationError = () => {
    const trimmed = draftName.trim();
    if (!trimmed) return 'Display name is required.';
    if (trimmed.length > maxNameLen) return `Display name must be ${maxNameLen} characters or fewer.`;
    return '';
  };
  const canSave = () => !saving && Boolean(serverData?.supported) && !nameValidationError() && isAppearanceDirty();

  const previewLgImg = h('img', { class: 'bi-avatar-img', alt: '' });
  const previewLgFallback = h('span', { class: 'bi-avatar-fallback', 'aria-hidden': 'true' }, '🤖');
  const previewLgWrap = h('div', { class: 'bi-avatar-lg' }, previewLgImg, previewLgFallback);
  const previewNameEl = h('div', { class: 'bi-preview-name' });
  const previewMetaEl = h('div', { class: 'bi-preview-meta' });
  const previewStatusEl = h('span', { class: 'bi-sync-pill' });
  const miniConsoleImg = h('img', { class: 'bi-mini-icon', alt: '' });
  const miniConsoleName = h('span', { class: 'bi-mini-name' });
  const miniConsolePort = h('span', { class: 'bi-mini-port' });
  const miniTeamsImg = h('img', { class: 'bi-mini-teams-icon', alt: '' });
  const miniTeamsName = h('strong', { class: 'bi-mini-teams-name' });

  const nameInput = h('input', {
    type: 'text', id: 'bi-display-name', class: 'bi-name-input',
    maxlength: String(DEFAULT_MAX_NAME), autocomplete: 'off', placeholder: 'Bot display name',
  });
  const nameCounter = h('span', { class: 'bi-counter' });
  const nameErrorEl = h('div', { class: 'bi-field-error', role: 'alert', hidden: true });
  const personaInput = h('textarea', {
    id: 'bi-bot-persona', class: 'bi-persona-input', rows: '4',
    maxlength: String(DEFAULT_MAX_PERSONA),
    placeholder: 'Describe this bot’s role, introduction and tone. Leave blank for the default.',
  });
  const personaCounter = h('span', { class: 'bi-counter' });
  const personaErrorEl = h('div', { class: 'bi-field-error', role: 'alert', hidden: true });
  const personaNoticeBox = h('div', { class: 'bi-notice', role: 'status', hidden: true });
  const personaSaveBtn = h('button', { type: 'button', class: 'primary-link btn small', disabled: true }, 'Save persona');
  const personaResetBtn = h('button', { type: 'button', class: 'btn small', disabled: true }, 'Reset to default');
  const noticeBox = h('div', { class: 'bi-notice', role: 'status', hidden: true });
  const saveBtn = h('button', { type: 'button', class: 'primary-link bi-save-btn', disabled: true }, 'Save changes');
  const resetBtn = h('button', { type: 'button', class: 'btn bi-reset-btn', disabled: true }, 'Reset');
  const footerNote = h('span', { class: 'small muted bi-footer-note' });
  const tabPanelsHost = h('div', { class: 'bi-tabpanel-host' });
  const tabButtons = new Map();

  const setImg = (img, src, fallbackEl) => {
    const safe = safeImageSrc(src);
    if (safe) { if (img.getAttribute('src') !== safe) img.src = safe; img.hidden = false; if (fallbackEl) fallbackEl.hidden = true; }
    else { img.removeAttribute('src'); img.hidden = true; if (fallbackEl) fallbackEl.hidden = false; }
  };

  const syncPreviewAndActions = () => {
    const label = draftName.trim() || serverData?.displayName || currentStatus.displayName || 'Twin';
    const src = currentIconSrc();
    setImg(previewLgImg, src, previewLgFallback);
    setImg(miniConsoleImg, src);
    setImg(miniTeamsImg, src);
    previewNameEl.textContent = miniConsoleName.textContent = miniTeamsName.textContent = label;
    miniConsolePort.textContent = currentStatus.port ? `:${currentStatus.port}` : '';

    const ver = currentStatus.teamsApp?.latestVersion;
    previewMetaEl.textContent = [currentStatus.port && `:${currentStatus.port}`, ver && `Teams package v${ver}`].filter(Boolean).join(' · ') || 'Personal Twin bot';

    const appearanceDirty = isAppearanceDirty();
    if (saving) { previewStatusEl.className = 'bi-sync-pill is-saving'; previewStatusEl.textContent = 'Saving…'; }
    else if (appearanceDirty) { previewStatusEl.className = 'bi-sync-pill is-dirty'; previewStatusEl.textContent = 'Unsaved changes'; }
    else if (currentStatus.teamsApp?.updateAvailable || currentStatus.teamsApp?.needsConfirmation) {
      previewStatusEl.className = 'bi-sync-pill is-pending'; previewStatusEl.textContent = ver ? `Teams update pending (v${ver})` : 'Teams update pending';
    } else if (ver) { previewStatusEl.className = 'bi-sync-pill is-ok'; previewStatusEl.textContent = `In sync with Teams v${ver}`; }
    else { previewStatusEl.className = 'bi-sync-pill'; previewStatusEl.textContent = 'Ready'; }

    const nameErr = nameValidationError();
    nameCounter.textContent = `${draftName.trim().length} / ${maxNameLen}`;
    nameCounter.classList.toggle('is-bad', Boolean(nameErr));
    nameErrorEl.textContent = nameErr;
    nameErrorEl.hidden = !nameErr;
    nameInput.setAttribute('aria-invalid', nameErr ? 'true' : 'false');
    saveBtn.disabled = !canSave();
    saveBtn.textContent = saving ? 'Saving…' : 'Save changes';
    resetBtn.disabled = saving || !appearanceDirty;
    footerNote.textContent = appearanceDirty ? 'Applies immediately to Console, Azure Bot Service and Relay.' : 'Capability cards and channel settings stay in Portal.';
    syncPersonaActions();
    onDirtyChange?.(isDirty());
  };

  const renderPersonaNotice = () => {
    personaNoticeBox.replaceChildren();
    if (!personaNotice) { personaNoticeBox.hidden = true; personaNoticeBox.className = 'bi-notice'; return; }
    personaNoticeBox.hidden = false;
    personaNoticeBox.className = `bi-notice is-${personaNotice.kind}`;
    personaNoticeBox.append(
      makeTextEl('span', 'bi-notice-text', personaNotice.text),
      h('span', { class: 'bi-notice-actions' }, h('button', {
        type: 'button', class: 'bi-notice-close', 'aria-label': 'Dismiss persona notice',
        onclick: () => { personaNotice = null; renderPersonaNotice(); },
      }, '×')),
    );
  };

  const syncPersonaActions = () => {
    const pErr = personaValidationError();
    const len = draftPersona.trim().length;
    personaCounter.textContent = `${len} / ${maxPersonaLen}`;
    personaCounter.classList.toggle('is-bad', Boolean(pErr));
    personaErrorEl.textContent = pErr;
    personaErrorEl.hidden = !pErr;
    personaInput.disabled = !personaLoaded || personaSaving;
    personaInput.setAttribute('aria-invalid', pErr ? 'true' : 'false');
    personaSaveBtn.disabled = !canSavePersona();
    personaSaveBtn.textContent = personaSaving ? 'Saving…' : 'Save persona';
    personaResetBtn.disabled = !personaLoaded || personaSaving || (!savedPersona && !draftPersona.trim());
  };

  const persistPersona = async (nextText, reset = false) => {
    if (!personaLoaded || personaSaving) return;
    personaSaving = true;
    personaNotice = null;
    renderPersonaNotice();
    syncPersonaActions();
    try {
      const res = await fetch(withBase('/api/bot-identity/persona'), {
        method: 'PUT',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ persona: nextText }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data?.error || `HTTP ${res.status}`);
      if (data?.ok !== true || typeof data.persona !== 'string') throw new Error('Invalid persona response.');
      savedPersona = data.persona;
      draftPersona = personaInput.value = savedPersona;
      personaNotice = reset || !savedPersona
        ? { kind: 'ok', text: 'Default introduction restored. Applies on the next turn.' }
        : { kind: 'ok', text: 'Bot persona saved locally. Preserved across updates and applies on the next turn.' };
      showToast?.(reset || !savedPersona ? 'Bot persona reset to default' : 'Bot persona saved');
    } catch (err) {
      personaNotice = { kind: 'err', text: `Save failed: ${err.message || String(err)}` };
    } finally {
      personaSaving = false;
      renderPersonaNotice();
      syncPersonaActions();
      onDirtyChange?.(isDirty());
    }
  };

  const renderNotice = () => {
    noticeBox.replaceChildren();
    if (!saveNotice) { noticeBox.hidden = true; noticeBox.className = 'bi-notice'; return; }
    noticeBox.hidden = false;
    noticeBox.className = `bi-notice is-${saveNotice.kind}`;
    const actions = h('span', { class: 'bi-notice-actions' });
    if (saveNotice.showUploadSteps && onOpenUploadSteps) {
      actions.appendChild(h('button', { type: 'button', class: 'btn small', onclick: () => onOpenUploadSteps(currentStatus) }, 'Upload steps'));
    }
    if (saveNotice.conflict) {
      actions.appendChild(h('button', { type: 'button', class: 'btn small', onclick: () => { void loadServerData(); } }, 'Reload'));
    }
    actions.appendChild(h('button', { type: 'button', class: 'bi-notice-close', 'aria-label': 'Dismiss notice', onclick: () => { saveNotice = null; renderNotice(); } }, '×'));
    noticeBox.append(makeTextEl('span', 'bi-notice-text', saveNotice.text), actions);
  };

  const updateTabButtons = () => {
    for (const [id, btn] of tabButtons.entries()) {
      const active = id === activeTab;
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
      btn.tabIndex = active ? 0 : -1;
      btn.classList.toggle('is-active', active);
    }
  };

  const syncSelectedPresetTiles = (scope) => {
    for (const el of scope.querySelectorAll('.bi-preset-tile')) {
      const on = el.dataset.slug === selectedPreset;
      el.classList.toggle('is-selected', on);
      el.setAttribute('aria-pressed', on ? 'true' : 'false');
    }
  };

  const presetTileButton = (p, scope) => {
    const selected = selectedPreset === p.slug;
    return h('button', {
      type: 'button', class: `bi-preset-tile${selected ? ' is-selected' : ''}`,
      'data-slug': p.slug, 'aria-pressed': selected ? 'true' : 'false', title: p.label || p.slug,
      onclick: () => { selectedPreset = p.slug; saveNotice = null; renderNotice(); syncSelectedPresetTiles(scope); syncPreviewAndActions(); },
    }, h('img', { src: presetIconUrl(p.slug), alt: p.label || p.slug, width: '36', height: '36', loading: 'lazy' }));
  };

  const renderPresetTab = () => {
    const presets = Array.isArray(serverData?.presets) ? serverData.presets : [];
    const pane = h('div', { class: 'bi-pane', role: 'tabpanel' });
    if (!presets.length) { pane.appendChild(h('p', { class: 'small muted' }, 'No emoji presets available from Relay.')); return pane; }
    const featured = presets.filter((p) => p.featured);
    if (featured.length) {
      pane.append(
        h('div', { class: 'bi-subhead' }, h('span', { class: 'bi-subhead-title' }, 'Featured'), h('span', { class: 'small muted' }, 'Most used by Twin bots')),
        h('div', { class: 'bi-preset-row' }, ...featured.map((p) => presetTileButton(p, pane))),
      );
    }
    const groupCounts = new Map();
    for (const p of presets) { const g = p.group || 'Other'; groupCounts.set(g, (groupCounts.get(g) ?? 0) + 1); }
    const groups = [...groupCounts.entries()].sort((a, b) => a[0].localeCompare(b[0]));
    const scrollBox = h('div', { class: 'bi-preset-scroll', tabindex: '0', 'aria-label': 'Emoji presets list' });
    const footText = h('span', { class: 'small muted' });
    let filtered = [], rendered = 0, gridEl = null;

    const appendMore = () => {
      if (!gridEl || rendered >= filtered.length) return;
      const next = filtered.slice(rendered, rendered + PAGE_SIZE);
      rendered += next.length;
      gridEl.append(...next.map((p) => presetTileButton(p, pane)));
      footText.textContent = rendered < filtered.length ? `Showing ${rendered} of ${filtered.length} · scroll for more` : `${filtered.length} icons`;
    };

    const renderGrid = () => {
      const q = searchQuery.trim().toLowerCase();
      filtered = presets.filter((p) => (!activeGroup || (p.group || 'Other') === activeGroup)
        && (!q || (p.label || '').toLowerCase().includes(q) || (p.slug || '').toLowerCase().includes(q) || (p.emoji || '').includes(q)));
      rendered = 0; scrollBox.scrollTop = 0; scrollBox.replaceChildren();
      if (!filtered.length) { gridEl = null; scrollBox.appendChild(h('p', { class: 'small muted bi-empty' }, 'No icons match your search.')); footText.textContent = '0 icons'; return; }
      gridEl = h('div', { class: 'bi-preset-grid' });
      scrollBox.appendChild(gridEl);
      appendMore();
    };

    scrollBox.addEventListener('scroll', () => {
      if (rendered < filtered.length && scrollBox.scrollTop + scrollBox.clientHeight >= scrollBox.scrollHeight - 160) appendMore();
    });

    const searchInput = h('input', { type: 'search', class: 'bi-search', placeholder: `Search ${presets.length} emoji (e.g. robot, rocket)…`, value: searchQuery, autocomplete: 'off', 'aria-label': 'Search emoji presets' });
    searchInput.addEventListener('input', () => { searchQuery = searchInput.value; renderGrid(); });

    const pills = h('div', { class: 'bi-pills', role: 'group', 'aria-label': 'Filter emoji by category' });
    const addPill = (value, label, count) => {
      const active = activeGroup === value;
      pills.appendChild(h('button', {
        type: 'button', class: `bi-pill${active ? ' is-active' : ''}`, 'aria-pressed': active ? 'true' : 'false', 'data-group': value,
        onclick: () => {
          activeGroup = value;
          for (const el of pills.querySelectorAll('.bi-pill')) { const on = el.dataset.group === activeGroup; el.classList.toggle('is-active', on); el.setAttribute('aria-pressed', on ? 'true' : 'false'); }
          renderGrid();
        },
      }, label, ' ', h('span', { class: 'bi-pill-count' }, String(count))));
    };
    addPill('', 'All', presets.length);
    for (const [g, count] of groups) addPill(g, g, count);

    pane.append(h('div', { class: 'bi-filter-bar' }, searchInput, pills), scrollBox, h('div', { class: 'bi-preset-foot' }, footText));
    renderGrid();
    return pane;
  };

  const acceptColorFile = async (file) => {
    if (!file) return;
    if (file.type && !ALLOWED_UPLOAD_MIME.has(file.type)) {
      saveNotice = { kind: 'err', text: 'Choose a PNG, JPG, or WebP image.' };
      renderNotice();
      return;
    }
    if (file.size > MAX_UPLOAD_BYTES) { saveNotice = { kind: 'err', text: 'Image must be 8 MiB or smaller.' }; renderNotice(); return; }
    try {
      const previewUrl = await renderImagePreviewDataUrl(file);
      uploadColorFile = file;
      uploadColorUrl = previewUrl;
      saveNotice = null;
    } catch {
      saveNotice = { kind: 'err', text: 'Could not read image. Choose a valid PNG, JPG, or WebP file.' };
    }
    renderNotice();
    renderActiveTab();
    syncPreviewAndActions();
  };

  const renderUploadTab = () => {
    const pane = h('div', { class: 'bi-pane', role: 'tabpanel' });
    const fileInput = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/webp', hidden: true, 'aria-label': 'Upload color bot icon' });
    fileInput.addEventListener('change', () => { void acceptColorFile(fileInput.files?.[0]); });

    const drop = h('div', {
      class: `bi-dropzone${uploadColorFile ? ' has-file' : ''}`, tabindex: '0', role: 'button',
      'aria-label': 'Drag an image here or browse to upload',
      onclick: (ev) => { if (!ev.target.closest('button[data-action="remove-color"]')) fileInput.click(); },
      onkeydown: (ev) => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); fileInput.click(); } },
      ondragover: (ev) => { ev.preventDefault(); drop.classList.add('is-dragover'); },
      ondragleave: () => drop.classList.remove('is-dragover'),
      ondrop: (ev) => { ev.preventDefault(); drop.classList.remove('is-dragover'); void acceptColorFile(ev.dataTransfer?.files?.[0]); },
    });

    if (uploadColorFile && uploadColorUrl) {
      const thumbImg = document.createElement('img');
      thumbImg.className = 'bi-upload-thumb';
      thumbImg.alt = 'Uploaded icon preview';
      thumbImg.src = safeImageSrc(uploadColorUrl);
      drop.append(
        thumbImg,
        h('div', { class: 'bi-upload-meta' }, makeTextEl('strong', '', uploadColorFile.name), makeTextEl('span', 'small muted', `${fmtBytes(uploadColorFile.size)} · Resized to 192 × 192 PNG on save`)),
        h('button', { type: 'button', class: 'btn small', 'data-action': 'remove-color', onclick: () => { revokeUploadUrl(); uploadColorFile = null; renderActiveTab(); syncPreviewAndActions(); } }, 'Remove'),
      );
    } else {
      drop.append(h('div', { class: 'bi-upload-prompt' },
        h('strong', {}, 'Drag an image here or ', h('span', { class: 'bi-link' }, 'browse')),
        h('span', { class: 'small muted' }, 'PNG, JPG or WebP · up to 8 MiB · square, 192 × 192 or larger works best'),
      ));
    }

    const outlineInput = h('input', { type: 'file', accept: 'image/png', hidden: true, 'aria-label': 'Upload Teams monochrome outline icon' });
    outlineInput.addEventListener('change', () => {
      const f = outlineInput.files?.[0];
      if (!f) return;
      if (f.size > MAX_UPLOAD_BYTES) { saveNotice = { kind: 'err', text: 'Outline image must be 8 MiB or smaller.' }; renderNotice(); return; }
      uploadOutlineFile = f;
      renderActiveTab();
      syncPreviewAndActions();
    });

    const outlineDetails = h('details', { class: 'bi-advanced', open: Boolean(uploadOutlineFile) },
      h('summary', {}, h('span', {}, 'Advanced: Teams monochrome outline icon (32 × 32 PNG)'), h('span', { class: 'bi-badge' }, uploadOutlineFile ? 'Custom' : 'Auto')),
      h('div', { class: 'bi-advanced-body' },
        h('p', { class: 'small muted' }, 'Optional transparent white outline used in the Teams sidebar. Leave empty to generate or preserve automatically.'),
        h('div', { class: 'form-row', style: 'align-items:center;gap:8px;flex-wrap:wrap' },
          h('button', { type: 'button', class: 'btn small', onclick: () => outlineInput.click() }, uploadOutlineFile ? 'Replace outline PNG' : 'Choose outline PNG'),
          uploadOutlineFile
            ? makeTextEl('span', 'small', `${uploadOutlineFile.name} (${fmtBytes(uploadOutlineFile.size)})`)
            : h('span', { class: 'small muted' }, serverData?.hasCustomOutlineIcon ? 'Using existing custom outline' : 'Generated automatically'),
          ...(uploadOutlineFile ? [h('button', { type: 'button', class: 'btn small', onclick: () => { uploadOutlineFile = null; renderActiveTab(); syncPreviewAndActions(); } }, 'Clear')] : []),
        ),
      ),
    );
    pane.append(fileInput, outlineInput, drop, outlineDetails);
    return pane;
  };

  const loadAvatars = async (append = false) => {
    if (avatarsLoading) return;
    avatarsLoading = true;
    avatarsError = '';
    if (!append) renderActiveTab();
    try {
      const qs = append && avatarNext ? `?before=${encodeURIComponent(avatarNext)}` : '';
      const res = await apiFetch(`/api/bot-identity/avatars${qs}`);
      avatarsLoaded = true;
      avatarStudioUrl = res.studioUrl || serverData?.avatarStudioUrl || null;
      const incoming = Array.isArray(res.items) ? res.items : [];
      avatarItems = append ? [...avatarItems, ...incoming] : incoming;
      avatarNext = res.next || null;
    } catch (err) {
      avatarsError = err.message || 'Could not load Twin Avatar library.';
    } finally {
      avatarsLoading = false;
      renderActiveTab();
    }
  };

  const renderAvatarTab = () => {
    const pane = h('div', { class: 'bi-pane', role: 'tabpanel' });
    const studioUrl = avatarStudioUrl || serverData?.avatarStudioUrl || null;
    const bar = h('div', { class: 'bi-avatar-bar' },
      h('button', { type: 'button', class: 'btn small', disabled: avatarsLoading, onclick: () => { void loadAvatars(false); } }, avatarsLoading ? 'Loading…' : 'Refresh my avatars'),
    );
    if (studioUrl) {
      const link = h('a', { href: studioUrl, target: '_blank', rel: 'noopener', class: 'small' }, 'Open Twin Avatar Studio ↗');
      wireExternalLink?.(link);
      bar.appendChild(link);
    }
    pane.appendChild(bar);
    if (avatarsError) { pane.appendChild(makeTextEl('p', 'small bi-field-error', avatarsError)); return pane; }
    if (!avatarsLoaded && !avatarsLoading) { void loadAvatars(false); pane.appendChild(h('p', { class: 'small muted' }, 'Loading your Twin Avatar images…')); return pane; }
    if (avatarsLoading && !avatarItems.length) { pane.appendChild(h('p', { class: 'small muted' }, 'Loading your Twin Avatar images…')); return pane; }
    if (!avatarItems.length) { pane.appendChild(h('p', { class: 'small muted' }, 'No Twin Avatar images found yet. Create one in Twin Avatar Studio or choose an emoji preset / upload an image.')); return pane; }

    pane.appendChild(h('div', { class: 'bi-avatar-grid' }, ...avatarItems.map((item) => {
      const selected = selectedAvatarId === item.id;
      const thumbSrc = isPortalTunneled && item.id
        ? `/portal/avatar-library/${encodeURIComponent(item.id)}/image?thumb=1`
        : withBase(item.thumbnailUrl);
      return h('button', {
        type: 'button', class: `bi-avatar-choice${selected ? ' is-selected' : ''}`, 'aria-pressed': selected ? 'true' : 'false',
        onclick: () => { selectedAvatarId = item.id; selectedAvatarUrl = thumbSrc; saveNotice = null; renderNotice(); renderActiveTab(); syncPreviewAndActions(); },
      }, h('img', { src: thumbSrc, alt: item.label || 'Avatar', loading: 'lazy' }), h('span', {}, item.label || 'Avatar'));
    })));
    if (avatarNext) {
      pane.appendChild(h('div', { class: 'bi-preset-foot' }, h('button', { type: 'button', class: 'btn small', disabled: avatarsLoading, onclick: () => { void loadAvatars(true); } }, avatarsLoading ? 'Loading…' : 'Load more')));
    }
    return pane;
  };

  const renderActiveTab = () => {
    updateTabButtons();
    if (!serverData?.supported) return;
    if (activeTab === 'upload') tabPanelsHost.replaceChildren(renderUploadTab());
    else if (activeTab === 'avatar') tabPanelsHost.replaceChildren(renderAvatarTab());
    else tabPanelsHost.replaceChildren(renderPresetTab());
  };

  const resetDraft = () => {
    revokeUploadUrl();
    draftName = serverData?.displayName ?? currentStatus.displayName ?? '';
    nameInput.value = draftName;
    selectedPreset = serverData?.presetSlug ?? null;
    uploadColorFile = uploadOutlineFile = selectedAvatarId = saveNotice = null;
    selectedAvatarUrl = '';
    activeTab = 'preset';
    renderNotice(); renderActiveTab(); syncPreviewAndActions();
  };

  const handleSave = async () => {
    if (!canSave()) return;
    saving = true; saveNotice = null; renderNotice(); syncPreviewAndActions();
    try {
      const mode = resolvedIconMode(), form = new FormData();
      form.set('displayName', draftName.trim());
      form.set('revision', serverData.revision);
      form.set('iconMode', mode);
      if (mode === 'preset' && selectedPreset) form.set('presetSlug', selectedPreset);
      if (mode === 'avatar' && selectedAvatarId) form.set('avatarJobId', selectedAvatarId);
      if (mode === 'upload') {
        if (uploadColorFile) form.set('iconColor', uploadColorFile, uploadColorFile.name);
        if (uploadOutlineFile) form.set('iconOutline', uploadOutlineFile, uploadOutlineFile.name);
      }
      const res = await fetch(withBase('/api/bot-identity'), { method: 'POST', body: form });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || data.ok === false) {
        saveNotice = { kind: 'err', text: data.error || `Save failed (HTTP ${res.status}).`, conflict: res.status === 409 };
        if (res.status === 409 && typeof data.revision === 'string') serverData.revision = data.revision;
        return;
      }
      revokeUploadUrl();
      uploadColorFile = uploadOutlineFile = selectedAvatarId = null;
      selectedAvatarUrl = '';
      serverData.displayName = data.bot?.displayName ?? draftName.trim();
      if (data.bot) { serverData.revision = data.bot.revision ?? serverData.revision; serverData.presetSlug = data.bot.presetSlug ?? null; }
      draftName = nameInput.value = serverData.displayName;
      selectedPreset = serverData.presetSlug ?? null;
      if (data.status) currentStatus = { ...currentStatus, ...data.status };

      const ver = data.bot?.teamsAppVersion || currentStatus.teamsApp?.latestVersion;
      saveNotice = data.changed === false
        ? { kind: 'ok', text: 'No changes to save.', showUploadSteps: false }
        : { kind: 'ok', showUploadSteps: true, text: ver ? `Saved. Console, Azure Bot Service and Relay now use “${serverData.displayName}”. Upload package v${ver} in Teams; Teams clients may still cache the old name on message headers and existing 1:1 chats for 24+ hours (see Upload steps for refresh tips).` : `Saved. Console, Azure Bot Service and Relay now use “${serverData.displayName}”. Upload the updated Teams zip; Teams clients may still cache the old name on message headers and existing 1:1 chats for 24+ hours (see Upload steps for refresh tips).` };
      showToast?.(data.changed === false ? 'No changes to save' : `Updated bot identity to “${serverData.displayName}”`);
      onSaved?.(currentStatus);
    } catch (err) {
      saveNotice = { kind: 'err', text: `Save failed: ${err.message || String(err)}` };
    } finally {
      saving = false; renderNotice(); renderActiveTab(); syncPreviewAndActions();
    }
  };

  nameInput.addEventListener('input', () => {
    draftName = nameInput.value;
    if (saveNotice?.kind === 'err') { saveNotice = null; renderNotice(); }
    syncPreviewAndActions();
  });
  personaInput.addEventListener('input', () => {
    draftPersona = personaInput.value;
    if (personaNotice) { personaNotice = null; renderPersonaNotice(); }
    syncPersonaActions();
    onDirtyChange?.(isDirty());
  });
  personaSaveBtn.addEventListener('click', () => { if (canSavePersona()) void persistPersona(draftPersona, false); });
  personaResetBtn.addEventListener('click', () => { void persistPersona('', true); });
  saveBtn.addEventListener('click', () => { void handleSave(); });
  resetBtn.addEventListener('click', resetDraft);

  const buildPersonaSection = () => {
    personaInput.maxLength = maxPersonaLen;
    personaInput.value = draftPersona;
    return h('div', { class: 'bi-field bi-persona-section', 'data-testid': 'bot-persona-editor' },
      h('label', { for: 'bi-bot-persona', class: 'bi-label' }, 'Bot persona ', h('span', { class: 'small muted', style: 'font-weight:400' }, '(local, optional)')),
      personaInput,
      h('div', { class: 'bi-field-meta' },
        h('span', { class: 'small muted' }, 'Replaces the default introduction on the next turn. Saved locally for this bot, even after updates or Forget. AI disclosure and safety rules still apply.'),
        personaCounter),
      personaErrorEl,
      personaNoticeBox,
      h('div', { class: 'bi-persona-actions' }, personaSaveBtn, personaResetBtn),
    );
  };

  const renderLoadedShell = () => {
    root.replaceChildren();
    const personaSection = buildPersonaSection();
    if (!serverData && !serverLoadError) {
      root.append(h('p', { class: 'small muted' }, 'Loading bot name and avatar options…'), personaSection);
      renderPersonaNotice();
      syncPersonaActions();
      return;
    }
    if (serverLoadError) {
      root.append(
        h('div', { class: 'bi-notice is-err' },
          makeTextEl('span', 'bi-notice-text', `Could not load cloud name/avatar settings: ${serverLoadError}`),
          h('span', { class: 'bi-notice-actions' }, h('button', { type: 'button', class: 'btn small', onclick: () => { void loadServerData(); } }, 'Retry')),
        ),
        personaSection,
      );
      renderPersonaNotice();
      syncPersonaActions();
      return;
    }
    if (!serverData.supported) {
      root.append(
        h('div', { class: 'bi-notice is-info' }, h('span', { class: 'bi-notice-text' }, 'This Relay version does not yet support editing bot name and avatar from Console. Use “Manage this bot in Portal ↗” below until the Relay is updated.')),
        personaSection,
      );
      renderPersonaNotice();
      syncPersonaActions();
      return;
    }
    maxNameLen = Number(serverData.maxDisplayNameLength) > 0 ? Number(serverData.maxDisplayNameLength) : DEFAULT_MAX_NAME;
    nameInput.maxLength = maxNameLen;
    nameInput.value = draftName;

    const previewStrip = h('div', { class: 'bi-preview' },
      h('div', { class: 'bi-preview-primary' }, previewLgWrap, h('div', { class: 'bi-preview-info' }, previewNameEl, previewMetaEl, previewStatusEl)),
      h('div', { class: 'bi-preview-minis' },
        h('div', { class: 'bi-mini-card' }, h('div', { class: 'bi-mini-label' }, 'Console top bar'),
          h('div', { class: 'bi-mini-console' }, miniConsoleImg, miniConsoleName, miniConsolePort, h('span', { class: 'bi-mini-bars', 'aria-hidden': 'true' }, h('i', {}), h('i', {}), h('i', { class: 'is-accent' })))),
        h('div', { class: 'bi-mini-card' }, h('div', { class: 'bi-mini-label' }, 'Teams chat · after zip upload'),
          h('div', { class: 'bi-mini-teams' }, miniTeamsImg, h('div', { class: 'bi-mini-teams-body' },
            h('div', { class: 'bi-mini-teams-head' }, miniTeamsName, h('span', { class: 'bi-bot-tag' }, 'Bot')),
            h('div', { class: 'bi-mini-teams-msg' }, 'Ready to help.'),
          ))),
      ),
    );

    const nameSection = h('div', { class: 'bi-field' },
      h('label', { for: 'bi-display-name', class: 'bi-label' }, 'Display name ', h('span', { class: 'bi-req' }, '*')),
      nameInput,
      h('div', { class: 'bi-field-meta' }, h('span', { class: 'small muted' }, 'Shown in Console, Teams chats and the app bar. English and 中文 supported.'), nameCounter),
      nameErrorEl,
    );

    tabButtons.clear();
    const tabDefs = [['preset', 'Emoji presets'], ['upload', 'Upload image'], ...(serverData.avatarEnabled ? [['avatar', 'Twin Avatar']] : [])];
    const tabList = h('div', { class: 'bi-tabs', role: 'tablist', 'aria-label': 'Avatar source' });
    const selectTab = (id) => { activeTab = id; renderActiveTab(); syncPreviewAndActions(); };
    tabDefs.forEach(([id, label], idx) => {
      const btn = h('button', {
        type: 'button', role: 'tab', class: 'bi-tab', 'data-tab': id, 'aria-selected': activeTab === id ? 'true' : 'false',
        onclick: () => selectTab(id),
        onkeydown: (ev) => {
          const nextIdx = ev.key === 'ArrowRight' ? (idx + 1) % tabDefs.length : ev.key === 'ArrowLeft' ? (idx - 1 + tabDefs.length) % tabDefs.length : ev.key === 'Home' ? 0 : ev.key === 'End' ? tabDefs.length - 1 : -1;
          if (nextIdx >= 0) { ev.preventDefault(); const [nextId] = tabDefs[nextIdx]; selectTab(nextId); tabButtons.get(nextId)?.focus(); }
        },
      }, label);
      tabButtons.set(id, btn);
      tabList.appendChild(btn);
    });

    const avatarSection = h('div', { class: 'bi-avatar-section' },
      h('div', { class: 'bi-subhead' }, h('span', { class: 'bi-label' }, 'Avatar'), h('span', { class: 'small muted' }, 'Teams color icon · 192 × 192')),
      tabList,
      tabPanelsHost,
    );

    root.append(previewStrip, noticeBox, nameSection, personaSection, avatarSection, h('div', { class: 'bi-footer' }, h('div', { class: 'bi-footer-actions' }, saveBtn, resetBtn), footerNote));
    renderNotice();
    renderPersonaNotice();
    renderActiveTab();
    syncPreviewAndActions();
  };

  const loadPersonaData = async () => {
    try {
      const data = await apiFetch('/api/bot-identity/persona');
      if (data?.ok !== true || typeof data.persona !== 'string') throw new Error('Invalid persona response.');
      maxPersonaLen = Number(data.maxLength) > 0 ? Number(data.maxLength) : DEFAULT_MAX_PERSONA;
      savedPersona = data.persona;
      personaNotice = null;
      draftPersona = savedPersona;
      personaInput.maxLength = maxPersonaLen;
      personaInput.value = draftPersona;
      personaLoaded = true;
    } catch (err) {
      personaLoaded = false;
      personaNotice = { kind: 'err', text: `Could not load local Bot persona: ${err.message || String(err)}` };
    }
    renderPersonaNotice();
    syncPersonaActions();
  };

  const loadServerData = async () => {
    serverData = null;
    serverLoadError = '';
    renderLoadedShell();
    try {
      const data = await apiFetch('/api/bot-identity');
      serverData = data;
      if (data.status) currentStatus = { ...currentStatus, ...data.status };
      if (data.supported) { draftName = data.displayName ?? currentStatus.displayName ?? ''; selectedPreset = data.presetSlug ?? null; }
    } catch (err) {
      serverLoadError = err.message || String(err);
    }
    renderLoadedShell();
  };

  void loadPersonaData();
  void loadServerData();
  return { reload: async () => { await Promise.all([loadPersonaData(), loadServerData()]); }, isDirty, destroy: revokeUploadUrl };
}

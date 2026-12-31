// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// TwinX Local Console — Self-hosted 4-step onboarding checklist.
// Pure-DOM rendering via presentation.js aligned with Fluent 2 tokens in styles-base.css.

import { h } from './presentation.js';
import { createOnboardingSecurityModePicker } from './security-mode.js';

/**
 * Return true only when real inbound Teams user message activity has been
 * observed (a confirmed Teams user message or bot reply), never for empty
 * bot-added conversation rows or system/schedule/local synthetic events.
 */
export function hasRealTeamsActivity(status = {}, conversations = null) {
  if (Number(status?.replyCount ?? 0) > 0) return true;
  if (!Array.isArray(conversations)) return false;
  return conversations.some((conv) => Number(conv?.inboundUserMessageCount ?? 0) > 0);
}

/**
 * Compute the 4-step self-hosted onboarding checklist state from `/api/status`
 * and `/api/env-readiness` snapshots.
 */
export function computeOnboardingSteps(status = {}, readiness = null, opts = {}) {
  const cfgLoaded = Boolean(status?.cfgLoaded);
  const signedIn = Boolean(status?.signedIn || status?.signedInAs);
  const relayConnected = Boolean(status?.relayConnected);
  const hasActivity = Boolean(opts?.hasConversations) || Number(status?.replyCount ?? 0) > 0;

  // Step 1: Import twin-bundle.zip (or connect an account bot)
  const step1 = cfgLoaded
    ? {
        id: 'bundle',
        number: 1,
        title: 'Import twin-bundle.zip',
        state: 'ready',
        badge: 'Done',
        detail: status.displayName
          ? `Configured for ${status.displayName}.`
          : 'Bot configuration loaded.',
      }
    : {
        id: 'bundle',
        number: 1,
        title: 'Import twin-bundle.zip',
        state: 'current',
        badge: 'Next step',
        detail: 'Select the twin-bundle.zip downloaded from your TwinX Portal (or connect a listed bot below).',
      };

  // Step 2: Microsoft Entra MSAL sign-in
  // When /api/env-readiness has probed azure token health, trust readiness.azure.ok
  // over any optimistic initial status.signedInAs seeded before getToken() completes.
  let step2;
  if (!cfgLoaded) {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'pending',
      badge: 'Waiting',
      detail: 'Native Microsoft Entra sign-in (Windows WAM or browser loopback PKCE) unlocks after importing a bundle.',
      canSignIn: false,
    };
  } else if (readiness?.azure && readiness.azure.ok === false) {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'action',
      badge: 'Action needed',
      detail: readiness.azure.detail || 'Complete native Microsoft Entra sign-in to connect to your Relay.',
      recover: readiness.azure.recover || null,
      canSignIn: Boolean(status?.interactiveAuthAvailable),
    };
  } else if (readiness?.azure?.ok === true || (signedIn && relayConnected)) {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'ready',
      badge: 'Ready',
      detail: status.signedInAs
        ? `Signed in as ${status.signedInAs}.`
        : (readiness?.azure?.detail || 'Microsoft Entra token verified.'),
      canSignIn: false,
    };
  } else if (readiness === null) {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'checking',
      badge: 'Checking…',
      detail: 'Checking Microsoft Entra sign-in state…',
      canSignIn: Boolean(status?.interactiveAuthAvailable),
    };
  } else if (signedIn) {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'ready',
      badge: 'Ready',
      detail: status.signedInAs ? `Signed in as ${status.signedInAs}.` : 'Signed in.',
      canSignIn: false,
    };
  } else {
    step2 = {
      id: 'auth',
      number: 2,
      title: 'Sign in with Microsoft Entra',
      state: 'action',
      badge: 'Action needed',
      detail: readiness?.azure?.detail || 'Complete native Microsoft Entra sign-in to connect to your Relay.',
      recover: readiness?.azure?.recover || null,
      canSignIn: Boolean(status?.interactiveAuthAvailable),
    };
  }

  // Step 3: Local Copilot CLI verification (runs immediately, even pre-onboard)
  let step3;
  if (readiness === null) {
    step3 = {
      id: 'copilot',
      number: 3,
      title: 'Verify local Copilot CLI',
      state: 'checking',
      badge: 'Checking…',
      detail: 'Checking local Copilot CLI installation…',
    };
  } else if (readiness?.copilot?.ok) {
    step3 = {
      id: 'copilot',
      number: 3,
      title: 'Verify local Copilot CLI',
      state: 'ready',
      badge: 'Ready',
      detail: readiness.copilot.detail ? `Copilot CLI ${readiness.copilot.detail}.` : 'Copilot CLI ready.',
    };
  } else {
    step3 = {
      id: 'copilot',
      number: 3,
      title: 'Verify local Copilot CLI',
      state: 'action',
      badge: 'Action needed',
      detail: readiness?.copilot?.detail || 'Local Copilot CLI needs installation or repair.',
      recover: readiness?.copilot?.recover || null,
    };
  }

  // Step 4: Upload Teams .zip and send first message
  let step4;
  if (!cfgLoaded) {
    step4 = {
      id: 'teams',
      number: 4,
      title: 'Upload Teams .zip & start first chat',
      state: 'pending',
      badge: 'Waiting',
      detail: 'Upload your bot package in Microsoft Teams (Apps → Manage your apps → Upload a custom app), then send a message.',
    };
  } else if (relayConnected && hasActivity) {
    step4 = {
      id: 'teams',
      number: 4,
      title: 'Upload Teams .zip & start first chat',
      state: 'ready',
      badge: 'Ready',
      detail: 'Relay is connected and your bot has handled Teams activity.',
    };
  } else if (relayConnected) {
    step4 = {
      id: 'teams',
      number: 4,
      title: 'Upload Teams .zip & start first chat',
      state: 'current',
      badge: 'Next step',
      detail: 'Relay is connected. Upload the Teams .zip in Microsoft Teams and send a message to register your first conversation.',
    };
  } else {
    step4 = {
      id: 'teams',
      number: 4,
      title: 'Upload Teams .zip & start first chat',
      state: 'pending',
      badge: 'Waiting',
      detail: 'Finish sign-in and wait for Relay to connect, then upload the Teams .zip and message your bot in Teams.',
    };
  }

  const steps = [step1, step2, step3, step4];
  const completedCount = steps.filter((s) => s.state === 'ready').length;
  return {
    steps,
    completedCount,
    totalCount: steps.length,
    allReady: completedCount === steps.length,
  };
}

function pillClassForStep(state) {
  if (state === 'ready') return 'ok';
  if (state === 'action') return 'bad';
  if (state === 'current') return 'warn';
  return '';
}

/**
 * Render the 4-step self-hosted onboarding checklist with accessible status
 * lights, text badges, and inline recovery/sign-in/upload controls.
 */
export function buildOnboardingChecklist({
  status = {},
  readiness = null,
  hasConversations = false,
  onRefresh,
  onSignIn,
  onOpenUploadSteps,
  portalZipUrl = null,
  wireExternalLink,
  showToast,
  headingTag = 'h2',
  title = 'Self-hosted setup checklist',
} = {}) {
  const model = computeOnboardingSteps(status, readiness, { hasConversations });
  const headingId = `onboarding-checklist-title-${Math.random().toString(36).slice(2, 8)}`;

  const headerRight = h('div', { class: 'onboarding-checklist-meta' },
    h('span', {
      class: `status-pill ${model.allReady ? 'ok' : ''}`,
      role: 'status',
      'aria-live': 'polite',
    }, `${model.completedCount} / ${model.totalCount} ready`),
    onRefresh
      ? h('button', { type: 'button', class: 'small ghost', onclick: () => onRefresh() }, 'Re-check')
      : null,
  );

  const list = h('ol', { class: 'onboarding-stepper', 'aria-label': 'Self-hosted setup steps' });

  for (const step of model.steps) {
    const actions = [];

    if (step.id === 'auth' && step.canSignIn && step.state !== 'ready' && onSignIn) {
      const signInBtn = h('button', {
        type: 'button',
        class: 'small primary',
        'data-action': 'onboarding-entra-signin',
      }, 'Sign in with Microsoft');
      signInBtn.addEventListener('click', () => onSignIn(signInBtn));
      actions.push(signInBtn);
    }

    if (step.recover) {
      const copyBtn = h('button', {
        type: 'button',
        class: 'small onboarding-recover-btn',
        title: 'Copy recovery command',
      }, 'Copy command');
      copyBtn.addEventListener('click', () => {
        navigator.clipboard?.writeText(step.recover).then(
          () => showToast?.('Recovery command copied'),
          () => showToast?.('Could not copy command', { error: true }),
        );
      });
      actions.push(h('div', { class: 'onboarding-recover-row' },
        h('code', { class: 'mono onboarding-recover-code' }, step.recover),
        copyBtn));
    }

    if (step.id === 'teams' && status?.cfgLoaded) {
      if (portalZipUrl) {
        const zipLink = h('a', {
          href: portalZipUrl,
          target: '_blank',
          rel: 'noopener',
          class: step.state === 'current' ? 'primary-link small' : 'btn small',
        }, 'Download Teams zip ↗');
        if (wireExternalLink) wireExternalLink(zipLink);
        actions.push(zipLink);
      }
      if (onOpenUploadSteps) {
        actions.push(h('button', {
          type: 'button',
          class: 'small secondary',
          onclick: () => onOpenUploadSteps(status),
        }, 'Upload steps'));
      }
      if (step.state === 'ready' || step.state === 'current') {
        actions.push(h('a', { href: '#/conversations', class: 'small onboarding-step-link' }, 'Open Conversations →'));
      }
    }

    list.appendChild(h('li', {
      class: `onboarding-step onboarding-step--${step.state}`,
      'data-step': step.id,
      'data-state': step.state,
    },
      h('span', { class: 'onboarding-step-marker', 'aria-hidden': 'true' },
        step.state === 'ready' ? '✓' : String(step.number)),
      h('div', { class: 'onboarding-step-body' },
        h('div', { class: 'onboarding-step-head' },
          h('strong', { class: 'onboarding-step-title' }, step.title),
          h('span', { class: `status-pill ${pillClassForStep(step.state)}` },
            h('span', { class: `onboarding-dot onboarding-dot--${step.state}`, 'aria-hidden': 'true' }),
            step.badge),
        ),
        h('p', { class: 'small muted onboarding-step-detail' }, step.detail),
        actions.length ? h('div', { class: 'onboarding-step-actions' }, ...actions) : null,
      ),
    ));
  }

  return h('section', {
    class: 'onboarding-checklist',
    'aria-labelledby': headingId,
    'data-onboarding-checklist': 'true',
  },
    h('div', { class: 'onboarding-checklist-head' },
      h(headingTag, { id: headingId }, title),
      headerRight),
    list,
  );
}

/**
 * Full-page unconfigured onboarding view (`!status.cfgLoaded`):
 * 4-step self-hosted checklist with live readiness check + bundle zip import
 * + optional inline cloud bot picker + collapsed data-folder migration.
 */
export function renderOnboardingScreen({
  main,
  status,
  get,
  withBase,
  portalUrlFromStatus,
  portalBotUrlFromStatus,
  wireExternalLink,
  setUnconfiguredChrome,
  updatePortalLink,
  applyInstanceLabel,
  showToast,
  onConfigured,
  onOpenUploadSteps,
}) {
  const page = h('div', { class: 'page console-page onboarding-page' });
  const card = h('section', { class: 'onboarding-card', 'aria-labelledby': 'onboarding-title' });
  const checklistHost = h('div', { class: 'onboarding-checklist-host', id: 'onboarding-checklist-host' });
  const list = h('div', { class: 'cloud-onboard-list', id: 'onboarding-bot-list' });
  const refreshBtn = h('button', { type: 'button', class: 'small ghost', id: 'onboarding-refresh-btn' }, 'Refresh');
  const portalUrl = portalUrlFromStatus(status);
  let connecting = false;
  let currentReadiness = null;

  card.appendChild(h('div', { class: 'onboarding-head' },
    h('div', {},
      h('h1', { id: 'onboarding-title' }, 'Connect a bot'),
      h('p', { class: 'muted onboarding-sub' },
        'Follow the 4-step self-hosted checklist to connect this local TwinX agent to Microsoft Teams.')),
    refreshBtn));

  const paintChecklist = () => {
    checklistHost.replaceChildren(buildOnboardingChecklist({
      status,
      readiness: currentReadiness,
      onRefresh: () => void loadReadiness(),
      onOpenUploadSteps,
      portalZipUrl: portalBotUrlFromStatus?.(status, 'teams-zip') || null,
      wireExternalLink,
      showToast,
    }));
  };

  const loadReadiness = async () => {
    currentReadiness = null;
    paintChecklist();
    try {
      const r = await get('/api/env-readiness', { cache: 'no-store' });
      if (!checklistHost.isConnected) return;
      currentReadiness = r;
      paintChecklist();
    } catch (err) {
      if (!checklistHost.isConnected) return;
      currentReadiness = {
        copilot: { ok: false, detail: `check failed: ${err.message}` },
        azure: { ok: false, detail: `check failed: ${err.message}` },
      };
      paintChecklist();
    }
  };

  card.appendChild(checklistHost);
  paintChecklist();

  let submitBtn = null;
  let fileInput = null;
  const syncActionGates = () => {
    const ready = securityPicker.isReady();
    if (!connecting) {
      list.querySelectorAll('button').forEach((button) => {
        button.disabled = !ready;
        button.title = ready ? '' : 'Confirm the Security Mode acknowledgement above first';
      });
    }
    if (submitBtn && fileInput) {
      submitBtn.disabled = !fileInput.files?.length || !ready;
      submitBtn.title = ready ? '' : 'Confirm the Security Mode acknowledgement above first';
    }
  };
  const securityPicker = createOnboardingSecurityModePicker({ onChange: syncActionGates });
  card.appendChild(securityPicker.element);

  const waitForUiMounted = async (initialStatus) => {
    if (initialStatus?.uiMounted) return;
    const deadline = Date.now() + 8000;
    while (Date.now() < deadline) {
      await new Promise((resolve) => setTimeout(resolve, 250));
      try {
        const next = await get('/api/status');
        if (next?.uiMounted || next?.lastConnectError) return;
      } catch { /* retry until runtime finishes mounting */ }
    }
  };

  const setConnectButtonsDisabled = (disabled) => {
    const ready = securityPicker.isReady();
    list.querySelectorAll('button').forEach((button) => { button.disabled = disabled || !ready; });
    refreshBtn.disabled = disabled;
  };

  const connect = async (bot, btn) => {
    if (connecting) return;
    if (!securityPicker.isReady()) {
      showToast('Confirm the Security Mode acknowledgement above before connecting.', { error: true });
      return;
    }
    connecting = true;
    setConnectButtonsDisabled(true);
    btn.textContent = 'Connecting…';
    try {
      const res = await fetch(withBase('/api/cloud-onboard'), {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'accept': 'application/json' },
        body: JSON.stringify({
          botAppId: bot.botAppId,
          relayBaseUrl: bot.relayBaseUrl,
          ...securityPicker.getSelection(),
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      await waitForUiMounted(data.status);
      setUnconfiguredChrome(false);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      await applyInstanceLabel(data.status);
      showToast(`connected to ${bot.displayName}`);
      if (data.shortcuts?.length) showToast('desktop shortcut created');
      await onConfigured();
    } catch (err) {
      connecting = false;
      setConnectButtonsDisabled(false);
      btn.textContent = 'Connect';
      showToast(`connect failed: ${err.message}`, { error: true });
    }
  };

  // Bundle zip import + folder migration options. Zip section opens automatically
  // when cloud bot discovery is unavailable or empty (standard self-hosted flow).
  const alternatives = h('div', { class: 'onboarding-alternatives' });

  const zipDetails = h('details', { class: 'onboarding-alt', id: 'onboarding-zip-section', open: true },
    h('summary', {}, 'Import twin-bundle.zip (self-hosted default)'));
  const zipBody = h('div', { class: 'onboarding-alt-body' });
  const portalLabel = portalUrl
    ? h('a', { href: portalUrl, target: '_blank', rel: 'noopener' }, 'TwinX Portal')
    : 'TwinX Portal';
  if (portalUrl && portalLabel instanceof HTMLElement) wireExternalLink(portalLabel);
  zipBody.appendChild(h('p', {},
    'Select the ', h('code', {}, 'twin-bundle.zip'),
    ' you downloaded from your ', portalLabel,
    ' to connect this local agent to your bot.'));
  fileInput = h('input', {
    type: 'file',
    accept: '.zip,application/zip',
    id: 'settings-bundle-input',
    'aria-label': 'Select twin-bundle.zip file',
  });
  submitBtn = h('button', { type: 'button', class: 'primary', disabled: true }, 'Import bundle');
  fileInput.addEventListener('change', () => {
    syncActionGates();
  });
  submitBtn.addEventListener('click', async () => {
    if (!fileInput.files?.[0]) return;
    if (!securityPicker.isReady()) {
      showToast('Confirm the Security Mode acknowledgement above before importing.', { error: true });
      return;
    }
    submitBtn.disabled = true;
    submitBtn.textContent = 'Importing…';
    try {
      const fd = new FormData();
      fd.append('bundle', fileInput.files[0]);
      const sel = securityPicker.getSelection();
      fd.append('securityMode', sel.securityMode);
      if (sel.acknowledgeMessageChecksCost) fd.append('acknowledgeMessageChecksCost', 'true');
      if (sel.acknowledgeAllUpRisk) fd.append('acknowledgeAllUpRisk', 'true');
      const res = await fetch(withBase('/api/onboard'), {
        method: 'POST',
        headers: { 'accept': 'application/json' },
        body: fd,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      await waitForUiMounted(data.status);
      setUnconfiguredChrome(false);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      await applyInstanceLabel(data.status);
      showToast('bundle imported');
      await onConfigured();
    } catch (err) {
      submitBtn.disabled = false;
      submitBtn.textContent = 'Import bundle';
      showToast(`onboard failed: ${err.message}`, { error: true });
      syncActionGates();
    }
  });
  zipBody.appendChild(h('div', { class: 'form-row' }, fileInput, submitBtn));
  zipDetails.appendChild(zipBody);
  alternatives.appendChild(zipDetails);

  const migrateDetails = h('details', { class: 'onboarding-alt', id: 'onboarding-migrate-section' },
    h('summary', {}, 'Or migrate from an existing data folder'));
  const migrateBody = h('div', { class: 'onboarding-alt-body' });
  migrateBody.appendChild(h('p', {},
    'Moving from another checkout? Enter the path to your old data folder (e.g. ',
    h('code', {}, 'C:\\path\\to\\data'),
    ') and TwinX will copy every bot\u2019s config and database into this install.'));
  const pathInput = h('input', {
    type: 'text',
    placeholder: 'C:\\path\\to\\data',
    id: 'settings-import-path',
    'aria-label': 'Existing data folder path',
    style: 'flex:1;min-width:16rem',
  });
  const importBtn = h('button', { type: 'button', class: 'primary', disabled: true }, 'Import from folder');
  pathInput.addEventListener('input', () => {
    importBtn.disabled = !pathInput.value.trim();
  });
  importBtn.addEventListener('click', async () => {
    const sourcePath = pathInput.value.trim();
    if (!sourcePath) return;
    importBtn.disabled = true;
    importBtn.textContent = 'Importing…';
    try {
      const res = await fetch(withBase('/api/import-data-dir'), {
        method: 'POST',
        headers: { 'content-type': 'application/json', 'accept': 'application/json' },
        body: JSON.stringify({ sourcePath }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data.error || `HTTP ${res.status}`);
      updatePortalLink(document.getElementById('portal-external-link'), data.status);
      const lines = (data.imported || []).map((b) => `${b.displayName || b.botAppId.slice(0, 8)}: ${b.status}`);
      showToast(`import: ${lines.join('; ') || 'nothing'}`);
      if (data.note) showToast(data.note);
      if (data.status?.cfgLoaded) {
        setUnconfiguredChrome(false);
        await applyInstanceLabel(data.status);
      }
      await onConfigured();
    } catch (err) {
      importBtn.disabled = false;
      importBtn.textContent = 'Import from folder';
      showToast(`import failed: ${err.message}`, { error: true });
    }
  });
  migrateBody.appendChild(h('div', { class: 'form-row' }, pathInput, importBtn));
  migrateDetails.appendChild(migrateBody);
  alternatives.appendChild(migrateDetails);

  const cloudSection = h('div', { class: 'onboarding-cloud-section' },
    h('h2', { class: 'onboarding-section-heading' }, 'Or connect a bot from your Relay'),
    list);

  const loadBots = async () => {
    refreshBtn.disabled = true;
    list.replaceChildren(h('p', { class: 'muted small' }, 'Checking Relay for registered bots…'));
    let data;
    try {
      data = await get('/api/cloud-bots');
    } catch (err) {
      if (!list.isConnected) return;
      list.replaceChildren(
        h('p', { class: 'muted small' },
          'Relay bot discovery is not configured (', err.message, '). Import ',
          h('code', {}, 'twin-bundle.zip'), ' above, or set ',
          h('code', {}, 'TWIN_RELAY_BOOTSTRAP_URL'), ' and ',
          h('code', {}, 'TWIN_PORTAL_SCOPE'), ' and click Refresh.'),
      );
      zipDetails.open = true;
      refreshBtn.disabled = false;
      return;
    }
    if (!list.isConnected) return;
    list.replaceChildren();
    for (const relayError of data.relayErrors || []) {
      list.appendChild(h('p', { class: 'bad small' },
        `${relayError.baseUrl} unavailable — ${relayError.error}`));
    }
    if (!data.bots?.length) {
      const portalLink = portalUrl
        ? h('a', { href: portalUrl, target: '_blank', rel: 'noopener' }, 'TwinX Portal')
        : 'TwinX Portal';
      if (portalUrl && portalLink instanceof HTMLElement) wireExternalLink(portalLink);
      list.appendChild(h('p', { class: 'muted small' },
        'No bots are registered to your account yet. Create one in the ', portalLink,
        ' first, or import a ', h('code', {}, 'twin-bundle.zip'), ' above.'));
      zipDetails.open = true;
      refreshBtn.disabled = false;
      return;
    }
    zipDetails.open = false;
    for (const bot of data.bots) {
      const created = bot.createdAt ? new Date(bot.createdAt).toLocaleDateString() : null;
      const btn = h('button', { type: 'button', class: 'primary', disabled: !securityPicker.isReady() }, 'Connect');
      btn.addEventListener('click', () => connect(bot, btn));
      list.appendChild(h('div', { class: 'cloud-onboard-row' },
        h('div', {},
          h('div', { class: 'cloud-onboard-name' }, bot.displayName,
            bot.online ? h('span', { class: 'cloud-onboard-inuse' }, 'in use') : null),
          h('div', { class: 'muted small' },
            h('code', {}, bot.botAppId.slice(0, 8)),
            created ? ` · created ${created}` : '',
            ` · ${new URL(bot.relayBaseUrl).hostname}`)),
        btn));
    }
    refreshBtn.disabled = false;
    syncActionGates();
  };

  refreshBtn.addEventListener('click', () => {
    void loadReadiness();
    void loadBots();
  });

  card.appendChild(alternatives);
  card.appendChild(cloudSection);
  page.appendChild(card);
  main.appendChild(page);
  void loadReadiness();
  void loadBots();
}

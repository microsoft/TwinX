// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h } from './presentation.js';

const PRESET_STOPS = [
  { id: 'sandbox', label: 'Sandbox', hint: 'OS Sandbox with default-deny egress; external tools locked off' },
  { id: 'recommended', label: 'Recommended', hint: 'Balanced workspace tools with guardrails in shared spaces' },
  { id: 'all-up', label: 'All-Up', hint: 'Maximum autonomy across 1:1 and shared spaces' },
];

const ROW_DETAILS = {
  sandbox: {
    hover: 'OS-level command & local MCP confinement (MXC / Seatbelt / bwrap) with default-deny outbound network.',
    detail: 'Runs shell commands and local stdio MCP servers inside an OS container with outbound and local network blocked by default. While enabled, incompatible external capabilities (Config Discovery, WorkIQ, Connectors, Browser/Computer Use) are hard-locked off.',
    linkLabel: null,
    settingHash: null,
  },
  configDiscovery: {
    hover: 'Load local ~/.copilot/ MCP servers, plugins, and workspace .mcp.json configs.',
    detail: 'Controls whether Copilot CLI discovers user-level (~/.copilot/) MCP servers, plugins, and repository configs (.mcp.json). Locked off while OS Sandbox is enabled.',
    linkLabel: null,
    settingHash: null,
  },
  workiq: {
    hover: 'Access your Microsoft 365 data (emails, chats, calendar, SharePoint/OneDrive) via WorkIQ MCP.',
    detail: 'Runs under your own M365 identity. Remains opt-in per conversation in Owner 1:1; Recommended keeps shared spaces off while All-Up enables shared spaces too. Locked off in Sandbox.',
    linkLabel: 'Manage WorkIQ default →',
    settingHash: '#/settings?setting=workiq',
  },
  externalTools: {
    hover: 'Which tools non-owner callers in shared group chats and channels are allowed to trigger.',
    detail: 'Applies only to non-owner callers in shared spaces (your Owner 1:1 is unaffected). Chat only allows no tools; Limited allows read/edit file tools without shell; All tools includes shell.',
    linkLabel: 'Per-user exceptions & roles →',
    settingHash: '#/users',
  },
  aiReplyCheck: {
    hover: 'Independent AI review of outbound replies in shared chats before sending (Outbound RAI).',
    detail: 'Reviews draft replies in shared spaces for privacy and safety leaks before posting. Owner 1:1 is always exempt. Uses additional Copilot credits when enabled.',
    linkLabel: 'Reviewer model & audit history →',
    settingHash: '#/settings?setting=message-checks',
  },
};

function presetDraft(modeId) {
  if (modeId === 'sandbox') {
    return {
      sandbox: true,
      enableConfigDiscovery: false,
      sharedWorkiq: false,
      externalTools: 'none',
      aiReplyCheck: 'on-retry',
    };
  }
  if (modeId === 'recommended') {
    return {
      sandbox: false,
      enableConfigDiscovery: true,
      sharedWorkiq: false,
      externalTools: 'limited',
      aiReplyCheck: 'on-retry',
    };
  }
  return {
    sandbox: false,
    enableConfigDiscovery: true,
    sharedWorkiq: true,
    externalTools: 'all',
    aiReplyCheck: 'off',
  };
}

function matchDraftToPreset(d, strictSandbox = true) {
  if (!d) return 'custom';
  if (
    d.sandbox
    && strictSandbox
    && !d.enableConfigDiscovery
    && !d.sharedWorkiq
    && d.externalTools === 'none'
    && d.aiReplyCheck === 'on-retry'
  ) {
    return 'sandbox';
  }
  if (
    !d.sandbox
    && d.enableConfigDiscovery
    && !d.sharedWorkiq
    && d.externalTools === 'limited'
    && d.aiReplyCheck === 'on-retry'
  ) {
    return 'recommended';
  }
  if (
    !d.sandbox
    && d.enableConfigDiscovery
    && d.sharedWorkiq
    && d.externalTools === 'all'
    && d.aiReplyCheck === 'off'
  ) {
    return 'all-up';
  }
  return 'custom';
}

function presetIndex(id) {
  return PRESET_STOPS.findIndex((s) => s.id === id);
}

function cloneDraft(d) {
  return d ? { ...d } : null;
}

const ONBOARDING_MODE_GUIDANCE = {
  sandbox: {
    badge: 'Restricted · Local only',
    bestFor: 'Only suited for restricted local tasks (e.g. local file search).',
    summary: 'OS Sandbox isolates all external operations — outbound & local network, WorkIQ (M365), Browser/Computer Use, and local Config Discovery are locked off; shared chats stay Chat only with AI Reply Check (On + retry).',
    raiDisclosure: 'AI Reply Check reviews shared-chat replies using full-history fork context and authorization records with retry (uses additional Copilot credits; Owner 1:1 exempt).',
    consentKind: 'sandbox',
    consentLabel: 'Use Sandbox mode (isolate all external operations; local workspace tasks only)',
  },
  recommended: {
    badge: 'Recommended',
    bestFor: 'Best for everyday personal & team productivity with safety guardrails.',
    summary: 'OS Sandbox off; unlocks local Config Discovery and opt-in Owner 1:1 tools; shared chats stay protected with Limited tools (no shell) + AI Reply Check (On + retry).',
    raiDisclosure: 'AI Reply Check reviews shared-chat replies using full-history fork context and authorization records with retry (uses additional Copilot credits; Owner 1:1 exempt).',
    consentKind: null,
  },
  'all-up': {
    badge: 'Full autonomy',
    bestFor: 'Best for trusted personal or team workflows needing unrestricted tools everywhere.',
    summary: 'OS Sandbox off; enables shared WorkIQ & All tools (including shell) in shared chats; AI Reply Check off.',
    raiDisclosure: null,
    consentKind: 'risk',
    consentLabel: 'Confirm All-Up risk (shell tools & no AI Reply Check in shared chats)',
  },
};

export function createOnboardingSecurityModePicker({ onChange } = {}) {
  const box = h('section', {
    class: 'sm-onboard-box',
    id: 'onboarding-security-mode',
    'aria-label': 'Starting Security Mode',
  });

  let selectedMode = 'sandbox';
  let ackSandbox = false;
  let ackAllUp = false;

  const isReady = () => {
    if (selectedMode === 'sandbox') return ackSandbox;
    if (selectedMode === 'all-up') return ackAllUp;
    return true;
  };

  const getSelection = () => ({
    securityMode: selectedMode,
    ...(selectedMode === 'sandbox' || selectedMode === 'recommended' ? { acknowledgeMessageChecksCost: true } : {}),
    ...(selectedMode === 'all-up' && ackAllUp ? { acknowledgeAllUpRisk: true } : {}),
  });

  const notify = () => {
    onChange?.({ mode: selectedMode, ready: isReady(), selection: getSelection() });
  };

  const render = () => {
    const idx = presetIndex(selectedMode);
    const guide = ONBOARDING_MODE_GUIDANCE[selectedMode];

    const tray = h('div', {
      class: `sm-v2-tray is-${selectedMode}`,
      role: 'radiogroup',
      'aria-label': 'Starting Security Mode',
    });
    tray.appendChild(h('div', {
      class: 'sm-v2-puck',
      style: `transform:translateX(${Math.max(0, idx) * 100}%)`,
      'aria-hidden': 'true',
    }));

    for (const stop of PRESET_STOPS) {
      const isSelected = selectedMode === stop.id;
      const isRec = stop.id === 'recommended';
      tray.appendChild(h('button', {
        type: 'button',
        role: 'radio',
        'aria-checked': String(isSelected),
        class: `sm-v2-btn${isSelected ? ' is-selected' : ''}${isRec ? ' is-recommended-highlight' : ''}`,
        'data-stop': stop.id,
        title: stop.hint,
        onclick: () => {
          if (selectedMode === stop.id) return;
          selectedMode = stop.id;
          ackSandbox = false;
          ackAllUp = false;
          render();
          notify();
        },
      },
        h('span', { class: 'sm-v2-label' }, stop.label)));
    }

    tray.addEventListener('keydown', (e) => {
      if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
        e.preventDefault();
        selectedMode = PRESET_STOPS[Math.min(2, idx + 1)].id;
        ackSandbox = false;
        ackAllUp = false;
        render();
        notify();
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        selectedMode = PRESET_STOPS[Math.max(0, idx - 1)].id;
        ackSandbox = false;
        ackAllUp = false;
        render();
        notify();
      }
    });

    let consentEl = null;
    if (guide.consentKind === 'sandbox') {
      const cb = h('input', { type: 'checkbox', checked: ackSandbox });
      cb.addEventListener('change', () => { ackSandbox = cb.checked; notify(); });
      consentEl = h('label', { class: 'security-mode-consent sm-onboard-consent' },
        cb,
        h('span', {}, guide.consentLabel));
    } else if (guide.consentKind === 'risk') {
      const cb = h('input', { type: 'checkbox', checked: ackAllUp });
      cb.addEventListener('change', () => { ackAllUp = cb.checked; notify(); });
      consentEl = h('label', { class: 'security-mode-consent is-risk sm-onboard-consent' },
        cb,
        h('span', {}, guide.consentLabel));
    }

    const guideBox = h('div', { class: `sm-onboard-guide is-${selectedMode}` },
      h('div', { class: 'sm-onboard-guide-top' },
        h('span', { class: `sm-preview-pill is-${selectedMode}` },
          h('span', { class: 'sm-preview-dot', 'aria-hidden': 'true' }),
          guide.badge),
        h('strong', { class: 'sm-onboard-bestfor' }, guide.bestFor)),
      h('p', { class: 'sm-onboard-summary' }, guide.summary),
      guide.raiDisclosure ? h('p', { class: 'sm-onboard-summary muted' }, guide.raiDisclosure) : null,
      consentEl);

    box.replaceChildren(
      h('div', { class: 'sm-onboard-head' },
        h('span', { class: 'sm-onboard-title' }, 'Security Mode'),
        h('span', { class: 'muted small' }, 'Change anytime in Settings → Security')),
      tray,
      guideBox,
    );
  };

  render();
  return { element: box, getSelection, isReady };
}

export function createSecurityModePreview({ get }) {
  const box = h('section', {
    class: 'card sm-overview-preview',
    'aria-label': 'Security Mode summary',
  });

  const summaryText = (status) => {
    const mode = status?.currentMode || 'custom';
    if (mode === 'sandbox') return 'OS Sandbox On · External tools locked off · Shared: Chat only';
    if (mode === 'recommended') return 'OS Sandbox Off · Config Discovery On · Shared: Limited + AI check';
    if (mode === 'all-up') return 'OS Sandbox Off · Shared WorkIQ & All tools · AI check Off';
    const d = status?.currentDraft;
    if (!d) return 'Custom security settings active.';
    const parts = [
      d.sandbox ? 'OS Sandbox On' : 'OS Sandbox Off',
      d.externalTools === 'none' ? 'Shared: Chat only' : d.externalTools === 'limited' ? 'Shared: Limited tools' : d.externalTools === 'all' ? 'Shared: All tools' : 'Shared: Custom tools',
      d.aiReplyCheck === 'off' ? 'AI check Off' : 'AI check On',
    ];
    return parts.join(' · ');
  };

  const render = (status) => {
    if (!status) {
      box.replaceChildren(
        h('div', { class: 'sm-preview-left' },
          h('strong', {}, 'Security Mode'),
          h('span', { class: 'muted small' }, 'Loading…')),
        h('a', { class: 'small sm-preview-link', href: '#/settings?section=security' }, 'Manage in Security →'));
      return;
    }
    const mode = status.currentMode || 'custom';
    const label = mode === 'sandbox' ? 'Sandbox' : mode === 'recommended' ? 'Recommended' : mode === 'all-up' ? 'All-Up' : 'Custom';
    box.replaceChildren(
      h('div', { class: 'sm-preview-left' },
        h('span', { class: 'sm-preview-title' }, 'Security Mode'),
        h('span', { class: `sm-preview-pill is-${mode}` },
          h('span', { class: 'sm-preview-dot', 'aria-hidden': 'true' }),
          label),
        h('span', { class: 'sm-preview-desc muted small' }, summaryText(status))),
      h('a', { class: 'sm-preview-link small', href: '#/settings?section=security' }, 'Manage in Security →'));
  };

  const refresh = async () => {
    try {
      render(await get('/api/twin/security-mode'));
    } catch {
      render(null);
    }
  };

  render(null);
  void refresh();
  return { element: box, refresh };
}

export function createSecurityModeSection({ get, post, showToast, onApplied }) {
  const root = h('section', {
    class: 'card settings-mode-card security-mode-card',
    id: 'setting-security-mode',
    'data-setting': 'security-mode',
    'aria-labelledby': 'security-mode-title',
  });
  const head = h('div', { class: 'security-mode-head settings-mode-heading' },
    h('h2', { id: 'security-mode-title' }, 'Security Mode'));
  const content = h('div', { class: 'security-mode-content' });
  root.append(head, content);

  let state = null;
  let draft = null;
  let selectedPreset = null;
  let compareOpen = false;
  let expandedRowKey = null;
  let ackAllUp = false;
  let busy = false;

  const updateDraft = (patch) => {
    if (!draft || busy) return;
    const next = { ...draft, ...patch };
    if (next.sandbox) {
      next.enableConfigDiscovery = false;
      next.sharedWorkiq = false;
    }
    draft = next;
    selectedPreset = null;
    ackAllUp = false;
    compareOpen = true;
    render();
  };

  const render = () => {
    if (!state || !draft) {
      content.replaceChildren(h('span', { class: 'muted small' }, 'Loading…'));
      return;
    }

    const cur = state.currentDraft;
    const currentStop = state.currentMode || 'custom';
    const currentRowsMap = new Map((state.modes[0]?.rows || []).map((r) => [r.key, r]));
    const currentSandboxText = currentRowsMap.get('sandbox')?.current1on1 ?? (cur.sandbox ? 'On' : 'Off');
    const isStrictCurrentSandbox = currentSandboxText !== 'On (custom)';
    const draftStop = selectedPreset
      ?? matchDraftToPreset(draft, isStrictCurrentSandbox);

    const ownerWorkiqOverride = state.owner1on1Workiq;
    const workiq1on1AfterText = draft.sandbox
      ? 'Locked Off'
      : ownerWorkiqOverride === 'on-full'
        ? 'On'
        : ownerWorkiqOverride === 'on-custom'
          ? 'On (custom)'
          : 'Off';
    const currentWorkiq1on1Text = currentRowsMap.get('workiq')?.current1on1 ?? (cur.sandbox ? 'Locked Off' : 'Off');
    const targetSandboxText = draft.sandbox
      ? (selectedPreset === 'sandbox' ? 'On' : currentSandboxText === 'On (custom)' ? 'On (custom)' : 'On')
      : 'Off';

    const diffSandbox = draft.sandbox !== cur.sandbox || (draft.sandbox && targetSandboxText !== currentSandboxText);
    const diffDiscovery = (!draft.sandbox && draft.enableConfigDiscovery) !== (!cur.sandbox && cur.enableConfigDiscovery) || diffSandbox;
    const diffWorkiq1on1 = workiq1on1AfterText !== currentWorkiq1on1Text;
    const diffSharedWorkiq = (!draft.sandbox && draft.sharedWorkiq) !== (!cur.sandbox && cur.sharedWorkiq) || diffSandbox;
    const diffExt = draft.externalTools !== cur.externalTools;
    const diffRai = draft.aiReplyCheck !== cur.aiReplyCheck;

    const changedKeys = [
      diffSandbox,
      diffDiscovery,
      diffWorkiq1on1 || diffSharedWorkiq,
      diffExt,
      diffRai,
    ].filter(Boolean).length;
    const hasChanges = changedKeys > 0;

    const hr = state.hostReadiness;
    const hostWarn = (hr?.state === 'unavailable' || hr?.state === 'partial')
      ? h('div', { class: 'security-mode-warn', role: 'alert' },
          hr.state === 'unavailable'
            ? `Sandbox unavailable on this host${hr.reason ? `: ${hr.reason}` : '.'}`
            : `Sandbox partially supported (${(hr.missingCapabilities || []).map((c) => typeof c === 'string' ? c : c.name).filter(Boolean).join(', ')}).`)
      : null;

    const selectPreset = (nextId) => {
      if (busy) return;
      draft = presetDraft(nextId);
      selectedPreset = nextId;
      ackAllUp = false;
      if (nextId !== currentStop) compareOpen = true;
      render();
    };

    const activePresetIdx = presetIndex(draftStop);
    const isCustomActive = draftStop === 'custom';
    const isCurrentCustom = currentStop === 'custom';

    const tray = h('div', {
      class: `sm-v2-tray is-${draftStop}${isCustomActive ? ' is-unselected' : ''}${busy ? ' is-busy' : ''}`,
      role: 'radiogroup',
      'aria-label': 'Security Mode',
    });
    tray.appendChild(h('div', {
      class: 'sm-v2-puck',
      style: activePresetIdx >= 0 ? `transform:translateX(${activePresetIdx * 100}%)` : 'opacity:0;transform:scale(0.96)',
      'aria-hidden': 'true',
    }));

    for (const stop of PRESET_STOPS) {
      const isSelected = draftStop === stop.id;
      const isCurrent = currentStop === stop.id;
      tray.appendChild(h('button', {
        type: 'button',
        role: 'radio',
        'aria-checked': String(isSelected),
        class: `sm-v2-btn${isSelected ? ' is-selected' : ''}${isCurrent ? ' is-current' : ''}`,
        disabled: busy,
        title: stop.hint,
        'data-stop': stop.id,
        onclick: () => selectPreset(stop.id),
      },
        h('span', { class: 'sm-v2-label' }, stop.label),
        isCurrent && hasChanges ? h('span', { class: 'sm-current-tag', title: 'Current saved mode' }, 'now') : null));
    }

    tray.addEventListener('keydown', (e) => {
      if (busy) return;
      const idx = activePresetIdx >= 0 ? activePresetIdx : 1;
      if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
        e.preventDefault();
        selectPreset(PRESET_STOPS[Math.min(2, idx + 1)].id);
      } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
        e.preventDefault();
        selectPreset(PRESET_STOPS[Math.max(0, idx - 1)].id);
      }
    });

    const customChip = h('button', {
      type: 'button',
      class: `sm-v2-custom${isCustomActive ? ' is-active' : ''}${isCurrentCustom && !isCustomActive ? ' is-current' : ''}`,
      title: isCustomActive
        ? 'Custom: one or more settings differ from the 3 presets. Edit directly below.'
        : 'Click to customize individual settings directly in the table below.',
      'data-stop': 'custom',
      onclick: () => {
        compareOpen = true;
        render();
      },
    },
      h('span', { class: 'sm-v2-custom-dot', 'aria-hidden': 'true' }),
      h('span', {}, 'Custom'));

    const track = h('div', { class: 'sm-v2-row' }, tray, customChip);

    const makeToggle = (checked, locked, onToggle, ariaLabel) => {
      if (locked) {
        return h('span', { class: 'sm-locked-val', title: 'Locked off while OS Sandbox is enabled' }, 'Locked Off');
      }
      return h('button', {
        type: 'button',
        role: 'switch',
        'aria-checked': String(checked),
        'aria-label': ariaLabel,
        class: `sm-inline-toggle${checked ? ' is-on' : ''}`,
        disabled: busy,
        onclick: (e) => {
          e.stopPropagation();
          onToggle(!checked);
        },
      }, checked ? 'On' : 'Off');
    };

    const makeSelect = (value, options, onChange, ariaLabel) => {
      return h('select', {
        class: 'sm-inline-select',
        'aria-label': ariaLabel,
        disabled: busy,
        onclick: (e) => e.stopPropagation(),
        onchange: (e) => {
          e.stopPropagation();
          onChange(e.target.value);
        },
      }, ...options.map((opt) => h('option', { value: opt.value, selected: opt.value === value }, opt.label)));
    };

    const extOptions = [
      ...(cur.externalTools === 'keep' ? [{ value: 'keep', label: 'Custom (keep)' }] : []),
      { value: 'none', label: 'Chat only' },
      { value: 'limited', label: 'Limited' },
      { value: 'all', label: 'All tools' },
    ];
    const raiOptions = [
      ...(cur.aiReplyCheck === 'keep' ? [{ value: 'keep', label: 'Per-chat (keep)' }] : []),
      { value: 'off', label: 'Off' },
      { value: 'on', label: 'On' },
      { value: 'on-retry', label: 'On (retry)' },
    ];

    const workiq1on1After = draft.sandbox
      ? h('span', { class: 'sm-locked-val' }, 'Locked Off')
      : workiq1on1AfterText;

    const makeSandboxToggle = (ariaLabel) => {
      const btn = makeToggle(draft.sandbox, false, (v) => updateDraft({ sandbox: v }), ariaLabel);
      if (draft.sandbox && targetSandboxText === 'On (custom)') {
        btn.textContent = 'On (custom)';
        btn.title = 'Custom Sandbox rules preserved; select the Sandbox preset to reset to default strict rules.';
      }
      return btn;
    };

    const tableRows = [
      {
        key: 'sandbox',
        label: 'OS Sandbox',
        cur1: currentSandboxText,
        curS: currentRowsMap.get('sandbox')?.currentShared ?? currentSandboxText,
        after1: makeSandboxToggle('OS Sandbox (1:1)'),
        afterS: makeSandboxToggle('OS Sandbox (Group / Chat)'),
        chg1: diffSandbox,
        chgS: diffSandbox,
      },
      {
        key: 'configDiscovery',
        label: 'Config Discovery',
        cur1: currentRowsMap.get('configDiscovery')?.current1on1 ?? (cur.sandbox ? 'Locked Off' : cur.enableConfigDiscovery ? 'On' : 'Off'),
        curS: currentRowsMap.get('configDiscovery')?.currentShared ?? (cur.sandbox ? 'Locked Off' : cur.enableConfigDiscovery ? 'On' : 'Off'),
        after1: makeToggle(draft.enableConfigDiscovery, draft.sandbox, (v) => updateDraft({ enableConfigDiscovery: v }), 'Config Discovery (1:1)'),
        afterS: makeToggle(draft.enableConfigDiscovery, draft.sandbox, (v) => updateDraft({ enableConfigDiscovery: v }), 'Config Discovery (Group / Chat)'),
        chg1: diffDiscovery,
        chgS: diffDiscovery,
      },
      {
        key: 'workiq',
        label: 'WorkIQ',
        cur1: currentWorkiq1on1Text,
        curS: currentRowsMap.get('workiq')?.currentShared ?? (cur.sandbox ? 'Locked Off' : cur.sharedWorkiq ? 'On' : 'Off'),
        after1: workiq1on1After,
        afterS: makeToggle(draft.sharedWorkiq, draft.sandbox, (v) => updateDraft({ sharedWorkiq: v }), 'WorkIQ (Group / Chat)'),
        chg1: diffWorkiq1on1,
        chgS: diffSharedWorkiq,
      },
      {
        key: 'externalTools',
        label: 'External Tools',
        cur1: '—',
        curS: currentRowsMap.get('externalTools')?.currentShared ?? 'Chat only',
        after1: '—',
        afterS: makeSelect(draft.externalTools, extOptions, (v) => updateDraft({ externalTools: v }), 'External Tools (Group / Chat)'),
        chg1: false,
        chgS: diffExt,
      },
      {
        key: 'aiReplyCheck',
        label: 'AI Reply Check',
        cur1: 'Exempt',
        curS: currentRowsMap.get('aiReplyCheck')?.currentShared ?? 'Off',
        after1: 'Exempt',
        afterS: makeSelect(draft.aiReplyCheck, raiOptions, (v) => updateDraft({ aiReplyCheck: v }), 'AI Reply Check (Group / Chat)'),
        chg1: false,
        chgS: diffRai,
      },
    ];

    const tbody = h('tbody');
    for (const row of tableRows) {
      const meta = ROW_DETAILS[row.key] || { hover: '', detail: '', linkLabel: null, settingHash: null };
      const isExpanded = expandedRowKey === row.key;
      const toggleRow = () => {
        expandedRowKey = expandedRowKey === row.key ? null : row.key;
        render();
      };
      const tr = h('tr', {
        class: `sm-row${isExpanded ? ' is-expanded' : ''}`,
        title: meta.hover,
      },
        h('th', {
          scope: 'row',
          class: 'sm-col-name',
          tabindex: '0',
          'aria-expanded': String(isExpanded),
          onclick: toggleRow,
          onkeydown: (e) => {
            if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggleRow(); }
          },
        },
          h('span', { class: 'sm-row-chevron', 'aria-hidden': 'true' }, isExpanded ? '▾' : '▸'),
          h('span', { class: 'sm-row-label' }, row.label)),
        h('td', { class: 'sm-col-val', onclick: toggleRow }, row.cur1),
        h('td', { class: 'sm-col-val sm-col-sep', onclick: toggleRow }, row.curS),
        h('td', { class: `sm-col-val sm-col-edit${row.chg1 ? ' is-changed' : ''}` }, row.after1),
        h('td', { class: `sm-col-val sm-col-edit${row.chgS ? ' is-changed' : ''}` }, row.afterS));
      tbody.appendChild(tr);

      if (isExpanded && meta.detail) {
        tbody.appendChild(h('tr', { class: 'sm-detail-row' },
          h('td', { colSpan: 5 },
            h('div', { class: 'sm-detail-box' },
              h('span', {}, meta.detail),
              meta.settingHash && meta.linkLabel
                ? h('a', {
                    class: 'sm-detail-link',
                    href: meta.settingHash,
                    onclick: (e) => { e.stopPropagation(); },
                  }, meta.linkLabel)
                : null))));
      }
    }

    const afterHeader = hasChanges
      ? `After (${draftStop === 'custom' ? 'Custom' : (PRESET_STOPS.find((s) => s.id === draftStop)?.label || draftStop)})`
      : 'After (editable)';

    const table = h('table', { class: 'security-mode-table' },
      h('thead', {},
        h('tr', {},
          h('th', { rowSpan: 2, scope: 'col', class: 'sm-col-name' }, 'Setting'),
          h('th', { colSpan: 2, scope: 'colgroup', class: 'sm-group-head sm-col-sep' }, 'Current'),
          h('th', { colSpan: 2, scope: 'colgroup', class: 'sm-group-head' }, afterHeader),
        ),
        h('tr', {},
          h('th', { scope: 'col', class: 'sm-sub-head' }, '1:1'),
          h('th', { scope: 'col', class: 'sm-sub-head sm-col-sep' }, 'Group / Chat'),
          h('th', { scope: 'col', class: 'sm-sub-head' }, '1:1'),
          h('th', { scope: 'col', class: 'sm-sub-head' }, 'Group / Chat'),
        )),
      tbody);

    const compareDetails = h('details', { class: 'security-mode-compare', open: compareOpen },
      h('summary', {},
        h('span', {}, hasChanges
          ? `Compare & customize (${changedKeys} ${changedKeys === 1 ? 'change' : 'changes'})`
          : 'Compare & customize'),
        h('span', { class: 'sm-compare-hint muted' }, 'Edit After column · click row for details')),
      h('div', { class: 'security-mode-table-wrap' }, table));
    compareDetails.addEventListener('toggle', () => {
      compareOpen = compareDetails.open;
    });

    const consents = [];
    const willSendNamedPreset = draftStop !== 'custom' && draftStop !== currentStop;
    const namedModeOption = willSendNamedPreset ? (state.modes || []).find((m) => m.id === draftStop) : null;
    const enablesOrExpandsRai = hasChanges
      && (draft.aiReplyCheck === 'on' || draft.aiReplyCheck === 'on-retry')
      && draft.aiReplyCheck !== cur.aiReplyCheck;
    const needAllUp = willSendNamedPreset
      ? Boolean(namedModeOption?.requiresAllUpRiskConsent)
      : (hasChanges && draft.externalTools === 'all' && cur.externalTools !== 'all');

    if (enablesOrExpandsRai) {
      consents.push(h('p', { class: 'small muted', style: 'margin:0' },
        'Applying enables AI Reply Check in shared spaces using full-history fork review, authorization records, and retry (uses additional Copilot credits; Owner 1:1 exempt).'));
    }
    if (needAllUp) {
      const cb = h('input', { type: 'checkbox', checked: ackAllUp, disabled: busy });
      cb.addEventListener('change', () => { ackAllUp = cb.checked; render(); });
      consents.push(h('label', { class: 'security-mode-consent is-risk' },
        cb,
        h('span', {}, draftStop === 'all-up'
          ? 'Confirm All-Up risk (shell tools & no AI Reply Check in shared chats)'
          : 'Confirm shell-tool risk for external callers in shared chats')));
    }

    const canApply = hasChanges
      && !busy
      && (!needAllUp || ackAllUp);

    const targetLabel = draftStop === 'custom'
      ? 'Custom'
      : (PRESET_STOPS.find((s) => s.id === draftStop)?.label || 'Custom');

    const resetBtn = hasChanges
      ? h('button', {
          type: 'button',
          class: 'ghost small',
          disabled: busy,
          onclick: () => {
            draft = cloneDraft(cur);
            selectedPreset = null;
            ackAllUp = false;
            render();
          },
        }, 'Reset')
      : null;

    const confirmBtn = h('button', {
      type: 'button',
      class: `primary${(draftStop === 'all-up' || draft.externalTools === 'all') && hasChanges ? ' danger' : ''}`,
      disabled: !canApply,
      onclick: async () => {
        if (!canApply) return;
        busy = true;
        render();
        try {
          const payload = (draftStop !== 'custom' && draftStop !== currentStop)
            ? {
                modeId: draftStop,
                ...(enablesOrExpandsRai ? { acknowledgeMessageChecksCost: true } : {}),
                ...(needAllUp ? { acknowledgeAllUpRisk: true } : {}),
              }
            : {
                custom: draft,
                ...(enablesOrExpandsRai ? { acknowledgeMessageChecksCost: true } : {}),
                ...(needAllUp ? { acknowledgeAllUpRisk: true } : {}),
              };
          const res = await post('/api/twin/security-mode/apply', payload);
          state = res.status;
          draft = cloneDraft(state.currentDraft);
          selectedPreset = null;
          ackAllUp = false;
          compareOpen = false;
          expandedRowKey = null;
          showToast(`Security Mode updated (${targetLabel})`);
          await onApplied?.(res);
        } catch (err) {
          showToast(`Switch failed: ${err.message}`, { error: true });
        } finally {
          busy = false;
          render();
        }
      },
    }, busy ? 'Applying…' : (hasChanges ? `Apply ${targetLabel}` : 'Confirm'));

    const footer = h('div', { class: 'security-mode-footer' },
      consents.length ? h('div', { class: 'security-mode-consents' }, ...consents) : null,
      h('div', { class: 'security-mode-actions' }, ...(resetBtn ? [resetBtn] : []), confirmBtn));

    content.replaceChildren(
      ...(hostWarn ? [hostWarn] : []),
      track,
      compareDetails,
      footer,
    );
  };

  const isDraftDirty = () => {
    if (!state || !draft) return false;
    if (selectedPreset && selectedPreset !== (state.currentMode || 'custom')) return true;
    return JSON.stringify(draft) !== JSON.stringify(state.currentDraft);
  };

  const refresh = async () => {
    try {
      const next = await get('/api/twin/security-mode');
      if (state && JSON.stringify(next) === JSON.stringify(state)) return;
      const serverChanged = !state
        || next.currentMode !== state.currentMode
        || JSON.stringify(next.currentDraft) !== JSON.stringify(state.currentDraft);
      const dirty = isDraftDirty();
      state = next;
      if (!dirty || serverChanged) {
        draft = cloneDraft(next.currentDraft);
        selectedPreset = null;
        ackAllUp = false;
      }
      render();
    } catch {
      if (!state) content.replaceChildren(h('span', { class: 'muted small' }, 'Unavailable'));
    }
  };

  render();
  void refresh();
  return { element: root, refresh };
}

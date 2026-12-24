// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h } from './presentation.js';
import { openModal } from './dialogs.js';

function navigateToHash(hash, closeModal) {
  if (!hash) return;
  closeModal?.();
  if (typeof window !== 'undefined') {
    window.location.hash = hash;
  }
}

function buildDiffTable(items, closeModal) {
  const tbody = h('tbody');
  for (const item of items) {
    const labelCell = h('td', { class: 'preset-diff-setting' },
      h('a', {
        href: item.settingHash,
        class: 'preset-setting-link',
        onclick: (e) => {
          e.preventDefault();
          navigateToHash(item.settingHash, closeModal);
        },
      }, item.label),
      item.riskNote ? h('div', { class: 'preset-risk-note' }, item.riskNote) : null,
    );
    const scopeCell = h('td', {}, h('span', { class: 'settings-tag' }, item.scope));
    const changeCell = h('td', { class: 'preset-diff-change' },
      h('span', { class: 'preset-val-from' }, item.currentLabel),
      h('span', { class: 'preset-val-arrow', 'aria-hidden': 'true' }, ' → '),
      h('strong', { class: 'preset-val-to' }, item.targetLabel),
    );
    const activationCell = h('td', { class: 'small muted' }, item.activation);
    tbody.appendChild(h('tr', { class: item.riskNote ? 'has-risk' : null },
      labelCell, scopeCell, changeCell, activationCell));
  }
  return h('div', { class: 'preset-diff-wrap' },
    h('table', { class: 'preset-diff-table' },
      h('thead', {},
        h('tr', {},
          h('th', { scope: 'col' }, 'Setting'),
          h('th', { scope: 'col' }, 'Scope'),
          h('th', { scope: 'col' }, 'Current → Target'),
          h('th', { scope: 'col' }, 'Activation'),
        )),
      tbody));
}

export function createSettingsPresetsSection({ get, post, showToast, onApplied, initialBanner = null }) {
  const root = h('section', {
    class: 'settings-presets',
    'aria-labelledby': 'settings-presets-title',
  });
  let state = null;
  let lastBanner = initialBanner;
  let busy = false;

  const openOverridesModal = () => {
    if (!state || state.alignment.status !== 'custom') return;
    const reviewedSnapshotDigest = state.snapshotDigest || '';
    const closest = state.presets.find((p) => p.id === state.alignment.closestPresetId);
    if (!closest) return;
    let modal = null;
    const close = () => modal?.close();

    const rows = state.alignment.overrides.map((item) => h('tr', {},
      h('td', { class: 'preset-diff-setting' }, h('strong', {}, item.label)),
      h('td', {}, h('span', { class: 'settings-tag' }, item.scope)),
      h('td', {}, h('strong', {}, item.currentLabel)),
      h('td', { class: 'muted' }, item.targetLabel),
      h('td', {}, h('a', {
        href: item.settingHash,
        class: 'small',
        onclick: (e) => {
          e.preventDefault();
          navigateToHash(item.settingHash, close);
        },
      }, 'Open setting')),
    ));

    const body = h('div', { class: 'preset-modal-body' },
      h('p', { class: 'small muted', style: 'margin:0 0 12px' },
        `Presets are starting baselines, not locked modes. You have ${closest.diffCount} custom ${closest.diffCount === 1 ? 'override' : 'overrides'} compared to ${closest.name}.`),
      h('div', { class: 'preset-diff-wrap' },
        h('table', { class: 'preset-diff-table' },
          h('thead', {},
            h('tr', {},
              h('th', { scope: 'col' }, 'Setting'),
              h('th', { scope: 'col' }, 'Scope'),
              h('th', { scope: 'col' }, 'Your setting'),
              h('th', { scope: 'col' }, `${closest.shortName} baseline`),
              h('th', { scope: 'col' }, 'Adjust'),
            )),
          h('tbody', {}, ...rows))),
      h('div', { class: 'tw-dialog-actions' },
        h('button', { type: 'button', class: 'ghost', onclick: close }, 'Keep my overrides'),
        h('button', {
          type: 'button',
          class: 'secondary',
          onclick: () => {
            close();
            openApplyModal(closest, reviewedSnapshotDigest);
          },
        }, `Review & reset ${closest.diffCount} ${closest.diffCount === 1 ? 'diff' : 'diffs'} to ${closest.shortName}…`),
      ),
    );

    modal = openModal({
      title: `Customizations vs. ${closest.name}`,
      subtitle: 'Inspect what differs from your closest baseline or jump to any individual control.',
      bodyNode: body,
      width: 'min(760px, 94vw)',
    });
  };

  const openApplyModal = (preset, reviewedSnapshotDigest = '', staleNotice = null) => {
    if (!preset || preset.diffCount === 0) return;
    let modal = null;
    const close = () => modal?.close();

    const mcConsent = preset.requiresMessageChecksConsent
      ? h('input', { type: 'checkbox', id: 'preset-consent-mc' })
      : null;
    const aggConsent = preset.requiresAggressiveRiskConsent
      ? h('input', { type: 'checkbox', id: 'preset-consent-aggressive' })
      : null;
    const errorBox = h('p', { class: 'preset-modal-error', role: 'alert', hidden: !staleNotice }, staleNotice || '');
    const applyBtn = h('button', {
      type: 'button',
      class: preset.highRisk ? 'danger' : 'primary',
    }, `Apply ${preset.shortName} (${preset.diffCount} ${preset.diffCount === 1 ? 'change' : 'changes'})`);
    const cancelBtn = h('button', { type: 'button', class: 'ghost', onclick: close }, 'Cancel');

    const syncApplyDisabled = () => {
      const blockedByReviewer = Boolean(preset.unsupportedReviewerModel);
      const missingMc = mcConsent ? !mcConsent.checked : false;
      const missingAgg = aggConsent ? !aggConsent.checked : false;
      applyBtn.disabled = busy || blockedByReviewer || missingMc || missingAgg;
    };
    mcConsent?.addEventListener('change', syncApplyDisabled);
    aggConsent?.addEventListener('change', syncApplyDisabled);
    syncApplyDisabled();

    applyBtn.addEventListener('click', async () => {
      if (busy) return;
      busy = true;
      errorBox.hidden = true;
      applyBtn.disabled = true;
      cancelBtn.disabled = true;
      applyBtn.textContent = `Applying ${preset.shortName}…`;
      try {
        const result = await post('/api/twin/settings/presets/apply', {
          presetId: preset.id,
          expectedSnapshotDigest: reviewedSnapshotDigest,
          ...(mcConsent ? { acknowledgeMessageChecksCost: mcConsent.checked } : {}),
          ...(aggConsent ? { acknowledgeAggressiveRisk: aggConsent.checked } : {}),
        });
        busy = false;
        state = result.status;
        const reloadParts = [];
        if (result.reloadedIdleWorkers > 0) {
          reloadParts.push(`${result.reloadedIdleWorkers} idle ${result.reloadedIdleWorkers === 1 ? 'worker' : 'workers'} refreshed`);
        }
        if (result.deferredBusyWorkers > 0) {
          reloadParts.push(`${result.deferredBusyWorkers} active ${result.deferredBusyWorkers === 1 ? 'worker' : 'workers'} left running (will reload after current reply)`);
        }
        if (result.restartedForToolGate > 0) {
          reloadParts.push(`${result.restartedForToolGate} idle ${result.restartedForToolGate === 1 ? 'worker' : 'workers'} reloaded for tool-policy hooks`);
        }
        lastBanner = {
          kind: 'ok',
          text: `Applied ${preset.name} (${result.appliedCount} ${result.appliedCount === 1 ? 'setting' : 'settings'} updated${reloadParts.length ? ` · ${reloadParts.join('; ')}` : ''}). You can still fine-tune any setting individually.`,
        };
        close();
        render();
        showToast(`Applied ${preset.shortName} preset (${result.appliedCount} updated)`);
        await onApplied?.(result, lastBanner);
      } catch (err) {
        // Clear busy BEFORE rebuilding/resyncing so refreshed or retried buttons are immediately clickable.
        busy = false;
        const stalePayload = err?.body?.error === 'STALE_PREVIEW' ? err.body : null;
        if (stalePayload?.status) {
          state = stalePayload.status;
          render();
          const refreshed = state.presets.find((p) => p.id === preset.id);
          close();
          if (refreshed && refreshed.diffCount > 0) {
            openApplyModal(
              refreshed,
              state.snapshotDigest || '',
              'Settings changed since you opened this preview. Review the updated diff below before applying.',
            );
          } else {
            showToast(`Your configuration already matches ${preset.shortName}.`);
          }
          return;
        }
        if (err?.code === 'STALE_PREVIEW' || /STALE_PREVIEW|changed since this preview/i.test(err?.message || '')) {
          await refresh();
          const refreshed = state?.presets?.find((p) => p.id === preset.id);
          close();
          if (refreshed && refreshed.diffCount > 0) {
            openApplyModal(
              refreshed,
              state?.snapshotDigest || '',
              'Settings changed since you opened this preview. Review the updated diff below before applying.',
            );
          } else {
            showToast(`Your configuration already matches ${preset.shortName}.`);
          }
          return;
        }
        errorBox.textContent = `Could not apply preset: ${err.message}`;
        errorBox.hidden = false;
        applyBtn.textContent = `Apply ${preset.shortName} (${preset.diffCount} ${preset.diffCount === 1 ? 'change' : 'changes'})`;
        cancelBtn.disabled = false;
        syncApplyDisabled();
      } finally {
        busy = false;
      }
    });

    const bodyChildren = [
      h('p', { class: 'small muted', style: 'margin:0 0 10px' },
        `Only the ${preset.diffCount} ${preset.diffCount === 1 ? 'setting' : 'settings'} below will change. Existing per-chat overrides (including explicit shared-chat WorkIQ choices) and platform guardrails remain untouched.`),
    ];

    if (preset.unsupportedReviewerModel) {
      bodyChildren.push(h('div', { class: 'preset-callout warn' },
        h('strong', {}, 'Unsupported Reviewer model saved: '),
        `Your saved AI reply review model ("${preset.unsupportedReviewerModel}") is not on the supported allowlist. `,
        h('a', {
          href: '#/settings?setting=message-checks',
          onclick: (e) => {
            e.preventDefault();
            navigateToHash('#/settings?setting=message-checks', close);
          },
        }, 'Update or clear it in AI reply review'),
        ' first, then re-apply this preset.'));
    }

    if (preset.restartsActiveWorkersOnToolGateFlip) {
      bodyChildren.push(h('div', { class: 'preset-callout warn' },
        h('strong', {}, 'Idle requirement for tool-policy hooks: '),
        'Enabling caller-based external tool permissions requires all conversations to be idle so hooks can attach safely. If any reply is running or queued, apply is rejected without changing settings.'));
    }

    bodyChildren.push(buildDiffTable(preset.changes, close));

    if (preset.unchanged.length > 0) {
      bodyChildren.push(h('details', { class: 'preset-unchanged' },
        h('summary', { class: 'small muted' }, `Already matching ${preset.shortName} (${preset.unchanged.length} ${preset.unchanged.length === 1 ? 'setting' : 'settings'})`),
        h('ul', { class: 'preset-unchanged-list small muted' },
          ...preset.unchanged.map((item) => h('li', {},
            h('strong', {}, item.label), `: ${item.currentLabel} `,
            h('span', { class: 'settings-tag' }, item.scope)))),
      ));
    }

    bodyChildren.push(h('div', { class: 'preset-guardrails-box small muted' },
      h('strong', {}, 'Always preserved across all presets: '),
      (state?.unchangedGuardrails || []).join(' · '), '.'));

    if (mcConsent) {
      bodyChildren.push(h('label', { class: 'preset-consent-row', for: 'preset-consent-mc' },
        mcConsent,
        h('span', { class: 'small' },
          h('strong', {}, 'Approve AI reply review & additional credits: '),
          'Reviewing shared-chat replies uses an independent reviewer pass with full-history fork context and extra Copilot credits.')));
    }

    if (aggConsent) {
      bodyChildren.push(h('label', { class: 'preset-consent-row is-danger', for: 'preset-consent-aggressive' },
        aggConsent,
        h('span', { class: 'small' },
          h('strong', {}, 'Confirm Aggressive security & autonomy trade-offs: '),
          'I understand Aggressive defaults WorkIQ on for new shared chats/channels under my M365 identity (preserving existing explicit shared-chat choices), disables outbound AI reply review, allows non-owner All tools (including shell commands), and enables open steering.')));
    }

    bodyChildren.push(errorBox, h('div', { class: 'tw-dialog-actions' }, cancelBtn, applyBtn));

    modal = openModal({
      title: `Review preset: ${preset.name}`,
      subtitle: preset.subtitle,
      bodyNode: h('div', { class: 'preset-modal-body' }, ...bodyChildren),
      width: 'min(780px, 95vw)',
      initialFocus: cancelBtn,
    });
  };

  const render = () => {
    if (!state) {
      root.replaceChildren(
        h('div', { class: 'settings-presets-head' },
          h('div', {},
            h('h2', { id: 'settings-presets-title' }, 'Configuration presets'),
            h('p', { class: 'settings-presets-sub' }, 'Loading configuration presets…'))),
      );
      return;
    }

    const { alignment, presets, ownerPersonalObserved } = state;
    const renderedSnapshotDigest = state.snapshotDigest || '';
    const matchedPreset = alignment.matchedPresetId
      ? presets.find((p) => p.id === alignment.matchedPresetId)
      : null;
    const closestPreset = presets.find((p) => p.id === alignment.closestPresetId);

    const alignmentBadge = alignment.status === 'matched' && matchedPreset
      ? h('span', { class: 'status-pill ok', 'data-preset-alignment': 'matched' }, `Matches ${matchedPreset.shortName}`)
      : h('div', { class: 'preset-alignment-custom', 'data-preset-alignment': 'custom' },
          h('span', { class: 'status-pill' },
            `Custom · ${alignment.overrideCount} ${alignment.overrideCount === 1 ? 'override' : 'overrides'} from ${closestPreset?.shortName || alignment.closestPresetId}`),
          h('button', {
            type: 'button',
            class: 'ghost small',
            id: 'preset-view-overrides-btn',
            onclick: openOverridesModal,
          }, `View ${alignment.overrideCount} ${alignment.overrideCount === 1 ? 'diff' : 'diffs'}`),
        );

    const cards = presets.map((preset) => {
      const isMatched = alignment.matchedPresetId === preset.id;
      const isClosestCustom = !isMatched && alignment.closestPresetId === preset.id;
      const cardClass = [
        'preset-card',
        isMatched ? 'is-matched' : '',
        isClosestCustom ? 'is-closest' : '',
        preset.highRisk ? 'is-high-risk' : '',
      ].filter(Boolean).join(' ');

      const statusText = isMatched
        ? 'Current baseline'
        : isClosestCustom
          ? `Closest · ${preset.diffCount} custom`
          : `${preset.diffCount} ${preset.diffCount === 1 ? 'change' : 'changes'}`;

      const btnLabel = isMatched
        ? 'Current configuration'
        : isClosestCustom
          ? `Review & reset (${preset.diffCount})…`
          : `Review & apply (${preset.diffCount})…`;

      const btnClass = isMatched
        ? 'ghost small'
        : preset.id === 'standard'
          ? 'primary small'
          : 'secondary small';

      return h('article', { class: cardClass, 'data-preset-id': preset.id },
        h('div', { class: 'preset-card-head' },
          preset.badge
            ? h('span', {
                class: `preset-badge${preset.id === 'standard' ? ' is-rec' : preset.highRisk ? ' is-risk' : ''}`,
              }, preset.badge)
            : null,
          h('h3', {}, preset.name)),
        h('p', { class: 'preset-card-sub small muted' }, preset.subtitle),
        h('ul', { class: 'preset-card-highlights small' },
          ...preset.highlights.map((line) => h('li', {}, line))),
        h('div', { class: 'preset-card-foot' },
          h('span', { class: 'small muted preset-card-diff' }, statusText),
          h('button', {
            type: 'button',
            class: btnClass,
            disabled: isMatched,
            'data-preset-action': preset.id,
            onclick: () => openApplyModal(preset, renderedSnapshotDigest),
          }, btnLabel)),
      );
    });

    const footerNotes = [
      'Always preserved: OS sandbox, non-owner risk protection, managed human approvals, OAuth isolation, and existing per-chat overrides (including explicit shared-chat WorkIQ choices).',
    ];
    if (!ownerPersonalObserved) {
      footerNotes.push('Owner 1:1 chat not observed yet — 1:1 WorkIQ and GitHub Copilot Connectors are unavailable until your first 1:1 chat exists; re-apply a preset or configure them in Conversations afterward.');
    }

    root.replaceChildren(
      h('div', { class: 'settings-presets-head' },
        h('div', {},
          h('h2', { id: 'settings-presets-title' }, 'Configuration presets'),
          h('p', { class: 'settings-presets-sub' },
            'Apply a curated baseline with a full diff preview, then fine-tune any individual setting below.')),
        alignmentBadge),
      ...(lastBanner ? [h('div', { class: `preset-callout ${lastBanner.kind}`, role: 'status', 'aria-live': 'polite' }, lastBanner.text)] : []),
      h('div', { class: 'preset-grid' }, ...cards),
      h('p', { class: 'settings-presets-guardrails small muted' }, footerNotes.join(' ')),
    );
  };

  const refresh = async () => {
    try {
      state = await get('/api/twin/settings/presets');
      render();
    } catch (err) {
      root.replaceChildren(
        h('div', { class: 'settings-presets-head' },
          h('div', {},
            h('h2', { id: 'settings-presets-title' }, 'Configuration presets'),
            h('p', { class: 'settings-presets-sub' }, `Unavailable: ${err.message}`))),
      );
    }
  };

  render();
  void refresh();

  return { element: root, refresh };
}

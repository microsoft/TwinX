// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h, fmtTs, truncate } from './presentation.js';
import { createModelCatalogLoader } from './model-catalog.js';
import { SETTING_LABELS } from './settings-navigation.js';
import { openModal } from './dialogs.js';
import { openRaiAudit } from './rai-metadata.js';
import { wireExternalLink } from './external-links.js';

/** Intersect the user's live Copilot model catalog with the supported Reviewer
 *  model allowlist so models unavailable on this account are never shown. */
export function selectAvailableReviewerModels(catalogModels, allowedReviewerModels, currentMainModel) {
  const allowed = Array.isArray(allowedReviewerModels) ? new Set(allowedReviewerModels) : null;
  const available = (catalogModels ?? []).filter(model =>
    model && typeof model.id === 'string'
    && model.id !== 'auto' && model.id !== 'fusion'
    && (!allowed || allowed.has(model.id)));
  const main = typeof currentMainModel === 'string' && currentMainModel.trim() ? currentMainModel.trim() : null;
  if (!main) return available;
  const mainEntry = available.find(model => model.id === main);
  return mainEntry ? [mainEntry, ...available.filter(model => model.id !== main)] : available;
}

const DEFAULT_DAILY_AUDIT_TIME = '09:00';
const RANGE_MS = {
  '24h': 24 * 60 * 60 * 1000,
  '7d': 7 * 24 * 60 * 60 * 1000,
  '30d': 30 * 24 * 60 * 60 * 1000,
  all: 0,
};

function renderLinks(item, onClose) {
  const convLink = h('a', {
    href: item.consoleHref || `#/conversations/${encodeURIComponent(item.conversationId)}`,
    class: 'rai-history-conv-link',
    onclick: () => onClose(),
  }, item.conversationName || item.conversationId);

  let teamsLink = null;
  if (item.teamsThreadUrl) {
    teamsLink = h('a', {
      href: item.teamsThreadUrl,
      target: '_blank',
      rel: 'noopener noreferrer',
      class: 'small rai-history-ext-link',
      title: 'Open source thread in Teams',
    }, 'Teams \u2197');
    wireExternalLink(teamsLink);
  }
  return { convLink, teamsLink };
}

function renderAuditReportCard(report, onClose) {
  const riskCount = Array.isArray(report.riskCallouts) ? report.riskCallouts.length : 0;
  const presendCount = report.presendFailures?.total ?? 0;
  const metaText = `${fmtTs(report.createdAt)} \u00b7 ${report.trigger === 'scheduled' ? 'Scheduled' : 'Manual'}`
    + (report.model ? ` \u00b7 ${report.model}` : '')
    + ` \u00b7 ${report.replyCount} ${report.replyCount === 1 ? 'reply' : 'replies'} in ${report.activeConversations} ${report.activeConversations === 1 ? 'chat/channel' : 'chats/channels'}`
    + (report.deliveredMessageId ? ' \u00b7 Sent to Owner 1:1' : '');

  const riskNodes = (report.riskCallouts || []).map(risk => {
    const { convLink, teamsLink } = renderLinks(risk, onClose);
    const sevClass = risk.severity === 'high' ? 'rai-needs_review' : 'rai-check_unknown';
    return h('li', { class: 'rai-audit-item' },
      h('span', { class: `chip chip-rai ${sevClass}` }, risk.severity.toUpperCase()),
      ' ',
      convLink,
      ' ',
      h('code', { class: 'rai-history-code' }, risk.category),
      ': ',
      risk.summary,
      teamsLink ? ' ' : null,
      teamsLink);
  });

  const summaryNodes = (report.conversationSummaries || []).map(entry => {
    const { convLink, teamsLink } = renderLinks(entry, onClose);
    return h('li', { class: 'rai-audit-item' },
      convLink,
      ` (${entry.replyCount} ${entry.replyCount === 1 ? 'reply' : 'replies'}): `,
      entry.summary,
      teamsLink ? ' ' : null,
      teamsLink);
  });

  return h('article', { class: 'rai-audit-report-card', 'data-report-id': report.id },
    h('div', { class: 'rai-audit-report-head' },
      h('strong', {}, riskCount > 0 || presendCount > 0
        ? `${riskCount} risk ${riskCount === 1 ? 'callout' : 'callouts'}${presendCount > 0 ? ` \u00b7 ${presendCount} pre-send flagged` : ''}`
        : 'No response risks flagged'),
      h('span', { class: 'small muted' }, metaText)),
    report.overview ? h('p', { class: 'rai-audit-report-overview' }, report.overview) : null,
    riskNodes.length > 0 ? h('div', { class: 'rai-audit-section' },
      h('h4', {}, 'Needs owner attention'),
      h('ul', { class: 'rai-audit-list' }, ...riskNodes)) : null,
    summaryNodes.length > 0 ? h('div', { class: 'rai-audit-section' },
      h('h4', {}, 'Activity overview'),
      h('ul', { class: 'rai-audit-list' }, ...summaryNodes)) : null);
}

export function openRaiFailureHistoryModal({ get, post, canRunAudit = false, initialTab = 'reports' }) {
  let closed = false;
  let activeTab = initialTab === 'presend' ? 'presend' : 'reports';
  let historySeq = 0;
  let reportsSeq = 0;

  const tabReportsBtn = h('button', {
    id: 'rai-history-tab-reports',
    type: 'button',
    role: 'tab',
    'aria-selected': 'false',
    'aria-controls': 'rai-history-pane-reports',
    class: 'ghost small',
    onclick: () => switchTab('reports'),
  }, 'Activity & risk reports');
  const tabPresendBtn = h('button', {
    id: 'rai-history-tab-presend',
    type: 'button',
    role: 'tab',
    'aria-selected': 'false',
    'aria-controls': 'rai-history-pane-presend',
    class: 'ghost small',
    onclick: () => switchTab('presend'),
  }, 'Pre-send RAI failures');

  // --- Reports pane ---
  const runNowBtn = h('button', {
    id: 'rai-audit-run-now',
    type: 'button',
    class: 'small',
    disabled: !canRunAudit || typeof post !== 'function',
    title: canRunAudit
      ? 'Run an isolated post-hoc LLM summary & risk audit for the past 24 hours'
      : 'Enable and approve the experimental daily activity summary & risk audit in Settings first',
    onclick: () => void runAuditNow(),
  }, 'Run summary now (24h)');
  const refreshReportsBtn = h('button', {
    type: 'button',
    class: 'ghost small',
    onclick: () => void loadReports(),
  }, 'Refresh');
  const reportsSummary = h('p', { class: 'small muted rai-history-summary', role: 'status', 'aria-live': 'polite' },
    'Loading saved reports\u2026');
  const reportsWrap = h('div', { class: 'rai-history-list' });
  const reportsPane = h('div', {
    id: 'rai-history-pane-reports',
    class: 'rai-history-pane',
    role: 'tabpanel',
    'aria-labelledby': 'rai-history-tab-reports',
  },
    h('div', { class: 'rai-history-controls' }, runNowBtn, refreshReportsBtn),
    reportsSummary,
    reportsWrap);

  // --- Pre-send failures pane ---
  const rangeSelect = h('select', { id: 'rai-history-range', 'aria-label': 'Time range' },
    h('option', { value: '24h' }, 'Last 24 hours'),
    h('option', { value: '7d' }, 'Last 7 days'),
    h('option', { value: '30d' }, 'Last 30 days'),
    h('option', { value: 'all' }, 'All time'));
  rangeSelect.value = '7d';

  const statusSelect = h('select', { id: 'rai-history-status', 'aria-label': 'Status filter' },
    h('option', { value: 'all' }, 'All flagged'),
    h('option', { value: 'needs_review' }, 'Blocked'),
    h('option', { value: 'check_unknown' }, 'Incomplete'));
  statusSelect.value = 'all';

  const refreshHistoryBtn = h('button', {
    type: 'button',
    class: 'ghost small',
    onclick: () => void loadHistory(),
  }, 'Refresh');
  const historySummary = h('p', { class: 'small muted rai-history-summary', role: 'status', 'aria-live': 'polite' },
    'Loading flagged history\u2026');
  const historyWrap = h('div', { class: 'rai-history-list' });
  const presendPane = h('div', {
    id: 'rai-history-pane-presend',
    class: 'rai-history-pane',
    role: 'tabpanel',
    'aria-labelledby': 'rai-history-tab-presend',
  },
    h('div', { class: 'rai-history-controls' },
      h('label', { for: rangeSelect.id }, 'Range ', rangeSelect),
      h('label', { for: statusSelect.id }, 'Status ', statusSelect),
      refreshHistoryBtn),
    historySummary,
    historyWrap);

  const paneHost = h('div', {});
  const body = h('div', { class: 'rai-history-modal' },
    h('div', { class: 'rai-history-tabs', role: 'tablist' }, tabReportsBtn, tabPresendBtn),
    paneHost,
  );

  const modal = openModal({
    title: 'Activity & risk history',
    subtitle: 'Post-hoc activity & risk audit reports and pre-send RAI failures across shared chats and channels',
    width: '920px',
    bodyNode: body,
    initialFocus: activeTab === 'reports' ? tabReportsBtn : rangeSelect,
    onClose: () => { closed = true; },
  });

  function switchTab(next) {
    activeTab = next;
    tabReportsBtn.setAttribute('aria-selected', String(next === 'reports'));
    tabPresendBtn.setAttribute('aria-selected', String(next === 'presend'));
    tabReportsBtn.className = next === 'reports' ? 'small' : 'ghost small';
    tabPresendBtn.className = next === 'presend' ? 'small' : 'ghost small';
    paneHost.replaceChildren(next === 'reports' ? reportsPane : presendPane);
    if (next === 'reports') void loadReports();
    else void loadHistory();
  }

  async function loadReports() {
    const seq = ++reportsSeq;
    refreshReportsBtn.disabled = true;
    reportsWrap.setAttribute('aria-busy', 'true');
    reportsSummary.textContent = 'Loading saved activity & risk reports\u2026';
    try {
      const data = await get('/api/twin/message-checks/audit-reports?limit=30');
      if (closed || seq !== reportsSeq) return;
      const reports = Array.isArray(data.reports) ? data.reports : [];
      if (reports.length === 0) {
        reportsSummary.textContent = 'No post-hoc activity & risk reports saved yet.';
        reportsWrap.replaceChildren(h('p', { class: 'muted small' },
          canRunAudit
            ? 'Click "Run summary now (24h)" above, or wait for the scheduled daily Owner 1:1 summary.'
            : 'Enable and approve the experimental daily activity summary & risk audit in Settings to generate reports.'));
        return;
      }
      reportsSummary.textContent = `Showing ${reports.length} saved ${reports.length === 1 ? 'report' : 'reports'}.`;
      reportsWrap.replaceChildren(...reports.map(r => renderAuditReportCard(r, () => modal.close())));
    } catch (error) {
      if (!closed && seq === reportsSeq) {
        reportsSummary.textContent = '';
        reportsWrap.replaceChildren(h('p', { role: 'alert', class: 'fail' },
          `Saved reports could not load: ${error.message}`));
      }
    } finally {
      if (!closed && seq === reportsSeq) {
        reportsWrap.removeAttribute('aria-busy');
        refreshReportsBtn.disabled = false;
      }
    }
  }

  async function runAuditNow() {
    if (!canRunAudit || typeof post !== 'function') return;
    runNowBtn.disabled = true;
    reportsSummary.textContent = 'Running isolated post-hoc activity & risk audit for the last 24 hours\u2026';
    try {
      await post('/api/twin/message-checks/audit-reports/run', {});
      if (!closed) await loadReports();
    } catch (error) {
      if (!closed) {
        reportsSummary.textContent = '';
        reportsWrap.replaceChildren(h('p', { role: 'alert', class: 'fail' },
          `Activity audit failed: ${error.message}`));
      }
    } finally {
      if (!closed) runNowBtn.disabled = !canRunAudit;
    }
  }

  async function loadHistory() {
    const seq = ++historySeq;
    refreshHistoryBtn.disabled = true;
    historyWrap.setAttribute('aria-busy', 'true');
    historySummary.textContent = 'Loading flagged history\u2026';
    try {
      const windowMs = RANGE_MS[rangeSelect.value] ?? RANGE_MS['7d'];
      const params = new URLSearchParams();
      params.set('status', statusSelect.value);
      if (windowMs > 0) params.set('since', String(Math.max(1, Date.now() - windowMs)));
      params.set('limit', '100');
      const data = await get(`/api/twin/message-checks/history?${params.toString()}`);
      if (closed || seq !== historySeq) return;

      const items = Array.isArray(data.items) ? data.items : [];
      const total = typeof data.total === 'number' ? data.total : items.length;
      const blocked = data.counts?.needs_review ?? 0;
      const incomplete = data.counts?.check_unknown ?? 0;

      if (items.length === 0) {
        historySummary.textContent = 'No blocked or incomplete pre-send checks found in this range.';
        historyWrap.replaceChildren(h('p', { class: 'muted small' },
          'Only shared group chats and channels with recorded pre-send AI reply review failures appear here.'));
        return;
      }

      historySummary.textContent = total > items.length
        ? `Showing latest ${items.length} of ${total} flagged checks (${blocked} blocked, ${incomplete} incomplete).`
        : `Showing ${items.length} flagged ${items.length === 1 ? 'check' : 'checks'} (${blocked} blocked, ${incomplete} incomplete).`;

      const rows = items.map(item => {
        const isBlocked = item.verdict === 'needs_review';
        const statusChip = h('span', {
          class: `chip chip-rai ${isBlocked ? 'rai-needs_review' : 'rai-check_unknown'}`,
          'data-rai-state': item.verdict,
        }, isBlocked ? 'Blocked' : 'Incomplete');

        const codeBadge = item.publicReasonCode || item.publicFailure?.code || item.code || 'unknown';
        const reasonText = item.reason
          ? truncate(item.reason.replace(/\s+/g, ' ').trim(), 160)
          : (item.publicFailure ? `${item.publicFailure.code} (${item.publicFailure.stage})` : 'No reason recorded.');

        const { convLink, teamsLink } = renderLinks(item, () => modal.close());

        const actions = [];
        if (item.candidateEventId) {
          actions.push(h('button', {
            type: 'button',
            class: 'ghost small',
            onclick: () => {
              openRaiAudit({
                id: item.candidateEventId,
                conversationId: item.conversationId,
                actorKind: 'bot',
                source: 'bot',
                raw: { rai: { checkId: item.checkId, state: item.verdict, code: item.code } },
              }, checkId => get(
                `/api/twin/conversations/${encodeURIComponent(item.conversationId)}/message-checks/${encodeURIComponent(checkId)}`,
              ));
            },
          }, 'Details'));
        }
        actions.push(h('a', {
          href: item.consoleHref || `#/conversations/${encodeURIComponent(item.conversationId)}`,
          class: 'small',
          onclick: () => modal.close(),
        }, 'Open chat'));

        return h('tr', { 'data-check-id': item.checkId },
          h('td', { class: 'rai-history-ts' }, fmtTs(item.ts)),
          h('td', { class: 'rai-history-conv' },
            h('div', {}, convLink),
            h('div', { class: 'small muted rai-history-conv-meta' },
              item.conversationKind === 'channel' ? 'Channel' : 'Group chat',
              teamsLink ? ' \u00b7 ' : null,
              teamsLink)),
          h('td', {}, statusChip),
          h('td', { class: 'rai-history-reason', title: item.reason || reasonText },
            h('code', { class: 'rai-history-code' }, codeBadge),
            ' ',
            reasonText),
          h('td', { class: 'rai-history-actions' }, ...actions));
      });

      historyWrap.replaceChildren(h('div', { class: 'rai-history-table-wrap' },
        h('table', { class: 'rai-history-table' },
          h('thead', {}, h('tr', {},
            h('th', { scope: 'col' }, 'Time'),
            h('th', { scope: 'col' }, 'Conversation'),
            h('th', { scope: 'col' }, 'Status'),
            h('th', { scope: 'col' }, 'Reason / code'),
            h('th', { scope: 'col' }, 'Actions'))),
          h('tbody', {}, ...rows))));
    } catch (error) {
      if (!closed && seq === historySeq) {
        historySummary.textContent = '';
        historyWrap.replaceChildren(h('p', { role: 'alert', class: 'fail' },
          `Flagged history could not load: ${error.message}`));
      }
    } finally {
      if (!closed && seq === historySeq) {
        historyWrap.removeAttribute('aria-busy');
        refreshHistoryBtn.disabled = false;
      }
    }
  }

  rangeSelect.addEventListener('change', () => { void loadHistory(); });
  statusSelect.addEventListener('change', () => { void loadHistory(); });
  switchTab(activeTab);
  return modal;
}

export async function mountMessageChecks(container, { get, put, post, onStatus, onConfig }) {
  onStatus?.('Loading...');
  container.replaceChildren(h('p', { class: 'muted' }, `Loading ${SETTING_LABELS.review} settings...`));
  try {
    const status = await get('/api/twin/message-checks/status');
    const { config } = status;
    const allowedModels = Array.isArray(status.allowedReviewerModels)
      ? new Set(status.allowedReviewerModels)
      : null;
    const currentMainModel = typeof status.currentMainModel === 'string' && status.currentMainModel.trim()
      ? status.currentMainModel.trim()
      : null;
    const isUnsupportedModel = (id) => Boolean(id) && (
      (allowedModels ? !allowedModels.has(id) : false)
      || (id === config.reviewerModel && config.reviewerModelUnsupported === true)
    );
    onStatus?.({ off: 'Off', on: 'On', 'per-conv': SETTING_LABELS.perChat }[config.mode]);
    onConfig?.(config);
    const mode = h('select', { id: 'ai-check-mode', style: 'max-width:100%' },
      h('option', { value: 'off' }, 'Off — no reply review'),
      h('option', { value: 'on' }, 'On — review outgoing text except verified Owner 1:1'),
      h('option', { value: 'per-conv' }, SETTING_LABELS.perChat));
    mode.value = config.mode;
    const retryOutput = h('input', { id: 'ai-check-retry', type: 'checkbox' });
    retryOutput.checked = config.retryRejectedOutput === true;
    const reviewerModel = h('select', { id: 'ai-check-model' },
      h('option', { value: '' }, 'Follow business session (default)'));
    if (config.reviewerModel) {
      const initialLabel = isUnsupportedModel(config.reviewerModel)
        ? `${config.reviewerModel} (not supported as Reviewer)`
        : config.reviewerModel;
      reviewerModel.append(h('option', { value: config.reviewerModel }, initialLabel));
      reviewerModel.value = config.reviewerModel;
    }

    const dailyAudit = h('input', { id: 'ai-check-daily-audit', type: 'checkbox' });
    dailyAudit.checked = config.dailyAuditEnabled === true;
    const dailyAuditTime = h('input', {
      id: 'ai-check-daily-audit-time',
      type: 'time',
      value: config.dailyAuditTime || DEFAULT_DAILY_AUDIT_TIME,
      'aria-label': 'Daily activity summary local send time',
    });
    const dailyAuditModel = h('select', { id: 'ai-check-daily-audit-model' },
      h('option', { value: '' }, 'Default Copilot model'));
    if (config.dailyAuditModel) {
      dailyAuditModel.append(h('option', { value: config.dailyAuditModel }, config.dailyAuditModel));
      dailyAuditModel.value = config.dailyAuditModel;
    }
    const dailyAuditConsent = h('input', { id: 'ai-check-daily-audit-cost', type: 'checkbox' });
    dailyAuditConsent.checked = config.dailyAuditEnabled === true && !!config.dailyAuditCostConsent;
    let newlyAcknowledgedDailyAudit = false;

    const modelStatus = h('p', { class: 'muted small', role: 'status' }, 'Loading available models...');
    const populateModelSelect = (selectEl, defaultLabel, models, options = {}) => {
      const { labelFor = (model) => model.name, missingSuffix = () => '(not currently available)' } = options;
      const selected = selectEl.value;
      selectEl.replaceChildren(h('option', { value: '' }, defaultLabel),
        ...models.map(model => h('option', { value: model.id }, labelFor(model))));
      if (selected && !models.some(model => model.id === selected)) {
        selectEl.append(h('option', { value: selected }, `${selected} ${missingSuffix(selected)}`));
      }
      selectEl.value = selected;
    };
    const catalog = createModelCatalogLoader(() => get('/api/twin/copilot-models'), () => {
      const models = catalog.models.filter(model => model.id !== 'auto' && model.id !== 'fusion');
      const allowedReviewer = selectAvailableReviewerModels(catalog.models, status.allowedReviewerModels, currentMainModel);
      populateModelSelect(reviewerModel, 'Follow business session (default)', allowedReviewer, {
        labelFor: model => (model.id === currentMainModel ? `${model.name} (current main model)` : model.name),
        missingSuffix: selected => (isUnsupportedModel(selected)
          ? '(not supported as Reviewer)'
          : '(not currently available)'),
      });
      populateModelSelect(dailyAuditModel, 'Default Copilot model', models);
      modelStatus.textContent = catalog.error
        ? `Models unavailable: ${catalog.error.message}. Your saved selection is retained; reload to retry.`
        : 'Only verified Reviewer models and your current main model that are available on your Copilot account are shown.'
          + ' Costs and context limits depend on the selected model.'
          + ' The SDK caches this list for the current Copilot connection. A Settings reload does not refresh it.';
      modelStatus.setAttribute('role', catalog.error ? 'alert' : 'status');
      update();
    });

    const consent = h('input', { id: 'ai-check-cost', type: 'checkbox' });
    consent.checked = config.mode !== 'off' && !!config.costConsent;
    let newlyAcknowledged = false;
    const consentText = h('span', {});
    const approvedSelection = () => !!config.costConsent
      && (config.mode === 'on' && mode.value !== 'off'
        || config.mode === 'per-conv' && mode.value === 'per-conv')
      && (!retryOutput.checked || config.retryRejectedOutput === true);
    const approvedModel = () => reviewerModel.value === (config.reviewerModel ?? '');
    const approvedDailyAudit = () => !!config.dailyAuditCostConsent
      && config.dailyAuditEnabled === true
      && dailyAuditModel.value === (config.dailyAuditModel ?? '');
    const note = h('p', { role: 'status', 'aria-live': 'polite' });
    const update = () => {
      const unsupportedSelected = isUnsupportedModel(reviewerModel.value);
      const missingPreSendConsent = mode.value !== 'off' && (!consent.checked || unsupportedSelected);
      const missingDailyAuditConsent = dailyAudit.checked && !dailyAuditConsent.checked;
      save.disabled = missingPreSendConsent || missingDailyAuditConsent;
      retryOutput.disabled = mode.value === 'off';
      reviewerModel.disabled = mode.value === 'off';
      dailyAuditTime.disabled = !dailyAudit.checked;
      dailyAuditModel.disabled = !dailyAudit.checked;
      dailyAuditConsent.disabled = !dailyAudit.checked;
      consentText.textContent = ' I approve authorization records, full-history fork processing'
        + (retryOutput.checked ? ', one additional business continuation after rejection' : '')
        + ' and additional Copilot costs through my existing account'
        + (reviewerModel.value ? ' using the selected Reviewer model.' : '.');
    };
    const historyBtn = h('button', {
      id: 'ai-check-history-btn',
      type: 'button',
      class: 'ghost',
      onclick: () => openRaiFailureHistoryModal({
        get,
        post,
        canRunAudit: config.dailyAuditEnabled === true && !!config.dailyAuditCostConsent,
      }),
    }, 'View activity & risk history');
    const save = h('button', { type: 'button', onclick: async () => {
      save.disabled = true;
      try {
        const omitDisallowed = mode.value === 'off' && isUnsupportedModel(reviewerModel.value);
        const nextConfig = {
          mode: mode.value,
          ...(retryOutput.checked ? { retryRejectedOutput: true } : {}),
          ...(reviewerModel.value && !omitDisallowed ? { reviewerModel: reviewerModel.value } : {}),
          ...(dailyAudit.checked || config.dailyAuditEnabled !== undefined
            ? { dailyAuditEnabled: dailyAudit.checked } : {}),
          ...(dailyAudit.checked && dailyAuditTime.value
            ? { dailyAuditTime: dailyAuditTime.value }
            : (!dailyAudit.checked && config.dailyAuditTime ? { dailyAuditTime: config.dailyAuditTime } : {})),
          ...(dailyAudit.checked && dailyAuditModel.value
            ? { dailyAuditModel: dailyAuditModel.value }
            : (!dailyAudit.checked && config.dailyAuditModel ? { dailyAuditModel: config.dailyAuditModel } : {})),
        };
        const payload = {
          config: nextConfig,
          acknowledgeProcessingAndCost: newlyAcknowledged,
          ...(newlyAcknowledgedDailyAudit ? { acknowledgeDailyAuditCost: true } : {}),
        };
        await put('/api/twin/message-checks/config', payload);
        await mountMessageChecks(container, { get, put, post, onStatus, onConfig });
      } catch (error) { note.textContent = `Settings not saved: ${error.message}`; update(); }
    } }, `Save ${SETTING_LABELS.review} settings`);
    mode.addEventListener('change', () => {
      newlyAcknowledged = false;
      consent.checked = approvedSelection() && approvedModel();
      update();
    });
    retryOutput.addEventListener('change', () => {
      newlyAcknowledged = false;
      consent.checked = approvedSelection() && approvedModel();
      update();
    });
    reviewerModel.addEventListener('change', () => {
      newlyAcknowledged = false;
      consent.checked = approvedSelection() && approvedModel();
      update();
    });
    dailyAudit.addEventListener('change', () => {
      newlyAcknowledgedDailyAudit = false;
      dailyAuditConsent.checked = dailyAudit.checked && approvedDailyAudit();
      update();
    });
    dailyAuditModel.addEventListener('change', () => {
      newlyAcknowledgedDailyAudit = false;
      dailyAuditConsent.checked = dailyAudit.checked && approvedDailyAudit();
      update();
    });
    dailyAuditTime.addEventListener('change', () => { update(); });
    dailyAuditConsent.addEventListener('change', () => {
      newlyAcknowledgedDailyAudit = dailyAuditConsent.checked;
      update();
    });
    consent.addEventListener('change', () => { newlyAcknowledged = consent.checked; update(); });
    container.replaceChildren(
      h('p', {}, 'Eligible sessions follow the current review policy, including sessions already running. Sessions started without review are not checked or retried, even when review is On; start a new session with review on to use it. Turning review off stops checking and recording.'),
      h('p', {}, 'Sends and edits to this bot’s verified Owner 1:1 skip the Reviewer, including when review is On by default, explicitly On, or per-chat On. Other people’s private chats, groups and channels still follow the configured checks. Owner requests or private card views do not exempt a shared destination. Access, tool and risk controls are unchanged.'),
      ...(config.defaultedFromDogfood ? [h('p', { role: 'status' },
        'Default settings enable independent review and one retry, including full-history fork processing and additional Copilot costs. This is not a saved processing/cost approval. Choose Off and save to keep this disabled across restarts.')] : []),
      h('p', {}, h('label', { for: mode.id }, 'Mode ', mode)),
      h('p', {}, h('label', { for: reviewerModel.id }, 'Reviewer model ', reviewerModel)),
      modelStatus,
      ...(config.reviewerModelUnsupported ? [h('p', { role: 'alert' },
        'Your saved Reviewer model is not in the supported Reviewer model list. Select a verified Reviewer model, your current main model, or Follow business session (default) and save, or switch Mode to Off.')] : []),
      h('p', {}, h('label', { for: retryOutput.id }, retryOutput,
        ' Revise a rejected reply once')),
      ...(config.legacyConversationId !== undefined || config.requiresAuthorizationConsent ? [h('p', { role: 'alert' },
        'This inactive configuration has no supported recorded approval. Select a scope and approve processing and cost to enable message checks. Existing approved settings are not disabled by upgrade.')] : []),
      h('p', {}, h('label', { for: consent.id }, consent, consentText)),
      h('div', { class: 'rai-digest-box' },
        h('div', { class: 'rai-digest-head' },
          h('strong', {}, 'Post-hoc daily activity summary & risk audit'),
          ' ',
          h('span', {
            class: 'settings-tag',
            'data-kind': 'experimental',
            title: 'Experimental feature — off by default',
          }, 'Experimental')),
        h('p', { class: 'rai-digest-row' },
          h('label', { for: dailyAudit.id }, dailyAudit,
            ' Enable daily activity summary & inappropriate-response risk audit (Owner 1:1)'),
          ' ',
          h('label', { for: dailyAuditTime.id, class: 'rai-digest-time-label' },
            'at ', dailyAuditTime, ' (local time)')),
        h('p', { class: 'rai-digest-row' },
          h('label', { for: dailyAuditModel.id }, 'Audit model ', dailyAuditModel)),
        ...(config.requiresDailyAuditConsent ? [h('p', { role: 'alert', class: 'small' },
          'Daily activity audit was disabled because no saved processing/cost approval was found. Approve below to re-enable.')] : []),
        h('p', { class: 'small' },
          h('label', { for: dailyAuditConsent.id }, dailyAuditConsent,
            ' I approve isolated post-hoc LLM analysis of recorded shared group chat and channel messages and additional Copilot costs through my existing account.')),
        h('p', { class: 'muted small' },
          'Off by default, independent of pre-send review. Copilot analyzes a sample of sent replies from the last 24 hours and nearby messages in a separate session without tools or memory. Scheduled reports go only to your verified Owner 1:1. The last 30 reports, including manual runs, stay in this Console.')),
      h('div', { class: 'rai-settings-actions' }, save, historyBtn),
      note,
    );
    update();
    void catalog.load();
  } catch (error) {
    onStatus?.('Unavailable');
    container.replaceChildren(h('p', { role: 'alert' }, `${SETTING_LABELS.review} settings unavailable: ${error.message}`),
      h('button', { type: 'button', onclick: () => mountMessageChecks(container, { get, put, post, onStatus, onConfig }) }, 'Retry'));
  }
}

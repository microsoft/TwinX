import { h } from './presentation.js';
import { createModelCatalogLoader } from './model-catalog.js';
import { SETTING_LABELS } from './settings-navigation.js';

export async function mountMessageChecks(container, { get, put, onStatus, onConfig }) {
  onStatus?.('Loading...');
  container.replaceChildren(h('p', { class: 'muted' }, `Loading ${SETTING_LABELS.review} settings...`));
  try {
    const { config } = await get('/api/twin/message-checks/status');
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
      reviewerModel.append(h('option', { value: config.reviewerModel }, config.reviewerModel));
      reviewerModel.value = config.reviewerModel;
    }
    const modelStatus = h('p', { class: 'muted small', role: 'status' }, 'Loading available models...');
    const catalog = createModelCatalogLoader(() => get('/api/twin/copilot-models'), () => {
      const selected = reviewerModel.value;
      const models = catalog.models.filter(model => model.id !== 'auto' && model.id !== 'fusion');
      reviewerModel.replaceChildren(h('option', { value: '' }, 'Follow business session (default)'),
        ...models.map(model => h('option', { value: model.id }, model.name)));
      if (selected && !models.some(model => model.id === selected)) {
        reviewerModel.append(h('option', { value: selected }, `${selected} (not currently available)`));
      }
      reviewerModel.value = selected;
      modelStatus.textContent = catalog.error
        ? `Models unavailable: ${catalog.error.message}. Your saved selection is retained; reload to retry.`
        : 'Only the Reviewer uses this model. Costs and context limits depend on the selected model.'
          + ' The SDK caches this list for the current Copilot connection. A Settings reload does not refresh it.';
      modelStatus.setAttribute('role', catalog.error ? 'alert' : 'status');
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
    const note = h('p', { role: 'status', 'aria-live': 'polite' });
    const update = () => {
      save.disabled = mode.value !== 'off' && !consent.checked;
      retryOutput.disabled = mode.value === 'off';
      reviewerModel.disabled = mode.value === 'off';
      consentText.textContent = ' I approve authorization records, full-history fork processing'
        + (retryOutput.checked ? ', one additional business continuation after rejection' : '')
        + ' and additional Copilot costs through my existing account'
        + (reviewerModel.value ? ' using the selected Reviewer model.' : '.');
    };
    const save = h('button', { type: 'button', onclick: async () => {
      save.disabled = true;
      try {
        await put('/api/twin/message-checks/config', {
          config: { mode: mode.value, ...(retryOutput.checked ? { retryRejectedOutput: true } : {}),
            ...(reviewerModel.value ? { reviewerModel: reviewerModel.value } : {}) },
          acknowledgeProcessingAndCost: newlyAcknowledged,
        });
        await mountMessageChecks(container, { get, put, onStatus, onConfig });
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
    consent.addEventListener('change', () => { newlyAcknowledged = consent.checked; update(); });
    container.replaceChildren(
      h('p', {}, 'Eligible sessions follow the current review policy, including sessions already running. Sessions started without review are not checked or retried, even when review is On; start a new session with review on to use it. Turning review off stops checking and recording.'),
      h('p', {}, 'Sends and edits to this bot’s verified Owner 1:1 skip the optional Reviewer, including with On, per-chat On or Preview defaults. Other people’s private chats, groups and channels still follow the configured checks. Owner requests or private card views do not exempt a shared destination. Access, tool and risk controls are unchanged.'),
      ...(config.defaultedFromDogfood ? [h('p', { role: 'status' },
        'Preview defaults enable independent review and one retry, including full-history fork processing and additional Copilot costs. This is not a saved processing/cost approval. Choose Off and save to keep this disabled across restarts and channel changes.')] : []),
      h('p', {}, h('label', { for: mode.id }, 'Mode ', mode)),
      h('p', {}, h('label', { for: reviewerModel.id }, 'Reviewer model ', reviewerModel)),
      modelStatus,
      h('p', {}, h('label', { for: retryOutput.id }, retryOutput,
        ' Revise a rejected reply once')),
      ...(config.legacyConversationId !== undefined || config.requiresAuthorizationConsent ? [h('p', { role: 'alert' },
        'This inactive configuration has no supported recorded approval. Select a scope and approve processing and cost to enable message checks. Existing approved settings are not disabled by upgrade.')] : []),
      h('p', {}, h('label', { for: consent.id }, consent, consentText)),
      save, note,
    );
    update();
    void catalog.load();
  } catch (error) {
    onStatus?.('Unavailable');
    container.replaceChildren(    h('p', { role: 'alert' }, `${SETTING_LABELS.review} settings unavailable: ${error.message}`),
      h('button', { type: 'button', onclick: () => mountMessageChecks(container, { get, put, onStatus, onConfig }) }, 'Retry'));
  }
}

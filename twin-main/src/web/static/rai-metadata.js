// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h, fmtTs } from './presentation.js';
import { openModal } from './dialogs.js';

export function rawEvent(event) {
  if (event.raw && typeof event.raw === 'object') return event.raw;
  try { const raw = JSON.parse(event.rawJson || '{}'); return raw && typeof raw === 'object' ? raw : {}; } catch { return {}; }
}

export function raiMetadata(event) {
  if (event.actorKind !== 'bot' && event.source !== 'bot') return null;
  const rai = rawEvent(event).rai;
  if (!rai || typeof rai.checkId !== 'string' || !rai.checkId
    || !['checking', 'pass', 'needs_review', 'check_unknown'].includes(rai.state)) return null;
  return rai;
}

export function isRaiAuxiliaryEvent(event) {
  const raw = rawEvent(event);
  return event.kind === 'messageCheck' || event.kind === 'peerReceipt' || raw.op === 'message-check-notice'
    || (event.kind === 'botPostFailed' && raw.error?.code === 'MESSAGE_CHECK_REJECTED');
}

function reviewCreditText(credits, valueOnly = false) {
  const known = credits && ['complete', 'partial'].includes(credits.status)
    && Number.isSafeInteger(credits.creditNano) && credits.creditNano >= 0;
  if (!known) return valueOnly ? 'unknown' : 'Review AI credits: unknown.';
  const amount = credits.creditNano / 1e9;
  if (valueOnly) return `${amount}${credits.status === 'partial' ? ' (partial)' : ''}`;
  return `${credits.status === 'partial' ? 'Partial' : 'Actual'} review AI credits: ${amount}.`;
}

export function raiFooterChip(event, onOpen) {
  const rai = raiMetadata(event);
  if (!rai) return null;
  const states = {
    checking: ['◌', 'RAI checking', 'Review is in progress. No delivery is confirmed.'],
    pass: ['✓', 'RAI pass', 'The review passed. A pass is not delivery confirmation.'],
    needs_review: ['⊘', 'RAI blocked', 'The original candidate was withheld after a review concern.'],
    check_unknown: ['⚠', 'RAI unknown', 'The original candidate was withheld because the check was incomplete.'],
  };
  const [icon, label, description] = states[rai.state];
  const code = typeof rai.code === 'string' && /^[a-z0-9_-]{1,80}$/.test(rai.code) ? rai.code : '';
  const creditText = reviewCreditText(rai.credits);
  const attribution = rai.attribution?.status === 'unattributed' ? ' No stable ordinary-turn identity; usage is unattributed.' : '';
  const title = `${description}${code ? ` Code: ${code}.` : ''} ${creditText}${attribution}`;
  return h(onOpen ? 'button' : 'span', {
    class: `chip chip-rai rai-${rai.state}`, role: onOpen ? null : 'status', title,
    type: onOpen ? 'button' : null, 'aria-haspopup': onOpen ? 'dialog' : null,
    onclick: onOpen,
    'aria-label': `${onOpen ? 'Open RAI details. ' : ''}${label}. ${title}`, 'data-rai-state': rai.state,
  }, h('span', { class: 'rai-icon', 'aria-hidden': 'true' }, icon), label,
  onOpen ? h('span', { 'aria-hidden': 'true' }, '\u203a') : null);
}

export function openRaiAudit(event, load) {
  const rai = raiMetadata(event);
  if (!rai) throw new Error('This message has no linked RAI check.');
  let closed = false;
  const content = h('div', { class: 'rai-audit-content', 'aria-live': 'polite' });
  const refresh = h('button', { type: 'button', class: 'ghost small', onclick: () => void reload() }, 'Refresh');
  const modal = openModal({
    title: 'RAI audit',
    subtitle: 'Owner-console details for this message',
    width: '760px',
    bodyNode: h('div', { class: 'rai-audit' }, refresh, content),
    onClose: () => { closed = true; },
  });
  async function reload() {
    refresh.disabled = true;
    content.setAttribute('aria-busy', 'true');
    content.replaceChildren(h('p', { class: 'small muted' }, 'Loading saved review details\u2026'));
    try {
      const data = await load(rai.checkId);
      if (closed) return;
      const { check, candidate } = data;
      if (check?.id !== rai.checkId || candidate?.id !== event.id) {
        throw new Error('The saved check does not match this message.');
      }
      const states = { checking: 'Checking', pass: 'Passed', needs_review: 'Blocked', check_unknown: 'Incomplete' };
      const rejected = data.current && candidate.delivery?.state === 'failed'
        && candidate.delivery.code === 'MESSAGE_CHECK_REJECTED';
      const publicationCheck = data.current && check.code !== 'checking' && candidate.rai
        && (candidate.rai.state !== check.verdict || candidate.rai.code !== check.code) ? candidate.rai : null;
      const publication = !data.current ? 'Not available for this earlier attempt'
        : check.code === 'checking' ? 'Waiting for review'
        : check.verdict === 'needs_review' ? 'Not sent: review concern'
        : check.verdict === 'check_unknown' ? 'Not sent: review incomplete'
        : rejected ? 'Not sent: publication check rejected'
        : candidate.delivery?.state === 'sent' ? 'Confirmed sent'
        : candidate.delivery?.state === 'failed' ? 'Send failed (separate from the review)'
        : 'Not confirmed';
      const failure = check.publicFailure;
      const cacheStatus = ['complete', 'partial'].includes(check.cache?.status) ? check.cache.status : 'unknown';
      const facts = [
        ['Review status', check.code === 'checking' ? 'Checking' : states[check.verdict] || 'Unknown'],
        ['Publication', publication],
        ...(publicationCheck ? [['Publication check',
          `${states[publicationCheck.state] || 'Unknown'} (${publicationCheck.code})`]] : []),
        ['Review code', check.code],
        ['Check ID', check.id],
        ['Attempt ID', check.attemptId || failure?.attemptId || 'Not recorded'],
        ['Started', fmtTs(check.startedAt)],
        ['Business model', check.businessModel || failure?.businessModel || 'Not recorded'],
        ['Reviewer model', failure?.model || check.model || 'Not recorded'],
        ...(failure ? [['Stage', failure.stage], ['Error code', failure.code]] : []),
        ['Review credits', reviewCreditText(check.credits, true)],
        ...(check.billingAttemptId ? [['Billing attempt ID', check.billingAttemptId]] : []),
        ...(check.recheckOf ? [['Previous check ID', check.recheckOf]] : []),
        ['Cache usage', cacheStatus],
        ...(cacheStatus !== 'unknown' ? [
          ['Input tokens', `${check.cache.inputTokens} (${cacheStatus})`],
          ['Cache-read tokens', `${check.cache.cacheReadTokens} (${cacheStatus})`],
        ] : []),
      ];
      content.replaceChildren(
        h('dl', { class: 'rai-audit-facts' }, ...facts.map(([label, value]) => [
          h('dt', {}, label), h('dd', {}, value),
        ]).flat()),
        h('h3', {}, 'Review reason / diagnostic'),
        h('pre', {}, typeof check.reason === 'string' && check.reason
          ? check.reason : 'No detailed review reason was recorded.'),
        h('details', {},
          h('summary', {}, rejected || data.current && ['needs_review', 'check_unknown'].includes(check.verdict)
            ? 'Draft (NOT SENT)' : 'Reviewed draft'),
          h('pre', {}, candidate.text ?? 'The original draft is unavailable in the saved audit.')),
        h('details', {}, h('summary', {}, 'Raw audit record'), h('pre', {}, JSON.stringify(data, null, 2))),
      );
    } catch (error) {
      if (!closed) content.replaceChildren(h('p', { role: 'alert', class: 'fail' },
        `RAI details could not load: ${error.message}`));
    } finally {
      if (!closed) {
        content.removeAttribute('aria-busy');
        refresh.disabled = false;
      }
    }
  }
  void reload();
  return modal;
}

export function deliveryFooterChip(event) {
  const raw = rawEvent(event);
  if (raiMetadata(event)?.state !== 'pass' || raw.delivery?.state !== 'failed' || raw.delivery.code === 'MESSAGE_CHECK_REJECTED') return null;
  return h('span', { class: 'chip chip-delivery-failed', title: 'RAI passed, but publication was not confirmed.',
    'aria-label': 'Delivery failed; separate from the RAI verdict' }, '⚠ delivery failed');
}

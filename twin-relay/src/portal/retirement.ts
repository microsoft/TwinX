// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { BotRecord } from '../registry/bots-repo.js';
import type { PortalSession } from './auth.js';
import { csrfInput } from './csrf.js';
import { esc } from './pages.js';

const scopes = [
  ['personal', 'Personal app', 'Check your own apps. Ask other users to remove their personal copies.'],
  ['teams', 'Teams and channels', 'Check each team and its channels. Coordinate team-wide removal with the team owner.'],
  ['chats', 'Group and meeting chats', 'Check each chat and meeting. Ask the organizer or a chat member for help if needed.'],
] as const;

const outcomes = {
  unknown: 'Unverified / manual follow-up',
  failed: 'Removal failed',
  removed: 'Removed',
  absent: 'Checked — not installed',
};

type Checklist = Record<typeof scopes[number][0], keyof typeof outcomes>;
type Reporter = 'Owner' | 'Admin';

export function readChecklist(fields: Record<string, unknown>): Checklist | null {
  const { personal, teams, chats } = fields;
  const valid = (value: unknown): value is keyof typeof outcomes =>
    typeof value === 'string' && Object.hasOwn(outcomes, value);
  return valid(personal) && valid(teams) && valid(chats) ? { personal, teams, chats } : null;
}

export function needsFollowUp(checks: Checklist): boolean {
  return Object.values(checks).some(value => value === 'unknown' || value === 'failed');
}

function target(bot: BotRecord, retired: boolean): string {
  const manual = bot.provisioningMode === 'manual';
  return `<h1>${retired ? 'Retirement summary' : 'Retire bot'} · <span style="white-space:pre-wrap">${esc(bot.displayName)}</span></h1>
    <p>Bot ID: <code>${esc(bot.botAppId)}</code><br>Teams manifest: <code>${esc(bot.manifestId)}</code></p>
    <p>${manual
      ? '<b>Manual</b> · Only the Portal registration is removed. Your Azure resources are left intact.'
      : '<b>Managed</b> · Removal deletes the Portal registration, Azure Bot and managed identity.'}
    The Teams Developer Portal definition is not deleted.</p>`;
}

function results(checks: Checklist, reporter: Reporter): string {
  return `<h2>Teams cleanup · reported by ${reporter}</h2><ol>${scopes.map(([key, label, help]) => {
    const outcome = checks[key];
    const remaining = outcome === 'unknown' || outcome === 'failed';
    return `<li><p><b>${label}</b> · ${outcome === 'removed' ? `${reporter}-confirmed removal` : outcomes[outcome]}
      ${remaining ? `<br>${help}` : ''}</p></li>`;
  }).join('')}</ol>`;
}

const RETIRE_SUBMIT_SCRIPT = `
(function(){
  var form = document.querySelector('form[data-retire-form]');
  var retireBtn = form && form.querySelector('button[data-retire-submit]');
  if (!form || !retireBtn) return;
  var editBtn = form.querySelector('button[name="step"][value="edit"]');
  var statusEl = form.querySelector('[data-retire-status]');
  var initialLabel = retireBtn.textContent || 'Permanently deprovision';
  var loadingLabel = retireBtn.getAttribute('data-loading-label') || 'Deprovisioning\u2026';
  var submitting = false;
  var disableTimer = null;
  var lastSubmitter = null;

  function resetState() {
    if (disableTimer !== null) {
      clearTimeout(disableTimer);
      disableTimer = null;
    }
    submitting = false;
    lastSubmitter = null;
    retireBtn.disabled = false;
    retireBtn.removeAttribute('aria-disabled');
    retireBtn.removeAttribute('aria-busy');
    retireBtn.classList.remove('btn-loading');
    retireBtn.textContent = initialLabel;
    if (editBtn) editBtn.disabled = false;
    if (statusEl) {
      statusEl.textContent = '';
      statusEl.style.marginTop = '';
    }
  }

  form.addEventListener('click', function(e) {
    var btn = e.target && e.target.closest ? e.target.closest('button[name="step"]') : null;
    if (btn && form.contains(btn)) {
      if (submitting) {
        e.preventDefault();
        return;
      }
      lastSubmitter = btn;
    }
  });

  form.addEventListener('submit', function(e) {
    if (submitting) {
      e.preventDefault();
      return;
    }
    if (e.defaultPrevented) return;
    var submitter = e.submitter || lastSubmitter || retireBtn;
    lastSubmitter = null;
    if (submitter !== retireBtn) return;
    if (typeof form.checkValidity === 'function' && !form.checkValidity()) return;

    submitting = true;
    retireBtn.classList.add('btn-loading');
    retireBtn.setAttribute('aria-disabled', 'true');
    retireBtn.setAttribute('aria-busy', 'true');
    retireBtn.textContent = loadingLabel;
    if (statusEl) {
      statusEl.textContent = 'Deprovisioning bot and cleaning up resources\u2026 Please wait.';
      statusEl.style.marginTop = '6px';
    }
    // Defer disabling until after the browser builds the form payload so step=retire is preserved.
    disableTimer = setTimeout(function() {
      disableTimer = null;
      if (!submitting) return;
      retireBtn.disabled = true;
      if (editBtn) editBtn.disabled = true;
    }, 0);
  });

  window.addEventListener('pageshow', function(e) {
    if (e && e.persisted) resetState();
    else if (!submitting && (retireBtn.disabled || retireBtn.classList.contains('btn-loading'))) resetState();
  });
})();
`;

export function retirementForm(bot: BotRecord, session: PortalSession, step: 'check' | 'confirm',
  checks: Checklist = { personal: 'unknown', teams: 'unknown', chats: 'unknown' }, error?: string): string {
  const url = `/portal/bots/${encodeURIComponent(bot.botAppId)}`;
  const owner = bot.ownerOid === session.oid;
  const blocked = needsFollowUp(checks);
  const canSubmitRetire = step === 'confirm' && !(blocked && !owner);
  const form = step === 'check' ? `
    <h2>1 · Remove the app in Teams first</h2>
    <p>Open <b>Apps → Manage your apps</b> in Teams. Check each scope in order and record the result.
      Portal cannot discover, remove or verify installations. Leave anything uncertain unverified.</p>
    <ol>${scopes.map(([key, label, help]) => `<li>
      <label for="${key}">${label}</label>
      <select name="${key}" id="${key}" aria-describedby="${key}-help">${Object.entries(outcomes).map(([value, text]) =>
        `<option value="${value}"${checks[key] === value ? ' selected' : ''}>${text}</option>`).join('')}</select>
      <p class="help" id="${key}-help">${help}</p></li>`).join('')}</ol>
    <div class="form-actions" style="margin-top:18px"><button name="step" value="review">Review results</button><a class="btn btn-neutral" href="${url}">Back to bot</a></div>` : `
    ${results(checks, owner ? 'Owner' : 'Admin')}
    ${scopes.map(([key]) => `<input type="hidden" name="${key}" value="${checks[key]}">`).join('')}
    ${blocked ? `<p class="flash warn" role="alert">Cleanup is incomplete. Retry in Teams first.
      Remaining installations may stop working and be difficult to remove after retirement. Only the owner can continue with unresolved items.</p>` : ''}
    ${canSubmitRetire ? `
      ${blocked ? `<label><input type="checkbox" name="override" value="accept" required autocomplete="off">
        I accept the risk and will handle the remaining Teams installations manually.</label>` : ''}
      <h2>2 · Confirm irreversible removal</h2>
      <p>This disconnects the bot and cannot be undone.</p>
      <label for="confirmName">Type <b style="white-space:pre-wrap">${esc(bot.displayName)}</b> exactly to confirm</label>
      <input type="text" id="confirmName" name="confirmName" required autocomplete="off" spellcheck="false">
      <p><button type="submit" class="btn-danger" name="step" value="retire" data-retire-submit data-loading-label="Deprovisioning…">Permanently deprovision</button></p>
      <p class="help" role="status" aria-live="polite" data-retire-status style="margin:0"></p>` : ''}
    <div class="form-actions" style="margin-top:14px"><button type="submit" class="btn-neutral" name="step" value="edit" formnovalidate>Retry or edit checks</button><a class="btn btn-neutral" href="${url}">Back to bot</a></div>`;
  return `<article class="card" style="overflow-wrap:anywhere">${target(bot, false)}
    ${bot.status === 'deprovisioning' ? '<p class="flash warn">Removal started earlier. Check the resource status before retrying.</p>' : ''}
    ${error ? `<p class="flash error" role="alert">${esc(error)}</p>` : ''}
    <form method="post" action="${url}/retire"${canSubmitRetire ? ' data-retire-form' : ''}>${csrfInput(session.csrfToken)}
      <input type="hidden" name="revision" value="${esc(bot.revision)}">
      <input type="hidden" name="botAppId" value="${esc(bot.botAppId)}">
      ${form}
    </form></article>${canSubmitRetire ? `<script>${RETIRE_SUBMIT_SCRIPT}</script>` : ''}`;
}

export function retirementSummary(bot: BotRecord, summary: string, session: PortalSession): string {
  const data: Record<string, unknown> = JSON.parse(summary);
  const checks = readChecklist(data);
  if (!checks || (data.reporter !== 'Owner' && data.reporter !== 'Admin')) throw new Error('Invalid retirement summary');
  if (bot.status === 'deprovisioning') {
    return retirementForm(bot, session, 'check', checks, `Removal is not confirmed. Showing the last checks reported by ${data.reporter}.`);
  }
  return `<article class="card" style="overflow-wrap:anywhere">${target(bot, true)}
    <p class="flash ok" role="status">Registration removed. The bot is disconnected.</p>
    ${needsFollowUp(checks) ? '<p class="flash warn">Owner override used. Follow up in Teams → Apps → Manage your apps.</p>' : ''}
    ${results(checks, data.reporter)}
    <p>Bookmark this page to revisit these results. <a href="/portal">Back to Portal</a></p></article>`;
}

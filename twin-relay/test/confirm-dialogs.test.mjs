// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Tests for the two portal confirmation dialogs (create-bot data-collection
// consent + download-zip sharing warning). Pure render/string tests
// against the compiled pages.ts helpers — they lock the MANDATED copy (so the
// facts can't silently drift), the no-JS fallbacks (required consent checkbox +
// zip interstitial with a confirmed=1 link), and the trigger wiring (data-cf on
// forms + zip links) + the shared <dialog> in the shell.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  renderCreateConsentBody, renderZipRiskBody, createConsentTemplate, zipRiskTemplate,
  renderZipConfirmPage, renderRegisterForm, renderBotsList,
} from '../dist/portal/pages.js';

const session = { oid: 'o1', upn: 'u@x.com', name: 'User', exp: 0 };
const plain = (s) => {
  let prev;
  let cur = s;
  do { prev = cur; cur = cur.replace(/<[^>]+>/g, ''); } while (cur !== prev);
  return cur.replace(/\s+/g, ' ').toLowerCase().trim();
};

test('create-bot consent copy states the mandated facts', () => {
  const s = plain(renderCreateConsentBody());
  assert.doesNotMatch(s, /\bwe (?:do not )?collect\b/);
  assert.match(s, /deployed and operated by your organization using twinx, open-source software published by microsoft/);
  assert.match(s, /your organization collects and manages bot activity statistics through its twinx relay/);
  assert.match(s, /microsoft’s twinx development team does not collect or manage these statistics/);
  assert.match(s, /relay runs in your organization’s azure subscription and counts messages sent and received by each bot/);
  assert.match(s, /statistics do not include message content or credentials/);
  assert.match(s, /authorized administrators within your organization can access these statistics to monitor usage/);
  assert.match(s, /refer to your organization’s privacy notice/);
  assert.match(s, /by selecting “agree &amp; create bot,” you consent to your organization’s collection and use of these statistics/);
});

test('download-zip risk copy states the mandated facts', () => {
  const html = renderZipRiskBody();
  const s = plain(html);
  assert.doesNotMatch(s, /internal use only|risks and correct usage|public channel/);
  assert.match(s, /users in your organization’s microsoft entra tenant only/);
  assert.match(s, /ai replies can be wrong.*verify them before acting/);
  assert.match(s, /who can use the bot.*tools and local files.*edit files by mistake.*quote private notes/);
  assert.match(s, /channel or group chat anyone in your organization can join or read/);
  assert.match(s, /all members can see replies posted there, even if they can’t use the bot/);
  assert.ok(html.includes('href="https://github.com/microsoft/TwinX/blob/main/TRANSPARENCY_FAQ.md#how-does-twinx-handle-ai-safety-limitations-and-risk-mitigation"'));
  assert.ok(html.includes('href="/portal/guides/security-and-privacy"'));
  assert.ok(s.includes('environments you trust'), 'only trusted environments');
});

test('dialog <template>s carry title + confirm label + body', () => {
  const c = createConsentTemplate();
  assert.ok(c.includes('id="cf-tpl-create"'));
  assert.match(c, /data-cf-title="Before you create this bot"/);
  assert.match(c, /data-cf-ok="Agree &amp; create bot"/);
  assert.ok(c.includes(renderCreateConsentBody()));
  const z = zipRiskTemplate();
  assert.ok(z.includes('id="cf-tpl-zip"'));
  assert.match(z, /data-cf-title="Before you download/);
  assert.match(z, /data-cf-ok="I understand — download"/);
  assert.ok(z.includes(renderZipRiskBody()));
});

test('zip interstitial (no-JS): risk copy + confirmed link + cancel + shared dialog', () => {
  const html = renderZipConfirmPage({ session, botAppId: 'app-1', displayName: 'My Bot', isAdmin: false, role: 'creator' });
  assert.ok(html.includes(renderZipRiskBody()), 'shows the same warning and guidance links');
  assert.ok(html.includes('/portal/bots/app-1/teams-zip?confirmed=1'), 'download link carries confirmed=1');
  assert.ok(html.includes('href="/portal/bots/app-1"'), 'cancel goes back to the bot');
  assert.ok(html.includes('id="cf-dialog"'), 'shared confirm <dialog> is in the shell');
  assert.ok(html.includes('showModal'), 'confirm utility present');
});

test('register form: no-JS required consent checkbox + auto form gated + create template', () => {
  const html = renderRegisterForm({ session, role: 'creator', publicBaseUrl: 'https://relay.example', presets: [], mode: 'auto' });
  assert.ok(html.includes('name="consent"'), 'consent input present');
  assert.match(html, /name="consent"[^>]*required|required[^>]*name="consent"/, 'checkbox is required for no-JS');
  const gated = html.match(/data-cf="cf-tpl-create"/g) || [];
  assert.equal(gated.length, 1, 'auto form opens the consent dialog');
  assert.ok(html.includes('id="cf-tpl-create"'), 'create consent template present');
  assert.ok(html.includes(`<div class="cf-copy">${renderCreateConsentBody()}</div>`), 'consent copy visible inline (no-JS)');
  assert.ok(html.includes('id="cf-dialog"'), 'shared confirm <dialog> present');
});

test('bots list: zip link opens the risk dialog + risk template present', () => {
  const bot = {
    ownerOid: 'o1', ownerUpn: 'u@x.com', ownerDisplayName: 'U', botAppId: 'app-1',
    uamiName: '', uamiResourceId: '', azureBotName: '', displayName: 'My Bot', manifestId: 'm',
    iconColor: null, iconOutline: null, presetSlug: null, status: 'active', provisioningMode: 'auto',
    createdAt: 0, updatedAt: 0,
  };
  const html = renderBotsList({ session, myBots: [bot], myBotsConnections: {}, canCreate: true, isAdmin: false, role: 'creator' });
  assert.ok(html.includes('data-cf="cf-tpl-zip"'), 'zip link opens the risk dialog');
  assert.ok(html.includes('/portal/bots/app-1/teams-zip?confirmed=1'), 'confirmed=1 nav target');
  assert.ok(html.includes('id="cf-tpl-zip"'), 'zip risk template present on the page');
});

test('shared shell CSS underlines links inside #cf-dialog .cf-copy consistently with renderZipConfirmPage', () => {
  const html = renderZipConfirmPage({ session, botAppId: 'app-1', displayName: 'My Bot', isAdmin: false, role: 'creator' });
  assert.match(html, /\.cf-copy a:not\(\.btn\)[^{]*\{[^}]*text-decoration:\s*underline/);
});

// Tests for the two portal confirmation dialogs (create-bot data-collection
// consent + download-zip internal-use risk warning). Pure render/string tests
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
  assert.ok(s.includes('activity data'), 'mentions activity data');
  assert.ok(s.includes('message counts'), 'example: message counts');
  assert.ok(s.includes('not collect any message content'), 'does NOT collect message content');
  assert.ok(s.includes('not collect any credentials'), 'does NOT collect credentials');
  assert.ok(s.includes('consent to this activity-data collection'), 'consent by creating');
});

test('download-zip risk copy states the mandated facts', () => {
  const s = plain(renderZipRiskBody());
  assert.ok(s.includes('internal use only'), 'internal use only');
  assert.ok(s.includes('risks and correct usage'), 'understand risks + correct usage');
  assert.ok(s.includes('do not add the bot to a public channel or group chat'), 'no public channel/group chat');
  assert.ok(s.includes('personal data at risk'), 'personal data at risk');
  assert.ok(s.includes('environments you trust'), 'only trusted environments');
});

test('dialog <template>s carry title + confirm label + body', () => {
  const c = createConsentTemplate();
  assert.ok(c.includes('id="cf-tpl-create"'));
  assert.match(c, /data-cf-title="Before you create this bot"/);
  assert.match(c, /data-cf-ok="Agree &amp; create bot"/);
  assert.ok(plain(c).includes('message counts'));
  const z = zipRiskTemplate();
  assert.ok(z.includes('id="cf-tpl-zip"'));
  assert.match(z, /data-cf-title="Before you download/);
  assert.match(z, /data-cf-ok="I understand — download"/);
  assert.ok(plain(z).includes('internal use only'));
});

test('zip interstitial (no-JS): risk copy + confirmed link + cancel + shared dialog', () => {
  const html = renderZipConfirmPage({ session, botAppId: 'app-1', displayName: 'My Bot', isAdmin: false, role: 'creator' });
  assert.ok(plain(html).includes('internal use only'), 'shows the risk copy');
  assert.ok(html.includes('/portal/bots/app-1/teams-zip?confirmed=1'), 'download link carries confirmed=1');
  assert.ok(html.includes('href="/portal/bots/app-1"'), 'cancel goes back to the bot');
  assert.ok(html.includes('id="cf-dialog"'), 'shared confirm <dialog> is in the shell');
  assert.ok(html.includes('showModal'), 'confirm utility present');
});

test('register form: no-JS required consent checkbox + both forms gated + create template', () => {
  const html = renderRegisterForm({ session, role: 'creator', publicBaseUrl: 'https://relay.example', presets: [], mode: 'auto' });
  assert.ok(html.includes('name="consent"'), 'consent input present');
  assert.match(html, /name="consent"[^>]*required|required[^>]*name="consent"/, 'checkbox is required for no-JS');
  const gated = html.match(/data-cf="cf-tpl-create"/g) || [];
  assert.equal(gated.length, 2, 'both auto + manual forms open the consent dialog');
  assert.ok(html.includes('id="cf-tpl-create"'), 'create consent template present');
  assert.ok(plain(html).includes('message counts'), 'consent copy visible inline (no-JS)');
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

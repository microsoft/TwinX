// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import {
  DEFAULT_TEAMS_MANIFEST_TEMPLATE, defaultTeamsManifestTemplate, renderTeamsManifest, normalizeTeamsManifestTemplate,
} from '../dist/portal/teams-manifest-template.js';

const vars = {
  manifestId: '11111111-1111-4111-8111-111111111111',
  botId: '22222222-2222-4222-8222-222222222222',
  ownerName: 'Owner', ownerUpnLocal: 'owner', displayName: 'Twin', displayNameShort: 'Twin',
  botHostname: 'relay.example.com',
};

test('default manifest retains stable schema and console routes with diagnostic shortcuts', () => {
  const result = renderTeamsManifest(normalizeTeamsManifestTemplate(DEFAULT_TEAMS_MANIFEST_TEMPLATE), vars);
  assert.equal(result.id, vars.manifestId);
  assert.equal(result.bots[0].botId, vars.botId);
  assert.equal(result.$schema, 'https://developer.microsoft.com/json-schemas/teams/v1.30/MicrosoftTeams.schema.json');
  assert.equal(result.manifestVersion, '1.30');
  assert.equal(Object.hasOwn(result, 'packageName'), false);
  assert.equal(Object.hasOwn(result.bots[0], 'supportsSessions'), false);
  assert.equal(result.version, '1.2.12');
  assert.equal(result.supportsChannelFeatures, 'tier1');
  assert.equal(result.bots[0].supportsTargetedMessages, true);
  assert.equal(Object.hasOwn(result, 'composeExtensions'), false);
  assert.deepEqual(result.bots[0].scopes, ['personal', 'team', 'groupChat']);
  assert.equal(result.bots[0].commandLists.length, 2);
  assert.deepEqual(result.bots[0].commandLists[0].scopes, ['team', 'groupChat']);
  assert.deepEqual(result.bots[0].commandLists[0].triggers, ['slash']);
  assert.deepEqual(result.bots[0].commandLists[0].commands.map(command => command.title),
    ['usage', 'context', 'session', 'model', 'compact', 'restart', 'btw', 'help', 'diagnose', 'stop', 'new-session', 'fork']);
  for (const key of ['websiteUrl', 'privacyUrl', 'termsOfUseUrl']) assert.equal(result.developer[key], 'https://relay.example.com/portal');
  assert.doesNotMatch(result.description.full, /aka\.ms\/twinbot/);

  const branded = renderTeamsManifest(
    normalizeTeamsManifestTemplate(defaultTeamsManifestTemplate({ TWIN_PORTAL_SHORTLINK: 'https://twin.contoso.example/' })),
    vars,
  );
  for (const key of ['websiteUrl', 'privacyUrl', 'termsOfUseUrl']) assert.equal(branded.developer[key], 'https://twin.contoso.example');
  assert.match(branded.description.full, /Powered by https:\/\/twin\.contoso\.example\./);
  assert.equal(Object.hasOwn(result, 'staticTabs'), false);
  assert.deepEqual(result.validDomains, ['relay.example.com']);
  assert.deepEqual(result.permissions, ['identity', 'messageTeamMembers']);
});

test('personal starters visibly insert explicit safe commands instead of bare chat words', () => {
  const manifest = renderTeamsManifest(DEFAULT_TEAMS_MANIFEST_TEMPLATE, vars);
  const personal = manifest.bots[0].commandLists.find(list => list.scopes.includes('personal'));
  assert.deepEqual(personal.scopes, ['personal']);
  assert.equal(personal.triggers, undefined);
  assert.deepEqual(personal.commands.map(command => command.title), ['/help', '/diagnose', '/usage']);
  for (const command of personal.commands) {
    assert.equal(command.type, 'prompt');
    assert.equal(command.prompt, command.title);
    assert.match(command.prompt, /^\/[a-z]+$/);
  }
  assert.ok(manifest.bots[0].commandLists.every(list => list.commands.length <= 12));
});

test('channel and group mention prompts insert addressed slash commands, not bare chat words', () => {
  const manifest = renderTeamsManifest(DEFAULT_TEAMS_MANIFEST_TEMPLATE, vars);
  const shared = manifest.bots[0].commandLists.find(list => list.triggers?.includes('slash'));
  for (const command of shared.commands) {
    assert.ok(!command.title.startsWith('/'), 'slash menu titles stay bare');
    assert.equal(command.type, 'prompt');
    assert.equal(command.prompt, `/${command.title}`);
  }
});

test('substitution treats quotes, backslashes, dollar syntax and placeholder-like names as data', () => {
  const name = 'A "B" \\ $& {{botId}}';
  const result = renderTeamsManifest(DEFAULT_TEAMS_MANIFEST_TEMPLATE, { ...vars, ownerName: name, displayName: name, displayNameShort: name });
  const roundtrip = JSON.parse(JSON.stringify(result));
  assert.equal(roundtrip.developer.name, name);
  assert.equal(roundtrip.name.short, name);
  assert.equal(roundtrip.bots[0].botId, vars.botId);
});

test('admins can change manifest versions and fields but not substitute another bot identity', () => {
  const template = JSON.parse(DEFAULT_TEAMS_MANIFEST_TEMPLATE);
  template.version = '1.3.0';
  template.description.full = 'New release for {{displayName}}';
  const text = normalizeTeamsManifestTemplate(JSON.stringify(template));
  assert.equal(renderTeamsManifest(text, vars).description.full, 'New release for Twin');
  for (const bad of [
    '{', '[]', '', 'x'.repeat(16001),
    JSON.stringify({ ...template, id: vars.manifestId }),
    JSON.stringify({ ...template, description: { short: 'ok', full: '{{unknown}}' } }),
    JSON.stringify({ ...template, version: 'not-a-version' }),
    JSON.stringify({ ...template, icons: { color: 'missing.png', outline: 'outline.png' } }),
    JSON.stringify({ ...template, developer: { ...template.developer, websiteUrl: 'javascript:alert(1)' } }),
  ]) assert.throws(() => normalizeTeamsManifestTemplate(bad));
});

test('existing custom templates are not upgraded or given new entry points implicitly', () => {
  const template = JSON.parse(DEFAULT_TEAMS_MANIFEST_TEMPLATE);
  template.version = '1.2.9';
  template.validDomains = ['{{botHostname}}'];
  const result = renderTeamsManifest(normalizeTeamsManifestTemplate(JSON.stringify(template)), vars);
  assert.equal(result.version, '1.2.9');
  assert.deepEqual(result.validDomains, ['relay.example.com']);
  assert.equal(result.composeExtensions, undefined);
});

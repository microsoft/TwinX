// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { resolvePortalShortlink } from '../shared/instance-config.js';

export const TEAMS_MANIFEST_TEMPLATE_MAX_LENGTH = 16_000;
export const MANIFEST_VARIABLES = [
  'manifestId', 'botId', 'ownerName', 'ownerUpnLocal', 'displayName', 'displayNameShort', 'botHostname',
] as const;
export type ManifestVars = Record<typeof MANIFEST_VARIABLES[number], string>;

export const TEAMS_SLASH_COMMANDS = [
  ['usage', "Show Copilot's native session usage"],
  ['context', "Show Copilot's context window"],
  ['session', 'Show current session info; accepts info, files, plan or checkpoints'],
  ['model', 'Show current model, or supply an available model ID to switch this session'],
  ['compact', 'Compact this idle session; may use the model'],
  ['restart', 'Restart this worker immediately, preserving its session and model'],
  ['btw', 'Ask a side question without interrupting the main task; question and answer stay private'],
  ['help', 'List supported commands'],
  ['diagnose', 'Diagnose in a new channel post or chat thread; optional instruction'],
  ['stop', 'Stop the current turn and cancel queued messages'],
  ['new-session', 'Append confirm to reset model context; preserve conversation history'],
  ['fork', 'Fork this session into a new chat thread or channel post; optional title | body'],
].map(([title, description]) => ({
  title, description: `${description}. Owner only.`,
  // Teams inserts `@bot /name` after the recipient mention, which the relay
  // admits as an addressed command; a bare title would take the chat path.
  type: 'prompt', prompt: `/${title}`,
}));

export const TEAMS_PERSONAL_COMMANDS = [
  ['help', 'Show available commands'],
  ['diagnose', 'Diagnose this conversation in a new chat thread'],
  ['usage', "Show Copilot's native session usage"],
].map(([name, description]) => ({
  title: `/${name}`, description: `${description}. Owner only.`,
  type: 'prompt', prompt: `/${name}`,
}));

export const TEAMS_COMMAND_LISTS = [
  { scopes: ['team', 'groupChat'], triggers: ['slash'], commands: TEAMS_SLASH_COMMANDS },
  { scopes: ['personal'], commands: TEAMS_PERSONAL_COMMANDS },
];

export function defaultTeamsManifestTemplate(env: NodeJS.ProcessEnv = process.env): string {
  const shortlink = resolvePortalShortlink(env)?.replace(/\/$/, '');
  const infoUrl = shortlink ?? 'https://{{botHostname}}/portal';
  const fullDescription = shortlink
    ? `Routes Teams messages to {{ownerName}}'s machine, where the Twin agent generates replies. Personal use only - owner-scoped. Powered by ${shortlink}.`
    : "Routes Teams messages to {{ownerName}}'s machine, where the Twin agent generates replies. Personal use only - owner-scoped.";

  return JSON.stringify({
    $schema: 'https://developer.microsoft.com/json-schemas/teams/v1.30/MicrosoftTeams.schema.json',
    manifestVersion: '1.30',
    version: '1.2.12',
    id: '{{manifestId}}',
    developer: {
      name: '{{ownerName}}',
      websiteUrl: infoUrl,
      privacyUrl: infoUrl,
      termsOfUseUrl: infoUrl,
    },
    name: { short: '{{displayNameShort}}', full: "{{displayName}} ({{ownerName}}'s Twin)" },
    description: {
      short: "{{ownerName}}'s personal Twin",
      full: fullDescription,
    },
    icons: { color: 'color.png', outline: 'outline.png' },
    accentColor: '#4F6BED',
    supportsChannelFeatures: 'tier1',
    bots: [{
      botId: '{{botId}}', scopes: ['personal', 'team', 'groupChat'],
      supportsFiles: false, isNotificationOnly: false,
      supportsTargetedMessages: true,
      commandLists: TEAMS_COMMAND_LISTS,
    }],
    permissions: ['identity', 'messageTeamMembers'],
    validDomains: ['{{botHostname}}'],
  }, null, 2);
}

export const DEFAULT_TEAMS_MANIFEST_TEMPLATE = defaultTeamsManifestTemplate({});

export class ManifestTemplateValidationError extends Error {}

function invalid(message: string): never {
  throw new ManifestTemplateValidationError(`Teams manifest template: ${message}`);
}

function object(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function substitute(value: unknown, vars: ManifestVars): unknown {
  if (typeof value === 'string') {
    // Work on parsed string values, not raw JSON: quotes and backslashes in
    // bot names remain data and cannot inject manifest properties.
    return value.replace(/\{\{([^{}]+)\}\}/g, (_match, key: string) => {
      if (!MANIFEST_VARIABLES.includes(key as keyof ManifestVars)) invalid(`unknown variable {{${key}}}.`);
      return vars[key as keyof ManifestVars];
    });
  }
  if (Array.isArray(value)) return value.map(item => substitute(item, vars));
  if (object(value)) return Object.fromEntries(Object.entries(value).map(([key, item]) => {
    if (key.includes('{{')) invalid('variables are only allowed in values, not property names.');
    return [key, substitute(item, vars)];
  }));
  return value;
}

function validateManifest(manifest: Record<string, unknown>): void {
  for (const key of ['$schema', 'manifestVersion', 'version', 'id', 'accentColor']) {
    if (typeof manifest[key] !== 'string' || !manifest[key]) invalid(`${key} must be a nonempty string.`);
  }
  if (!/^\d+\.\d+\.\d+$/.test(String(manifest.version))) invalid('version must have the form 1.2.3.');
  if (!/^#[0-9a-f]{6}$/i.test(String(manifest.accentColor))) invalid('accentColor must be a six-digit hex color.');
  for (const [section, limits] of Object.entries({
    name: { short: 30, full: 100 }, description: { short: 80, full: 4000 },
  })) {
    const fields = manifest[section];
    if (!object(fields)) invalid(`${section} must be an object.`);
    for (const [key, max] of Object.entries(limits)) {
      if (typeof fields[key] !== 'string' || !fields[key] || fields[key].length > max) {
        invalid(`${section}.${key} must contain 1-${max} characters.`);
      }
    }
  }
  const developer = manifest.developer;
  if (!object(developer) || typeof developer.name !== 'string' || !developer.name) invalid('developer.name is required.');
  for (const key of ['websiteUrl', 'privacyUrl', 'termsOfUseUrl']) {
    const url = developer[key];
    if (typeof url !== 'string' || !URL.canParse(url) || new URL(url).protocol !== 'https:') invalid(`developer.${key} must be an HTTPS URL.`);
  }
  const icons = manifest.icons;
  if (!object(icons) || icons.color !== 'color.png' || icons.outline !== 'outline.png') invalid('icons must use color.png and outline.png from the ZIP.');
  if (!Array.isArray(manifest.bots) || manifest.bots.length !== 1 || !object(manifest.bots[0])) invalid('exactly one bot is required.');
  const bot = manifest.bots[0];
  if (typeof bot.botId !== 'string' || !Array.isArray(bot.scopes) || !bot.scopes.includes('personal')
    || bot.scopes.some(scope => !['personal', 'team', 'groupChat'].includes(String(scope)))) invalid('botId and valid bot scopes including personal are required.');
  if (bot.supportsSessions !== undefined && typeof bot.supportsSessions !== 'boolean') invalid('supportsSessions must be boolean.');
  if (!Array.isArray(manifest.validDomains) || manifest.validDomains.some(domain => typeof domain !== 'string' || !domain)) invalid('validDomains must be an array of domain strings.');
}

function parseTemplate(value: unknown): Record<string, unknown> {
  if (typeof value !== 'string' || !value.trim() || value.length > TEAMS_MANIFEST_TEMPLATE_MAX_LENGTH) {
    invalid(`provide a JSON object of at most ${TEAMS_MANIFEST_TEMPLATE_MAX_LENGTH} characters.`);
  }
  let template: unknown;
  try { template = JSON.parse(value); } catch (err) {
    if (!(err instanceof SyntaxError)) throw err;
    invalid(`invalid JSON (${err.message}).`);
  }
  if (!object(template)) invalid('the root must be a JSON object.');
  const bots = template.bots;
  if (template.id !== '{{manifestId}}' || !Array.isArray(bots) || bots.length !== 1
    || !object(bots[0]) || bots[0].botId !== '{{botId}}') {
    invalid('keep id={{manifestId}} and bots[0].botId={{botId}} so each download targets its own bot.');
  }
  return template;
}

export function renderTeamsManifest(template: string, vars: ManifestVars): Record<string, unknown> {
  const manifest = substitute(parseTemplate(template), vars);
  if (!object(manifest)) invalid('the rendered manifest must be an object.');
  validateManifest(manifest);
  return manifest;
}

export function normalizeTeamsManifestTemplate(value: unknown): string {
  const template = JSON.stringify(parseTemplate(value), null, 2);
  if (template.length > TEAMS_MANIFEST_TEMPLATE_MAX_LENGTH) invalid('formatted template is too large.');
  renderTeamsManifest(template, {
    manifestId: '11111111-1111-4111-8111-111111111111',
    botId: '22222222-2222-4222-8222-222222222222',
    ownerName: 'Owner', ownerUpnLocal: 'owner', displayName: 'Twin', displayNameShort: 'Twin',
    botHostname: 'relay.example.com',
  });
  return template;
}

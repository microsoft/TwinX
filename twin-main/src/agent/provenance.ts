// TWIN-CTX provenance block — every prompt to the SDK is wrapped with this
// so the agent always knows where the message came from and who the actor is.
//
// Format is YAML-ish inside a sentinel block so LLMs parse it reliably without
// confusing it for the user's actual prompt content.
//
//   <<TWIN-CTX
//   source: schedule
//   chat: { kind: personal, label: "Alice 1:1" }
//   actor: { kind: system, name: "Schedule: daily-standup" }
//   scheduleId: sch.daily-standup
//   ts: 2026-05-18T09:00:00.000Z
//   TWIN-CTX>>
//
//   <actual prompt body>

import { AAD_OBJECT_ID_PATTERN, botUserId, type GlobalUsersRepo, type UserRole } from '../repo/global-users.js';

export type ProvenanceSource = 'teams' | 'web-ui' | 'schedule' | 'personal-fork' | 'twin-subagent' | 'subagent' | 'test-chat' | 'bot' | 'system';

export interface ConversationContext {
  kind: 'personal' | 'groupChat' | 'channel' | 'unknown';
  label: string;
}

export type ActorContext = (
  | {
      kind: 'user';
      role: 'owner' | 'non-owner';
      name?: string;
      aadId?: string;
    }
  | {
      kind: 'system' | 'subagent' | 'bot';
      name?: string;
      botId?: string;
      role?: never;
      aadId?: never;
    }) & { roleGuidance?: UserRole };

export function buildActorContext(input: {
  source: ProvenanceSource;
  ownerAadId: string;
  name?: string;
  aadId?: string;
  botId?: string;
  users?: Pick<GlobalUsersRepo, 'getRole'>;
}): ActorContext {
  if (input.source === 'schedule' || input.source === 'system') return { kind: 'system', name: input.name };
  if (input.source === 'twin-subagent' || input.source === 'subagent') return { kind: 'subagent', name: input.name };
  const actor: ActorContext = input.source === 'bot'
    || input.source === 'personal-fork' && input.botId !== undefined ? {
    kind: 'bot', name: input.name, ...(input.botId ? { botId: input.botId } : {}),
  } : {
    kind: 'user',
    role: input.aadId?.toLowerCase() === input.ownerAadId.toLowerCase() ? 'owner' : 'non-owner',
    name: input.name,
    aadId: input.aadId,
  };
  const identity = actor.kind === 'bot'
    ? actor.botId && AAD_OBJECT_ID_PATTERN.test(actor.botId) ? botUserId(actor.botId) : undefined
    : actor.kind === 'user' && actor.role !== 'owner' && actor.aadId && AAD_OBJECT_ID_PATTERN.test(actor.aadId)
      ? actor.aadId.toLowerCase() : undefined;
  const roleGuidance = identity ? input.users?.getRole(identity) : null;
  return roleGuidance ? { ...actor, roleGuidance } : actor;
}

/** Structured @-mention parsed from activity.entities. Excludes the bot's
 *  own mention (which is implicit — the message was delivered to the bot).
 *  Lets the agent see "who else was tagged" without parsing raw <at> markup. */
export interface MentionContext {
  displayName: string;
  /** Teams conversation MRI of the mentioned person / tag group (e.g.
   *  `8:orgid:…` or `29:…`). NOTE: this is NOT an AAD object id — Bot Framework
   *  mention entities don't carry the AAD oid, so it must not be used for AAD
   *  permission checks. (Issue #54.) */
  mri?: string;
  /** Real AAD object id, resolved relay-side from the MRI via
   *  getConversationMember. Present only when resolution succeeded. Safe to use
   *  for identity (unlike `mri`). (Issue #54.) */
  aadId?: string;
}

/** A quoted / replied-to message inlined from the inbound activity. Teams puts
 *  the quoted author + preview in a `<blockquote itemtype=.../Reply>` inside the
 *  message's text/html body-render (not in `activity.text`). See issue #54. */
export interface QuotedContext {
  /** Teams messageId of the quoted message, when available. */
  messageId?: string;
  /** Display name of the quoted message's author, when available. */
  author?: string;
  /** Quoted body text (plain, HTML-stripped, truncated to ≤500 chars). */
  text: string;
}

/** A hyperlink recovered from the message body. The real URL lives only in the
 *  text/html body-render `<a href>`; `activity.text` carries just the anchor
 *  text, so without this the agent can't see where a link points. (Issue #54.) */
export interface LinkContext {
  url: string;
  /** Anchor text the user saw (may differ from the URL). */
  text?: string;
}

/** A non-text attachment (image / file / card) summary. We surface only
 *  type + name + download URL — never inline raw bytes or card JSON. The
 *  synthetic text/html body-render attachment is excluded. (Issue #54.) */
export interface AttachmentContext {
  contentType: string;
  name?: string;
  /** Download URL (Bot Framework / Skype media), when present. */
  url?: string;
}

export interface Provenance {
  conversationNames?: import('../conversation-context.js').CurrentConversationContext['names'];
  source: ProvenanceSource;
  chat: ConversationContext;
  actor: ActorContext;
  /** Other people / tags @-mentioned in the same message (bot mention removed). */
  mentions?: MentionContext[];
  /** Quoted / replied-to message inlined from the inbound activity. */
  quoted?: QuotedContext;
  /** Hyperlinks recovered from the message body (real URLs, not anchor text). */
  links?: LinkContext[];
  /** Teams `activity.id` of the inbound message that triggered this turn.
   *  Visible to the LLM in chat history so it can `reaction.targetMessageId`
   *  the correct user message without guessing. Empty for synthetic /
   *  schedule triggers that aren't bound to a real Teams activity. */
  messageId?: string;
  scheduleId?: string;
  scheduleAuthorization?: ReturnType<typeof import('../schedule/authorization.js').scheduledAuthorizationEvidence>;
  subAgentId?: string;
  sessionId?: string;
  scenario?: string;
  ts: number;
}

export function buildTwinCtxBlock(prov: Provenance, includeHumanIdentity = true): string {
  const lines: string[] = ['<<TWIN-CTX'];
  lines.push(`source: ${prov.source === 'subagent' ? 'twin-subagent' : prov.source}`);
  lines.push(`chat: { kind: ${prov.chat.kind}, label: ${quote(prov.chat.label)} }`);
  if (prov.conversationNames) lines.push(`conversationNames: ${JSON.stringify(prov.conversationNames)}`);
  const actorBits: string[] = [`kind: ${prov.actor.kind}`];
  if (includeHumanIdentity || prov.actor.kind !== 'user') {
    if (prov.actor.kind === 'user' && prov.actor.role) actorBits.push(`role: ${prov.actor.role}`);
    if (prov.actor.name) actorBits.push(`name: ${quote(prov.actor.name)}`);
    if (prov.actor.aadId) actorBits.push(`aadId: ${prov.actor.aadId}`);
  }
  if (prov.actor.kind === 'bot' && prov.actor.botId) actorBits.push(`botId: ${prov.actor.botId}`);
  lines.push(`actor: { ${actorBits.join(', ')} }`);
  if (prov.actor.roleGuidance && (includeHumanIdentity || prov.actor.kind !== 'user')) {
    lines.push(`roleGuidance: ${JSON.stringify(prov.actor.roleGuidance)}`);
  }
  if (prov.messageId) lines.push(`msgId: ${prov.messageId}`);
  // Mentions are NOT surfaced as a structured block here: each is already inlined
  // in the message body as `<at>Name:aadId</at>` (see teams-inbound.ts), which is
  // the single source of truth the agent reads and echoes back. (#54)
  if (prov.quoted) {
    const bits: string[] = [];
    if (prov.quoted.messageId) bits.push(`messageId: ${prov.quoted.messageId}`);
    if (prov.quoted.author) bits.push(`author: ${quote(prov.quoted.author)}`);
    bits.push(`text: ${quote(prov.quoted.text)}`);
    lines.push(`quoted: { ${bits.join(', ')} }`);
  }
  // NOTE: hyperlinks are inlined into the message body as markdown links (see
  // teams-inbound.ts), and images as `[image: <name>]` placeholders, so the
  // agent reads them in position. Non-image attachments are logged + dropped
  // (server.ts), so there is no `attachments:` block. (#54)
  if (prov.scheduleId) lines.push(`scheduleId: ${prov.scheduleId}`);
  if (prov.source === 'schedule' && prov.scheduleAuthorization) {
    lines.push(`scheduleAuthorization: ${JSON.stringify(prov.scheduleAuthorization)}`);
  }
  if (prov.subAgentId) lines.push(`subAgentId: ${prov.subAgentId}`);
  if (prov.sessionId) lines.push(`sessionId: ${prov.sessionId}`);
  if (prov.scenario) lines.push(`scenario: ${quote(prov.scenario)}`);
  lines.push(`ts: ${new Date(prov.ts).toISOString()}`);
  lines.push('TWIN-CTX>>');
  return lines.join('\n');
}

export function wrapPrompt(prov: Provenance, body: string, includeHumanIdentity = true): string {
  return `${buildTwinCtxBlock(prov, includeHumanIdentity)}\n\n${body}`;
}

// NOTE: The system-prompt slice that teaches the agent how to read TWIN-CTX
// blocks lives in agents/parts/twin-ctx.md and is loaded by the orchestrator
// via loadPart('twin-ctx'). Edit that file (or use the web UI) — don't
// re-inline the text here.

function quote(s: string): string {
  if (/^[A-Za-z0-9._\-:/ ]+$/.test(s)) return `"${s}"`;
  return JSON.stringify(s);
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Capability tokens twin-main advertises to the relay on the WS handshake
// (reported as `auth.caps` in src/relay/client.ts, alongside `version`).
//
// The relay stores them per bot (relay state.ts:BotState.caps) and the
// management portal feature-detects optional agent behaviors from them — e.g.
// the `update` token gates the remote "Update" button in the portal's bot list.
//
// Backward compatibility (both directions) rides on this being additive:
//   - An OLD relay ignores the unknown `auth.caps` field entirely.
//   - An OLD agent reports no caps; the relay/portal treat that as "feature not
//     supported" (button hidden, hint shown) — never a crash.
// So keep this list APPEND-ONLY and each token STABLE: once shipped, a token is
// a contract other components key off.

/**
 * `update` — this build supports being updated + restarted:
 *   - locally, via the web console "Update" button (POST /api/update), and
 *   - remotely, via the relay `command` WS event (portal "Update" button),
 * both of which run `twin update` then `twin restart` on this machine.
 *
 * `workload` — this build exposes `GET /api/twin/workload` (in-flight turns,
 *   running LOCAL sub-agent holds, non-terminal remote sub-agent calls,
 *   imminent schedules) + `POST /api/twin/drain`, and carries `busy`/`idleMs`
 *   on `/api/healthz`. Lets a caller gate a stop/restart on the instance being
 *   idle (the CLI's `--if-idle`). Callers on older bundles get a 404 and must
 *   degrade gracefully (proceed as before).
 */
export const AGENT_CAPABILITIES = ['update', 'workload', 'teams-commands', 'message-check-user-views', 'teams-command-images', 'chat-threads-v1'] as const;

export type AgentCapability = (typeof AGENT_CAPABILITIES)[number];

export const SELF_UPDATE_DISABLED_REASON =
  'Self-update is disabled in source-only TwinX. Upgrade from Git source (`git pull --ff-only && npm run setup`) or offline from a shared zip (`node dist/index.js upgrade --from <zip>`).';

/** Source-only distributions (TwinX) disable Relay self-update by default and
 *  upgrade from Git tags/rebuilds instead of a Relay-hosted update service.
 *  Set `TWIN_DISABLE_SELF_UPDATE=0` or `false` to explicitly re-enable. */
export function isSelfUpdateDisabled(env: NodeJS.ProcessEnv = process.env): boolean {
  const raw = env.TWIN_DISABLE_SELF_UPDATE?.trim().toLowerCase();
  if (raw === '0' || raw === 'false') return false;
  return true;
}

/** Capability tokens to advertise on the handshake (fresh array copy). */
export function agentCapabilities(env: NodeJS.ProcessEnv = process.env): string[] {
  const disableUpdate = isSelfUpdateDisabled(env);
  return AGENT_CAPABILITIES.filter(cap => cap !== 'update' || !disableUpdate);
}

/** Whether this build advertises a given capability token. */
export function hasCapability(cap: AgentCapability, env: NodeJS.ProcessEnv = process.env): boolean {
  return agentCapabilities(env).includes(cap);
}

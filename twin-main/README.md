# `twin-main` — Local TwinX Agent

`twin-main` is the per-user local runtime for **TwinX**. It runs on each user's workstation, connects outbound over an Entra-authenticated WebSocket (`/twin`) to the organization's self-hosted `twin-relay`, orchestrates the GitHub Copilot SDK/CLI, enforces local access and tool policies, persists conversation state in SQLite, and exposes a loopback-only Management Console (`http://127.0.0.1:7321`).

## Prerequisites

- **Node.js 24+** (see root `.node-version`)
- **GitHub Copilot CLI** (`@github/copilot`, authenticated with a GitHub Copilot subscription or BYOK provider)
- Your bot `.zip` downloaded from your organization's self-hosted TwinX Portal (`/portal`) — one combined package used for both local Console onboarding and Teams app upload
- **No Azure CLI (`az`) or Azure subscription** is required on end-user workstations — Relay authentication uses native Microsoft Entra MSAL (Windows WAM / cross-platform loopback PKCE with OS-encrypted persistent cache).

## Quickstart

```bash
cd twin-main
npm run setup
node dist/index.js start
```

(`npm run setup` verifies Node.js 24+, runs `npm ci` from the public npm registry, builds `twin-main`, and verifies local GitHub Copilot CLI sign-in without auto-signing in or installing a global command. You can also run `npm run setup` from the repository root.)

1. Open the local Console at `http://127.0.0.1:7321` (the port automatically floats upward if `7321` is already bound).
2. Drag and drop your downloaded bot `.zip` to complete onboarding.
3. Click **Sign in** (or run `node dist/index.js auth login`) to sign in to your organization's Relay via native MSAL.
4. Ensure GitHub Copilot CLI is signed in (`node dist/index.js login --check` or `node dist/index.js login`).
5. Upload that same `.zip` in Microsoft Teams (**Apps → Manage your apps → Upload a custom app**) and message your bot.

## CLI Subcommands

Run with `node dist/index.js <command>` after `npm run build`:

| Command | Description |
|---|---|
| `start` | Connect to `twin-relay`, run the Copilot SDK orchestrator, and serve the loopback Console (`--port`, `--data-root`, `--data`, `--bot`, `--onboard`) |
| `stop [--if-idle]` | Stop running `twin-main` agent(s) under the configured data root (`--if-idle` skips if a main turn is active) |
| `restart [--if-idle]` | Stop and restart the running `twin-main` agent (`--if-idle` skips if a main turn is active) |
| `upgrade --from <zip>` | Upgrade offline from a local `.zip` built with `npm run pack:client` (supports `--sha256`, `--allow-downgrade`, `--no-restart`, `--force`) |
| `auth login` | Complete native MSAL sign-in for your organization's Relay |
| `login [--check]` | Sign in to (or check status of) the GitHub Copilot CLI |
| `install-cli` | Idempotently install the optional `@github/copilot` CLI |
| `status` | Print config, SQLite schema version, runtime lock, and quick Relay probe |
| `migrate` | Create or upgrade `<data>/twin.db` to the current SQLite schema |
| `local --data <dir>` | Run Twin locally with text input and captured results (no Relay needed) |
| `autostart` | Start bots with `autoStart` enabled in `local-overrides.json` |

## Security Defaults & Local Configuration

Fresh installations apply secure-by-default settings:

- **Loopback-only Console:** Bound strictly to `127.0.0.1` with a global `Host` allowlist (`127.0.0.1`, `localhost`, `[::1]`) on all HTTP methods to prevent DNS rebinding, plus route-level rate limiting.
- **Caller access & tool policy:** Non-owner access defaults to `allowlist`; `ExternalToolPolicy` defaults to `enabled: true`, `mode: "none"`.
- **WorkIQ MCP:** Defaults to **OFF** across all conversations (strict opt-in per conversation in Console).
- **Copilot OS Command Sandboxing (MXC / Seatbelt / `bwrap`):** Enabled by default on supported hosts (`enabled: true`, `sandboxMcpServers: true`, `allowBypass: false`). See [SECURITY.md](../SECURITY.md) for host-support boundaries.
- **Sandbox network access:** Sandboxed commands and local stdio MCP servers block outbound and host-local connections by default. To [opt in](../twin-relay/handbook/security-and-privacy.md#restrict-network-access-for-tools), set `allowOutbound` or `allowLocalNetwork` to `true` under `sandbox.userPolicy.network` and restart the client. This policy does not cover the `twin-main` host process or Azure Relay.

### Per-workstation `local-overrides.json`

Keep portable Relay onboarding config (`config.json` imported from your bot `.zip`) separate from workstation-specific preferences. Place optional per-machine overrides in `<bot-data-dir>/local-overrides.json` (only allowlisted fields parsed by `src/config.ts` are honored; unknown keys are logged and ignored):

```json
{
  "sandbox": {
    "enabled": true,
    "failIfUnavailable": false,
    "allowBypass": false
  },
  "consoleHomeTab": "conversations"
}
```

With sandboxing enabled, an explicit `supported: false` from Copilot blocks session creation and resume with `SANDBOX_UNAVAILABLE`, even with the settings above. TwinX does not send the message or retry without the sandbox. If the host check is missing or throws, TwinX passes the enabled policy to Copilot by default. Set `"failIfUnavailable": true` to block those sessions too.

## Development & Tests

```bash
cd twin-main
npm ci
npm run build        # Builds backend TypeScript + frontend bundle + static assets
npm test             # Runs unit tests (no Azure credentials required)
npm run dev          # Watch-mode local backend development
```

## Directory Layout

```text
twin-main/
├── agents/          # Main agent persona and shared runtime prompt parts
├── config/          # Default configuration templates
├── frontend/        # Console frontend TypeScript/React source (built via Vite)
├── scripts/         # Build, static asset verification, and helper scripts
├── src/
│   ├── index.ts     # CLI entrypoint
│   ├── config.ts    # Bundle config & local-overrides.json resolution
│   ├── db.ts        # SQLite schema and migrations
│   ├── agent/       # Copilot SDK orchestrator, workers, sandbox, guardrails
│   ├── auth/        # Native MSAL / WAM / loopback PKCE token provider
│   ├── repo/        # SQLite repositories
│   ├── relay/       # Outbound Socket.IO client to twin-relay
│   └── web/         # Loopback Console HTTP server & static assets
└── test/            # Node test runner unit & contract tests
```

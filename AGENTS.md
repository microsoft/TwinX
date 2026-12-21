# AGENTS.md

Instructions for AI coding agents working in `microsoft/TwinX`.
For CLA, Code of Conduct, and general contributor guidelines, see [CONTRIBUTING.md](CONTRIBUTING.md).

## Repository Map

| Path | Responsibility | Runtime |
| --- | --- | --- |
| `protocol/` | Shared WebSocket, Relay, Peer, and config `.d.ts` contracts | TypeScript |
| `twin-main/` | Local workstation client, loopback Console (`127.0.0.1`), native MSAL auth, Copilot SDK orchestration | Node.js 24+ |
| `twin-relay/` | Single-tenant self-hosted Teams Bot gateway, Management Portal, Handbook source, `.mjs` Azure deploy scripts | Node.js 22 LTS (App Service) / 24+ (local) |
| `twin-peer-service/` | Optional A2A Twin-to-Twin directory and routing service | Node.js 24+ |
| `twin-identity-provider/` | Optional Entra Managed Identity OAuth 2.0 / JWKS token broker (`jose`) | Node.js 22+ |
| `docs/`, `scripts/`, `tests/` | Architecture/deployment docs, lockfile & Azure helpers, root and E2E tests | Node.js 24+ |

## Build & Verification Commands

Run the smallest targeted check for your change; run broader checks when touching shared contracts, lockfiles, or multiple packages.

```bash
# Root-level verification (matches .github/workflows/ci.yml)
npm run check:lockfiles          # All lockfiles must resolve only from https://registry.npmjs.org/
npm run build:all                # Build all 4 packages
npm run test:all                 # Lockfile check + all 4 package suites + root tests + Tier 1 smoke E2E
npm run test:e2e:smoke           # Offline process smoke E2E
npm run test:e2e:lab             # Local lab E2E suite

# Targeted package loops
npm --prefix twin-main run build
npm --prefix twin-main run build:frontend
npm --prefix twin-main test
npm --prefix twin-relay run build
npm --prefix twin-relay run handbook
npm --prefix twin-relay test
npm --prefix twin-peer-service test
npm --prefix twin-identity-provider test
```

- **Protocol changes (`protocol/*.d.ts`):** Rebuild and run `node --test test/relay-handshake.test.mjs` in `twin-main` and `node --test test/protocol-core-contract.test.mjs` in `twin-relay`.
- **Single test file:** Run `node --test test/<file>.test.mjs` inside the package after building TypeScript.
- **WorkIQ lockfile:** If changing `twin-main/config/workiq-mcp/package.json`, regenerate its `package-lock.json` against `https://registry.npmjs.org/` with `--package-lock-only --ignore-scripts`.

## Architecture & Scope Rules

- **Prefer `twin-main` for feature work:** Change `twin-relay` or `twin-peer-service` only when the local client cannot satisfy the requirement alone.
- **Keep `twin-relay` message-stateless:** Azure Tables store routing and bot metadata only — never persist Teams message bodies in cloud storage.
- **Source-only, self-hosted distribution:** Do not add remote self-update endpoints, hosted installer scripts, or precompiled binary distribution flows. Client upgrades use local git source or an explicit local `.zip` (`upgrade --from <local-zip>`).
- **Update user docs with behavior changes:** When changing user-visible capabilities, update the matching guide in `twin-relay/handbook/` and verify with `twin-relay` tests. Keep root `README.md` concise.
- **Runtime prompts & tool contracts (`twin-main/agents/`):**
  - Keep system prompt prefixes and tool ordering deterministic for prompt-cache reuse; put volatile per-turn facts in turn context.
  - Enforce access control and tool policies in code, never solely through prompts.
  - Do not use regexes or keyword lists to infer free-form natural-language user intent (structured commands and tool arguments are fine).

## Security & Default Guardrails (Do Not Weaken)

- **Token-only authentication:** Use Microsoft Entra Managed Identities, Workload Identity Federation, or interactive MSAL/OAuth. Never introduce client secrets, storage account keys, connection strings, device-code flow, or committed tokens/PATs.
- **Preserve fail-closed OSS defaults:**
  - Non-owner caller access defaults to `allowlist` and tool access defaults to `none` (`Chat only`).
  - Outbound AI reply review (`message-checks`) and OS command sandboxing (`twin-main/src/agent/sandbox.ts`) stay enabled by default.
  - Ambient Copilot config discovery (`enableConfigDiscovery`), WorkIQ MCP, and GitHub Copilot Connectors stay **off** by default (explicit opt-in only); keep MCP OAuth token storage in-memory.
  - Local Console stays loopback-only with `Host` allowlist enforcement and DOM-safe Markdown rendering (no raw `innerHTML` sinks).
- **Public dependencies & clean commits:** Lockfiles must use `https://registry.npmjs.org/` only. Never commit tenant/subscription IDs, private transcripts, credentials, or personal data.
- **Vulnerabilities:** Report security or authorization-bypass issues privately via MSRC per [SECURITY.md](SECURITY.md), never in public issues.

## Pull Requests

- Target `main` via pull request (no direct pushes).
- Keep diffs focused on one goal, preserve backward compatibility, and add targeted tests for new or fixed behavior.
- State clearly what was built/tested and any areas not verified.

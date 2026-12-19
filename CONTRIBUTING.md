# Contributing to TwinX

Thank you for your interest in contributing to **TwinX**!

## Contributor License Agreement (CLA)

This project welcomes contributions and suggestions. Most contributions require you to agree to a
Contributor License Agreement (CLA) declaring that you have the right to, and actually do, grant us
the rights to use your contribution. For details, visit [Contributor License Agreements](https://cla.opensource.microsoft.com).

When you submit a pull request, a CLA bot will automatically determine whether you need to provide
a CLA and decorate the PR appropriately (for example, status check or comment). Simply follow the
instructions provided by the bot. You will only need to do this once across all repos using our CLA.

## Code of Conduct

This project has adopted the [Microsoft Open Source Code of Conduct](https://opensource.microsoft.com/codeofconduct/).
For more information see the [Code of Conduct FAQ](https://opensource.microsoft.com/codeofconduct/faq/) or
contact [opencode@microsoft.com](mailto:opencode@microsoft.com) with any additional questions or comments.

## Development Setup

Every package can be built and unit-tested locally without Azure credentials, an Entra tenant, or Teams.

| Environment | Required Node.js | Notes |
|---|---|---|
| Local dev, CI, `twin-main`, `twin-peer-service` | **Node.js 24+** (`.node-version`) | Required for `node --test` and root/client tooling |
| Deployed `twin-relay` (Azure App Service) | **`NODE:22-lts`** (`>=22.0.0`) | Configured by `provision-external.mjs` |
| `twin-identity-provider` | **Node.js 22+** | Express + `jose` token broker |

From the repository root (public registry `https://registry.npmjs.org/` only):

```bash
npm run install:all      # Clean-install all 4 packages from public lockfiles
npm run build:all        # Build all 4 packages
npm run test:all         # Lockfile check + all 4 package suites + root/smoke tests
npm run check:lockfiles  # Verify lockfiles resolve exclusively from registry.npmjs.org
```

Component-level dev loops:
- **`twin-main`:** `npm run dev` (frontend + `tsx` watch), `node dist/index.js local --data ./tmp-local-run` (offline turn test), or Console **Test Chats** (`http://127.0.0.1:7321`).
- **`twin-relay`:** `npm run dev`, `npm run handbook` (rebuild the handbook content pack), `npm run bundle` (single-file esbuild artifact).
- **`protocol`:** After editing `protocol/*.d.ts`, rebuild and run `node --test test/relay-handshake.test.mjs` in `twin-main` and `node --test test/protocol-core-contract.test.mjs` in `twin-relay`.

## Pull Requests

- Target the `main` branch via pull request (no direct pushes to `main`).
- Keep changes focused, preserve backward compatibility, and include targeted unit tests for new or fixed behavior.
- Never commit secrets, tenant/subscription IDs, private tokens, or personal data.
- Follow token-only authentication principles (Microsoft Entra ID Managed Identities, Workload Identity Federation, or interactive OAuth/MSAL — no long-lived client secrets or storage account keys).

## Reporting Security Issues

Please **do not** report security vulnerabilities through public GitHub issues. Follow [SECURITY.md](SECURITY.md) to report vulnerabilities privately via the Microsoft Security Response Center (MSRC).

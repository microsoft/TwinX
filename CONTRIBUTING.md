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

Prerequisites:
- Node.js 24+ (see `.node-version` — used for local development, `twin-main`, `twin-peer-service`, and CI; deployed `twin-relay` runs on Azure App Service `NODE:22-lts`)
- npm (public registry `https://registry.npmjs.org/` only — verified by `node scripts/public-lockfiles.mjs`)

See [Local Development Guide](docs/local-development.md) for watch-mode development and contract test commands. From the repository root, run `npm run install:all && npm run build:all && npm run test:all`, or build and test individual packages without any cloud credentials:

```bash
# Local agent
cd twin-main && npm ci && npm run build && npm test

# Azure Relay & Portal
cd twin-relay && npm ci && npm run build && npm test

# Optional Peer Service
cd twin-peer-service && npm ci && npm run build && npm test

# Optional Identity Provider
cd twin-identity-provider && npm ci && npm test
```

## Pull Requests

- Target the `main` branch via pull request (no direct pushes to `main`).
- Keep changes focused, preserve backward compatibility, and include targeted unit tests for new or fixed behavior.
- Never commit secrets, tenant/subscription IDs, private tokens, or personal data.
- Follow token-only authentication principles (Microsoft Entra ID Managed Identities, Workload Identity Federation, or interactive OAuth/MSAL — no long-lived client secrets or storage account keys).

## Reporting Security Issues

Please **do not** report security vulnerabilities through public GitHub issues. Follow [SECURITY.md](SECURITY.md) to report vulnerabilities privately via the Microsoft Security Response Center (MSRC).

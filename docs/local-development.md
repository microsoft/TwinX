# Local Development Guide

Every package in **TwinX** can be built and unit-tested locally without Azure credentials, a Microsoft Entra tenant, or a Microsoft Teams subscription.

## Node.js Version Matrix

| Environment | Required Node.js | Notes |
|---|---|---|
| Local development, CI, & `twin-main` | **Node.js 24+** (`.node-version` = `24`) | Required by `twin-main`, `twin-peer-service`, and root tests (`node:sqlite` / `node --test`). |
| Azure App Service (`twin-relay` runtime) | **`NODE:22-lts`** (`engines.node: ">=22.0.0"`) | Configured by `twin-relay/scripts/provision-external.mjs`. |
| `twin-identity-provider` | **Node.js 22+** (`engines.node: ">=22"`) | Lightweight Express + `jose` token broker. |

## Build & Unit Test All Packages

From the repository root, you can run the convenience scripts defined in root `package.json`:

```bash
npm run setup            # Verify Node.js 24+, install & build twin-main, and check Copilot CLI login
npm run install:all      # Clean-install all 4 packages from public npmjs lockfiles
npm run build:all        # Build all 4 packages
npm run test:all         # Lockfile check + all 4 package test suites + root tests
```

Or run each step individually (matching `.github/workflows/ci.yml`):

```bash
# 1. Verify all lockfiles resolve exclusively from https://registry.npmjs.org/
node scripts/public-lockfiles.mjs

# 2. Local agent (backend + Vite frontend + unit tests)
cd twin-main && npm ci && npm run build && npm test && cd ..

# 3. Azure Relay & Portal (includes handbook pack generation)
cd twin-relay && npm ci && npm run build && npm test && cd ..

# 4. Optional Peer Service
cd twin-peer-service && npm ci && npm run build && npm test && cd ..

# 5. Optional Identity Provider
cd twin-identity-provider && npm ci && npm test && cd ..

# 6. Root repository tests
node --test tests/*.test.mjs
```

## Working on Individual Components

### `twin-main` (Local Agent & Loopback Console)

```bash
cd twin-main
npm run dev          # Builds frontend, then runs backend in tsx watch mode
npm run build        # Full production build (tsc + Vite frontend + static assets)
```

To test agent turns locally without a Relay or Teams connection:

```bash
node dist/index.js local --data ./tmp-local-run
```

Or open the local Console (`http://127.0.0.1:7321`) and use **Test Chats** to iterate on prompts and tool policies without posting to Microsoft Teams.

### `twin-relay` (Relay, Portal & Handbook)

```bash
cd twin-relay
npm run dev          # Builds default icons + handbook pack, runs tsx watch
npm run handbook     # Rebuilds only the handbook content pack (public/handbook/book.json)
npm run bundle       # Produces single-file esbuild bundle for App Service deployment
```

### `protocol` (Shared Contracts)

`protocol/*.d.ts` contains type-only declarations shared by `twin-main` and `twin-relay`. After editing a contract file, rebuild and run contract/handshake tests in both `twin-main` and `twin-relay`:

```bash
cd twin-main && npm run build && node --test test/relay-handshake.test.mjs && cd ..
cd twin-relay && npm run build && node --test test/protocol-core-contract.test.mjs && cd ..
```

## Public Registry Hygiene

All `package-lock.json` files must resolve exclusively from `https://registry.npmjs.org/`. After changing any dependency, verify with:

```bash
node scripts/public-lockfiles.mjs
```

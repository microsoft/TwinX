## Summary

<!-- Describe what this PR changes and why. Link any related issue (`Fixes #...`). -->

## Verification

<!-- List the exact commands and checks you ran (builds, unit tests, static checks). -->

- [ ] Targeted package build & unit tests pass (`npm ci && npm run build && npm test`)
- [ ] Root repository tests pass (`node --test tests/*.test.mjs`)
- [ ] Public npm lockfile check passes (`node scripts/public-lockfiles.mjs`)

## Security & OSS Hygiene Checklist

- [ ] No secrets, tokens, tenant/subscription/user IDs, private transcripts, or personal data added
- [ ] Authentication remains token-only (Entra Managed Identity, Workload Identity Federation, or interactive MSAL — no client secrets or storage keys)
- [ ] Relevant documentation (`README.md`, `docs/`, or `twin-relay/handbook/`) updated if user- or admin-visible behavior changed

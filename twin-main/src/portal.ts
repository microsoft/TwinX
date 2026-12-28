// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local portal HTML — tiny status page. Loopback only (127.0.0.1).
//
// Why server-rendered string instead of static/?
//   - Variable substitution (port, bundle status, owner, connection state)
//   - Keeps the agent self-contained (no build step needed for HTML)
//   - The full portal (templates, framework, etc.) lives on the SHARED relay
//     side now (twin-relay/src/portal/*). This is just a minimal local UI.

export interface TeamsAppUpdateStatus {
  latestVersion: string | null;
  acknowledgedVersion: string | null;
  dismissedVersion: string | null;
  updateReason: 'branding' | 'manifest' | null;
  updateAvailable: boolean;
  needsConfirmation: boolean;
  bannerDismissed: boolean;
}

export interface PortalState {
  port: number;
  cfgLoaded: boolean;
  ownerUpn: string | null;
  displayName: string | null;
  iconUrl: string | null;
  botAppId: string | null;
  relayUrl: string | null;
  relayPublicBaseUrl: string | null;
  signedIn: boolean;
  signedInAs: string | null;
  relayConnected: boolean;
  relayReconnecting?: boolean;
  relayStarting?: boolean;
  uiMounted?: boolean;
  lastConnectError: string | null;
  /** Advisory host connectivity hint surfaced only during transport disconnects (e.g. GSA). */
  connectivityHint?: string | null;
  replyCount: number;
  /** Which auth path produced the last token: 'az' | 'broker' | 'none'. */
  authPath?: string;
  /** Whether an interactive browser sign-in path is wired (user-triggerable). */
  interactiveAuthAvailable?: boolean;
  /** True when the SPA console assets were not found/verified at boot, so this
   *  minimal page is being served INSTEAD of the real console. */
  staticMissing?: boolean;
  /** Teams app package (.zip) update tracking state. */
  teamsApp?: TeamsAppUpdateStatus;
}

export function renderPortal(s: PortalState): string {
  return `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>Twin Agent — ${escapeHtml(s.displayName ?? 'not configured')}</title>
<meta name="viewport" content="width=device-width,initial-scale=1" />
<style>
  body { font-family: -apple-system, Segoe UI, Roboto, sans-serif; max-width: 720px; margin: 32px auto; padding: 0 16px; color: #1c1c1e; }
  h1 { margin: 0 0 4px; font-size: 24px; }
  .sub { color: #6b7280; font-size: 14px; margin-bottom: 24px; }
  .card { border: 1px solid #e5e7eb; border-radius: 8px; padding: 16px; margin-bottom: 16px; background: #fff; }
  .card h2 { margin: 0 0 12px; font-size: 16px; }
  .row { display: flex; justify-content: space-between; padding: 6px 0; border-bottom: 1px solid #f3f4f6; }
  .row:last-child { border: 0; }
  .row .k { color: #6b7280; }
  .row .v { font-family: ui-monospace, Menlo, Consolas, monospace; font-size: 13px; }
  .ok { color: #047857; font-weight: 600; }
  .bad { color: #b91c1c; font-weight: 600; }
  .warn { color: #b45309; font-weight: 600; }
  button, .btn { background: #4f46e5; color: #fff; border: 0; padding: 8px 16px; border-radius: 6px; cursor: pointer; font: inherit; text-decoration: none; display: inline-block; }
  button:hover, .btn:hover { background: #4338ca; }
  button:disabled { background: #9ca3af; cursor: not-allowed; }
  .btn-secondary { background: #f3f4f6; color: #1f2937; }
  .btn-secondary:hover { background: #e5e7eb; }
  .actions { display: flex; gap: 8px; margin-top: 12px; }
  .empty { color: #6b7280; font-style: italic; margin: 0; }
  .banner { border: 1px solid #fcd34d; background: #fffbeb; color: #78350f; border-radius: 8px; padding: 12px 16px; margin-bottom: 16px; font-size: 14px; }
  .banner pre { background: #fff; border: 1px solid #fde68a; border-radius: 6px; padding: 8px 10px; margin: 8px 0 0; overflow-x: auto; font-family: ui-monospace, Menlo, Consolas, monospace; font-size: 13px; }
  dialog { width: 420px; max-width: calc(100vw - 64px); border: 1px solid #e5e7eb; border-radius: 8px; padding: 20px; }
  dialog::backdrop { background: rgba(0, 0, 0, 0.45); }
  dialog h2 { margin-top: 0; font-size: 18px; }
</style>
</head>
<body>
<h1>Twin Agent</h1>
<p class="sub">Local instance on port ${s.port} · ${s.cfgLoaded ? 'configured' : 'not configured'}</p>

${s.staticMissing ? renderStaticMissing(s) : ''}
${s.cfgLoaded ? renderConfigured(s) : renderOnboard()}

<script>
  setTimeout(function refresh() {
    if (document.querySelector('dialog[open]')) setTimeout(refresh, 5000);
    else location.reload();
  }, 5000);
</script>
</body>
</html>`;
}

export function renderRestarting(previousPid: number, port: number): string {
  return `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>Restarting Twin</title></head>
<body><p id="restart-status" role="status">Bot forgotten. Restarting Twin...</p>
<p>If using the shared Portal, <a href="http://127.0.0.1:${port}/#/settings">open the local Console on the client machine</a> to import a bundle.</p>
<script>
  const deadline = Date.now() + 60000;
  async function poll() {
    let health;
    try {
      const response = await fetch('healthz', { cache: 'no-store', signal: AbortSignal.timeout(3000) });
      if (response.ok) health = await response.json();
    } catch { /* The client is temporarily unavailable during restart. */ }
    if (health && Number.isSafeInteger(health.pid) && health.pid !== ${previousPid}
      && health.cfgLoaded === false && health.uiMounted === false) {
      location.replace('../#/settings');
      return;
    }
    if (health?.restartError || Date.now() >= deadline) {
      document.getElementById('restart-status').textContent = health?.restartError
        || 'Automatic restart did not complete. Restart Twin manually before importing a bot.';
      return;
    }
    setTimeout(poll, 1000);
  }
  poll();
</script></body></html>`;
}

function renderStaticMissing(_s: PortalState): string {
  return `
<div class="banner">
  <strong>⚠ This build is incomplete</strong> — the console UI is missing, so you're seeing this minimal page.
  Rebuild TwinX from source, then restart it:
  <pre>cd twin-main
npm ci && npm run build
node dist/index.js start</pre>
</div>`;
}

function renderConfigured(s: PortalState): string {
  const relayStatus = s.relayConnected
    ? `<span class="ok">● connected</span>`
    : s.lastConnectError ? `<span class="bad">● error</span>`
    : s.signedIn ? `<span class="warn">● connecting…</span>` : `<span class="bad">● not signed in</span>`;
  const signinStatus = s.signedIn
    ? `<span class="ok">● ${escapeHtml(s.signedInAs ?? 'signed in')}</span>`
    : `<span class="bad">● not signed in</span>`;
  return `
<div class="card">
  <h2>Bot</h2>
  <div class="row"><span class="k">Display name</span><span class="v">${escapeHtml(s.displayName ?? '')}</span></div>
  <div class="row"><span class="k">Owner</span><span class="v">${escapeHtml(s.ownerUpn ?? '')}</span></div>
  <div class="row"><span class="k">Bot app id</span><span class="v">${escapeHtml(s.botAppId ?? '')}</span></div>
  <div class="row"><span class="k">Relay</span><span class="v">${escapeHtml(s.relayUrl ?? '')}</span></div>
</div>

<div class="card">
  <h2>Status</h2>
  <div class="row"><span class="k">Sign-in</span><span class="v">${signinStatus}</span></div>
  <div class="row"><span class="k">Relay connection</span><span class="v">${relayStatus}</span></div>
  <div class="row"><span class="k">Replies sent</span><span class="v">${s.replyCount}</span></div>
  ${s.lastConnectError ? `<div class="row"><span class="k">Last error</span><span class="v bad">${escapeHtml(s.lastConnectError)}</span></div>` : ''}
  ${!s.relayConnected && s.connectivityHint ? `<div class="row"><span class="k">Connectivity hint</span><span class="v warn">${escapeHtml(s.connectivityHint)}</span></div>` : ''}
  <div class="actions">
    ${!s.relayConnected ? `<form method="post" action="/api/reconnect" style="margin:0"><button type="submit" class="btn-secondary">Reconnect to relay</button></form>` : ''}
    ${s.relayPublicBaseUrl ? `<a class="btn btn-secondary" href="${escapeHtml(s.relayPublicBaseUrl)}/portal" target="_blank">Open shared portal</a>` : ''}
    <button type="button" class="btn-secondary" onclick="document.getElementById('reset-dialog').showModal()">Reset</button>
    <dialog id="reset-dialog" aria-labelledby="reset-title" aria-describedby="reset-description">
      <h2 id="reset-title">Reset Twin</h2>
      <p id="reset-description">Forget this bot and restart Twin? Running tasks will be interrupted. Local history and login caches are kept.</p>
      <form method="post" action="/api/reset" class="actions">
        <button type="button" class="btn-secondary" autofocus onclick="document.getElementById('reset-dialog').close()">Cancel</button>
        <button type="submit">Reset</button>
      </form>
    </dialog>
  </div>
</div>`;
}

function renderOnboard(): string {
  return `
<div class="card">
  <h2>Onboard</h2>
  <p>This agent isn't configured yet. Sign in to the shared portal, register a bot, download <code>twin-bundle.zip</code>, and drop it here.</p>
  <form method="post" action="/api/onboard" enctype="multipart/form-data">
    <input type="file" name="bundle" accept=".zip" required />
    <button type="submit" style="margin-left: 8px">Import bundle</button>
  </form>
</div>`;
}

function escapeHtml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]!);
}

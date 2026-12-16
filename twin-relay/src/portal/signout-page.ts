import { isTestEnvironment } from '../shared/instance-config.js';
import { csrfBootstrap, csrfInput } from './csrf.js';

export function signOutPage(state: 'confirm' | 'complete' | 'unavailable', csrfToken?: string): string {
  const heading = state === 'confirm' ? 'Sign out of this Portal?' : state === 'complete' ? 'Signed out' : 'Session service unavailable';
  return `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${isTestEnvironment() ? '[Test] ' : ''}${heading} · TwinX Portal</title>
${csrfBootstrap(csrfToken)}
<style>body{font:16px system-ui,sans-serif;max-width:38rem;margin:4rem auto;padding:1rem;line-height:1.5}button{font:inherit;padding:.5rem 1rem}a{color:#0969da}</style>
</head><body><h1>${heading}</h1>
${state === 'confirm' ? `<p>This ends existing sessions for the accounts signed in here on all devices using this Portal, and clears this browser's Portal data. It does not sign you out of Microsoft or other Portal environments.</p>
<form method="post" action="/portal/auth/logout">${csrfInput(csrfToken)}<button type="submit">Sign out on all devices</button></form>` : ''}
${state === 'unavailable' ? `<p>The session service could not be reached. Sign-out is not confirmed. Please retry.</p>
<a href="/portal/auth/logout">Retry sign-out</a>` : ''}
${state === 'complete' ? `<p id="cleanup" role="status">Clearing browser data…</p>
<p>Other devices must sign in again when they next contact this Portal. Their offline data cannot be erased remotely.</p>
<noscript>Browser cleanup depends on Clear-Site-Data support. Clear this site's browsing data manually if needed.</noscript>
<script>
(async () => {
  let failed = false;
  const attempt = async (action) => { try { await action(); } catch { failed = true; } };
  await attempt(() => { localStorage.clear(); sessionStorage.clear(); });
  await attempt(async () => {
    if ('caches' in window) await Promise.all((await caches.keys()).map(key => caches.delete(key)));
  });
  await attempt(async () => {
    if ('serviceWorker' in navigator) await Promise.all((await navigator.serviceWorker.getRegistrations()).map(worker => worker.unregister()));
  });
  await attempt(async () => {
    if (!('indexedDB' in window)) return;
    if (typeof indexedDB.databases !== 'function') { failed = true; return; }
    await Promise.all((await indexedDB.databases()).filter(db => db.name).map(db => new Promise((resolve, reject) => {
      const request = indexedDB.deleteDatabase(db.name);
      request.onsuccess = resolve;
      request.onerror = request.onblocked = reject;
    })));
  });
  document.getElementById('cleanup').textContent = failed
    ? 'Some browser data could not be cleared. Close other Portal tabs and clear this site’s browsing data manually.'
    : 'Portal data cleared in this browser. Close other open Portal tabs on shared devices.';
})();
</script>` : ''}
<p><a id="portal-return" href="/portal" target="_blank" rel="noopener noreferrer">Open Portal in a new tab</a></p>
<script>
if (window === window.top) {
  const link = document.getElementById('portal-return');
  link.removeAttribute('target');
  link.textContent = 'Back to Portal';
}
</script></body></html>`;
}

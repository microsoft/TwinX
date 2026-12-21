// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

async function waitForRestart(healthUrl, previousPid, ready, timeoutMessage, {
  fetchFn = fetch,
  sleep = ms => new Promise(resolve => setTimeout(resolve, ms)),
  now = Date.now,
  timeoutMs = 60000,
  failure = health => health?.restartError,
} = {}) {
  const deadline = now() + timeoutMs;
  while (now() < deadline) {
    let health;
    try {
      const response = await fetchFn(healthUrl, { cache: 'no-store', signal: AbortSignal.timeout(3000) });
      if (response.ok) health = await response.json();
    } catch { /* The client is temporarily unavailable during restart. */ }
    const err = health ? failure(health) : null;
    if (err) throw new Error(err);
    if (health && Number.isSafeInteger(health.pid) && health.pid !== previousPid && ready(health)) return;
    await sleep(1000);
  }
  throw new Error(timeoutMessage);
}

export function waitForForgetRestart(healthUrl, previousPid, dependencies) {
  return waitForRestart(healthUrl, previousPid,
    health => health.cfgLoaded === false && health.uiMounted === false,
    'Automatic restart did not complete. Restart Twin manually before importing a bot.', dependencies);
}

export function waitForTwinRestart(healthUrl, receipt, dependencies) {
  if (!Number.isSafeInteger(receipt?.previousPid) || receipt.previousPid <= 0
    || typeof receipt.cfgLoaded !== 'boolean'
    || !(receipt.botAppId === null || typeof receipt.botAppId === 'string')) {
    throw new Error('Twin did not return a valid restart receipt. Check this bot before retrying.');
  }
  return waitForRestart(healthUrl, receipt.previousPid,
    health => health.botAppId === receipt.botAppId && health.cfgLoaded === receipt.cfgLoaded
      && health.uiMounted === receipt.cfgLoaded,
    'Twin did not reconnect within 60 seconds. Check this bot locally, then reopen the Console.', {
      ...dependencies,
      failure: health => health.restartError || (
        Number.isSafeInteger(health.pid) && health.pid !== receipt.previousPid
        && health.botAppId === receipt.botAppId && health.lastConnectError
      ),
    });
}

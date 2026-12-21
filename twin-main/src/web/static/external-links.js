// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export function portalUrlFromStatus(status) {
  const raw = status?.relayPublicBaseUrl;
  if (typeof raw !== 'string' || raw.length === 0) return null;
  try {
    const url = new URL(raw);
    if (url.protocol !== 'https:' && url.protocol !== 'http:') return null;
    url.pathname = '/portal';
    url.search = '';
    url.hash = '';
    return url.toString();
  } catch {
    return null;
  }
}

export function updatePortalLink(link, status) {
  if (!link) return null;
  const url = portalUrlFromStatus(status);
  if (!url) {
    link.hidden = true;
    link.removeAttribute?.('href');
    return null;
  }
  link.href = url;
  link.hidden = false;
  return url;
}

/** Infer an optional "prod" or "test" label from generic relay hostname suffixes
 *  (e.g. "my-twin-relay-prod", "my-twin-relay-test1"). Returns '' otherwise. */
export function inferRelayEnvFromUrl(relayUrl) {
  if (typeof relayUrl !== 'string' || !relayUrl) return '';
  try {
    const hostLabel = new URL(relayUrl).hostname.toLowerCase().split('.', 1)[0] || '';
    if (/(?:^|-)prod\d*$/.test(hostLabel)) return 'prod';
    if (/(?:^|-)test\d*$/.test(hostLabel)) return 'test';
  } catch { /* non-URL input */ }
  return '';
}

export function portalBotUrlFromStatus(status, task = 'profile') {
  const base = portalUrlFromStatus(status);
  const botId = status?.botAppId;
  if (!base || typeof botId !== 'string' || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(botId)) return null;
  const url = new URL(base);
  if (task === 'capability') {
    url.searchParams.set('tab', 'network');
    url.searchParams.set('focus', botId);
    if (inferRelayEnvFromUrl(url.href) === 'test') url.searchParams.set('environment', 'test');
  } else if (task === 'teams-zip') {
    url.pathname += `/bots/${encodeURIComponent(botId)}/teams-zip`;
  } else {
    url.pathname += `/bots/${encodeURIComponent(botId)}`;
  }
  return url.href;
}

export function handleExternalLinkClick(_event, _link) {
  return false;
}

export function wireExternalLink(link) {
  if (!link || link.dataset.externalLinkWired === '1') return;
  link.dataset.externalLinkWired = '1';
}

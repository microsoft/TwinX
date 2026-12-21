// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Same-origin Monaco Web Worker entrypoint for Strict CSP + Trusted Types.
const base = new URL('./', self.location.href).href;
const assetsPrefix = '/portal/admin/manifest-templates/assets/';
const ttPolicy = self.trustedTypes?.createPolicy?.('defaultWorkerFactory', {
  createScriptURL: (value) => {
    const resolved = new URL(value, base);
    if (resolved.origin !== self.location.origin || !resolved.pathname.startsWith(assetsPrefix)) {
      throw new TypeError('Blocked unexpected Monaco worker script URL');
    }
    return resolved.href;
  },
});
self.MonacoEnvironment = {
  baseUrl: base,
  ...(ttPolicy ? { createTrustedTypesPolicy: () => ttPolicy } : {}),
};
if (ttPolicy) {
  self.workerttPolicy = ttPolicy;
  self.require = { trustedTypesPolicy: ttPolicy };
}
const workerMain = `${base}vs/base/worker/workerMain.js`;
importScripts(ttPolicy ? ttPolicy.createScriptURL(workerMain) : workerMain);

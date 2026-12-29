// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Same-origin Monaco Web Worker entrypoint for Strong CSP + Trusted Types.
const monacoBase = new URL('./monaco/', self.location.href).href;
const monacoVsPrefix = new URL('./monaco/vs/', self.location.href).pathname;
const ttPolicy = self.trustedTypes?.createPolicy?.('defaultWorkerFactory', {
  createScriptURL: (value) => {
    const resolved = new URL(String(value), monacoBase);
    if (resolved.origin !== self.location.origin || !resolved.pathname.startsWith(monacoVsPrefix)) {
      throw new TypeError(`Blocked unexpected Monaco worker script URL: ${resolved.origin}${resolved.pathname}`);
    }
    return resolved.href;
  },
});
self.MonacoEnvironment = {
  baseUrl: monacoBase,
  ...(ttPolicy ? { createTrustedTypesPolicy: () => ttPolicy } : {}),
};
if (ttPolicy) {
  self.workerttPolicy = ttPolicy;
  self.require = { trustedTypesPolicy: ttPolicy };
}
const workerMain = `${monacoBase}vs/base/worker/workerMain.js`;
importScripts(ttPolicy ? ttPolicy.createScriptURL(workerMain) : workerMain);

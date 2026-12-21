// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// PUT replaces the whole document. Coordinate this page's read/modify/write
// operations; other browser windows and non-Console clients are not locked.
export function createMainOverridesUpdater({ get, put }) {
  const pending = new Map();
  return function update(slug, select, isCurrent = () => true) {
    const endpoint = `/api/twin/agents/main/${encodeURIComponent(slug)}/overrides`;
    const operation = (pending.get(slug) || Promise.resolve()).then(async () => {
      if (!isCurrent()) return null;
      const current = await get(endpoint);
      if (!isCurrent()) return null;
      if (!current?.overrides || typeof current.overrides !== 'object' || Array.isArray(current.overrides)) {
        throw new Error('Could not read the current settings');
      }
      const overrides = typeof select === 'function' ? select(current.overrides) : select;
      return put(endpoint, { overrides });
    });
    // The caller receives the rejection; only the queue tail settles so a
    // failed save cannot block later edits.
    const settled = operation.then(() => {}, () => {});
    pending.set(slug, settled);
    void settled.then(() => {
      if (pending.get(slug) === settled) pending.delete(slug);
    });
    return operation;
  };
}

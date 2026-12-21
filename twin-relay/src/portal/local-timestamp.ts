// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Keep browser code literal: serializing bundled functions can leak server-only helpers.
export const LOCAL_TIMESTAMP_FORMATTER = `
  function format(value) {
    if (typeof value === 'string' && !/^\\d{4}-\\d{2}-\\d{2}T.*(?:Z|[+-]\\d{2}:\\d{2})$/.test(value)) return;
    if (typeof value !== 'string' && (typeof value !== 'number' || !Number.isFinite(value))) return;
    const date = new Date(value);
    if (!Number.isFinite(date.getTime())) return;
    const pad = n => String(n).padStart(2, '0');
    const offset = -date.getTimezoneOffset();
    return date.getFullYear() + '-' + pad(date.getMonth() + 1) + '-' + pad(date.getDate())
      + ' ' + pad(date.getHours()) + ':' + pad(date.getMinutes()) + ':' + pad(date.getSeconds())
      + ' (UTC' + (offset >= 0 ? '+' : '-') + pad(Math.floor(Math.abs(offset) / 60))
      + ':' + pad(Math.abs(offset) % 60) + ')';
  }
`;

export function localTimestampScript(onPanelChange = false): string {
  return `<script>
(() => {
  ${LOCAL_TIMESTAMP_FORMATTER}
  const render = () => document.querySelectorAll('time[data-local-timestamp]').forEach(node => {
    const text = format(node.getAttribute('datetime'));
    if (text !== undefined) node.textContent = text;
  });
  ${onPanelChange ? "document.addEventListener('portal:panel', render);" : 'render();'}
})();
</script>`;
}

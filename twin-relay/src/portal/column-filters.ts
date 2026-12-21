// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const COLUMN_FILTER_SCRIPT = `<script>
(() => {
  document.querySelectorAll('[data-column-filter]').forEach(button => {
    const dialog = document.getElementById(button.getAttribute('aria-controls'));
    if (!dialog) return;
    button.addEventListener('click', () => {
      dialog.showModal();
      button.setAttribute('aria-expanded', 'true');
      const anchor = button.getBoundingClientRect();
      const bounds = dialog.getBoundingClientRect();
      dialog.style.left = Math.max(12, Math.min(anchor.left, innerWidth - bounds.width - 12)) + 'px';
      dialog.style.top = Math.max(12, Math.min(anchor.bottom + 6, innerHeight - bounds.height - 12)) + 'px';
      (dialog.querySelector('input[type="search"]') || dialog.querySelector('input[type="checkbox"]') || dialog.querySelector('button')).focus();
    });
    dialog.addEventListener('close', () => {
      dialog.querySelector('form').reset();
      dialog.querySelectorAll('[data-filter-option]').forEach(label => { label.hidden = false; });
      dialog.querySelector('[data-filter-empty]').hidden = dialog.querySelectorAll('[data-filter-option]').length !== 0;
      button.setAttribute('aria-expanded', 'false');
      button.focus();
    });
    dialog.addEventListener('keydown', event => {
      if (event.key === 'Escape') {
        event.preventDefault();
        dialog.close();
      }
    });
    dialog.addEventListener('click', event => {
      const bounds = dialog.getBoundingClientRect();
      if (event.target === dialog && (event.clientX < bounds.left || event.clientX > bounds.right ||
        event.clientY < bounds.top || event.clientY > bounds.bottom)) dialog.close();
    });
    dialog.querySelector('[data-filter-cancel]').addEventListener('click', () => dialog.close());
    const search = dialog.querySelector('input[type="search"]');
    search?.addEventListener('input', () => {
      const needle = search.value.toLocaleLowerCase();
      let count = 0;
      dialog.querySelectorAll('[data-filter-option]').forEach(label => {
        label.hidden = !label.textContent.toLocaleLowerCase().includes(needle);
        if (!label.hidden) count++;
      });
      dialog.querySelector('[data-filter-empty]').hidden = count !== 0;
    });
  });
})();
</script>`;

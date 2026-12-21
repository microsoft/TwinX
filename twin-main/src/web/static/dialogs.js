// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h } from './presentation.js';

let nextDialogId = 0;

// HTML dialogs work inside cross-origin frames without the browser's
// allow-modals permission, and provide focus containment and restoration.
export function openModal({ title, subtitle, bodyNode, width, initialFocus, onClose = () => {} }) {
  const id = `tw-dialog-${++nextDialogId}`;
  let closed = false;
  function close() {
    if (closed) return;
    closed = true;
    dialog.close();
    dialog.remove();
    onClose();
  }
  const dialog = h('dialog', {
    class: 'tw-modal',
    'aria-labelledby': `${id}-title`,
    'aria-describedby': subtitle ? `${id}-description` : null,
    style: width ? `width:${width}` : '',
    oncancel: (e) => { e.preventDefault(); close(); },
    onclose: close,
    // Do not let Escape reach the conversation's double-Escape stop shortcut.
    onkeydown: (e) => { e.stopPropagation(); },
    onclick: (e) => {
      if (e.target !== dialog) return;
      const rect = dialog.getBoundingClientRect();
      if (e.clientX < rect.left || e.clientX > rect.right || e.clientY < rect.top || e.clientY > rect.bottom) close();
    },
  },
    h('div', { class: 'tw-modal-head' },
      h('div', { class: 'tw-modal-heading' },
        h('div', { class: 'tw-modal-title', id: `${id}-title` }, title),
        subtitle ? h('div', { class: 'tw-modal-sub small muted', id: `${id}-description` }, subtitle) : null),
      h('button', { type: 'button', class: 'tw-modal-x', 'aria-label': 'Close', onclick: close }, '\u00d7')),
    h('div', { class: 'tw-modal-body' }, bodyNode),
  );
  document.body.appendChild(dialog);
  dialog.showModal();
  initialFocus?.focus();
  return { close };
}

function requestDialog(message, defaultValue, options = {}) {
  const isPrompt = defaultValue !== undefined;
  return new Promise((resolve) => {
    let result = isPrompt ? null : false;
    const input = isPrompt ? h('input', { type: 'text', value: defaultValue, 'aria-label': message }) : null;
    const cancel = h('button', { type: 'button', class: 'ghost', onclick: () => modal.close() }, 'Cancel');
    const body = h('form', {
      class: 'tw-dialog-form',
      onsubmit: (e) => {
        e.preventDefault();
        result = isPrompt ? input.value : true;
        modal.close();
      },
    },
      input,
      h('div', { class: 'tw-dialog-actions' }, cancel,
        h('button', { type: 'submit', class: options.danger ? 'danger' : null }, options.confirmLabel ?? 'OK')),
    );
    const modal = openModal({
      title: options.title ?? (isPrompt ? 'Enter a value' : 'Confirm action'),
      subtitle: String(message),
      bodyNode: body,
      initialFocus: input || cancel,
      onClose: () => resolve(result),
    });
    input?.select();
  });
}

export function confirmDialog(message, options) {
  return requestDialog(message, undefined, options);
}

export function promptDialog(message, defaultValue = '') {
  return requestDialog(message, defaultValue);
}

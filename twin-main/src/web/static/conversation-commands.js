// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { h, fmtTs, formatRelative, renderMarkdownNodes } from './presentation.js';

export const COMMAND_SUGGESTIONS = [
  ['usage', 'Usage'],
  ['context', 'Context window'],
  ['session', 'Session details', '[info|files|plan|checkpoints [n]]'],
  ['env', 'Loaded environment'],
  ['model', 'Show/change model', '[id]'],
  ['autopilot', 'Toggle autopilot/interactive mode'],
  ['plan', 'Toggle Plan mode'],
  ['compact', 'Compact context', '[focus]'],
  ['mcp', 'MCP servers', '[list]'],
  ['skills', 'Skills', '[list|info name]'],
  ['help', 'Available commands'],
  ['status', 'Chat status'],
  ['progress', 'Show one-time main-agent progress card for this turn'],
  ['todos', 'Session todos'],
  ['btw', 'Side question; saved in command history, not model history', '<question>'],
  ['ask', 'Alias for /btw', '<question>'],
  ['stop', 'Stop current turn'],
  ['restart', 'Restart this worker'],
  ['restart-copilot', "Restart this bot's main TUI servers and shared Copilot", '[confirm]'],
  ['new-session', 'Reset model context', '[confirm]'],
  ['login', 'Copilot sign-in & accounts (Owner 1:1)', '[github|host|switch N|logout|cancel]'],
  ['enable', 'Enable this chat/channel (or a target)', '[target]'],
  ['disable', 'Disable this chat/channel (or a target)', '[target]'],
  ['workspace', 'Channel workspace file tools', '[status|on|off]'],
  ['memory', 'Review memory proposals in your Owner 1:1', '[list|show ID|approve ID|reject ID]'],
  ['dream', 'Review daily knowledge changes in your Owner 1:1', ''],
  ['fork', 'Fork session into a new chat thread or channel post', '[title | body]'],
  ['diagnose', 'Diagnose in a new channel post or chat thread (test chat fallback)', '[instruction]'],
].map(([name, description, args]) => ({ name, description, syntax: `/${name}${args ? ` ${args}` : ''}` }));

export function commandSuggestions(text) {
  const query = text.trimStart().replace(/^\//, '').toLowerCase();
  if (/\s/.test(query)) return [];
  return COMMAND_SUGGESTIONS.filter(item => item.name.includes(query) || item.description.toLowerCase().includes(query));
}

export function mergeCommandRecords(records, items) {
  for (const item of items) {
    const previous = records.get(item.id);
    if (previous?.finishedAt && !item.finishedAt) continue;
    records.set(item.id, item);
  }
}

export function renderCommandRecord(record, copy, { expanded, onExpanded, onRunCommand, onShareCommand, isSharedConversation } = {}) {
  const labels = {
    running: 'Running', completed: 'Completed', failed: 'Failed',
    'confirmation-required': 'Confirmation required', unknown: 'Outcome unknown',
  };
  const result = record.result;
  const body = result?.markdown === true
    ? h('div', { class: 'text' }, renderMarkdownNodes(result.text))
    : h('pre', { class: `command-output-text${result?.preformatted ? ' preformatted' : ''}` },
        h('code', {}, result?.text ?? (record.status === 'running'
          ? 'Running...' : 'Outcome unavailable after a restart. Check /status before retrying.')));
  const quickActions = Array.isArray(result?.quickActions) ? result.quickActions.filter(a => a && !a.cancel) : [];
  const quickActionRow = quickActions.length
    ? h('div', { class: 'command-quick-actions', style: 'display:flex;flex-wrap:wrap;gap:6px;margin-top:8px' },
        ...quickActions.map(action => {
          if (action.url) {
            return h('a', {
              class: 'ghost small',
              href: action.url,
              target: '_blank',
              rel: 'noopener noreferrer',
            }, action.label);
          }
          return h('button', {
            type: 'button',
            class: `ghost small${action.style === 'destructive' ? ' danger' : ''}`,
            disabled: !!action.disabled || !onRunCommand || !action.command,
            onclick: () => { if (action.command && onRunCommand) onRunCommand(action.command); },
          }, action.label);
        }),
      )
    : null;
  const isBtw = /^\/(?:btw|ask)(?:\s|$)/i.test(record.command || '');
  const shareControl = result && isSharedConversation && result.shareable && onShareCommand
    ? (result.shared
        ? h('span', { class: 'small muted', style: 'margin-left:8px' }, '✓ Shared to conversation')
        : isBtw
          ? h('span', { style: 'display:inline-flex;gap:6px;margin-left:8px' },
              h('button', { type: 'button', class: 'ghost small', onclick: () => onShareCommand(record.id, 'answer') }, 'Share answer'),
              h('button', { type: 'button', class: 'ghost small', onclick: () => onShareCommand(record.id, 'qa') }, 'Share Q&A'),
            )
          : h('button', { type: 'button', class: 'ghost small', style: 'margin-left:8px', onclick: () => onShareCommand(record.id) }, 'Send to conversation'))
    : null;
  let lastOpen = expanded ?? record.status !== 'completed';
  const details = h('details', { class: 'command-record', open: lastOpen },
    h('summary', {},
      h('code', { class: 'command-input' }, record.command),
      h('span', { class: 'command-source', title: record.source === 'teams'
        ? 'Submitted in Teams; output is private.'
        : 'Run from the console; affects the live bot. /fork creates a public Teams post; /diagnose also creates one in channels. Other command output stays here.' },
      record.source === 'teams' ? 'Teams · Private' : 'Console'),
      record.scope === 'bot' ? h('span', { class: 'command-scope' }, 'Bot-wide') : null,
      h('span', { class: 'command-status', role: 'status', 'aria-label': labels[record.status], title: labels[record.status] },
        record.status === 'completed' ? '✓' : labels[record.status] || record.status),
      h('span', { class: 'when', title: fmtTs(record.createdAt) }, formatRelative(record.createdAt)),
    ),
    h('div', { class: 'msg-row command-result command-output-block' }, body, quickActionRow,
      result ? h('div', { class: 'command-output-footer' },
        h('button', { type: 'button', class: 'ghost small', 'aria-label': 'Copy command output', onclick: () => copy(result.text) }, 'Copy'),
        shareControl,
      ) : null,
    ),
  );
  details.addEventListener('toggle', () => {
    if (details.isConnected === false || details.open === lastOpen) return;
    lastOpen = details.open;
    onExpanded?.(details.open);
  });
  return h('div', {
    class: `msg-group command-entry command-${record.status}`,
    'data-anchor-id': `command-${record.id}`, 'data-command-id': record.id, 'data-ts': record.createdAt,
  },
    h('span', { class: 'rail-dot command', title: 'Command', 'aria-hidden': 'true' }), details,
  );
}

export function mountCommandInput({ textarea, sendButton, textMeta, textActions, hint, submit, onRecord, onError, sync, enabled = true }) {
  let mode = 'text', pending = false, retry = null;
  let pickerOpen = false, matches = [], activeOption = 0;
  const drafts = { text: textarea.value, command: '' };
  const textPlaceholder = textarea.placeholder;
  const originalLabel = textarea.getAttribute('aria-label');
  const suggestions = h('div', { class: 'command-options', id: 'conversation-command-options', role: 'listbox', 'aria-label': 'Commands' });
  const picker = h('div', { class: 'command-picker hidden' },
    h('div', { class: 'command-picker-heading' }, 'Commands'),
    suggestions,
    h('div', { class: 'command-picker-hint' }, '↑ ↓ navigate · Enter select · Esc close'),
  );
  const inputNode = h('div', { class: 'command-composer-input' }, picker, textarea);
  const browse = h('button', { type: 'button', class: 'ghost small command-browse', disabled: !enabled,
    onclick: () => { textarea.focus(); showSuggestions(true); } }, 'Browse commands');
  const syntax = h('span', { class: 'small muted', title: 'Commands affect the live bot. /fork creates a public Teams post; /diagnose also creates one in channels. Other command output stays here.' }, 'Owner command');
  const commandMeta = h('div', { class: 'send-meta hidden' }, syntax, browse);
  const textButton = h('button', { type: 'button', 'aria-pressed': 'true', onclick: () => select('text') }, 'Text');
  const commandButton = h('button', {
    type: 'button', 'aria-pressed': 'false', disabled: !enabled,
    title: enabled ? 'Run a command in this conversation' : 'Return to the live view to run commands',
    onclick: () => select('command'),
  }, 'Command');
  const switcher = h('div', { class: 'compose-mode', role: 'group', 'aria-label': 'Input mode' }, textButton, commandButton);

  function closeSuggestions() {
    pickerOpen = false;
    picker.classList.toggle('hidden', true);
    if (mode === 'command') textarea.setAttribute('aria-expanded', 'false');
    textarea.removeAttribute('aria-activedescendant');
  }
  function highlight() {
    [...suggestions.children].forEach((node, index) => node.setAttribute('aria-selected', String(index === activeOption)));
    const selected = suggestions.children[activeOption];
    if (matches.length && selected) {
      textarea.setAttribute('aria-activedescendant', selected.id);
      selected.scrollIntoView({ block: 'nearest' });
    }
  }
  function choose(item) {
    const current = textarea.value.trimStart().replace(/^\//, '');
    if (current.split(/\s/)[0].toLowerCase() !== item.name) textarea.value = `/${item.name}`;
    else textarea.value = `/${current}`;
    drafts.command = textarea.value;
    syntax.textContent = item.syntax;
    textarea.focus();
    closeSuggestions();
    textarea.setSelectionRange(textarea.value.length, textarea.value.length);
  }
  function showSuggestions(all = false) {
    if (mode !== 'command' || !enabled) return closeSuggestions();
    if (!all && /\s/.test(textarea.value.trimStart())) return closeSuggestions();
    matches = all ? COMMAND_SUGGESTIONS : commandSuggestions(textarea.value);
    activeOption = 0;
    suggestions.replaceChildren(...matches.map((item, index) => h('div', {
      class: 'command-option', id: `command-option-${item.name}`, role: 'option', 'aria-selected': String(index === 0),
      onmousedown: event => event.preventDefault(),
      onclick: () => choose(item),
      onpointermove: () => { activeOption = index; highlight(); },
    }, h('code', {}, `/${item.name}`), h('span', {}, item.description))));
    if (!matches.length) suggestions.appendChild(h('div', { class: 'command-picker-empty' }, 'No matching command'));
    pickerOpen = true;
    picker.classList.toggle('hidden', false);
    textarea.setAttribute('aria-expanded', 'true');
    if (matches.length) highlight(); else textarea.removeAttribute('aria-activedescendant');
  }
  const onInput = event => {
    if (!event.isComposing) { syntax.textContent = 'Owner command'; showSuggestions(); }
  };
  const onFocus = () => { if (!textarea.value.trim()) showSuggestions(); };
  const onKey = event => {
    if (mode !== 'command' || event.isComposing || event.ctrlKey || event.metaKey) return;
    if (event.key === 'Escape' && pickerOpen) {
      event.preventDefault(); event.stopPropagation(); closeSuggestions(); return;
    }
    if (event.key === 'ArrowDown' && !pickerOpen) {
      showSuggestions();
      if (pickerOpen) event.preventDefault();
      return;
    }
    if (!pickerOpen || !matches.length) return;
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      event.preventDefault();
      activeOption = (activeOption + (event.key === 'ArrowDown' ? 1 : -1) + matches.length) % matches.length;
      highlight();
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      event.preventDefault(); choose(matches[activeOption]);
    }
  };
  const onOutside = event => {
    if (!picker.contains(event.target) && event.target !== textarea && event.target !== browse) closeSuggestions();
  };
  textarea.addEventListener('input', onInput);
  textarea.addEventListener('focus', onFocus);
  textarea.addEventListener('blur', closeSuggestions);
  textarea.addEventListener('keydown', onKey);
  document.addEventListener('pointerdown', onOutside);

  function select(next) {
    if (next === mode || (next === 'command' && !enabled)) return;
    drafts[mode] = textarea.value;
    mode = next;
    textarea.value = drafts[mode];
    syntax.textContent = 'Owner command';
    textarea.placeholder = mode === 'command' ? 'Search commands or type /' : textPlaceholder;
    closeSuggestions();
    if (mode === 'command') {
      textarea.setAttribute('role', 'combobox');
      textarea.setAttribute('aria-label', 'Command input');
      textarea.setAttribute('aria-autocomplete', 'list');
      textarea.setAttribute('aria-controls', suggestions.id);
    } else {
      for (const name of ['role', 'aria-expanded', 'aria-autocomplete', 'aria-controls']) textarea.removeAttribute(name);
      if (originalLabel === null) textarea.removeAttribute('aria-label');
      else textarea.setAttribute('aria-label', originalLabel);
    }
    textarea.closest('.chat-compose')?.setAttribute('data-mode', mode);
    textButton.setAttribute('aria-pressed', String(mode === 'text'));
    commandButton.setAttribute('aria-pressed', String(mode === 'command'));
    textMeta.classList.toggle('hidden', mode === 'command');
    textActions.classList.toggle('hidden', mode === 'command');
    commandMeta.classList.toggle('hidden', mode !== 'command');
    sendButton.textContent = mode === 'command' ? 'Run command' : 'Send';
    hint.textContent = mode === 'command' ? 'Ctrl+Enter to run' : 'Ctrl+Enter to send';
    sync();
    textarea.focus();
  }

  return {
    switcher, commandMeta, inputNode,
    get active() { return mode === 'command'; },
    get pending() { return pending; },
    clearText(sent) {
      if (drafts.text.trim() === sent) drafts.text = '';
      if (mode === 'text' && textarea.value.trim() === sent) textarea.value = '';
    },
    async run() {
      if (pending || mode !== 'command') return;
      closeSuggestions();
      const text = textarea.value.trim();
      if (!text) return;
      if (text.length > 2048) { onError(new Error('Commands must be 2048 characters or fewer.')); return; }
      if (!retry || retry.command !== text) retry = { requestId: crypto.randomUUID(), command: text };
      const request = retry;
      pending = true;
      sync();
      try {
        const record = await submit(request);
        onRecord(record);
        if (drafts.command.trim() === text) drafts.command = '';
        if (mode === 'command' && textarea.value.trim() === text) {
          textarea.value = '';
          syntax.textContent = 'Owner command';
        }
        retry = null;
      } catch (error) {
        onError(error);
      } finally {
        pending = false;
        sync();
      }
    },
    dispose() {
      closeSuggestions();
      document.removeEventListener('pointerdown', onOutside);
      textarea.removeEventListener('input', onInput);
      textarea.removeEventListener('focus', onFocus);
      textarea.removeEventListener('blur', closeSuggestions);
      textarea.removeEventListener('keydown', onKey);
    },
  };
}

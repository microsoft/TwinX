export { h, fmtTs, findScrollParent, formatRelative, truncate, renderMarkdown, renderMarkdownNodes, sortConversationRows, conversationTitle, escapeHtml };

const SAFE_HTML_TAGS = new Set([
  'a', 'article', 'aside', 'b', 'br', 'button', 'code', 'dd', 'details', 'dialog',
  'div', 'dl', 'dt', 'em', 'fieldset', 'figcaption', 'figure', 'footer', 'form',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'header', 'hr', 'i', 'img', 'input', 'kbd',
  'label', 'legend', 'li', 'main', 'mark', 'nav', 'ol', 'optgroup', 'option', 'p',
  'pre', 'section', 'select', 'small', 'span', 'strong', 'sub', 'summary', 'sup',
  'table', 'tbody', 'td', 'textarea', 'tfoot', 'th', 'thead', 'time', 'tr', 'u', 'ul',
]);

function h(tag, attrs = {}, ...children) {
  const safeTag = String(tag).toLowerCase();
  if (!SAFE_HTML_TAGS.has(safeTag)) throw new Error(`Disallowed element tag: ${tag}`);
  const el = document.createElement(safeTag);
  for (const [k, v] of Object.entries(attrs || {})) {
    if (k === 'class') el.className = v;
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
    else if (k === 'value' && safeTag === 'select') el._pendingValue = v; // applied after options added
    else if (v === true) el.setAttribute(k, '');
    else if (v !== false && v !== null && v !== undefined) el.setAttribute(k, String(v));
  }
  const childNodes = [];
  for (const c of children.flat()) {
    if (c === null || c === undefined || c === false) continue;
    if (typeof c === 'string' || typeof c === 'number' || typeof c === 'boolean') {
      childNodes.push(document.createTextNode(String(c)));
    } else if (c instanceof Node) {
      childNodes.push(c);
    } else {
      childNodes.push(document.createTextNode(String(c)));
    }
  }
  if (childNodes.length > 0) el.replaceChildren(...childNodes);
  if (safeTag === 'select' && '_pendingValue' in el) {
    try { el.value = el._pendingValue; } catch { /* ignore */ }
  }
  return el;
}

function fmtTs(ts) {
  if (!ts) return '—';
  return new Date(ts).toLocaleString();
}

// Nearest scrollable ancestor (the app scrolls an inner `div.page`, not the
// window). Used to preserve scroll position across in-place re-renders.
function findScrollParent(node) {
  let n = node && node.parentElement;
  while (n && n !== document.body) {
    const cs = getComputedStyle(n);
    if ((n.scrollHeight - n.clientHeight > 4) && /(auto|scroll)/.test(cs.overflowY)) return n;
    n = n.parentElement;
  }
  return document.scrollingElement || document.documentElement;
}

function formatRelative(ts) {
  if (!ts) return '—';
  const diff = Date.now() - ts;
  const abs = Math.abs(diff);
  const sec = Math.round(abs / 1000);
  if (sec < 5) return diff >= 0 ? 'just now' : 'in a moment';
  if (sec < 60) return `${sec}s${diff >= 0 ? ' ago' : ''}`;
  const min = Math.round(sec / 60);
  if (min < 60) return `${min}m${diff >= 0 ? ' ago' : ''}`;
  const hr = Math.round(min / 60);
  if (hr < 24) return `${hr}h${diff >= 0 ? ' ago' : ''}`;
  const d = Math.round(hr / 24);
  if (d < 14) return `${d}d${diff >= 0 ? ' ago' : ''}`;
  return new Date(ts).toLocaleDateString();
}

function truncate(s, n) {
  if (!s) return '';
  return s.length <= n ? s : s.slice(0, n) + '…';
}

function conversationTitle(row) {
  const name = row.displayName || (row.kind === 'channel' ? row.channelMetadata?.channelName : '') || '';
  const team = row.kind === 'channel' ? row.channelMetadata?.teamName?.trim() : '';
  return team ? `${team} / ${name || 'Unknown channel'}` : name;
}

function sortConversationRows(rows, key = 'lastEventAt', direction = 'desc') {
  const value = (row) => {
    switch (key) {
      case 'index': return row.index;
      case 'name': return conversationTitle(row);
      case 'kind': return row.kind;
      case 'children': return row.childCount;
      case 'owner': return row.addedByName || '';
      case 'events': return row.eventCount;
      case 'members': return row.memberCount > 0 || row.membersFetchedAt != null ? row.memberCount : null;
      case 'pending': return row.pendingDepth;
      default: return row.lastEventAt;
    }
  };
  const compare = (a, b) => {
    const av = value(a);
    const bv = value(b);
    if (av == null && bv != null) return 1;
    if (bv == null && av != null) return -1;
    let result = typeof av === 'string'
      ? av.localeCompare(String(bv), undefined, { sensitivity: 'base', numeric: true })
      : Number(av ?? 0) - Number(bv ?? 0);
    if (direction === 'desc') result *= -1;
    return result
      || String(a.displayName || '').localeCompare(String(b.displayName || ''), undefined, { sensitivity: 'base', numeric: true })
      || String(a.id).localeCompare(String(b.id));
  };
  return [...rows].sort(compare);
}

// ---- Markdown renderer (deliberately small, covers what Sonnet emits) ----

function escapeHtml(s) {
  return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
}

function renderMarkdown(text) {
  if (!text) return '';
  // 1) Pull fenced code blocks out first so their content isn't escaped twice
  //    or processed by inline rules.
  const blocks = [];
  let s = text.replace(/```([a-zA-Z0-9_-]*)\n?([\s\S]*?)```/g, (_m, lang, code) => {
    blocks.push(`<pre><code>${escapeHtml(code.replace(/\n+$/, ''))}</code></pre>`);
    return `\x00CB${blocks.length - 1}\x00`;
  });
  // 2) Escape the rest.
  s = escapeHtml(s);
  // 3) Inline rules.
  s = s.replace(/`([^`\n]+)`/g, '<code>$1</code>');
  s = s.replace(/\*\*([^*\n]+?)\*\*/g, '<strong>$1</strong>');
  s = s.replace(/(^|[^*])\*([^*\n]+?)\*(?!\*)/g, '$1<em>$2</em>');
  s = s.replace(/\[([^\]]+)\]\(([^\s)]+)\)/g, (_match, label, href) =>
    /^(https?:|mailto:)/i.test(href)
      ? `<a href="${href}" target="_blank" rel="noopener">${label}</a>`
      : `${label} (${href})`);
  // @-mentions: Teams-native <at>Name</at> / <at>Name:handle</at> (the :handle
  // id is model-only) → a styled pill. Text was HTML-escaped above, so match the
  // escaped form and drop any :handle suffix, showing just @Name.
  s = s.replace(/&lt;at&gt;([\s\S]*?)&lt;\/at&gt;/g, (_m, inner) => {
    const name = String(inner).split(':')[0].trim() || 'mention';
    return `<span class="mention">@${name}</span>`;
  });
  // 4) Lists — very light: leading `- ` or `* ` becomes <li>.
  //    We do this paragraph-by-paragraph so a non-list paragraph isn't broken.
  // 5) Restore code blocks before paragraphifying.
  s = s.replace(/\x00CB(\d+)\x00/g, (_, i) => blocks[Number(i)]);
  // 6) Paragraphs + line breaks. Treat fenced-code <pre> blocks as their own paragraphs.
  const parts = s.split(/\n{2,}/);
  return parts.map((p) => {
    if (/^<pre>/.test(p.trim())) return p;
    // Bullet list?
    if (/^\s*[-*]\s+/m.test(p)) {
      const items = p.split(/\n/).filter((line) => /\S/.test(line)).map((line) => {
        const m = line.match(/^\s*[-*]\s+(.*)$/);
        return m ? `<li>${m[1]}</li>` : line;
      }).join('');
      return `<ul>${items}</ul>`;
    }
    return `<p>${p.replace(/\n/g, '<br>')}</p>`;
  }).join('');
}

function appendInlineMarkdown(parent, text) {
  const tokenRe = /`([^`\n]+)`|\*\*([^*\n]+?)\*\*|\*([^*\n]+?)\*|\[([^\]]+)\]\(([^\s)]+)\)|<at>([^<]*?)<\/at>/g;
  let last = 0;
  for (const m of text.matchAll(tokenRe)) {
    if (m.index > last) parent.appendChild(document.createTextNode(text.slice(last, m.index)));
    if (m[1] !== undefined) {
      const code = document.createElement('code');
      code.textContent = m[1];
      parent.appendChild(code);
    } else if (m[2] !== undefined) {
      const strong = document.createElement('strong');
      strong.textContent = m[2];
      parent.appendChild(strong);
    } else if (m[3] !== undefined) {
      const em = document.createElement('em');
      em.textContent = m[3];
      parent.appendChild(em);
    } else if (m[4] !== undefined && m[5] !== undefined) {
      if (/^(https?:|mailto:)/i.test(m[5])) {
        const a = document.createElement('a');
        a.href = m[5];
        a.target = '_blank';
        a.rel = 'noopener';
        a.textContent = m[4];
        parent.appendChild(a);
      } else {
        parent.appendChild(document.createTextNode(`${m[4]} (${m[5]})`));
      }
    } else if (m[6] !== undefined) {
      const span = document.createElement('span');
      span.className = 'mention';
      span.textContent = `@${String(m[6]).split(':')[0].trim() || 'mention'}`;
      parent.appendChild(span);
    }
    last = m.index + m[0].length;
  }
  if (last < text.length) parent.appendChild(document.createTextNode(text.slice(last)));
}

function renderMarkdownNodes(text) {
  const frag = document.createDocumentFragment();
  if (!text) return frag;
  const blocks = [];
  const placeholdered = String(text).replace(/```([a-zA-Z0-9_-]*)\n?([\s\S]*?)```/g, (_m, _lang, code) => {
    blocks.push(code.replace(/\n+$/, ''));
    return `\x00CB${blocks.length - 1}\x00`;
  });
  for (const rawPart of placeholdered.split(/\n{2,}/)) {
    const codeMatch = rawPart.trim().match(/^\x00CB(\d+)\x00$/);
    if (codeMatch) {
      const pre = document.createElement('pre');
      const code = document.createElement('code');
      code.textContent = blocks[Number(codeMatch[1])] ?? '';
      pre.appendChild(code);
      frag.appendChild(pre);
      continue;
    }
    if (/^\s*[-*]\s+/m.test(rawPart)) {
      const ul = document.createElement('ul');
      for (const line of rawPart.split('\n').filter((l) => /\S/.test(l))) {
        const m = line.match(/^\s*[-*]\s+(.*)$/);
        const li = document.createElement('li');
        appendInlineMarkdown(li, m ? m[1] : line);
        ul.appendChild(li);
      }
      frag.appendChild(ul);
      continue;
    }
    const p = document.createElement('p');
    const lines = rawPart.split('\n');
    lines.forEach((line, idx) => {
      if (idx > 0) p.appendChild(document.createElement('br'));
      appendInlineMarkdown(p, line);
    });
    frag.appendChild(p);
  }
  return frag;
}

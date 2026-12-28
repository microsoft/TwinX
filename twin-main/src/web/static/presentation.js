// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export { h, fmtTs, findScrollParent, formatRelative, truncate, renderMarkdown, renderMarkdownNodes, sortConversationRows, conversationTitle, escapeHtml };
export { setSanitizedHtml, parseSvgNode };

function getConsoleUiPolicy() {
  if (typeof window === 'undefined') return null;
  if (window.__twinConsoleUiPolicy !== undefined) return window.__twinConsoleUiPolicy;
  try {
    window.__twinConsoleUiPolicy = window.trustedTypes && typeof window.trustedTypes.createPolicy === 'function'
      ? window.trustedTypes.createPolicy('twin-console-ui', {
        createHTML: (value) => String(value),
        createScriptURL: (value) => {
          const resolved = new URL(String(value), window.location.origin);
          if (resolved.origin !== window.location.origin) {
            throw new TypeError(`Blocked cross-origin Console script URL: ${resolved.origin}`);
          }
          return resolved.href;
        },
      })
      : null;
  } catch {
    window.__twinConsoleUiPolicy = null;
  }
  return window.__twinConsoleUiPolicy;
}

function setSanitizedHtml(el, html) {
  if (!html) {
    el.replaceChildren();
    return;
  }
  const policy = getConsoleUiPolicy();
  el.innerHTML = policy ? policy.createHTML(html) : html;
}

function parseSvgNode(svgMarkup, fallbackClass = '') {
  if (typeof DOMParser !== 'function') {
    const span = document.createElement('span');
    if (fallbackClass) span.className = fallbackClass;
    return span;
  }
  const normalized = svgMarkup.includes('xmlns=')
    ? svgMarkup
    : svgMarkup.replace('<svg ', '<svg xmlns="http://www.w3.org/2000/svg" ');
  const policy = getConsoleUiPolicy();
  const payload = policy ? policy.createHTML(normalized) : normalized;
  const doc = new DOMParser().parseFromString(payload, 'image/svg+xml');
  const root = doc.documentElement;
  return typeof document.importNode === 'function' ? document.importNode(root, true) : root;
}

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

function splitTableCells(line) {
  let trimmed = line.trim();
  if (trimmed.startsWith('|')) trimmed = trimmed.slice(1);
  if (trimmed.endsWith('|') && !trimmed.endsWith('\\|')) trimmed = trimmed.slice(0, -1);
  const cells = [];
  let cur = '';
  for (let i = 0; i < trimmed.length; i++) {
    if (trimmed[i] === '\\' && trimmed[i + 1] === '|') {
      cur += '|';
      i++;
    } else if (trimmed[i] === '|') {
      cells.push(cur.trim());
      cur = '';
    } else {
      cur += trimmed[i];
    }
  }
  cells.push(cur.trim());
  return cells;
}

function parseTableAlignments(line) {
  if (!line || !line.includes('|') || !line.includes('-')) return null;
  const cells = splitTableCells(line);
  if (!cells.length) return null;
  const aligns = [];
  for (const cell of cells) {
    if (!/^:?-{1,}:?$/.test(cell)) return null;
    if (cell.startsWith(':') && cell.endsWith(':')) aligns.push('center');
    else if (cell.endsWith(':')) aligns.push('right');
    else if (cell.startsWith(':')) aligns.push('left');
    else aligns.push(null);
  }
  return aligns;
}

function parseHeading(line) {
  let hashes = 0;
  while (hashes < line.length && hashes < 6 && line[hashes] === '#') hashes++;
  if (hashes === 0 || hashes >= line.length || (line[hashes] !== ' ' && line[hashes] !== '\t')) return null;
  let body = line.slice(hashes).trim();
  if (!body) return null;
  let end = body.length;
  while (end > 0 && body[end - 1] === '#') end--;
  if (end < body.length && end > 0 && (body[end - 1] === ' ' || body[end - 1] === '\t')) {
    body = body.slice(0, end).trimEnd();
  }
  return body ? { level: hashes, text: body } : null;
}

function isHorizontalRule(line) {
  const trimmed = line.trim();
  if (trimmed.length < 3) return false;
  let marker = '';
  let count = 0;
  for (let i = 0; i < trimmed.length; i++) {
    const ch = trimmed[i];
    if (ch === ' ' || ch === '\t') continue;
    if (ch !== '-' && ch !== '*' && ch !== '_') return false;
    if (!marker) marker = ch;
    else if (ch !== marker) return false;
    count++;
  }
  return count >= 3;
}

function renderMarkdownNodes(text) {
  const frag = document.createDocumentFragment();
  if (!text) return frag;
  const blocks = [];
  const placeholdered = String(text).replace(/\r\n?/g, '\n')
    .replace(/```([a-zA-Z0-9_-]*)\n?([\s\S]*?)```/g, (_m, _lang, code) => {
      blocks.push(code.replace(/\n+$/, ''));
      return `\n\x00CB${blocks.length - 1}\x00\n`;
    });
  const lines = placeholdered.split('\n');
  const isCodePlaceholder = (line) => /^\x00CB(\d+)\x00$/.test(line.trim());
  const isHeading = (line) => parseHeading(line) !== null;
  const isUl = (line) => /^\s*[-*]\s+(.*)$/.test(line);
  const isOl = (line) => /^\s*\d+\.\s+(.*)$/.test(line);
  const isQuote = (line) => /^\s*>\s?(.*)$/.test(line);
  const isTableStart = (idx) => {
    if (idx + 1 >= lines.length || !lines[idx].includes('|')) return false;
    const aligns = parseTableAlignments(lines[idx + 1]);
    return aligns !== null && splitTableCells(lines[idx]).length === aligns.length;
  };

  let i = 0;
  while (i < lines.length) {
    const line = lines[i];
    if (!line.trim()) { i++; continue; }

    const codeMatch = line.trim().match(/^\x00CB(\d+)\x00$/);
    if (codeMatch) {
      const pre = document.createElement('pre');
      const code = document.createElement('code');
      code.textContent = blocks[Number(codeMatch[1])] ?? '';
      pre.appendChild(code);
      frag.appendChild(pre);
      i++;
      continue;
    }

    const headingInfo = parseHeading(line);
    if (headingInfo) {
      const heading = document.createElement(`h${headingInfo.level}`);
      appendInlineMarkdown(heading, headingInfo.text);
      frag.appendChild(heading);
      i++;
      continue;
    }

    if (isTableStart(i)) {
      const headers = splitTableCells(lines[i]);
      const aligns = parseTableAlignments(lines[i + 1]);
      const wrap = document.createElement('div');
      wrap.className = 'md-table-wrap';
      const table = document.createElement('table');
      table.className = 'md-table';
      const thead = document.createElement('thead');
      const headRow = document.createElement('tr');
      headers.forEach((cellText, colIdx) => {
        const th = document.createElement('th');
        if (aligns[colIdx]) th.style.textAlign = aligns[colIdx];
        appendInlineMarkdown(th, cellText);
        headRow.appendChild(th);
      });
      thead.appendChild(headRow);
      table.appendChild(thead);
      i += 2;
      const tbody = document.createElement('tbody');
      while (i < lines.length && lines[i].trim() && lines[i].includes('|')
        && !isCodePlaceholder(lines[i]) && !isHeading(lines[i]) && !isQuote(lines[i])) {
        const rowCells = splitTableCells(lines[i]);
        const tr = document.createElement('tr');
        const colCount = Math.max(headers.length, rowCells.length);
        for (let colIdx = 0; colIdx < colCount; colIdx++) {
          const td = document.createElement('td');
          if (aligns[colIdx]) td.style.textAlign = aligns[colIdx];
          appendInlineMarkdown(td, rowCells[colIdx] ?? '');
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
        i++;
      }
      if (tbody.childNodes.length > 0) table.appendChild(tbody);
      wrap.appendChild(table);
      frag.appendChild(wrap);
      continue;
    }

    if (isHorizontalRule(line)) {
      frag.appendChild(document.createElement('hr'));
      i++;
      continue;
    }

    if (isUl(line)) {
      const ul = document.createElement('ul');
      while (i < lines.length) {
        const m = lines[i].match(/^\s*[-*]\s+(.*)$/);
        if (!m) break;
        const li = document.createElement('li');
        appendInlineMarkdown(li, m[1]);
        ul.appendChild(li);
        i++;
      }
      frag.appendChild(ul);
      continue;
    }

    if (isOl(line)) {
      const ol = document.createElement('ol');
      while (i < lines.length) {
        const m = lines[i].match(/^\s*\d+\.\s+(.*)$/);
        if (!m) break;
        const li = document.createElement('li');
        appendInlineMarkdown(li, m[1]);
        ol.appendChild(li);
        i++;
      }
      frag.appendChild(ol);
      continue;
    }

    if (isQuote(line)) {
      const bq = document.createElement('blockquote');
      const p = document.createElement('p');
      let first = true;
      while (i < lines.length) {
        const m = lines[i].match(/^\s*>\s?(.*)$/);
        if (!m) break;
        if (!first) p.appendChild(document.createElement('br'));
        appendInlineMarkdown(p, m[1]);
        first = false;
        i++;
      }
      bq.appendChild(p);
      frag.appendChild(bq);
      continue;
    }

    const p = document.createElement('p');
    let first = true;
    while (i < lines.length && lines[i].trim()
      && !isCodePlaceholder(lines[i]) && !isHeading(lines[i]) && !isTableStart(i)
      && !isHorizontalRule(lines[i]) && !isUl(lines[i]) && !isOl(lines[i]) && !isQuote(lines[i])) {
      if (!first) p.appendChild(document.createElement('br'));
      appendInlineMarkdown(p, lines[i]);
      first = false;
      i++;
    }
    frag.appendChild(p);
  }
  return frag;
}

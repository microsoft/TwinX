// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { setSanitizedHtml, parseSvgNode } from '../src/web/static/presentation.js';

const staticDir = new URL('../src/web/static/', import.meta.url);
const frontendSrcDir = new URL('../frontend/src/', import.meta.url);

function walkJsTsFiles(dirUrl) {
  const results = [];
  for (const entry of readdirSync(dirUrl, { withFileTypes: true })) {
    if (entry.name === 'vendor' || entry.name === 'monaco') continue;
    const childUrl = new URL(entry.isDirectory() ? `${entry.name}/` : entry.name, dirUrl);
    if (entry.isDirectory()) {
      results.push(...walkJsTsFiles(childUrl));
    } else if (/\.(?:js|mjs|ts|tsx)$/.test(entry.name)) {
      results.push({ name: entry.name, url: childUrl });
    }
  }
  return results;
}

test('Console static JS and React frontend have zero raw innerHTML, outerHTML, insertAdjacentHTML, document.write, dangerouslySetInnerHTML, or raw DOMParser sinks outside allowlisted policy wrappers', () => {
  const files = [
    ...walkJsTsFiles(staticDir),
    ...walkJsTsFiles(frontendSrcDir),
  ];
  const violations = [];
  const sinkRe = /(?:\.innerHTML\s*=|\.outerHTML\s*=|\binsertAdjacentHTML\s*\(|\bdocument\.write\s*\(|\bparseFromString\s*\(|\bdangerouslySetInnerHTML\b)/;

  const allowlistedLines = new Map([
    ['presentation.js', [
      /^\s*el\.innerHTML = policy \? policy\.createHTML\(html\) : html;\s*$/,
      /^\s*const doc = new DOMParser\(\)\.parseFromString\(payload, 'image\/svg\+xml'\);\s*$/,
    ]],
    ['Message.tsx', [
      /^\s*return <div \{\.\.\.rest\} dangerouslySetInnerHTML=\{\{ __html: trustedHtml \}\} \/>;\s*$/,
    ]],
  ]);

  for (const file of files) {
    const content = readFileSync(file.url, 'utf8');
    if (file.name === 'Message.tsx') {
      assert.match(content, /policy \? policy\.createHTML\(html\) : html/);
    }
    const allowed = allowlistedLines.get(file.name) ?? [];
    const lines = content.split(/\r?\n/);
    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      // Ignore comment-only lines.
      if (/^\s*(?:\/\/|\*)/.test(line)) continue;
      if (sinkRe.test(line) && !allowed.some((re) => re.test(line))) {
        violations.push(`${file.name}:${i + 1}: ${line.trim()}`);
      }
    }
  }
  assert.deepEqual(violations, [], `Found raw DOM sinks outside allowlisted wrappers:\n${violations.join('\n')}`);
});

test('index.html has zero inline DOM event handlers and wires Trusted Types policies + nonces for Console UI and Monaco', () => {
  const html = readFileSync(new URL('index.html', staticDir), 'utf8');
  assert.doesNotMatch(html, /\son(?:click|change|submit|error|load|input|keydown|keyup)\s*=/i);
  assert.match(html, /createPolicy\('twin-console-ui'/);
  assert.match(html, /createPolicy\('twin-monaco'/);
  assert.match(html, /trustedTypesPolicy:\s*policy/);
  assert.match(html, /createTrustedTypesPolicy:\s*\(\)\s*=>\s*policy/);
  assert.match(html, /createScriptURL\(loaderUrl\)/);
  assert.match(html, /if \(cspNonce\) script\.nonce = cspNonce/);
});

test('setSanitizedHtml routes non-empty HTML through twin-console-ui Trusted Types policy and clears via replaceChildren', () => {
  const createdPolicies = [];
  const createdHtmlCalls = [];
  const prevWindow = globalThis.window;
  globalThis.window = {
    location: { origin: 'http://127.0.0.1:7331' },
    trustedTypes: {
      createPolicy(name, rules) {
        createdPolicies.push(name);
        return {
          createHTML(value) {
            const out = rules.createHTML(value);
            createdHtmlCalls.push(out);
            return { __trustedHtml: out };
          },
          createScriptURL(value) {
            return { __trustedScriptUrl: rules.createScriptURL(value) };
          },
        };
      },
    },
  };
  try {
    let cleared = 0;
    const el = {
      innerHTML: null,
      replaceChildren() { cleared += 1; },
    };
    setSanitizedHtml(el, '<p>hello</p>');
    assert.deepEqual(createdPolicies, ['twin-console-ui']);
    assert.deepEqual(createdHtmlCalls, ['<p>hello</p>']);
    assert.deepEqual(el.innerHTML, { __trustedHtml: '<p>hello</p>' });
    assert.equal(cleared, 0);

    // Calling again reuses the cached policy without duplicate createPolicy() calls.
    setSanitizedHtml(el, '');
    assert.deepEqual(createdPolicies, ['twin-console-ui']);
    assert.equal(cleared, 1);

    // Script URL validation rejects cross-origin URLs and accepts same-origin URLs.
    const sameOrigin = globalThis.window.__twinConsoleUiPolicy.createScriptURL('/monaco/vs/loader.js');
    assert.equal(sameOrigin.__trustedScriptUrl, 'http://127.0.0.1:7331/monaco/vs/loader.js');
    assert.throws(
      () => globalThis.window.__twinConsoleUiPolicy.createScriptURL('https://evil.example/x.js'),
      TypeError,
    );
  } finally {
    if (prevWindow === undefined) delete globalThis.window;
    else globalThis.window = prevWindow;
  }
});

test('parseSvgNode passes TrustedHTML to DOMParser.parseFromString when Trusted Types is active', () => {
  const prevWindow = globalThis.window;
  const prevDomParser = globalThis.DOMParser;
  const prevDocument = globalThis.document;
  const parsedInputs = [];
  globalThis.window = {
    location: { origin: 'http://127.0.0.1:7331' },
    __twinConsoleUiPolicy: {
      createHTML(value) { return { __trustedHtml: value }; },
    },
  };
  globalThis.DOMParser = class {
    parseFromString(payload, type) {
      parsedInputs.push({ payload, type });
      return { documentElement: { tagName: 'svg', payload } };
    }
  };
  globalThis.document = {
    importNode(node) { return { imported: true, node }; },
  };
  try {
    const out = parseSvgNode('<svg viewBox="0 0 16 16"><path d="M0 0"/></svg>');
    assert.equal(parsedInputs.length, 1);
    assert.equal(parsedInputs[0].type, 'image/svg+xml');
    assert.equal(typeof parsedInputs[0].payload, 'object');
    assert.match(parsedInputs[0].payload.__trustedHtml, /xmlns="http:\/\/www\.w3\.org\/2000\/svg"/);
    assert.equal(out.imported, true);
  } finally {
    if (prevWindow === undefined) delete globalThis.window;
    else globalThis.window = prevWindow;
    if (prevDomParser === undefined) delete globalThis.DOMParser;
    else globalThis.DOMParser = prevDomParser;
    if (prevDocument === undefined) delete globalThis.document;
    else globalThis.document = prevDocument;
  }
});

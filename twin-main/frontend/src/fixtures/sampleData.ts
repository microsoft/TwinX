// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Deterministic fixture data for the layout-contract harness
// (conv-layout-fixture.html / fixture-entry.tsx). No network calls, no
// randomness — every render of the fixture produces byte-identical
// markup, so `agent-browser` snapshots/measurements are reproducible.
import type { BranchPill, ImageAttachmentData } from '../types';

/** More threads than two 100-item sidebar pages can show. */
export function manyThreadPills(): BranchPill[] {
  const pills: BranchPill[] = [
    { id: 'channel-root', kind: 'channel-root', label: 'Channel setting', active: false, href: '#root' },
  ];
  for (let i = 1; i <= 238; i++) {
    pills.push({
      id: `thread-${i}`,
      kind: 'thread',
      label: `Thread about topic number ${i} with a fairly long descriptive title`,
      title: `thread-${i}`,
      active: i === 117,
      updatedAt: 1_000_000 - i,
      relativeUpdatedAt: `${i}m ago`,
      eventCount: i,
      pendingDepth: i % 3,
      hasSession: i % 2 === 0,
      href: `#thread-${i}`,
    });
  }
  pills.push({
    id: 'test-1',
    kind: 'test',
    label: 'Disposable test chat',
    active: false,
    href: '#test-1',
    onClose: () => {},
  });
  pills.push({ id: 'new-test', kind: 'new-test', label: 'New test chat', active: false, onActivate: () => {} });
  return pills;
}

/** A single unbroken 600-character token (no spaces) plus a long URL —
 *  the classic "one huge word" overflow case that plain `white-space:
 *  normal` word-wrapping does NOT catch (only `overflow-wrap: anywhere` /
 *  a non-growing container does). */
export function longUnbrokenText(): string {
  const token = Array.from({ length: 12 }, (_, i) => `unbrokentoken${i}abcdefghij0123456789`).join('');
  const url =
    'https://example.com/a/very/long/path/segment/that/keeps/going/' +
    'and/going/without/any/spaces/to/break/on/' +
    'query?param1=value1&param2=value2&param3=aVeryLongValueThatDoesNotWrapNaturally';
  return `${token} ${url}`;
}

/** A `<pre><code>` block with one long unbroken line — code blocks are
 *  `white-space: pre` by convention (must NOT wrap the code), so the
 *  container itself (not the text) is what must refuse to grow. */
export function longCodeLine(): string {
  return 'const x = "' + 'a'.repeat(400) + '"; // one very long unbroken source line';
}

// Deterministic inline SVG data URIs — no network fetch, exact fixed
// intrinsic pixel dimensions so "oversized landscape/portrait image" is
// reproducible across machines/CI.
function svgDataUri(w: number, h: number, label: string, fill: string): string {
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">` +
    `<rect width="${w}" height="${h}" fill="${fill}"/>` +
    `<text x="50%" y="50%" font-size="${Math.round(Math.min(w, h) / 10)}" fill="#0d1117" ` +
    `text-anchor="middle" dominant-baseline="middle" font-family="sans-serif">${label} ${w}x${h}</text>` +
    `</svg>`;
  return `data:image/svg+xml;utf8,${encodeURIComponent(svg)}`;
}

export function oversizedImages(): ImageAttachmentData[] {
  return [
    { url: svgDataUri(3000, 1200, 'landscape', '#58a0f0'), alt: 'Oversized landscape fixture image' },
    { url: svgDataUri(1200, 3000, 'portrait', '#d6a44b'), alt: 'Oversized portrait fixture image' },
  ];
}

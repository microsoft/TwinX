// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PeerTaskDisplay, RosterBot } from './types.js';

const MAX_ACTIVITY_BYTES = 24_000;

function literalRuns(text: string) {
  // Separate opening braces so the host cannot expand DATE/TIME expressions.
  return text.split(/(?<=\{)(?=\{)/).map((value) => ({ type: 'TextRun', text: value }));
}

function literalBodyRuns(text: string) {
  // Hosts can collapse spaces even in TextRuns. Keep indentation in the display copy.
  const visibleWhitespace = text.replace(/^ +| +$| {2,}|\t/gm, (whitespace) =>
    '\u00a0'.repeat(whitespace === '\t' ? 4 : whitespace.length));
  return literalRuns(visibleWhitespace);
}

export function composePeerTaskActivity(
  mentioned: RosterBot,
  text: string,
  display: PeerTaskDisplay,
) {
  const title = display.kind === 'request' ? 'A2A Task - Request' : 'A2A Task - Result';
  const status = display.kind === 'request' ? 'Submission unconfirmed' : 'Completed';
  const identityLabel = display.kind === 'request' ? 'Request ID' : 'Task ID';
  const identity = display.kind === 'request'
    ? display.requestId
    : display.taskId ?? 'Unavailable (central Task ID was not provided)';
  const row = (label: string, value: string) => ({
    type: 'RichTextBlock',
    spacing: 'Small',
    inlines: [
      { type: 'TextRun', text: `${label}: `, weight: 'Bolder' },
      ...literalRuns(value),
    ],
  });
  const activityFor = (bodyText: string) => ({
    type: 'message',
    summary: title,
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.2',
        msteams: { width: 'Full' },
        fallbackText: `${title}. ${status}.`,
        body: [
          {
            type: 'RichTextBlock',
            inlines: [{ type: 'TextRun', text: title, weight: 'Bolder', size: 'Medium' }],
          },
          row('From', display.senderName),
          row('To', mentioned.displayName),
          row('Status', status),
          row(identityLabel, identity),
          {
            type: 'RichTextBlock',
            separator: true,
            spacing: 'Medium',
            inlines: literalBodyRuns(bodyText),
          },
        ],
      },
    }],
  });
  let activity = activityFor(text);
  const bytes = (value: typeof activity) => Buffer.byteLength(JSON.stringify(value), 'utf8');
  if (bytes(activity) > MAX_ACTIVITY_BYTES) {
    const notice = display.kind === 'request'
      ? '\n[Display truncated; the request text is unchanged.]'
      : display.taskId
        ? '\n[Display truncated; query the Task Artifact for the full result.]'
        : '\n[Display truncated; central Task ID is unavailable.]';
    if (bytes(activityFor(notice)) > MAX_ACTIVITY_BYTES) {
      throw new Error('Task card metadata exceeds the Teams display limit');
    }
    const characters = Array.from(text);
    let low = 0;
    let high = characters.length;
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (bytes(activityFor(characters.slice(0, middle).join('') + notice)) <= MAX_ACTIVITY_BYTES) {
        low = middle;
      } else {
        high = middle - 1;
      }
    }
    activity = activityFor(characters.slice(0, low).join('') + notice);
  }
  return activity;
}

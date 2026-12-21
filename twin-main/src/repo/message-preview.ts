// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

/** User-visible conversational transcript rows eligible for hierarchy previews.
 *  This is deliberately narrower than the transcript's message tier: audit,
 *  system, filtered-monologue, delivery, and auto-delete interim rows stay out. */
export const MESSAGE_PREVIEW_WHERE = `
  kind IN ('message', 'mention', 'reply', 'cardAction', 'botPosted', 'edit')
  AND (source IN ('user', 'bot') OR actor_kind IN ('user', 'bot'))
  AND LOWER(TRIM(COALESCE(text, ''))) NOT LIKE '[silent:%'
  AND LOWER(TRIM(COALESCE(text, ''))) NOT LIKE '[filtered:%'
  AND LOWER(TRIM(COALESCE(text, ''))) NOT LIKE '[delivery:%'
  AND LOWER(TRIM(COALESCE(text, ''))) NOT LIKE '[raw activity unavailable%'
  AND (
    NOT json_valid(raw_json)
    OR COALESCE(json_extract(raw_json, '$.op'), '') <> 'auto-delete-interim'
  )`;

/** Prefer the latest visible text; return a visible non-text row only when the
 *  conversation has no textual message at all. */
export const MESSAGE_PREVIEW_ORDER = `
  CASE WHEN text IS NOT NULL AND TRIM(text) <> '' THEN 0 ELSE 1 END,
  ts DESC,
  id DESC`;

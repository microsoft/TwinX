// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Microsoft Teams native AI-generated content label (#1856).
// https://learn.microsoft.com/en-us/microsoftteams/platform/agents-in-teams/integrate-ai/ai-content-labels
//
// Teams renders the platform-standard "AI generated" badge next to the bot's name
// (with tooltip "AI-generated content may be incorrect.") when a message carries
// a single root `https://schema.org/Message` entity whose `additionalType` array
// contains `"AIGeneratedContent"`.

export const SCHEMA_ORG_MESSAGE_TYPE = 'https://schema.org/Message';
export const AI_GENERATED_CONTENT = 'AIGeneratedContent';

function isRootMessageEntity(entity: unknown): entity is Record<string, unknown> {
  return !!entity && typeof entity === 'object' && (entity as { type?: unknown }).type === SCHEMA_ORG_MESSAGE_TYPE;
}

/**
 * Return a Teams-bound copy of a message activity with the native Teams
 * AI-generated label entity attached. Non-message activities (e.g. `typing`)
 * are returned unchanged, and the caller's object is never mutated.
 */
export function attachAiGeneratedLabel(activity: Record<string, unknown>): Record<string, unknown> {
  if (!activity || typeof activity !== 'object') return activity;
  if (activity.type !== undefined && activity.type !== 'message') return activity;

  const existing = Array.isArray(activity.entities) ? activity.entities : [];
  const rootIdx = existing.findIndex(isRootMessageEntity);

  let nextEntities: unknown[];
  if (rootIdx === -1) {
    nextEntities = [
      ...existing,
      {
        type: SCHEMA_ORG_MESSAGE_TYPE,
        '@type': 'Message',
        '@context': 'https://schema.org',
        '@id': '',
        additionalType: [AI_GENERATED_CONTENT],
      },
    ];
  } else {
    const current = existing[rootIdx] as Record<string, unknown>;
    const currentTypes = Array.isArray(current.additionalType)
      ? current.additionalType.filter((t): t is string => typeof t === 'string')
      : typeof current.additionalType === 'string'
        ? [current.additionalType]
        : [];
    const additionalType = currentTypes.includes(AI_GENERATED_CONTENT)
      ? [...currentTypes]
      : [...currentTypes, AI_GENERATED_CONTENT];
    const merged: Record<string, unknown> = {
      ...current,
      type: SCHEMA_ORG_MESSAGE_TYPE,
      '@type': typeof current['@type'] === 'string' && current['@type'] ? current['@type'] : 'Message',
      '@context': typeof current['@context'] === 'string' && current['@context'] ? current['@context'] : 'https://schema.org',
      '@id': typeof current['@id'] === 'string' ? current['@id'] : '',
      additionalType,
    };
    nextEntities = existing.map((entity, index) => (index === rootIdx ? merged : entity));
  }

  return { ...activity, entities: nextEntities };
}

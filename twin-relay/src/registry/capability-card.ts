// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const CAPABILITY_CARD_ITEM_LIMIT = 8;
export const CAPABILITY_CARD_ITEM_MAX_LENGTH = 80;

export type CapabilityAvailability = 'available' | 'limited' | 'unavailable';

export interface CapabilityCard {
  capabilities: string[];
  interests: string[];
  availability: CapabilityAvailability;
  published: boolean;
  version: number;
  updatedAt: number;
  publishedAt?: number;
}

export interface CapabilityCardInput {
  capabilities: unknown;
  interests: unknown;
  availability: unknown;
  published: unknown;
}

function normalizeItems(value: unknown, field: string): string[] {
  const raw = Array.isArray(value)
    ? value
    : typeof value === 'string'
      ? value.split(/\r?\n/)
      : [];
  const items = [...new Set(raw.map((item) => String(item).trim()).filter(Boolean))];
  if (items.length > CAPABILITY_CARD_ITEM_LIMIT) {
    throw new Error(`${field} accepts at most ${CAPABILITY_CARD_ITEM_LIMIT} items`);
  }
  for (const item of items) {
    if (
      item.length > CAPABILITY_CARD_ITEM_MAX_LENGTH
      || /[\u0000-\u001f\u007f]/.test(item)
    ) {
      throw new Error(`${field} items must be ${CAPABILITY_CARD_ITEM_MAX_LENGTH} characters or fewer`);
    }
  }
  return items;
}

export function normalizeCapabilityCard(
  input: CapabilityCardInput,
  previous?: CapabilityCard,
  now = Date.now(),
): CapabilityCard {
  const availability = String(input.availability ?? '').trim();
  if (!['available', 'limited', 'unavailable'].includes(availability)) {
    throw new Error('Choose a declared availability');
  }
  const published = input.published === true
    || input.published === 'true'
    || input.published === 'network';
  const capabilities = normalizeItems(input.capabilities, 'Capabilities');
  const interests = normalizeItems(input.interests, 'Interests');
  if (published && capabilities.length === 0) {
    throw new Error('Add at least one capability before publishing');
  }
  return {
    capabilities,
    interests,
    availability: availability as CapabilityAvailability,
    published,
    version: (previous?.version ?? 0) + 1,
    updatedAt: now,
    ...(published
      ? { publishedAt: previous?.published ? previous.publishedAt ?? now : now }
      : {}),
  };
}

export function parseCapabilityCard(value: unknown): CapabilityCard | undefined {
  if (typeof value !== 'string' || !value) return undefined;
  try {
    const parsed = JSON.parse(value) as Partial<CapabilityCard>;
    if (
      !Array.isArray(parsed.capabilities)
      || !Array.isArray(parsed.interests)
      || !['available', 'limited', 'unavailable'].includes(String(parsed.availability))
      || typeof parsed.published !== 'boolean'
      || !Number.isInteger(parsed.version)
      || typeof parsed.updatedAt !== 'number'
    ) return undefined;
    return {
      capabilities: normalizeItems(parsed.capabilities, 'Capabilities'),
      interests: normalizeItems(parsed.interests, 'Interests'),
      availability: parsed.availability as CapabilityAvailability,
      published: parsed.published,
      version: parsed.version!,
      updatedAt: parsed.updatedAt,
      ...(typeof parsed.publishedAt === 'number' ? { publishedAt: parsed.publishedAt } : {}),
    };
  } catch {
    return undefined;
  }
}

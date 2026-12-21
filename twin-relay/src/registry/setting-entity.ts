// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { TableEntity } from '@azure/data-tables';

const CHUNK_BYTES = 32 * 1024;
const MAX_CUSTOM_PROPERTIES = 252;
const MAX_ENTITY_BYTES = 1024 * 1024;
type SettingEntity = TableEntity<Record<string, string | number>>;

function validateBudget(entity: SettingEntity): void {
  const { partitionKey, rowKey, ...properties } = entity;
  // Conservatively reserve 16 KiB for service metadata plus 128 bytes per
  // property, in addition to UTF-16 names/values and 8 bytes per number.
  const bytes = 16 * 1024 + (partitionKey.length + rowKey.length) * 2
    + Object.entries(properties).reduce((sum, [name, value]) =>
      sum + name.length * 2 + 128 + (typeof value === 'string' ? value.length * 2 : 8), 0);
  if (Object.keys(properties).length > MAX_CUSTOM_PROPERTIES || bytes > MAX_ENTITY_BYTES) {
    throw new Error(`Setting ${rowKey} exceeds the Azure Table entity budget (1 MiB / 252 custom properties)`);
  }
}

export function encodeSetting(key: string, value: string[]): SettingEntity {
  const json = JSON.stringify(value);
  const entity: SettingEntity = { partitionKey: 'setting', rowKey: key };
  if (json.length * 2 <= CHUNK_BYTES) {
    entity.value = json;
  } else {
    entity.formatVersion = 2;
    let count = 0;
    for (let start = 0; start < json.length;) {
      let end = Math.min(start + CHUNK_BYTES / 2, json.length);
      // JSON.stringify escapes lone surrogates; only intact pairs can cross.
      const last = json.charCodeAt(end - 1);
      if (end < json.length && last >= 0xd800 && last <= 0xdbff) end--;
      entity[`value${count++}`] = json.slice(start, end);
      start = end;
    }
    entity.chunkCount = count;
  }
  validateBudget(entity);
  return entity;
}

export function decodeSetting(entity: Record<string, unknown>, key: string): string[] {
  const invalid = (reason: string): never => {
    throw new Error(`Invalid setting ${key}: ${reason}`);
  };
  if (!Object.hasOwn(entity, 'formatVersion')) {
    if (Object.hasOwn(entity, 'chunkCount') || Object.keys(entity).some((name) => /^value\d+$/.test(name))) {
      invalid('missing formatVersion');
    }
    // Preserve legacy coercion and corrupt/missing-value behavior.
    if (typeof entity.value !== 'string') return [];
    try {
      const parsed = JSON.parse(entity.value);
      return Array.isArray(parsed) ? parsed.map((s) => String(s)) : [];
    } catch {
      return [];
    }
  }

  if (entity.formatVersion !== 2) invalid('unsupported formatVersion');
  const count = entity.chunkCount;
  if (typeof count !== 'number' || !Number.isInteger(count) || count < 1
    || count > MAX_CUSTOM_PROPERTIES - 2) {
    return invalid('invalid chunkCount');
  }
  if (Object.hasOwn(entity, 'value')
    || Object.keys(entity).filter((name) => /^value\d+$/.test(name)).length !== count) {
    invalid('unexpected value properties');
  }
  const encoded: SettingEntity = {
    partitionKey: 'setting', rowKey: key, formatVersion: 2, chunkCount: count,
  };
  const chunks: string[] = [];
  for (let i = 0; i < count; i++) {
    const chunk = entity[`value${i}`];
    if (typeof chunk !== 'string' || chunk.length === 0 || chunk.length * 2 > CHUNK_BYTES) {
      return invalid(`missing or invalid value${i}`);
    }
    if (/^[\uDC00-\uDFFF]|[\uD800-\uDBFF]$/.test(chunk)) {
      invalid(`split surrogate in value${i}`);
    }
    encoded[`value${i}`] = chunk;
    chunks.push(chunk);
  }
  validateBudget(encoded);
  let parsed: unknown;
  try {
    parsed = JSON.parse(chunks.join(''));
  } catch {
    return invalid('invalid JSON');
  }
  if (!Array.isArray(parsed) || !parsed.every((entry) => typeof entry === 'string')) {
    return invalid('expected a string array');
  }
  return parsed;
}

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';

export const PROVIDER_DELIVERY_MAX_BYTES = 28_000;
const spacing = z.enum(['None', 'Small', 'Default', 'Medium', 'Large', 'ExtraLarge', 'Padding']).optional();
const common = { id: z.string().max(100).optional(), spacing, separator: z.boolean().optional() };
const style = z.enum(['default', 'emphasis', 'good', 'attention', 'warning', 'accent']).optional();
const link = z.object({
  type: z.literal('Action.OpenUrl'), title: z.string().min(1).max(200),
  url: z.url({ protocol: /^https$/ }).max(2000),
}).strict();
const text = z.object({
  ...common, type: z.literal('TextBlock'), text: z.string().max(20_000),
  wrap: z.boolean().optional(), isSubtle: z.boolean().optional(),
  size: z.enum(['Small', 'Default', 'Medium', 'Large', 'ExtraLarge']).optional(),
  weight: z.enum(['Lighter', 'Default', 'Bolder']).optional(),
  color: z.enum(['Default', 'Dark', 'Light', 'Accent', 'Good', 'Warning', 'Attention']).optional(),
  horizontalAlignment: z.enum(['Left', 'Center', 'Right']).optional(),
  fontType: z.enum(['Default', 'Monospace']).optional(),
}).strict();
const facts = z.object({
  ...common, type: z.literal('FactSet'),
  facts: z.array(z.object({ title: z.string().max(1000), value: z.string().max(4000) }).strict()).max(50),
}).strict();
const container = z.object({
  ...common, type: z.literal('Container'), items: z.array(z.unknown()).max(100), style,
}).strict();
const columns = z.object({
  ...common, type: z.literal('ColumnSet'), columns: z.array(z.unknown()).min(1).max(6),
}).strict();
const column = z.object({
  ...common, type: z.literal('Column'), items: z.array(z.unknown()).max(100), style,
  width: z.union([z.enum(['auto', 'stretch']), z.number().positive().finite()]).optional(),
}).strict();
const element = z.discriminatedUnion('type', [text, facts, container, columns]);
const card = z.object({
  type: z.literal('AdaptiveCard'), version: z.literal('1.4'),
  $schema: z.enum(['http://adaptivecards.io/schemas/adaptive-card.json',
    'https://adaptivecards.io/schemas/adaptive-card.json']).optional(),
  body: z.array(z.unknown()).min(1).max(100),
  actions: z.array(link).max(10).optional(),
}).strict();

export const ProviderDeliveryContentSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('text'), text: z.string().min(1).max(28_000) }).strict(),
  z.object({ type: z.literal('adaptiveCard'), text: z.string().min(1).max(4000),
    card: z.record(z.string(), z.unknown()) }).strict(),
]);
export type ProviderDeliveryContent = z.infer<typeof ProviderDeliveryContentSchema>;

export function canonicalDeliveryJson(value: unknown): string {
  if (Array.isArray(value)) return `[${Array.from(value, canonicalDeliveryJson).join(',')}]`;
  if (value !== null && typeof value === 'object') {
    const object = z.record(z.string(), z.unknown()).parse(value);
    return `{${Object.keys(object).filter(key => object[key] !== undefined).sort().map(key =>
      `${JSON.stringify(key)}:${canonicalDeliveryJson(object[key])}`).join(',')}}`;
  }
  const encoded = JSON.stringify(value);
  if (encoded === undefined || typeof value === 'number' && !Number.isFinite(value)) {
    throw new Error('DELIVERY_CONTENT_NOT_JSON');
  }
  return encoded;
}

export function providerDeliveryActivity(content: ProviderDeliveryContent): Record<string, unknown> {
  let activity: Record<string, unknown> = { type: 'message', text: content.text, textFormat: 'markdown' };
  if (content.type === 'adaptiveCard') {
    let count = 0;
    const inspect = (value: unknown, depth: number, isColumn = false): unknown => {
      if (++count > 100 || depth > 10) throw new Error('DELIVERY_CARD_TOO_COMPLEX');
      const parsed = isColumn ? column.parse(value) : element.parse(value);
      if ('items' in parsed) return { ...parsed, items: parsed.items.map(item => inspect(item, depth + 1)) };
      if ('columns' in parsed) return { ...parsed, columns: parsed.columns.map(item => inspect(item, depth + 1, true)) };
      return parsed;
    };
    const parsed = card.parse(content.card);
    activity = { type: 'message', text: content.text, textFormat: 'markdown',
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive',
        content: { ...parsed, body: parsed.body.map(item => inspect(item, 0)) } }] };
  }
  if (Buffer.byteLength(canonicalDeliveryJson(activity), 'utf8') > PROVIDER_DELIVERY_MAX_BYTES) {
    throw new Error('DELIVERY_CONTENT_TOO_LARGE');
  }
  return activity;
}

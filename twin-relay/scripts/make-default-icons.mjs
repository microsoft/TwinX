// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { readFileSync, writeFileSync } from 'node:fs';
import sharp from 'sharp';
import { outlineFromColor, processTeamsIcon } from '../src/shared/teams-icon.ts';

// Color icon: 192x192 canonical PNG rendered from public/favicon.svg.
const favicon = readFileSync(new URL('../public/favicon.svg', import.meta.url), 'utf8');
const rawColorPng = await sharp(Buffer.from(favicon)).resize(192, 192).png().toBuffer();
writeFileSync('public/default-color.png', await processTeamsIcon(rawColorPng, 'color'));
// Outline icon: 32x32 monochrome white mark rendered from public/default-outline.svg.
const outlineSvg = readFileSync(new URL('../public/default-outline.svg', import.meta.url), 'utf8');
const mark = await sharp(Buffer.from(outlineSvg)).resize(192, 192).png().toBuffer();
writeFileSync('public/default-outline.png', await outlineFromColor(mark));
console.log('icons written');

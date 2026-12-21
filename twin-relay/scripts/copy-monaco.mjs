// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { cpSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

export function copyMonaco(publicDir) {
  const root = join(dirname(fileURLToPath(import.meta.url)), '..');
  const target = join(publicDir, 'manifest-editor', 'vs');
  mkdirSync(target, { recursive: true });
  cpSync(join(root, 'node_modules', 'monaco-editor', 'min', 'vs'), target, { recursive: true });
  cpSync(join(root, 'node_modules', 'monaco-editor', 'LICENSE'), join(publicDir, 'manifest-editor', 'MONACO-LICENSE'));
}

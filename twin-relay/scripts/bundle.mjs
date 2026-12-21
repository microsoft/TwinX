// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-relay/scripts/bundle.mjs
//
// Bundle the compiled relay + ALL runtime deps into a single ESM file so the
// deploy artifact ships ZERO node_modules.
//
// Why: the slow deploy (~400-590s) is dominated by extracting ~18,690
// node_modules files onto App Service's Azure Files-backed /home/site/wwwroot
// (Kudu log: "Zipping node_modules" 42s + "rsync -> wwwroot" 47s). /home is
// network-attached (SMB) storage that hates thousands of tiny files. Node
// itself boots in ~1-3s. Collapsing node_modules into one bundled index.js
// removes the file-count amplification entirely.
//
// Strategy:
//   1. tsc -> dist/ (typecheck + emit the JS module tree). We bundle FROM the
//      compiled .js so esbuild doesn't hit the NodeNext ".js-specifier-points-
//      to-a-.ts-file" resolution mismatch.
//   2. esbuild bundle dist/index.js + deps -> dist-deploy/index.js (single ESM).
//   3. copy public/ -> dist-deploy/public (served via import.meta.url in prod:
//      dist-deploy/index.js -> dist-deploy/public).
//
// The deploy ships dist-deploy/ (as dist/) + package.json, NO node_modules.

import { build } from 'esbuild';
import { execSync } from 'node:child_process';
import {
  copyFileSync,
  cpSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, isAbsolute, join } from 'node:path';
import { buildHandbook } from './build-handbook.mjs';
import { copyMonaco } from './copy-monaco.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const root = join(__dirname, '..');
const outDir = join(root, 'dist-deploy');

// esbuild plugin: externalize only bare imports that are genuinely NOT installed
// (optional peer deps like @opentelemetry/api-logs that @microsoft/agents-telemetry
// require()s behind a lazy getter). These aren't in node_modules today either, so
// leaving them as runtime externals is identical to current prod behavior — they'd
// only throw if actually invoked, which they aren't. Everything that IS installed
// still gets bundled. Tracks what it externalized so the build logs it.
const externalizedMissing = new Set();
const externalizeMissingOptional = {
  name: 'externalize-missing-optional',
  setup(pluginBuild) {
    pluginBuild.onResolve({ filter: /.*/ }, async (args) => {
      if (args.pluginData?.skipReentry) return undefined;
      if (args.kind === 'entry-point') return undefined;
      const p = args.path;
      if (p.startsWith('.') || p.startsWith('node:') || isAbsolute(p)) return undefined;
      const resolved = await pluginBuild.resolve(p, {
        importer: args.importer,
        kind: args.kind,
        resolveDir: args.resolveDir,
        pluginData: { skipReentry: true },
      });
      if (resolved.errors.length > 0) {
        externalizedMissing.add(p);
        return { path: p, external: true };
      }
      return resolved;
    });
  },
};

// 1. Type-check + emit the JS module tree.
console.log('==> tsc (typecheck + emit dist/)');
execSync('npx tsc -p tsconfig.json', { cwd: root, stdio: 'inherit' });

// 2. Bundle.
rmSync(outDir, { recursive: true, force: true });
mkdirSync(outDir, { recursive: true });
console.log('==> esbuild bundle -> dist-deploy/index.js');
const result = await build({
  entryPoints: [join(root, 'dist', 'index.js')],
  outfile: join(outDir, 'index.js'),
  bundle: true,
  platform: 'node',
  format: 'esm',
  target: 'node20',
  // ESM output: bundled CommonJS deps do dynamic require('node:events') etc.
  // esbuild's __require stub delegates to a real module-scope `require` if one
  // exists (see generated `typeof require !== "undefined"` check), else throws
  // "Dynamic require ... not supported". Provide it via createRequire. NOTE: do
  // NOT also define __filename/__dirname here — esbuild auto-injects those for
  // ESM+node and a second declaration is a fatal "already declared" SyntaxError.
  banner: {
    js: [
      "import { createRequire as __twinCreateRequire } from 'node:module';",
      "import { fileURLToPath as __twinFileURLToPath } from 'node:url';",
      "import { dirname as __twinDirname } from 'node:path';",
      'const require = __twinCreateRequire(import.meta.url);',
      // Some bundled CJS deps (applicationinsights JsonConfig) reference a bare
      // `__dirname` at import time. esbuild renames its OWN shim to `__dirname3`
      // and only auto-declares a bare `__filename`, so a bare `__dirname` is
      // undefined -> ReferenceError. Define it. Value points at the bundle dir;
      // AI only uses it to compute an optional config-file path it never reads
      // (falls back to its bundled default config), so the exact value is inert.
      'const __dirname = __twinDirname(__twinFileURLToPath(import.meta.url));',
    ].join('\n'),
  },
  // sharp is external because its platform-specific native binary cannot be
  // bundled into JS. Step 2a installs the locked Linux x64 runtime beside the
  // bundle, which is where App Service's Node resolver finds it.
  external: ['sharp'],
  loader: { '.node': 'copy' },
  plugins: [externalizeMissingOptional],
  logLevel: 'info',
  metafile: true,
  legalComments: 'none',
  keepNames: true,
});

// 2a. Stage the Linux x64 sharp runtime used by Azure App Service. Builds run
// on Windows, so the normal node_modules contains sharp-win32-x64; shipping it
// would compile successfully and then fail only after the Linux recycle.
// Install the exact root-locked sharp version with npm's cross-platform flags,
// then assert that the artifact carries an ELF addon and libvips.
const sharpVersion = JSON.parse(readFileSync(join(root, 'node_modules', 'sharp', 'package.json'), 'utf8')).version;
const sharpStage = join(root, '.sharp-linux-x64');
rmSync(sharpStage, { recursive: true, force: true });
mkdirSync(sharpStage, { recursive: true });
writeFileSync(
  join(sharpStage, 'package.json'),
  JSON.stringify({ private: true, dependencies: { sharp: sharpVersion } }),
);
console.log(`==> stage sharp ${sharpVersion} for linux-x64/glibc`);
try {
  execSync(
    'npm install --package-lock=false --ignore-scripts --include=optional --no-audit --no-fund',
    {
    cwd: sharpStage,
    stdio: 'inherit',
    env: {
      ...process.env,
      npm_config_os: 'linux',
      npm_config_cpu: 'x64',
      npm_config_libc: 'glibc',
    },
    },
  );
  const stagedModules = join(sharpStage, 'node_modules');
  const addonDir = join(stagedModules, '@img', 'sharp-linux-x64', 'lib');
  const addonName = readdirSync(addonDir).find((name) => /^sharp-linux-x64(?:-[^/\\]+)?\.node$/.test(name));
  if (!addonName) {
    throw new Error(`staged sharp addon is missing: ${addonDir}`);
  }
  const addon = join(addonDir, addonName);
  const libvipsDir = join(stagedModules, '@img', 'sharp-libvips-linux-x64', 'lib');
  const elf = readFileSync(addon).subarray(0, 4);
  if (!elf.equals(Buffer.from([0x7f, 0x45, 0x4c, 0x46]))) {
    throw new Error(`staged sharp addon is not Linux ELF: ${addon}`);
  }
  if (!readdirSync(libvipsDir).some((name) => name.startsWith('libvips-cpp.so.'))) {
    throw new Error(`staged sharp libvips shared object is missing: ${libvipsDir}`);
  }
  cpSync(stagedModules, join(outDir, 'node_modules'), { recursive: true });
  console.log('==> sharp Linux native runtime verified (ELF addon + libvips)');
} finally {
  rmSync(sharpStage, { recursive: true, force: true });
}

// 3. Static assets.
console.log('==> copy public -> dist-deploy/public');
cpSync(join(root, 'public'), join(outDir, 'public'), { recursive: true });
copyMonaco(join(outDir, 'public'));
buildHandbook(join(outDir, 'public', 'handbook', 'book.json'));

// Size report + persist metafile (repo root, gitignored) for `esbuild --analyze`.
const outBytes = Object.entries(result.metafile.outputs)
  .filter(([f]) => f.endsWith('index.js'))
  .reduce((a, [, o]) => a + o.bytes, 0);
writeFileSync(join(root, '.bundle-meta.json'), JSON.stringify(result.metafile));
console.log(`==> bundled index.js = ${(outBytes / 1024 / 1024).toFixed(2)} MB`);
if (externalizedMissing.size > 0) {
  console.log(
    `==> externalized ${externalizedMissing.size} missing optional module(s): ${[...externalizedMissing].join(', ')}`,
  );
}
console.log('==> done: dist-deploy/ (index.js + public + Linux sharp runtime)');

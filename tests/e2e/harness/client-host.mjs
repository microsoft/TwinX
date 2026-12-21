// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { availablePort, productUrl } from './env.mjs';

let handle;
let starting;
let stopping = false;

process.on('message', async (message) => {
  if (!message || typeof message !== 'object') return;
  try {
    if (message.stop) {
      stopping = true;
      const current = handle ?? (await starting);
      if (current) await current.close();
      process.exit(0);
    }
    if (starting || stopping) throw new Error('Client host already started.');

    const { startServer } = await import(productUrl('twin-main', 'dist/server.js'));
    const { resolveConfigPaths } = await import(productUrl('twin-main', 'dist/config.js'));
    const { configureLogDir } = await import(productUrl('twin-main', 'dist/log.js'));

    const paths = resolveConfigPaths(message.data);
    configureLogDir(paths.logsDir);
    const port = message.port ?? (await availablePort());
    const { token, ownerOid, ownerUpn } = message;

    starting = startServer({
      port,
      paths,
      ...(token
        ? {
            tokenSourceFactory: () => ({
              getToken: async () => ({
                accessToken: token,
                expiresAt: Date.now() + 3_600_000,
                oid: ownerOid,
                upn: ownerUpn,
              }),
              ensureToken: async () => ({
                accessToken: token,
                expiresAt: Date.now() + 3_600_000,
                oid: ownerOid,
                upn: ownerUpn,
              }),
              clearCache: async () => {},
            }),
          }
        : {}),
    });

    handle = await starting;
    process.send?.({ ready: true, port: handle.port ?? port });
  } catch (error) {
    process.send?.({ error: error instanceof Error ? error.stack ?? error.message : String(error) });
    process.exit(1);
  }
});

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { existsSync } from 'node:fs';
import type { Express } from 'express';
import { rateLimit } from 'express-rate-limit';

export interface BotIconRouteState {
  cfg: unknown | null;
  botIconPath: string;
}

export function registerBotIconRoute(app: Express, state: BotIconRouteState): void {
  const botIconRateLimit = rateLimit({ windowMs: 60_000, limit: 1200, standardHeaders: true, legacyHeaders: false });
  app.get('/api/bot-icon', botIconRateLimit, (_req, res) => {
    if (!state.cfg || !existsSync(state.botIconPath)) {
      res.sendStatus(404);
      return;
    }
    res.set({
      'Cache-Control': 'no-cache',
      'Content-Type': 'image/png',
      'X-Content-Type-Options': 'nosniff',
    });
    res.sendFile(state.botIconPath, { dotfiles: 'allow' });
  });
}

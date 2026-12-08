import { existsSync } from 'node:fs';
import type { Express } from 'express';

export interface BotIconRouteState {
  cfg: unknown | null;
  botIconPath: string;
}

export function registerBotIconRoute(app: Express, state: BotIconRouteState): void {
  app.get('/api/bot-icon', (_req, res) => {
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

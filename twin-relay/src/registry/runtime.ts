import type { AppConfig } from '../config.js';
import { openAdminSettings } from '../portal/admin-settings.js';
import { BotsRepo } from './bots-repo.js';
import { openRegistryBackend } from './boot.js';
import { openSettings } from './settings.js';
import { createUsersRepo } from './users.js';

/** The same repositories and initialization order serve cloud and local hosts. */
export async function openRelayData(cfg: AppConfig) {
  const backend = await openRegistryBackend(cfg);
  try {
    const repo = new BotsRepo(backend);
    await repo.init();
    const settings = await openSettings(backend, cfg.creatorBootstrap);
    const adminSettings = await openAdminSettings(cfg);
    const users = createUsersRepo(backend);
    await users.init();
    return { backend, repo, settings, adminSettings, users };
  } catch (error) {
    await backend.close();
    throw error;
  }
}

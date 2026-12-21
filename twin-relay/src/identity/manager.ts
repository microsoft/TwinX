// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomInt } from 'node:crypto';
import type { AppConfig } from '../config.js';
import type { AzureOps, UamiRefreshResult } from '../portal/azure-ops.js';
import type { BotRecord, BotsRepo } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import { sanitizeErrorMessage } from '../shared/safe-error.js';
import { providerRequest, providerToken, ProviderRequestError } from './client.js';
import { parseAzureResourceId, SITE_RESOURCE_TYPE, UAMI_RESOURCE_TYPE } from '../shared/azure-resource-id.js';
import { IdentityError, IdentityStore, requireBotId, validateCatalog, type IdentityBinding, type IdentityCatalog, type IdentityProvider } from './store.js';

export type MigrationAction = 'prepare' | 'commit' | 'finish' | 'rollback';
type IdentityBot = Pick<BotRecord, 'botAppId' | 'uamiResourceId' | 'provisioningMode'>;

export class IdentityManager {
  private tail: Promise<unknown> = Promise.resolve();
  private readonly running = new Map<string, Promise<void>>();
  constructor(readonly store: IdentityStore, private readonly cfg: AppConfig, private readonly azure: AzureOps, private readonly repo: BotsRepo) {}

  // ponytail: one management writer per relay. Serialize mutations, not token traffic.
  // Multiple management workers require a durable per-App-Service lease before enabling writes.
  exclusive<T>(work: () => Promise<T>): Promise<T> {
    const next = this.tail.then(work);
    this.tail = next.catch(error => { log.warn('[identity] management operation failed', { error: sanitizeErrorMessage(error) }); });
    return next;
  }

  private provider(catalog: IdentityCatalog, id: string | null, requireEnabled = true): IdentityProvider | null {
    if (id === null) return null;
    const provider = catalog.providers.find(p => p.id === id);
    if (!provider || (requireEnabled && !provider.enabled)) throw new IdentityError(`Provider ${id} unavailable; no local fallback`, 409);
    return provider;
  }

  private newProviderId(catalog: IdentityCatalog): string | null {
    if (catalog.randomProviderIds === undefined) return catalog.defaultProviderId;
    // Validate the entire explicit pool: never silently shrink it or fall back.
    const validated = validateCatalog(catalog, this.cfg);
    return validated.randomProviderIds![randomInt(validated.randomProviderIds!.length)];
  }

  readonly resolve = async (botAppId: string): Promise<IdentityProvider | null> => {
    // Legacy non-GUID fixture bots never have remote managed identities.
    if (!/^[a-f0-9-]{36}$/i.test(botAppId)) return null;
    const binding = await this.store.binding(botAppId);
    if (!binding || binding.value.providerId === null) return null;
    return this.provider((await this.store.catalog()).value, binding.value.providerId, false);
  };

  async snapshot() {
    return { ...await this.store.catalog(true), bindings: await this.store.bindings(), creations: await this.store.creations(), running: [...this.running.keys()], scope: this.store.scope };
  }

  async upsertProvider(provider: unknown, revision: string) {
    const current = await this.store.catalog(true);
    if (!provider || typeof provider !== 'object' || !('id' in provider) || typeof provider.id !== 'string') throw new IdentityError('Provider ID required');
    return this.saveCatalog({
      ...current.value,
      providers: [...current.value.providers.filter(p => p.id !== provider.id), provider],
    }, revision);
  }

  async setDefaultProvider(providerId: string | null, revision: string) {
    return this.saveCatalog({ ...(await this.store.catalog(true)).value, defaultProviderId: providerId }, revision);
  }

  async setRandomProviders(providerIds: unknown, revision: string) {
    const { randomProviderIds: _previous, ...catalog } = (await this.store.catalog(true)).value;
    return this.saveCatalog({ ...catalog, ...(providerIds === null ? {} : { randomProviderIds: providerIds }) }, revision);
  }

  async checkProvider(providerId: string) {
    const provider = this.provider((await this.store.catalog(true)).value, providerId, false);
    if (!provider) throw new IdentityError('Select a remote provider', 400);
    return providerRequest(provider, 'status');
  }

  retireProvider(providerId: string, revision: string) {
    return this.exclusive(async () => {
      const current = await this.store.catalog(true);
      if (current.revision !== revision) throw new IdentityError('Provider catalog changed; reload and retry', 409);
      if (!current.value.providers.some(p => p.id === providerId)) throw new IdentityError('Unknown provider', 404);
      if (current.value.defaultProviderId === providerId) throw new IdentityError('Select a different default before retiring this group', 409);
      if (current.value.randomProviderIds?.includes(providerId)) throw new IdentityError('Remove this group from random selection before retiring it', 409);
      if ((await this.store.creations()).some(c => !c.botAppId && c.providerId === providerId)) {
        throw new IdentityError('Provider has an unfinished identity creation reservation', 409);
      }
      const bindings = await this.store.bindings();
      const related = bindings.filter(b => b.providerId === providerId || b.migration?.source === providerId || b.migration?.target === providerId);
      if (related.some(b => b.providerId === providerId || (b.migration && !['finished', 'rolledBack'].includes(b.migration.phase)))) {
        throw new IdentityError('Provider has assigned bots or unfinished migrations', 409);
      }
      for (const binding of related) {
        const fresh = await this.store.binding(binding.botAppId, true);
        if (!fresh) throw new IdentityError('Binding disappeared during retirement', 409);
        await this.store.saveBinding({ ...fresh.value, migration: undefined }, fresh.revision);
      }
      const result = await this.store.saveCatalog({
        ...current.value, providers: current.value.providers.filter(p => p.id !== providerId),
      }, revision);
      log.info('[identity] provider retired', { providerId, clearedCheckpoints: related.length, azureResourcesDeleted: false });
      return result;
    });
  }

  saveCatalog(input: unknown, revision: string) {
    return this.exclusive(async () => {
      const next = validateCatalog(input, this.cfg);
      const current = await this.store.catalog(true);
      if (current.revision !== revision) throw new IdentityError('Provider catalog changed; reload and retry', 409);
      const bindings = await this.store.bindings();
      const creations = await this.store.creations();
      for (const old of current.value.providers) {
        const replacement = next.providers.find(p => p.id === old.id);
        const inUse = bindings.some(b => b.providerId === old.id || b.migration?.source === old.id || b.migration?.target === old.id) ||
          creations.some(c => !c.botAppId && c.providerId === old.id);
        if (inUse && (!replacement || replacement.resourceId.toLowerCase() !== old.resourceId.toLowerCase())) {
          throw new IdentityError(`Provider ${old.id} is referenced by bots, creation reservations or rollback state; keep its Azure resource ID stable`, 409);
        }
      }
      const saved = await this.store.saveCatalog(next, revision);
      log.info('[identity] catalog saved', { providers: next.providers.map(p => p.id), defaultProviderId: next.defaultProviderId, randomProviderIds: next.randomProviderIds });
      return saved;
    });
  }

  provision(botAppId: string, uamiResourceId: string): Promise<void> {
    return this.exclusive(() => this.provisionLocked(botAppId, uamiResourceId));
  }

  createIdentity(name: string, azureBotName: string) {
    return this.exclusive(async () => {
      const catalog = (await this.store.catalog(true)).value;
      let creation = await this.store.creation(name);
      if (creation && creation.value.azureBotName.toLowerCase() !== azureBotName.toLowerCase()) {
        throw new IdentityError('Identity creation reservation mismatch', 409);
      }
      const bindings = creation?.value.botAppId ? [] : await this.store.bindings();
      if (!creation) {
        const reserved = bindings.filter(b => b.uamiResourceId.toLowerCase().endsWith(`/userassignedidentities/${name.toLowerCase()}`));
        if (reserved.length > 1) throw new IdentityError('Multiple identity reservations use this name; reconcile before retrying', 409);
        const prior = reserved[0];
        let providerId: string | null;
        if (prior) {
          if (prior.azureBotResourceId && !prior.azureBotResourceId.toLowerCase().endsWith(`/botservices/${azureBotName.toLowerCase()}`)) {
            throw new IdentityError('Identity creation reservation mismatch', 409);
          }
          const group = parseAzureResourceId(prior.uamiResourceId, UAMI_RESOURCE_TYPE, this.cfg.azureSubscriptionId).resourceGroup.toLowerCase();
          const original = catalog.providers.find(p => parseAzureResourceId(p.resourceId, SITE_RESOURCE_TYPE).resourceGroup.toLowerCase() === group);
          if (!original && group !== this.cfg.azureResourceGroup.toLowerCase()) throw new IdentityError('Reserved creation group is unavailable; no new selection', 409);
          providerId = original?.id ?? null;
        } else {
          providerId = this.newProviderId(catalog);
          this.provider(catalog, providerId);
        }
        creation = await this.store.saveCreation({ uamiName: name, azureBotName, providerId }, 'new');
      }
      const provider = this.provider(catalog, creation.value.providerId, false);
      const placement = await this.azure.providerPlacement(provider?.resourceId);
      const uami = await this.azure.createUami(name, placement);
      const botResourceId = this.azure.botResourceId(azureBotName, placement.resourceGroup);
      const reservedBotId = creation.value.botAppId ??
        bindings.find(b => b.uamiResourceId.toLowerCase() === uami.id.toLowerCase())?.botAppId;
      if (reservedBotId && reservedBotId !== uami.clientId) throw new IdentityError('Reserved identity was replaced; reconcile before retrying', 409);
      await this.provisionLocked(uami.clientId, uami.id, catalog, botResourceId, creation.value.providerId);
      if (!creation.value.botAppId) await this.store.saveCreation({ ...creation.value, botAppId: uami.clientId }, creation.revision);
      return uami;
    });
  }

  private async provisionLocked(botAppId: string, uamiResourceId: string, selectedCatalog?: IdentityCatalog, azureBotResourceId?: string, selectedProviderId?: string | null): Promise<void> {
    const catalog = selectedCatalog ?? (await this.store.catalog(true)).value;
    const prior = await this.store.binding(botAppId, true);
    const providerId = prior ? prior.value.providerId : selectedProviderId !== undefined ? selectedProviderId : this.newProviderId(catalog);
    const provider = this.provider(catalog, providerId, !prior && selectedProviderId === undefined);
    // Reserve before ARM work so failures/restarts never silently pick a new default.
    if (!prior) await this.store.saveBinding({
      botAppId, uamiResourceId, providerId, updatedAt: '', azureBotResourceId,
      ...(azureBotResourceId ? { resourceGroup: parseAzureResourceId(uamiResourceId, UAMI_RESOURCE_TYPE).resourceGroup } : {}),
    }, 'new');
    else if (prior.value.uamiResourceId.toLowerCase() !== uamiResourceId.toLowerCase()) throw new IdentityError('Identity reservation mismatch', 409);
    await this.azure.setIdentityBinding(uamiResourceId, true, provider?.resourceId);
    log.info('[identity] bot identity provisioned', { botAppId, providerId });
  }

  async refresh(botAppId: string): Promise<UamiRefreshResult> {
    const provider = await this.resolve(botAppId);
    if (!provider) return this.azure.refreshUamiActivity(botAppId);
    try {
      const result = await providerRequest(provider, 'activity', botAppId);
      if (!result || typeof result !== 'object' || !('expiresOnTimestamp' in result) ||
          typeof result.expiresOnTimestamp !== 'number' || result.expiresOnTimestamp <= Date.now()) throw new Error('Invalid activity response');
      return { ok: true, clientId: botAppId, expiresOnTimestamp: result.expiresOnTimestamp };
    } catch (error) { return { ok: false, clientId: botAppId, error: sanitizeErrorMessage(error) }; }
  }

  async probe(botAppId: string) {
    requireBotId(botAppId);
    await this.repo.reload();
    const bot = this.repo.getByBotAppId(botAppId);
    if (!bot || !['active', 'disabled'].includes(bot.status)) throw new IdentityError('Bot is not active', 409);
    const provider = await this.resolve(botAppId);
    if (!provider) {
      await this.azure.probeConnectorIdentity(botAppId);
      return { botAppId, providerId: null, ok: true };
    }
    const token = await providerToken(provider, botAppId);
    return { botAppId, providerId: provider.id, ok: true, expiresOnTimestamp: token.expiresOnTimestamp };
  }

  async refreshWithRetry(botAppId: string) {
    let last: UamiRefreshResult = { ok: false, clientId: botAppId, error: 'not attempted' };
    for (let attempts = 1; attempts <= 6; attempts++) {
      last = await this.refresh(botAppId);
      if (last.ok || attempts === 6) return { ...last, attempts };
      await new Promise(resolve => setTimeout(resolve, 7500));
    }
    throw new Error('Unreachable refresh state');
  }

  async waitForConnectorReady(botAppId: string, timeoutMs = 180_000): Promise<void> {
    const deadline = Date.now() + timeoutMs;
    for (let attempt = 1; ; attempt++) {
      const provider = await this.resolve(botAppId);
      if (!provider) { await this.azure.probeConnectorIdentity(botAppId); return; }
      try {
        await providerToken(provider, botAppId);
        log.info('[identity] new bot Connector ready', { botAppId, providerId: provider.id, attempt });
        return;
      } catch (error) {
        if (!(error instanceof ProviderRequestError) || error.status !== 503 || error.code !== 'IDENTITY_NOT_READY') throw error;
        const delayMs = Math.max(1000, error.retryAfterMs);
        if (Date.now() + delayMs > deadline) throw error;
        log.info('[identity] waiting for new identity propagation', { botAppId, providerId: provider.id, attempt, delayMs, requestId: error.requestId });
        await new Promise(resolve => setTimeout(resolve, delayMs));
      }
    }
  }

  deprovision(bot: BotRecord, work: () => Promise<void>): Promise<void> {
    return this.exclusive(async () => {
      if (bot.provisioningMode !== 'manual' && !bot.azureBotResourceId) {
        const legacy = parseAzureResourceId(bot.uamiResourceId, UAMI_RESOURCE_TYPE, this.cfg.azureSubscriptionId);
        if (legacy.resourceGroup.toLowerCase() !== this.cfg.azureResourceGroup.toLowerCase()) {
          throw new IdentityError('Legacy cross-RG resource ownership must be resolved before deletion', 409);
        }
      }
      const binding = await this.store.binding(bot.botAppId, true);
      if (bot.provisioningMode !== 'manual') {
        const catalog = (await this.store.catalog(true)).value;
        const ids = new Set<string | null>([binding?.value.providerId ?? null]);
        if (binding?.value.migration) {
          ids.add(binding.value.migration.source);
          ids.add(binding.value.migration.target);
        }
        for (const id of ids) await this.azure.setIdentityBinding(bot.uamiResourceId, false, this.provider(catalog, id, false)?.resourceId);
      }
      // Never delete the UAMI resource while a detachment is unconfirmed.
      await work();
      if (binding) await this.store.saveBinding({ botAppId: bot.botAppId, uamiResourceId: '', providerId: null, updatedAt: '' }, binding.revision);
    });
  }

  private async ready(bot: IdentityBot, provider: IdentityProvider | null): Promise<void> {
    await this.azure.setIdentityBinding(bot.uamiResourceId, true, provider?.resourceId);
    if (provider) await providerToken(provider, bot.botAppId);
    else await this.azure.probeConnectorIdentity(bot.botAppId);
  }

  startMigration(botAppId: string, action: MigrationAction, target: unknown): void {
    requireBotId(botAppId);
    if (this.running.has(botAppId)) throw new IdentityError('Migration already running; read status instead of resubmitting', 409);
    const bot = this.repo.getByBotAppId(botAppId);
    if (!bot || !['active', 'disabled'].includes(bot.status)) throw new IdentityError('Bot is not active', 409);
    if (bot.provisioningMode === 'manual') throw new IdentityError('Manual bot resources must be managed by their owner');
    if (!['prepare', 'commit', 'finish', 'rollback'].includes(action)) throw new IdentityError('Invalid migration action');
    if (action === 'prepare' && target !== null && typeof target !== 'string') throw new IdentityError('prepare requires targetProviderId (null means local)');
    const task = this.exclusive(() => this.migrate(botAppId, action, target))
      .catch(async error => {
        log.error('[identity] migration failed', { botAppId, action, error: sanitizeErrorMessage(error) });
        const binding = await this.store.binding(botAppId, true);
        if (binding) await this.store.saveBinding({ ...binding.value, lastError: sanitizeErrorMessage(error) }, binding.revision);
      })
      .finally(() => { this.running.delete(botAppId); });
    this.running.set(botAppId, task);
    // Persistence failure must be visible, not an unhandled background rejection.
    void task.catch(error => log.error('[identity] migration status write failed', { botAppId, error: sanitizeErrorMessage(error) }));
  }

  private async migrate(botAppId: string, action: MigrationAction, target: unknown): Promise<void> {
    await this.repo.reload();
    const bot = this.repo.getByBotAppId(botAppId);
    if (!bot || !['active', 'disabled'].includes(bot.status) || bot.provisioningMode === 'manual') throw new IdentityError('Bot lifecycle changed', 409);
    const catalog = (await this.store.catalog(true)).value;
    let row = await this.store.binding(botAppId, true);
    let value: IdentityBinding = row?.value ?? { botAppId, uamiResourceId: bot.uamiResourceId, providerId: null, updatedAt: '' };
    if (!row) row = await this.store.saveBinding(value, 'new');
    const save = async () => {
      row = await this.store.saveBinding({ ...value, lastError: undefined }, row?.revision ?? 'new');
      value = row.value;
      log.info('[identity] migration checkpoint', { botAppId, providerId: value.providerId, migration: value.migration });
    };
    if (action === 'prepare') {
      if (target !== null && typeof target !== 'string') throw new IdentityError('Invalid target');
      if (value.migration && !['finished', 'rolledBack', 'preparing', 'prepared'].includes(value.migration.phase)) throw new IdentityError('Finish or roll back the current migration first', 409);
      if (value.migration && ['preparing', 'prepared'].includes(value.migration.phase) && value.migration.target !== target) throw new IdentityError('Resume or roll back the reserved target first', 409);
      if (value.providerId === target) throw new IdentityError('Bot already uses this provider', 409);
      const provider = this.provider(catalog, target);
      value.migration = { source: value.providerId, target, phase: 'preparing' };
      await save();
      await this.ready(bot, provider);
      value.migration!.phase = 'prepared';
      await save();
      return;
    }
    const migration = value.migration;
    if (!migration) throw new IdentityError('No migration to resume', 409);
    if (action === 'commit') {
      if (migration.phase === 'switched') return;
      if (migration.phase !== 'prepared') throw new IdentityError('Prepare the target before committing', 409);
      await this.ready(bot, this.provider(catalog, migration.target));
      value.providerId = migration.target;
      migration.phase = 'switched';
      await save();
    } else if (action === 'finish') {
      if (migration.phase === 'finished') return;
      if (migration.phase !== 'switched') throw new IdentityError('Commit and observe delivery before finishing', 409);
      await this.ready(bot, this.provider(catalog, migration.target));
      await this.azure.setIdentityBinding(bot.uamiResourceId, false, this.provider(catalog, migration.source, false)?.resourceId);
      migration.phase = 'finished';
      await save();
    } else {
      if (migration.phase === 'rolledBack') return;
      await this.ready(bot, this.provider(catalog, migration.source, false));
      value.providerId = migration.source;
      migration.phase = 'rollbackCleanup';
      await save();
      await this.azure.setIdentityBinding(bot.uamiResourceId, false, this.provider(catalog, migration.target, false)?.resourceId);
      value.migration!.phase = 'rolledBack';
      await save();
    }
  }
}

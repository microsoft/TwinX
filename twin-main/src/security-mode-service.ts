// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { WORKIQ_MCP_ID } from './agent/builtin-mcp.js';
import { applyMainOverrides, loadMainAgent } from './agent-files/index.js';
import type { ExternalToolMode, ExternalToolPolicy } from './agent/external-tool-gate.js';
import type { MessageCheckConfig, MessageChecks } from './agent/message-checks.js';
import {
  probeSandboxHostReadiness,
  type SandboxHostProbeClient,
  type SandboxHostReadiness,
  type SandboxOverride,
} from './agent/sandbox.js';
import {
  patchLocalOverridesSandbox,
  patchLocalOverridesWorkiqDefault,
  type ConfigPaths,
} from './config.js';
import { getLogger } from './log.js';
import type { ConversationsRepo } from './repo/conversations.js';
import type { MainAgentOverridesRepo } from './repo/main-agent-overrides.js';
import {
  computeSecurityModeStatus,
  isBotSandboxEnabled,
  isSpaceSandboxEnabled,
  isStrictSandboxOverride,
  RECOMMENDED_LIMITED_TOOLS,
  SANDBOX_MODE_OVERRIDE,
  SecurityLockedBySandboxError,
  SecurityModeApplySchema,
  SecurityModeBusyError,
  SecurityModeConsentError,
  type LiveSecurityInputs,
  type SecurityLockCapability,
  type SecurityModeApplyRequest,
  type SecurityModeId,
  type SecurityModeStatus,
} from './security-mode.js';

const log = getLogger('security-mode');

export interface SecurityModeRuntimeHooks {
  hasBusyOrQueuedWorkers: () => boolean;
  runWhileIdle: <T>(action: () => Promise<T>, onBusy: () => Error) => Promise<T>;
  setExternalToolMode: (mode: ExternalToolMode, tools?: string[], enabled?: boolean) => Promise<{ restartedWorkers?: number }>;
  configureMessageChecks: (
    config: MessageCheckConfig,
    acknowledgeCost: boolean,
    options?: { fromSecurityModeDefault?: boolean },
  ) => Promise<void>;
  onSandboxChanged: (sandbox: SandboxOverride | undefined) => void;
  reloadIdleWorkers: () => Promise<{ reloaded: number }>;
  reloadIdleTestChats?: () => Promise<number>;
  disposeCopilotClientOnSandboxFlip?: () => Promise<void>;
}

export interface SecurityModeServiceOptions {
  paths: ConfigPaths;
  conversations: ConversationsRepo;
  mainOverrides: MainAgentOverridesRepo;
  externalToolPolicy: ExternalToolPolicy;
  messageChecks: MessageChecks;
  initialSandbox?: SandboxOverride;
  runtime?: SecurityModeRuntimeHooks;
}

export class SecurityModeService {
  private sandbox: SandboxOverride | undefined;
  private hostReadiness: SandboxHostReadiness = {
    state: 'pending',
    supported: null,
    missingCapabilities: [],
    probedAt: null,
  };
  private runtime?: SecurityModeRuntimeHooks;

  constructor(private readonly opts: SecurityModeServiceOptions) {
    this.sandbox = opts.initialSandbox ? structuredClone(opts.initialSandbox) : undefined;
    this.runtime = opts.runtime;
  }

  setRuntimeHooks(hooks: SecurityModeRuntimeHooks): void {
    this.runtime = hooks;
  }

  getSandboxOverride(): SandboxOverride | undefined {
    return this.sandbox;
  }

  isBotSandboxActive(): boolean {
    return isBotSandboxEnabled(this.sandbox);
  }

  isSpaceSandboxActive(conversationId: string): boolean {
    const scopeId = this.opts.conversations.configScopeId(conversationId);
    return isSpaceSandboxEnabled(this.sandbox, { conversationId, scopeId });
  }

  assertBotCapabilityAllowed(capability: SecurityLockCapability, wantEnabled: boolean): void {
    if (!wantEnabled) return;
    if (this.isBotSandboxActive()) {
      throw new SecurityLockedBySandboxError(capability, 'bot');
    }
  }

  assertSpaceCapabilityAllowed(conversationId: string, capability: SecurityLockCapability, wantEnabled: boolean): void {
    if (!wantEnabled) return;
    if (this.isSpaceSandboxActive(conversationId)) {
      throw new SecurityLockedBySandboxError(capability, this.isBotSandboxActive() ? 'bot' : 'space');
    }
  }

  getHostReadiness(): SandboxHostReadiness {
    return { ...this.hostReadiness, missingCapabilities: [...this.hostReadiness.missingCapabilities] };
  }

  async refreshHostReadiness(client?: SandboxHostProbeClient | null): Promise<SandboxHostReadiness> {
    const probeCfg = this.isBotSandboxActive()
      ? {
          enabled: true,
          sandboxMcpServers: this.sandbox?.sandboxMcpServers ?? true,
          allowBypass: this.sandbox?.allowBypass ?? false,
          userPolicy: this.sandbox?.userPolicy ?? { network: { allowOutbound: false, allowLocalNetwork: false } },
        }
      : undefined;
    this.hostReadiness = await probeSandboxHostReadiness(client ?? null, probeCfg);
    return this.getHostReadiness();
  }

  private readDefaultConfigDiscovery(): boolean {
    const def = loadMainAgent('default');
    const eff = applyMainOverrides(def, this.opts.mainOverrides.getEffective(def.slug));
    return eff.frontmatter.enableConfigDiscovery === true;
  }

  private writeDefaultConfigDiscovery(enabled: boolean): void {
    const current = this.opts.mainOverrides.getAll('default');
    this.opts.mainOverrides.replaceAll('default', { ...current, enableConfigDiscovery: enabled });
  }

  private buildTargetRaiConfig(
    target: 'off' | 'on' | 'on-retry',
    mcStatus: ReturnType<MessageChecks['status']>,
  ): MessageCheckConfig {
    const base: MessageCheckConfig = target === 'off'
      ? { mode: 'off' }
      : target === 'on'
        ? { mode: 'on', retryRejectedOutput: false }
        : { mode: 'on', retryRejectedOutput: true };
    return {
      ...base,
      ...(mcStatus.reviewerModel !== undefined ? { reviewerModel: mcStatus.reviewerModel } : {}),
      ...(mcStatus.dailyAuditEnabled !== undefined ? { dailyAuditEnabled: mcStatus.dailyAuditEnabled } : {}),
      ...(mcStatus.dailyAuditTime !== undefined ? { dailyAuditTime: mcStatus.dailyAuditTime } : {}),
      ...(mcStatus.dailyAuditModel !== undefined ? { dailyAuditModel: mcStatus.dailyAuditModel } : {}),
    };
  }

  private buildLiveInputs(mcStatus = this.opts.messageChecks.status()): LiveSecurityInputs {
    const onTarget = this.buildTargetRaiConfig('on', mcStatus);
    const onRetryTarget = this.buildTargetRaiConfig('on-retry', mcStatus);
    return {
      sandbox: this.sandbox,
      enableConfigDiscovery: this.readDefaultConfigDiscovery(),
      autoEnabledBuiltinMcp: this.opts.conversations.getAutoEnabledBuiltinMcp(),
      externalTools: {
        enabled: this.opts.externalToolPolicy.enabled(),
        config: this.opts.externalToolPolicy.config(),
      },
      aiReplyCheck: {
        mode: mcStatus.mode,
        retryRejectedOutput: mcStatus.retryRejectedOutput,
        hasValidConsent: this.opts.messageChecks.hasValidConsent(true),
        canApplyOnWithoutConsent: this.opts.messageChecks.canApplyWithoutConsent(onTarget),
        canApplyOnRetryWithoutConsent: this.opts.messageChecks.canApplyWithoutConsent(onRetryTarget),
        defaultedFromDogfood: mcStatus.defaultedFromDogfood,
      },
      hostReadiness: this.getHostReadiness(),
      hasBusyOrQueuedWorkers: this.runtime?.hasBusyOrQueuedWorkers() ?? false,
    };
  }

  private readOwner1on1WorkiqPosture(): LiveSecurityInputs['owner1on1Workiq'] {
    const topLevel = this.opts.conversations.listTopLevel();
    const ownerRow = topLevel.find((row) => this.opts.conversations.isOwnerPersonalScope(row.id));
    if (!ownerRow) return 'off';
    if (!ownerRow.enabledBuiltinMcp || !ownerRow.enabledBuiltinMcp.includes(WORKIQ_MCP_ID)) {
      return 'off';
    }
    const savedTools = ownerRow.enabledBuiltinMcpTools?.[WORKIQ_MCP_ID];
    if (savedTools && savedTools.length > 0) {
      return 'on-custom';
    }
    return 'on-full';
  }

  getStatus(): SecurityModeStatus {
    const inputs = this.buildLiveInputs();
    inputs.owner1on1Workiq = this.readOwner1on1WorkiqPosture();
    return computeSecurityModeStatus(inputs);
  }

  /**
   * Initialize a brand-new bot install into the default `Sandbox` baseline
   * using ONLY existing storage formats (`local-overrides.json.sandbox`,
   * `external-tool-policy.json`, `main_agent_overrides`, `messageChecks`).
   * Never called for existing installations.
   */
  async initializeFreshOnboard(): Promise<void> {
    const nextSandbox: SandboxOverride = structuredClone(SANDBOX_MODE_OVERRIDE);
    await patchLocalOverridesSandbox(this.opts.paths, () => nextSandbox);
    await patchLocalOverridesWorkiqDefault(this.opts.paths, false);
    this.sandbox = nextSandbox;
    this.opts.conversations.setAutoEnabledBuiltinMcp([]);
    this.writeDefaultConfigDiscovery(false);
    this.opts.externalToolPolicy.set('none', undefined, true);
    const mcStatus = this.opts.messageChecks.status();
    if (!(mcStatus.mode === 'on' && mcStatus.retryRejectedOutput === true)) {
      await this.opts.messageChecks.configure(
        this.buildTargetRaiConfig('on-retry', mcStatus),
        false,
        false,
        { fromSecurityModeDefault: true },
      );
    }
    this.runtime?.onSandboxChanged(this.sandbox);
    log.info('fresh onboard initialized Sandbox baseline');
  }

  async applyMode(raw: SecurityModeApplyRequest): Promise<{
    ok: true;
    modeId: SecurityModeId | 'custom';
    reloadedWorkers: number;
    status: SecurityModeStatus;
  }> {
    const parsed = SecurityModeApplySchema.parse(raw);

    const run = async () => {
      const before = this.getStatus();
      const mcStatusBefore = this.opts.messageChecks.status();

      let wantSandbox: boolean;
      let wantDiscovery: boolean;
      let wantSharedWorkiq: boolean;
      let wantExtChoice: 'none' | 'limited' | 'all' | 'keep';
      let wantRaiChoice: 'off' | 'on' | 'on-retry' | 'keep';
      let syncWorkiqOnApply: boolean;
      let responseModeId: SecurityModeId | 'custom';

      if ('modeId' in parsed) {
        if (before.matchedModeId === parsed.modeId) {
          return {
            noop: true as const,
            responseModeId: parsed.modeId,
            reloadedWorkers: 0,
          };
        }
        const option = before.modes.find((m) => m.id === parsed.modeId)!;
        if (option.requiresAllUpRiskConsent && parsed.acknowledgeAllUpRisk !== true) {
          throw new SecurityModeConsentError(
            'allUpRisk',
            'Confirm All-Up risk (shell tools & disabled AI reply check in shared spaces) before applying.',
          );
        }
        wantSandbox = parsed.modeId === 'sandbox';
        wantDiscovery = !wantSandbox;
        wantSharedWorkiq = parsed.modeId === 'all-up';
        wantExtChoice = parsed.modeId === 'sandbox'
          ? 'none'
          : parsed.modeId === 'recommended'
            ? 'limited'
            : 'all';
        wantRaiChoice = parsed.modeId === 'all-up' ? 'off' : 'on-retry';
        syncWorkiqOnApply = !wantSandbox;
        responseModeId = parsed.modeId;
      } else {
        const c = parsed.custom;
        if (c.sandbox) {
          if (c.enableConfigDiscovery) throw new SecurityLockedBySandboxError('enableConfigDiscovery', 'bot');
          if (c.sharedWorkiq) throw new SecurityLockedBySandboxError('workiq', 'bot');
        }
        const needsAllToolsRisk = c.externalTools === 'all' && before.currentDraft.externalTools !== 'all';
        if (needsAllToolsRisk && parsed.acknowledgeAllUpRisk !== true) {
          throw new SecurityModeConsentError(
            'allUpRisk',
            'Confirm shell-tool risk for external callers in shared spaces before applying.',
          );
        }
        wantSandbox = c.sandbox;
        wantDiscovery = c.sandbox ? false : c.enableConfigDiscovery;
        wantSharedWorkiq = c.sandbox ? false : c.sharedWorkiq;
        wantExtChoice = c.externalTools;
        wantRaiChoice = c.aiReplyCheck;
        syncWorkiqOnApply = !wantSandbox && wantSharedWorkiq !== this.opts.conversations.getAutoEnabledBuiltinMcp().includes(WORKIQ_MCP_ID);
        responseModeId = 'custom';
      }

      // Snapshot all existing stores for clean rollback on any mid-apply failure.
      const prevSandbox = this.sandbox ? structuredClone(this.sandbox) : undefined;
      const prevAutoMcp = [...this.opts.conversations.getAutoEnabledBuiltinMcp()];
      const prevConversationMcp = this.opts.conversations.snapshotTopLevelBuiltinMcp();
      const prevMainOverrides = { ...this.opts.mainOverrides.getAll('default') };
      const prevMcSnapshot = this.opts.messageChecks.snapshotStored();
      const prevExtEnabled = this.opts.externalToolPolicy.enabled();
      const prevExtConfig = structuredClone(this.opts.externalToolPolicy.config());

      const wantRaiConfig = wantRaiChoice === 'keep'
        ? null
        : this.buildTargetRaiConfig(wantRaiChoice, mcStatusBefore);
      const raiAlreadyMatches = wantRaiConfig === null
        || (mcStatusBefore.mode === wantRaiConfig.mode
          && (wantRaiConfig.mode === 'off'
            || Boolean(mcStatusBefore.retryRejectedOutput) === Boolean(wantRaiConfig.retryRejectedOutput)));

      const prevSandboxEnabled = isBotSandboxEnabled(prevSandbox);
      const preservedConversations = prevSandbox?.conversations && Object.keys(prevSandbox.conversations).length > 0
        ? structuredClone(prevSandbox.conversations)
        : undefined;
      let nextSandbox: SandboxOverride | undefined;
      if ('custom' in parsed && wantSandbox === prevSandboxEnabled) {
        // Custom edit left Sandbox unchanged — preserve full saved Sandbox rules & scoped overrides verbatim.
        nextSandbox = prevSandbox ? structuredClone(prevSandbox) : undefined;
      } else if (wantSandbox) {
        // Named Sandbox preset preserves strict saved overrides (e.g. extra deniedPaths); non-strict overrides
        // enforce strict defaults (failIfUnavailable, default-deny network, sandboxMcpServers, allowBypass=false)
        // while retaining unrelated restrictions such as filesystem rules and per-conversation overrides.
        if (prevSandbox && isStrictSandboxOverride(prevSandbox)) {
          nextSandbox = structuredClone(prevSandbox);
        } else {
          const prevUserPolicy = prevSandboxEnabled && prevSandbox?.userPolicy
            ? structuredClone(prevSandbox.userPolicy)
            : undefined;
          nextSandbox = {
            ...(prevSandboxEnabled && prevSandbox ? structuredClone(prevSandbox) : {}),
            ...structuredClone(SANDBOX_MODE_OVERRIDE),
            userPolicy: {
              ...(prevUserPolicy ?? {}),
              network: { allowOutbound: false, allowLocalNetwork: false },
            },
            ...(preservedConversations ? { conversations: preservedConversations } : {}),
          };
        }
      } else {
        // Explicit enabled: false is required because resolveSandboxPolicy defaults to enabled: true when omitted.
        nextSandbox = {
          enabled: false,
          ...(preservedConversations ? { conversations: preservedConversations } : {}),
        };
      }

      let step = 0;
      let syncedWorkiqRows = false;
      try {
        // 1. local-overrides.json -> sandbox
        await patchLocalOverridesSandbox(this.opts.paths, () => nextSandbox);
        this.sandbox = nextSandbox;
        step = 1;

        // 2. local-overrides.json -> autoEnabledBuiltinMcp + existing conversation WorkIQ sync (inside rollback boundary)
        const savedMcp = await patchLocalOverridesWorkiqDefault(this.opts.paths, wantSharedWorkiq);
        this.opts.conversations.setAutoEnabledBuiltinMcp(savedMcp);
        step = 2;
        if (syncWorkiqOnApply) {
          this.opts.conversations.syncGlobalWorkiq(wantSharedWorkiq ? 'shared-on' : 'shared-off');
          syncedWorkiqRows = true;
        }

        // 3. main_agent_overrides -> enableConfigDiscovery
        this.writeDefaultConfigDiscovery(wantDiscovery);
        step = 3;

        // 4. local-overrides.json -> messageChecks (preserve inherited default state & unrelated metadata when unchanged)
        const shouldConfigureRai = wantRaiConfig !== null && !raiAlreadyMatches;
        if (shouldConfigureRai && wantRaiConfig) {
          const explicitAck = parsed.acknowledgeMessageChecksCost === true;
          const useModeDefault = wantRaiConfig.mode === 'on' && !explicitAck;
          if (this.runtime) {
            await this.runtime.configureMessageChecks(
              wantRaiConfig,
              explicitAck,
              useModeDefault ? { fromSecurityModeDefault: true } : undefined,
            );
          } else {
            await this.opts.messageChecks.configure(
              wantRaiConfig,
              explicitAck,
              false,
              useModeDefault ? { fromSecurityModeDefault: true } : undefined,
            );
          }
        }
        step = 4;

        // 5. external-tool-policy.json
        if (wantExtChoice !== 'keep') {
          const wantExtMode: ExternalToolMode = wantExtChoice === 'none'
            ? 'none'
            : wantExtChoice === 'limited'
              ? 'custom'
              : 'all';
          const wantExtTools = wantExtChoice === 'limited' ? [...RECOMMENDED_LIMITED_TOOLS] : undefined;
          if (this.runtime) {
            await this.runtime.setExternalToolMode(wantExtMode, wantExtTools, true);
          } else {
            this.opts.externalToolPolicy.set(wantExtMode, wantExtTools, true);
          }
        }
        step = 5;
      } catch (err) {
        const rollbackErrors: string[] = [];
        const recordRollback = (label: string, rbErr: unknown) => {
          rollbackErrors.push(`${label}: ${rbErr instanceof Error ? rbErr.message : String(rbErr)}`);
        };

        if (step >= 4) {
          try { await this.opts.messageChecks.restoreStored(prevMcSnapshot); } catch (e) { recordRollback('messageChecks', e); }
        }
        if (step >= 3) {
          try { this.opts.mainOverrides.replaceAll('default', prevMainOverrides); } catch (e) { recordRollback('mainOverrides', e); }
        }
        if (syncedWorkiqRows) {
          try { this.opts.conversations.restoreTopLevelBuiltinMcp(prevConversationMcp); } catch (e) { recordRollback('conversations.workiq', e); }
        }
        if (step >= 2) {
          try {
            const restoredMcp = await patchLocalOverridesWorkiqDefault(this.opts.paths, prevAutoMcp.includes('workiq'));
            this.opts.conversations.setAutoEnabledBuiltinMcp(restoredMcp);
          } catch (e) { recordRollback('autoEnabledBuiltinMcp', e); }
        }
        if (step >= 1) {
          try {
            await patchLocalOverridesSandbox(this.opts.paths, () => prevSandbox);
            this.sandbox = prevSandbox;
          } catch (e) { recordRollback('sandbox', e); }
        }
        try {
          this.opts.externalToolPolicy.set(
            prevExtConfig.mode,
            prevExtConfig.mode === 'custom' ? prevExtConfig.tools : undefined,
            prevExtEnabled,
          );
        } catch (e) { recordRollback('externalToolPolicy', e); }

        this.runtime?.onSandboxChanged(this.sandbox);
        if (rollbackErrors.length > 0) {
          log.error('Security Mode rollback encountered errors', { rollbackErrors });
          throw new Error(
            `${err instanceof Error ? err.message : String(err)} (rollback errors: ${rollbackErrors.join('; ')})`,
            { cause: err },
          );
        }
        throw err;
      }

      this.runtime?.onSandboxChanged(this.sandbox);
      const reloadRes = this.runtime ? await this.runtime.reloadIdleWorkers() : { reloaded: 0 };
      if (this.runtime?.reloadIdleTestChats) {
        await this.runtime.reloadIdleTestChats();
      }
      if (prevSandboxEnabled !== wantSandbox && this.runtime?.disposeCopilotClientOnSandboxFlip) {
        try {
          await this.runtime.disposeCopilotClientOnSandboxFlip();
        } catch (err) {
          log.warn('shared Copilot client dispose after sandbox flip failed', {
            err: err instanceof Error ? err.message : String(err),
          });
        }
      }

      return {
        noop: false as const,
        responseModeId,
        reloadedWorkers: reloadRes.reloaded,
      };
    };

    const applied = this.runtime
      ? await this.runtime.runWhileIdle(run, () => new SecurityModeBusyError())
      : await run();
    const nextStatus = this.getStatus();
    return {
      ok: true as const,
      modeId: applied.noop ? applied.responseModeId : (nextStatus.matchedModeId ?? applied.responseModeId),
      reloadedWorkers: applied.reloadedWorkers,
      status: nextStatus,
    };
  }
}

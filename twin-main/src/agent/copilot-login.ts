import type { CopilotClient, CopilotSession } from '@microsoft/copilot-sdk';
import type { CommandQuickAction } from '../../../protocol/relay.js';
import type { CommandReply } from '../teams-commands.js';
import { getLogger } from '../log.js';
import { buildConfirmationQuickActions } from './command-cards.js';

const llog = getLogger('copilot-login');

export type LoginCommand =
  | { action: 'list' }
  | { action: 'login'; kind: 'gitHub'; host: 'https://github.com' }
  | { action: 'login'; kind: 'gitHubEnterpriseCloud'; host: string }
  | { action: 'switch'; target: string }
  | { action: 'logout'; confirmed: boolean }
  | { action: 'cancel' };

const HOST_PATTERN = /^(?:https:\/\/)?([a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?(?:\.[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?)+)\/?$/i;
const IPV4_PATTERN = /^\d+(?:\.\d+){3}$/;
const TARGET_PATTERN = /^[^\s\x00-\x1f\x7f]{1,128}$/;

/** Parse `/login` arguments. Accepts only explicit, structured subcommands. */
export function parseLoginCommand(raw: string): LoginCommand | null {
  const input = raw.trim().replace(/\s+/g, ' ');
  if (!input) return { action: 'list' };
  const lower = input.toLowerCase();
  if (lower === 'status' || lower === 'list') return { action: 'list' };
  if (lower === 'github' || lower === 'github.com' || lower === 'https://github.com' || lower === 'https://github.com/') {
    return { action: 'login', kind: 'gitHub', host: 'https://github.com' };
  }
  if (lower === 'cancel') return { action: 'cancel' };
  if (lower === 'logout') return { action: 'logout', confirmed: false };
  if (lower === 'logout confirm') return { action: 'logout', confirmed: true };
  if (lower.startsWith('switch ')) {
    const target = input.slice(7).trim();
    if (!target || !TARGET_PATTERN.test(target)) return null;
    return { action: 'switch', target };
  }
  const hostMatch = HOST_PATTERN.exec(input);
  if (hostMatch) {
    const hostname = hostMatch[1]!.toLowerCase();
    if (hostname === 'localhost' || hostname.endsWith('.local') || hostname.endsWith('.localhost') || IPV4_PATTERN.test(hostname)) {
      return null;
    }
    return { action: 'login', kind: 'gitHubEnterpriseCloud', host: `https://${hostname}` };
  }
  return null;
}

export interface SdkAccountLike {
  accountId: string;
  host: string;
  login: string;
  label?: string;
  kind: string;
  supportsInference?: boolean;
  authSource?: string;
  health?: string;
  statusMessage?: string;
}

export interface LoginAccountEntry extends SdkAccountLike {
  active: boolean;
  switchable: boolean;
}

export type LoginStepLike =
  | { kind: 'open-url'; url: string }
  | { kind: 'device-code'; userCode: string; verificationUri: string; expiresIn: number; interval: number }
  | { kind: 'plaintext-consent-required' }
  | { kind: 'completed'; account: SdkAccountLike }
  | { kind: 'failed'; reason: string; message: string };

export interface LoginSessionLike {
  disconnect(): Promise<void>;
  rpc: {
    account: {
      getActive(): Promise<SdkAccountLike | null>;
      setActive(params: { accountId: string }): Promise<void>;
      logout(): Promise<void>;
    };
  };
}

export interface LoginClientLike {
  createSession(options: { workingDirectory: string; clientName?: string }): Promise<LoginSessionLike>;
  rpc: {
    account: {
      list(): Promise<SdkAccountLike[]>;
      authenticate: {
        begin(params:
          | { kind: 'gitHub'; method?: 'web' | 'device-code' }
          | { kind: 'gitHubEnterpriseCloud'; host: string; method?: 'web' | 'device-code' }): Promise<{ flowId: string }>;
        advance(params: { flowId: string; allowPlaintext?: boolean }): Promise<LoginStepLike>;
        cancel(params: { flowId: string }): Promise<void>;
      };
    };
  };
}

interface ActiveLoginFlow {
  flowId: string;
  conversationId: string;
  host: string;
  userCode: string;
  verificationUri: string;
  expiresAt: number;
  client: LoginClientLike;
  timer?: ReturnType<typeof setTimeout>;
  canceled: boolean;
}

export interface CopilotLoginCoordinatorOptions {
  getClient: () => Promise<LoginClientLike>;
  workingDirectory: () => string;
  onAuthChanged?: () => void;
  onNotify?: (conversationId: string, text: string) => Promise<void>;
  canNotify?: (conversationId: string) => boolean;
  now?: () => number;
  maxFlowMs?: number;
}

const DEFAULT_MAX_FLOW_MS = 15 * 60_000;
const LIST_CACHE_TTL_MS = 10 * 60_000;

function isSwitchableAccount(account: SdkAccountLike): boolean {
  return account.supportsInference !== false
    && account.health !== 'unavailable'
    && account.health !== 'error';
}

function formatAccountLine(account: LoginAccountEntry, index: number): string {
  const tags: string[] = [];
  if (account.active) tags.push('active');
  else if (account.switchable) tags.push('switchable');
  else if (account.statusMessage) tags.push(account.statusMessage);
  else tags.push('not switchable');
  if (account.authSource) tags.push(`via ${account.authSource}`);
  const title = account.label || `${account.login} (${account.host})`;
  return `${index}. **${title}** (${tags.join(', ')})`;
}

function formatUsageFooter(): string {
  return [
    'Commands (Owner 1:1):',
    '- `/login switch <number|login>` — switch to a signed-in account',
    '- `/login github` — sign in to `github.com` (device code)',
    '- `/login <host.ghe.com>` — sign in to GitHub Enterprise Cloud (device code)',
    '- `/login logout` — sign out the active account',
    '- `/login cancel` — cancel a pending sign-in',
  ].join('\n');
}

export class CopilotLoginCoordinator {
  private activeFlow: ActiveLoginFlow | null = null;
  private startingFlow: { host: string; canceled: boolean } | null = null;
  private listedCache: { at: number; accounts: LoginAccountEntry[] } | null = null;
  private readonly now: () => number;
  private readonly maxFlowMs: number;

  constructor(private readonly opts: CopilotLoginCoordinatorOptions) {
    this.now = opts.now ?? (() => Date.now());
    this.maxFlowMs = opts.maxFlowMs ?? DEFAULT_MAX_FLOW_MS;
  }

  private async openTempSession(client: LoginClientLike): Promise<LoginSessionLike> {
    return client.createSession({
      workingDirectory: this.opts.workingDirectory(),
      clientName: 'twin-main-login',
    });
  }

  private async closeSessionQuietly(session: LoginSessionLike): Promise<void> {
    try {
      await session.disconnect();
    } catch (err) {
      llog.warn('failed to disconnect temporary login session', { err: (err as Error).message });
    }
  }

  private async fetchAccounts(client: LoginClientLike): Promise<LoginAccountEntry[]> {
    const session = await this.openTempSession(client);
    try {
      const [saved, active] = await Promise.all([
        client.rpc.account.list(),
        session.rpc.account.getActive(),
      ]);
      const activeId = active?.accountId;
      let matchedActive = false;
      const entries: LoginAccountEntry[] = saved.map((a) => {
        const isActive = activeId !== undefined && a.accountId === activeId;
        if (isActive) matchedActive = true;
        return {
          ...a,
          ...(isActive && !a.authSource && active?.authSource ? { authSource: active.authSource } : {}),
          active: isActive,
          switchable: isSwitchableAccount(a),
        };
      });
      // `account.list()` omits external credentials (gh CLI, env tokens); surface the
      // active session account so `/login` never falsely reports "Not signed in."
      if (active && !matchedActive) {
        entries.unshift({
          ...active,
          active: true,
          switchable: false,
        });
      }
      return entries;
    } finally {
      await this.closeSessionQuietly(session);
    }
  }

  private async releaseActiveFlow(flow: ActiveLoginFlow, cancelRemote: boolean): Promise<void> {
    if (flow.timer) clearTimeout(flow.timer);
    if (this.activeFlow === flow) this.activeFlow = null;
    if (cancelRemote && !flow.canceled) {
      flow.canceled = true;
      try {
        await flow.client.rpc.account.authenticate.cancel({ flowId: flow.flowId });
      } catch (err) {
        llog.warn('login cancel RPC failed', { flowId: flow.flowId, err: (err as Error).message });
      }
    }
  }

  async shutdown(): Promise<void> {
    if (this.startingFlow) this.startingFlow.canceled = true;
    const flow = this.activeFlow;
    if (flow) await this.releaseActiveFlow(flow, true);
  }

  async execute(conversationId: string, rawInput: string): Promise<CommandReply> {
    const parsed = parseLoginCommand(rawInput);
    if (!parsed) {
      return {
        ok: false,
        markdown: true,
        text: `Unsupported \`/login\` arguments.\n\n${formatUsageFooter()}`,
      };
    }
    switch (parsed.action) {
      case 'list':
        return this.listAccounts();
      case 'cancel':
        return this.cancelPending();
      case 'logout':
        return this.logoutActive(parsed.confirmed);
      case 'switch':
        return this.switchAccount(parsed.target);
      case 'login':
        return this.startDeviceLogin(conversationId, parsed.kind, parsed.host);
    }
  }

  private async listAccounts(): Promise<CommandReply> {
    const client = await this.opts.getClient();
    const accounts = await this.fetchAccounts(client);
    this.listedCache = { at: this.now(), accounts };
    const active = accounts.find(a => a.active);
    const lines: string[] = [];
    if (active) {
      lines.push(`**Copilot active account:** ${active.label || `${active.login} (${active.host})`}`);
    } else {
      lines.push('**Copilot status:** Not signed in.');
    }
    if (accounts.length) {
      lines.push('', ...accounts.map((a, i) => formatAccountLine(a, i + 1)));
    }
    const flow = this.activeFlow;
    const quickActions: CommandQuickAction[] = [];
    accounts.forEach((a) => {
      if (a.active) {
        quickActions.push({ label: `✓ ${a.login}`, group: 'Accounts', disabled: true, style: 'positive' });
      } else if (a.switchable) {
        const host = a.host.replace(/^https?:\/\//i, '').replace(/\/+$/, '');
        quickActions.push({ label: `Switch: ${a.login}`, command: `/login switch ${a.login}@${host}`, group: 'Accounts' });
      }
    });
    if (flow) {
      const remainingMin = Math.max(1, Math.ceil((flow.expiresAt - this.now()) / 60_000));
      lines.push(
        '',
        `**Sign-in in progress (${flow.host}):** Open ${flow.verificationUri} and enter \`${flow.userCode}\` (~${remainingMin}m left). Send \`/login cancel\` to stop.`,
      );
      quickActions.push(
        { label: 'Open verification page', url: flow.verificationUri, style: 'positive', group: 'Pending sign-in' },
        { label: 'Cancel sign-in', command: '/login cancel', group: 'Pending sign-in' },
      );
    } else {
      quickActions.push({ label: 'Sign in GitHub', command: '/login github', group: 'Actions' });
      if (active) {
        quickActions.push({ label: 'Sign out', command: '/login logout', style: 'destructive', group: 'Actions' });
      }
    }
    lines.push('', formatUsageFooter());
    return { ok: true, markdown: true, text: lines.join('\n'), ...(quickActions.length ? { quickActions } : {}) };
  }

  private async cancelPending(): Promise<CommandReply> {
    if (this.startingFlow) {
      const host = this.startingFlow.host;
      this.startingFlow.canceled = true;
      return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${host}\`.` };
    }
    const flow = this.activeFlow;
    if (!flow) {
      return { ok: true, markdown: true, text: 'No Copilot sign-in is currently in progress.' };
    }
    await this.releaseActiveFlow(flow, true);
    return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${flow.host}\`.` };
  }

  private async logoutActive(confirmed: boolean): Promise<CommandReply> {
    const client = await this.opts.getClient();
    const session = await this.openTempSession(client);
    try {
      const account = await session.rpc.account.getActive();
      if (!account) {
        return { ok: false, markdown: true, text: 'No active Copilot CLI account to sign out.' };
      }
      if (!confirmed) {
        const desc = account.label || `${account.login} (${account.host})`;
        return {
          ok: true,
          markdown: true,
          confirmationRequired: true,
          text: `**Send \`/login logout confirm\`**\n\nSigns out the active Copilot CLI account on this machine: **${desc}**.`,
          quickActions: buildConfirmationQuickActions('/login logout confirm', 'Confirm sign out'),
        };
      }
      await session.rpc.account.logout();
      this.listedCache = null;
      this.opts.onAuthChanged?.();
      const remaining = await client.rpc.account.list().catch(() => []);
      const hasMoreUsers = remaining.some(a => a.accountId !== account.accountId && isSwitchableAccount(a));
      const extra = hasMoreUsers
        ? ' Other signed-in accounts remain; send `/login` to view or switch.'
        : ' Send `/login github` or `/login <host.ghe.com>` to sign in again.';
      return {
        ok: true,
        markdown: true,
        text: `Signed out **${account.login}** (${account.host}).${extra}`,
      };
    } finally {
      await this.closeSessionQuietly(session);
    }
  }

  private async switchAccount(target: string): Promise<CommandReply> {
    if (target.toLowerCase().startsWith('pending:')) {
      return {
        ok: false,
        markdown: true,
        text: 'That pending sign-in selection has expired or is no longer active. Run `/login` to see current accounts.',
      };
    }

    const client = await this.opts.getClient();
    const useCache = this.listedCache && (this.now() - this.listedCache.at) <= LIST_CACHE_TTL_MS;
    const accounts = useCache ? this.listedCache!.accounts : await this.fetchAccounts(client);
    this.listedCache = { at: this.now(), accounts };
    if (!accounts.length) {
      return { ok: false, markdown: true, text: 'No signed-in Copilot accounts found. Send `/login github` or `/login <host.ghe.com>` to sign in.' };
    }

    let selected: LoginAccountEntry | undefined;
    if (/^\d+$/.test(target)) {
      const idx = Number.parseInt(target, 10);
      if (idx < 1 || idx > accounts.length) {
        return {
          ok: false,
          markdown: true,
          text: `Account \`${target}\` is out of range (1–${accounts.length}). Send \`/login\` to see the current list.`,
        };
      }
      selected = accounts[idx - 1];
    } else {
      const needle = target.toLowerCase();
      const matches = accounts.filter(a =>
        a.login.toLowerCase() === needle
        || `${a.login}@${a.host.replace(/^https?:\/\//, '')}`.toLowerCase() === needle,
      );
      if (matches.length === 0) {
        return {
          ok: false,
          markdown: true,
          text: `No Copilot account matches \`${target}\`. Send \`/login\` to see numbered accounts.`,
        };
      }
      if (matches.length > 1) {
        return {
          ok: false,
          markdown: true,
          text: `Multiple accounts match \`${target}\`. Use a number from \`/login\`:\n\n${accounts.map((a, i) => formatAccountLine(a, i + 1)).join('\n')}`,
        };
      }
      selected = matches[0];
    }

    if (!selected!.switchable || !selected!.accountId) {
      const reason = selected!.statusMessage ? ` (${selected!.statusMessage})` : '';
      const localHint = selected!.kind === 'entra' || selected!.kind === 'microsoft365Copilot'
        ? ' Microsoft Entra / M365 accounts require signing in directly on this machine with `twin login`.'
        : '';
      return {
        ok: false,
        markdown: true,
        text: `**${selected!.label || selected!.login}** cannot be selected right now${reason}.${localHint}`,
      };
    }

    if (selected!.active) {
      return {
        ok: true,
        markdown: true,
        text: `Already using **${selected!.label || `${selected!.login} (${selected!.host})`}**.`,
      };
    }

    const session = await this.openTempSession(client);
    try {
      await session.rpc.account.setActive({ accountId: selected!.accountId });
      this.listedCache = null;
      this.opts.onAuthChanged?.();
      return {
        ok: true,
        markdown: true,
        text: `Switched Copilot account to **${selected!.label || `${selected!.login} (${selected!.host})`}**.\n\nNew sessions use this account immediately. Existing open chats can run \`/restart\` or \`/restart-copilot confirm\` to switch immediately.`,
      };
    } finally {
      await this.closeSessionQuietly(session);
    }
  }

  private async startDeviceLogin(
    conversationId: string,
    kind: 'gitHub' | 'gitHubEnterpriseCloud',
    host: string,
  ): Promise<CommandReply> {
    if (this.startingFlow) {
      return {
        ok: false,
        markdown: true,
        text: `A Copilot sign-in for \`${this.startingFlow.host}\` is already starting. Wait a moment or send \`/login cancel\` first.`,
      };
    }
    if (this.activeFlow) {
      const f = this.activeFlow;
      const remainingMin = Math.max(1, Math.ceil((f.expiresAt - this.now()) / 60_000));
      return {
        ok: false,
        markdown: true,
        text: `A Copilot sign-in for \`${f.host}\` is already in progress (~${remainingMin}m left).\n\nOpen **${f.verificationUri}** and enter \`${f.userCode}\`, or send \`/login cancel\` first.`,
      };
    }

    const starting = { host, canceled: false };
    this.startingFlow = starting;
    let client: LoginClientLike | undefined;
    let flowId: string | undefined;
    try {
      client = await this.opts.getClient();
      if (starting.canceled) {
        return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${host}\`.` };
      }
      const begun = await client.rpc.account.authenticate.begin(
        kind === 'gitHubEnterpriseCloud'
          ? { kind, host, method: 'device-code' }
          : { kind, method: 'device-code' },
      );
      flowId = begun.flowId;
      if (starting.canceled) {
        await client.rpc.account.authenticate.cancel({ flowId }).catch(() => {});
        return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${host}\`.` };
      }
      const step = await client.rpc.account.authenticate.advance({ flowId });
      if (starting.canceled) {
        await client.rpc.account.authenticate.cancel({ flowId }).catch(() => {});
        return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${host}\`.` };
      }
      if (step.kind !== 'device-code' || !step.userCode || !step.verificationUri) {
        const detail = step.kind === 'failed' ? step.message : step.kind;
        await client.rpc.account.authenticate.cancel({ flowId }).catch(() => {});
        return {
          ok: false,
          markdown: true,
          text: `Could not start device-code sign-in for \`${host}\`: ${detail}. Run \`twin login\` on this machine instead.`,
        };
      }

      const ttlMs = Math.min(
        Math.max(30_000, (step.expiresIn ?? 900) * 1000),
        this.maxFlowMs,
      );
      const flow: ActiveLoginFlow = {
        flowId,
        conversationId,
        host,
        userCode: step.userCode,
        verificationUri: step.verificationUri,
        expiresAt: this.now() + ttlMs,
        client,
        canceled: false,
      };
      flow.timer = setTimeout(() => {
        if (this.activeFlow !== flow) return;
        void this.releaseActiveFlow(flow, true).then(() =>
          this.notify(conversationId, `Copilot sign-in for \`${host}\` expired. Send \`/login ${kind === 'gitHub' ? 'github' : host}\` to try again.`),
        );
      }, ttlMs);
      flow.timer.unref?.();
      this.activeFlow = flow;
      void this.awaitDeviceAuthorization(flow);

      const minutes = Math.max(1, Math.round(ttlMs / 60_000));
      const notifyNote = this.opts.canNotify?.(conversationId) === false
        ? 'After authorizing in your browser, send `/login` or a normal message to confirm.'
        : 'I will notify you here once authorization completes.';
      return {
        ok: true,
        markdown: true,
        text: [
          `**Sign in to Copilot (${host})**`,
          '',
          `1. Open ${step.verificationUri}`,
          `2. Enter one-time code: \`${step.userCode}\``,
          '',
          `Expires in ~${minutes} min. ${notifyNote} Send \`/login cancel\` to stop.`,
        ].join('\n'),
        quickActions: [
          { label: 'Open verification page', url: step.verificationUri, style: 'positive', group: 'Sign-in' },
          { label: 'Cancel sign-in', command: '/login cancel', group: 'Sign-in' },
        ],
      };
    } catch (err) {
      if (flowId && client) {
        await client.rpc.account.authenticate.cancel({ flowId }).catch(() => {});
      }
      return {
        ok: false,
        markdown: true,
        text: `Failed to start Copilot sign-in for \`${host}\`: ${(err as Error).message}`,
      };
    } finally {
      if (this.startingFlow === starting) this.startingFlow = null;
    }
  }

  private async awaitDeviceAuthorization(flow: ActiveLoginFlow): Promise<void> {
    try {
      const step = await flow.client.rpc.account.authenticate.advance({ flowId: flow.flowId });
      if (flow.canceled || this.activeFlow !== flow) return;

      if (step.kind === 'completed') {
        const rawLogin = step.account.login?.trim();
        const who = rawLogin || 'authenticated user';
        const where = step.account.host || flow.host;
        if (flow.timer) clearTimeout(flow.timer);
        this.listedCache = null;
        // SDK 2.0.12 authenticate saves the account without activating it; activate best-effort
        // before releasing activeFlow so a concurrent `/login switch` cannot race on stale cache.
        let activated = false;
        if (step.account.accountId) {
          const session = await this.openTempSession(flow.client).catch(() => null);
          if (session) {
            try {
              await session.rpc.account.setActive({ accountId: step.account.accountId });
              activated = true;
            } catch (err) {
              llog.warn('post-login account activation failed', {
                accountId: step.account.accountId,
                err: (err as Error).message,
              });
            } finally {
              await this.closeSessionQuietly(session);
            }
          }
        }
        await this.releaseActiveFlow(flow, false);
        this.listedCache = null;
        this.opts.onAuthChanged?.();
        const hostSlug = where.replace(/^https?:\/\//i, '').replace(/\/+$/, '');
        const switchCmd = rawLogin && TARGET_PATTERN.test(`${rawLogin}@${hostSlug}`)
          ? `/login switch ${rawLogin}@${hostSlug}`
          : '/login';
        const activationHint = activated
          ? 'New sessions use this account immediately. Existing open chats can run `/restart` or `/restart-copilot confirm` if needed.'
          : `Account was saved; run \`${switchCmd}\` to activate it.`;
        await this.notify(
          flow.conversationId,
          `Copilot sign-in completed: **${who}** (${where}).\n\n${activationHint}`,
        );
        return;
      }

      if (step.kind === 'plaintext-consent-required') {
        await this.releaseActiveFlow(flow, true);
        await this.notify(
          flow.conversationId,
          'Authorization succeeded, but the OS credential store is unavailable on this machine. Run `twin login` directly on this machine to confirm plaintext token storage.',
        );
        return;
      }

      const message = step.kind === 'failed' ? (step.message || step.reason || 'Unknown sign-in error') : `Unexpected login step: ${step.kind}`;
      await this.releaseActiveFlow(flow, step.kind !== 'failed');
      await this.notify(flow.conversationId, `Copilot sign-in failed: ${message}`);
    } catch (err) {
      if (flow.canceled || this.activeFlow !== flow) return;
      await this.releaseActiveFlow(flow, false);
      await this.notify(flow.conversationId, `Copilot sign-in failed: ${(err as Error).message}`);
    }
  }

  private async notify(conversationId: string, text: string): Promise<void> {
    if (!this.opts.onNotify) return;
    try {
      await this.opts.onNotify(conversationId, text);
    } catch (err) {
      llog.warn('failed to deliver Copilot login notification', { conversationId, err: (err as Error).message });
    }
  }
}

export function asLoginClient(client: CopilotClient): LoginClientLike {
  return {
    createSession: (options) => client.createSession(options),
    rpc: client.rpc,
  };
}

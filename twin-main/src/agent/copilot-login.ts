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

export interface LoginAccountEntry {
  accountId?: string;
  host: string;
  login: string;
  label?: string;
  kind: string;
  authSource?: string;
  active: boolean;
  selectionId?: string;
  switchable?: boolean;
  health?: string;
  statusMessage?: string;
}

export interface LoginStepLike {
  kind: string;
  userCode?: string;
  verificationUri?: string;
  expiresIn?: number;
  interval?: number;
  prompt?: string;
  message?: string;
  result?: {
    status: string;
    host?: string;
    login?: string;
    accounts?: Array<{ selectionId: string; host: string; login: string; kind: string }>;
  };
}

export interface LoginSessionLike {
  disconnect(): Promise<void>;
  rpc: {
    accounts: {
      list(params: { refresh?: boolean }): Promise<LoginAccountEntry[]>;
      getActive(): Promise<{ account: LoginAccountEntry | null }>;
      switchActive(params: { selectionId: string }): Promise<unknown>;
      logout(params: { selectionId?: string; accountId?: string }): Promise<{ hasMoreUsers?: boolean } | unknown>;
      login: {
        begin(params: { kind: 'gitHub' | 'gitHubEnterpriseCloud'; method: 'device-code' }): Promise<{ flowId: string; step: LoginStepLike }>;
        advance(params: { flowId: string; input?: string }): Promise<LoginStepLike>;
        cancel(params: { flowId: string }): Promise<unknown>;
      };
    };
  };
}

export interface LoginClientLike {
  createSession(options: { workingDirectory: string; clientName?: string }): Promise<LoginSessionLike>;
}

interface ActiveLoginFlow {
  flowId: string;
  conversationId: string;
  host: string;
  userCode: string;
  verificationUri: string;
  expiresAt: number;
  session: LoginSessionLike;
  timer?: ReturnType<typeof setTimeout>;
  canceled: boolean;
  pendingAccounts?: Array<{ selectionId: string; host: string; login: string; kind: string }>;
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
  private listedCache: { at: number; accounts: LoginAccountEntry[] } | null = null;
  private readonly now: () => number;
  private readonly maxFlowMs: number;

  constructor(private readonly opts: CopilotLoginCoordinatorOptions) {
    this.now = opts.now ?? (() => Date.now());
    this.maxFlowMs = opts.maxFlowMs ?? DEFAULT_MAX_FLOW_MS;
  }

  private async openTempSession(): Promise<LoginSessionLike> {
    const client = await this.opts.getClient();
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

  private async releaseActiveFlow(flow: ActiveLoginFlow, cancelRemote: boolean): Promise<void> {
    if (flow.timer) clearTimeout(flow.timer);
    if (this.activeFlow === flow) this.activeFlow = null;
    if (cancelRemote && !flow.canceled) {
      flow.canceled = true;
      try {
        await flow.session.rpc.accounts.login.cancel({ flowId: flow.flowId });
      } catch (err) {
        llog.warn('login cancel RPC failed', { flowId: flow.flowId, err: (err as Error).message });
      }
    }
    await this.closeSessionQuietly(flow.session);
  }

  async shutdown(): Promise<void> {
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
    const session = await this.openTempSession();
    try {
      const accounts = await session.rpc.accounts.list({ refresh: true });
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
      if (flow?.pendingAccounts?.length) {
        // While a sign-in requires account selection, expose ONLY flow-bound pending choices
        // so saved accounts and pending accounts never collide on ambiguous switch targets.
        lines.push('', '**Pending sign-in:** Select an account using `/login switch <number>` or run `/login cancel`.');
        lines.push(...flow.pendingAccounts.map((a, i) => `${i + 1}. **${a.login}** (${a.host})`));
        flow.pendingAccounts.forEach((a) => {
          quickActions.push({
            label: `Select: ${a.login}`,
            command: `/login switch pending:${flow.flowId}:${a.selectionId}`,
            group: 'Pending sign-in',
            style: 'positive',
          });
        });
        quickActions.push({ label: 'Cancel sign-in', command: '/login cancel', group: 'Pending sign-in' });
      } else {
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
      }
      lines.push('', formatUsageFooter());
      return { ok: true, markdown: true, text: lines.join('\n'), ...(quickActions.length ? { quickActions } : {}) };
    } finally {
      await this.closeSessionQuietly(session);
    }
  }

  private async cancelPending(): Promise<CommandReply> {
    const flow = this.activeFlow;
    if (!flow) {
      return { ok: true, markdown: true, text: 'No Copilot sign-in is currently in progress.' };
    }
    await this.releaseActiveFlow(flow, true);
    return { ok: true, markdown: true, text: `Canceled the pending Copilot sign-in for \`${flow.host}\`.` };
  }

  private async logoutActive(confirmed: boolean): Promise<CommandReply> {
    const session = await this.openTempSession();
    try {
      const { account } = await session.rpc.accounts.getActive();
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
      const res = await session.rpc.accounts.logout({}) as { hasMoreUsers?: boolean } | undefined;
      this.listedCache = null;
      this.opts.onAuthChanged?.();
      const extra = res?.hasMoreUsers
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

  private async completePendingSelection(
    flow: ActiveLoginFlow,
    chosen: { selectionId: string; host: string; login: string; kind: string },
  ): Promise<CommandReply> {
    try {
      const step = await flow.session.rpc.accounts.login.advance({ flowId: flow.flowId, input: chosen.selectionId });
      await this.releaseActiveFlow(flow, false);
      if (step.kind === 'completed' && step.result?.status === 'completed') {
        this.listedCache = null;
        this.opts.onAuthChanged?.();
        return {
          ok: true,
          markdown: true,
          text: `Signed in as **${step.result.login ?? chosen.login}** (${step.result.host ?? chosen.host}).\n\nNew sessions use this account immediately. Existing open chats can run \`/restart\` or \`/restart-copilot confirm\` if needed.`,
        };
      }
      return {
        ok: false,
        markdown: true,
        text: `Could not complete account selection (${step.message ?? step.result?.status ?? step.kind}).`,
      };
    } catch (err) {
      await this.releaseActiveFlow(flow, true);
      return { ok: false, markdown: true, text: `Account selection failed: ${(err as Error).message}` };
    }
  }

  private async switchAccount(target: string): Promise<CommandReply> {
    const flow = this.activeFlow;
    if (target.toLowerCase().startsWith('pending:')) {
      const rest = target.slice('pending:'.length);
      const sep = rest.indexOf(':');
      const flowId = sep > 0 ? rest.slice(0, sep) : '';
      const selectionId = sep > 0 ? rest.slice(sep + 1) : '';
      if (!flow || !flow.pendingAccounts?.length || flow.flowId !== flowId) {
        return {
          ok: false,
          markdown: true,
          text: 'That pending sign-in selection has expired or is no longer active. Run `/login` to see current accounts.',
        };
      }
      const chosen = flow.pendingAccounts.find(a => a.selectionId === selectionId);
      if (!chosen) {
        return {
          ok: false,
          markdown: true,
          text: 'That pending account option is no longer valid for this sign-in. Run `/login` to refresh.',
        };
      }
      return this.completePendingSelection(flow, chosen);
    }

    if (flow?.pendingAccounts?.length) {
      const idx = /^\d+$/.test(target) ? Number.parseInt(target, 10) : -1;
      const needle = target.toLowerCase();
      const chosen = idx >= 1 && idx <= flow.pendingAccounts.length
        ? flow.pendingAccounts[idx - 1]
        : flow.pendingAccounts.find(a =>
          a.login.toLowerCase() === needle
          || `${a.login}@${a.host.replace(/^https?:\/\//i, '').replace(/\/+$/, '')}`.toLowerCase() === needle,
        );
      if (!chosen) {
        return { ok: false, markdown: true, text: `A sign-in account selection is pending. Choose a pending account number between 1 and ${flow.pendingAccounts.length}, or send \`/login cancel\` first.` };
      }
      return this.completePendingSelection(flow, chosen);
    }

    const session = await this.openTempSession();
    try {
      const useCache = this.listedCache && (this.now() - this.listedCache.at) <= LIST_CACHE_TTL_MS;
      const accounts = useCache ? this.listedCache!.accounts : await session.rpc.accounts.list({ refresh: true });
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

      if (!selected!.switchable || !selected!.selectionId) {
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

      await session.rpc.accounts.switchActive({ selectionId: selected!.selectionId });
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
    if (this.activeFlow) {
      const f = this.activeFlow;
      const remainingMin = Math.max(1, Math.ceil((f.expiresAt - this.now()) / 60_000));
      return {
        ok: false,
        markdown: true,
        text: `A Copilot sign-in for \`${f.host}\` is already in progress (~${remainingMin}m left).\n\nOpen **${f.verificationUri}** and enter \`${f.userCode}\`, or send \`/login cancel\` first.`,
      };
    }

    const session = await this.openTempSession();
    let flowId: string | undefined;
    try {
      const begun = await session.rpc.accounts.login.begin({ kind, method: 'device-code' });
      flowId = begun.flowId;
      let step = begun.step;
      if (step.kind === 'input-required') {
        step = await session.rpc.accounts.login.advance({ flowId, input: host });
      }
      if (step.kind !== 'device-code' || !step.userCode || !step.verificationUri) {
        const detail = step.message ?? step.kind;
        await session.rpc.accounts.login.cancel({ flowId }).catch(() => {});
        await this.closeSessionQuietly(session);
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
        session,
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
      if (flowId) {
        await session.rpc.accounts.login.cancel({ flowId }).catch(() => {});
      }
      await this.closeSessionQuietly(session);
      return {
        ok: false,
        markdown: true,
        text: `Failed to start Copilot sign-in for \`${host}\`: ${(err as Error).message}`,
      };
    }
  }

  private async awaitDeviceAuthorization(flow: ActiveLoginFlow): Promise<void> {
    try {
      const step = await flow.session.rpc.accounts.login.advance({ flowId: flow.flowId });
      if (flow.canceled || this.activeFlow !== flow) return;

      if (step.kind === 'completed' && step.result) {
        if (step.result.status === 'completed') {
          this.listedCache = null;
          this.opts.onAuthChanged?.();
          const who = step.result.login ?? 'authenticated user';
          const where = step.result.host ?? flow.host;
          await this.releaseActiveFlow(flow, false);
          await this.notify(
            flow.conversationId,
            `Copilot sign-in completed: **${who}** (${where}).\n\nNew sessions use this account immediately. Existing open chats can run \`/restart\` or \`/restart-copilot confirm\` if needed.`,
          );
          return;
        }
        if (step.result.status === 'needs-account-selection' && step.result.accounts?.length) {
          flow.pendingAccounts = step.result.accounts;
          const choices = step.result.accounts.map((a, i) => `${i + 1}. **${a.login}** (${a.host})`).join('\n');
          await this.notify(
            flow.conversationId,
            `Authorization succeeded. Choose an account with \`/login switch <number>\`:\n\n${choices}`,
          );
          return;
        }
        if (step.result.status === 'needs-plaintext-consent') {
          await this.releaseActiveFlow(flow, true);
          await this.notify(
            flow.conversationId,
            'Authorization succeeded, but the OS credential store is unavailable on this machine. Run `twin login` directly on this machine to confirm plaintext token storage.',
          );
          return;
        }
        await this.releaseActiveFlow(flow, false);
        await this.notify(flow.conversationId, `Copilot sign-in ended with status: ${step.result.status}.`);
        return;
      }

      const message = step.kind === 'error' ? (step.message ?? 'Unknown sign-in error') : `Unexpected login step: ${step.kind}`;
      await this.releaseActiveFlow(flow, false);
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
    createSession: (options) => client.createSession(options) as unknown as Promise<LoginSessionLike>,
  };
}

import { AsyncLocalStorage } from 'node:async_hooks';
import { randomUUID } from 'node:crypto';
import { mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import type { PermissionHandler, SessionHooks, SessionEvent, Tool } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';
import { AAD_OBJECT_ID_PATTERN, BOT_USER_ID_PATTERN, botUserId } from '../repo/global-users.js';
import { isNativeSessionToolOverride, preserveNativeSessionToolOverride,
  LIST_SESSIONS_TOOL_ID, SESSION_MESSAGE_INPUT_SOURCE, SESSION_MESSAGE_TOOL_ID } from './native-session-message.js';
import type { NativeScheduleOrigins } from './native-schedule-origins.js';
import { evaluateSandboxBypassDecision, isExtensionAccessRequest, isManagedHumanApprovalRequired } from './native-permissions.js';

const log = getLogger('external-tool-gate');
const missingOrigin = 'TOOL_ORIGIN_UNAVAILABLE: The original caller could not be verified. Submit a new request.';
const encodeToolPart = (name: string) => encodeURIComponent(name).replace(/[!'()*]/g, char => `%${char.charCodeAt(0).toString(16).toUpperCase()}`);
const toolId = z.string().regex(/^(?:builtin|custom):[A-Za-z0-9_.-]+$|^mcp:[A-Za-z0-9_.%~!-]+\/[A-Za-z0-9_.%~!-]+$/);
export const ExternalToolPolicySchema = z.discriminatedUnion('mode', [
  z.object({ mode: z.literal('all') }).strict(),
  z.object({ mode: z.literal('none') }).strict(),
  z.object({ mode: z.literal('custom'), tools: z.array(toolId).refine(ids => new Set(ids).size === ids.length) }).strict(),
]);
export const ExternalToolSettingsSchema = z.discriminatedUnion('mode', [
  ExternalToolPolicySchema.options[0].extend({ enabled: z.boolean() }),
  ExternalToolPolicySchema.options[1].extend({ enabled: z.boolean() }),
  ExternalToolPolicySchema.options[2].extend({ enabled: z.boolean() }),
]);
export type ExternalToolConfig = z.infer<typeof ExternalToolPolicySchema>;
const identityKey = z.string().refine(id => id === id.toLowerCase()
  && (AAD_OBJECT_ID_PATTERN.test(id) || BOT_USER_ID_PATTERN.test(id)), 'Expected a canonical AAD or bot identity');
const policyStore = z.object({
  enabled: z.boolean().optional(),
  default: ExternalToolPolicySchema,
  identities: z.record(identityKey, ExternalToolPolicySchema),
}).strict();
export type ExternalToolMode = ExternalToolConfig['mode'];
export const ToolCallerSchema = z.object({
  source: z.string().optional(),
  actorAadId: z.string().optional(),
  actorBotId: z.string().optional(),
  executionSource: z.string().optional(),
});
export type ToolCaller = z.infer<typeof ToolCallerSchema>;
export interface ExternalToolChoice { id: string; name: string; description: string; hostBookkeeping?: boolean }

const hostBookkeeping = new WeakSet<object>();
export function hostBookkeepingTool<T>(tool: Tool<T>): Tool<T> {
  hostBookkeeping.add(tool);
  return tool;
}
export function isHostBookkeepingTool<T>(tool: Tool<T>): boolean { return hostBookkeeping.has(tool); }

const syntheticToolSources = new Set(['system', 'schedule', 'twin-subagent']);
export function isPeerCoordinationTool(id: string | undefined): boolean {
  return id === 'custom:peer_network' || id === LIST_SESSIONS_TOOL_ID
    || id === 'builtin:create_session' || id === SESSION_MESSAGE_TOOL_ID;
}

export function toolExecutionSource(caller: ToolCaller | undefined): string | undefined {
  if (!caller?.source) return undefined;
  if (!syntheticToolSources.has(caller.source)) return caller.source;
  const source = caller.executionSource;
  return source && !syntheticToolSources.has(source) ? source : undefined;
}

export function externalToolId(name: string, customNames: ReadonlySet<string>, server?: string, originalName?: string): string {
  return server && originalName ? `mcp:${encodeToolPart(server)}/${encodeToolPart(originalName)}`
    : `${customNames.has(name) ? 'custom' : 'builtin'}:${name}`;
}

export class ExternalToolPolicy {
  constructor(
    private readonly file: string,
    private readonly defaultEnabled: () => boolean = () => true,
  ) { this.config(); }

  config(): ExternalToolConfig { return this.state().default; }

  enabled(): boolean { return this.state().enabled ?? this.defaultEnabled(); }

  allCallersUnrestricted(): boolean {
    const state = this.state();
    return state.default.mode === 'all'
      && Object.values(state.identities).every(policy => policy.mode === 'all');
  }

  samePermissions(left: ToolCaller | undefined, right: ToolCaller | undefined, ownerAadId: string): boolean {
    const state = this.state();
    if (!(state.enabled ?? this.defaultEnabled())) return true;
    const a = this.callerPolicy(left, ownerAadId, state, true);
    const b = this.callerPolicy(right, ownerAadId, state, true);
    if (!a || !b) return false;
    if (a.mode === 'all' || b.mode === 'all') return a.mode === b.mode;
    const first = new Set(a.mode === 'custom' ? a.tools : []);
    const second = b.mode === 'custom' ? b.tools : [];
    return first.size === second.length && second.every(tool => first.has(tool));
  }

  identity(id: string): { override: ExternalToolConfig | null; effective: ExternalToolConfig; inherited: ExternalToolConfig } {
    const state = this.state();
    const override = state.identities[identityKey.parse(id.toLowerCase())] ?? null;
    return { override, effective: override ?? state.default, inherited: state.default };
  }

  setIdentity(id: string, value: ExternalToolConfig | null): void {
    const key = identityKey.parse(id.toLowerCase());
    const state = this.state();
    if (value === null) delete state.identities[key];
    else state.identities[key] = ExternalToolPolicySchema.parse(value);
    this.write(state);
    log.info('identity tool override saved', { userId: key, mode: value?.mode ?? 'inherit' });
  }

  private state(): z.infer<typeof policyStore> {
    try {
      const value = z.union([ExternalToolPolicySchema, policyStore]).parse(JSON.parse(readFileSync(this.file, 'utf8')));
      return 'mode' in value ? { default: value, identities: {} } : value;
    } catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'ENOENT')
        return { default: { mode: 'none' }, identities: {} };
      log.error('tool policy read failed', { error: String(error) });
      throw error;
    }
  }

  set(mode: ExternalToolMode, tools?: string[], enabled?: boolean): void {
    const value = ExternalToolPolicySchema.parse(tools === undefined ? { mode } : { mode, tools });
    const state = this.state();
    this.write({ ...state, default: value, enabled: enabled ?? state.enabled });
  }

  private write(value: z.infer<typeof policyStore>): void {
    const temp = `${this.file}.${randomUUID()}.tmp`;
    mkdirSync(dirname(this.file), { recursive: true });
    writeFileSync(temp, JSON.stringify(value), { flag: 'wx', mode: 0o600 });
    renameSync(temp, this.file);
    log.info('external tool policy saved', { enabled: value.enabled, mode: value.default.mode });
  }

  allows(caller: ToolCaller | undefined, ownerAadId: string, selectedTool?: string): boolean {
    const state = this.state();
    if (!(state.enabled ?? this.defaultEnabled())) return true;
    // Peer coordination still requires an attributed caller and the tool's own scope checks.
    if (isPeerCoordinationTool(selectedTool) && this.callerPolicy(caller, ownerAadId, state, true)) return true;
    const policy = this.callerPolicy(caller, ownerAadId, state);
    return policy?.mode === 'all'
      || policy?.mode === 'custom' && selectedTool !== undefined && policy.tools.includes(selectedTool);
  }

  private callerPolicy(
    caller: ToolCaller | undefined,
    ownerAadId: string,
    state: z.infer<typeof policyStore>,
    requireIdentity = false,
  ): ExternalToolConfig | undefined {
    const unbound = () => !requireIdentity && state.default.mode === 'all'
      && Object.values(state.identities).every(policy => policy.mode === 'all')
      ? state.default : undefined;
    if (!caller?.source) return unbound();
    if (syntheticToolSources.has(caller.source)) {
      const source = toolExecutionSource(caller);
      if (!source) return unbound();
      caller = { ...caller, source };
    }
    if (['teams', 'web-ui', 'test-chat', 'peer-collaboration'].includes(caller.source ?? '')
      && caller.actorAadId?.toLowerCase() === ownerAadId.toLowerCase()) return { mode: 'all' };
    const identitySource = caller.source === 'personal-fork'
      ? caller.actorBotId !== undefined ? 'bot' : 'teams'
      : caller.source;
    const id = identitySource === 'bot'
      ? caller.actorBotId && AAD_OBJECT_ID_PATTERN.test(caller.actorBotId) ? botUserId(caller.actorBotId) : undefined
      : ['teams', 'web-ui', 'test-chat'].includes(identitySource ?? '') && caller.actorAadId
        && AAD_OBJECT_ID_PATTERN.test(caller.actorAadId) ? caller.actorAadId.toLowerCase() : undefined;
    if (requireIdentity && !id) return undefined;
    return id ? state.identities[id] ?? state.default : state.default;
  }
}

/** SDK message acknowledgements bind tool frames to host-provided callers. */
export class ExternalToolGate<T extends ToolCaller> {
  private readonly callers = new Map<string, T>();
  private readonly calls = new Map<string, { input?: string; tool?: string; agentId?: string } | undefined>();
  private readonly derivedCalls = new Map<string, { released: boolean; agentId?: string }>();
  private readonly agents = new Map<string, string | undefined>();
  private readonly waitingForFrames = new Map<string, () => void>();
  private readonly customNames = new Set<string>();
  private readonly hostBookkeepingIds = new Set<string>();
  // null marks an unattributed tool scope, not the absence of a tool scope.
  private readonly context = new AsyncLocalStorage<{
    caller: T | null;
    call?: {
      epoch: number;
      callId: string;
      entry: { input?: string; tool?: string; agentId?: string };
      input: string;
      tool: string;
      agentId?: string;
    };
  }>();
  private readonly pendingBindings = new Set<Promise<void>>();
  private readonly hostInputs = new Set<string>();
  private readonly userInputs = new Set<string>();
  private readonly liveUserInputs = new Set<string>();
  private readonly localBindings = new Map<string, Promise<T | undefined>>();
  private readonly completionCalls = new Map<string, { input?: string; summary?: string }>();
  private readonly completionInputs = new Map<string, string | undefined>();
  private readonly mismatchedOriginEvents = new WeakSet<SessionEvent>();
  private readonly mismatchedOriginEventIds = new Set<string>();
  private activeRunMessageId: string | undefined;
  private hostBindingFailed = false;
  private epoch = 0;
  private ready: Promise<void> = Promise.resolve();
  private restoring?: SessionEvent[];

  constructor(private readonly allowed: (caller: T, tool?: string) => boolean,
    private readonly loadCaller?: (input: string) => T | undefined,
    private readonly saveCaller?: (input: string, caller: T) => void,
    private readonly allCallersUnrestricted?: () => boolean,
    private readonly delegatedCaller?: () => T | undefined,
    private readonly unrestrictedHostCaller?: (caller?: T) => T | null | undefined,
    private readonly nativeSchedules?: NativeScheduleOrigins<T>) {}

  bind(caller: T | undefined, sent: Promise<string>): Promise<void> {
    const original = caller && structuredClone(caller);
    const epoch = this.epoch;
    const binding = sent.then(id => {
      if (epoch !== this.epoch) return;
      this.hostInputs.add(id);
      this.liveUserInputs.delete(id);
      if (original) {
        try { this.saveCaller?.(id, original); }
        catch (error) { log.error('tool origin could not be recorded', { error: String(error) }); throw error; }
        this.callers.set(id, original);
      }
    }, error => {
      if (epoch === this.epoch) this.hostBindingFailed = true;
      log.error('host input was not acknowledged; no tool authority bound', { error: String(error) });
    });
    const pending = binding.then(() => { this.pendingBindings.delete(pending); }, () => {
      this.pendingBindings.delete(pending);
      if (epoch === this.epoch) this.hostBindingFailed = true;
    });
    this.pendingBindings.add(pending);
    return binding;
  }

  async inputCaller(input?: string): Promise<T | undefined> {
    if (!input) return undefined;
    if (this.allCallersUnrestricted?.()) {
      if (this.restoring) return undefined;
      try {
        await this.localBindings.get(input);
        if (this.liveUserInputs.has(input)) await this.waitForHostBinding(input);
        const caller = this.lookupCaller(input);
        return caller?.source ? caller : undefined;
      } catch (error) {
        log.warn('All policy continues without unavailable caller metadata', {
          input, error: error instanceof Error ? error.stack : String(error),
        });
        return undefined;
      }
    }
    try { await this.ready; await this.waitForHostBinding(input); }
    catch (error) {
      if (this.allCallersUnrestricted?.()) return this.inputCaller(input);
      throw error;
    }
    if (this.allCallersUnrestricted?.()) return this.inputCaller(input);
    const known = this.lookupCaller(input);
    if (known) return known;
    await this.localBindings.get(input);
    return this.lookupCaller(input);
  }

  private async waitForHostBinding(input?: string): Promise<void> {
    const epoch = this.epoch;
    while (input && !this.lookupCaller(input) && !this.hostInputs.has(input)
      && this.pendingBindings.size > 0) {
      log.info('waiting for host caller acknowledgement', { input, pendingCount: this.pendingBindings.size });
      await Promise.race([...this.pendingBindings]);
      if (epoch !== this.epoch) throw new Error('TOOL_ORIGIN_UNAVAILABLE: Input belongs to a previous session lifetime.');
    }
  }

  taskCompletionCaller(eventId: string): Promise<T | undefined> {
    return this.inputCaller(this.completionInputs.get(eventId));
  }

  async assistantMessageCaller(event: Extract<SessionEvent, { type: 'assistant.message' }>): Promise<T | undefined> {
    if (!this.allCallersUnrestricted?.()) {
      try { await this.ready; }
      catch (error) {
        if (!this.allCallersUnrestricted?.()) throw error;
      }
    }
    if (this.mismatchedOriginEvents.has(event) || (event.id && this.mismatchedOriginEventIds.has(event.id))) {
      return undefined;
    }
    return this.inputCaller(event.data.originatingMessageId);
  }

  private lookupCaller(input: string): T | undefined {
    let caller = this.callers.get(input);
    if (!caller) {
      const loaded = this.loadCaller?.(input);
      if (loaded) { caller = structuredClone(loaded); this.callers.set(input, caller); }
    }
    if (!caller && !this.hostInputs.has(input) && !this.userInputs.has(input)
      && !this.hostBindingFailed && this.pendingBindings.size === 0) {
      const delegated = this.delegatedCaller?.();
      if (delegated) {
        caller = structuredClone(delegated);
        this.callers.set(input, caller);
        log.info('collaboration input bound', { input, source: caller.source });
      }
    }
    return caller;
  }

  restore(snapshot: Promise<Iterable<SessionEvent> | AsyncIterable<SessionEvent>>): Promise<void> {
    const live: SessionEvent[] = this.restoring = [];
    this.epoch++;
    this.nativeSchedules?.reset();
    this.pendingBindings.clear();
    this.hostInputs.clear();
    this.userInputs.clear();
    this.liveUserInputs.clear();
    this.localBindings.clear();
    this.derivedCalls.clear();
    this.mismatchedOriginEventIds.clear();
    this.activeRunMessageId = undefined;
    this.hostBindingFailed = false;
    this.ready = snapshot.then(async events => {
      this.callers.clear();
      this.calls.clear();
      this.derivedCalls.clear();
      this.agents.clear();
      this.completionCalls.clear();
      this.completionInputs.clear();
      this.mismatchedOriginEventIds.clear();
      this.activeRunMessageId = undefined;
      const replayed = new Set<string>();
      for await (const event of events) if (!event.checkpoint && this.observe(event, true)) replayed.add(event.id);
      this.restoring = undefined;
      for (const event of live) if (!replayed.has(event.id)) this.observe(event);
    });
    return this.ready;
  }

  observe(event: SessionEvent, historical = false): boolean {
    if (this.restoring && !historical) { this.restoring.push(event); return false; }
    this.nativeSchedules?.observe(event);
    if (event.type === 'user.message' && !event.agentId && !event.data.isAutopilotContinuation && event.data.messageId) {
      this.userInputs.add(event.data.messageId);
      if ((event.data.delivery === 'idle' || event.data.delivery === 'queued')
        && !event.data.source?.startsWith('skill-')) {
        this.activeRunMessageId = event.data.messageId;
      }
      // The host label starts an ACK wait; only the exact ACK supplies identity.
      if (!historical && !this.hostInputs.has(event.data.messageId)
        && (!event.data.source || event.data.source === 'user'
          || event.data.source === SESSION_MESSAGE_INPUT_SOURCE)) this.liveUserInputs.add(event.data.messageId);
      if (!historical && this.nativeSchedules && event.data.source?.startsWith('schedule-')
        && !this.localBindings.has(event.data.messageId)) {
        const epoch = this.epoch;
        const input = event.data.messageId;
        const binding = this.nativeSchedules.bindInput(event).then(caller => {
          if (epoch !== this.epoch) throw new Error('Native timer input belongs to a previous session lifetime.');
          if (caller) {
            this.saveCaller?.(input, caller);
            this.callers.set(input, structuredClone(caller));
          }
          return caller;
        });
        this.localBindings.set(input, binding);
        void binding.catch(error => log.error('native timer input binding failed', {
          input, error: error instanceof Error ? error.stack : String(error),
        }));
      }
    }
    if (!event.agentId && ['user.message', 'assistant.turn_start', 'session.idle', 'session.error', 'session.shutdown'].includes(event.type))
      this.completionCalls.clear();
    if (!event.agentId && ['session.idle', 'session.error', 'session.shutdown'].includes(event.type))
      this.activeRunMessageId = undefined;
    if (event.type === 'subagent.started' && event.agentId) {
      const input = this.calls.get(event.data.toolCallId)?.input;
      log.info('native child tool origin linked', { agentId: event.agentId, parentToolCallId: event.data.toolCallId, input });
      this.agents.set(event.agentId, this.agents.has(event.agentId) ? undefined : input);
      const derived = this.derivedCalls.get(event.data.toolCallId);
      if (derived) {
        derived.agentId = event.agentId;
        this.calls.set(event.data.toolCallId, undefined);
        if (derived.released) this.derivedCalls.delete(event.data.toolCallId);
      }
    } else if (event.type === 'subagent.completed' || event.type === 'subagent.failed') {
      if (event.agentId) this.agents.set(event.agentId, undefined);
      const toolCallId = event.data?.toolCallId;
      if (toolCallId && this.derivedCalls.has(toolCallId)) {
        const derived = this.derivedCalls.get(toolCallId);
        this.derivedCalls.delete(toolCallId);
        this.calls.set(toolCallId, undefined);
        if (derived?.agentId) this.agents.set(derived.agentId, undefined);
        this.waitingForFrames.get(toolCallId)?.();
      }
    } else if (event.type === 'assistant.message') {
      let input = event.agentId ? this.agents.get(event.agentId) : event.data.originatingMessageId;
      if (!event.agentId && input && this.activeRunMessageId && input !== this.activeRunMessageId) {
        log.warn('assistant message originatingMessageId disagrees with active run user.message; failing closed', {
          originatingMessageId: input,
          activeRunMessageId: this.activeRunMessageId,
          messageId: event.data.messageId,
          interactionId: event.data.interactionId,
        });
        this.mismatchedOriginEvents.add(event);
        if (event.id) this.mismatchedOriginEventIds.add(event.id);
        input = undefined;
      }
      if (event.data.fusion && !event.data.fusion.commitId) return false;
      if (event.agentId) log.info('native child tool frame', { agentId: event.agentId, input, sdkOrigin: event.data.originatingMessageId });
      for (const call of event.data.toolRequests ?? []) {
        if (this.calls.has(call.toolCallId)) {
          this.completionCalls.delete(call.toolCallId);
          this.derivedCalls.delete(call.toolCallId);
        }
        this.calls.set(call.toolCallId, this.calls.has(call.toolCallId)
          ? undefined : { input, agentId: event.agentId });
      }
    } else if (event.type === 'tool.execution_start') {
      const call = this.calls.get(event.data.toolCallId);
      if (call) {
        const { toolName, mcpServerName, mcpConfigServerName, mcpToolName } = event.data;
        const tool = externalToolId(toolName, this.customNames, mcpConfigServerName ?? mcpServerName, mcpToolName);
        if (call.agentId !== event.agentId || call.tool !== undefined && call.tool !== tool) {
          log.warn('tool execution frame mismatch', { toolCallId: event.data.toolCallId,
            expectedAgent: call.agentId, actualAgent: event.agentId, expectedTool: call.tool, actualTool: tool });
          this.waitingForFrames.get(event.data.toolCallId)?.();
          this.completionCalls.delete(event.data.toolCallId);
          this.derivedCalls.delete(event.data.toolCallId);
          this.calls.set(event.data.toolCallId, undefined); return false;
        }
        call.tool = tool;
        if (call.tool === 'builtin:task_complete' && !event.agentId) {
          const args = event.data.arguments;
          this.completionCalls.set(event.data.toolCallId, {
            input: call.input,
            summary: args && typeof args === 'object' && !Array.isArray(args) && typeof args.summary === 'string'
              ? args.summary : undefined,
          });
        }
      }
      this.waitingForFrames.get(event.data.toolCallId)?.();
    } else if (event.type === 'tool.execution_complete') {
      if (event.data.success === false) this.completionCalls.delete(event.data.toolCallId);
      const derived = this.derivedCalls.get(event.data.toolCallId);
      if (derived?.released) this.derivedCalls.delete(event.data.toolCallId);
      this.calls.set(event.data.toolCallId, undefined); // Retired IDs cannot bind to another input.
    } else if (event.type === 'session.task_complete' && !event.agentId) {
      const matches = [...this.completionCalls].filter(([, call]) => call.summary === event.data.summary);
      const inputs = new Set(matches.map(([, call]) => call.input));
      this.completionInputs.set(event.id, inputs.size === 1 ? [...inputs][0] : undefined);
      for (const [id] of matches) this.completionCalls.delete(id);
    }
    return true;
  }

  caller(): T | null | undefined {
    const store = this.context.getStore();
    return store ? store.caller : undefined;
  }

  /** Register a host-invoked synthetic tool call derived strictly from the
   *  currently executing, verified root tool call (e.g. `custom:twin_diagnose`
   *  -> `builtin:task`). Never accepts an external caller or input. */
  registerDerivedCall(
    callId: string,
    toolName: string,
    parent: { toolCallId: string; expectedTool: string },
  ): (succeeded: boolean) => void {
    if (!callId || this.calls.has(callId)) {
      throw new Error('TOOL_ORIGIN_UNAVAILABLE: Synthetic tool call identity is invalid or already used.');
    }
    const store = this.context.getStore();
    const active = store?.call;
    const parentCall = active ? this.calls.get(active.callId) : undefined;
    const validParent = !!active
      && active.epoch === this.epoch
      && active.callId === parent.toolCallId
      && active.tool === parent.expectedTool
      && active.agentId === undefined
      && !!active.input
      && parentCall !== undefined
      && parentCall === active.entry
      && parentCall.input === active.input
      && parentCall.tool === parent.expectedTool
      && parentCall.agentId === undefined;
    if (!validParent) {
      if (this.allCallersUnrestricted?.()) return () => {};
      log.warn('derived tool call origin unavailable', {
        toolCallId: callId, toolName, parentToolCallId: parent.toolCallId,
        expectedParentTool: parent.expectedTool,
      });
      throw new Error('TOOL_ORIGIN_UNAVAILABLE: The original caller could not be verified. Submit a new request.');
    }
    const caller = this.lookupCaller(active.input);
    if (!caller) {
      if (this.allCallersUnrestricted?.()) return () => {};
      log.warn('derived tool call caller missing', {
        toolCallId: callId, toolName, parentToolCallId: parent.toolCallId, input: active.input,
      });
      throw new Error('TOOL_ORIGIN_UNAVAILABLE: The original caller could not be verified. Submit a new request.');
    }
    const tool = externalToolId(toolName, this.customNames);
    if (!this.allCallersUnrestricted?.() && !this.allowed(caller, tool)) {
      log.warn('derived tool call denied', {
        toolCallId: callId, tool, parentToolCallId: parent.toolCallId, source: caller.source,
      });
      throw new Error('Tool execution is not permitted for this request.');
    }
    const epoch = this.epoch;
    const entry = { input: active.input, tool, agentId: undefined };
    const state: { released: boolean; agentId?: string } = { released: false };
    this.calls.set(callId, entry);
    this.derivedCalls.set(callId, state);
    log.info('derived tool call registered', {
      toolCallId: callId, tool, parentToolCallId: parent.toolCallId,
      input: active.input, source: caller.source,
    });
    return (succeeded: boolean) => {
      if (epoch !== this.epoch) return;
      if (!succeeded) {
        this.derivedCalls.delete(callId);
        if (this.calls.get(callId) === entry) this.calls.set(callId, undefined);
        if (state.agentId !== undefined) this.agents.set(state.agentId, undefined);
        this.waitingForFrames.get(callId)?.();
        return;
      }
      state.released = true;
      if (state.agentId !== undefined) {
        this.derivedCalls.delete(callId);
        if (this.calls.get(callId) === entry) this.calls.set(callId, undefined);
      }
    };
  }

  retireDerivedCalls(): void {
    for (const [callId, state] of this.derivedCalls) {
      if (this.calls.has(callId)) this.calls.set(callId, undefined);
      if (state.agentId !== undefined) this.agents.set(state.agentId, undefined);
      this.waitingForFrames.get(callId)?.();
    }
    this.derivedCalls.clear();
  }

  async originalCaller(callId: string | undefined, toolName: string, agentId?: string): Promise<T | undefined> {
    const epoch = this.epoch;
    const call = callId ? this.calls.get(callId) : undefined;
    if (!callId || !call?.input || call.agentId !== agentId
      || call.tool !== externalToolId(toolName, this.customNames)) return undefined;
    const caller = await this.inputCaller(call.input);
    if (epoch !== this.epoch || this.calls.get(callId) !== call
      || call.agentId !== undefined && this.agents.get(call.agentId) !== call.input) return undefined;
    return caller && structuredClone(caller);
  }

  isHostBookkeepingCall(tool?: string): boolean { return this.hostBookkeepingIds.has(tool ?? ''); }

  private async authorize<R>(
    callId: string | undefined,
    expectedTool: string | undefined,
    execute: (
      caller: T | undefined,
      activeCall?: {
        epoch: number;
        callId: string;
        entry: { input?: string; tool?: string; agentId?: string };
        input: string;
        tool: string;
        agentId?: string;
      },
    ) => R,
  ): Promise<R> {
    const epoch = this.epoch;
    if (this.allCallersUnrestricted?.()) {
      const call = callId ? this.calls.get(callId) : undefined;
      const tool = expectedTool ?? call?.tool;
      const caller = expectedTool === undefined || call?.tool === expectedTool
        ? await this.inputCaller(call?.input) : undefined;
      if (this.allCallersUnrestricted()) {
        const current = epoch === this.epoch && callId !== undefined && call !== undefined
          && this.calls.get(callId) === call && call.tool === tool
          && (call.agentId === undefined || this.agents.get(call.agentId) === call.input);
        const legacyCaller = current && call?.input && this.hostInputs.has(call.input)
          ? this.unrestrictedHostCaller?.(caller) : undefined;
        // Keep active anonymous turns anonymous, but retain the bound caller after idle.
        const executionCaller = current && legacyCaller !== null ? legacyCaller ?? caller : undefined;
        const legacyMatchesOrigin = legacyCaller === undefined
          || (caller !== undefined
            && legacyCaller !== null
            && legacyCaller.source === caller.source
            && legacyCaller.actorAadId === caller.actorAadId
            && legacyCaller.actorBotId === caller.actorBotId);
        const activeCall = current && call?.input && call.tool && executionCaller && legacyMatchesOrigin
          ? { epoch, callId, entry: call, input: call.input, tool: call.tool, agentId: call.agentId }
          : undefined;
        log.info('unrestricted All tool policy passthrough', {
          toolCallId: callId, tool, source: executionCaller?.source ?? 'unattributed',
          callerContext: legacyCaller !== undefined ? 'legacy-host' : 'original-input',
        });
        return execute(executionCaller && structuredClone(executionCaller), activeCall);
      }
    }
    // Startup callbacks may block session creation, which must finish before origin restore.
    if (!callId) {
      log.warn('tool origin unavailable: missing call ID');
      throw new Error(missingOrigin);
    }
    try {
      await this.ready;
      await this.waitForHostBinding(this.calls.get(callId)?.input);
    }
    catch (error) {
      if (this.allCallersUnrestricted?.())
        return epoch === this.epoch ? this.authorize(callId, expectedTool, execute) : execute(undefined);
      throw error;
    }
    if (this.allCallersUnrestricted?.())
      return epoch === this.epoch ? this.authorize(callId, expectedTool, execute) : execute(undefined);
    const call = callId ? this.calls.get(callId) : undefined;
    const tool = call?.tool;
    let caller: T | undefined;
    try {
      if (call?.input) {
        caller = this.lookupCaller(call.input);
        if (!caller && this.localBindings.has(call.input)) {
          await this.localBindings.get(call.input);
          caller = this.lookupCaller(call.input);
        }
      }
    } catch (error) {
      log.error('recorded tool origin read failed', { toolCallId: callId, input: call?.input,
        error: error instanceof Error ? error.stack : String(error) });
      throw error;
    }
    if (this.allCallersUnrestricted?.())
      return epoch === this.epoch ? this.authorize(callId, expectedTool, execute) : execute(undefined);
    if (epoch !== this.epoch || !call?.tool || !caller || this.calls.get(callId) !== call
      || call.tool !== tool || call.agentId !== undefined && this.agents.get(call.agentId) !== call.input) {
      log.warn('tool origin unavailable', { toolCallId: callId, input: call?.input });
      throw new Error(missingOrigin);
    }
    if (expectedTool !== undefined && call.tool !== expectedTool || caller && !this.allowed(caller, call.tool)) {
      log.warn('tool denied', { toolCallId: callId, source: caller?.source });
      throw new Error('Tool execution is not permitted for this request.');
    }
    // Keep the final authorization check and dispatch in one continuation.
    return execute(caller, call.input ? {
      epoch, callId, entry: call, input: call.input, tool: call.tool, agentId: call.agentId,
    } : undefined);
  }

  hooks(): SessionHooks {
    return { onPreToolUse: async input => {
      if (this.allCallersUnrestricted?.()) {
        if (input.toolCallId && this.calls.get(input.toolCallId)?.agentId !== input.agentId) {
          this.derivedCalls.delete(input.toolCallId);
          this.calls.set(input.toolCallId, undefined);
          this.completionCalls.delete(input.toolCallId);
        }
        const call = input.toolCallId && this.calls.get(input.toolCallId);
        if (call && call.tool === 'builtin:manage_schedule' && !input.agentId && !call.agentId) {
          // Universal All never waits for a host ACK or an origin receipt.
          this.nativeSchedules?.begin(input.sessionId, input.toolCallId!, input.toolArgs,
            call.input ? this.lookupCaller(call.input) : undefined);
        }
        return {};
      }
      const id = input.toolCallId;
      if (!id) {
        log.warn('tool pre-use denied: missing call ID', { sessionId: input.sessionId, toolName: input.toolName });
        return { permissionDecision: 'deny', permissionDecisionReason: missingOrigin };
      }
      await this.ready;
      log.info('tool pre-use permission requested', { sessionId: input.sessionId,
        toolCallId: id, toolName: input.toolName, agentId: input.agentId });
      // Native child hooks can precede their forwarded tool frames.
      if (id && (!this.calls.has(id) || this.calls.get(id) && !this.calls.get(id)?.tool)) {
        if (this.waitingForFrames.has(id)) { this.calls.set(id, undefined); this.waitingForFrames.get(id)?.(); }
        else await new Promise<void>(resolve => {
          const release = () => { clearTimeout(timer); this.waitingForFrames.delete(id); resolve(); };
          const timer = setTimeout(() => {
            log.warn('tool frame did not arrive before permission', { toolCallId: id, agentId: input.agentId });
            this.calls.set(id, undefined);
            release();
          }, 5000);
          this.waitingForFrames.set(id, release);
        });
      }
      if (input.toolCallId && this.calls.get(input.toolCallId)?.agentId !== input.agentId) {
        log.warn('tool hook scope mismatch', { toolCallId: input.toolCallId,
          expected: this.calls.get(input.toolCallId)?.agentId, actual: input.agentId, sessionId: input.sessionId });
        this.derivedCalls.delete(input.toolCallId);
        this.calls.set(input.toolCallId, undefined);
        this.completionCalls.delete(input.toolCallId);
      }
      if (id && this.derivedCalls.has(id) && input.toolName !== undefined
        && externalToolId(input.toolName, this.customNames) !== this.calls.get(id)?.tool) {
        log.warn('derived tool hook tool mismatch', {
          toolCallId: id, expectedTool: this.calls.get(id)?.tool, actualToolName: input.toolName,
          sessionId: input.sessionId,
        });
        this.derivedCalls.delete(id);
        this.calls.set(id, undefined);
      }
      try {
        return await this.authorize(id, undefined, caller => {
          // Keep the SDK's resource/managed checks instead of forcing another prompt.
          log.info('tool pre-use authorized', { sessionId: input.sessionId,
            toolCallId: id, source: caller?.source ?? 'unattributed' });
          const call = id ? this.calls.get(id) : undefined;
          if (call?.tool === 'builtin:manage_schedule' && !input.agentId && !call.agentId)
            this.nativeSchedules?.begin(input.sessionId, id!, input.toolArgs, caller);
          return {};
        });
      } catch (error) {
        log.warn('tool pre-use denied', { sessionId: input.sessionId, toolCallId: id,
          error: error instanceof Error ? error.stack : String(error) });
        return { permissionDecision: 'deny', permissionDecisionReason: error instanceof Error ? error.message : String(error) };
      }
    }, ...(this.nativeSchedules ? { onPostToolUse: input => {
      try { this.nativeSchedules?.finish(input); }
      catch (error) {
        log.error('native timer caller record failed', { sessionId: input.sessionId, toolCallId: input.toolCallId,
          error: error instanceof Error ? error.stack : String(error) });
        return { modifiedResult: { ...input.toolResult, resultType: 'failure' as const,
          error: 'NATIVE_TIMER_ORIGIN_UNAVAILABLE',
          textResultForLlm: `The native timer operation returned, but its caller record failed. The timer may exist. Do not retry creation blindly. Inspect or cancel it from a new verified request. ${error instanceof Error ? error.message : String(error)}`,
        } };
      }
      return {};
    } } : {}) };
  }

  permissionHandler(options?: { allowSandboxBypassApproval?: () => boolean }): PermissionHandler {
    return async (request, invocation) => {
      const approve = () => {
        const prompt = invocation?.promptRequest as
          { kind?: string; managedApprovalRequired?: boolean; requestSandboxBypass?: boolean } | undefined;
        const bypassDecision = evaluateSandboxBypassDecision(request, prompt, {
          allowHumanApproval: options?.allowSandboxBypassApproval?.(),
        });
        if (bypassDecision) {
          log.info('tool permission sandbox bypass handled', {
            sessionId: invocation?.sessionId, toolCallId: request.toolCallId, decision: bypassDecision.kind,
          });
          return bypassDecision;
        }
        if (isManagedHumanApprovalRequired(request, prompt)) {
          log.info('tool permission awaits managed human review', {
            sessionId: invocation?.sessionId, toolCallId: request.toolCallId,
          });
          return { kind: 'no-result' as const };
        }
        return { kind: 'approve-once' as const };
      };
      if (this.allCallersUnrestricted?.()) return approve();
      if (isExtensionAccessRequest(request.kind)) {
        log.warn('extension access denied under restricted policy', { sessionId: invocation?.sessionId, kind: request.kind });
        return { kind: 'reject', feedback: `Extension access (${request.kind}) is not permitted under a restricted External Tool Policy.` };
      }
      log.info('tool permission callback received', { sessionId: invocation?.sessionId, toolCallId: request.toolCallId });
      try {
        return await this.authorize(request.toolCallId, undefined, caller => {
          const result = approve();
          if (result.kind === 'approve-once') log.info('tool permission approved', { sessionId: invocation?.sessionId,
            toolCallId: request.toolCallId, source: caller?.source ?? 'unattributed' });
          return result;
        });
      } catch (error) {
        return { kind: 'reject', feedback: error instanceof Error ? error.message : String(error) };
      }
    };
  }

  wrap(tool: Tool): Tool {
    if (!isNativeSessionToolOverride(tool)) this.customNames.add(tool.name);
    const handler = tool.handler;
    const id = externalToolId(tool.name, this.customNames);
    const required = !!handler && isHostBookkeepingTool(tool);
    if (required) this.hostBookkeepingIds.add(id);
    else this.hostBookkeepingIds.delete(id);
    const wrapped: Tool = handler ? { ...tool, handler: (args, invocation) =>
      this.authorize(invocation.toolCallId, id,
        (caller, activeCall) => this.context.run({ caller: caller ?? null, call: activeCall }, () => handler(args, invocation))) } : tool;
    return preserveNativeSessionToolOverride(tool, required ? hostBookkeepingTool(wrapped) : wrapped);
  }

  tools(tools: Tool[]): Tool[] {
    this.customNames.clear();
    this.hostBookkeepingIds.clear();
    return tools.map(tool => this.wrap(tool));
  }
}

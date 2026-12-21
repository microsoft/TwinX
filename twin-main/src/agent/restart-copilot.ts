// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  settleLifecycleOperations,
  type RuntimeRestartLockOptions,
  type SuspendedWorkers,
} from './session-lifecycle.js';

export interface WorkerShutdownOptions {
  /** Allow timed-out session RPCs (abort/disconnect/pending init) during
   *  shared runtime restart where the next step force-stops the CLI process. */
  allowRpcTimeout?: boolean;
  /** Optional per-RPC timeout override (ms) for shutdown abort/disconnect. */
  controlRpcTimeoutMs?: number;
}

interface RestartableWorkers {
  withRuntimeRestart<T>(action: () => Promise<T>, options?: RuntimeRestartLockOptions): Promise<T>;
  suspendWorkersForRestart(options?: WorkerShutdownOptions): Promise<SuspendedWorkers>;
}

export interface CopilotRestartResult {
  convWorkers: number;
  testChatWorkers: number;
  resumedConvWorkers: number;
  resumedTestChatWorkers: number;
  interruptedHeadlessSubagents: number;
}

/** Shared by the owner console and Teams; never stops twin-main or another bot's runtime. */
export async function restartCopilotRuntime(deps: {
  conversations: RestartableWorkers;
  testChats: RestartableWorkers;
  local?: { withSharedRuntimeRestart<T>(action: (interrupted: number) => Promise<T>): Promise<T> };
  stop: () => Promise<void>;
  start: () => Promise<unknown>;
}): Promise<CopilotRestartResult> {
  const run = async (interruptedHeadlessSubagents: number): Promise<CopilotRestartResult> => {
    const conversations = await deps.conversations.suspendWorkersForRestart({ allowRpcTimeout: true });
    const testChats = await deps.testChats.suspendWorkersForRestart({ allowRpcTimeout: true });
    await deps.stop();
    await deps.start();
    let resumedConvWorkers = 0, resumedTestChatWorkers = 0;
    await settleLifecycleOperations([
      conversations.resume().then(count => { resumedConvWorkers = count; }),
      testChats.resume().then(count => { resumedTestChatWorkers = count; }),
    ]);
    return {
      convWorkers: conversations.stopped, testChatWorkers: testChats.stopped,
      resumedConvWorkers, resumedTestChatWorkers, interruptedHeadlessSubagents,
    };
  };
  const lockOptions: RuntimeRestartLockOptions = { preemptTimedOutRestorations: true };
  return deps.conversations.withRuntimeRestart(() =>
    deps.testChats.withRuntimeRestart(() =>
      deps.local ? deps.local.withSharedRuntimeRestart(run) : run(0),
      lockOptions,
    ),
    lockOptions,
  );
}

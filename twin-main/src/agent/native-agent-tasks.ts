// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { CopilotSession } from '@microsoft/copilot-sdk';

export type NativeAgentTask = Extract<
  Awaited<ReturnType<CopilotSession['rpc']['tasks']['list']>>['tasks'][number],
  { type: 'agent' }
>;

/** Lifecycle events describe the initial dispatch; task snapshots also cover follow-up turns. */
export function observeNativeAgentTasks(
  session: CopilotSession,
  onTasks: (tasks: NativeAgentTask[]) => void,
  onError: (error: unknown) => void,
  enabled: () => boolean = () => true,
): () => void {
  if (typeof session.rpc?.tasks?.list !== 'function') return () => {};
  let stopped = false;
  let inFlight = false;
  let dirty = false;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const schedule = () => {
    if (!enabled()) return;
    dirty = true;
    if (stopped || inFlight || timer) return;
    timer = setTimeout(() => {
      timer = undefined;
      if (stopped || !enabled()) return;
      dirty = false;
      inFlight = true;
      void session.rpc.tasks.list().then(({ tasks }) => {
        if (!stopped && !dirty && enabled()) onTasks(tasks.filter((task): task is NativeAgentTask => task.type === 'agent'));
      }).catch((error: unknown) => {
        if (!stopped) onError(error);
      }).finally(() => {
        inFlight = false;
        if (!stopped && dirty) schedule();
      });
    }, 50);
  };
  const unsubscribe = session.on((event) => {
    if (event.type === 'session.background_tasks_changed'
      || (event.type === 'user.message' && event.agentId && event.data.delivery !== 'steering')) schedule();
  });
  schedule();
  return () => {
    stopped = true;
    if (timer) clearTimeout(timer);
    unsubscribe();
  };
}

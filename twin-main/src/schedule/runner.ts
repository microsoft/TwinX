// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local script execution for schedules.
//
// Phase 3 supports script_runner='local' only. The 'subAgent:<id>' runner is
// reserved in the schema but throws here — terminus-side shell-exec endpoint
// doesn't exist yet, see ../../docs/azure-relay-spec.md TODO for future work.

import { spawn } from 'node:child_process';
import { homedir } from 'node:os';
import type { ScheduleRow } from './repo.js';

export interface ScriptResult {
  exitCode: number | null;
  stdout: string;
  stderr: string;
  durationMs: number;
  timedOut: boolean;
  error?: string;
}

export async function runScript(schedule: ScheduleRow): Promise<ScriptResult> {
  if (!schedule.script) {
    throw new Error('runScript called for a schedule without a script body');
  }
  if (schedule.scriptRunner !== 'local') {
    throw new Error(
      `script_runner '${schedule.scriptRunner}' not implemented yet — only 'local' works in phase 3`,
    );
  }

  const shell = schedule.scriptShell || 'pwsh';
  const cwd = schedule.scriptCwd && schedule.scriptCwd.length > 0 ? schedule.scriptCwd : homedir();
  const timeoutMs = schedule.scriptTimeoutMs || 30_000;

  const { command, args } = buildSpawnArgs(shell, schedule.script);

  const startedAt = Date.now();
  return new Promise<ScriptResult>((resolve) => {
    const child = spawn(command, args, {
      cwd,
      env: buildSafeEnv(),
      windowsHide: true,
    });

    let stdout = '';
    let stderr = '';
    let timedOut = false;
    let settled = false;
    let exitCode: number | null = null;
    let killTimer: NodeJS.Timeout | undefined;
    const stdoutLimit = 64 * 1024;
    const stderrLimit = 64 * 1024;

    const finish = (code: number | null, error = timedOut ? 'timed out' : undefined) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      clearTimeout(killTimer);
      resolve({
        exitCode: code,
        stdout: stdout.trim(),
        stderr: stderr.trim(),
        durationMs: Date.now() - startedAt,
        timedOut,
        error,
      });
    };

    const timer = setTimeout(() => {
      timedOut = true;
      try { child.kill('SIGTERM'); } catch { /* ignore */ }
      killTimer = setTimeout(() => {
        try { child.kill('SIGKILL'); } catch { /* ignore */ }
        // Bound pipe draining to the script deadline plus the existing kill grace.
        // Descendants can retain inherited pipes after the shell exits.
        finish(exitCode);
        child.stdin?.destroy();
        child.stdout?.destroy();
        child.stderr?.destroy();
      }, 1000);
      killTimer.unref();
    }, timeoutMs);
    timer.unref();

    child.stdout?.on('data', (buf: Buffer) => {
      if (stdout.length < stdoutLimit) stdout += buf.toString('utf8');
    });
    child.stderr?.on('data', (buf: Buffer) => {
      if (stderr.length < stderrLimit) stderr += buf.toString('utf8');
    });

    child.on('error', (err) => finish(null, err.message));
    child.on('exit', (code) => { exitCode = code; });

    // 'exit' can precede the final stdout/stderr data; 'close' waits for stdio.
    child.on('close', (code) => finish(code));
  });
}

/**
 * Apply the script's stdout (and friends) to a prompt template. Supports:
 *   {{output}}      stdout (or '' when empty)
 *   {{stderr}}      stderr
 *   {{exit_code}}   exit code as string
 *   {{ts}}          ISO timestamp of fire time
 *   {{schedule_name}}
 */
export function renderPromptTemplate(
  template: string,
  schedule: ScheduleRow,
  result: ScriptResult | null,
  firedAt: number,
): string {
  const substitutions: Record<string, string> = {
    output: result?.stdout ?? '',
    stderr: result?.stderr ?? '',
    exit_code: result?.exitCode === null || result === null ? '' : String(result.exitCode),
    ts: new Date(firedAt).toISOString(),
    schedule_name: schedule.displayName ?? schedule.id,
  };
  return template.replace(/\{\{(\w+)\}\}/g, (_match, key: string) =>
    substitutions[key] !== undefined ? substitutions[key] : `{{${key}}}`,
  );
}

function buildSpawnArgs(shell: string, script: string): { command: string; args: string[] } {
  switch (shell) {
    case 'pwsh':
    case 'powershell':
      // -NoProfile keeps startup fast and prevents PS profile side-effects.
      return { command: shell, args: ['-NoProfile', '-NonInteractive', '-Command', script] };
    case 'cmd':
      return { command: 'cmd', args: ['/d', '/c', script] };
    case 'bash':
      return { command: 'bash', args: ['-c', script] };
    case 'sh':
      return { command: 'sh', args: ['-c', script] };
    default:
      // Unknown shell — treat as direct executable.
      return { command: shell, args: ['-c', script] };
  }
}

function buildSafeEnv(): NodeJS.ProcessEnv {
  // Allowlist environment vars passed into scripts so we don't leak tokens.
  const allow = ['PATH', 'PATHEXT', 'HOME', 'USERPROFILE', 'USER', 'USERNAME', 'TEMP', 'TMP', 'SystemRoot', 'COMSPEC'];
  const env: NodeJS.ProcessEnv = {};
  for (const key of allow) {
    const v = process.env[key];
    if (v !== undefined) env[key] = v;
  }
  // Expose anything explicitly prefixed TWIN_ so users can pass arbitrary
  // context via their config.
  for (const [k, v] of Object.entries(process.env)) {
    if (k.startsWith('TWIN_') && v !== undefined) env[k] = v;
  }
  return env;
}

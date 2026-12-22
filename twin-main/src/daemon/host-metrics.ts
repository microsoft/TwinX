// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Zero-dependency host CPU, memory, and disk metrics sampler (Windows / macOS / Linux).
//
// Uses `os.cpus()` tick deltas for cross-platform CPU utilization percentage
// (since `os.loadavg()` always returns [0, 0, 0] on Windows), `os.totalmem()` /
// `os.freemem()` / `os.uptime()`, `fs.statfsSync()` for volume disk usage, and
// optional `process.memoryUsage().rss`.

import { statfsSync } from 'node:fs';
import { cpus, freemem, homedir, loadavg, totalmem, uptime } from 'node:os';
import { parse as parsePath, resolve } from 'node:path';

export interface HostMetricsSnapshot {
  /** Machine-wide CPU utilization (0.0–100.0), null before two ticks have elapsed. */
  cpuPercent: number | null;
  cpuCores: number;
  /** 1-minute POSIX load average (null on Windows). */
  loadAvg1m: number | null;
  memTotalBytes: number;
  memUsedBytes: number;
  memFreeBytes: number;
  memUsedPercent: number;
  /** Short volume label (e.g. 'C:' on Windows or '/' on POSIX), never a full local path. */
  diskLabel: string | null;
  diskTotalBytes: number | null;
  diskUsedBytes: number | null;
  diskFreeBytes: number | null;
  diskUsedPercent: number | null;
  uptimeSec: number;
  processRssBytes: number | null;
  sampledAt: number;
}

interface CpuTickTotals {
  idle: number;
  total: number;
  cores: number;
  at: number;
}

function readCpuTotals(now: number): CpuTickTotals {
  const list = cpus();
  let idle = 0;
  let total = 0;
  for (const cpu of list) {
    const t = cpu.times;
    idle += t.idle;
    total += t.user + t.nice + t.sys + t.idle + t.irq;
  }
  return { idle, total, cores: list.length, at: now };
}

const DISK_CACHE_TTL_MS = 60_000;

export class HostMetricsSampler {
  private prev: CpuTickTotals;
  private lastCpuPercent: number | null = null;
  private cachedDisk: {
    at: number;
    value: {
      diskLabel: string | null;
      diskTotalBytes: number | null;
      diskUsedBytes: number | null;
      diskFreeBytes: number | null;
      diskUsedPercent: number | null;
    };
  } | null = null;
  private timer: ReturnType<typeof setInterval> | null = null;
  private readonly platform: NodeJS.Platform;
  private readonly now: () => number;
  private readonly diskPath: string;

  constructor(opts: { platform?: NodeJS.Platform; now?: () => number; diskPath?: string } = {}) {
    this.platform = opts.platform ?? process.platform;
    this.now = opts.now ?? (() => Date.now());
    this.diskPath = opts.diskPath ? resolve(opts.diskPath) : homedir();
    this.prev = readCpuTotals(this.now());
  }

  private sampleDisk(nowMs: number): {
    diskLabel: string | null;
    diskTotalBytes: number | null;
    diskUsedBytes: number | null;
    diskFreeBytes: number | null;
    diskUsedPercent: number | null;
  } {
    if (this.cachedDisk && (nowMs - this.cachedDisk.at) < DISK_CACHE_TTL_MS) {
      return this.cachedDisk.value;
    }
    const candidates = [this.diskPath, homedir()];
    for (const target of candidates) {
      try {
        const st = statfsSync(target);
        const bsize = Number(st.bsize);
        const blocks = Number(st.blocks);
        const bavail = Number(st.bavail);
        if (!Number.isFinite(bsize) || !Number.isFinite(blocks) || !Number.isFinite(bavail) || bsize <= 0 || blocks <= 0) {
          continue;
        }
        const diskTotalBytes = Math.floor(bsize * blocks);
        const diskFreeBytes = Math.max(0, Math.min(diskTotalBytes, Math.floor(bsize * bavail)));
        const diskUsedBytes = Math.max(0, diskTotalBytes - diskFreeBytes);
        const diskUsedPercent = diskTotalBytes > 0
          ? Math.round((diskUsedBytes / diskTotalBytes) * 1000) / 10
          : 0;
        const root = parsePath(resolve(target)).root;
        const cleanRoot = root.replace(/[\\/]+$/, '');
        const diskLabel = cleanRoot || root || null;
        const value = { diskLabel, diskTotalBytes, diskUsedBytes, diskFreeBytes, diskUsedPercent };
        this.cachedDisk = { at: nowMs, value };
        return value;
      } catch {
        /* try fallback path */
      }
    }
    const empty = { diskLabel: null, diskTotalBytes: null, diskUsedBytes: null, diskFreeBytes: null, diskUsedPercent: null };
    this.cachedDisk = { at: nowMs, value: empty };
    return empty;
  }

  /** Start background sampling so CPU% is already warm on the first IPC/status read. */
  start(intervalMs = 5_000): void {
    if (this.timer) return;
    this.timer = setInterval(() => {
      this.refreshCpuPercent();
    }, Math.max(1_000, intervalMs));
    this.timer.unref?.();
  }

  stop(): void {
    if (this.timer) {
      clearInterval(this.timer);
      this.timer = null;
    }
  }

  private refreshCpuPercent(): { cpuPercent: number | null; cores: number } {
    const nowMs = this.now();
    const cur = readCpuTotals(nowMs);
    const elapsedMs = nowMs - this.prev.at;
    const deltaTotal = cur.total - this.prev.total;
    const deltaIdle = cur.idle - this.prev.idle;
    // Require >= 200ms between tick deltas so rapid back-to-back calls return a stable reading.
    if (elapsedMs >= 200 && deltaTotal > 0) {
      const busyRatio = Math.max(0, Math.min(1, 1 - deltaIdle / deltaTotal));
      this.lastCpuPercent = Math.round(busyRatio * 1000) / 10;
      this.prev = cur;
    }
    return { cpuPercent: this.lastCpuPercent, cores: cur.cores };
  }

  sample(): HostMetricsSnapshot {
    const sampledAt = this.now();
    const { cpuPercent, cores } = this.refreshCpuPercent();
    const memTotalBytes = Math.max(0, Math.floor(totalmem()));
    const memFreeBytes = Math.max(0, Math.min(memTotalBytes, Math.floor(freemem())));
    const memUsedBytes = Math.max(0, memTotalBytes - memFreeBytes);
    const memUsedPercent = memTotalBytes > 0
      ? Math.round((memUsedBytes / memTotalBytes) * 1000) / 10
      : 0;
    const loadAvg1m = this.platform === 'win32'
      ? null
      : Math.round((loadavg()[0] ?? 0) * 100) / 100;
    let processRssBytes: number | null = null;
    try {
      const rss = process.memoryUsage().rss;
      if (Number.isFinite(rss) && rss >= 0) processRssBytes = Math.floor(rss);
    } catch {
      processRssBytes = null;
    }
    const disk = this.sampleDisk(sampledAt);
    return {
      cpuPercent,
      cpuCores: cores,
      loadAvg1m,
      memTotalBytes,
      memUsedBytes,
      memFreeBytes,
      memUsedPercent,
      ...disk,
      uptimeSec: Math.max(0, Math.floor(uptime())),
      processRssBytes,
      sampledAt,
    };
  }
}

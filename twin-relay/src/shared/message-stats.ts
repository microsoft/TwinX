// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { log } from './log.js';

type Transport = 'teams' | 'peer';
type Direction = 'sent' | 'received';
type Counts = Record<Transport, Record<Direction, number>>;
const HOUR_MS = 60 * 60_000;
const hourStart = (now: number): number => Math.floor(now / HOUR_MS) * HOUR_MS;
const iso = (now: number): string => new Date(now).toISOString();
const emptyCounts = (): Counts => ({
  teams: { sent: 0, received: 0 },
  peer: { sent: 0, received: 0 },
});

export class BotMessageStats {
  private readonly startedAt: number;
  private readonly totals = new Map<string, Counts>();
  private readonly hours = new Map<number, Map<string, Counts>>();
  private loggedBefore: number;
  private timer?: NodeJS.Timeout;

  constructor(private readonly now: () => number = () => Date.now()) {
    this.startedAt = this.now();
    this.loggedBefore = hourStart(this.startedAt);
  }

  record(botAppId: string, transport: Transport, direction: Direction): void {
    const hour = hourStart(this.now());
    const total = this.totals.get(botAppId) ?? emptyCounts();
    const bucket = this.hours.get(hour) ?? new Map<string, Counts>();
    const counts = bucket.get(botAppId) ?? emptyCounts();
    total[transport][direction]++;
    counts[transport][direction]++;
    this.totals.set(botAppId, total);
    bucket.set(botAppId, counts);
    this.hours.set(hour, bucket);
  }

  snapshot() {
    const now = this.now();
    const current = hourStart(now);
    const hours = [...this.hours].sort(([a], [b]) => a - b);
    return {
      scope: 'relay-process',
      startedAt: iso(this.startedAt),
      asOf: iso(now),
      timeZone: 'UTC',
      currentHour: { start: iso(current), end: iso(current + HOUR_MS) },
      bots: [...this.totals].sort(([a], [b]) => a.localeCompare(b)).map(([botAppId, total]) => ({
        botAppId,
        cumulative: structuredClone(total),
        currentHour: structuredClone(this.hours.get(current)?.get(botAppId) ?? emptyCounts()),
        hourly: hours.flatMap(([hour, bucket]) => {
          const counts = bucket.get(botAppId);
          return counts ? [{ start: iso(hour), end: iso(hour + HOUR_MS), ...structuredClone(counts) }] : [];
        }),
      })),
    };
  }

  logCompletedHours(): void {
    const current = hourStart(this.now());
    for (const [hour, bucket] of this.hours) {
      if (hour < this.loggedBefore || hour >= current) continue;
      for (const [botAppId, counts] of bucket) {
        log.info('[message-stats] hourly', {
          event: 'relay.messages.hourly', botAppId, hourStart: iso(hour),
          teamsSent: counts.teams.sent, teamsReceived: counts.teams.received,
          peerSent: counts.peer.sent, peerReceived: counts.peer.received,
        });
      }
    }
    this.loggedBefore = Math.max(this.loggedBefore, current);
  }

  start(): void {
    if (this.timer) return;
    this.timer = setTimeout(() => {
      this.timer = undefined;
      this.logCompletedHours();
      this.start();
    }, HOUR_MS - this.now() % HOUR_MS);
    this.timer.unref();
  }

  stop(): void {
    if (this.timer) clearTimeout(this.timer);
    this.timer = undefined;
  }
}

export const messageStats = new BotMessageStats();

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Express, Request, Response, NextFunction } from 'express';

export class UpdateActivity {
  private active = 0;
  private lastActivityAt: number;
  constructor(private readonly now: () => number = Date.now) { this.lastActivityAt = now(); }

  touch(): void { this.lastActivityAt = this.now(); }
  begin(): () => void {
    this.active++;
    this.touch();
    let finished = false;
    return () => {
      if (finished) return;
      finished = true;
      this.active--;
      this.touch();
    };
  }
  isQuiet(externalActivityAt = 0): boolean {
    return this.active === 0 && this.now() - Math.max(this.lastActivityAt, externalActivityAt) >= 30_000;
  }
}

const readOnlyMethods = new Set(['GET', 'HEAD', 'OPTIONS']);

/** Express socket completion and asynchronous handler completion are different
 * boundaries. Keep the returned operation alive even after its caller disconnects. */
export function trackUpdateActivity(app: Express, activity: UpdateActivity): void {
  const wrap = (handler: unknown): unknown => {
    if (Array.isArray(handler)) return handler.map(wrap);
    if (typeof handler !== 'function') return handler;
    const invoke = (receiver: unknown, args: unknown[], req: Request): unknown => {
      if (readOnlyMethods.has(req.method)) return Reflect.apply(handler, receiver, args);
      const finish = activity.begin();
      try {
        const result: unknown = Reflect.apply(handler, receiver, args);
        return Promise.resolve(result).finally(finish);
      } catch (error) { finish(); throw error; }
    };
    if (handler.length === 4) {
      return function (this: unknown, error: unknown, req: Request, res: Response, next: NextFunction) {
        return invoke(this, [error, req, res, next], req);
      };
    }
    return function (this: unknown, req: Request, res: Response, next: NextFunction) {
      return invoke(this, [req, res, next], req);
    };
  };
  for (const method of ['use', 'all', 'post', 'put', 'patch', 'delete'] as const) {
    app[method] = new Proxy(app[method], {
      apply(target, receiver, args: unknown[]) { return Reflect.apply(target, receiver, args.map(wrap)); },
    });
  }
}

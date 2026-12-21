// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Users repository — tracks every AAD principal who has signed in to the
// portal. Powers the admin "All users" table and lets admins promote anyone
// who's signed in once.
//
// One row per `oid`. We upsert on every successful sign-in: incrementing
// signInCount, updating lastSeen and (in case the user's UPN/display name
// changed) replacing those fields.
//
// Reads are sync via the in-memory cache; writes are async to await the
// backend.

import { log } from '../shared/log.js';
import type { RegistryBackend, UserRow } from './backend.js';

export type { UserRow } from './backend.js';

export interface UsersRepo {
  init(): Promise<void>;
  listAll(): UserRow[];
  get(oid: string): UserRow | null;
  upsertSignIn(input: { oid: string; upn: string; name: string }): Promise<UserRow>;
}

export function createUsersRepo(backend: RegistryBackend): UsersRepo {
  let users: UserRow[] = [];

  return {
    async init(): Promise<void> {
      users = await backend.loadUsers();
      log.info('[users-repo] loaded', { count: users.length, backend: backend.describe() });
    },

    listAll(): UserRow[] {
      return users
        .slice()
        .sort((a, b) => b.lastSeen - a.lastSeen);
    },

    get(oid: string): UserRow | null {
      const u = users.find((u) => u.oid === oid);
      return u ?? null;
    },

    async upsertSignIn(input): Promise<UserRow> {
      const now = Date.now();
      const idx = users.findIndex((u) => u.oid === input.oid);
      let row: UserRow;
      if (idx >= 0) {
        row = {
          ...users[idx],
          upn: input.upn || users[idx].upn,
          name: input.name || users[idx].name,
          lastSeen: now,
          signInCount: users[idx].signInCount + 1,
        };
        users[idx] = row;
      } else {
        row = {
          oid: input.oid,
          upn: input.upn,
          name: input.name,
          firstSeen: now,
          lastSeen: now,
          signInCount: 1,
        };
        users.push(row);
      }
      await backend.upsertUser(row);
      return row;
    },
  };
}

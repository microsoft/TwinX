// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import {
  CopilotAuthHealthController,
  evaluateCopilotAuthProbe,
  OwnerAuthAlertCoordinator,
  readCopilotAuthLoss,
  readCopilotAuthState,
  recordCopilotAuthenticated,
  recordCopilotExplicitLogout,
} from '../dist/copilot-auth-health.js';

function makeOwnerPersonal() {
  return {
    id: 'owner-1on1-conv',
    kind: 'personal',
    enabled: 1,
    serviceUrl: 'https://smba.trafficmanager.net/teams/',
    tenantId: 'tenant-1',
    displayName: 'Owner',
  };
}

test('evaluateCopilotAuthProbe tracks authenticated baseline, excludes fresh/logout/BYOK/unknown, and resets on recovery', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-auth-health-'));
  try {
    // 1. Fresh signed-out install (no prior authenticated baseline) does not record auth loss.
    const fresh = evaluateCopilotAuthProbe(dir, {
      status: 'unauthenticated',
      statusMessage: 'Not authenticated',
    }, 1000);
    assert.equal(fresh.authLoss, null);
    assert.equal(fresh.isNewAuthLoss, false);
    assert.equal(readCopilotAuthLoss(dir), null);

    // 2. Establish authenticated baseline.
    const ok = evaluateCopilotAuthProbe(dir, { status: 'authenticated' }, 2000);
    assert.equal(ok.authLoss, null);
    assert.equal(readCopilotAuthState(dir).authenticatedBaseline, true);

    // 3. Transient connectivity / probe timeout ('unknown') preserves baseline without recording loss.
    const transient = evaluateCopilotAuthProbe(dir, { status: 'unknown' }, 3000);
    assert.equal(transient.authLoss, null);
    assert.equal(readCopilotAuthLoss(dir), null);
    assert.equal(readCopilotAuthState(dir).authenticatedBaseline, true);

    // 4. BYOK ('not-applicable') preserves baseline without recording loss.
    const byok = evaluateCopilotAuthProbe(dir, { status: 'not-applicable' }, 3500);
    assert.equal(byok.authLoss, null);
    assert.equal(readCopilotAuthLoss(dir), null);

    // 5. Previously signed-in bot becomes unauthenticated -> records authLoss (independent of version).
    const lost = evaluateCopilotAuthProbe(dir, {
      status: 'unauthenticated',
      statusMessage: 'Not authenticated. Please authenticate first.',
    }, 4000);
    assert.equal(lost.isNewAuthLoss, true);
    assert.equal(lost.authLoss?.detectedAt, 4000);
    assert.equal(readCopilotAuthLoss(dir)?.detectedAt, 4000);

    // Repeated unauthenticated probes do not emit a new loss transition.
    const repeat = evaluateCopilotAuthProbe(dir, { status: 'unauthenticated' }, 4500);
    assert.equal(repeat.isNewAuthLoss, false);
    assert.equal(repeat.authLoss?.detectedAt, 4000);

    // 6. Recovery clears authLoss and keeps baseline.
    const recovered = evaluateCopilotAuthProbe(dir, { status: 'authenticated' }, 5000);
    assert.equal(recovered.recovered, true);
    assert.equal(recovered.authLoss, null);
    assert.equal(readCopilotAuthLoss(dir), null);
    assert.equal(readCopilotAuthState(dir).authenticatedBaseline, true);

    // 7. Intentional Owner `/login logout` clears baseline so subsequent unauthenticated probes do not record loss.
    recordCopilotExplicitLogout(dir);
    const afterLogout = evaluateCopilotAuthProbe(dir, {
      status: 'unauthenticated',
      statusMessage: 'Not authenticated',
    }, 6000);
    assert.equal(afterLogout.authLoss, null);
    assert.equal(readCopilotAuthLoss(dir), null);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('OwnerAuthAlertCoordinator sends one deduplicated private Owner 1:1 alert, persists across restarts, and resets on recovery', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-owner-alert-'));
  try {
    const sent = [];
    let connected = false;
    let nextResult = null;
    const makeCoordinator = () => new OwnerAuthAlertCoordinator({
      dataDir: dir,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async (req) => {
          sent.push(req);
          if (nextResult) {
            const res = nextResult;
            nextResult = null;
            return res;
          }
          return { messageId: `msg-${sent.length}` };
        },
      }),
      isRelayConnected: () => connected,
      lastUserActor: () => ({ id: '29:owner', name: 'Owner' }),
      now: () => 10_000,
    });

    const coord = makeCoordinator();
    // Relay offline -> deferred, not marked sent.
    const offline = await coord.notifyOnce({ reason: 'boot-auth-loss', detail: 'Not authenticated' });
    assert.equal(offline.status, 'relay_unavailable');
    assert.equal(sent.length, 0);

    // Relay connects -> sends exactly once to verified Owner 1:1.
    connected = true;
    const first = await coord.notifyOnce({ reason: 'boot-auth-loss', detail: 'Not authenticated' });
    assert.equal(first.status, 'sent');
    assert.equal(sent.length, 1);
    assert.equal(sent[0].conversationId, 'owner-1on1-conv');
    assert.match(sent[0].activity.text, /Copilot authentication required/);
    assert.match(sent[0].activity.text, /\/login/);

    // Subsequent calls and restarted instances stay deduplicated.
    assert.equal((await coord.notifyOnce({ reason: 'runtime-auth-loss' })).status, 'already_sent');
    const restarted = makeCoordinator();
    assert.equal((await restarted.notifyOnce({ reason: 'runtime-auth-loss' })).status, 'already_sent');
    assert.equal(sent.length, 1);

    // Recovery resets dedupe; uncertain delivery in next episode suppresses duplicate retries.
    recordCopilotAuthenticated(dir, 20_000);
    nextResult = { error: { code: 'DELIVERY_UNCERTAIN', message: 'timeout' } };
    const uncertain = await restarted.notifyOnce({ reason: 'runtime-auth-loss', detail: 'This session is not signed in.' });
    assert.equal(uncertain.status, 'delivery_uncertain');
    assert.equal(sent.length, 2);
    assert.equal((await restarted.notifyOnce({ reason: 'runtime-auth-loss' })).status, 'already_sent');
    assert.equal(sent.length, 2);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('CopilotAuthHealthController handles boot loss, boot-timeout -> runtime signed-out confirmation, exclusions, and recovery', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-auth-controller-'));
  try {
    let connected = false;
    let usesCustomProvider = false;
    let nextProbe = { status: 'unknown', statusMessage: null };
    let invalidations = 0;
    const sentAlerts = [];

    const ownerAlerts = new OwnerAuthAlertCoordinator({
      dataDir: dir,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async (req) => {
          sentAlerts.push(req);
          return { messageId: `alert-${sentAlerts.length}` };
        },
      }),
      isRelayConnected: () => connected,
      now: () => 5_000,
    });

    const controller = new CopilotAuthHealthController({
      dataDir: dir,
      usesCustomProvider: () => usesCustomProvider,
      invalidateAuthCache: () => { invalidations += 1; },
      probeAuth: async () => nextProbe,
      ownerAlerts,
      now: () => 5_000,
    });

    // 1. Fresh signed-out install -> neither boot probe nor runtime failure alerts Owner.
    connected = true;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Not authenticated' };
    await controller.refresh();
    await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(readCopilotAuthLoss(dir), null);
    assert.equal(sentAlerts.length, 0);

    // 2. Establish authenticated baseline.
    nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    await controller.refresh({ invalidateCache: true });
    assert.equal(readCopilotAuthState(dir).authenticatedBaseline, true);

    // 3. Boot probe timeout ('unknown') + runtime re-probe still 'unknown' -> no loss recorded, no alert.
    nextProbe = { status: 'unknown', statusMessage: null };
    await controller.refresh();
    const unknownRuntime = await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(unknownRuntime.status, 'unknown');
    assert.equal(readCopilotAuthLoss(dir), null);
    assert.equal(sentAlerts.length, 0);

    // 4. First confirmed runtime signed-out turn in shared chat -> invalidates cache, records loss, alerts Owner once.
    const prevInvalidations = invalidations;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Not authenticated' };
    const confirmed = await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(confirmed.isNewAuthLoss, true);
    assert.equal(invalidations, prevInvalidations + 1);
    assert.ok(readCopilotAuthLoss(dir));
    assert.equal(sentAlerts.length, 1);
    assert.equal(sentAlerts[0].conversationId, 'owner-1on1-conv');

    // Repeated runtime failures remain deduplicated.
    await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(sentAlerts.length, 1);

    // 5. Recovery clears authLoss and alert dedupe.
    nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    const recovered = await controller.refresh({ invalidateCache: true });
    assert.equal(recovered.recovered, true);
    assert.equal(readCopilotAuthLoss(dir), null);

    // 6. Boot prewarm auth loss while Relay is offline defers alert until Relay connects and flushes once.
    connected = false;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Not authenticated' };
    await controller.refresh({ invalidateCache: true });
    assert.ok(readCopilotAuthLoss(dir));
    assert.equal(sentAlerts.length, 1);

    connected = true;
    const flushed = await controller.flushPendingAlert();
    assert.equal(flushed?.status, 'sent');
    assert.equal(sentAlerts.length, 2);
    assert.equal((await controller.flushPendingAlert())?.status, 'already_sent');
    assert.equal(sentAlerts.length, 2);

    // 7. Intentional `/login logout` clears baseline so subsequent unauthenticated turns do not alert Owner.
    controller.recordExplicitLogout();
    await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(sentAlerts.length, 2);

    // 8. BYOK mode returns not-applicable and never alerts.
    recordCopilotAuthenticated(dir, 9_000);
    usesCustomProvider = true;
    const byokEval = await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(byokEval.status, 'not-applicable');
    assert.equal(sentAlerts.length, 2);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('late alert acknowledgement after recovery does not suppress the next sign-out episode', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-auth-late-ack-'));
  try {
    let nowMs = 1_000;
    let nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    const sent = [];
    let releaseFirstSend = null;
    let firstSendStarted = null;
    const firstStartedPromise = new Promise((resolve) => { firstSendStarted = resolve; });

    const ownerAlerts = new OwnerAuthAlertCoordinator({
      dataDir: dir,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async (req) => {
          sent.push(req);
          if (sent.length === 1) {
            firstSendStarted();
            return new Promise((resolve) => {
              releaseFirstSend = () => resolve({ messageId: 'late-ack-1' });
            });
          }
          return { messageId: `msg-${sent.length}` };
        },
      }),
      isRelayConnected: () => true,
      now: () => nowMs,
    });

    const controller = new CopilotAuthHealthController({
      dataDir: dir,
      usesCustomProvider: () => false,
      probeAuth: async () => nextProbe,
      ownerAlerts,
      now: () => nowMs,
    });

    // Establish baseline, then trigger episode 1 with a delayed send acknowledgement.
    await controller.refresh();
    nowMs = 2_000;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Not authenticated' };
    const episode1Promise = controller.refresh();
    await firstStartedPromise;
    assert.equal(sent.length, 1);

    // Confirm recovery BEFORE episode 1's acknowledgement resolves.
    nowMs = 3_000;
    nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    const recovered = await controller.refresh();
    assert.equal(recovered.recovered, true);
    assert.equal(readCopilotAuthLoss(dir), null);
    assert.equal(readCopilotAuthState(dir).ownerAlertSent, null);

    // Now release the stale episode 1 acknowledgement: it must NOT stamp ownerAlertSent back.
    releaseFirstSend();
    await episode1Promise;
    assert.equal(readCopilotAuthState(dir).ownerAlertSent, null);

    // Confirm episode 2 sign-out: it must receive its own fresh Owner 1:1 alert.
    nowMs = 4_000;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Not authenticated again' };
    const episode2 = await controller.refresh();
    assert.equal(episode2.isNewAuthLoss, true);
    assert.equal(sent.length, 2);
    assert.equal(readCopilotAuthState(dir).ownerAlertSent?.episodeId, episode2.authLoss?.episodeId);

    // Subsequent flush for episode 2 stays deduplicated.
    assert.equal((await controller.flushPendingAlert())?.status, 'already_sent');
    assert.equal(sent.length, 2);

    // Ordering 2 (overlapping episodes): hold episode 3's send, confirm recovery, confirm shared
    // runtime sign-out episode 4 BEFORE releasing episode 3's ack, then release episode 3's ack.
    // Episode 4 must send immediately without manual flush, while duplicate calls for episode 3 stay suppressed.
    nowMs = 5_000;
    nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    await controller.refresh();

    let releaseEp3 = null;
    let ep3Started = null;
    const ep3StartedPromise = new Promise((resolve) => { ep3Started = resolve; });
    const overlapSent = [];
    const overlapOwnerAlerts = new OwnerAuthAlertCoordinator({
      dataDir: dir,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async (req) => {
          overlapSent.push(req);
          if (overlapSent.length === 1) {
            ep3Started();
            return new Promise((resolve) => {
              releaseEp3 = () => resolve({ messageId: 'late-ack-ep3' });
            });
          }
          return { messageId: `msg-overlap-${overlapSent.length}` };
        },
      }),
      isRelayConnected: () => true,
      now: () => nowMs,
    });
    const overlapController = new CopilotAuthHealthController({
      dataDir: dir,
      usesCustomProvider: () => false,
      probeAuth: async () => nextProbe,
      ownerAlerts: overlapOwnerAlerts,
      now: () => nowMs,
    });

    nowMs = 6_000;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Episode 3 lost' };
    const ep3Promise = overlapController.refresh();
    await ep3StartedPromise;
    assert.equal(overlapSent.length, 1);

    // Concurrent duplicate trigger for the SAME episode 3 is still suppressed by per-episode in-flight tracking.
    const dupEp3 = await overlapOwnerAlerts.notifyOnce({
      reason: 'runtime-auth-loss',
      detail: 'Episode 3 duplicate',
      episodeId: readCopilotAuthLoss(dir)?.episodeId,
    });
    assert.equal(dupEp3.status, 'in_flight');
    assert.equal(overlapSent.length, 1);

    // Recovery + NEW shared runtime sign-out episode 4 happen BEFORE episode 3's ack resolves.
    nowMs = 7_000;
    nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    await overlapController.refresh();

    nowMs = 8_000;
    nextProbe = { status: 'unauthenticated', statusMessage: 'Episode 4 lost' };
    const ep4 = await overlapController.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(ep4.isNewAuthLoss, true);
    assert.equal(overlapSent.length, 2, 'episode 4 must send even while stale episode 3 ack is still in flight');
    assert.equal(readCopilotAuthState(dir).ownerAlertSent?.episodeId, ep4.authLoss?.episodeId);

    // Now resolve stale episode 3 ack: episode 4 marker and send count remain intact without manual flush.
    releaseEp3();
    await ep3Promise;
    assert.equal(overlapSent.length, 2);
    assert.equal(readCopilotAuthState(dir).ownerAlertSent?.episodeId, ep4.authLoss?.episodeId);
    assert.equal((await overlapController.flushPendingAlert())?.status, 'already_sent');
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

test('pending offline alert does not fire after restarting with BYOK or before current-process sign-out is confirmed', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-auth-flush-guard-'));
  try {
    const sent = [];
    const makeDeps = ({ connected, usesCustomProvider, probe }) => {
      const ownerAlerts = new OwnerAuthAlertCoordinator({
        dataDir: dir,
        resolveOwnerPersonal: () => makeOwnerPersonal(),
        getRelay: () => ({
          sendActivity: async (req) => {
            sent.push(req);
            return { messageId: `msg-${sent.length}` };
          },
        }),
        isRelayConnected: () => connected(),
        now: () => 10_000,
      });
      return new CopilotAuthHealthController({
        dataDir: dir,
        usesCustomProvider,
        probeAuth: probe,
        ownerAlerts,
        now: () => 10_000,
      });
    };

    // 1. Process A: establish baseline, then record auth loss while Relay is offline.
    recordCopilotAuthenticated(dir, 1_000);
    let relayConnected = false;
    const procA = makeDeps({
      connected: () => relayConnected,
      usesCustomProvider: () => false,
      probe: async () => ({ status: 'unauthenticated', statusMessage: 'Not authenticated' }),
    });
    await procA.refresh();
    assert.ok(readCopilotAuthLoss(dir));
    assert.equal(sent.length, 0);

    // 2. Process B: restart same dataDir with BYOK enabled -> refresh + Relay connect must NOT send CLI alert.
    relayConnected = true;
    const procByok = makeDeps({
      connected: () => relayConnected,
      usesCustomProvider: () => true,
      probe: async () => ({ status: 'unauthenticated', statusMessage: 'Not authenticated' }),
    });
    await procByok.refresh();
    assert.equal(procByok.status, 'not-applicable');
    assert.equal(await procByok.flushPendingAlert(), null);
    assert.equal(sent.length, 0);

    // 3. Process C: restart without BYOK; Relay connects BEFORE prewarm confirms status ('unknown') -> defer stale alert.
    let probeC = { status: 'unknown', statusMessage: null };
    const procC = makeDeps({
      connected: () => true,
      usesCustomProvider: () => false,
      probe: async () => probeC,
    });
    assert.equal(procC.status, 'unknown');
    assert.equal(await procC.flushPendingAlert(), null);
    assert.equal(sent.length, 0);

    // Even after a timed-out 'unknown' probe, stale disk loss still does not flush.
    await procC.refresh();
    assert.equal(procC.status, 'unknown');
    assert.equal(await procC.flushPendingAlert(), null);
    assert.equal(sent.length, 0);

    // 4. Process D: confirmed offline -> connected delivery still sends once.
    let relayD = false;
    const procD = makeDeps({
      connected: () => relayD,
      usesCustomProvider: () => false,
      probe: async () => ({ status: 'unauthenticated', statusMessage: 'Not authenticated' }),
    });
    await procD.refresh();
    assert.equal(procD.status, 'unauthenticated');
    assert.equal(sent.length, 0);
    relayD = true;
    const flushed = await procD.flushPendingAlert();
    assert.equal(flushed?.status, 'sent');
    assert.equal(sent.length, 1);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
});

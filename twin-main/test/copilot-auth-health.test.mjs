// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { mkdir, mkdtemp, rm } from 'node:fs/promises';
import { createServer } from 'node:http';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import {
  COPILOT_AUTH_STATE_FILE,
  CopilotAuthHealthController,
  evaluateCopilotAuthProbe,
  OwnerAuthAlertCoordinator,
  readCopilotAuthLoss,
  readCopilotAuthState,
  recordCopilotAuthenticated,
  recordCopilotExplicitLogout,
} from '../dist/copilot-auth-health.js';
import { markShortcutsBootstrapped, resolveConfigPaths, writeBundle } from '../dist/config.js';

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

test('dynamic dataDir skips writes before configuration, persists baseline to re-homed bot dir, and alerts Owner once on later auth loss', async () => {
  const root = await mkdtemp(join(tmpdir(), 'twin-auth-rehome-'));
  try {
    const onboardingDir = join(root, '.onboarding');
    const botADir = join(root, '11111111-1111-4111-8111-111111111111');
    const botBDir = join(root, '22222222-2222-4222-8222-222222222222');
    // Create .onboarding on disk too so we prove unconfigured mode skips writing even when it exists.
    await mkdir(onboardingDir, { recursive: true });
    await mkdir(botADir, { recursive: true });
    await mkdir(botBDir, { recursive: true });

    let activeDir = null;
    let probeCalls = 0;
    let nextProbe = { status: 'authenticated', statusMessage: 'Signed in' };
    const sent = [];

    const resolveDataDir = () => activeDir;
    const ownerAlerts = new OwnerAuthAlertCoordinator({
      dataDir: resolveDataDir,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async (req) => {
          sent.push(req);
          return { messageId: `rehome-alert-${sent.length}` };
        },
      }),
      isRelayConnected: () => true,
      now: () => 20_000,
    });
    const controller = new CopilotAuthHealthController({
      dataDir: resolveDataDir,
      usesCustomProvider: () => false,
      probeAuth: async () => {
        probeCalls += 1;
        return nextProbe;
      },
      ownerAlerts,
      now: () => 20_000,
    });

    // 1. Before configuration (!state.cfg -> null dataDir): no probe, no write to .onboarding, no alert.
    const preRefresh = await controller.refresh();
    assert.equal(preRefresh.status, 'unknown');
    const preRuntime = await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(preRuntime.status, 'unknown');
    assert.equal(await controller.flushPendingAlert(), null);
    assert.equal((await ownerAlerts.notifyOnce({ reason: 'boot-auth-loss' })).status, 'not_configured');
    controller.recordExplicitLogout();
    assert.equal(probeCalls, 0);
    assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);
    assert.equal(sent.length, 0);

    // 2. Re-home to botA: refresh persists authenticatedBaseline in <root>/<botA>, never .onboarding.
    activeDir = botADir;
    const postRehome = await controller.refresh({ invalidateCache: true });
    assert.equal(postRehome.status, 'authenticated');
    assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);
    assert.equal(existsSync(join(botADir, COPILOT_AUTH_STATE_FILE)), true);
    assert.equal(readCopilotAuthState(botADir).authenticatedBaseline, true);

    // 3. Subsequent unexpected auth loss on botA alerts Owner once and persists ownerAlertSent in botA.
    nextProbe = { status: 'unauthenticated', statusMessage: 'Token revoked' };
    const lostA = await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal(lostA.isNewAuthLoss, true);
    assert.equal(sent.length, 1);
    assert.equal(readCopilotAuthState(botADir).ownerAlertSent?.episodeId, lostA.authLoss?.episodeId);
    assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);

    // Repeated runtime failures and flush stay deduplicated for botA.
    await controller.handleRuntimeUnauthenticatedFailure({
      raw: 'This session is not signed in.',
      ownerOnlyAudience: false,
      source: 'teams',
    });
    assert.equal((await controller.flushPendingAlert())?.status, 'already_sent');
    assert.equal(sent.length, 1);

    // 4. Isolation across bots: botB has its own independent baseline and alert state,
    // and botA's unauthenticated controller status cannot flush a pre-existing disk loss in botB before botB is probed.
    recordCopilotAuthenticated(botBDir, 21_000);
    evaluateCopilotAuthProbe(botBDir, { status: 'unauthenticated', statusMessage: 'Stale botB loss' }, 22_000);
    activeDir = botBDir;
    assert.equal(await controller.flushPendingAlert(), null, 'stale status from botA must not flush botB before botB is probed');
    assert.equal(sent.length, 1);

    // Probing botB confirms its own state and alerts independently without touching botA or .onboarding.
    const lostB = await controller.refresh();
    assert.equal(lostB.status, 'unauthenticated');
    assert.equal(sent.length, 2);
    assert.equal(readCopilotAuthState(botBDir).ownerAlertSent?.episodeId, lostB.authLoss?.episodeId);
    assert.equal(readCopilotAuthState(botADir).ownerAlertSent?.episodeId, lostA.authLoss?.episodeId);
    assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);

    // 5. Mid-flight dataDir change (reset to null while send is pending) skips persisting ownerAlertSent.
    let activeMid = botBDir;
    recordCopilotAuthenticated(botBDir, 25_000);
    const epMid = evaluateCopilotAuthProbe(botBDir, { status: 'unauthenticated', statusMessage: 'Mid-flight loss' }, 26_000);
    let releaseSend = null;
    let sendStarted = null;
    const sendStartedPromise = new Promise((resolve) => { sendStarted = resolve; });
    const midAlerts = new OwnerAuthAlertCoordinator({
      dataDir: () => activeMid,
      resolveOwnerPersonal: () => makeOwnerPersonal(),
      getRelay: () => ({
        sendActivity: async () => {
          sendStarted();
          return new Promise((resolve) => {
            releaseSend = () => resolve({ messageId: 'mid-msg-1' });
          });
        },
      }),
      isRelayConnected: () => true,
      now: () => 27_000,
    });
    const sendPromise = midAlerts.notifyOnce({
      reason: 'runtime-auth-loss',
      detail: 'Mid-flight loss',
      episodeId: epMid.authLoss?.episodeId,
    });
    await sendStartedPromise;
    activeMid = null;
    releaseSend();
    await sendPromise;
    assert.equal(readCopilotAuthState(botBDir).ownerAlertSent, null);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('startServer onboarding re-home and unconfigured bundle onboard establish bot-specific Copilot auth baseline without restart', async (t) => {
  const BOT_ID = '33333333-3333-4333-8333-333333333333';
  const OWNER_OID = '44444444-4444-4444-8444-444444444444';
  const rootDir = await mkdtemp(join(tmpdir(), 'twin-srv-rehome-root-'));
  const sourceDir = await mkdtemp(join(tmpdir(), 'twin-srv-rehome-src-'));
  const directDir = await mkdtemp(join(tmpdir(), 'twin-srv-direct-onboard-'));
  const relayServer = createServer((_req, res) => {
    res.writeHead(404, { 'content-type': 'application/json' });
    res.end(JSON.stringify({ error: 'Not found' }));
  });
  await new Promise((resolve) => relayServer.listen(0, '127.0.0.1', resolve));
  const relayPort = relayServer.address().port;
  const relayOrigin = `http://127.0.0.1:${relayPort}`;
  const relayWsUrl = `ws://127.0.0.1:${relayPort}`;
  const children = [];

  t.after(async () => {
    for (const child of children) {
      if (child.exitCode === null) {
        child.kill();
        await new Promise((resolve) => child.once('exit', resolve));
      }
    }
    await new Promise((resolve) => relayServer.close(resolve));
    await rm(rootDir, { recursive: true, force: true });
    await rm(sourceDir, { recursive: true, force: true });
    await rm(directDir, { recursive: true, force: true });
  });

  const makeCfg = (displayName) => ({
    version: 1,
    botAppId: BOT_ID,
    ownerOid: OWNER_OID,
    ownerUpn: 'owner@example.test',
    displayName,
    relayUrl: relayWsUrl,
    relayPublicBaseUrl: relayOrigin,
    aadTenantId: '55555555-5555-4555-8555-555555555555',
    aadAudience: '66666666-6666-4666-8666-666666666666',
    aadScope: 'api://66666666-6666-4666-8666-666666666666/twin.connect',
    createdAt: 1,
    importedAt: 1,
  });

  const waitForFile = async (filePath, timeoutMs = 5_000) => {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      if (existsSync(filePath)) return;
      await new Promise((resolve) => setTimeout(resolve, 25));
    }
    throw new Error(`Timed out waiting for ${filePath}`);
  };

  const spawnOnboardingServer = async ({ dataDir, rootDirOpt, onboarding }) => {
    const probe = createServer();
    await new Promise((resolve) => probe.listen(0, '127.0.0.1', resolve));
    const preferredPort = probe.address().port;
    await new Promise((resolve) => probe.close(resolve));

    const serverModuleUrl = pathToFileURL(join(process.cwd(), 'dist', 'server.js')).href;
    const configModuleUrl = pathToFileURL(join(process.cwd(), 'dist', 'config.js')).href;
    const child = spawn(process.execPath, [
      '--input-type=module', '-e',
      `import { resolveConfigPaths } from ${JSON.stringify(configModuleUrl)};
       import { startServer } from ${JSON.stringify(serverModuleUrl)};
       let prewarms = 0;
       const h = await startServer({
         port: ${preferredPort},
         paths: resolveConfigPaths(${JSON.stringify(dataDir)}),
         ${rootDirOpt ? `rootDir: ${JSON.stringify(rootDirOpt)},` : ''}
         onboarding: ${Boolean(onboarding)},
         daemonClient: null,
         copilotAuth: {
           prewarm: async (onReady) => {
             prewarms += 1;
             console.log('PREWARM:' + prewarms);
             await onReady?.();
           },
           probe: async () => ({ status: 'authenticated', statusMessage: 'Signed in' }),
         },
       });
       console.log('READY:' + h.port);`,
    ], { stdio: ['ignore', 'pipe', 'pipe'] });
    children.push(child);

    let stdout = '';
    let stderr = '';
    child.stderr.on('data', (chunk) => { stderr += chunk.toString(); });
    const port = await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error(`Server timed out: ${stdout}\n${stderr}`)), 15_000);
      child.stdout.on('data', (chunk) => {
        stdout += chunk.toString();
        const match = stdout.match(/READY:(\d+)/);
        if (match) { clearTimeout(timer); resolve(Number(match[1])); }
      });
      child.once('exit', (code) => { clearTimeout(timer); reject(new Error(`Server exited ${code}: ${stderr}`)); });
    });
    return { child, port, getStdout: () => stdout };
  };

  // Case A: Onboarding mode (<root>/.onboarding) -> POST /api/import-data-dir -> rehomeOnboard()
  const onboardingDir = join(rootDir, '.onboarding');
  const srcPaths = resolveConfigPaths(sourceDir);
  await writeBundle(srcPaths, { config: makeCfg('Imported Auth Bot'), icon: null });
  await markShortcutsBootstrapped(srcPaths);

  const onboardSrv = await spawnOnboardingServer({ dataDir: onboardingDir, rootDirOpt: rootDir, onboarding: true });
  assert.doesNotMatch(onboardSrv.getStdout(), /PREWARM:/, 'prewarm must not run before configuration');
  assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);

  const importRes = await fetch(`http://127.0.0.1:${onboardSrv.port}/api/import-data-dir`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', Accept: 'application/json' },
    body: JSON.stringify({ sourcePath: sourceDir }),
  });
  assert.equal(importRes.status, 200);
  const imported = await importRes.json();
  assert.equal(imported.ok, true);
  assert.equal(imported.activated, BOT_ID);

  const rehomedDir = join(rootDir, BOT_ID);
  await waitForFile(join(rehomedDir, COPILOT_AUTH_STATE_FILE));
  assert.equal(readCopilotAuthState(rehomedDir).authenticatedBaseline, true);
  assert.equal(existsSync(join(onboardingDir, COPILOT_AUTH_STATE_FILE)), false);
  assert.match(onboardSrv.getStdout(), /PREWARM:1/);

  // Case B: Unconfigured --data <dir> boot (no rootDir) -> POST /api/onboard -> applyBundleBuffer()
  const directPaths = resolveConfigPaths(directDir);
  await markShortcutsBootstrapped(directPaths);
  const directSrv = await spawnOnboardingServer({ dataDir: directDir, rootDirOpt: null, onboarding: false });
  assert.doesNotMatch(directSrv.getStdout(), /PREWARM:/, 'prewarm must not run before bundle onboard');
  assert.equal(existsSync(join(directDir, COPILOT_AUTH_STATE_FILE)), false);

  const zip = new JSZip();
  zip.file('twin-config.json', JSON.stringify(makeCfg('Direct Onboard Bot')));
  const zipBuf = await zip.generateAsync({ type: 'nodebuffer' });
  const form = new FormData();
  form.set('bundle', new Blob([zipBuf], { type: 'application/zip' }), 'bundle.zip');
  const onboardRes = await fetch(`http://127.0.0.1:${directSrv.port}/api/onboard`, {
    method: 'POST',
    headers: { Accept: 'application/json' },
    body: form,
  });
  assert.equal(onboardRes.status, 200);
  const onboarded = await onboardRes.json();
  assert.equal(onboarded.ok, true);

  await waitForFile(join(directDir, COPILOT_AUTH_STATE_FILE));
  assert.equal(readCopilotAuthState(directDir).authenticatedBaseline, true);
  assert.match(directSrv.getStdout(), /PREWARM:1/);
});

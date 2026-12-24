// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import { handleOutbound } from '../dist/relay/outbound.js';
import { botMentionMarker } from '../dist/relay/bot-mentions.js';
import { PeerOutboundDeliveryError } from '../dist/peer/service.js';

const SOURCE = 'aaaaaaaa-1111-4111-8111-111111111111';
const TARGET = 'bbbbbbbb-2222-4222-8222-222222222222';
const OTHER = 'cccccccc-3333-4333-8333-333333333333';
const CONVERSATION = '19:peer-chat@thread.v2';

function mention(id, name = 'Target Twin') {
  return { type: 'mention', mentioned: { id, name }, text: `<at>${name}</at>` };
}

async function send({
  entities = [],
  text = '<at>Target Twin</at> hello',
  attachments,
  conversationId = CONVERSATION,
  teamsMessageId = 'teams-message-1',
  committed = true,
  peerNetworkEnabled = true,
  peers = [{ botId: TARGET, displayName: 'Target Twin' }],
  listError,
  sendError,
  rateLimited = false,
  teamsError,
  clientMessageId = 'event-1',
  peerReplyTo,
} = {}) {
  const events = [];
  const order = [];
  const peerRequests = [];
  const peerService = {
    async sendMentionsFromOutbound(sourceBotId, input) {
      order.push('directory');
      assert.equal(sourceBotId, SOURCE);
      assert.equal(input.clientMessageId, clientMessageId);
      assert.equal(events[0].value.messageId, teamsMessageId);
      if (listError) throw listError;
      if (rateLimited) return { rateLimited: true, accepted: [] };
      const eligible = new Set(peers.map((peer) => peer.botId));
      if (input.targets.some((target) => !eligible.has(target.targetBotId))) {
        throw new Error('target is not qualified');
      }
      const accepted = [];
      for (const target of input.targets) {
        order.push(`peer:${target.targetBotId}`);
        peerRequests.push({
          sourceBotId,
          input: { ...target, conversationId: input.conversationId, text: input.text },
        });
        if (typeof sendError === 'function') {
          const err = sendError(target);
          if (err) throw err;
        } else if (sendError) {
          throw sendError;
        }
        accepted.push({
          targetBotId: target.targetBotId,
          peerRequestId: target.requestId,
          peerMessageId: `peer-message-${target.requestId}`,
          contextId: `peer-context-${target.targetBotId}`,
        });
      }
      return { rateLimited: false, accepted };
    },
  };
  let teamsPosts = 0;
  const teamsActivities = [];
  const adapter = {
    async continueConversation(botId, _reference, handler) {
      assert.equal(botId, SOURCE);
      await handler({
        async sendActivity(activity) {
          order.push('teams');
          teamsPosts++;
          teamsActivities.push(structuredClone(activity));
          if (teamsError) throw teamsError;
          return { id: teamsMessageId };
        },
      });
    },
  };
  await handleOutbound(
    { emit: (event, value) => events.push({ event, value }) },
    { adapters: new Map([[SOURCE, adapter]]) },
    { getByBotAppId: () => ({ botAppId: SOURCE }) },
    SOURCE,
    {
      requestId: 'relay-request-1',
      clientMessageId,
      ...(peerReplyTo === undefined ? {} : { peerReplyTo }),
      conversationId,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      activity: {
        type: 'message',
        ...(typeof text === 'string' ? { text } : {}),
        entities,
        ...(attachments ? { attachments } : {}),
        channelData: {
          twinCommittedMessage: committed,
          twinClientMessageId: clientMessageId,
          twinPeerNetworkEnabled: peerNetworkEnabled,
        },
      },
    },
    peerService,
  );
  return { events, order, peerRequests, teamsPosts, teamsActivities };
}

test('people-only and uncommitted activities remain Teams-only', async () => {
  const person = await send({ entities: [mention('29:person', 'Person')] });
  assert.deepEqual(person.order, ['teams']);
  assert.equal(person.teamsPosts, 1);
  assert.deepEqual(person.peerRequests, []);

  const partial = await send({ committed: false, entities: [mention(`28:${TARGET}`)] });
  assert.deepEqual(partial.order, ['teams']);
  assert.equal(partial.teamsPosts, 1);
  assert.deepEqual(partial.peerRequests, []);
});

test('eligible bot mentions route once per bot after the single Teams post', async () => {
  const result = await send({
    peers: [
      { botId: TARGET, displayName: 'Target Twin' },
      { botId: OTHER, displayName: 'Other Twin' },
    ],
    entities: [
      mention(`28:${TARGET}`),
      mention('29:person', 'Person'),
      mention(`28:${TARGET}`),
      mention(`28:${OTHER}`, 'Other Twin'),
    ],
  });
  assert.deepEqual(result.order, ['teams', 'directory', `peer:${TARGET}`, `peer:${OTHER}`]);
  assert.equal(result.teamsPosts, 1);
  assert.deepEqual(
    result.peerRequests.map(({ input }) => input.requestId),
    [`event-1:${TARGET}`, `event-1:${OTHER}`],
  );
  assert.equal(result.events.length, 2);
  assert.equal(result.events[0].event, 'sendResult');
  assert.equal(result.events[0].value.messageId, 'teams-message-1');
  assert.deepEqual(result.events[1], {
    event: 'peerDeliveryAccepted',
    value: {
      type: 'peerDeliveryAccepted',
      requestId: 'relay-request-1',
      clientMessageId: 'event-1',
      messageId: 'teams-message-1',
      conversationId: CONVERSATION,
      accepted: [
        {
          targetBotId: TARGET,
          peerRequestId: `event-1:${TARGET}`,
          peerMessageId: `peer-message-event-1:${TARGET}`,
          contextId: `peer-context-${TARGET}`,
        },
        {
          targetBotId: OTHER,
          peerRequestId: `event-1:${OTHER}`,
          peerMessageId: `peer-message-event-1:${OTHER}`,
          contextId: `peer-context-${OTHER}`,
        },
      ],
    },
  });
});

test('peerReplyTo attaches replyTo only to the matching mentioned bot and ignores malformed metadata', async () => {
  const matched = await send({
    peers: [
      { botId: TARGET, displayName: 'Target Twin' },
      { botId: OTHER, displayName: 'Other Twin' },
    ],
    entities: [mention(`28:${TARGET}`), mention(`28:${OTHER}`, 'Other Twin')],
    peerReplyTo: { targetBotId: TARGET.toUpperCase(), messageId: 'peer-message-origin-1' },
  });
  assert.equal(matched.peerRequests.find(({ input }) => input.targetBotId === TARGET).input.replyTo, 'peer-message-origin-1');
  assert.equal(matched.peerRequests.find(({ input }) => input.targetBotId === OTHER).input.replyTo, undefined);

  const malformed = await send({
    entities: [mention(`28:${TARGET}`)],
    peerReplyTo: { targetBotId: TARGET, messageId: 'bad\ncontrol' },
  });
  assert.equal(malformed.teamsPosts, 1);
  assert.equal(malformed.events[0].value.messageId, 'teams-message-1');
  assert.equal(malformed.peerRequests[0].input.replyTo, undefined);
});

test('unknown or wrong-scope bot identities are never guessed into Peer sends', async () => {
  const result = await send({
    peers: [{ botId: OTHER, displayName: 'Other Twin' }],
    entities: [mention(`28:${TARGET}`)],
  });

  // Teams rejects every bot mention entity on a bot-sent message, a self mention
  // included, and then binds the orphaned `<at>` placeholder to another accepted
  // mention. The Teams copy therefore carries marker text and no entity (#484),
  // while Peer classification keeps reading the original activity.
  test('a self-only mention leaves as marker text and still sends nothing to Peer', async () => {
    const entities = [
      mention(`28:${SOURCE.toUpperCase()}`, 'Source Twin'),
      mention(`28:${SOURCE}`, 'Source Twin'),
    ];
    const text = '<at>Source Twin</at> self reference';
    const result = await send({ entities, text });
    assert.deepEqual(result.order, ['teams']);
    assert.equal(result.teamsPosts, 1);
    assert.deepEqual(result.peerRequests, []);
    assert.equal(result.teamsActivities[0].text, `${botMentionMarker('Source Twin')} self reference`);
    assert.deepEqual(
      (result.teamsActivities[0].entities ?? []).filter(e => e.type === 'mention'),
      [],
    );
  });

  test('self mention does not block three Peer recipients, which still read the original text', async () => {
    const third = 'dddddddd-4444-4444-8444-444444444444';
    const entities = [
      mention(`28:${TARGET}`),
      mention(`28:${OTHER}`, 'Other Twin'),
      mention(`28:${third}`, 'Third Twin'),
      mention(`28:${SOURCE.toUpperCase()}`, 'Source Twin'),
      mention(`28:${TARGET}`),
    ];
    const text = '<at>Target Twin</at> <at>Other Twin</at> <at>Third Twin</at> reply to <at>Source Twin</at>';
    const result = await send({
      entities, text,
      peers: [TARGET, OTHER, third].map(botId => ({ botId, displayName: botId })),
    });
    assert.deepEqual(result.order, ['teams', 'directory', `peer:${TARGET}`, `peer:${OTHER}`, `peer:${third}`]);
    assert.equal(result.teamsPosts, 1);
    assert.deepEqual(result.peerRequests.map(({ input }) => input.targetBotId), [TARGET, OTHER, third]);
    assert.ok(result.peerRequests.every(({ input }) => input.text === text));
    assert.equal(
      result.teamsActivities[0].text,
      ['Target Twin', 'Other Twin', 'Third Twin'].map(botMentionMarker).join(' ')
        + ` reply to ${botMentionMarker('Source Twin')}`,
    );
    assert.deepEqual(
      (result.teamsActivities[0].entities ?? []).filter(e => e.type === 'mention'),
      [],
    );
  });
  assert.deepEqual(result.order, ['teams', 'directory']);
  assert.equal(result.teamsPosts, 1);
  assert.deepEqual(result.peerRequests, []);
  assert.equal(result.events.length, 2);
  assert.equal(result.events[0].event, 'sendResult');
  assert.equal(result.events[0].value.messageId, 'teams-message-1');
  assert.equal(result.events[0].value.error, undefined);
  assert.equal(result.events[1].event, 'peerDeliveryFailed');
  assert.equal(result.events[1].value.failures[0].targetBotId, TARGET);
});

test('Peer failures never turn successful Teams display into SEND_FAILED and emit independent failure evidence', async () => {
  const unavailable = await send({
    entities: [mention(`28:${TARGET}`)],
    listError: new Error('directory unavailable'),
  });
  assert.deepEqual(unavailable.order, ['teams', 'directory']);
  assert.equal(unavailable.teamsPosts, 1);
  assert.equal(unavailable.events.length, 2);
  assert.equal(unavailable.events[0].event, 'sendResult');
  assert.equal(unavailable.events[0].value.messageId, 'teams-message-1');
  assert.equal(unavailable.events[0].value.error, undefined);
  assert.deepEqual(unavailable.events[1], {
    event: 'peerDeliveryFailed',
    value: {
      type: 'peerDeliveryFailed',
      requestId: 'relay-request-1',
      clientMessageId: 'event-1',
      messageId: 'teams-message-1',
      conversationId: CONVERSATION,
      reason: 'failed',
      failures: [{
        targetBotId: TARGET,
        peerRequestId: `event-1:${TARGET}`,
        code: 'SEND_FAILED',
        message: 'directory unavailable',
      }],
      acceptedTargetBotIds: [],
    },
  });

  const rejected = await send({
    entities: [mention(`28:${TARGET}`)],
    sendError: new Error('message metadata is invalid'),
  });
  assert.deepEqual(rejected.order, ['teams', 'directory', `peer:${TARGET}`]);
  assert.equal(rejected.teamsPosts, 1);
  assert.equal(rejected.events.length, 2);
  assert.equal(rejected.events[0].event, 'sendResult');
  assert.equal(rejected.events[0].value.messageId, 'teams-message-1');
  assert.equal(rejected.events[0].value.error, undefined);
  assert.equal(rejected.events[1].event, 'peerDeliveryFailed');
  assert.equal(rejected.events[1].value.reason, 'failed');
  assert.deepEqual(rejected.events[1].value.failures, [{
    targetBotId: TARGET,
    peerRequestId: `event-1:${TARGET}`,
    code: 'SEND_FAILED',
    message: 'message metadata is invalid',
  }]);
});

test('rate-limited and partial multi-target Peer failures emit correlatable failure evidence without failing Teams', async () => {
  const limited = await send({
    entities: [mention(`28:${TARGET}`)],
    rateLimited: true,
  });
  assert.equal(limited.teamsPosts, 1);
  assert.equal(limited.events.length, 2);
  assert.equal(limited.events[0].value.messageId, 'teams-message-1');
  assert.equal(limited.events[0].value.error, undefined);
  assert.equal(limited.events[1].event, 'peerDeliveryFailed');
  assert.equal(limited.events[1].value.reason, 'rate-limited');
  assert.equal(limited.events[1].value.failures[0].code, 'RATE_LIMITED');
  assert.equal(limited.events[1].value.failures[0].targetBotId, TARGET);

  const partial = await send({
    peers: [
      { botId: TARGET, displayName: 'Target Twin' },
      { botId: OTHER, displayName: 'Other Twin' },
    ],
    entities: [mention(`28:${TARGET}`), mention(`28:${OTHER}`, 'Other Twin')],
    listError: new PeerOutboundDeliveryError(
      'central rejected target',
      [{
        targetBotId: TARGET,
        peerRequestId: `event-1:${TARGET}`,
        code: 'BAD_REQUEST',
        message: 'central rejected target',
      }],
      [OTHER],
      [{
        targetBotId: OTHER,
        peerRequestId: `event-1:${OTHER}`,
        peerMessageId: `peer-message-event-1:${OTHER}`,
        contextId: `peer-context-${OTHER}`,
      }],
    ),
  });
  assert.equal(partial.teamsPosts, 1);
  assert.equal(partial.events.length, 3);
  assert.equal(partial.events[0].value.messageId, 'teams-message-1');
  assert.equal(partial.events[0].value.error, undefined);
  assert.deepEqual(partial.events[1], {
    event: 'peerDeliveryAccepted',
    value: {
      type: 'peerDeliveryAccepted',
      requestId: 'relay-request-1',
      clientMessageId: 'event-1',
      messageId: 'teams-message-1',
      conversationId: CONVERSATION,
      accepted: [{
        targetBotId: OTHER,
        peerRequestId: `event-1:${OTHER}`,
        peerMessageId: `peer-message-event-1:${OTHER}`,
        contextId: `peer-context-${OTHER}`,
      }],
    },
  });
  assert.equal(partial.events[2].event, 'peerDeliveryFailed');
  assert.deepEqual(partial.events[2].value.acceptedTargetBotIds, [OTHER]);
  assert.deepEqual(partial.events[2].value.failures, [{
    targetBotId: TARGET,
    peerRequestId: `event-1:${TARGET}`,
    code: 'BAD_REQUEST',
    message: 'central rejected target',
  }]);
});

test('Teams display failure prevents all Peer forwarding', async () => {
  const result = await send({
    entities: [mention(`28:${TARGET}`)],
    teamsError: new Error('Teams unavailable'),
  });
  assert.deepEqual(result.order, ['teams']);
  assert.equal(result.peerRequests.length, 0);
  assert.equal(result.events.at(-1).value.error.code, 'SEND_FAILED');
});

test('retries preserve the same stable per-message target request key', async () => {
  const first = await send({
    clientMessageId: 'stable-event',
    entities: [mention(`28:${TARGET}`)],
  });
  const retry = await send({
    clientMessageId: 'stable-event',
    entities: [mention(`28:${TARGET}`), mention(`28:${TARGET}`)],
  });
  assert.equal(first.peerRequests[0].input.requestId, `stable-event:${TARGET}`);
  assert.equal(retry.peerRequests[0].input.requestId, `stable-event:${TARGET}`);
  assert.equal(retry.peerRequests.length, 1);
});

test('long client message IDs derive a stable bounded Peer request key', async () => {
  const clientMessageId = 'x'.repeat(256);
  const first = await send({
    clientMessageId,
    entities: [mention(`28:${TARGET}`)],
  });
  const retry = await send({
    clientMessageId,
    entities: [mention(`28:${TARGET}`)],
  });
  const key = first.peerRequests[0].input.requestId;
  assert.equal(key, retry.peerRequests[0].input.requestId);
  assert.ok(key.length <= 200);
  assert.match(key, /^outbound-[0-9a-f]{64}$/);
});

test('existing threads retain their root and new posts use the returned Teams root', async () => {
  for (const conversationId of ['19:channel@thread.tacv2', '19:channel@thread.tacv2;messageid=123']) {
    const result = await send({ conversationId, teamsMessageId: '456', entities: [mention(`28:${TARGET}`)] });
    assert.equal(result.teamsPosts, 1);
    assert.equal(result.peerRequests[0].input.conversationId,
      conversationId.includes(';messageid=') ? conversationId : `${conversationId};messageid=456`);
    assert.equal(result.events[0].value.messageId, '456');
  }
});

test('missing Teams message id prevents forwarding even when the SDK returns normally', async () => {
  const result = await send({ teamsMessageId: '', entities: [mention(`28:${TARGET}`)] });
  assert.deepEqual(result.peerRequests, []);
  assert.equal(result.events[0].value.error.code, 'SEND_FAILED');
});

test('mixed-image Adaptive Cards forward visible Peer mentions without media bytes and strip bot entities only for Teams', async () => {
  const human = mention('aaaaaaaa-0000-4000-8000-000000000001', 'Owner');
  const attachments = [{
    contentType: 'application/vnd.microsoft.card.adaptive',
    content: {
      type: 'AdaptiveCard',
      version: '1.4',
      body: [
        { type: 'TextBlock', text: '<at>Target Twin</at> and <at>Owner</at> review this', wrap: true },
        { type: 'Image', url: 'data:image/png;base64,SECRET_MEDIA_BYTES' },
        { type: 'TextBlock', text: '<at>Other Twin</at> hidden', isVisible: false },
      ],
      msteams: {
        width: 'Full',
        entities: [mention(`28:${TARGET}`), human, mention(`28:${OTHER}`, 'Other Twin')],
      },
    },
  }];
  for (const conversationId of ['19:channel@thread.tacv2', '19:channel@thread.tacv2;messageid=123']) {
    const result = await send({
      conversationId,
      teamsMessageId: '789',
      text: null,
      entities: [],
      attachments,
      peers: [
        { botId: TARGET, displayName: 'Target Twin' },
        { botId: OTHER, displayName: 'Other Twin' },
      ],
    });
    assert.equal(result.teamsPosts, 1);
    assert.equal(result.events[0].value.messageId, '789');
    assert.deepEqual(result.peerRequests.map(({ input }) => input.targetBotId), [TARGET]);
    assert.equal(
      result.peerRequests[0].input.conversationId,
      conversationId.includes(';messageid=') ? conversationId : `${conversationId};messageid=789`,
    );
    assert.equal(result.peerRequests[0].input.text, '<at>Target Twin</at> and <at>Owner</at> review this');
    assert.doesNotMatch(result.peerRequests[0].input.text, /SECRET_MEDIA_BYTES|Other Twin/);
    const teamsCard = result.teamsActivities[0].attachments[0].content;
    assert.equal(teamsCard.body[0].text, 'Target Twin and <at>Owner</at> review this');
    assert.deepEqual(teamsCard.msteams.entities, [human]);
  }
});

test('mixed-image Adaptive Card Peer failure still preserves the successful Teams post', async () => {
  const result = await send({
    conversationId: '19:channel@thread.tacv2',
    teamsMessageId: '790',
    text: null,
    entities: [],
    sendError: new Error('Peer unavailable'),
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.4',
        body: [{ type: 'TextBlock', text: '<at>Target Twin</at> review', wrap: true }],
        msteams: { width: 'Full', entities: [mention(`28:${TARGET}`)] },
      },
    }],
  });
  assert.equal(result.teamsPosts, 1);
  assert.equal(result.events.length, 2);
  assert.equal(result.events[0].event, 'sendResult');
  assert.equal(result.events[0].value.messageId, '790');
  assert.equal(result.events[0].value.error, undefined);
  assert.equal(result.events[1].event, 'peerDeliveryFailed');
  assert.equal(result.events[1].value.messageId, '790');
  assert.equal(result.events[1].value.conversationId, '19:channel@thread.tacv2;messageid=790');
  assert.equal(result.events[1].value.failures[0].targetBotId, TARGET);
});

test('committed sendActivity forwards confirmed teamsMessageId to sendMentionsFromOutbound', async () => {
  const seen = [];
  const adapter = {
    async continueConversation(_botId, _ref, handler) {
      await handler({ async sendActivity() { return { id: '1798039197508' }; } });
    },
  };
  await handleOutbound(
    { emit() {} },
    { adapters: new Map([[SOURCE, adapter]]) },
    { getByBotAppId: () => ({ botAppId: SOURCE }) },
    SOURCE,
    {
      requestId: 'req-tid-1',
      clientMessageId: 'client-tid-1',
      conversationId: CONVERSATION,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      activity: {
        type: 'message',
        text: '<at>Target Twin</at> hello',
        entities: [mention(`28:${TARGET}`)],
        channelData: { twinCommittedMessage: true, twinClientMessageId: 'client-tid-1', twinPeerNetworkEnabled: true },
      },
    },
    {
      async sendMentionsFromOutbound(_source, input) {
        seen.push(input.teamsMessageId);
        return { rateLimited: false, accepted: [] };
      },
    },
  );
  assert.deepEqual(seen, ['1798039197508']);
});

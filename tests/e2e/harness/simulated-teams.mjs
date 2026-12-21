// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import { asObject, productRequire } from './env.mjs';

const requireRelay = productRequire('twin-relay');
const { Activity } = requireRelay('@microsoft/agents-activity');
const { CloudAdapter, ConnectorClient, TurnContext, UserTokenClient } = requireRelay('@microsoft/agents-hosting');
const { AxiosError } = requireRelay('axios');
const axios = requireRelay('axios');

function isMessageActivity(value) {
  for (const key of ['id', 'type', 'text', 'textFormat', 'replyToId', 'channelId']) {
    if (value[key] !== undefined && typeof value[key] !== 'string') return false;
  }
  for (const key of ['from', 'recipient', 'conversation']) {
    if (value[key] === undefined) continue;
    const account = asObject(value[key], key);
    if (account.id !== undefined && typeof account.id !== 'string') return false;
    if (key === 'conversation' && typeof account.id !== 'string') return false;
    if (key === 'recipient' && account.isTargeted !== undefined && typeof account.isTargeted !== 'boolean') return false;
  }
  return value.attachments === undefined || Array.isArray(value.attachments);
}

export class SimulatedAdapter extends CloudAdapter {
  constructor(transport) {
    super({
      clientId: transport.botId,
      tenantId: transport.tenantId,
      connections: new Map([['local', { clientId: transport.botId, tenantId: transport.tenantId }]]),
      connectionsMap: [{ serviceUrl: '*', connection: 'local' }],
    });
    this.transport = transport;
    this.connector = ConnectorClient.createClientWithToken(transport.serviceUrl, 'local-e2e-synthetic-token');
    this.connector.axiosInstance.defaults.adapter = async (config) => {
      try {
        if (config.baseURL !== transport.serviceUrl || !config.url?.startsWith('v3/')) {
          throw new Error(`Unsupported simulated Connector destination: ${config.baseURL} ${config.url}`);
        }
        const data = typeof config.data === 'string' ? JSON.parse(config.data) : config.data;
        const result = await transport.request({
          method: (config.method ?? '').toLowerCase(),
          url: config.url,
          data,
          params: config.params,
        });
        return { data: result, status: 200, statusText: 'OK', headers: {}, config };
      } catch (error) {
        throw AxiosError.from(error, 'ERR_LOCAL_TRANSPORT', config);
      }
    };
    const origCreate = this.connector.axiosInstance.create.bind(this.connector.axiosInstance);
    this.connector.axiosInstance.create = (config) => origCreate({
      ...this.connector.axiosInstance.defaults,
      ...config,
      adapter: this.connector.axiosInstance.defaults.adapter,
    });
    this.onTurnError = async (_context, error) => {
      transport.onError(error);
    };
  }

  async createConnectorClientWithIdentity(identity, activity) {
    if (identity.aud !== this.transport.botId || activity.serviceUrl !== this.transport.serviceUrl) {
      throw new Error('Simulated Adapter identity or service URL mismatch.');
    }
    this.transport.assertConversation(activity.conversation?.id ?? '');
    return this.connector;
  }

  async createUserTokenClient() {
    return new UserTokenClient(axios.create({
      baseURL: this.transport.serviceUrl,
      adapter: this.connector.axiosInstance.defaults.adapter,
    }));
  }

  async createConnectorClient() {
    throw new Error('Unsupported simulated Connector creation path.');
  }

  context(activity) {
    this.transport.assertConversation(activity.conversation?.id ?? '');
    const context = new TurnContext(this, activity, CloudAdapter.createIdentity(this.transport.botId));
    this.setConnectorClient(context, this.connector);
    return context;
  }
}

export class SimulatedTeams {
  constructor(bots, { channelCount = 1, extraUsers = [] } = {}) {
    this.bots = bots;
    this.extraUsers = extraUsers;
    this.messages = [];
    this.events = [];
    this.counter = Date.now();
    this.teamId = randomUUID();
    this.serviceUrl = 'https://local-teams.invalid/';
    this.spaces = [
      ...Array.from({ length: channelCount }, (_, idx) => ({
        id: `19:lab-${randomUUID()}@thread.tacv2`,
        name: idx === 0 ? 'Test channel' : `Test channel ${idx + 1}`,
        kind: 'channel',
        bots: bots.map((b) => b.config.botAppId),
      })),
      ...bots.map((b) => ({
        id: `19:chat-${randomUUID()}@thread.v2`,
        name: `Chat with ${b.config.displayName}`,
        kind: 'personal',
        bots: [b.config.botAppId],
      })),
      ...(bots.length > 1 ? [{
        id: `19:group-${randomUUID()}@thread.v2`,
        name: 'Test group chat',
        kind: 'groupChat',
        bots: bots.map((b) => b.config.botAppId),
      }] : []),
    ];
  }

  evidence(event, fields = {}) {
    this.events.push({ ts: Date.now(), event, ...fields });
  }

  space(id) {
    const base = id.split(';messageid=')[0];
    const row = this.spaces.find((s) => s.id === base);
    if (!row) throw new Error(`Unknown simulated conversation: ${id}`);
    return row;
  }

  assertBot(botId, conversationId) {
    if (!this.space(conversationId).bots.includes(botId)) {
      throw new Error(`Bot ${botId} is not installed in conversation ${conversationId}.`);
    }
  }

  allUsers() {
    const byOid = new Map();
    for (const b of this.bots) {
      byOid.set(b.config.ownerOid, {
        oid: b.config.ownerOid,
        upn: b.config.ownerUpn,
        name: b.config.ownerDisplayName ?? b.config.ownerUpn,
      });
    }
    for (const u of this.extraUsers) {
      byOid.set(u.oid, { oid: u.oid, upn: u.upn, name: u.name ?? u.upn });
    }
    return byOid;
  }

  record(botId, ref, activity) {
    const space = this.space(ref.conversation.id);
    this.assertBot(botId, space.id);
    if (activity.type === 'typing') {
      this.evidence('typing', { botId, conversationId: ref.conversation.id });
      return { id: '' };
    }
    const id = String(++this.counter);
    const root = space.kind === 'channel'
      ? (ref.conversation.id.split(';messageid=')[1] ?? id)
      : ((ref.rootId ?? activity.replyToId) || id);
    if ((space.kind === 'channel' || ref.rootId !== undefined)
      && root !== id
      && !this.messages.some((m) => m.id === root && m.spaceId === space.id)) {
      throw new Error(`Reply targets unknown root ${root}`);
    }
    const conversationId = space.kind === 'channel' ? `${space.id};messageid=${root}` : space.id;
    const bot = this.bots.find((b) => b.config.botAppId === botId);
    if (!bot) throw new Error(`Unknown simulated bot ${botId}`);
    if (activity.recipient?.isTargeted && !activity.recipient.id) {
      throw new Error('Private reply requires a recipient.');
    }
    const row = {
      id,
      spaceId: space.id,
      conversationId,
      rootId: root,
      botId,
      actor: bot.config.displayName,
      activity: structuredClone(activity),
      ts: Date.now(),
      ...(activity.recipient?.isTargeted
        ? { privateTo: activity.recipient.id.replace(/^(?:29:|8:orgid:)/, '') }
        : {}),
    };
    this.evidence('send', { id, botId, conversationId });
    this.messages.push(row);
    return { id };
  }

  update(botId, conversationId, activity) {
    this.assertBot(botId, conversationId);
    const row = this.messages.find((m) => m.id === activity.id && m.botId === botId && m.conversationId === conversationId);
    if (!row) throw new Error(`Cannot update unknown message ${activity.id}`);
    this.evidence('update', { botId, conversationId, id: row.id });
    row.activity = structuredClone(activity);
    row.updatedAt = Date.now();
    return { id: row.id };
  }

  remove(botId, conversationId, id) {
    this.assertBot(botId, conversationId);
    const row = this.messages.find((m) => m.id === id && m.botId === botId && m.conversationId === conversationId);
    if (!row) throw new Error(`Cannot delete unknown message ${id}`);
    this.evidence('delete', { botId, conversationId, id });
    row.deleted = true;
  }

  react(botId, conversationId, id, type, remove) {
    this.assertBot(botId, conversationId);
    const row = this.messages.find((m) => m.id === id && m.conversationId === conversationId);
    if (!row) throw new Error(`Reaction targets unknown message ${id}`);
    const existing = (row.reactions ?? []).filter((r) => r.botId !== botId || r.type !== type);
    row.reactions = remove ? existing : [...existing, { botId, type }];
    this.evidence('reaction', { botId, conversationId, id, type, remove });
    return { status: 200, data: {} };
  }

  input({ spaceId, rootId, botId, senderOid, text, command = false }) {
    const space = this.space(spaceId);
    this.assertBot(botId, spaceId);
    const bot = this.bots.find((b) => b.config.botAppId === botId)?.config;
    if (!bot) throw new Error(`Unknown simulated bot ${botId}`);
    const sender = this.allUsers().get(senderOid ?? bot.ownerOid);
    if (!sender) throw new Error(`Unknown sender OID ${senderOid}`);
    if (command && space.kind === 'channel' && !rootId) {
      throw new Error('Channel commands require an existing rootId.');
    }
    if (rootId && !this.messages.some((m) => m.id === rootId && m.spaceId === space.id)) {
      throw new Error(`Unknown root message ${rootId}`);
    }
    const id = String(++this.counter);
    const root = rootId || id;
    const conversationId = space.kind === 'channel' ? `${space.id};messageid=${root}` : space.id;
    const rawEnvelope = {
      type: 'message',
      id,
      timestamp: new Date(),
      channelId: 'msteams',
      serviceUrl: this.serviceUrl,
      text: `<at>${bot.displayName}</at> ${text}`,
      from: { id: `29:${sender.oid}`, aadObjectId: sender.oid, name: sender.name },
      recipient: { id: `28:${botId}`, name: bot.displayName },
      conversation: {
        id: conversationId,
        conversationType: space.kind,
        isGroup: space.kind === 'channel' || space.kind === 'groupChat',
        tenantId: bot.aadTenantId,
        name: space.name,
      },
      ...(rootId ? { replyToId: rootId } : {}),
      entities: [{
        type: 'mention',
        text: `<at>${bot.displayName}</at>`,
        mentioned: { id: `28:${botId}`, name: bot.displayName },
      }],
      channelData: {
        tenant: { id: bot.aadTenantId },
        ...(space.kind === 'channel'
          ? { team: { id: this.teamId }, channel: { id: space.id } }
          : { chat: { id: space.id }, ...(rootId ? { replyChain: { id: rootId } } : {}) }),
      },
    };
    const activity = Activity.fromObject(rawEnvelope);
    const row = {
      id,
      rootId: root,
      spaceId: space.id,
      conversationId,
      actor: sender.upn,
      senderOid: sender.oid,
      activity: { text },
      ts: Date.now(),
      ...(command ? { privateTo: sender.oid } : {}),
    };
    this.evidence('input', { id, botId, conversationId, command });
    this.messages.push(row);
    return { activity, rawEnvelope, row, command, botId };
  }

  adapter(botId) {
    const bot = this.bots.find((b) => b.config.botAppId === botId)?.config;
    if (!bot) throw new Error(`Unknown simulated bot ${botId}`);
    return new SimulatedAdapter({
      botId,
      tenantId: bot.aadTenantId,
      serviceUrl: this.serviceUrl,
      assertConversation: (id) => this.assertBot(botId, id),
      request: (req) => this.connectorRequest(botId, req),
      onError: (error) => {
        this.evidence('adapter.error', { botId, message: error.message });
      },
    });
  }

  connectorRequest(botId, { method, url, data, params }) {
    const teamPath = /^v3\/teams\/([^/]+)(\/conversations)?$/.exec(url);
    if (method === 'get' && teamPath) {
      const channels = this.spaces.filter((s) => s.kind === 'channel' && s.bots.includes(botId));
      if (decodeURIComponent(teamPath[1]) !== this.teamId || !channels.length) {
        throw new Error('Unknown simulated team.');
      }
      return teamPath[2]
        ? { conversations: channels.map((s) => ({ id: s.id, name: s.name })) }
        : { id: this.teamId, aadGroupId: this.teamId, name: 'Local OSS E2E' };
    }

    const membersPath = /^v3\/conversations\/([^/]+)\/(members|pagedmembers)(?:\/([^/]+))?$/.exec(url);
    if (method === 'get' && membersPath) {
      const target = decodeURIComponent(membersPath[1]);
      const space = target === this.teamId ? this.spaces.find((s) => s.kind === 'channel') : this.space(target);
      if (!space) throw new Error('Unknown simulated team/space.');
      this.assertBot(botId, space.id);
      const people = [...this.allUsers().values()].map((u) => ({
        id: `29:${u.oid}`,
        aadObjectId: u.oid,
        name: u.name,
      }));
      const spaceBots = this.bots
        .filter((b) => space.bots.includes(b.config.botAppId))
        .map((b) => ({ id: `28:${b.config.botAppId}`, name: b.config.displayName }));
      const members = [...people, ...spaceBots];
      if (membersPath[3]) {
        const requested = decodeURIComponent(membersPath[3]);
        const found = members.find((m) => m.id === requested || m.aadObjectId === requested);
        if (!found) throw new Error(`Unknown simulated member ${requested}`);
        return found;
      }
      if (membersPath[2] === 'members') return members;
      const query = params ?? {};
      const offset = Number(query.continuationToken ?? 0);
      const size = Number(query.pageSize ?? 100);
      const next = offset + size;
      return {
        members: members.slice(offset, next),
        ...(next < members.length ? { continuationToken: String(next) } : {}),
      };
    }

    const reaction = /^v3\/conversations\/([^/]+)\/activities\/([^/]+)\/reactions\/([^/]+)$/.exec(url);
    if (reaction && (method === 'put' || method === 'delete')) {
      return this.react(
        botId,
        decodeURIComponent(reaction[1]),
        decodeURIComponent(reaction[2]),
        decodeURIComponent(reaction[3]),
        method === 'delete',
      ).data;
    }

    const msgMatch = /^v3\/conversations\/([^/]+)\/(activities|replyChains)(?:\/([^/?]+))?(\?isTargetedActivity=true)?$/.exec(url);
    if (!msgMatch) throw new Error(`Unsupported simulated Connector operation: ${method} ${url}`);
    const target = decodeURIComponent(msgMatch[1]);
    this.assertBot(botId, target);
    const id = msgMatch[3] ? decodeURIComponent(msgMatch[3]) : undefined;
    const chatReply = msgMatch[2] === 'replyChains';
    if (method === 'delete' && id && !msgMatch[4]) return this.remove(botId, target, id);
    const body = asObject(data, 'activity body');
    if (!isMessageActivity(body)) throw new Error('Malformed simulated Connector activity.');
    if (msgMatch[4] && method === 'put' && id) {
      return this.update(botId, target, { ...body, id });
    }
    if (method === 'put' && id) {
      return this.update(botId, target, { ...body, id });
    }
    if (method === 'post') {
      return this.record(
        botId,
        { conversation: { id: target }, activityId: id, ...(chatReply ? { rootId: id } : {}) },
        body,
      );
    }
    throw new Error(`Unsupported simulated Connector method ${method} ${url}`);
  }
}

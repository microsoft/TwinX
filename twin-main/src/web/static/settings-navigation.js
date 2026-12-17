import { h } from './presentation.js';

export const SETTING_LABELS = Object.freeze({
  model: 'Model',
  review: 'AI reply review',
  processing: 'Message processing',
  perChat: 'Per chat / channel',
  mcp: 'MCP tools',
  memory: 'Memory',
  files: 'Channel files',
  subagents: 'Twin sub-agents',
  twinTracking: 'Twin sub-agent tracking',
  copilotTracking: 'Copilot sub-agent tracking',
  taskProgress: 'Task progress',
  fleet: 'Twin Fleet',
  agent: 'Copilot agent',
  guild: 'Guild events',
});

export const SETTINGS_GROUPS = [
  { id: 'runtime', title: 'Model & agent', description: 'Choose the model and how Twin works.',
    blocks: [['Model and behavior', ['model', 'agent-mode']]] },
  { id: 'appearance', title: 'Appearance', description: 'Choose colors for this Console.',
    blocks: [[null, ['theme']]] },
  { id: 'messages', title: 'Messages & replies', description: 'Handle incoming messages and choose what appears in replies.',
    blocks: [['Replies', ['message-checks', 'suggestions', 'editing', 'progress', 'trackers']],
      ['Incoming messages', ['processing', 'receipts', 'personal-threads', 'working-hours']]] },
  { id: 'tools', title: 'Tools & collaboration', description: 'Choose tools, manage access and work with other Twins.',
    blocks: [['Tools', ['conversation-tools', 'access', 'workiq', 'local-history']], ['Collaboration', ['peer']],
      ['Experimental', ['peer-v2']]] },
  { id: 'connection', title: 'Connection & identity', description: 'Check sign-in and manage this bot in Portal.',
    blocks: [[null, ['status', 'bot']]] },
  { id: 'maintenance', title: 'Updates & maintenance', description: 'Manage updates, release channels and cleanup.',
    blocks: [['Updates', ['updates']], ['Cleanup', ['inactivity', 'idle-workers']]] },
];

const SETTING_PRESENTATION = {
  theme: ['Theme', 'Choose Light or Dark and a custom accent for this Console.'],
  model: ['Main model', 'Change the AI model, context tier, thinking effort and working directory.', 'primary'],
  'agent-mode': ['Agent mode', 'Choose Autopilot or Interactive, or use the agent default.', 'primary'],
  'main-launch': ['Main session launch', 'Choose headless (recommended) or debug-only attended mode, and Agency settings.', 'advanced'],
  'sub-launch': ['Local sub-agent launch', 'Choose how newly dispatched local Twin sub-agents launch.', 'advanced'],
  'message-checks': ['AI reply review', 'Review eligible replies before they are sent, with a separate model and policy.', 'primary'],
  processing: ['New messages during a reply', 'Choose steering, sequential processing or the chat/channel setting.', 'primary'],
  editing: ['Edit earlier replies', 'Let Twin edit replies it has already sent.'],
  suggestions: ['Suggested replies', 'Offer suggested next replies.'],
  progress: ['Process messages', 'Choose what Twin shows while it works (Monologue).'],
  receipts: ['Receipt reactions', 'Choose where and how Twin acknowledges incoming messages.'],
  feedback: ['Product feedback', 'Offer feedback drafts for Twin problems and feature requests.'],
  'personal-threads': ['Threads for my 1:1 messages', 'Choose whether new owner messages start separate threads.'],
  'working-hours': ['Working hours', 'Hold non-allowlisted requests outside configured response hours until the window opens.'],
  workiq: ['WorkIQ default', 'Choose whether new conversations start with WorkIQ.'],
  'local-history': ['Local chat history', 'Search locally captured conversations and guide proactive collaboration.'],
  trackers: [SETTING_LABELS.taskProgress, 'Choose progress displays and visibility separately for the main agent, Twin sub-agents, and native Copilot sub-agents.'],
  handoff: ['Personal task handoff', 'Route tasks that need owner-private context into the owner 1:1.'],
  peer: ['Twin Peer Network', 'Find and work with peer bots. Saving can interrupt affected replies.'],
  'peer-v2': ['Channel Peer collaboration 2.0', 'Choose the experimental channel collaboration workflow.', 'experimental'],
  fleet: ['Twin Fleet', 'Work with other bots in the owner’s fleet.', 'experimental'],
  'auto-memory': ['Memory', 'Use memory and choose automatic capture or Dream.', 'primary'],
  workspace: ['Workspace', 'Use shared channel files and choose Wiki capture or Dream.', 'primary'],
  knowledge: ['Channel settings', 'Choose a channel to override Memory or Workspace.', 'primary'],
  'conversation-tools': ['Tools for a conversation', 'Choose a chat or channel, then set its MCP tools and Twin sub-agents.', 'primary'],
  access: ['Access, tools & credits', 'Choose callers to manage their permissions and usage.'],
  bot: ['Bot identity & Portal', 'Edit this bot’s display name and avatar, or open its Portal management pages.'],
  status: ['Connection and sign-in', 'Check relay, sign-in, quota and readiness information.', 'primary'],
  awake: ['Keep this machine awake', 'Keep a running Dev Box from hibernating.'],
  updates: ['Updates', 'Choose a release channel, check versions and manage installation.', 'primary'],
  inactivity: ['Inactive conversations', 'Disable conversations after a period of inactivity.', 'careful'],
  'idle-workers': ['Idle conversation workers', 'Automatically unload idle workers from RAM while keeping session history resumable.'],
  terminals: ['Idle development terminals', 'Preview and close tracked idle terminals (reaper).', 'careful'],
};
const COMMON_TASKS = [
  ['model', 'Change the AI model'],
  ['agent-mode', 'Choose Autopilot or Interactive'],
  ['message-checks', 'Review replies before they are sent'],
  ['processing', 'Handle messages that arrive mid-reply'],
  ['conversation-tools', 'Set tools for one chat or channel'],
  ['status', 'Check connection and sign-in'],
  ['updates', 'Check for updates'],
];
const SECTION_ICONS = { overview: 'overview', runtime: 'chip', appearance: 'sun', messages: 'chat', tools: 'wrench',
  knowledge: 'book', connection: 'plug', maintenance: 'refresh' };
const SETTING_ICONS = {
  theme: 'sun',
  model: 'chip', 'agent-mode': 'route', 'main-launch': 'launch', 'sub-launch': 'launch',
  'message-checks': 'shield-check', suggestions: 'lightbulb', editing: 'pencil', progress: 'activity',
  processing: 'queue', receipts: 'smile', 'personal-threads': 'thread', 'working-hours': 'clock', feedback: 'megaphone',
  'conversation-tools': 'wrench', access: 'key', workiq: 'briefcase', 'local-history': 'chat', trackers: 'list-check',
  handoff: 'handoff', peer: 'network', 'peer-v2': 'network', fleet: 'layers',
  'auto-memory': 'database', workspace: 'folder', knowledge: 'folder', status: 'signal', bot: 'bot', awake: 'sun',
  updates: 'download', inactivity: 'clock', 'idle-workers': 'activity', terminals: 'terminal',
};
const ICON_PATHS = {
  overview: '<rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/>',
  search: '<circle cx="11" cy="11" r="6"/><path d="M20 20l-4.5-4.5"/>',
  chip: '<rect x="7" y="7" width="10" height="10" rx="1.5"/><path d="M10 3v4M14 3v4M10 17v4M14 17v4M3 10h4M3 14h4M17 10h4M17 14h4"/>',
  route: '<circle cx="6" cy="18" r="2"/><circle cx="18" cy="6" r="2"/><path d="M8 18h7.5a3 3 0 0 0 0-6h-7a3 3 0 0 1 0-6H16"/>',
  launch: '<circle cx="12" cy="12" r="9"/><path d="M10 8.5l5 3.5-5 3.5z"/>',
  chat: '<path d="M5 4h14a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H9l-5 4V5a1 1 0 0 1 1-1z"/>',
  'shield-check': '<path d="M12 3l7 3v5c0 4.5-3 8-7 10-4-2-7-5.5-7-10V6z"/><path d="M9 12l2 2 4-4"/>',
  lightbulb: '<path d="M9 18h6M10 21h4"/><path d="M12 3a6 6 0 0 0-3.5 10.9c.6.5 1 1.2 1 2.1h5c0-.9.4-1.6 1-2.1A6 6 0 0 0 12 3z"/>',
  pencil: '<path d="M4 20l4-1L19 8l-3-3L5 16z"/><path d="M14 7l3 3"/>',
  activity: '<path d="M3 12h4l3-7 4 14 3-7h4"/>',
  queue: '<path d="M4 6h2M4 12h2M4 18h2M9 6h11M9 12h11M9 18h11"/>',
  smile: '<circle cx="12" cy="12" r="9"/><path d="M8.5 14.5a4.5 4.5 0 0 0 7 0M9 9.5h.01M15 9.5h.01"/>',
  thread: '<path d="M5 4h9a1 1 0 0 1 1 1v6a1 1 0 0 1-1 1H8.5L5 15z"/><path d="M18 9h1a1 1 0 0 1 1 1v10l-3-2.5h-5.5a1 1 0 0 1-1-1V15"/>',
  megaphone: '<path d="M3 10v4h3l9 5V5l-9 5z"/><path d="M18.5 9a3.5 3.5 0 0 1 0 6"/>',
  wrench: '<path d="M14.7 6.3a4 4 0 0 0 5 5L20 11l-9 9a2.1 2.1 0 0 1-3-3l9-9 .3-.3z"/><path d="M17.5 3.5l-2.8 2.8 3 3 2.8-2.8"/>',
  key: '<circle cx="8" cy="15" r="4"/><path d="M11 12l9-9M16 7l3 3M14 9l2 2"/>',
  briefcase: '<rect x="3" y="7" width="18" height="13" rx="2"/><path d="M9 7V5a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2M3 13h18"/>',
  'list-check': '<path d="M4 7l2 2 3-3M4 15l2 2 3-3M12 8h8M12 16h8"/>',
  handoff: '<path d="M4 12h11M11 7l5 5-5 5M20 4v16"/>',
  network: '<circle cx="12" cy="5" r="2"/><circle cx="5" cy="19" r="2"/><circle cx="19" cy="19" r="2"/><path d="M11 6.8L6 17.2M13 6.8l5 10.4M7 19h10"/>',
  layers: '<path d="M12 3l9 4.5-9 4.5-9-4.5z"/><path d="M3 12l9 4.5 9-4.5M3 16.5l9 4.5 9-4.5"/>',
  book: '<path d="M5 18V6a2 2 0 0 1 2-2h12v14H7a2 2 0 0 0-2 2 2 2 0 0 0 2 2h12v-4"/><path d="M9 8h6"/>',
  database: '<ellipse cx="12" cy="6" rx="7" ry="3"/><path d="M5 6v12c0 1.7 3.1 3 7 3s7-1.3 7-3V6M5 12c0 1.7 3.1 3 7 3s7-1.3 7-3"/>',
  folder: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
  plug: '<path d="M9 3v5M15 3v5M6 8h12v3a6 6 0 0 1-12 0zM12 17v4"/>',
  signal: '<path d="M5 20v-4M10 20v-8M15 20V8M20 20V4"/>',
  bot: '<rect x="4" y="8" width="16" height="12" rx="2"/><path d="M12 4v4M9 13h.01M15 13h.01M9.5 17h5"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  refresh: '<path d="M20 11a8 8 0 0 0-14.3-4.9L4 8M4 4v4h4M4 13a8 8 0 0 0 14.3 4.9L20 16M20 20v-4h-4"/>',
  download: '<path d="M12 4v11M7 10l5 5 5-5M5 20h14"/>',
  clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  terminal: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M7 9l3 3-3 3M12 15h5"/>',
  workdir: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><path d="M8 13h7M12.5 10.5L15 13l-2.5 2.5"/>',
};

export const SETTINGS_ENTRIES = {
  theme: { group: 'appearance', title: 'Theme', aliases: 'appearance colors accent dark light 主题 颜色 配色 深色 浅色', scope: 'bot', applies: { when: ['live'], detail: 'Applies immediately to this bot’s Console across browsers.' }, stateful: false },
  model: { group: 'runtime', title: 'Model & runtime', aliases: 'model context tier reasoning effort workspace 模型 上下文 思考 工作目录', scope: 'bot', applies: { when: ['new-worker', 'restart-copilot'], detail: 'Main sessions only. Interrupted work is not replayed.' } },
  'agent-mode': { group: 'runtime', title: 'Agent mode', aliases: 'autopilot interactive 自主 交互', scope: 'bot', applies: { when: ['new-worker', 'restart-copilot'], detail: 'Main sessions only; existing workers retain their loaded mode until reloaded.' } },
  'main-launch': { group: 'runtime', title: 'Main session launch', aliases: 'attended headless terminal 启动 终端', scope: 'bot', applies: { when: ['new-worker', 'restart-copilot'], detail: 'Main sessions on this host; other bots are unchanged.' } },
  'sub-launch': { group: 'runtime', title: 'Local sub-agent launch', aliases: 'attended headless terminal 子代理 启动', scope: 'bot', applies: { when: ['new-worker'], detail: 'New local Twin sub-agent dispatches only; existing sessions are unchanged.' } },
  'message-checks': { group: 'messages', title: SETTING_LABELS.review, aliases: 'AI outbound check outgoing text message checks reviewer RAI ledger fork daily activity summary audit post-hoc experimental 审核 审查 模型 活动 摘要 事后 审计 实验', scope: 'bot', previewDefault: true, applies: { when: ['live', 'new-worker'], detail: 'Review policy is read for eligible checks, including existing marked sessions. Old unmarked sessions and verified owner 1:1 delivery remain exempt. See processing/cost approval below.' } },
  processing: { group: 'messages', title: SETTING_LABELS.processing, aliases: 'steering sequential queue 消息 顺序 队列', scope: 'bot', applies: { when: ['next-message'], detail: 'Per chat / channel delegates to each conversation; other modes override them. An active turn is not restarted.' } },
  editing: { group: 'messages', title: 'Editing earlier replies', aliases: 'message editing 编辑 修改', scope: 'bot', applies: { when: ['new-worker', 'reload-worker'], detail: 'Editing guidance is captured when the worker is created. Saving does not update existing workers or edit earlier messages.' } },
  suggestions: { group: 'messages', title: 'Suggested replies', aliases: 'suggested actions 推荐 建议 回复', scope: 'bot', applies: { when: ['next-turn'], detail: 'New replies in this bot’s conversations.' } },
  progress: { group: 'messages', title: 'Process message display', aliases: 'monologue filter interim 过程 中间 消息', scope: 'bot', applies: { when: ['next-turn'], detail: 'The delivery mode is latched for the whole turn. Plain-prose output only; structured user-facing replies retain their existing handling.' } },
  receipts: { group: 'messages', title: 'Receipt reactions', aliases: 'reaction ack emoji 表情 确认', scope: 'bot', applies: { when: ['next-message'], detail: 'New inbound messages in the selected chat/channel types; receipt does not mean model processing is complete.' } },
  feedback: { group: 'messages', title: 'Product feedback', aliases: '反馈 email', scope: 'bot', applies: { when: ['next-turn'], detail: 'Subsequent feedback offers only. Sending email requires owner card approval.' } },
  'personal-threads': { group: 'messages', title: 'Owner 1:1 message threads', aliases: 'personal owner threading query 私聊 线程 分支', scope: 'bot', applies: { when: ['next-message'], detail: 'New top-level owner 1:1 messages only; existing sessions and follow-up threads are unchanged.' } },
  'working-hours': { group: 'messages', title: 'Working hours', aliases: 'working hours quiet hours schedule window 24/7 allowlist 工作时段 响应时间 免打扰', scope: 'bot', applies: { when: ['live'], detail: 'Applies immediately to inbound and outbound delivery for non-allowlisted senders; owner-only.' } },
  workiq: { group: 'tools', title: 'WorkIQ default', aliases: 'MCP work iq 工具 默认', scope: 'bot', applies: { when: ['new-conversation'], detail: 'Existing conversations are unchanged. New threads inherit their chat or channel settings.' } },
  trackers: { group: 'messages', title: SETTING_LABELS.taskProgress, aliases: 'main agent tracking tracker Main-agent task cards Sub-agent tracking Twin Copilot native task progress work record visibility public private owner everyone 主代理 子代理 任务 跟踪 进度 工作记录 公开 私有 仅自己', scope: 'bot', applies: { when: ['next-turn', 'next-card'], detail: 'Main agent choices apply to the next turn; Default is On in Preview and Off in Stable. Each tracker has an independent Only you / Everyone choice for new cards. Twin Per-conversation uses chat/channel settings; native Copilot tracking is bot-wide.' } },
  handoff: { group: 'tools', title: 'Personal task handoff', aliases: 'personal 1:1 fork route 私聊 交接', scope: 'bot', applies: { when: ['live'], detail: 'Eligible group/channel handoffs only. Enabling also reconciles pending handoffs; the session-creation choice is read when a task is created.' } },
  peer: { group: 'tools', title: 'Twin Peer Network', aliases: 'peer 机器人 协作', scope: 'bot', applies: { when: ['reload-worker'], detail: 'Saving refreshes affected workers and can interrupt their turns. Relay reception/eligibility remain separate.' } },
  'peer-v2': { group: 'tools', title: 'Channel Peer collaboration', aliases: 'peer 2.0 PoC 频道 协作', scope: 'bot', applies: { when: ['restart-twin', 'new-worker'], detail: 'Channel Peer sessions only. Restart Twin, not only Copilot; fresh channel sessions are required for native management.' } },
  fleet: { group: 'tools', title: 'Twin Fleet', aliases: 'fleet cross twin 自有 机器人', scope: 'bot', applies: { when: ['live', 'next-turn'], detail: 'Disabling blocks access immediately. Tools/guidance refresh at the next turn; shared chat/channel initiation permissions remain separate.' } },
  'local-history': { group: 'tools', title: 'Local chat history', aliases: 'history search collaboration local chat channel 历史 搜索 协作', scope: 'bot', previewDefault: true, applies: { when: ['next-turn'], detail: 'History folder metadata and proactive guidance refresh next turn without restarting. Native file permissions and saved transcripts are unchanged.' } },
  'auto-memory': { group: 'knowledge', title: SETTING_LABELS.memory, aliases: 'auto memory global master learning channel memory capture proposal dream 自动 沉淀 记忆 全局 总开关', scope: 'bot', applies: { when: ['live', 'next-turn'], detail: 'Off blocks access immediately and preserves memory and channel choices. Tools and guidance refresh at the next turn without a worker restart.' } },
  workspace: { group: 'knowledge', title: 'Workspace', aliases: 'channel files wiki capture dream sharepoint workspace 频道 文件 自动 沉淀 总开关', scope: 'bot', applies: { when: ['live', 'new-worker', 'restart-copilot'], detail: 'Master Off blocks this bot’s channel files and Wiki; child changes apply without restarting. Existing sessions may need reloading to add file tools.' } },
  knowledge: { group: 'knowledge', title: `${SETTING_LABELS.memory} & ${SETTING_LABELS.files}`, aliases: 'memory knowledge wiki workspace sharepoint MCP 记忆 知识 共享 文件 频道', scope: 'channel', applies: { when: ['external-action'], detail: 'Choose a channel and open its shared settings. Threads inherit them. Memory follows Auto memory; shared files are configured separately.' }, stateful: false },
  'conversation-tools': { group: 'tools', title: 'Tools for a conversation', aliases: 'MCP built-in skills agents plugins tools 工具 技能 会话', scope: 'conversation', applies: { when: ['external-action'], detail: 'Choose a chat/channel to configure MCP and Twin sub-agents; existing workers may need scoped reloading. Inspect loaded sources in advanced diagnostics.' }, stateful: false },
  bot: { group: 'connection', title: 'Bot identity & Portal', aliases: 'identity portal capability card teams zip package manifest sideload avatar icon display name emoji onboard new bot add second bot 名称 身份 头像 图标 改名 能力卡 上传 更新包 新增 绑定', scope: 'bot', applies: { when: ['live'], detail: 'Name and avatar changes apply immediately to Console, Azure Bot Service and Relay. Upload the updated Teams zip to show changes in Teams; capability cards stay in Portal.' } },
  status: { group: 'connection', title: 'Connection & sign-in status', aliases: 'relay login diagnostics 登录 连接 诊断' },
  awake: { group: 'connection', title: 'Keep this machine awake', aliases: 'devbox hibernate 唤醒 休眠', scope: 'machine', applies: { when: ['scheduled'], detail: 'Dev Box keep-awake loop only; cannot wake an already offline machine.' } },
  updates: { group: 'maintenance', title: 'Updates & maintenance', aliases: 'actions update stable preview restart reset teams zip package manifest sideload 更新 渠道 预览 重启 上传 更新包', scope: 'bot', applies: { when: ['scheduled'], detail: 'Save choices before use. The installed launcher is shared: other bots use an installed update on their next launch, without being restarted now.' } },
  inactivity: { group: 'maintenance', title: 'Inactive conversations', aliases: 'auto disable idle 停用 闲置', scope: 'bot', applies: { when: ['scheduled'], detail: 'Inactive chats/channels are checked at startup and hourly. Disabling the policy does not re-enable conversations.' } },
  'idle-workers': { group: 'maintenance', title: 'Idle conversation workers', aliases: 'evict unload ram worker idle thread 回收 卸载 内存 闲置', scope: 'bot', applies: { when: ['live', 'scheduled'], detail: 'Checked every 5 minutes. Unloads idle workers to free RAM without disabling channels or losing session history; turning this off stops future evictions immediately.' } },
  terminals: { group: 'maintenance', title: 'Idle development terminals', aliases: 'stale reaper local dev-agent windows 清理 闲置 终端', scope: 'bot', applies: { when: ['live', 'scheduled'], detail: 'Tracked local development terminals only. Closing them can interrupt work; use the existing preview first.' } },
  access: { group: 'tools', title: 'Access, tools & credits', aliases: 'users permissions quota balance 用户 权限 额度 工具', scope: 'caller', applies: { when: ['external-action'], detail: 'Choose a caller in Access & credits to manage policy and view usage; this is not a session capability inventory.' }, stateful: false },
};

export const CONFIGURATION_SCOPES = Object.freeze({
  machine: 'Machine', bot: 'Bot', channel: 'Channel', browser: 'Browser',
  conversation: 'Conversation', session: 'Session', caller: 'Caller',
});
export const CONFIGURATION_VOCABULARY = Object.freeze({
  saved: Object.freeze({ explicit: 'Explicit', inherited: 'Inherited', unknown: 'Unknown', unavailable: 'Unavailable' }),
  effective: Object.freeze({ resolved: 'Resolved', unknown: 'Unknown', unavailable: 'Unavailable' }),
  source: Object.freeze({ 'product-default': 'Product default', 'release-default': 'Release-channel default',
    'agent-default': 'Agent default', bot: 'Bot settings', channel: 'Channel settings',
    conversation: 'Conversation settings', session: 'Session override', caller: 'Caller policy', unknown: 'Unknown' }),
  running: Object.freeze({ 'not-checked': 'Not checked', observed: 'Observed', pending: 'Pending apply',
    'not-running': 'Not running', unavailable: 'Unavailable' }),
  applies: Object.freeze({ live: 'Live policy', 'next-message': 'Next message', 'next-turn': 'Next turn',
    'next-card': 'Next tracking event',
    'new-conversation': 'New conversation', 'new-worker': 'New worker', 'reload-worker': 'Reload affected workers',
    'restart-copilot': 'Restart Copilot', 'restart-twin': 'Restart Twin',
    scheduled: 'Scheduled check', 'external-action': 'Open the scoped action' }),
});

function vocabularyLabel(vocabulary, kind) {
  if (!Object.hasOwn(vocabulary, kind)) throw new Error(`Unknown configuration metadata kind: ${kind}`);
  return vocabulary[kind];
}

export function formatConfigurationScope(kind, name) {
  return `${vocabularyLabel(CONFIGURATION_SCOPES, kind)} · ${name || 'Not identified'}`;
}

function formatConfigurationField(key, state) {
  if (key === 'source' && Array.isArray(state)) {
    return state.map(item => formatConfigurationField(key, item)).join(' + ');
  }
  const label = vocabularyLabel(CONFIGURATION_VOCABULARY[key], state.kind);
  if ((key === 'saved' && state.kind === 'explicit' || key === 'effective' && state.kind === 'resolved')
    && state.value === undefined) throw new Error('Reported configuration metadata requires a value');
  if (key === 'running' && ['observed', 'pending'].includes(state.kind)
    && (!state.target || state.value === undefined)) {
    throw new Error('Observed running metadata requires a target and reported value');
  }
  return [label, state.target, state.value, state.detail].filter(value => value !== undefined && value !== '').join(' — ');
}

function formatApplies(applies) {
  if (!applies?.when?.length) throw new Error('Configuration metadata requires an application rule');
  return [applies.when.map(kind => vocabularyLabel(CONFIGURATION_VOCABULARY.applies, kind)).join(' / '),
    applies.detail].filter(Boolean).join(' — ');
}

export function settingsHash({ section = '', setting = '', q = '' } = {}) {
  if (setting === 'main-tracker') setting = 'trackers';
  const query = new URLSearchParams();
  if (section) query.set('section', section);
  if (setting) query.set('setting', setting);
  if (q) query.set('q', q);
  return '#/settings' + (query.size ? `?${query}` : '');
}

export function matchesSetting(entry, query) {
  const haystack = `${entry.title} ${entry.aliases} ${entry.label || ''} ${entry.description || ''}`.toLocaleLowerCase();
  return query.trim().toLocaleLowerCase().split(/\s+/).every(word => haystack.includes(word));
}

const settingStates = new WeakMap();
const overviewValues = new WeakMap();
export function setSettingOverview(card, values) {
  overviewValues.set(card, { ...overviewValues.get(card), ...values });
  card.dispatchEvent(new Event('settings-overview-change', { bubbles: true }));
}
const guidanceContexts = new WeakMap();
const STATE_DEFAULTS = {
  saved: { kind: 'unknown', detail: 'Explicit saved value has not been reported' },
  effective: { kind: 'unknown', detail: 'Configuration has not been loaded' },
  source: { kind: 'unknown', detail: 'Configuration origin has not been reported' },
  running: { kind: 'not-checked', detail: 'No running-instance evidence was requested' },
};

export function updateConfigurationNote(note, state) {
  for (const [key, fallback] of Object.entries(STATE_DEFAULTS)) {
    formatConfigurationField(key, state[key] ?? fallback);
  }
  const context = guidanceContexts.get(note);
  if (!context) throw new Error('Setting guidance context is missing');
  if (context.compact) {
    const observed = ['observed', 'pending'].includes(state.running?.kind);
    const value = observed ? state.running.value
      : context.live && state.effective?.kind === 'resolved' ? state.effective.value : undefined;
    const effect = note.querySelector('.chat-setting-effective');
    effect.textContent = value === undefined ? '' : String(value);
    note.querySelector('.chat-setting-effect').hidden = value === undefined;
    const source = Array.isArray(state.source) ? state.source[0] : state.source;
    const controller = context.controllers[source?.kind] ?? {
      bot: { label: 'Settings', href: settingsHash() },
      channel: { label: 'Channel settings' }, conversation: { label: 'Chat settings' },
      session: { label: 'Session settings' },
      'release-default': { label: 'Settings › Updates & maintenance', href: settingsHash({ setting: 'updates' }) },
    }[source?.kind];
    const link = note.querySelector('.chat-setting-controller');
    link.textContent = controller?.label || '';
    if (controller?.href) link.setAttribute('href', controller.href);
    else link.removeAttribute('href');
    note.querySelector('.chat-setting-control').hidden = !controller;
    note.querySelector('.chat-setting-summary').hidden = value === undefined && !controller;
  }
  const notice = note.querySelector('.setting-notice');
  const pending = state.running?.kind === 'pending';
  const unavailable = state.effective?.kind === 'unavailable';
  notice.hidden = !pending && !unavailable;
  if (pending) {
    const action = context.applies.when.includes('restart-twin') ? 'Restart Twin'
      : context.applies.when.includes('restart-copilot') ? 'Restart Copilot'
        : 'Restart the affected sessions';
    notice.textContent = `Currently using ${state.running.value}. ${action} to apply your saved choice; work in progress may be interrupted.`;
  } else {
    notice.textContent = unavailable ? 'Could not load this setting. Retry before making changes.' : '';
  }
}

export function setSettingState(card, state) {
  settingStates.set(card, state);
  const note = card.querySelector('.setting-guidance');
  if (note) updateConfigurationNote(note, state);
}

export function conversationSettingState(key, config) {
  const onOff = value => typeof value === 'boolean' ? value ? 'On' : 'Off' : 'Not reported';
  const list = value => value === undefined ? 'Not reported' : value?.length ? value.join(', ') : 'None';
  const state = { running: STATE_DEFAULTS.running };
  const explicit = value => ({ kind: 'explicit', value });
  const resolved = value => ({ kind: 'resolved', value });
  if (key === 'model') {
    const explicitParts = [
      config.model ? config.model : null,
      config.reasoningEffort ? `effort: ${config.reasoningEffort}` : null,
      config.contextTier ? `tier: ${config.contextTier}` : null,
    ].filter(Boolean);
    const known = config.model !== undefined || config.reasoningEffort !== undefined || config.contextTier !== undefined;
    state.saved = !known ? STATE_DEFAULTS.saved
      : explicitParts.length ? explicit(explicitParts.join(' · ')) : { kind: 'inherited', detail: 'Main model default' };
    state.effective = config.effectiveModel === undefined && config.model === undefined
      ? STATE_DEFAULTS.effective
      : resolved(config.effectiveModel ?? config.model ?? 'Copilot default');
    if (known && !explicitParts.length) state.source = { kind: 'bot', detail: 'Main model default' };
  } else if (key === 'mcp') {
    state.saved = config.enabledBuiltinMcp === undefined ? STATE_DEFAULTS.saved : explicit(list(config.enabledBuiltinMcp));
    state.effective = config.enabledBuiltinMcp === undefined ? STATE_DEFAULTS.effective
      : resolved(`Next worker: ${list(config.enabledBuiltinMcp)}`);
  } else if (key === 'channel-memory') {
    state.saved = config.channelMemoryOverride === undefined ? STATE_DEFAULTS.saved
      : config.channelMemoryOverride === null ? { kind: 'inherited', detail: 'Follow Auto memory' }
        : explicit(onOff(config.channelMemoryOverride));
    state.effective = config.channelMemoryEnabled === undefined ? STATE_DEFAULTS.effective : resolved(onOff(config.channelMemoryEnabled));
    state.source = config.channelMemoryOverride === undefined ? STATE_DEFAULTS.source
      : config.channelMemoryOverride === null || config.channelMemoryOverride === true && config.channelMemoryEnabled === false
        ? { kind: 'bot', detail: 'Auto memory policy' } : { kind: 'channel' };
  } else if (key === 'channel-workspace') {
    state.saved = config.channelWorkspaceOverride === null ? { kind: 'inherited' }
      : config.channelWorkspaceOverride === undefined ? STATE_DEFAULTS.saved : explicit(onOff(config.channelWorkspaceOverride));
    state.effective = config.channelWorkspaceEnabled === undefined ? STATE_DEFAULTS.effective : resolved(onOff(config.channelWorkspaceEnabled));
    if (config.workspaceMasterEnabled === false || config.channelWorkspaceOverride === null) state.source = { kind: 'bot' };
    else if (config.channelWorkspaceOverride !== undefined) state.source = { kind: 'channel' };
  } else if (key === 'agent') {
    state.saved = config.agentName === undefined ? STATE_DEFAULTS.saved
      : config.agentName === null ? { kind: 'inherited', detail: 'Default agent' } : explicit(config.agentName);
    state.effective = config.effectiveAgentName === undefined ? STATE_DEFAULTS.effective : resolved(config.effectiveAgentName ?? 'Default Copilot agent');
    if (config.agentName == null) state.source = { kind: 'unknown', detail: 'Default agent origin is not reported by this endpoint' };
  } else if (key === 'message-processing') {
    state.saved = config.messageProcessingMode === undefined ? STATE_DEFAULTS.saved : explicit(config.messageProcessingMode);
    state.effective = { kind: 'unknown', detail: 'Global admission policy must also be read' };
  } else if (key === 'reply-review') {
    state.saved = typeof config.outboundRaiEnabled === 'boolean' ? explicit(onOff(config.outboundRaiEnabled)) : STATE_DEFAULTS.saved;
    state.effective = { kind: 'unknown', detail: 'The bot review policy must also be read' };
  } else if (key === 'main-task-card') {
    const visLabel = v => v === 'public' ? 'Everyone' : 'Owner only';
    const ownerPersonal = !!config.isOwnerPersonal;
    const ownEnabled = config.mainAgentTrackerOwnEnabled;
    const ownVis = ownerPersonal ? null : config.mainAgentTrackerOwnVisibility;
    const parts = [
      typeof ownEnabled === 'boolean' ? onOff(ownEnabled) : null,
      ownVis ? visLabel(ownVis) : null,
    ].filter(Boolean);
    const known = config.effectiveMainAgentTrackerEnabled !== undefined || ownEnabled !== undefined || ownVis !== undefined;
    state.saved = !known ? STATE_DEFAULTS.saved
      : parts.length ? explicit(parts.join(' · ')) : { kind: 'inherited', detail: 'Inherited' };
    state.effective = config.effectiveMainAgentTrackerEnabled === undefined
      ? STATE_DEFAULTS.effective
      : resolved(ownerPersonal
        ? onOff(config.effectiveMainAgentTrackerEnabled)
        : `${onOff(config.effectiveMainAgentTrackerEnabled)} · ${visLabel(config.effectiveMainAgentTrackerVisibility)}`);
    if (known && !parts.length) {
      const fromParent = typeof config.mainAgentTrackerInheritedEnabled === 'boolean'
        || (!ownerPersonal && !!config.mainAgentTrackerInheritedVisibility);
      state.source = fromParent
        ? { kind: config.kind === 'channel' ? 'channel' : 'conversation', detail: 'Inherited from parent' }
        : { kind: 'bot', detail: 'Bot task progress default' };
    }
  } else if (key === 'subagent') {
    state.saved = config.allowedSubAgents === undefined ? STATE_DEFAULTS.saved
      : config.allowedSubAgents === null ? { kind: 'inherited', detail: 'All enabled Twin sub-agents' }
        : explicit(list(config.allowedSubAgents));
    state.effective = { kind: 'unknown', detail: 'Mandatory agents and loaded session inventory are not checked here' };
  } else if (key === 'skill') {
    state.saved = config.guildWebhookEnabled === undefined ? STATE_DEFAULTS.saved : explicit(onOff(config.guildWebhookEnabled));
    state.effective = config.guildWebhookEnabled === undefined ? STATE_DEFAULTS.effective : resolved(onOff(config.guildWebhookEnabled));
  }
  if (state.saved?.kind === 'unknown' && !state.source) state.source = STATE_DEFAULTS.source;
  return state;
}

export function configurationSummary(scope, applies, setting) {
  vocabularyLabel(CONFIGURATION_SCOPES, scope);
  formatApplies(applies);
  const specific = {
    workiq: 'Only new chats and channels get this default. New threads follow their chat or channel; existing chats and channels keep their own choice.',
    updates: 'Installed updates affect other bots on their next launch; running bots are not restarted.',
    inactivity: 'Inactive conversations are checked at startup and hourly; turning this off does not re-enable them.',
    'idle-workers': 'Applies right away at the next 5-minute check. Unloaded sessions resume automatically on the next message.',
    terminals: 'Applies at the next cleanup check, only to development terminals Twin tracks.',
    awake: 'Keeps this machine awake while on. It cannot wake a machine that is already off.',
    'auto-memory': 'Off keeps saved memory and your choices.',
    workspace: 'Off keeps shared files and your choices.',
    editing: 'New sessions use this setting; restart existing sessions to update them.',
    trackers: 'Main agent changes apply from the next reply. Sub-agent changes apply when tracking starts, even during a reply in progress. Existing tracking cards are unchanged.',
    progress: 'Applies from the next reply; a reply in progress keeps its current display.',
    'message-checks': 'Applies right away to eligible sessions, including running ones. Sessions that started without review, and messages to the owner’s verified 1:1 chat, are not reviewed.',
    fleet: 'Turning it off blocks Fleet right away. Copilot may still see Fleet tools until a later reply.',
    'local-history': 'History folder metadata and proactive guidance update next turn. Native file permissions and saved transcripts are unchanged; no restart is needed.',
    handoff: 'Turning it on also checks pending handoffs. The new-session option is read when each task is created.',
  };
  if (specific[setting]) return specific[setting];
  const when = applies.when;
  const prefix = scope === 'channel' ? 'Shared by this channel’s threads. '
    : scope === 'session' ? 'Only this session. '
    : applies.sharedChat ? 'Shared by this chat’s sessions. '
    : scope === 'conversation' ? 'Only this conversation. ' : '';
  if (when.includes('external-action')) return 'Open the matching settings page to make changes.';
  if (scope === 'session' && when.includes('live') && when.includes('next-turn')) {
    return 'Only this session; a confirmed live switch is used immediately, otherwise the change applies on the next turn.';
  }
  if (when.includes('restart-twin')) return 'New channel collaborations use this version after you restart Twin.';
  if (when.includes('new-worker') && when.includes('restart-copilot')) {
    return 'New sessions use this. Restart Copilot to update existing main sessions.';
  }
  if (when.includes('new-worker') && when.includes('reload-worker')) {
    return `${prefix}New sessions use these settings; restart existing sessions to apply changes.`;
  }
  if (when.includes('reload-worker')) return 'Saving reloads affected conversations and may interrupt work in progress.';
  if (when.includes('new-conversation')) return 'Only new conversations use this default; existing conversations are unchanged.';
  if (when.includes('new-worker')) return 'Only new sessions use these settings; running sessions are unchanged.';
  if (when.includes('next-message')) return `${prefix}Applies from the next message; work in progress is not restarted.`;
  if (when.includes('next-turn')) return `${prefix}Applies from the next reply; work in progress is not restarted.`;
  if (when.includes('next-card')) return `${prefix}Applies the next time sub-agent tracking starts.`;
  if (when.includes('live')) return `${prefix}Applies right away to new actions.`;
  return `${prefix}Applies at the next scheduled check.`;
}

export function configurationNote({ scope, applies, source, saved, effective, running, setting, compact = false, live = false, controllers = {} }) {
  vocabularyLabel(CONFIGURATION_SCOPES, scope);
  formatApplies(applies);
  const impact = compact
    ? h('dl', { class: 'chat-setting-summary' },
      h('div', { class: 'chat-setting-effect' }, h('dt', {}, 'Current'), h('dd', { class: 'chat-setting-effective' })),
      h('div', { class: 'chat-setting-control' }, h('dt', {}, 'Set in'), h('dd', {}, h('a', { class: 'chat-setting-controller' }))))
    : h('p', { class: 'setting-impact' });
  if (!compact) impact.textContent = configurationSummary(scope, applies, setting);
  const notice = h('p', { class: 'setting-notice', role: 'alert', hidden: true });
  const note = h('div', { class: 'setting-guidance small' }, impact, notice);
  guidanceContexts.set(note, { applies, compact, live, controllers });
  updateConfigurationNote(note, { saved, effective, source, running });
  return note;
}

function settingsIcon(name) {
  if (!Object.hasOwn(ICON_PATHS, name)) throw new Error(`Unknown settings icon: ${name}`);
  const svgMarkup = `<svg xmlns="http://www.w3.org/2000/svg" class="settings-icon" viewBox="0 0 24 24" aria-hidden="true" focusable="false" fill="none" stroke="currentColor" stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round">${ICON_PATHS[name]}</svg>`;
  const doc = new DOMParser().parseFromString(svgMarkup, 'image/svg+xml');
  const svg = doc.documentElement;
  svg.setAttribute('data-icon', name);
  return document.importNode(svg, true);
}

export function previewDefaultBadge() {
  return h('span', { class: 'settings-tag', 'data-kind': 'preview',
    title: 'On by default in Preview. Saved choices take precedence.' }, 'Preview');
}

export function mountSettingsNavigation(page, location = window.location, history = window.history, options = {}) {
  page.classList.add('settings-organized');
  const order = SETTINGS_GROUPS.flatMap(group => group.blocks.flatMap(([, keys]) => keys));
  const cards = [...page.querySelectorAll('[data-setting]')].sort((a, b) =>
    (order.indexOf(a.dataset.setting) < 0 ? order.length : order.indexOf(a.dataset.setting))
    - (order.indexOf(b.dataset.setting) < 0 ? order.length : order.indexOf(b.dataset.setting)));
  const entryFor = key => {
    const entry = SETTINGS_ENTRIES[key];
    if (!entry) throw new Error(`Unknown settings entry: ${key}`);
    const [label = entry.title, description = '', tier = 'standard'] = SETTING_PRESENTATION[key] || [];
    return { ...entry, label, description, tier };
  };
  const search = h('input', { type: 'search', 'aria-label': 'Find a setting', placeholder: 'Search settings: model, memory, WorkIQ…' });
  const clear = h('button', { type: 'button', class: 'settings-search-clear small ghost', hidden: true }, 'Clear');
  const count = h('p', { class: 'settings-search-status', role: 'status', 'aria-live': 'polite' });
  const searchLabel = h('label', { class: 'settings-search' }, settingsIcon('search'), h('span', { class: 'sr-only' }, 'Find a setting'), search, clear);
  const headerTools = options?.headerAction
    ? h('div', { class: 'settings-header-tools' }, searchLabel, options.headerAction)
    : searchLabel;
  const header = h('div', { class: 'settings-header' },
    h('div', {}, page.querySelector('h1'), page.querySelector('.settings-lede')),
    headerTools);
  page.prepend(header);
  const rail = h('nav', { class: 'settings-rail', 'aria-label': 'Settings groups' });
  const railList = h('ul', {}, h('li', {}, h('a', { class: 'settings-rail-link', href: settingsHash(), 'data-section': '' },
    settingsIcon(SECTION_ICONS.overview), h('span', { class: 'settings-rail-text' }, 'Overview'))));
  rail.append(h('p', { class: 'settings-rail-label' }, 'Sections'), railList);
  const tasks = h('ul', { class: 'settings-tasks' });
  const directory = h('nav', { class: 'settings-directory', 'aria-label': 'All settings' });
  const version = h('p', { class: 'settings-snapshot-meta' }, 'Twin version: Not checked');
  const snapshotGrid = h('div', { class: 'settings-snapshot-grid' });
  const snapshotFields = new Map();
  for (const [key, label, setting, icon] of [
    ['agent-mode', 'Agent mode', 'agent-mode', 'route'], ['model', 'Main model', 'model', 'chip'],
    ['workspaceDir', 'Working directory', 'model', 'workdir'],
  ]) {
    const value = h('span', {}, 'Loading…'), source = h('span', { class: 'settings-tag', hidden: true });
    const detail = h('p', { class: 'settings-snap-sub' }), note = h('p', { class: 'settings-snap-note', hidden: true });
    snapshotFields.set(key, { value, source, detail, note });
    snapshotGrid.appendChild(h('div', { class: `settings-snap${key === 'workspaceDir' ? ' settings-snap--wide' : ''}`, 'data-snap': key },
      h('p', { class: 'settings-snap-label' }, settingsIcon(icon), label),
      h('p', { class: `settings-snap-value${key === 'workspaceDir' ? ' settings-snap-path' : ''}` }, value, source),
      detail, note, h('a', { class: 'settings-snap-link', href: settingsHash({ setting }),
        'aria-label': `Open setting: ${label}` }, 'Open setting')));
  }
  const statusValues = new Map();
  const statusList = h('dl', { class: 'settings-snap-status' });
  for (const [key, label] of [['relay', 'Relay connection'], ['signin', 'Sign-in'], ['copilot', 'Copilot CLI']]) {
    const value = h('span', { class: 'status-pill' }, 'Not checked');
    statusValues.set(key, value);
    statusList.appendChild(h('div', {}, h('dt', {}, label), h('dd', {}, value)));
  }
  snapshotGrid.appendChild(h('div', { class: 'settings-snap settings-snap--wide', 'data-snap': 'status' },
    h('p', { class: 'settings-snap-label' }, settingsIcon('signal'), 'Connection and sign-in'), statusList,
    h('a', { class: 'settings-snap-link', href: settingsHash({ setting: 'status' }) }, 'Open diagnostics')));
  const keySettings = h('dl', { class: 'settings-snap-list' }), keyValues = new Map();
  for (const [key, label] of [['message-checks', 'AI reply review'], ['processing', 'New messages during a reply'],
    ['auto-memory', 'Memory'], ['local-history', 'Local chat history'], ['updates', 'Automatic updates'],
    ['inactivity', 'Inactive conversations']]) {
    const value = h('dd', {}, 'Loading…');
    keyValues.set(key, value);
    keySettings.appendChild(h('div', {}, h('dt', {}, h('a', { href: settingsHash({ setting: key }) },
      settingsIcon(SETTING_ICONS[key]), label)), value));
  }
  const overview = h('section', { class: 'settings-overview', 'aria-label': 'Settings overview' },
    h('section', { class: 'settings-snapshot', 'aria-labelledby': 'settings-overview-title' },
      h('div', { class: 'settings-snapshot-head' },
        h('h2', { id: 'settings-overview-title', tabindex: '-1' }, 'Current configuration'), version),
      snapshotGrid, keySettings),
    h('h2', {}, 'Common tasks'),
    h('p', { class: 'settings-overview-intro' }, 'Open the setting you need. Each task links to its existing controls.'),
    tasks, h('h2', {}, 'All settings'), h('p', { class: 'settings-overview-intro' }, 'Every setting, by section.'), directory);
  const empty = h('div', { class: 'settings-empty', hidden: true },
    h('h2', {}, 'No matching settings'), h('p', {}, 'Try another term, or clear the search.'),
    h('button', { type: 'button', class: 'ghost', onclick: clearSearch }, 'Clear search'));
  const content = h('div', { class: 'settings-content' }, count, overview, empty);
  const groups = new Map(), blocks = new Map(), directoryLists = new Map(), directoryItems = new Map(), taskItems = new Map();
  for (const group of SETTINGS_GROUPS) {
    const section = h('section', { class: 'settings-section', id: `settings-${group.id}`, 'aria-labelledby': `settings-${group.id}-title` },
      h('h2', { id: `settings-${group.id}-title`, tabindex: '-1' }, settingsIcon(SECTION_ICONS[group.id]), group.title),
      h('p', { class: 'settings-overview-intro' }, group.description));
    for (const [title, keys] of group.blocks) {
      const list = h('div', { class: 'settings-group-list' });
      section.appendChild(h('div', { class: 'settings-group' }, title && h('h3', { class: 'settings-group-title' }, title), list));
      keys.forEach(key => blocks.set(key, list));
    }
    content.appendChild(section);
    groups.set(group.id, section);
    const list = h('ul');
    directory.appendChild(h('section', {}, h('h3', {}, h('a', { href: settingsHash({ section: group.id }) },
      settingsIcon(SECTION_ICONS[group.id]), group.title)), list));
    directoryLists.set(group.id, list);
    railList.appendChild(h('li', {}, h('a', { class: 'settings-rail-link', href: settingsHash({ section: group.id }), 'data-section': group.id },
      settingsIcon(SECTION_ICONS[group.id]), h('span', { class: 'settings-rail-text' }, group.title),
      h('span', { class: 'settings-rail-count' }))));
  }
  for (const card of cards) {
    const key = card.dataset.setting, entry = entryFor(key);
    card.id = `setting-${key}`;
    card.dataset.tier = entry.tier;
    const heading = card.querySelector('.settings-title, h2');
    heading.textContent = entry.label;
    if (card.tagName === 'DETAILS' && entry.tier === 'primary') card.open = true;
    const summary = card.querySelector('summary, .settings-mode-heading');
    if (card.tagName === 'DETAILS') summary.prepend(settingsIcon(SETTING_ICONS[key] || SECTION_ICONS[entry.group]));
    else heading.prepend(settingsIcon(SETTING_ICONS[key] || SECTION_ICONS[entry.group]), ' ');
    const cues = h('span', { class: 'settings-cues' });
    const tag = (text, kind) => cues.appendChild(h('span', { class: 'settings-tag', 'data-kind': kind }, text));
    if (['advanced', 'experimental'].includes(entry.tier)) tag(entry.tier === 'advanced' ? 'Advanced' : 'Experimental', entry.tier);
    if (entry.previewDefault) cues.appendChild(previewDefaultBadge());
    if (entry.scope && entry.scope !== 'bot') tag(CONFIGURATION_SCOPES[entry.scope], 'scope');
    for (const [when, label] of [['new-worker', 'New sessions'], ['new-conversation', 'New conversations only'],
      ['restart-copilot', 'Restart Copilot'], ['reload-worker', 'Reload sessions'], ['restart-twin', 'Restart Twin']]) {
      if (!['auto-memory', 'workspace'].includes(key) && entry.applies?.when.includes(when)) tag(label, when.includes('restart') || when.includes('reload') ? 'restart' : 'applies');
    }
    if (key === 'peer' || key === 'terminals') tag('May interrupt work', 'interrupt');
    summary.appendChild(cues);
    if (entry.scope && entry.stateful !== false && !card.querySelector('.setting-guidance')) {
      const note = configurationNote({ ...entry, setting: key });
      if (settingStates.has(card)) updateConfigurationNote(note, settingStates.get(card));
      card.appendChild(note);
    }
    const body = h('div', { class: 'settings-body' });
    for (const child of [...card.childNodes]) if (child !== summary) body.appendChild(child);
    body.appendChild(h('a', { class: 'small settings-permalink', href: settingsHash({ setting: key }),
      'aria-label': `Link to this setting: ${entry.label}` }, 'Link to this setting'));
    card.appendChild(body);
    (blocks.get(key) || groups.get(entry.group)).appendChild(card);
    const item = h('li', {}, h('a', { href: settingsHash({ setting: key }), title: entry.description },
      settingsIcon(SETTING_ICONS[key] || SECTION_ICONS[entry.group]), entry.label));
    directoryLists.get(entry.group).appendChild(item);
    directoryItems.set(key, item);
  }
  for (const [key, task] of COMMON_TASKS) {
    if (!cards.some(card => card.dataset.setting === key)) continue;
    const entry = entryFor(key);
    const group = SETTINGS_GROUPS.find(group => group.id === entry.group);
    const item = h('li', {}, h('a', { class: 'settings-task', href: settingsHash({ setting: key }) },
      settingsIcon(SETTING_ICONS[key]), h('span', { class: 'settings-task-title' }, task),
      h('span', { class: 'settings-task-where' }, `${group.title} › ${entry.label}`),
      h('span', { class: 'settings-task-arrow', 'aria-hidden': 'true' }, '›')));
    taskItems.set(key, item);
    tasks.appendChild(item);
  }
  page.appendChild(h('div', { class: 'settings-layout' }, rail, content));

  const available = card => !card.hidden;
  const cardFor = key => cards.find(card => card.dataset.setting === key);
  const setText = (element, text) => { if (element.textContent !== text) element.textContent = text; };
  let lastSection = '';
  function syncSnapshot() {
    const mode = settingStates.get(cardFor('agent-mode'));
    const model = overviewValues.get(cardFor('model')) || {};
    const modeName = value => ({ autopilot: 'Autopilot', interactive: 'Interactive' }[value] || value);
    const values = {
      ...model,
      'agent-mode': {
        value: mode?.effective?.kind === 'resolved' ? modeName(mode.effective.value) : mode?.saved?.kind === 'unavailable' ? 'Unavailable' : 'Loading…',
        source: mode?.saved?.kind === 'inherited' ? 'Agent default' : mode?.saved?.kind === 'explicit' ? 'Saved choice' : '',
        detail: 'Used by new sessions.',
        note: mode?.running?.kind === 'pending' ? `Pending: running sessions use ${modeName(mode.running.value)}.`
          : mode?.running?.kind === 'observed' ? '' : 'Running sessions not checked.',
        pending: mode?.running?.kind === 'pending',
      },
    };
    for (const [key, target] of snapshotFields) {
      const data = values[key] || { value: 'Loading…' };
      setText(target.value, data.value);
      setText(target.source, data.source || '');
      target.source.hidden = !data.source;
      setText(target.detail, data.detail || '');
      setText(target.note, data.note || '');
      target.note.hidden = !data.note;
      target.note.classList.toggle('settings-snap-pending', data.pending === true);
    }
    const status = overviewValues.get(cardFor('status'));
    for (const [key, target] of statusValues) {
      const node = status?.[key];
      const pill = node instanceof Element ? node.querySelector('.status-pill') || node : null;
      setText(target, pill?.textContent || 'Not checked');
      target.classList.toggle('ok', Boolean(pill?.classList.contains('ok')));
      target.classList.toggle('bad', Boolean(pill?.classList.contains('bad')));
    }
    const updates = overviewValues.get(cardFor('updates'));
    setText(version, `Twin version: ${updates?.version || 'Not checked'}`);
    for (const [key, target] of keyValues) {
      const value = key === 'updates' ? updates?.automaticUpdates
        : cardFor(key)?.querySelector('.settings-value')?.textContent;
      setText(target, value || 'Loading…');
    }
  }
  function updateScrollOffset() {
    const offset = window.matchMedia('(max-width: 860px)').matches ? rail.getBoundingClientRect().height : 0;
    page.style.setProperty('--settings-sticky-offset', `${offset}px`);
  }
  function filter(query, section = '') {
    const searching = Boolean(query.trim());
    let matches = 0;
    for (const card of cards) {
      const key = card.dataset.setting, entry = entryFor(key);
      const match = available(card) && (searching || !section || entry.group === section) && matchesSetting(entry, query);
      card.classList.toggle('settings-filtered', !match);
      card.classList.remove('is-target');
      directoryItems.get(key).hidden = !available(card);
      if (taskItems.has(key)) taskItems.get(key).hidden = !available(card);
      if (match) matches++;
    }
    for (const [id, group] of groups) {
      const groupCards = cards.filter(card => entryFor(card.dataset.setting).group === id);
      const total = groupCards.filter(available).length;
      const shown = groupCards.filter(card => available(card) && !card.classList.contains('settings-filtered')).length;
      group.hidden = !(searching || section) || !shown;
      group.querySelectorAll('.settings-group').forEach(block => {
        block.hidden = ![...block.querySelectorAll('[data-setting]')].some(card => available(card) && !card.classList.contains('settings-filtered'));
      });
      directoryLists.get(id).parentElement.hidden = !total;
      const link = rail.querySelector(`[data-section="${id}"]`);
      link.querySelector('.settings-rail-count').textContent = String(searching ? shown : total);
      link.querySelector('.settings-rail-count').setAttribute('aria-label', `${searching ? shown : total} ${searching ? 'matching ' : ''}settings`);
    }
    for (const link of rail.querySelectorAll('.settings-rail-link')) {
      if (!searching && link.dataset.section === section) link.setAttribute('aria-current', 'page');
      else link.removeAttribute('aria-current');
    }
    overview.hidden = searching || Boolean(section);
    empty.hidden = matches > 0;
    clear.hidden = !searching;
    count.textContent = searching ? `${matches} settings match your search.` : section ? `${matches} settings in this section.` : '';
    syncSnapshot();
    return matches;
  }
  function clearSearch() {
    search.value = '';
    history.replaceState(null, '', settingsHash({ section: lastSection }));
    applyLocation(false);
    search.focus();
  }
  clear.addEventListener('click', clearSearch);
  search.addEventListener('keydown', event => {
    if (event.key === 'Escape' && search.value) { event.preventDefault(); clearSearch(); }
  });
  search.addEventListener('input', () => {
    history.replaceState(null, '', settingsHash({ section: lastSection, q: search.value }));
    applyLocation(false);
  });
  function applyLocation(focus = true) {
    if (!page.isConnected) return false;
    const params = new URLSearchParams(location.hash.split('?')[1] || '');
    const requestedKey = params.get('setting');
    const key = requestedKey === 'main-tracker' ? 'trackers' : requestedKey;
    const requestedSection = params.get('section');
    const card = cards.find(item => item.dataset.setting === key && available(item));
    const section = card ? entryFor(card.dataset.setting).group : groups.has(requestedSection) ? requestedSection : '';
    search.value = card ? '' : params.get('q') || '';
    if (!search.value || groups.has(requestedSection)) lastSection = section;
    const matches = filter(search.value, section);
    updateScrollOffset();
    if (card) {
      if (card.tagName === 'DETAILS') card.open = true;
      card.classList.add('is-target');
      count.textContent = `Showing ${entryFor(key).label}.`;
      if (focus) {
        const heading = card.querySelector('summary, h2');
        if (heading.tagName !== 'SUMMARY') heading.setAttribute('tabindex', '-1');
        heading.focus({ preventScroll: true });
        card.scrollIntoView({ block: 'start' });
      }
    } else if (search.value && matches === 1) {
      const match = cards.find(item => available(item) && !item.classList.contains('settings-filtered'));
      if (match.tagName === 'DETAILS') match.open = true;
    } else if (key && !search.value) {
      count.textContent = 'This setting is unavailable for this bot. Choose another setting or search.';
    } else if (focus && !search.value) {
      const target = section ? groups.get(section) : overview;
      target.querySelector('h2').focus({ preventScroll: true });
      page.scrollTop = 0;
    }
    return true;
  }
  const initialRoute = new URLSearchParams(location.hash.split('?')[1] || '');
  applyLocation(initialRoute.has('setting') || initialRoute.has('section'));
  const observer = new MutationObserver(records => {
    if (records.some(record => record.attributeName === 'hidden' && cards.includes(record.target))) applyLocation(false);
    else if (records.some(record => record.target.closest?.('.settings-value, .settings-mode-footer, .settings-status-card')
      || record.target.parentElement?.closest('.settings-value, .settings-mode-footer, .settings-status-card'))) syncSnapshot();
  });
  observer.observe(page, { attributes: true, childList: true, characterData: true, subtree: true, attributeFilter: ['hidden', 'class'] });
  const resize = new ResizeObserver(updateScrollOffset);
  resize.observe(rail);
  page.addEventListener('settings-overview-change', syncSnapshot);
  return { applyLocation, dispose: () => {
    observer.disconnect(); resize.disconnect();
    page.removeEventListener('settings-overview-change', syncSnapshot);
  } };
}

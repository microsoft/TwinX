// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const botStyles = `
.owner-ui {
  --bg:#f5f7fc; --paper:#fff; --text:#16223c; --sub:#516178; --line:#dee6f1; --quiet:#eff3fa; --quiet-hover:#e4ecf8;
  --edge:#cbd7e8; --blue:#1e4bd1; --brand:#2650d1; --brand-hover:#1d40b0; --brand-active:#173493; --on:#fff;
  --wash:#e8efff; --wash-hover:#dae5ff;
  --green:#0a6e4e; --amber:#964308; --purple:#6b38b4; --red:#ad2531; --tint-light:93%;
  --ctl-h:38px; --ctl-h-sm:32px; --ctl-r:9px; --ctl-r-sm:8px; --max-w:1120px;
  --ease:cubic-bezier(.2,0,0,1); --t:140ms var(--ease);
  --pad:clamp(16px,3.6vw,44px); --inset:24px; --ui:'Segoe UI Variable Text','Segoe UI',sans-serif;
  --head:'Segoe UI Variable Display','Segoe UI',sans-serif;
  background:var(--bg); color:var(--text); font:400 15px/1.4 var(--ui);
}
[data-theme=dark] .owner-ui {
  color-scheme:dark; --bg:#10181d; --paper:#172228; --text:#eef6f6; --sub:#a9bbc2; --line:#2e3c45;
  --quiet:#213039; --quiet-hover:#2a3c47; --edge:#3c505a;
  --blue:#8ce4c7; --brand:#7ce2c1; --brand-hover:#65d6b1; --brand-active:#50c8a1; --on:#0d2923;
  --wash:#203b36; --wash-hover:#284943;
  --green:#7bdfb3; --amber:#ffbc81; --purple:#d1b5ff; --red:#ffaca7; --tint-light:24%;
}
.owner-ui *, .owner-ui *::before, .owner-ui *::after { box-sizing:border-box }
.owner-ui [hidden] { display:none!important }
.owner-ui :focus-visible { outline:3px solid var(--blue); outline-offset:2px }
.owner-ui .sr-only { position:absolute; clip-path:inset(50%); width:1px; height:1px; overflow:hidden; white-space:nowrap }
.bot-workspace :is(h2,h3,p,dd) { margin:0 }
.bot-workspace :is(h2,h3,b,strong) { color:var(--text); font-weight:610 }
.bot-workspace h2 { font:680 32px/1.16 var(--head); letter-spacing:-1.15px; overflow-wrap:anywhere }
.bot-workspace h3 { font:625 17px/1.4 var(--ui); letter-spacing:-.26px }
.owner-ui :is(.muted,.help,.cell-sub,small) { font-size:14px; font-weight:400; color:var(--sub) }
.owner-ui :where(a) { color:var(--blue); text-underline-offset:3px; transition:color var(--t),background-color var(--t),border-color var(--t) }

/* Unified interaction primitives: styled by semantic role, not raw tag */
.owner-ui :where(.btn,button[type=submit]:not([class]),button:not([type]):not([class])):not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)) {
  display:inline-flex; align-items:center; justify-content:center; gap:7px; padding:0 16px;
  min-height:var(--ctl-h); font:590 14.5px/1.25 var(--ui); border:1px solid transparent; border-radius:var(--ctl-r);
  background:var(--brand); color:var(--on); text-decoration:none; cursor:pointer; white-space:nowrap;
  transition:background-color var(--t),border-color var(--t),color var(--t),box-shadow var(--t),transform 90ms var(--ease),opacity var(--t);
}
.owner-ui :where(.btn,button[type=submit]:not([class]),button:not([type]):not([class])):not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):hover {
  background:var(--brand-hover); text-decoration:none;
}
.owner-ui :where(.btn,button[type=submit]:not([class]),button:not([type]):not([class])):not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):active {
  background:var(--brand-active); transform:translateY(.5px) scale(.985);
}
.owner-ui :is(.btn-neutral,.btn-warn,.btn-danger):not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)) {
  display:inline-flex; align-items:center; justify-content:center; gap:7px; padding:0 15px;
  min-height:var(--ctl-h); font:560 14.5px/1.25 var(--ui); border-radius:var(--ctl-r);
  background:var(--paper); color:var(--text); border:1px solid var(--edge); text-decoration:none; cursor:pointer; white-space:nowrap;
  transition:background-color var(--t),border-color var(--t),color var(--t),box-shadow var(--t),transform 90ms var(--ease),opacity var(--t);
}
.owner-ui .btn-neutral:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):hover {
  background:var(--quiet); border-color:color-mix(in srgb,var(--blue) 32%,var(--edge)); text-decoration:none;
}
.owner-ui .btn-neutral:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):active {
  background:var(--quiet-hover); transform:translateY(.5px) scale(.985);
}
.owner-ui .btn-warn:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)) {
  color:var(--amber); border-color:color-mix(in srgb,var(--amber) 36%,var(--line));
}
.owner-ui .btn-warn:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):hover {
  background:color-mix(in srgb,var(--amber) 10%,var(--paper)); border-color:color-mix(in srgb,var(--amber) 52%,var(--line)); text-decoration:none;
}
.owner-ui .btn-warn:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):active {
  background:color-mix(in srgb,var(--amber) 16%,var(--paper)); transform:translateY(.5px) scale(.985);
}
.owner-ui .btn-danger:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)) {
  color:var(--red); border-color:color-mix(in srgb,var(--red) 40%,var(--line));
}
.owner-ui .btn-danger:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):hover {
  background:color-mix(in srgb,var(--red) 10%,var(--paper)); border-color:color-mix(in srgb,var(--red) 58%,var(--line)); text-decoration:none;
}
.owner-ui .btn-danger:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)):not(:disabled):active {
  background:color-mix(in srgb,var(--red) 16%,var(--paper)); transform:translateY(.5px) scale(.985);
}
.owner-ui .btn-ghost {
  display:inline-flex; align-items:center; justify-content:center; gap:6px; padding:0 10px;
  min-height:var(--ctl-h-sm); font:530 13.5px/1.25 var(--ui); border:1px solid transparent; border-radius:var(--ctl-r-sm);
  background:transparent; color:var(--sub); text-decoration:none; cursor:pointer; white-space:nowrap;
  transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.owner-ui .btn-ghost:not(:disabled):hover { background:var(--quiet); color:var(--text); text-decoration:none }
.owner-ui .btn-ghost:not(:disabled):active { background:var(--quiet-hover); transform:translateY(.5px) scale(.985) }
.owner-ui .btn-sm:not(:where(.hb-book *,.tg-lightbox *,.monaco-editor *)) {
  min-height:var(--ctl-h-sm); padding:0 11px; font-size:13.5px; border-radius:var(--ctl-r-sm);
}
.owner-ui :is(button,.btn):disabled { cursor:not-allowed; opacity:.5 }
.owner-ui button.btn-loading, .owner-ui button.btn-loading:disabled { position:relative; padding-left:32px; opacity:0.75; cursor:progress }
.owner-ui button.btn-loading::before { content:''; position:absolute; left:12px; top:50%; width:12px; height:12px; margin-top:-6px; border:2px solid currentColor; border-right-color:transparent; border-radius:50%; animation:btn-spin .7s linear infinite }
.owner-ui :is(input[type=text],input[type=search],input[type=file],select) {
  font:inherit; border:1px solid var(--edge); padding:9px 13px; border-radius:var(--ctl-r); color:var(--text); background:var(--paper); max-width:100%;
  transition:border-color var(--t),box-shadow var(--t),background-color var(--t);
}
.owner-ui input { accent-color:var(--blue) }
.owner-ui :is(pre,code) { color:var(--text); background:var(--quiet); border-color:var(--line); overflow-wrap:anywhere; white-space:pre-wrap }
.owner-ui .glyph,.owner-ui .bot-action>svg,.owner-ui .bot-state svg { flex:none; width:19px; height:19px }
.owner-ui :where(.owner-head,.owner-brand,.owner-head nav,.owner-head nav a,.owner-links,.themes,.profile,
  .list-title,.list-tools-owner,.bot-filters,.bot-search,.rail-head,.rail-head a,.rail-item,.agent-state,.bot-hero,
  .bot-state,.bot-state a,.bot-action,.name-row,.teams-preview,.form-actions,.bot-resources,.bot-avatar,.bot-footer) {
  display:flex; align-items:center; gap:9px;
}
.owner-ui .owner-head { background:var(--paper); padding:0 max(var(--pad),calc((100vw - var(--max-w))/2)); height:70px;
  gap:clamp(13px,2.42vw,32px); border-bottom:1px solid var(--line); justify-content:start }
.owner-ui .owner-brand { color:var(--text); font:700 21px var(--head); letter-spacing:-.7px; gap:11px; margin-right:12px; white-space:nowrap }
.owner-ui .owner-brand:hover { text-decoration:none; opacity:.88 }
.owner-brand small { letter-spacing:0; font-size:12px; color:var(--amber); border:1px solid var(--line); border-radius:6px; padding:1px 5px }
.owner-ui .owner-head nav { height:100%; gap:26px }
.owner-head nav a { height:100%; color:var(--sub); font-weight:580; position:relative; text-decoration:none }
.owner-head nav a:hover { color:var(--text); text-decoration:none }
.owner-head nav a[aria-current] { color:var(--blue) }
.owner-head nav a[aria-current]::after { content:''; position:absolute; inset:auto 0 -1px; height:3px; background:currentColor; border-radius:3px 3px 0 0 }
.owner-ui .owner-links { margin-left:auto; gap:6px }
.owner-links a { font-size:14px; font-weight:540; color:var(--sub); padding:6px 10px; border-radius:var(--ctl-r-sm); text-decoration:none }
.owner-links a:hover { color:var(--text); background:var(--quiet); text-decoration:none }
.owner-links a[aria-current] { color:var(--blue); font-weight:620; background:var(--wash) }
.owner-head .themes { gap:2px; padding:4px; border-radius:26px; background:var(--quiet) }
.owner-head .themes button,.owner-head .profile {
  display:inline-flex; align-items:center; justify-content:center;
  padding:6px 11px; min-height:30px; gap:6px; font:540 13px/1.2 var(--ui); border:0; border-radius:22px; color:var(--sub); background:none; cursor:pointer;
  transition:background-color var(--t),color var(--t),box-shadow var(--t),transform 90ms var(--ease);
}
.owner-head .themes button:hover { color:var(--text) }
.owner-head .themes button:active,.owner-head .profile:active { transform:scale(.97) }
.themes button[aria-pressed=true] { background:var(--paper); color:var(--text); box-shadow:0 1px 4px #101e3726 }
.themes .glyph,.profile .glyph { width:16px; height:16px }
.owner-head .profile { padding:2px 4px 2px 2px }
.owner-head .profile:hover { background:var(--quiet); color:var(--text) }
.owner-head .profile b { width:36px; height:36px; border-radius:50%; display:grid; place-items:center; background:var(--wash); color:var(--blue); font-size:14px }
#portal-menu { inset:61px max(var(--pad),calc((100vw - var(--max-w))/2)) auto auto; margin:0; background:var(--paper); color:var(--text);
  padding:10px; width:min(285px,92vw); border:1px solid var(--line); border-radius:13px; box-shadow:0 12px 34px #101e3729; overflow-wrap:anywhere }
#portal-menu :is(b,small,a,button) { display:block; padding:8px 12px; text-align:left; font-size:14px }
#portal-menu :is(a,button) { color:var(--text); background:none; width:100%; border:0; text-transform:capitalize; border-radius:var(--ctl-r-sm); cursor:pointer; transition:background-color var(--t),color var(--t) }
#portal-menu :is(a,button):hover { background:var(--quiet); text-decoration:none }
#portal-menu .portal-link-url { text-transform:none; color:var(--blue) }
.owner-ui .bot-workspace { max-width:calc(var(--max-w) + 2 * var(--pad)); margin:26px auto 0; padding:0 var(--pad) 36px }
.bot-workspace :is(.bot-page,.bot-page>div,.rail-copy,.bot-list,.bot-hero>div,.bot-action>div) { min-width:0; overflow-wrap:anywhere }
.bot-page { transition:opacity 120ms var(--ease) }
.bot-page[data-loading=true] { opacity:.58; pointer-events:none }
.bot-page.panel-enter>div { animation:panel-in 150ms var(--ease) }
@keyframes panel-in { from { opacity:0; transform:translateY(3px) } to { opacity:1; transform:none } }
.owner-ui :is(.bot-surface,.bot-rail,.table-scroll,.card) {
  border:1px solid var(--line); border-radius:16px; background:var(--paper); box-shadow:0 3px 15px #18284004;
}
.owner-ui .bot-avatar { position:relative; display:inline-grid; place-items:center; width:36px; height:36px; flex:none; isolation:isolate }
.bot-avatar::before { content:''; position:absolute; z-index:-1; inset:-7px -86px -7px -8px; border-radius:11px;
  background:linear-gradient(103deg,hsl(var(--hue,222) var(--tint-sat,22%) var(--tint-light)),transparent 96%);
  transition:opacity var(--t);
}
.bot-name a,.rail-copy,.bot-hero>div,.teams-preview>div { position:relative }
.teams-preview .bot-avatar:before { right:-24px }
.owner-ui .bot-avatar :is(img,canvas) { width:100%; height:100%; object-fit:contain; background:none; border-radius:10px }
.owner-ui .bot-avatar[data-icon-kind=framed] :is(img,canvas) {
  object-fit:cover; border-radius:26%; background:var(--paper);
  box-shadow:0 1px 3px rgba(16,30,55,.1),0 0 0 1px color-mix(in srgb,var(--line) 85%,transparent);
}
[data-theme=dark] .owner-ui .bot-avatar[data-icon-kind=framed][data-icon-bg=light] :is(img,canvas) {
  box-shadow:0 2px 6px rgba(0,0,0,.35),0 0 0 1px rgba(255,255,255,.16);
}
.owner-ui .agent-state { color:var(--sub); gap:8px; font-weight:570; font-size:14px; white-space:nowrap }
.agent-state.online { color:var(--green) }.agent-state.offline { color:var(--amber) }.agent-state.new { color:var(--purple) }
.agent-state:is(.online,.offline,.new)::before { content:''; width:8px; height:8px; flex:none; border-radius:50%; background:currentColor }
.agent-state.online::before { animation:pulse-online 2.4s ease-out infinite }
@keyframes pulse-online {
  0% { box-shadow:0 0 0 0 color-mix(in srgb,var(--green) 52%,transparent) }
  70% { box-shadow:0 0 0 6px color-mix(in srgb,var(--green) 0%,transparent) }
  100% { box-shadow:0 0 0 0 transparent }
}
.agent-state.offline::before { background:none; border:2px solid }.agent-state.new::before { border-radius:2px; transform:rotate(45deg); width:7px; height:7px }
.bot-workspace :is(.badge,.pill,.ver,.upd) { background:none; color:var(--sub); border:none; padding:0; font:400 14px/1.4 var(--ui) }
.bot-workspace :is(.badge.disabled,.badge.offline,.badge.pending,.upd-arrow) { color:var(--amber) }
.bot-workspace .badge.preview { color:var(--purple) }
.bot-workspace .list-title { min-height:53px; justify-content:space-between; margin-bottom:19px }
.list-title h2 { font-size:35px }
.list-title h2 small { margin-left:7px; font-size:20px; letter-spacing:0; vertical-align:3px }
.bots-refresh-status {
  display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px 12px;
  margin-bottom:14px; padding:8px 12px; border-radius:var(--ctl-r-sm); font-size:13.5px; line-height:1.35;
  background:color-mix(in srgb,var(--amber) 9%,var(--paper));
  border:1px solid color-mix(in srgb,var(--amber) 34%,var(--line));
  color:var(--amber);
}
.bots-refresh-status[data-kind=auth] {
  background:color-mix(in srgb,var(--red) 9%,var(--paper));
  border-color:color-mix(in srgb,var(--red) 36%,var(--line));
  color:var(--red);
}
.bots-refresh-status button {
  padding:3px 10px; min-height:28px; font:560 13px/1.2 var(--ui); border-radius:6px;
  background:var(--paper); color:inherit; border:1px solid currentColor; cursor:pointer;
}
.bots-refresh-status button:hover { background:var(--quiet) }
.list-tools-owner { min-height:42px; margin-bottom:16px; justify-content:space-between; flex-wrap:wrap }
.bot-workspace .bot-filters { gap:5px; flex-wrap:wrap }
.owner-ui .bot-filters button {
  display:inline-flex; align-items:center; gap:8px; min-height:36px; padding:0 13px; border:0; border-radius:var(--ctl-r);
  color:var(--sub); font:550 14px/1.2 var(--ui); background:transparent; cursor:pointer;
  transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.bot-filters button:hover,.bot-list [data-sort-created]:hover,.rail-item:hover { background:var(--quiet) }
.bot-filters button:active,.bot-list [data-sort-created]:active,.rail-item:active { background:var(--quiet-hover); transform:scale(.988) }
.bot-filters .agent-state { color:var(--sub) }
.bot-filters .online:before { color:var(--green) }.bot-filters .offline:before { color:var(--amber) }.bot-filters .new:before { color:var(--purple) }
.owner-ui .bot-filters button[aria-pressed=true] { color:var(--blue); background:var(--wash) }
.bot-filters [aria-pressed=true] .agent-state { color:var(--blue) }
.bot-search { height:var(--ctl-h); font-size:14px; width:238px; padding:0 12px; background:var(--paper); color:var(--sub);
  border:1px solid var(--edge); border-radius:10px; margin:0; transition:border-color var(--t),box-shadow var(--t) }
.bot-search:focus-within { border-color:var(--blue); box-shadow:0 0 0 3px var(--wash) }
.bot-search input[type=search] { font-weight:400; min-width:0; width:100%; border:0; outline:none; padding:0; color:var(--text) }
.bot-search input::placeholder { color:var(--sub) }
.bot-workspace .owner-bots { min-width:920px; margin:0; background:var(--paper); border:0; border-radius:0; font-variant-numeric:tabular-nums }
.bot-list .owner-bots :is(th,td) { padding:7px 12px; font-size:14px; text-align:left; border-color:var(--line); overflow-wrap:anywhere }
.bot-list .owner-bots :is(th,td):first-child { padding-left:20px; width:21%; max-width:280px }
.bot-list .owner-bots :is(th,td):last-child { padding-right:20px; text-align:right }
.bot-list .owner-bots th { height:44px; background:var(--quiet); color:var(--sub); font-weight:580 }
.bot-list .owner-bots td { height:63px }
.bot-list .owner-bots td:nth-child(3) { max-width:200px }
.bot-list .owner-bots tbody tr { transition:background-color var(--t) }
.bot-list .owner-bots tbody tr:hover { background:color-mix(in srgb,var(--wash) 36%,var(--paper)) }
.bot-list .owner-bots .bot-name { gap:16px }
.bot-list .owner-bots .bot-name a { color:var(--text); font-weight:620; font-size:16px; letter-spacing:-.22px; text-decoration:none }
.bot-list .owner-bots .bot-name a:hover { color:var(--blue); text-decoration:none }
.bot-list .owner-bots .cell-sub { margin:2px 0 0 16px; font-size:12.5px }
.bot-list button[data-sort-created] {
  display:inline-flex; align-items:center; gap:4px; padding:4px 7px; margin-left:-7px; min-height:28px; border:0; border-radius:6px;
  white-space:nowrap; font:580 14px/1.2 var(--ui); color:inherit; background:none; cursor:pointer;
  transition:background-color var(--t),color var(--t);
}
.bot-list [data-sort-created] .glyph { width:15px; transition:transform var(--t) }
.bot-list [aria-sort=descending] .glyph { transform:rotate(180deg) }
.bot-list [data-agent-version-cell] { display:flex; align-items:center; flex-wrap:wrap; gap:5px; max-width:170px }
.bot-list .owner-bots :is(th,td):nth-child(5) { min-width:108px }
.bot-list [data-agent-update-cell] .btn-sm { font-size:13px; color:var(--blue); background:none; border:none; padding:2px 6px; min-height:26px; text-decoration:underline; text-underline-offset:3px }
.bot-list [data-agent-update-cell] .btn-sm:hover { background:var(--wash) }
.bot-list :is(.upd-ok,.upd-dash,.created-label,.upd-arrow) { display:none }
.bot-list .ver { color:var(--text); white-space:normal; font-variant-numeric:tabular-nums }
.bot-list .owner-bots .actions { gap:6px }
.owner-ui :is(.open-console,.setup-link) {
  display:inline-flex; gap:6px; align-items:center; justify-content:center; min-height:var(--ctl-h-sm); padding:0 12px;
  font:580 13.5px/1.25 var(--ui); background:var(--wash); color:var(--blue); border-radius:var(--ctl-r-sm); text-decoration:none; cursor:pointer;
  transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.owner-ui .open-console:hover { background:var(--wash-hover); text-decoration:none }
.owner-ui .setup-link { color:var(--amber); background:color-mix(in srgb,currentColor 9%,var(--paper)) }
.owner-ui .setup-link:hover { background:color-mix(in srgb,currentColor 16%,var(--paper)); text-decoration:none }
.bot-workspace :is([data-roster-item=new],.bot-state:has(.new)) .setup-link { color:var(--purple) }
.owner-ui :is(.open-console,.setup-link):active { transform:translateY(.5px) scale(.985) }
.owner-ui :is(.open-console,.setup-link) .glyph { width:16px; height:16px }
.owner-ui .owner-bots .actions :is(.row-icon-btn,.presence-bell) {
  display:inline-flex; align-items:center; justify-content:center;
  width:32px; height:32px; min-height:0; margin:0; padding:0; background:none; border:0; border-radius:var(--ctl-r-sm); color:var(--sub);
  transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.owner-ui .owner-bots .actions :is(.row-icon-btn,.presence-bell) svg { width:19px; height:19px }
.owner-ui .owner-bots .actions :is(.row-icon-teams,.presence-bell:has(:checked)) { color:var(--blue) }
.owner-ui .owner-bots .actions :is(.row-icon-btn,.presence-bell):not(:disabled):hover { background:var(--wash); color:var(--blue) }
.owner-ui .owner-bots .actions :is(.row-icon-btn,.presence-bell):not(:disabled):active { transform:scale(.93) }
.list-controls-right { display:flex; align-items:center; gap:10px; flex-wrap:wrap }
.view-switch { display:inline-flex; align-items:center; gap:2px; padding:3px; border-radius:10px; background:var(--quiet); border:1px solid var(--line); height:var(--ctl-h) }
.view-switch button {
  display:inline-flex; align-items:center; gap:5px; height:30px; padding:0 10px; border:0; border-radius:7px;
  background:transparent; color:var(--sub); font:550 13px/1 var(--ui); cursor:pointer;
  transition:background-color var(--t),color var(--t),box-shadow var(--t),transform 90ms var(--ease);
}
.view-switch button .glyph { width:15px; height:15px }
.view-switch button:hover { color:var(--text) }
.view-switch button:active { transform:scale(.97) }
.view-switch button[aria-pressed=true] { background:var(--paper); color:var(--blue); box-shadow:0 1px 3px #101e371f }
.bot-list[data-view=cards] .table-scroll { display:none }
.bot-list:not([data-view=cards]) .bot-cards { display:none }
.bot-cards { display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:18px }
.bot-card {
  display:flex; flex-direction:column; border:1px solid var(--line); border-radius:16px; background:var(--paper);
  box-shadow:0 3px 14px #18284006; overflow:visible;
  transition:border-color var(--t),box-shadow var(--t),transform var(--t);
}
.bot-card:hover { border-color:color-mix(in srgb,var(--blue) 36%,var(--line)); box-shadow:0 8px 24px #1828400f; transform:translateY(-1px) }
.bot-card-head {
  position:relative; display:flex; align-items:center; gap:15px; padding:20px 18px 18px; border-radius:15px 15px 0 0;
  background:linear-gradient(112deg,hsl(var(--hue,222) var(--tint-sat,24%) var(--tint-light)),transparent 76%);
}
.bot-card-head .bot-avatar { width:52px; height:52px }
.bot-card-head .bot-avatar::before { display:none }
.bot-card-meta { flex:1; min-width:0 }
.bot-card-title { display:block; color:var(--text); font:640 16.5px/1.3 var(--ui); letter-spacing:-.25px; text-decoration:none; white-space:nowrap; overflow:hidden; text-overflow:ellipsis }
.bot-card-title:hover { color:var(--blue); text-decoration:none }
.bot-card-sub { display:flex; align-items:center; flex-wrap:wrap; gap:6px; margin-top:4px }
.bot-card-sub .badge { font-size:12px }
.card-menu { position:relative; align-self:flex-start; margin:-4px -4px 0 0 }
.card-menu summary {
  list-style:none; display:inline-grid; place-items:center; width:30px; height:30px; border-radius:8px; color:var(--sub); cursor:pointer;
  transition:background-color var(--t),color var(--t);
}
.card-menu summary::-webkit-details-marker { display:none }
.card-menu summary:hover,.card-menu[open] summary { background:color-mix(in srgb,var(--paper) 75%,var(--quiet)); color:var(--text) }
.card-menu-list {
  position:absolute; right:0; top:34px; z-index:20; min-width:196px; padding:6px; border:1px solid var(--line); border-radius:12px;
  background:var(--paper); box-shadow:0 12px 28px #101e3726; display:flex; flex-direction:column; gap:2px;
}
.card-menu-list :is(a,button) {
  display:flex; align-items:center; gap:9px; width:100%; padding:8px 10px; border:0; border-radius:8px; background:none;
  color:var(--text); font:500 13.5px/1.3 var(--ui); text-align:left; text-decoration:none; cursor:pointer;
  transition:background-color var(--t),color var(--t);
}
.card-menu-list :is(a,button):hover { background:var(--quiet); color:var(--blue); text-decoration:none }
.card-menu-list :is(a,button):disabled { opacity:.5; cursor:not-allowed }
.card-menu-list svg { width:16px; height:16px; color:var(--sub); flex:none }
.bot-card-foot {
  display:flex; align-items:center; justify-content:space-between; gap:10px; padding:13px 18px;
  border-top:1px solid var(--line); margin-top:auto;
}
.bot-card-action {
  display:inline-flex; align-items:center; gap:6px; font:580 14px/1.25 var(--ui); text-decoration:none; color:var(--blue);
  padding:4px 8px; margin-left:-8px; border-radius:7px; transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.bot-card-action:hover { background:var(--wash); text-decoration:none }
.bot-card-action:active { transform:translateY(.5px) scale(.985) }
.bot-card-action.offline { color:var(--amber) }
.bot-card-action.offline:hover { background:color-mix(in srgb,var(--amber) 11%,var(--paper)) }
.bot-card-action.new { color:var(--purple) }
.bot-card-action.new:hover { background:color-mix(in srgb,var(--purple) 11%,var(--paper)) }
.bot-card-action .glyph { width:15px; height:15px }
.bot-card-ver { display:flex; align-items:center; gap:6px; font:500 13px/1.2 ui-monospace,SFMono-Regular,Consolas,monospace; color:var(--sub) }
.bot-card-ver .btn-sm { font-family:var(--ui); min-height:26px; padding:0 8px; font-size:12.5px }
.bot-empty { color:var(--sub); text-align:center; padding:24px }
.owner-ui .nt-ticker { background:none; border:0; padding:12px 0; margin:0; color:var(--sub) }
.owner-ui .nt-ticker :is(a,.nt-ticker-label) { color:var(--blue); font-size:13px; font-weight:500 }
.owner-ui .bot-workspace.split { display:grid; grid-template-columns:clamp(260px,26vw,336px) minmax(0,1fr); gap:clamp(18px,2.5vw,32px); align-items:start }
.bot-workspace .bot-rail { padding:10px; position:sticky; top:16px; min-width:0 }
.bot-rail summary { display:none }.bot-rail .rail-head { padding:0 5px 6px; height:49px; justify-content:space-between }
.bot-rail .rail-head a { color:var(--text); font-weight:640; font-size:18px; letter-spacing:-.4px; padding:6px 8px; border-radius:var(--ctl-r-sm); text-decoration:none }
.bot-rail .rail-head a:hover { background:var(--quiet); text-decoration:none }
.bot-rail .rail-head a:last-child { color:var(--sub) }
.bot-rail .rail-head a[aria-current] { background:var(--wash); color:var(--blue) }
.bot-rail .bot-search { margin:4px 4px 12px; width:auto }
.rail-list { max-height:calc(100dvh - 240px); min-height:150px; overflow:auto; scrollbar-width:thin }
.bot-rail .rail-item { min-height:67px; gap:12px; color:var(--text); text-decoration:none; padding:7px 11px; border-radius:11px; border:1px solid transparent;
  transition:background-color var(--t),border-color var(--t),color var(--t),transform 90ms var(--ease) }
.rail-item:focus-visible { outline-offset:-3px }
.rail-item .rail-copy { flex:1 }
.rail-copy>b { display:block; font-size:16px; font-weight:620; letter-spacing:-.22px; white-space:nowrap; text-overflow:ellipsis; overflow:hidden }
.rail-copy>span { display:flex; align-items:center; flex-wrap:wrap; gap:2px 6px; margin-top:2px }
.rail-copy .agent-state,.rail-item .age { font-size:13px; font-weight:510 }
.rail-copy .badge { font-size:12px }.rail-item .age { color:var(--sub) }
.rail-item[aria-current] { border-color:color-mix(in srgb,var(--blue) 48%,var(--line)); background:color-mix(in srgb,var(--wash) 68%,var(--paper)) }
.rail-item[aria-current] :is(b,.glyph) { color:var(--blue) }
.rail-item[aria-current] .bot-avatar:before { opacity:.4 }
.rail-item:not([aria-current])>.glyph,.rail-item[aria-current] .age { display:none }
.bot-workspace .bot-hero { min-height:82px; gap:16px; margin-bottom:20px; padding:0 var(--inset) 0 14px }
.bot-hero>div:first-of-type { flex:1 }.bot-hero h2 { margin-bottom:5px }.bot-hero h2:focus { outline:none }
.bot-hero>.bot-avatar,.bot-hero>.new-icon { width:60px; height:60px }
.bot-hero>.bot-avatar:before { inset:-11px -144px -11px -14px; border-radius:18px }
.bot-overview { position:relative }
.bot-overview .bot-hero { padding-right:144px }
.bot-overview #bot-info>summary { position:absolute; right:4px; top:21px; cursor:pointer }
.bot-overview #bot-info[open] .bot-surface { padding-block:18px; margin-bottom:20px }
.bot-overview #bot-info dl { margin:0 }
.owner-ui summary { cursor:pointer }
.bot-page :is(.bot-action,.btn,.provision>summary,.bot-resources>details>summary) { list-style:none }
.bot-page :is(.bot-action,.btn,.provision>summary,.bot-resources>details>summary)::-webkit-details-marker { display:none }
.bot-page details>summary>.glyph:last-child { transition:transform var(--t) }
.bot-page details[open]>summary>.glyph:last-child { transform:rotate(180deg) }
.new-icon { flex:none; display:grid; place-items:center; color:var(--blue); background:var(--wash); border-radius:16px }
.new-icon .glyph { width:31px; height:31px }
.bot-surface { padding:0 var(--inset); overflow-wrap:anywhere }
.owner-ui .name-row { padding:25px 0; gap:30px }
.name-row>div:first-child { flex:1; min-width:0 }
.owner-ui .name-row label { display:block; margin:0 0 10px; font-size:17px; font-weight:625 }
.name-row :is(#displayName,#editDisplayName) { font-size:16px; padding:11px 14px }
.owner-ui .current-icons { flex-wrap:wrap }
.current-icons img { border-radius:8px }
.current-icons img+img { background:#26344c; padding:4px; box-sizing:content-box }
.name-row .help { margin:8px 0 0 }
.name-row .teams-preview { width:39%; gap:14px; border-left:1px solid var(--line); padding:12px 0 12px 32px }
.teams-preview .bot-avatar { width:52px; height:52px }
.teams-preview b { font-size:18px; letter-spacing:-.2px }
.bot-surface :is(.icon-section,.provision) { border-top:1px solid var(--line); padding:24px 0; margin:0 }
.owner-ui .icon-mode-toggle { gap:12px 26px; margin:18px 0 20px }
.owner-ui .icon-mode-toggle label { font-size:15px; font-weight:450; margin:0; cursor:pointer; transition:color var(--t) }
.owner-ui .icon-mode-toggle label:has(:checked) { color:var(--blue); font-weight:580 }
.owner-ui .preset-grid { grid-template-columns:repeat(8,minmax(0,1fr)); gap:11px }
.owner-ui .preset-thumb { position:relative; display:grid; place-items:center; height:74px; background:var(--paper); color:var(--text); border:1px solid var(--line); padding:5px; border-radius:12px; cursor:pointer;
  transition:border-color var(--t),background-color var(--t),transform 90ms var(--ease) }
.owner-ui .preset-thumb img { max-width:100%; width:49px; height:auto; max-height:49px; object-fit:contain; border-radius:10px }
.owner-ui .preset-thumb:hover,.owner-ui .preset-thumb.selected { border-color:var(--blue); background:var(--wash) }
.owner-ui .preset-thumb:active { transform:scale(.95) }
.owner-ui .preset-thumb.selected:after { content:'✓'; position:absolute; top:2px; right:2px; width:17px; line-height:17px; font-size:12px; color:var(--on); background:var(--brand); border-radius:50% }
.owner-ui :is(.preset-preview,.preset-filters,.avatar-actions) { flex-wrap:wrap }
.owner-ui .preset-pane:not([hidden]) { display:flex; flex-wrap:wrap; align-items:center; gap:12px }
.preset-pane>.preset-grid,.preset-more:has(.preset-more-body:not([hidden])) { flex-basis:100%; min-width:0 }
.owner-ui .preset-pane .preset-preview { margin:0 0 0 auto; gap:10px }
.preset-pane .preset-preview img { width:30px; height:30px }
.owner-ui .preset-more { margin:0 }.owner-ui .preset-more-toggle { border:none; background:none; font-size:14px; padding:4px 8px; margin-left:-8px; min-height:32px; color:var(--blue) }
.owner-ui .preset-more-toggle:hover { background:var(--wash); border-color:transparent }
.bot-editor .preset-pane .preset-preview { display:none }
.bot-surface .provision { padding:16px 0 }.provision p { color:var(--sub); margin-top:8px }
.provision summary { display:flex; align-items:center; justify-content:space-between; font-weight:550; padding:6px 8px; margin:-6px -8px; border-radius:var(--ctl-r-sm); transition:background-color var(--t),color var(--t) }
.provision summary:hover { background:var(--quiet); color:var(--blue) }
.owner-ui .bot-editor form>.help { margin-top:15px }
.bot-surface .bot-state { min-height:101px; padding:20px 0; gap:20px; justify-content:space-between }
.bot-state .agent-state { font-size:21px; font-weight:620; letter-spacing:-.35px }
.bot-state p { color:var(--sub); font-size:14px; margin-top:4px }
.bot-state a { white-space:nowrap }
.runtime { display:grid; grid-template-columns:1.2fr 1.23fr .85fr; padding:19px 0 21px; border-top:1px solid var(--line) }
.runtime>div { font-size:14px; color:var(--sub); min-width:0; padding-right:10px }
.runtime>div+div { padding-left:24px; border-left:1px solid var(--line) }
.runtime strong { display:block; font-size:16px; margin-top:5px }.runtime code { background:none; font:inherit; color:inherit; padding:0 }
.runtime .badge { font-size:13px }.runtime .badge.online { display:none }
.bot-detail .bot-section { margin-top:20px }
.bot-section h3 { margin-bottom:11px }
.bot-section .bot-action { position:relative; min-height:58px; gap:13px; padding:11px 0; color:var(--text); font-weight:550; text-decoration:none }
.bot-section .bot-action+.bot-action,.bot-section #management,.bot-section summary+.bot-action { border-top:1px solid var(--line) }
.bot-section :is(summary,a).bot-action,.bot-section .install-action:has(a.btn-teams-add) {
  margin-inline:-12px; padding:11px 12px; border-radius:10px; cursor:pointer;
  transition:background-color var(--t),color var(--t),transform 90ms var(--ease);
}
.bot-section :is(summary,a).bot-action:hover,.bot-section .install-action:has(a.btn-teams-add):hover {
  background:var(--quiet); color:var(--blue); text-decoration:none;
}
.bot-section :is(summary,a).bot-action:active,.bot-section .install-action:has(a.btn-teams-add):active {
  background:var(--quiet-hover); transform:scale(.994);
}
.bot-section #management[open]>summary>.glyph:last-child { transform:rotate(90deg) }
.bot-section .preference p:empty { display:none }
.bot-action>svg { color:var(--sub); transition:color var(--t) }
.bot-section :is(summary,a).bot-action:hover>svg,.bot-section .install-action:has(a.btn-teams-add):hover .btn-teams-icon { color:var(--blue) }
.bot-action>small,.bot-action>form,.bot-action>svg:last-child { margin-left:auto }
.bot-action>small+svg:last-child { margin-left:0 }
.bot-section .bot-action>div { flex:1; min-width:0 }
.bot-section .bot-action p,.bot-section .help { color:var(--sub); font-size:14px; font-weight:410; margin:3px 0 0 }
.bot-section .install-action .btn-teams-add {
  font:inherit; min-height:0; padding:0; gap:13px; color:var(--text); background:none; border:none; text-align:left; justify-content:start; box-shadow:none; transform:none;
}
.bot-section .install-action .btn-teams-add:is(:hover,:active,:focus,:disabled) {
  background:none; border:none; color:var(--text); box-shadow:none; transform:none;
}
.bot-section .install-action:has(a.btn-teams-add):hover .btn-teams-add { color:var(--blue) }
.bot-section .install-action a.btn-teams-add::after { content:''; position:absolute; inset:0 }
.install-action .btn-teams-icon { color:var(--sub); width:19px; height:19px; transition:color var(--t) }
.bot-section .preference .presence-bell { order:1; width:36px; height:22px; border-radius:12px; border:none; background:var(--sub); margin:0; flex:none; transition:background-color var(--t) }
.bot-section .preference .presence-bell svg { display:none }
.bot-section .preference .presence-bell:after { content:''; position:absolute; top:3px; left:3px; width:16px; height:16px; border-radius:50%; background:var(--paper); transition:left var(--t) }
.bot-section .preference .presence-bell:has(:checked) { background:var(--brand) }
.bot-section .preference .presence-bell:has(:checked):after { left:17px }
.bot-section .preference .presence-bell:has(:focus-visible) { outline:3px solid var(--blue); outline-offset:3px }
.bot-section dl { display:grid; grid-template-columns:147px 1fr; gap:13px; margin:16px 0 14px }
.bot-section dt,.bot-section .pill { color:var(--sub); font-size:15px }
.bot-section dd { min-width:0 }
.bot-detail .bot-resources { margin-top:15px; gap:6px 14px; flex-wrap:wrap; font-size:14px }
.bot-resources details { scroll-margin-top:18px; min-width:0; overflow-wrap:anywhere }
.bot-resources details:not([open]) { padding:0; margin:0; background:none; border:0; box-shadow:none }
.bot-resources details[open] { flex-basis:100%; margin:0; font-size:15px }
.bot-resources details[open]>summary { margin-bottom:16px }
.bot-resources>details>summary,.bot-resources>details>summary b,.bot-resources>a {
  display:inline-flex; align-items:center; color:var(--blue); font-size:14px; font-weight:520; padding:4px 8px; margin-left:-8px; border-radius:6px; text-decoration:none;
  transition:background-color var(--t),color var(--t);
}
.bot-resources>details>summary b { padding:0; margin:0 }
.bot-resources>details>summary:hover,.bot-resources>a:hover { background:var(--wash); text-decoration:none }
.bot-resources .bot-privacy[open] { padding:15px 0; border-block:1px solid var(--line) }
.bot-privacy p { line-height:1.55; color:var(--sub); margin-top:11px }
.bot-action .presence-history { border:none; margin:5px 0 0 }.presence-history li { padding-inline:0; border-color:var(--line) }
.owner-ui :is(.avatar-choice,.avatar-editor,.os-tabs label,.cf-dialog,#admin-instance-dialog,#admin-instance-dialog .ai-choice,#admin-instance-dialog footer) { background:var(--paper); border-color:var(--line); color:var(--text) }
.owner-ui #admin-instance-dialog :is(.ai-url,.ai-guidance,#admin-instance-status),.owner-ui .cf-dialog .cf-copy { color:var(--sub) }
.owner-ui .presence-history time { color:var(--sub); font-size:13px }
.owner-ui .bot-footer { gap:8px; font-size:13px; padding:4px var(--pad) 20px; margin:0 auto; max-width:calc(1320px + 2 * var(--pad)); color:var(--sub) }
.owner-ui .bot-footer :is(a,button) { font-size:13px }
.bot-footer span:first-child { margin-right:auto }
@media (prefers-reduced-motion:reduce) {
  .owner-ui *,.owner-ui *::before,.owner-ui *::after { transition:none!important; animation:none!important }
}
@media(max-width:1100px) {
  .owner-head .themes button span { display:none }.owner-ui .owner-links { gap:4px }
  .owner-ui .bot-workspace.split { grid-template-columns:240px minmax(0,1fr); gap:18px }
  .bot-cards { grid-template-columns:repeat(2,minmax(0,1fr)) }
  .bot-rail .rail-item { padding-inline:7px; gap:8px }.rail-item .age { display:none }
  .owner-ui .preset-grid { gap:6px }.owner-ui .preset-thumb { height:62px }
  .owner-ui .name-row { gap:16px }.name-row .teams-preview { padding-left:19px }
  .bot-workspace .runtime>div+div { padding-left:12px }
}
@media(min-width:761px) and (max-width:1100px) {
  .bot-list table.owner-bots { min-width:0; table-layout:fixed }
  .bot-list .owner-bots :is(th,td) { padding-inline:5px }
  .bot-list .owner-bots :is(th,td):first-child { width:26%; padding-left:12px }
  .bot-list .owner-bots :is(th,td):nth-child(3) { width:18% }
  .bot-list .owner-bots :is(th,td):nth-child(5) { width:94px; min-width:0; white-space:normal }
  .bot-list .owner-bots :is(th,td):last-child { width:204px; padding-right:10px }
  .bot-list .owner-bots .actions { gap:3px }
  .bot-list .owner-bots .bot-name { gap:9px }
  .bot-list .owner-bots .agent-state,.bot-list .owner-bots .upd { white-space:normal }
  .bot-list :is(.open-console,.setup-link) { padding-inline:7px }
}
@media(min-width:761px) and (max-width:900px) {
  .bot-list .owner-bots :is(th,td):last-child { width:169px }
  .bot-list .owner-bots :is(th,td):nth-child(5) { width:82px }
  .bot-list .actions .glyph { display:none }
  .bot-list .owner-bots .actions :is(.row-icon-btn,.presence-bell) { width:24px }
  .bot-list .owner-bots .bot-name a { font-size:14px }
  .bot-list .owner-bots :is(.badge,.muted,.agent-state,.ver,.setup-link) { font-size:13px }
  .owner-ui .preset-grid { grid-template-columns:repeat(4,minmax(0,1fr)) }
}
@media(max-width:940px) {
  .owner-ui .owner-links a { display:none }.owner-ui .owner-brand { margin-right:0 }
  .owner-ui .bot-hero,.owner-ui .name-row { flex-wrap:wrap }.name-row .teams-preview { width:100%; border:0; padding:8px }
  .bot-editor .bot-hero { padding-right:0 }.bot-hero>div:first-of-type { min-width:155px }
  .owner-ui .bot-filters button { padding:0 10px }
  .bot-surface .bot-action { flex-wrap:wrap }.bot-action>div { min-width:140px }
  .bot-section dl { grid-template-columns:98px minmax(0,1fr) }
}
@media(max-width:760px) {
  .owner-ui { --inset:16px }.owner-ui .owner-head { height:auto; min-height:62px; padding-block:9px; flex-wrap:wrap; gap:9px }
  .owner-ui .owner-head nav { order:4; width:100%; height:36px; gap:18px }.owner-head .owner-brand { font-size:18px; gap:7px }
  .owner-head .themes button { padding:6px }.owner-head .profile .glyph { display:none }
  .owner-ui .bot-workspace { margin-top:16px }.owner-ui .bot-workspace.split { display:block }
  .bot-workspace .bot-rail { position:static; margin-bottom:15px;padding:8px 11px }
  .bot-rail summary { display:list-item; color:var(--blue); padding:5px; cursor:pointer; font-weight:600 }
  .bot-rail .rail-list { max-height:42vh }.bot-rail .rail-item { min-height:56px }
  .bot-workspace h2 { font-size:24px }.bot-hero>.bot-avatar,.bot-hero>.new-icon { width:44px; height:44px }
  .bot-overview .bot-hero { padding-right:0; min-height:70px; margin-bottom:12px }
  .bot-overview #bot-info>summary { position:static; min-height:var(--ctl-h-sm); margin-bottom:12px }
  .owner-ui .list-title .btn { padding:0 12px; font-size:14px }.list-title h2 small { font-size:15px }
  .owner-ui .list-controls-right { width:100% }.owner-ui .bot-search { flex:1; width:auto }.owner-ui .list-tools-owner { flex-direction:column-reverse; align-items:stretch }
  .bot-cards { grid-template-columns:1fr; gap:14px }
  .owner-ui .bot-filters button,.bot-filters .agent-state { font-size:12px }.owner-ui .bot-filters button { min-height:32px; padding-inline:8px }
  .owner-ui .preset-grid { grid-template-columns:repeat(4,minmax(0,1fr)); gap:8px }.owner-ui .preset-thumb { height:60px }
  .bot-surface .runtime { display:block; padding:10px 0 }.bot-workspace .runtime>div { display:flex; justify-content:space-between; gap:7px; flex-wrap:wrap; padding:7px 0; border:none }
  .runtime strong { margin:0; font-size:14px }.bot-surface .bot-state { flex-wrap:wrap; gap:12px }
  .bot-list table.owner-bots { min-width:0; display:block }.bot-list .owner-bots thead { position:absolute; clip-path:inset(100%); width:1px; height:1px; overflow:hidden }
  .owner-bots tbody { display:block }.owner-bots tr { display:grid; grid-template-columns:1fr 1fr; gap:9px 12px; padding:15px; border-bottom:1px solid var(--line) }
  .bot-list table.owner-bots tr td:nth-child(n) { padding:0; border:0; width:auto; height:auto; min-width:0; max-width:none; text-align:left; white-space:normal }
  .owner-bots td:first-child,.owner-bots .col-actions { grid-column:1/-1 }
  .owner-bots .created-label { display:inline }.bot-list .owner-bots .actions { justify-content:flex-start; flex-wrap:wrap }
  .bot-list .owner-bots .bot-name { padding:5px 0 }.bot-list .owner-bots .agent-state { white-space:normal }
  .bot-section .bot-action p,.bot-action small,.bot-surface .help { font-size:13px }
  .owner-ui .bot-footer,.owner-ui .nt-ticker { flex-wrap:wrap; gap:8px 14px }
}
`;

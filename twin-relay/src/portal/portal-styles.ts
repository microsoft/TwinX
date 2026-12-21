// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

export const portalStyles = `
.owner-ui .portal-content { margin:26px auto 36px; padding:0 var(--pad); max-width:calc(var(--max-w) + 2 * var(--pad)); overflow-wrap:anywhere }
.portal-content:has(.nt-tl,.nt-empty,article.card) { max-width:calc(940px + 2 * var(--pad)) }
.portal-content :is(.card,.nt-card,.network-workspace,.nt-pane,.nt-empty) {
  background:var(--paper); color:var(--text); border:1px solid var(--line); border-radius:16px; box-shadow:none }
.portal-content :is(.card,.nt-card) { padding:var(--inset) }
.portal-content h2 { font:630 20px/1.3 var(--head); letter-spacing:-.48px; margin:0 0 16px }
.portal-content :is(h1,.nt-toolbar h2,.idp-header h2),.portal-content .hb-heading h1 {
  font:680 32px/1.16 var(--head); letter-spacing:-1px; color:var(--text); margin:0 0 16px }
.portal-content :is(.card p,.help,.idp-sub) { line-height:1.55; margin:7px 0 12px }
.portal-content :is(.muted,.help,.cell-sub,.network-card-owner,.network-card-meta,.network-status,.idp-sub,.nt-meta,.nt-date) { color:var(--sub) }
.portal-content :is(input:not([type=checkbox],[type=radio]),select,textarea,dialog) {
  font-family:var(--ui); background:var(--paper); color:var(--text); border-color:var(--edge); border-radius:8px; max-width:100% }
.portal-content :is(input,textarea)::placeholder { color:var(--sub) }
.portal-content :is(.list-tools,.routing-bar,.network-toolbar) :is(input,select) { min-height:var(--ctl-h); padding:7px 11px; font:400 14px var(--ui) }
.portal-content :is(.list-tools,.routing-bar,.network-toolbar) :is(.btn,.btn-neutral,.btn-danger,button) { min-height:var(--ctl-h); padding:0 14px; font-size:14px }
.portal-content :is(.list-pager,.nt-toolbar,.nt-h,.routing-heading,.network-heading) { display:flex; align-items:center; gap:12px; flex-wrap:wrap }
.portal-content :is(.list-tools-secondary,.list-tools label,.network-toolbar label,.nt-pane) { min-width:0; max-width:100% }
.portal-content :is(.tabs,.network-environment,.nt-filters) { display:flex; gap:5px; flex-wrap:wrap; margin:0 0 20px; border:0; padding:0 }
.portal-content :is(.tabs a,.network-environment a,.nt-chip,.nt-catopt,.network-view-switch button,.network-graph-tools button) {
  border:0; margin:0; background:none; color:var(--sub); padding:0 13px; font:550 14px/1.2 var(--ui); border-radius:var(--ctl-r); min-height:36px;
  display:inline-flex; align-items:center; gap:6px; cursor:pointer; text-decoration:none;
  transition:background-color var(--t),color var(--t),box-shadow var(--t),transform 90ms var(--ease);
}
.portal-content :is(.tabs a,.network-environment a,.nt-chip,.nt-catopt,.network-view-switch button,.network-graph-tools button):hover {
  text-decoration:none; background:var(--quiet); color:var(--text) }
.portal-content :is(.tabs a,.network-environment a,.nt-chip,.nt-catopt,.network-view-switch button,.network-graph-tools button):active {
  background:var(--quiet-hover); transform:scale(.985) }
.portal-content :is(.tabs a.active,.network-environment a.active,.nt-chip.active,.nt-catopt.sel,.network-view-switch button[aria-pressed=true]) {
  background:var(--wash); color:var(--blue); font-weight:620 }
.portal-content :is(.network-heading,.nt-toolbar) { justify-content:space-between; margin-bottom:18px; min-height:50px }
.network-heading :is(h1,.network-environment) { margin:0 }
.network-head-actions { display:flex; align-items:center; gap:10px; flex-wrap:wrap }
.portal-content .network-environment {
  padding:3px; border-radius:10px; background:var(--quiet); border:1px solid var(--line); margin:0;
}
.portal-content .network-environment a { min-height:30px; padding:0 12px; font-size:13.5px; border-radius:7px }
.portal-content .network-environment a.active { background:var(--paper); color:var(--blue); box-shadow:0 1px 3px #101e371f }
.network-sample-bar {
  display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap;
  padding:10px 14px; margin-bottom:16px; border:1px solid var(--line); border-radius:12px; background:var(--paper); font-size:13.5px; color:var(--sub);
}
.portal-content .network-toolbar { padding:0 0 16px; border:0; background:none; gap:10px }
.portal-content .network-workspace { background:var(--paper); border:1px solid var(--line); border-radius:16px; overflow:hidden }
.portal-content .network-toolbar-wrap { margin-bottom:16px }
.network-toolbar .network-view-switch,.portal-content .network-graph-tools {
  background:var(--quiet); border:1px solid var(--line); border-radius:10px; padding:3px; gap:2px;
}
.portal-content .network-view-switch button { min-height:30px; padding:0 12px; font-size:13px; border-radius:7px }
.portal-content .network-view-switch button[aria-pressed=true] { background:var(--paper); color:var(--blue); box-shadow:0 1px 3px #1424401f }
.portal-content .network-graph-tools { left:50%; right:auto; transform:translateX(-50%); bottom:18px; box-shadow:0 6px 18px #101e371c }
.portal-content .network-graph-tools button { min-height:30px; padding:0 12px; font-size:13px; border-radius:7px; background:transparent }
.portal-content .network-content { min-height:560px }
.portal-content .network-main { background:color-mix(in srgb,var(--bg) 52%,var(--paper)); background-image:radial-gradient(color-mix(in srgb,var(--edge) 68%,transparent) 1px,transparent 1px); background-size:22px 22px }
.portal-content .network-col-label { fill:var(--sub); font:600 12.5px/1 var(--ui); letter-spacing:.02em }
.portal-content .network-edge { fill:none; stroke:color-mix(in srgb,var(--edge) 85%,var(--sub)); stroke-width:1.6; opacity:.68; transition:stroke var(--t),opacity var(--t),stroke-width var(--t) }
.portal-content .network-edge.selected { stroke:var(--blue); stroke-width:2.4; opacity:1 }
.portal-content .network-edge.dimmed { opacity:.12 }
.portal-content .network-node>:first-child { fill:var(--paper); stroke:var(--edge); stroke-width:1.3; transition:stroke var(--t),fill var(--t) }
.portal-content .network-node text { fill:var(--text); font-family:var(--ui) }
.portal-content .network-node.owner>rect { fill:color-mix(in srgb,var(--wash) 32%,transparent); stroke:color-mix(in srgb,var(--blue) 28%,var(--line)); stroke-dasharray:5 4; stroke-width:1.2 }
.portal-content .network-node.owner>text { fill:var(--sub); font:600 12px/1 var(--ui) }
.portal-content .network-node.bot>rect { fill:var(--paper); stroke:var(--edge) }
.portal-content .network-node.bot.selected>rect { fill:color-mix(in srgb,var(--wash) 55%,var(--paper)); stroke:var(--blue); stroke-width:2.2 }
.portal-content .network-node.bot>circle { fill:transparent; stroke:none }
.portal-content .network-node.chat>rect { fill:var(--paper); stroke:var(--edge) }
.portal-content .network-node.chat.selected>rect { fill:color-mix(in srgb,var(--wash) 55%,var(--paper)); stroke:var(--blue); stroke-width:2.2 }
.portal-content .network-node.chat>text:first-of-type { fill:var(--blue); font-weight:600 }
.portal-content .network-node.bot>text:not(.label) { fill:var(--blue) }
.portal-content .network-node:is(.selected,:hover,:focus-visible)>:first-child { stroke:var(--blue) }
.portal-content .network-topology-avatar {
  width:32px; height:32px; border-radius:9px; display:grid; place-items:center; overflow:hidden;
  background:var(--wash); color:var(--blue); font:700 13px/1 var(--ui);
}
.portal-content .network-topology-avatar:empty::before { content:attr(data-initial) }
.portal-content .network-topology-avatar:not(:empty)::before { content:none; display:none }
.portal-content .network-topology-avatar img { width:100%; height:100%; object-fit:contain; padding:3px; display:block }
.portal-content :is(.network-topology-label,.network-card-title) { font-family:var(--ui); color:var(--text) }
.portal-content #network-directory { background:var(--bg); padding:18px; gap:14px }
.portal-content #network-detail { width:340px; padding:22px; background:var(--paper); border-left:1px solid var(--line) }
.portal-content .network-status { background:var(--paper); border-color:var(--line); padding:11px 18px; font-size:12.5px }
.portal-content .network-detail-hero {
  display:flex; align-items:center; gap:14px; padding:14px 16px; margin:0 0 18px; border-radius:14px;
  background:linear-gradient(112deg,hsl(var(--hue,222) var(--tint-sat,24%) var(--tint-light)),transparent 85%);
}
.portal-content .network-detail-hero .bot-avatar { width:46px; height:46px }
.portal-content .network-detail-hero .bot-avatar::before { display:none }
.portal-content .network-detail-hero h2 { margin:0; font:650 18px/1.25 var(--head); letter-spacing:-.3px }
.portal-content .network-detail-hero small { display:block; margin-top:2px; color:var(--sub); font-size:13px }
.portal-content #network-detail h3 { font:600 13px/1.3 var(--ui); color:var(--text); margin:18px 0 8px }
.portal-content .network-detail-row { display:flex; align-items:center; justify-content:space-between; gap:12px }
.portal-content .network-detail-switch { display:flex; align-items:center; justify-content:space-between; gap:12px; margin:16px 0 6px; cursor:pointer }
.portal-content .network-detail-switch input[role=switch] {
  appearance:none; width:38px; height:22px; border-radius:12px; background:var(--sub); position:relative; cursor:pointer; flex:none; margin:0;
  transition:background-color var(--t);
}
.portal-content .network-detail-switch input[role=switch]::after {
  content:''; position:absolute; top:3px; left:3px; width:16px; height:16px; border-radius:50%; background:var(--paper); transition:left var(--t);
}
.portal-content .network-detail-switch input[role=switch]:checked { background:var(--brand) }
.portal-content .network-detail-switch input[role=switch]:checked::after { left:19px }
.portal-content .network-detail-switch input[role=switch]:disabled { opacity:.45; cursor:not-allowed }
.portal-content .network-bot-card,.portal-content .network-related { justify-content:flex-start; align-items:stretch;
  font-weight:400; color:var(--text); background:var(--paper); border:1px solid var(--line); box-shadow:none;
  transition:border-color var(--t),background-color var(--t),transform 90ms var(--ease);
}
.portal-content .network-related { border:0; border-radius:8px; padding:8px 10px; margin:0 -10px 4px; width:calc(100% + 20px); color:var(--blue); font:550 13.5px/1.3 var(--ui); align-items:center }
.portal-content .network-related:hover { background:var(--quiet); color:var(--blue) }
.portal-content .network-bot-card { min-height:154px; padding:18px; border-radius:14px }
.portal-content .network-bot-card:is(:hover,.selected) { border-color:var(--blue); transform:translateY(-1px) }
.portal-content .network-detail-close { min-height:28px; width:28px; border-radius:7px; background:none; color:var(--sub); padding:0; font-size:20px; transition:background-color var(--t),color var(--t) }
.portal-content .network-detail-close:hover { background:var(--quiet); color:var(--text) }
.portal-content .network-card-avatar { color:var(--blue); background:var(--wash); overflow:hidden }
.portal-content .network-card-avatar img { width:100%; height:100%; object-fit:cover; display:block }
.portal-content :is(.network-card-tag,.network-chips span) { color:var(--sub); background:var(--quiet); border:0; font-size:12px }
.portal-content :is(.network-presence,.network-graph-presence) { --presence-bg:var(--quiet); --presence-color:var(--sub); --presence-border:var(--line) }
.portal-content :is(.network-presence,.network-graph-presence).online { --presence-color:var(--green) }
.portal-content :is(.network-presence,.network-graph-presence).offline { --presence-color:var(--amber) }
.portal-content .network-presence { padding:0; border:0; background:none }
.portal-content .network-presence.online::before { animation:pulse-online 2.4s ease-out infinite }
.portal-content .network-graph-presence text { fill:var(--presence-color) }
.portal-content .nt-card { padding:20px 24px }
.portal-content .nt-card.nt-draft { border-style:dashed }
.portal-content .nt-title { font:640 19px/1.35 var(--head); letter-spacing:-.35px }
.portal-content .nt-body { font-size:15px; line-height:1.65 }
.portal-content .nt-body :is(h1,h2,h3) { font:620 17px/1.4 var(--ui); margin:16px 0 6px; letter-spacing:0 }
.portal-content .nt-body :is(pre,code),.portal-content .nt-pane-h { background:var(--quiet); color:var(--text); border-color:var(--line) }
.portal-content .nt-body blockquote { border-color:var(--edge); color:var(--sub) }
.portal-content .nt-tl:before { background:var(--edge) }
.portal-content .nt-node { background:var(--paper); border:1px solid var(--line); font-size:14px }
.portal-content .nt-pane textarea:focus-visible { outline:2px solid var(--blue); outline-offset:-2px }
.portal-content .nt-catopt:focus-within { outline:2px solid var(--blue); outline-offset:2px }
.portal-content #nt-form { background:var(--paper); padding:var(--inset); border-radius:16px; border:1px solid var(--line) }
.portal-content #nt-form>label { font-size:14px; margin-top:18px }
.portal-content .btn-neutral { background:var(--paper); color:var(--text); border:1px solid var(--edge) }
.portal-content .btn-neutral:hover { background:var(--quiet); border-color:var(--edge-strong); color:var(--text) }
.portal-content :is(.nt-actions,.nt-toolbar,.nt-h) .btn-neutral { background:none; border-color:var(--edge) }
.portal-content .hb-book { --hb-ink:var(--text); --hb-muted:var(--sub); --hb-line:var(--line); --hb-paper:var(--quiet); --hb-accent:var(--blue); padding:0 }
.portal-content .hb-book .hb-back { margin-bottom:18px; font-size:14px }
.portal-content .hb-book .hb-layout { grid-template-columns:minmax(235px,26%) minmax(0,1fr); align-items:start; gap:30px }
.portal-content .hb-book :is(.hb-sidebar,.hb-article) { background:var(--paper); border:1px solid var(--line); border-radius:16px; padding:var(--inset); min-width:0 }
.portal-content .hb-book .hb-sidebar { align-self:start; position:sticky; top:16px; max-height:calc(100dvh - 32px); overflow:auto; scrollbar-width:thin; padding:16px }
.portal-content .hb-book .hb-sidebar .hb-toc li { border:0 }
.portal-content .hb-book .hb-toc a { border-radius:9px; color:var(--text) }
.portal-content .hb-book .hb-toc a:is(:hover,[aria-current]) { background:var(--wash); color:var(--blue) }
.portal-content .hb-book .hb-toc-group h2 { font:620 14px var(--ui); letter-spacing:0; margin:0 }
.portal-content .hb-book .hb-heading h1 { margin:6px 0 12px }
.portal-content .hb-book .hb-prose>h2 { font:650 23px/1.3 var(--head); margin:26px 0 12px }
.portal-content .hb-book .hb-prose a { color:var(--blue) }
.portal-content .hb-book .hb-prose pre { background:var(--quiet) }
.portal-content .hb-book .hb-ui-zoom { display:block; padding:0; color:var(--blue); background:var(--paper) }
.portal-content .hb-book .hb-ui figcaption { color:var(--sub); background:var(--quiet); border-color:var(--line) }
.portal-content .hb-book .hb-start { color:var(--on); background:var(--brand); border:0; border-radius:9px }
.portal-content .hb-book :is(a,summary):focus-visible { outline-color:var(--blue) }
.portal-content .settings-row { padding:16px 0; margin:0; border-color:var(--line) }
.portal-content .card:has(.settings-row) form>.settings-row:first-of-type { border-top:1px solid var(--line) }
.portal-content .settings-row h3 { font-size:17px; margin-bottom:8px }
.portal-content .settings-row summary { font-weight:600; color:var(--blue) }
.portal-content .settings-row .help { max-width:82ch }
.portal-content .table-scroll { background:var(--paper); border-radius:11px }
.portal-content table,.portal-content table.fleet.dense-admin td.col-actions { color:var(--text); background:var(--paper); border-color:var(--line) }
.portal-content :is(th,td) { border-color:var(--line) }
.portal-content th,.portal-content table.fleet.dense-admin th.col-actions,.portal-content tbody tr:hover,.portal-content table.fleet.dense-admin tbody tr:hover td.col-actions {
  background:var(--quiet); color:var(--sub) }
.portal-content table.dense-admin :is(th,td) { padding:10px; font-size:14px }
.portal-content .dense-admin th { white-space:nowrap }
.portal-content .dense-admin .bot-name { min-width:205px }
.portal-content .dense-admin .bot-name>div { min-width:0 }
.portal-content .dense-admin .policy-stack { min-width:104px }
.portal-content .dense-admin .cell-title { min-width:108px }
.portal-content .dense-admin .settings-toggle { margin:0 }
.portal-content .dense-admin .inline-form:has(.settings-toggle) { display:block }
.portal-content .dense-admin .column-filter-button { min-height:25px; padding:3px 6px; font-size:12px }
.portal-content .fleet-details { width:132px; font-size:13px }
.portal-content .fleet-details summary { color:var(--blue); white-space:nowrap }
.portal-content .fleet-details :is(div,form) { margin-top:10px }
.portal-content .fleet-details button { min-width:24px; padding:0; color:var(--blue); background:var(--wash) }
.portal-content .dense-admin .bot-limit-cell form:not(:focus-within) button { background:var(--quiet); color:var(--sub) }
.portal-content [aria-label="Users table"] td:first-child { min-width:100px }
.portal-content [aria-label="Users table"] td:nth-child(2) { min-width:175px }
.portal-content [aria-label="Users table"] td:nth-child(6) { min-width:123px }
.portal-content .dense-admin .bot-limit-cell { min-width:132px }
.portal-content table.fleet.dense-admin :is(td,th) { padding-inline:7px }
.portal-content table.fleet.dense-admin td:nth-child(4) { white-space:normal; min-width:155px }
.portal-content table.dense-admin :is(.cell-sub,.muted,.help) { color:var(--sub); font-size:12px }
.portal-content :is(table button,table .btn,.nt-actions .btn,table select,.column-filter-button,.idp-delete) {
  min-height:var(--ctl-h-sm); font-size:13px; padding:0 10px; border-radius:var(--ctl-r-sm);
  transition:background-color var(--t),border-color var(--t),color var(--t),transform 90ms var(--ease);
}
.portal-content table.dense-admin .policy-stack select,.portal-content :is(.column-filter-button,.column-filter,.idp-note) {
  background:var(--paper); color:var(--text); border-color:var(--edge) }
.portal-content table.dense-admin .policy-stack select { max-width:100%; font-size:12px }
.portal-content .column-filter-button:hover { background:var(--quiet); color:var(--text) }
.portal-content .column-filter-button[data-selected=true] { color:var(--blue); background:var(--wash) }
.portal-content .badge { background:var(--quiet); color:var(--sub); border:0 }
.portal-content :is(.badge.online,.badge.active,.badge.role-creator) { color:var(--green) }
.portal-content :is(.badge.disabled,.badge.stale,.badge.pending) { color:var(--amber) }
.portal-content .badge.role-admin { color:var(--purple) }
.portal-content .idp-note { border-left:3px solid var(--blue) }
.portal-content .idp-delete { color:var(--red); background:var(--paper); border:1px solid color-mix(in srgb,var(--red) 38%,var(--line)) }
.portal-content .idp-delete:hover { background:color-mix(in srgb,var(--red) 10%,var(--paper)); border-color:color-mix(in srgb,var(--red) 55%,var(--line)) }
.portal-content .idp-editor input:not([type=checkbox],[type=hidden]) { color:var(--text); background:var(--paper); border-color:var(--edge); border-radius:var(--ctl-r) }
.portal-content .idp-editor input:read-only:not([type=checkbox]) { background:var(--quiet)!important; color:var(--sub) }
.portal-content #routing-page { max-width:none }
.portal-content #routing-page :is(select,input,dialog,.routing-count),.portal-content #routing-page #routing-results button {
  background:var(--paper); color:var(--text); border-color:var(--edge) }
.portal-content #routing-page :is(.routing-empty,#routing-results small) { color:var(--sub) }
.portal-content #routing-page #routing-results button:hover { background:var(--quiet) }
.portal-content .manifest-studio { --studio-line:var(--line); --studio-text:var(--text); --studio-muted:var(--sub); --studio-accent:var(--blue) }
.portal-content .manifest-studio :is(.studio-workspace,.studio-sidebar,.studio-main,.studio-footer,.studio-status,.editor-tabs,.editor-tabs button,.editor-toolbar,.studio-sidebar button,.editor-toolbar button,input,select) { background:var(--paper); color:var(--text); transition:background-color var(--t),border-color var(--t),color var(--t) }
.portal-content .manifest-studio :is(.studio-sidebar button,.editor-toolbar button,.save-revision):hover { background:var(--quiet) }
.portal-content .manifest-studio :is(.studio-help code,.save-revision,.diff-captions) { background:var(--quiet); color:var(--text) }
.portal-content .manifest-studio .enable-revision { color:var(--on); background:var(--brand); border-color:transparent }
.portal-content .manifest-studio .enable-revision:hover { background:var(--brand-hover) }
.portal-content .manifest-studio :is(.studio-live,.active-badge) { background:var(--quiet); color:var(--green); border-color:var(--line) }
.portal-content .manifest-studio .studio-heading { background:none }
.portal-content .manifest-studio .editor-tabs button[aria-selected=true] { color:var(--blue); border-bottom:2px solid var(--blue) }
.portal-content .editor-tabs { flex-wrap:wrap }
.portal-content .manifest-studio .version-row[aria-current=true] { background:var(--wash); color:var(--blue) }
.portal-content .studio-workspace { border-radius:16px }
.portal-content :is(.stk-card,.stk-pack-card) { background:var(--paper); border-color:var(--line); border-radius:16px }
.portal-content :is(.stk-hero h1,.stk-card h2,.stk-bot-name,.stk-group-head,.stk-pack-name,.stk-field label) { color:var(--text) }
.portal-content :is(.stk-hero p,.stk-status,.stk-bot-sub,.stk-meta-bar,.stk-group-head span,.stk-tpl-size,.stk-pack-sub) { color:var(--sub) }
.portal-content :is(.stk-privacy-pill,.stk-pill,.stk-empty) { background:var(--quiet); border-color:var(--line); color:var(--sub) }
.portal-content .stk-tabs { border-color:var(--line) }
.portal-content :is(.stk-tab,.stk-btn,.stk-bot-btn,.stk-tpl-btn) {
  background:var(--paper); color:var(--text); border-color:var(--edge);
  transition:background-color var(--t),border-color var(--t),color var(--t),transform 90ms var(--ease);
}
.portal-content :is(.stk-tab,.stk-btn,.stk-bot-btn,.stk-tpl-btn):hover { background:var(--quiet); border-color:color-mix(in srgb,var(--blue) 35%,var(--edge)) }
.portal-content .stk-tab[aria-selected=true],.portal-content .stk-btn-primary { background:var(--brand); color:var(--on); border-color:transparent }
.portal-content .stk-tab[aria-selected=true]:hover,.portal-content .stk-btn-primary:hover { background:var(--brand-hover) }
.portal-content :is(.stk-bot-btn,.stk-tpl-btn)[aria-pressed=true] { background:var(--wash); border-color:var(--blue); box-shadow:0 0 0 1px var(--blue) inset }
.portal-content .stk-stage {
  background-color:color-mix(in srgb,var(--bg) 52%,var(--paper));
  background-image:radial-gradient(circle at 1px 1px,color-mix(in srgb,var(--edge) 68%,transparent) 1px,transparent 0);
  border-color:var(--line); border-radius:16px;
}
@media(max-width:760px) {
  .portal-content { --inset:16px }
  .owner-ui .portal-content { margin-top:16px }
  .portal-content .hb-book .hb-layout,.portal-content .nt-editor { grid-template-columns:minmax(0,1fr); gap:16px }
  .portal-content .hb-book .hb-sidebar { position:static; max-height:35vh }
  .portal-content .nt-card { padding:14px }
  .portal-content :is(.tabs a,.nt-chip,.nt-catopt) { padding:7px 9px; font-size:13px }
  .portal-content :is(h1,.nt-toolbar h2),.portal-content .hb-heading h1 { font-size:25px }
  .portal-content .network-toolbar select { width:100% }
  .portal-content .network-content { min-height:420px }
  .portal-content #network-detail { width:auto; padding:18px; border-left:0; border-top:1px solid var(--line) }
  .portal-content .list-pager { gap:8px }
}
`;

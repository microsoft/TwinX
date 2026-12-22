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
.portal-content .network-online-toggle {
  display:inline-flex; align-items:center; gap:7px; min-height:var(--ctl-h); padding:0 12px;
  border:1px solid var(--line); border-radius:10px; background:var(--paper); color:var(--text);
  font-size:13px; font-weight:500; cursor:pointer; user-select:none;
}
.portal-content .network-online-toggle input { width:15px; height:15px; margin:0; accent-color:var(--green); cursor:pointer }
.portal-content .network-workspace { background:var(--paper); border:1px solid var(--line); border-radius:16px; overflow:hidden }
.portal-content .network-toolbar-wrap { margin-bottom:16px }
.network-toolbar .network-view-switch,.portal-content .network-graph-tools {
  background:var(--quiet); border:1px solid var(--line); border-radius:10px; padding:3px; gap:2px;
}
.portal-content .network-view-switch button { min-height:30px; padding:0 12px; font-size:13px; border-radius:7px }
.portal-content .network-view-switch button[aria-pressed=true] { background:var(--paper); color:var(--blue); box-shadow:0 1px 3px #1424401f }
.portal-content .network-content { min-height:440px; height:clamp(440px,calc(100vh - 235px),720px) }
.portal-content .network-main { display:flex; flex-direction:column; min-height:0; overflow:hidden; background:var(--bg) }
.portal-content #network-graph-wrap {
  position:relative; flex:1; height:100%; overflow:hidden; user-select:none;
  transition:background 260ms ease;
}
.portal-content #network-graph-wrap[data-canvas="midnight"] {
  background:
    radial-gradient(circle at 50% 48%,rgba(56,189,248,.14) 0%,rgba(124,58,237,.10) 34%,rgba(11,16,38,0) 68%),
    radial-gradient(circle at 82% 18%,rgba(236,72,153,.09) 0%,rgba(11,16,38,0) 44%),
    linear-gradient(155deg,#0a0f24 0%,#111636 52%,#191334 100%);
  --c-orbit:rgba(148,163,184,.14); --c-orbit-core:rgba(148,163,184,.24);
  --c-edge-in:rgba(56,189,248,.36); --c-edge-out:rgba(192,132,252,.28);
  --c-edge-sel:#38bdf8; --c-edge-two:#c084fc;
  --c-text:#f1f5f9; --c-sub:#94a3b8;
  --c-pill-bg:rgba(20,27,56,.88); --c-pill-stroke:rgba(148,163,184,.30);
  --c-pill-sel-bg:rgba(30,58,138,.92); --c-pill-sel-stroke:#38bdf8;
  --c-hud-bg:rgba(15,23,48,.82); --c-hud-border:rgba(148,163,184,.22); --c-hud-text:#e2e8f0;
  --c-pres-bg:rgba(15,23,42,.82); --c-pres-border:rgba(148,163,184,.24);
}
.portal-content #network-graph-wrap[data-canvas="studio"] {
  background:
    radial-gradient(circle at 50% 48%,rgba(37,99,235,.06) 0%,rgba(124,58,237,.04) 38%,rgba(248,250,252,0) 70%),
    radial-gradient(rgba(148,163,184,.24) 1px,transparent 1px),
    linear-gradient(180deg,#fafcff 0%,#f1f5fb 100%);
  background-size:100% 100%,24px 24px,100% 100%;
  --c-orbit:rgba(100,116,139,.15); --c-orbit-core:rgba(37,99,235,.22);
  --c-edge-in:rgba(37,99,235,.30); --c-edge-out:rgba(124,58,237,.24);
  --c-edge-sel:#2563eb; --c-edge-two:#7c3aed;
  --c-text:#0f172a; --c-sub:#64748b;
  --c-pill-bg:rgba(255,255,255,.95); --c-pill-stroke:rgba(148,163,184,.38);
  --c-pill-sel-bg:#eff6ff; --c-pill-sel-stroke:#2563eb;
  --c-hud-bg:rgba(255,255,255,.90); --c-hud-border:rgba(203,213,225,.88); --c-hud-text:#1e293b;
  --c-pres-bg:rgba(255,255,255,.92); --c-pres-border:rgba(203,213,225,.75);
}
.portal-content #network-graph { width:100%; height:100%; display:block; cursor:grab }
.portal-content #network-graph:active { cursor:grabbing }
.portal-content .network-stage-hud {
  position:absolute; top:12px; left:14px; right:14px; z-index:4;
  display:flex; align-items:center; justify-content:space-between; gap:8px; pointer-events:none;
}
.portal-content .network-hud-badge,.portal-content .network-hud-actions { pointer-events:auto; display:inline-flex; align-items:center; gap:7px }
.portal-content .network-hud-badge {
  height:30px; padding:0 12px; border-radius:999px; font-size:12px; font-weight:600;
  background:var(--c-hud-bg); border:1px solid var(--c-hud-border); color:var(--c-hud-text); backdrop-filter:blur(10px);
}
.portal-content .network-hud-dot { width:7px; height:7px; border-radius:50%; background:#34d399; box-shadow:0 0 8px #34d399; display:inline-block }
.portal-content .network-canvas-switch {
  display:inline-flex; padding:2px; border-radius:999px; gap:2px;
  background:var(--c-hud-bg); border:1px solid var(--c-hud-border); backdrop-filter:blur(10px);
}
.portal-content .network-canvas-switch button,.portal-content .network-hud-btn {
  height:26px; min-height:26px; padding:0 10px; border:0; border-radius:999px;
  background:transparent; color:var(--c-hud-text); font-size:12px; font-weight:550; cursor:pointer;
}
.portal-content .network-canvas-switch button[aria-pressed=true] { background:rgba(56,189,248,.22); color:#38bdf8 }
.portal-content #network-graph-wrap[data-canvas="studio"] .network-canvas-switch button[aria-pressed=true] { background:#eff6ff; color:#2563eb }
.portal-content .network-hud-btn {
  height:30px; min-height:30px; padding:0 12px;
  background:var(--c-hud-bg); border:1px solid var(--c-hud-border); backdrop-filter:blur(10px);
}
.portal-content .network-hud-btn[aria-pressed=true] { border-color:#38bdf8; color:#38bdf8 }
.portal-content #network-graph-wrap[data-canvas="studio"] .network-hud-btn[aria-pressed=true] { border-color:#2563eb; color:#2563eb }
.portal-content .network-graph-tools {
  left:50%; right:auto; transform:translateX(-50%); bottom:14px;
  background:var(--c-hud-bg); border-color:var(--c-hud-border); backdrop-filter:blur(12px);
  box-shadow:0 6px 18px rgba(0,0,0,.22);
}
.portal-content .network-graph-tools button { min-height:30px; padding:0 12px; font-size:13px; border-radius:7px; background:transparent; color:var(--c-hud-text) }
.portal-content .network-focus-chip {
  position:absolute; left:14px; bottom:16px; z-index:4;
  display:inline-flex; align-items:center; gap:8px; max-width:calc(50% - 92px);
  padding:5px 10px 5px 12px; border-radius:999px; font-size:12px; font-weight:550;
  background:var(--c-hud-bg); border:1px solid rgba(56,189,248,.45); color:var(--c-hud-text); backdrop-filter:blur(10px);
}
.portal-content .network-focus-chip[hidden] { display:none }
.portal-content .network-focus-chip span { overflow:hidden; text-overflow:ellipsis; white-space:nowrap }
.portal-content .network-focus-chip button {
  height:22px; min-height:22px; padding:0 8px; border:0; border-radius:999px;
  background:rgba(148,163,184,.24); color:inherit; font-size:11px; font-weight:600; cursor:pointer; flex:none;
}
.portal-content .network-stage-tip {
  position:absolute; z-index:8; pointer-events:none; max-width:248px; padding:9px 11px; border-radius:11px;
  background:rgba(15,23,42,.94); color:#f8fafc; border:1px solid rgba(148,163,184,.28);
  box-shadow:0 12px 28px rgba(0,0,0,.32); font-size:12px; line-height:1.4;
}
.portal-content .network-stage-tip[hidden] { display:none }
.portal-content .network-stage-tip b { display:block; font-size:12.5px; margin-bottom:2px }
.portal-content .network-stage-tip .tip-meta { display:block; color:#94a3b8; font-size:11px }
.portal-content .network-stage-tip .tip-cap { display:block; margin-top:5px; padding-top:5px; border-top:1px solid rgba(148,163,184,.2); color:#cbd5e1; font-size:11px }

.portal-content .network-orbit { fill:none; stroke:var(--c-orbit); stroke-width:1; stroke-dasharray:4 6 }
.portal-content .network-orbit.core { stroke:var(--c-orbit-core); stroke-dasharray:2 5 }
.portal-content .network-orbit.outer { opacity:.55 }
.portal-content .network-col-label { fill:var(--c-sub); font:650 10px/1 var(--ui); letter-spacing:.12em; text-transform:uppercase; opacity:.68 }
.portal-content .network-spoke { stroke:var(--c-edge-in); stroke-width:1.4; opacity:.45; transition:opacity var(--t),stroke var(--t) }
.portal-content .network-spoke.active { stroke:var(--c-edge-sel); stroke-width:2; opacity:.9 }
.portal-content .network-spoke.dimmed { opacity:.08 }
.portal-content .network-edge { fill:none; stroke:var(--c-edge-out); stroke-width:1.4; opacity:.82; stroke-linecap:round; transition:stroke var(--t),opacity var(--t),stroke-width var(--t) }
.portal-content .network-edge[data-tier="inner"] { stroke:var(--c-edge-in); stroke-width:1.75 }
.portal-content .network-edge[data-secondary="true"] { stroke-dasharray:3 4; opacity:.14 }
.portal-content .network-edge.selected { stroke:var(--c-edge-sel); stroke-width:2.6; opacity:1 }
.portal-content .network-edge.selected[data-tier="outer"] { stroke:var(--c-edge-two); stroke-width:2.3 }
.portal-content .network-edge.dimmed { opacity:.08 }
.portal-content .network-edge.dimmed[data-twohop="true"] { stroke:var(--c-edge-two); stroke-width:1.8; stroke-dasharray:5 4; opacity:.82 }
.portal-content .network-pulse.inner { fill:#38bdf8 }
.portal-content .network-pulse.outer { fill:#c084fc }
.portal-content #network-graph-wrap[data-canvas="studio"] .network-pulse.inner { fill:#2563eb }
.portal-content #network-graph-wrap[data-canvas="studio"] .network-pulse.outer { fill:#7c3aed }

.portal-content .network-node { transition:opacity 200ms ease }
.portal-content .network-node.dimmed { opacity:.15 }
.portal-content .network-node.dimmed[data-twohop="true"] { opacity:.9 }
.portal-content .network-node>:first-child { fill:transparent; stroke:transparent; stroke-width:1.5; transition:stroke var(--t),fill var(--t) }
.portal-content .network-node text { fill:var(--c-text); font-family:var(--ui) }
.portal-content .network-node.owner>rect { fill:transparent; stroke:none }
.portal-content .network-owner-core { fill:#f59e0b; stroke:#fef3c7; stroke-width:2 }
.portal-content .network-owner-initial { fill:#1e1b4b; font:800 13px/1 var(--ui) }
.portal-content .network-owner-name { fill:var(--c-text); font:650 11px/1 var(--ui) }
@keyframes network-radar { 0%{transform:scale(1);opacity:.55} 100%{transform:scale(1.7);opacity:0} }
.portal-content .network-radar { fill:none; stroke:#fbbf24; stroke-width:1.4; transform-box:fill-box; transform-origin:center; animation:network-radar 3.2s ease-out infinite }
.portal-content #network-graph-wrap.paused .network-radar { animation:none; opacity:0 }

.portal-content .network-node.chat>rect { fill:transparent; stroke:none }
.portal-content .network-chat-fo { overflow:visible; pointer-events:none }
.portal-content .network-chat-pill {
  display:flex; align-items:center; gap:6px; width:100%; height:100%; padding:0 10px; border-radius:20px;
  background:var(--c-pill-bg); border:1.3px solid var(--c-pill-stroke); color:var(--c-text);
  font:600 11.5px/1 var(--ui); box-shadow:0 4px 14px rgba(0,0,0,.16);
  transition:border-color var(--t),background-color var(--t),box-shadow var(--t);
}
.portal-content #network-graph-wrap[data-canvas="studio"] .network-chat-pill { box-shadow:0 3px 10px rgba(15,23,42,.08) }
.portal-content .network-chat-icon { flex:none; color:#38bdf8; font-weight:700 }
.portal-content #network-graph-wrap[data-canvas="studio"] .network-chat-icon { color:#2563eb }
.portal-content .network-chat-name { flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap }
.portal-content .network-chat-count {
  flex:none; font-size:10px; font-weight:700; padding:2px 6px; border-radius:999px;
  background:rgba(56,189,248,.18); color:#38bdf8;
}
.portal-content #network-graph-wrap[data-canvas="studio"] .network-chat-count { background:#eff6ff; color:#2563eb }
.portal-content .network-node.chat:is(.selected,:hover,:focus-visible) .network-chat-pill {
  background:var(--c-pill-sel-bg); border-color:var(--c-pill-sel-stroke);
  box-shadow:0 0 0 3px rgba(56,189,248,.22),0 6px 16px rgba(0,0,0,.20);
}

.portal-content .network-node.bot>rect { fill:transparent; stroke:transparent }
.portal-content .network-node.bot:is(.selected,:hover,:focus-visible)>rect { stroke:transparent }
.portal-content .network-bot-halo { fill:none; stroke:transparent; stroke-width:2; transition:stroke var(--t) }
.portal-content .network-node.bot:is(.selected,:hover,:focus-visible) .network-bot-halo { stroke:var(--c-edge-sel) }
.portal-content .network-node.bot[data-twohop="true"] .network-bot-halo { stroke:var(--c-edge-two); stroke-dasharray:3 2 }
.portal-content .network-topology-avatar {
  width:100%; height:100%; border-radius:50%; display:grid; place-items:center; overflow:hidden;
  background:linear-gradient(135deg,#38bdf8,#2563eb); color:#fff; font:700 12px/1 var(--ui);
  border:2px solid #94a3b8; box-shadow:0 4px 12px rgba(0,0,0,.22);
}
.portal-content .network-topology-avatar[data-kind="own"] { background:linear-gradient(135deg,#6366f1,#38bdf8); font-size:13px }
.portal-content .network-node.bot.tone-1 .network-topology-avatar[data-kind="peer"] { background:linear-gradient(135deg,#a78bfa,#7c3aed) }
.portal-content .network-node.bot.tone-2 .network-topology-avatar[data-kind="peer"] { background:linear-gradient(135deg,#34d399,#059669) }
.portal-content .network-node.bot.tone-3 .network-topology-avatar[data-kind="peer"] { background:linear-gradient(135deg,#f472b6,#db2777) }
.portal-content .network-node.bot.tone-4 .network-topology-avatar[data-kind="peer"] { background:linear-gradient(135deg,#fbbf24,#d97706) }
.portal-content .network-node.bot.tone-5 .network-topology-avatar[data-kind="peer"] { background:linear-gradient(135deg,#2dd4bf,#0d9488) }
.portal-content .network-topology-avatar[data-connection="online"] { border-color:#34d399 }
.portal-content .network-topology-avatar[data-connection="offline"] { border-color:#f59e0b; opacity:.8 }
.portal-content .network-topology-avatar:empty::before { content:attr(data-initial) }
.portal-content .network-topology-avatar:not(:empty)::before { content:none; display:none }
.portal-content .network-topology-avatar img { width:100%; height:100%; object-fit:cover; display:block; background:#fff }
.portal-content .network-topology-label {
  font:600 11px/16px var(--ui); color:var(--c-text); text-align:center;
  overflow:hidden; white-space:nowrap; text-overflow:ellipsis;
}
.portal-content #network-graph-wrap[data-layout="columns"] .network-node.owner>rect {
  fill:color-mix(in srgb,var(--c-pill-bg) 52%,transparent); stroke:var(--c-pill-stroke); stroke-dasharray:5 4; stroke-width:1.2;
}
.portal-content #network-graph-wrap[data-layout="columns"] .network-node.owner>text { fill:var(--c-sub); font:600 12px/1 var(--ui) }
.portal-content #network-graph-wrap[data-layout="columns"] .network-node.bot>rect { fill:var(--c-pill-bg); stroke:var(--c-pill-stroke); stroke-width:1.3 }
.portal-content #network-graph-wrap[data-layout="columns"] .network-node.bot:is(.selected,:hover,:focus-visible)>rect { fill:var(--c-pill-sel-bg); stroke:var(--c-pill-sel-stroke); stroke-width:2 }
.portal-content #network-graph-wrap[data-layout="columns"] .network-topology-label { text-align:left; font-size:12.5px; line-height:22px }
.portal-content .network-card-title { font-family:var(--ui); color:var(--text) }
.portal-content #network-directory { flex:1; overflow-y:auto; background:var(--bg); padding:18px; gap:14px }
.portal-content #network-detail { width:340px; height:100%; overflow-y:auto; padding:22px; background:var(--paper); border-left:1px solid var(--line) }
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
.portal-content .network-graph-presence rect { fill:var(--c-pres-bg); stroke:var(--c-pres-border) }
.portal-content .network-graph-presence text { fill:var(--presence-color); font-size:9.5px; font-weight:650 }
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
  .portal-content .network-content { min-height:420px; height:auto }
  .portal-content #network-graph-wrap { height:460px }
  .portal-content #network-detail { width:auto; height:auto; padding:18px; border-left:0; border-top:1px solid var(--line) }
  .portal-content .list-pager { gap:8px }
}
`;

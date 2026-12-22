// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PortalSession, UserRole } from './auth.js';
import { esc, shell, type PeerMembershipView } from './pages.js';
import type { BotRecord } from '../registry/bots-repo.js';
import type { PeerCapabilityCardRecord, PeerDirectoryEntry } from '../peer/types.js';

export interface PortalNetworkBot {
  botId: string;
  displayName: string;
  iconUrl?: string;
  owned: boolean;
  managedHere: boolean;
  acceptPeerMessages?: boolean;
  homePortalUrl?: string;
  connection: 'online' | 'offline' | 'unknown';
  capabilityCard?: PeerCapabilityCardRecord | PeerDirectoryEntry['capabilityCard'];
  cardStatus?: 'loaded' | 'unavailable';
  cardEditable?: boolean;
  scopeIds: string[];
}

export interface PortalNetworkScope extends PeerMembershipView {
  sourceBotId: string;
}

export interface PortalNetworkView {
  ownedBots: BotRecord[];
  bots: PortalNetworkBot[];
  scopes: PortalNetworkScope[];
  warnings: string[];
}

function safeJson(value: unknown): string {
  return JSON.stringify(value)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

export function renderPortalNetwork(opts: {
  session: PortalSession;
  view: PortalNetworkView;
  role: UserRole;
  isAdmin: boolean;
  focusBotId?: string;
  focusScopeId?: string;
  search?: string;
  availability?: 'available' | 'limited' | 'unavailable';
  networkView?: 'topology' | 'directory';
  peerEnvironment?: 'prod' | 'test';
  notice?: string;
  samplePreview?: boolean;
  canPreviewSample?: boolean;
}): string {
  const { session, view, role, isAdmin } = opts;
  const peerEnvironment = opts.peerEnvironment ?? 'prod';
  const samplePreview = Boolean(opts.samplePreview);
  const scope = opts.focusScopeId && view.scopes.some((item) => item.scopeId === opts.focusScopeId)
    ? opts.focusScopeId
    : '';
  const data = {
    owner: { id: `owner:${session.oid}`, displayName: session.name || session.upn || 'Name unavailable' },
    bots: view.bots,
    scopes: view.scopes,
    samplePreview,
    focusBotId: opts.focusBotId && view.bots.some((bot) => bot.botId === opts.focusBotId)
      ? opts.focusBotId
      : (samplePreview ? view.bots[0]?.botId : undefined),
    focusScopeId: scope || undefined,
    filters: {
      q: opts.search ?? '',
      scope,
      availability: opts.availability ?? '',
      view: opts.networkView,
      environment: peerEnvironment,
    },
  };
  const warning = view.warnings.length
    ? `<div class="flash warn" role="status"><b>Some network data is unavailable.</b><ul>${view.warnings.map((item) => `<li>${esc(item)}</li>`).join('')}</ul></div>`
    : '';
  const empty = !samplePreview && view.ownedBots.length === 0
    ? `<div class="card network-empty"><h2>No bots yet</h2><p class="muted">Register a bot before exploring its known Peer network.</p><a class="btn" href="/portal/register">+ Register bot</a></div>`
    : '';
  const sampleAction = opts.canPreviewSample && !samplePreview && view.scopes.length === 0
    ? `<a class="btn btn-neutral btn-sm" href="/portal?tab=network&environment=${peerEnvironment}&sample=1">Preview sample data</a>`
    : '';
  const sampleBanner = samplePreview
    ? `<div class="network-sample-bar" role="status"><span><b>Sample preview (read-only)</b> — fictional bots and chats on Test so you can inspect the Network layout without touching real Peer data.</span><a class="btn btn-neutral btn-sm" href="/portal?tab=network&environment=${peerEnvironment}">Back to live data</a></div>`
    : '';
  const body = `
    <div class="network-heading"><h1>Network</h1>
    <div class="network-head-actions">${sampleAction}<nav class="network-environment" aria-label="Peer environment">
      <a${peerEnvironment === 'prod' ? ' class="active" aria-current="page"' : ''} href="/portal?tab=network&environment=prod">Production</a>
      <a${peerEnvironment === 'test' ? ' class="active" aria-current="page"' : ''} href="/portal?tab=network&environment=test">Test</a>
    </nav></div></div>
    ${opts.notice ? `<div class="flash ok" role="status">${esc(opts.notice)}</div>` : ''}
    ${sampleBanner}
    ${warning}
    ${empty || `<div class="network-toolbar-wrap">
      <div class="network-toolbar">
        <label class="network-search"><span class="sr-only">Search network</span><input id="network-search" type="search" maxlength="80" value="${esc(opts.search ?? '')}" placeholder="Search bots, skills or chats"></label>
        <label><span class="sr-only">Exact chat or thread</span><select id="network-scope"><option value="">All authorized chats</option></select></label>
        <label><span class="sr-only">Declared availability</span><select id="network-availability"><option value="">Any availability</option><option value="available">Available</option><option value="limited">Limited</option><option value="unavailable">Unavailable</option></select></label>
        <label class="network-online-toggle"><input id="network-online-only" type="checkbox"><span>Online only</span></label>
        <div class="network-view-switch" aria-label="Network view">
          <button type="button" data-view="directory" aria-pressed="false">Directory</button>
          <button type="button" data-view="topology" aria-pressed="false">Topology</button>
        </div>
      </div>
    </div>
    <section class="network-workspace" aria-label="Your authorized Twin network">
      <div class="network-content">
        <div class="network-main">
          <div id="network-graph-wrap" data-canvas="midnight" data-layout="constellation">
            <div class="network-stage-hud" aria-label="Canvas display controls">
              <div class="network-hud-actions">
                <span class="network-hud-badge"><i class="network-hud-dot" aria-hidden="true"></i><span id="network-live-summary"></span></span>
                <div class="network-canvas-switch" role="group" aria-label="Topology layout">
                  <button type="button" data-graph-layout="constellation" aria-pressed="true">Constellation</button>
                  <button type="button" data-graph-layout="columns" aria-pressed="false">Columns</button>
                </div>
              </div>
              <div class="network-hud-actions">
                <div class="network-canvas-switch" role="group" aria-label="Canvas theme">
                  <button type="button" data-canvas-theme="midnight" aria-pressed="true">Midnight</button>
                  <button type="button" data-canvas-theme="studio" aria-pressed="false">Light</button>
                </div>
                <button type="button" id="network-motion" class="network-hud-btn" aria-pressed="true">Live pulses</button>
              </div>
            </div>
            <svg id="network-graph" viewBox="-560 -470 1120 940" role="group" aria-label="Owner, bots, and exact chats"></svg>
            <div id="network-focus-chip" class="network-focus-chip" hidden><span id="network-focus-text"></span><button type="button" id="network-focus-reset">Reset</button></div>
            <div class="network-graph-tools" aria-label="Graph controls"><button type="button" id="network-zoom-out" aria-label="Zoom out">−</button><button type="button" id="network-fit">Fit</button><button type="button" id="network-zoom-in" aria-label="Zoom in">+</button></div>
            <div id="network-stage-tip" class="network-stage-tip" role="tooltip" hidden></div>
          </div>
          <div id="network-directory" aria-label="Authorized bot directory" hidden></div>
          <div id="network-no-results" class="network-empty" hidden><p>No matching bots or chats in this authorized view.</p><button type="button" class="btn btn-neutral" id="network-clear">Clear filters</button></div>
        </div>
        <aside id="network-detail" aria-label="Selection details" aria-live="polite" hidden></aside>
      </div>
      <div class="network-status"><span id="network-status" role="status"></span><span><i class="network-key owner"></i>Owner <i class="network-key bot"></i>Bot <i class="network-key chat"></i>💬 Group chat · # Channel</span></div>
    </section>
    <script id="network-data" type="application/json">${safeJson(data)}</script>
    <script>${NETWORK_SCRIPT}</script>`}
  `;
  return shell('Network', session, body, { role, isAdmin, section: 'network' });
}

const NETWORK_SCRIPT = String.raw`
(function(){
  'use strict';
  var data = JSON.parse(document.getElementById('network-data').textContent);
  var svg = document.getElementById('network-graph');
  var graphWrap = document.getElementById('network-graph-wrap');
  var directory = document.getElementById('network-directory');
  var detail = document.getElementById('network-detail');
  var noResults = document.getElementById('network-no-results');
  var search = document.getElementById('network-search');
  var scopeSelect = document.getElementById('network-scope');
  var availability = document.getElementById('network-availability');
  var onlineOnly = document.getElementById('network-online-only');
  var liveSummary = document.getElementById('network-live-summary');
  var motionBtn = document.getElementById('network-motion');
  var focusChip = document.getElementById('network-focus-chip');
  var focusText = document.getElementById('network-focus-text');
  var focusReset = document.getElementById('network-focus-reset');
  var stageTip = document.getElementById('network-stage-tip');
  var prefersReduced = typeof matchMedia==='function'&&matchMedia('(prefers-reduced-motion:reduce)').matches;
  var savedLayout = 'constellation';
  try { var storedL = window.localStorage && window.localStorage.getItem('twin.network.layout'); if (storedL === 'columns' || storedL === 'constellation') savedLayout = storedL; } catch(_) {}
  var state = {
    q:data.filters.q||'',
    scope:data.filters.scope||'',
    availability:data.filters.availability||'',
    onlineOnly:false,
    selected:data.focusBotId||data.focusScopeId||null,
    hovered:null,
    layout:savedLayout,
    canvasTheme:'midnight',
    motion:!prefersReduced,
    view:data.filters.view||(matchMedia('(max-width:760px)').matches?'directory':'topology')
  };
  var editor = { dirty:false, kind:null, botId:null, baseline:'', saving:false };
  var camera = { x:-560, y:-470, w:1120, h:940 };
  var fitMaxW = 2800;
  var camAnim = null;
  var positions = new Map();
  var nodeMeta = new Map();
  var ringRadii = { own:116, scope:260, peer:396 };
  var ownerBoxCols = { w:216, h:136 };
  var primaryScopeOf = new Map();
  var pulseParticles = [];
  var drag = null;
  var esc = function(value){ return String(value == null ? '' : value).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];}); };
  // All dynamic text interpolated into setMarkup() passes through esc() above.
  var ttPolicy = window.trustedTypes && window.trustedTypes.createPolicy
    ? window.trustedTypes.createPolicy('twin-network-ui', { createHTML: function(s){ return s; } })
    : null;
  function setMarkup(el, markup){ el.innerHTML = ttPolicy ? ttPolicy.createHTML(markup) : markup; }
  var nameOf = function(value){return String(value||'').trim()||'Name unavailable';};
  var initial = function(name){ return (nameOf(name).charAt(0) || 'T').toUpperCase(); };
  var cardOf = function(bot){ return bot.capabilityCard; };
  var scopeBy = function(id){ return data.scopes.find(function(scope){return scope.scopeId===id;}); };
  var botBy = function(id){ return data.bots.find(function(bot){return bot.botId===id;}); };
  var scopeName = function(id){var scope=scopeBy(id);return scope?nameOf(scope.displayName):'Name unavailable';};
  function connectionState(bot){return bot.connection==='online'?'online':bot.connection==='offline'?'offline':'unknown';}
  function connectionLabel(bot){var connection=connectionState(bot);return connection==='online'?'Online':connection==='offline'?'Offline':'Status unknown';}
  function connectionDescription(bot){return connectionState(bot)==='unknown'?'No trustworthy connection snapshot was returned. This is not an offline result.':'Bot connection at page load; separate from declared availability';}
  function connectionBadge(bot){return '<span class="network-presence '+connectionState(bot)+'" title="'+connectionDescription(bot)+'">'+connectionLabel(bot)+'</span>';}
  function botBox(bot){
    if(state.layout==='columns')return {w:164,h:68};
    return bot.owned?{w:116,h:72}:{w:112,h:64};
  }
  function scopeBox(){return {w:176,h:40};}
  function peerTone(name){
    var h=0,s=String(name||'T');
    for(var i=0;i<s.length;i++)h=(h*31+s.charCodeAt(i))>>>0;
    return h%6;
  }

  function resolveOverlaps(ids){
    var boxes=ids.map(function(id){
      var p=positions.get(id),meta=nodeMeta.get(id);
      if(!p||!meta)return null;
      return {id:id,p:p,hw:meta.w/2+5,hh:meta.h/2+5,fixed:id===data.owner.id};
    }).filter(Boolean);
    for(var pass=0;pass<24;pass++){
      var moved=false;
      for(var i=0;i<boxes.length;i++){
        for(var j=i+1;j<boxes.length;j++){
          var a=boxes[i],b=boxes[j];
          var dx=b.p.x-a.p.x,dy=b.p.y-a.p.y;
          var ox=(a.hw+b.hw)-Math.abs(dx),oy=(a.hh+b.hh)-Math.abs(dy);
          if(ox>0&&oy>0){
            moved=true;
            var pushX=0,pushY=0;
            if(ox<oy)pushX=(dx>=0?1:-1)*(ox+2);
            else pushY=(dy>=0?1:-1)*(oy+2);
            if(a.fixed){b.p.x+=pushX;b.p.y+=pushY;}
            else if(b.fixed){a.p.x-=pushX;a.p.y-=pushY;}
            else{a.p.x-=pushX/2;a.p.y-=pushY/2;b.p.x+=pushX/2;b.p.y+=pushY/2;}
          }
        }
      }
      if(!moved)break;
    }
  }

  function seedColumns(){
    positions.clear();
    nodeMeta.clear();
    primaryScopeOf.clear();
    var owned=data.bots.filter(function(b){return b.owned;});
    var peers=data.bots.filter(function(b){return !b.owned;});
    var scopes=data.scopes;
    var ownerCols=Math.max(1,Math.min(3,Math.ceil(owned.length/9)));
    var ownerW=ownerCols*180+36;
    var ownerH=(Math.max(1,Math.ceil(owned.length/ownerCols))-1)*88+136;
    var peerCols=Math.max(1,Math.min(3,Math.ceil(peers.length/7)));
    var peerRows=Math.ceil(peers.length/peerCols),peerH=Math.max(68,(peerRows-1)*88+68);
    var stacked=peers.length>0&&owned.length+peers.length<=10&&scopes.length>0;
    var sb=scopeBox(),bb=botBox({owned:true});
    peers.sort(function(a,b){
      var first=function(bot){var idx=scopes.findIndex(function(s){return bot.scopeIds.includes(s.scopeId);});return idx<0?scopes.length:idx;};
      return first(a)-first(b)||nameOf(a.displayName).localeCompare(nameOf(b.displayName));
    });
    if(stacked){
      var totalBots=owned.length+peers.length;
      ownerCols=1;ownerW=216;ownerH=Math.max(1,owned.length)*86+44;
      ownerBoxCols={w:ownerW,h:ownerH};
      var botX=150,scopeX=570,ownerTop=56;
      positions.set(data.owner.id,{x:botX,y:ownerTop+ownerH/2});
      nodeMeta.set(data.owner.id,{kind:'owner',w:ownerW,h:ownerH,angle:0});
      owned.forEach(function(bot,idx){
        positions.set(bot.botId,{x:botX,y:ownerTop+68+idx*86});
        nodeMeta.set(bot.botId,{kind:'owned',w:bb.w,h:bb.h,angle:0});
      });
      var peerStart=ownerTop+ownerH+48;
      peers.forEach(function(bot,idx){
        positions.set(bot.botId,{x:botX,y:peerStart+idx*86});
        nodeMeta.set(bot.botId,{kind:'peer',w:bb.w,h:bb.h,angle:0});
      });
      var totalH=Math.max(totalBots*86+90,scopes.length*116+90,380,peerStart+peers.length*86+24);
      scopes.forEach(function(scope,idx){
        positions.set(scope.scopeId,{x:scopeX,y:totalH*(idx+1)/(scopes.length+1)});
        nodeMeta.set(scope.scopeId,{kind:'scope',w:sb.w,h:sb.h,angle:0});
      });
      return;
    }
    ownerBoxCols={w:ownerW,h:ownerH};
    var height=Math.max(ownerH,peerH,scopes.length*112,300)+48;
    var owner={x:ownerW/2+24,y:height/2},scopeX=ownerW+186;
    positions.set(data.owner.id,owner);
    nodeMeta.set(data.owner.id,{kind:'owner',w:ownerW,h:ownerH,angle:0});
    owned.forEach(function(bot,idx){
      positions.set(bot.botId,{x:owner.x+(idx%ownerCols-(ownerCols-1)/2)*180,y:owner.y-ownerH/2+78+Math.floor(idx/ownerCols)*88});
      nodeMeta.set(bot.botId,{kind:'owned',w:bb.w,h:bb.h,angle:0});
    });
    scopes.forEach(function(scope,idx){
      positions.set(scope.scopeId,{x:scopeX,y:height*(idx+1)/(scopes.length+1)});
      nodeMeta.set(scope.scopeId,{kind:'scope',w:sb.w,h:sb.h,angle:0});
    });
    peers.forEach(function(bot,idx){
      positions.set(bot.botId,{x:scopeX+220+(idx%peerCols)*180,y:(height-peerH)/2+34+Math.floor(idx/peerCols)*88});
      nodeMeta.set(bot.botId,{kind:'peer',w:bb.w,h:bb.h,angle:0});
    });
  }

  function seed(){
    if(state.layout==='columns'){seedColumns();return;}
    positions.clear();
    nodeMeta.clear();
    primaryScopeOf.clear();
    var owned=data.bots.filter(function(b){return b.owned;});
    var peers=data.bots.filter(function(b){return !b.owned;});
    var scopes=data.scopes;
    var scopeIds=new Set(scopes.map(function(s){return s.scopeId;}));

    positions.set(data.owner.id,{x:0,y:0});
    nodeMeta.set(data.owner.id,{kind:'owner',w:84,h:84,angle:0});

    var scopePeers=new Map();
    scopes.forEach(function(s){scopePeers.set(s.scopeId,[]);});
    var orphanPeers=[];
    peers.forEach(function(p){
      var prim=p.scopeIds.find(function(id){return scopeIds.has(id);});
      if(prim){scopePeers.get(prim).push(p);primaryScopeOf.set(p.botId,prim);}
      else orphanPeers.push(p);
    });

    var rOwn=Math.max(114,Math.ceil((owned.length*146)/(Math.PI*2)));
    var rScope=Math.max(rOwn+136,Math.ceil((Math.max(1,scopes.length)*204)/(Math.PI*2)));
    ringRadii={own:rOwn,scope:rScope,peer:rScope+132};

    var weights=scopes.map(function(s){return Math.max(3.2,(scopePeers.get(s.scopeId).length)+1.2);});
    var totalW=weights.reduce(function(acc,w){return acc+w;},0)||1;
    var cursor=-Math.PI*0.56;
    var scopeSectors=new Map();
    var maxPeerR=rScope+120;

    scopes.forEach(function(s,idx){
      var span=(weights[idx]/totalW)*Math.PI*2;
      var mid=cursor+span/2;
      scopeSectors.set(s.scopeId,{start:cursor,end:cursor+span,mid:mid,span:span});
      var sb=scopeBox();
      positions.set(s.scopeId,{x:Math.cos(mid)*rScope,y:Math.sin(mid)*rScope});
      nodeMeta.set(s.scopeId,{kind:'scope',w:sb.w,h:sb.h,angle:mid});

      var list=scopePeers.get(s.scopeId);
      var pad=Math.min(0.08,span*0.12);
      var usable=Math.max(0.04,span-pad*2);
      var placed=0,ringIndex=0;
      while(placed<list.length){
        var r=rScope+118+ringIndex*82;
        var cap=Math.max(1,Math.floor((usable*r)/130));
        var slice=list.slice(placed,placed+cap);
        var pb=botBox({owned:false});
        slice.forEach(function(p,si){
          var frac=slice.length===1?0.5:si/(slice.length-1);
          var ang=cursor+pad+frac*usable;
          positions.set(p.botId,{x:Math.cos(ang)*r,y:Math.sin(ang)*r});
          nodeMeta.set(p.botId,{kind:'peer',w:pb.w,h:pb.h,angle:ang,ring:ringIndex});
        });
        if(r>maxPeerR)maxPeerR=r;
        placed+=slice.length;
        ringIndex++;
      }
      cursor+=span;
    });

    if(orphanPeers.length){
      var rOrph=maxPeerR+86,pbO=botBox({owned:false});
      orphanPeers.forEach(function(p,idx){
        var ang=-Math.PI/2+(idx/orphanPeers.length)*Math.PI*2;
        positions.set(p.botId,{x:Math.cos(ang)*rOrph,y:Math.sin(ang)*rOrph});
        nodeMeta.set(p.botId,{kind:'peer',w:pbO.w,h:pbO.h,angle:ang,ring:0});
      });
    }
    ringRadii.peer=Math.min(maxPeerR,rScope+156);

    var ownedAngles=owned.map(function(b,idx){
      var angs=b.scopeIds.filter(function(id){return scopeSectors.has(id);}).map(function(id){return scopeSectors.get(id).mid;});
      var ang;
      if(angs.length){
        var sx=angs.reduce(function(a,v){return a+Math.cos(v);},0);
        var sy=angs.reduce(function(a,v){return a+Math.sin(v);},0);
        ang=Math.atan2(sy,sx);
      }else{
        ang=-Math.PI/2+(idx/Math.max(1,owned.length))*Math.PI*2;
      }
      return {bot:b,ang:ang};
    }).sort(function(a,b){return a.ang-b.ang;});

    var minSep=(Math.PI*2)/Math.max(5,ownedAngles.length+0.4);
    for(var pass=0;pass<6;pass++){
      for(var i=0;i<ownedAngles.length;i++){
        var next=ownedAngles[(i+1)%ownedAngles.length];
        var diff=next.ang-ownedAngles[i].ang;
        if(i===ownedAngles.length-1)diff+=Math.PI*2;
        if(diff<minSep){
          var push=(minSep-diff)/2;
          ownedAngles[i].ang-=push;
          next.ang+=push;
        }
      }
    }
    var ob=botBox({owned:true});
    ownedAngles.forEach(function(item){
      positions.set(item.bot.botId,{x:Math.cos(item.ang)*rOwn,y:Math.sin(item.ang)*rOwn});
      nodeMeta.set(item.bot.botId,{kind:'owned',w:ob.w,h:ob.h,angle:item.ang});
    });

    resolveOverlaps([data.owner.id].concat(data.bots.map(function(b){return b.botId;}),scopes.map(function(s){return s.scopeId;})));
  }
  function searchableBot(bot){
    var card=cardOf(bot);
    return [nameOf(bot.displayName)]
      .concat(card&&card.capabilities||[],card&&card.interests||[],bot.scopeIds.map(scopeName))
      .join(' ').toLowerCase();
  }
  function filtered(){
    var q=state.q.trim().toLowerCase();
    var scopes=data.scopes.filter(function(scope){return !state.scope||scope.scopeId===state.scope;});
    var scopeIds=new Set(scopes.map(function(scope){return scope.scopeId;}));
    var bots=data.bots.filter(function(bot){
      if(state.scope&&!bot.scopeIds.some(function(id){return scopeIds.has(id);}))return false;
      var card=cardOf(bot);
      if(state.availability&&(!card||card.availability!==state.availability))return false;
      if(state.onlineOnly&&connectionState(bot)!=='online')return false;
      return !q||searchableBot(bot).includes(q);
    });
    if(q){
      var linked=new Set();
      bots.forEach(function(bot){bot.scopeIds.forEach(function(id){linked.add(id);});});
      scopes=scopes.filter(function(scope){
        return nameOf(scope.displayName).toLowerCase().includes(q)||linked.has(scope.scopeId);
      });
    }
    return {bots:bots,scopes:scopes};
  }
  function applyCamera(){svg.setAttribute('viewBox',[camera.x.toFixed(1),camera.y.toFixed(1),camera.w.toFixed(1),camera.h.toFixed(1)].join(' '));}
  function animateCamera(target,duration){
    if(typeof requestAnimationFrame!=='function'||prefersReduced){camera=target;applyCamera();return;}
    if(camAnim&&typeof cancelAnimationFrame==='function')cancelAnimationFrame(camAnim);
    var start={x:camera.x,y:camera.y,w:camera.w,h:camera.h};
    var t0=typeof performance!=='undefined'?performance.now():Date.now();
    var dur=duration||320;
    function step(now){
      var p=Math.min(1,(now-t0)/dur),e=1-Math.pow(1-p,3);
      camera={x:start.x+(target.x-start.x)*e,y:start.y+(target.y-start.y)*e,w:start.w+(target.w-start.w)*e,h:start.h+(target.h-start.h)*e};
      applyCamera();
      if(p<1)camAnim=requestAnimationFrame(step);else camAnim=null;
    }
    camAnim=requestAnimationFrame(step);
  }
  function maxZoomWidth(){return Math.max(2800,fitMaxW,camera.w);}
  function zoom(factor){
    var w=Math.max(400,Math.min(maxZoomWidth(),camera.w*factor)),h=camera.h*w/camera.w;
    animateCamera({x:camera.x+(camera.w-w)/2,y:camera.y+(camera.h-h)/2,w:w,h:h},200);
  }
  function svgPoint(event){return new DOMPoint(event.clientX,event.clientY).matrixTransform(svg.getScreenCTM().inverse());}
  function moveNode(id,x,y){
    var before=positions.get(id);
    if(id===data.owner.id&&before){
      data.bots.filter(function(candidate){return candidate.owned;}).forEach(function(candidate){
        var p=positions.get(candidate.botId);
        if(p)positions.set(candidate.botId,{x:p.x+x-before.x,y:p.y+y-before.y});
      });
    }
    positions.set(id,{x:x,y:y});
  }
  function computeFitBox(ids){
    var rect=typeof svg.getBoundingClientRect==='function'?svg.getBoundingClientRect():null;
    var aspect=(rect&&rect.width>40&&rect.height>40)?rect.width/rect.height:1.25;
    var bounds=ids.map(function(id){
      var p=positions.get(id),meta=nodeMeta.get(id)||{w:120,h:64};
      if(!p)return null;
      return {left:p.x-meta.w/2,right:p.x+meta.w/2,top:p.y-meta.h/2,bottom:p.y+meta.h/2};
    }).filter(Boolean);
    if(!bounds.length)return {x:-560,y:-470,w:1120,h:940};
    var left=Math.min.apply(null,bounds.map(function(b){return b.left;}))-46;
    var right=Math.max.apply(null,bounds.map(function(b){return b.right;}))+46;
    var top=Math.min.apply(null,bounds.map(function(b){return b.top;}))-56;
    var bottom=Math.max.apply(null,bounds.map(function(b){return b.bottom;}))+74;
    var w=Math.max(580,right-left),h=Math.max(460,bottom-top);
    if(w/h>aspect)h=w/aspect;else w=h*aspect;
    var cx=(left+right)/2,cy=(top+bottom)/2;
    return {x:cx-w/2,y:cy-h/2,w:w,h:h};
  }
  function fit(items,smooth){
    var ids=[data.owner.id].concat(items.bots.map(function(b){return b.botId;}),items.scopes.map(function(s){return s.scopeId;}));
    var box=computeFitBox(ids);
    fitMaxW=Math.max(2800,box.w*2.5);
    if(smooth)animateCamera(box,340);else{camera=box;applyCamera();}
  }
  function curvedEdge(a,b,bend){
    var mx=(a.x+b.x)/2,my=(a.y+b.y)/2,dx=b.x-a.x,dy=b.y-a.y,len=Math.hypot(dx,dy)||1;
    var cx=mx+(-dy/len)*bend,cy=my+(dx/len)*bend;
    return 'M'+a.x.toFixed(1)+' '+a.y.toFixed(1)+' Q'+cx.toFixed(1)+' '+cy.toFixed(1)+' '+b.x.toFixed(1)+' '+b.y.toFixed(1);
  }
  function renderGraph(items){
    var visibleScopes=new Set(items.scopes.map(function(s){return s.scopeId;}));
    var focusId=state.hovered||state.selected;
    var selectedBot=items.bots.find(function(bot){return bot.botId===focusId;});
    var selectedScope=visibleScopes.has(focusId),selectedOwner=focusId===data.owner.id;
    var focused=!!selectedBot||selectedScope||selectedOwner,related=new Set(),twohop=new Set();
    if(focused){
      related.add(focusId);
      if(selectedBot){
        var myScopes=new Set();
        selectedBot.scopeIds.forEach(function(id){if(visibleScopes.has(id)){related.add(id);myScopes.add(id);}});
        if(selectedBot.owned){
          related.add(data.owner.id);
          items.bots.forEach(function(candidate){
            if(!candidate.owned&&candidate.scopeIds.some(function(id){return myScopes.has(id);}))twohop.add(candidate.botId);
          });
        }else{
          items.bots.forEach(function(candidate){
            if(candidate.owned&&candidate.scopeIds.some(function(id){return myScopes.has(id);}))twohop.add(candidate.botId);
          });
        }
      }else{
        items.bots.forEach(function(bot){
          if(selectedOwner?bot.owned:bot.scopeIds.includes(focusId)){
            related.add(bot.botId);
            if(bot.owned)related.add(data.owner.id);
            if(selectedOwner)bot.scopeIds.forEach(function(id){if(visibleScopes.has(id))related.add(id);});
          }
        });
      }
    }
    var dimmed=function(id){return focused&&!related.has(id)?' dimmed':'';};
    var twohopAttr=function(id){return twohop.has(id)?' data-twohop="true"':'';};

    var isCols=state.layout==='columns';
    var orbits=isCols?'':'<g class="network-orbits" aria-hidden="true">'
      +'<circle class="network-orbit core" cx="0" cy="0" r="'+ringRadii.own+'"/>'
      +'<circle class="network-orbit" cx="0" cy="0" r="'+ringRadii.scope+'"/>'
      +'<circle class="network-orbit outer" cx="0" cy="0" r="'+ringRadii.peer+'"/>'
      +'<text class="network-col-label" x="0" y="'+(-ringRadii.own-10)+'" text-anchor="middle">My Twins</text>'
      +'<text class="network-col-label" x="0" y="'+(-ringRadii.scope-10)+'" text-anchor="middle">Shared chats</text>'
      +'<text class="network-col-label" x="0" y="'+(-ringRadii.peer-10)+'" text-anchor="middle">Peers</text>'
      +'</g>';

    var ownerPos=positions.get(data.owner.id)||{x:0,y:0};
    var spokes=isCols?'':items.bots.filter(function(b){return b.owned;}).map(function(bot){
      var bp=positions.get(bot.botId);
      if(!bp)return '';
      var active=!focused||(related.has(bot.botId)&&related.has(data.owner.id));
      return '<line class="network-spoke'+(focused?(active?' active':' dimmed'):'')+'" x1="'+ownerPos.x.toFixed(1)+'" y1="'+ownerPos.y.toFixed(1)+'" x2="'+bp.x.toFixed(1)+'" y2="'+bp.y.toFixed(1)+'"/>';
    }).join('');

    var edges=[];
    items.bots.forEach(function(bot){
      bot.scopeIds.forEach(function(scopeId){
        if(visibleScopes.has(scopeId))edges.push([bot.botId,scopeId,bot.owned?'inner':'outer',connectionState(bot)==='online']);
      });
    });
    var paths=edges.map(function(edge){
      var a=positions.get(edge[0]),b=positions.get(edge[1]);
      if(!a||!b)return '';
      var active=edge[0]===focusId||edge[1]===focusId||(selectedOwner&&botBy(edge[0]).owned);
      var isTwohop=!active&&focused&&((related.has(edge[1])&&twohop.has(edge[0]))||(related.has(edge[0])&&twohop.has(edge[1])));
      var isSecondary=!isCols&&edge[2]==='outer'&&primaryScopeOf.get(edge[0])!==edge[1];
      var d;
      if(isCols){
        var dir=a.x<b.x?1:-1,start=a.x+dir*82,end=b.x-dir*88,mid=(start+end)/2;
        d='M'+start.toFixed(1)+' '+a.y.toFixed(1)+' C'+mid.toFixed(1)+' '+a.y.toFixed(1)+' '+mid.toFixed(1)+' '+b.y.toFixed(1)+' '+end.toFixed(1)+' '+b.y.toFixed(1);
      }else{
        var bend=edge[2]==='inner'?14:(isSecondary?26:8);
        d=curvedEdge(a,b,bend);
      }
      return '<path class="network-edge'+(focused?(active?' selected':' dimmed'):'')+'" data-tier="'+edge[2]+'" data-online="'+(edge[3]?'1':'0')+'"'+(isTwohop?' data-twohop="true"':'')+(isSecondary?' data-secondary="true"':'')+' d="'+d+'"/>';
    }).join('');

    var owner=isCols
      ? '<g class="network-node owner'+dimmed(data.owner.id)+(state.selected===data.owner.id?' selected':'')+'" data-id="'+esc(data.owner.id)+'" tabindex="0" role="button" transform="translate('+ownerPos.x.toFixed(1)+','+ownerPos.y.toFixed(1)+')"><rect x="'+(-ownerBoxCols.w/2)+'" y="'+(-ownerBoxCols.h/2)+'" width="'+ownerBoxCols.w+'" height="'+ownerBoxCols.h+'" rx="18"/><text text-anchor="middle" y="'+(-ownerBoxCols.h/2+28)+'">'+esc(nameOf(data.owner.displayName))+' (you)</text></g>'
      : '<g class="network-node owner'+dimmed(data.owner.id)+(state.selected===data.owner.id?' selected':'')+'" data-id="'+esc(data.owner.id)+'" tabindex="0" role="button" transform="translate('+ownerPos.x.toFixed(1)+','+ownerPos.y.toFixed(1)+')"><rect x="-42" y="-42" width="84" height="84" rx="42"/><circle class="network-radar" cx="0" cy="-6" r="26"/><circle class="network-owner-core" cx="0" cy="-6" r="22"/><text class="network-owner-initial" text-anchor="middle" y="-1" aria-hidden="true">'+esc(initial(data.owner.displayName))+'</text><text class="network-owner-name" text-anchor="middle" y="31">'+esc(nameOf(data.owner.displayName))+' (you)</text></g>';

    var chats=items.scopes.map(function(scope){
      var p=positions.get(scope.scopeId),sb=scopeBox(),name=nameOf(scope.displayName),icon=scope.kind==='channel'?'#':'💬';
      var count=items.bots.filter(function(b){return b.scopeIds.includes(scope.scopeId);}).length;
      return '<g class="network-node chat'+dimmed(scope.scopeId)+(state.selected===scope.scopeId?' selected':'')+'" data-id="'+esc(scope.scopeId)+'" tabindex="0" role="button" transform="translate('+p.x.toFixed(1)+','+p.y.toFixed(1)+')"><rect x="'+(-sb.w/2)+'" y="'+(-sb.h/2)+'" width="'+sb.w+'" height="'+sb.h+'" rx="20"/><foreignObject x="'+(-sb.w/2)+'" y="'+(-sb.h/2)+'" width="'+sb.w+'" height="'+sb.h+'" class="network-chat-fo"><div xmlns="http://www.w3.org/1999/xhtml" class="network-chat-pill"><span class="network-chat-icon" aria-hidden="true">'+icon+'</span><span class="network-chat-name">'+esc(name)+'</span><span class="network-chat-count" aria-hidden="true">'+count+'</span></div></foreignObject><title>'+esc((scope.kind==='channel'?'Channel: ':'Group chat: ')+name+' · '+count+' bots')+'</title></g>';
    }).join('');

    var botIconMarkup=function(bot){
      return bot.iconUrl
        ? '<img src="'+esc(bot.iconUrl)+'" alt="" loading="lazy"/>'
        : '';
    };
    var bots=items.bots.map(function(bot){
      var p=positions.get(bot.botId),bb=botBox(bot),name=nameOf(bot.displayName),klass=bot.owned?' own':' peer',connection=connectionState(bot);
      if(isCols){
        var width=connection==='unknown'?116:76;
        return '<g class="network-node bot'+klass+' tone-'+peerTone(name)+dimmed(bot.botId)+(state.selected===bot.botId?' selected':'')+'" data-id="'+esc(bot.botId)+'"'+twohopAttr(bot.botId)+' tabindex="0" role="button" aria-label="'+esc(name)+' · '+connectionLabel(bot)+'" transform="translate('+p.x.toFixed(1)+','+p.y.toFixed(1)+')"><rect x="-82" y="-34" width="164" height="68" rx="12"/><foreignObject x="-73" y="-16" width="32" height="32" aria-hidden="true"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-avatar" data-initial="'+esc(initial(name))+'" data-connection="'+connection+'" data-kind="'+(bot.owned?'own':'peer')+'">'+botIconMarkup(bot)+'</div></foreignObject><foreignObject x="-31" y="-25" width="106" height="22"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-label">'+esc(name)+'</div></foreignObject> '
          +'<g class="network-graph-presence '+connection+'" aria-hidden="true" transform="translate(18,16)"><rect x="'+(-width/2)+'" y="-11" width="'+width+'" height="22" rx="11"/><circle cx="'+(-width/2+13)+'" r="3.5"/><text x="7" y="4" text-anchor="middle">'+connectionLabel(bot)+'</text></g><title>'+esc(name)+' · '+connectionLabel(bot)+' · '+connectionDescription(bot)+'</title></g>';
      }
      var avSize=bot.owned?36:30,avY=bot.owned?-32:-29,lblY=bot.owned?6:3,presY=bot.owned?27:23,pw=connection==='unknown'?96:62;
      return '<g class="network-node bot'+klass+' tone-'+peerTone(name)+dimmed(bot.botId)+(state.selected===bot.botId?' selected':'')+'" data-id="'+esc(bot.botId)+'"'+twohopAttr(bot.botId)+' tabindex="0" role="button" aria-label="'+esc(name)+' · '+connectionLabel(bot)+'" transform="translate('+p.x.toFixed(1)+','+p.y.toFixed(1)+')"><rect x="'+(-bb.w/2)+'" y="'+(-bb.h/2)+'" width="'+bb.w+'" height="'+bb.h+'" rx="14"/><circle class="network-bot-halo" cx="0" cy="'+(avY+avSize/2)+'" r="'+(avSize/2+3)+'"/><foreignObject x="'+(-avSize/2)+'" y="'+avY+'" width="'+avSize+'" height="'+avSize+'" aria-hidden="true"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-avatar" data-initial="'+esc(initial(name))+'" data-connection="'+connection+'" data-kind="'+(bot.owned?'own':'peer')+'">'+botIconMarkup(bot)+'</div></foreignObject><foreignObject x="'+(-bb.w/2+4)+'" y="'+lblY+'" width="'+(bb.w-8)+'" height="17"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-label">'+esc(name)+'</div></foreignObject> '
        +'<g class="network-graph-presence '+connection+'" aria-hidden="true" transform="translate(0,'+presY+')"><rect x="'+(-pw/2)+'" y="-8" width="'+pw+'" height="16" rx="8"/><circle cx="'+(-pw/2+9)+'" r="3"/><text x="5" y="3" text-anchor="middle">'+connectionLabel(bot)+'</text></g><title>'+esc(name)+' · '+connectionLabel(bot)+' · '+connectionDescription(bot)+'</title></g>';
    }).join('');

    setMarkup(svg,orbits+owner+spokes+paths+'<g id="network-pulse-layer" aria-hidden="true"></g>'+chats+bots);
    svg.querySelectorAll('[data-id]').forEach(function(el){
      el.setAttribute('aria-pressed',String(el.dataset.id===state.selected));
      el.onkeydown=function(e){
        if(e.key==='Enter'||e.key===' '){e.preventDefault();changeSelection(el.dataset.id);return;}
        if(!e.key.startsWith('Arrow'))return;
        e.preventDefault();var p=positions.get(el.dataset.id);
        moveNode(el.dataset.id,p.x+(e.key==='ArrowLeft'?-12:e.key==='ArrowRight'?12:0),p.y+(e.key==='ArrowUp'?-12:e.key==='ArrowDown'?12:0));
        renderGraph(filtered());var moved=svg.querySelector('[data-id="'+CSS.escape(el.dataset.id)+'"]');if(moved)moved.focus();
      };
      if(typeof el.addEventListener==='function'){
        el.addEventListener('pointerenter',function(ev){
          if(drag&&drag.moved)return;
          showTip(el.dataset.id,ev);
        });
        el.addEventListener('pointermove',function(ev){if(stageTip&&!stageTip.hidden)positionTip(ev);});
        el.addEventListener('pointerleave',function(){if(stageTip)stageTip.hidden=true;});
      }
    });
    initPulses();
  }
  function showTip(id,ev){
    if(!stageTip)return;
    var html='';
    if(id===data.owner.id){
      var ownCount=data.bots.filter(function(b){return b.owned;}).length;
      html='<b>'+esc(nameOf(data.owner.displayName))+' (you)</b><span class="tip-meta">Owner core · '+ownCount+' owned bots</span>';
    }else{
      var b=botBy(id),s=scopeBy(id);
      if(b){
        var card=cardOf(b);
        html='<b>'+esc(nameOf(b.displayName))+'</b><span class="tip-meta">'+(b.owned?'My bot':'Peer bot')+' · '+connectionLabel(b)+' · '+b.scopeIds.length+' chat(s)</span>';
        if(card&&card.capabilities&&card.capabilities.length)html+='<span class="tip-cap">'+esc(card.capabilities[0])+'</span>';
      }else if(s){
        var members=data.bots.filter(function(cand){return cand.scopeIds.includes(s.scopeId);}).length;
        html='<b>'+(s.kind==='channel'?'# ':'💬 ')+esc(nameOf(s.displayName))+'</b><span class="tip-meta">'+members+' authorized bot(s) · Click to spotlight</span>';
      }
    }
    if(!html)return;
    setMarkup(stageTip,html);
    stageTip.hidden=false;
    positionTip(ev);
  }
  function positionTip(ev){
    if(!stageTip||typeof graphWrap.getBoundingClientRect!=='function')return;
    var rect=graphWrap.getBoundingClientRect();
    var x=ev.clientX-rect.left+16,y=ev.clientY-rect.top+16;
    if(x+248>rect.width)x=ev.clientX-rect.left-252;
    if(y+100>rect.height)y=ev.clientY-rect.top-92;
    stageTip.style.left=Math.max(8,x)+'px';
    stageTip.style.top=Math.max(8,y)+'px';
  }
  function initPulses(){
    pulseParticles=[];
    if(typeof document.createElementNS!=='function'||typeof requestAnimationFrame!=='function')return;
    var layer=svg.querySelector('#network-pulse-layer');
    if(!layer||typeof layer.appendChild!=='function')return;
    var paths=Array.from(svg.querySelectorAll('path.network-edge[data-online="1"]'));
    paths.forEach(function(p,idx){
      if(p.getAttribute('data-secondary')==='true')return;
      if(p.getAttribute('data-tier')==='outer'&&idx%2===1)return;
      if(typeof p.getTotalLength!=='function')return;
      var len=p.getTotalLength();
      if(!len)return;
      var c=document.createElementNS('http://www.w3.org/2000/svg','circle');
      var isIn=p.getAttribute('data-tier')==='inner';
      c.setAttribute('r',isIn?'2.6':'2.1');
      c.setAttribute('class','network-pulse '+(isIn?'inner':'outer'));
      layer.appendChild(c);
      pulseParticles.push({el:c,path:p,len:len,t:Math.random(),speed:(isIn?0.16:0.11)+Math.random()*0.05});
    });
  }
  if(typeof requestAnimationFrame==='function'){
    var lastPulseFrame=typeof performance!=='undefined'?performance.now():Date.now();
    (function pulseTick(now){
      var dt=Math.min(0.05,(now-lastPulseFrame)/1000);
      lastPulseFrame=now;
      if(state.motion&&state.view==='topology'&&pulseParticles.length){
        for(var i=0;i<pulseParticles.length;i++){
          var p=pulseParticles[i];
          var cls=p.path.getAttribute('class')||'';
          if(cls.includes('dimmed')&&p.path.getAttribute('data-twohop')!=='true'){
            p.el.setAttribute('opacity','0');
            continue;
          }
          p.t=(p.t+dt*p.speed)%1;
          var pt=p.path.getPointAtLength(p.t*p.len);
          p.el.setAttribute('cx',pt.x.toFixed(1));
          p.el.setAttribute('cy',pt.y.toFixed(1));
          p.el.setAttribute('opacity',(Math.sin(p.t*Math.PI)*0.9).toFixed(2));
        }
      }else{
        for(var j=0;j<pulseParticles.length;j++)pulseParticles[j].el.setAttribute('opacity','0');
      }
      requestAnimationFrame(pulseTick);
    })(lastPulseFrame);
  }
  function availabilityLabel(card){return card?'Declared '+card.availability:'No declared availability';}
  function renderDirectory(items){
    setMarkup(directory,items.bots.filter(function(bot){return bot.owned||cardOf(bot);}).map(function(bot){
      var card=cardOf(bot),name=nameOf(bot.displayName),caps=card&&card.capabilities||[];
      var status=bot.managedHere?(card?(card.published?'Published':'Private draft'):'Create card'):(card?'Published card':'No published card');
      var tags=caps.slice(0,3).map(function(value){return '<span class="network-card-tag">'+esc(value)+'</span>';}).join('');
      if(!tags)tags='<span class="muted">No capabilities declared</span>';
      var chats=bot.scopeIds.map(scopeName);
      var chatCopy=chats.length?'Authorized chats: '+chats.slice(0,2).join(', ')+(chats.length>2?' +'+(chats.length-2):''):'No authorized chats reported';
      return '<button type="button" class="network-bot-card'+(state.selected===bot.botId?' selected':'')+'" data-id="'+esc(bot.botId)+'">'
        +'<span class="network-card-head"><span class="network-card-avatar" aria-hidden="true">'+(bot.iconUrl?'<img src="'+esc(bot.iconUrl)+'" alt="" loading="lazy"/>':esc(initial(name)))+'</span><span><b class="network-card-title">'+esc(name)+'</b>'+(bot.owned?'<span class="network-card-owner">Owner: '+esc(nameOf(data.owner.displayName))+'</span>':'')+'</span>'+connectionBadge(bot)+'</span>'
        +'<span class="network-chips"><span>'+esc(status)+'</span><span>'+esc(availabilityLabel(card))+'</span></span>'
        +'<span class="network-card-tags">'+tags+'</span><span class="network-card-meta">'+esc(chatCopy)+'</span></button>';
    }).join(''));
    directory.querySelectorAll('[data-id]').forEach(function(el){el.onclick=function(){changeSelection(el.dataset.id);};});
  }
  function confirmDiscard(){
    if(editor.saving){
      window.alert('Wait for the save to finish before leaving this editor.');
      return false;
    }
    if(!editor.dirty)return true;
    var label=editor.kind==='scope'?'Portal display name':'capability card';
    if(!window.confirm('Discard unsaved '+label+' changes?'))return false;
    editor.dirty=false;
    renderDetail();
    return true;
  }
  function focusCameraOn(id,items){
    var ids=[id];
    var visibleScopes=new Set(items.scopes.map(function(s){return s.scopeId;}));
    var b=botBy(id),s=scopeBy(id);
    if(id===data.owner.id){
      items.bots.forEach(function(cand){if(cand.owned)ids.push(cand.botId);});
    }else if(b){
      if(b.owned)ids.push(data.owner.id);
      b.scopeIds.forEach(function(sid){if(visibleScopes.has(sid))ids.push(sid);});
      if(b.owned){
        items.bots.forEach(function(p){if(!p.owned&&p.scopeIds.some(function(sid){return b.scopeIds.includes(sid)&&visibleScopes.has(sid);}))ids.push(p.botId);});
      }
    }else if(s){
      items.bots.forEach(function(cand){if(cand.scopeIds.includes(s.scopeId)){ids.push(cand.botId);if(cand.owned)ids.push(data.owner.id);}});
    }
    animateCamera(computeFitBox(ids),360);
  }
  function updateFocusChip(){
    if(!focusChip||!focusText)return;
    if(!state.selected){focusChip.hidden=true;return;}
    var b=botBy(state.selected),s=scopeBy(state.selected);
    if(state.selected===data.owner.id){
      focusText.textContent=nameOf(data.owner.displayName)+' · '+data.bots.filter(function(c){return c.owned;}).length+' owned bots';
    }else if(b){
      var reach=b.owned?data.bots.filter(function(p){return !p.owned&&p.scopeIds.some(function(id){return b.scopeIds.includes(id);});}).length:0;
      focusText.textContent=nameOf(b.displayName)+' · '+b.scopeIds.length+' chat(s)'+(b.owned?' · '+reach+' reachable peers':'');
    }else if(s){
      var mem=data.bots.filter(function(c){return c.scopeIds.includes(s.scopeId);}).length;
      focusText.textContent=nameOf(s.displayName)+' · '+mem+' bot(s)';
    }else{focusChip.hidden=true;return;}
    focusChip.hidden=false;
  }
  function changeSelection(id){
    var next=state.selected===id?null:id;
    if(next===state.selected)return;
    if(!confirmDiscard())return;
    state.selected=next;
    if(stageTip)stageTip.hidden=true;
    render();
    renderDetail();
    updateFocusChip();
    if(state.view==='topology'){
      var items=filtered();
      if(state.selected)focusCameraOn(state.selected,items);
      else fit(items,true);
    }
    var selectedNode=svg.querySelector('[data-id="'+CSS.escape(id)+'"]');
    if(selectedNode)selectedNode.focus({preventScroll:true});
    if(state.selected&&matchMedia('(max-width:760px)').matches){
      detail.setAttribute('tabindex','-1');
      detail.focus({preventScroll:true});
      detail.scrollIntoView({behavior:matchMedia('(prefers-reduced-motion:reduce)').matches?'auto':'smooth',block:'start'});
    }
  }
  function editorSnapshot(form){
    return JSON.stringify({
      capabilities:form.elements.capabilities.value,
      interests:form.elements.interests.value,
      availability:form.elements.availability.value
    });
  }
  function editorMarkup(bot,card){
    if(bot.cardStatus!=='loaded'){
      return '<div class="flash warn" role="status">Capability card data is unavailable. This is not treated as an empty card, and editing is disabled.</div>';
    }
    if(!bot.cardEditable){
      return '<div class="flash warn" role="status">Capability card editing is unavailable. The authoritative card has not been changed.</div>';
    }
    var availabilityValue=card&&card.availability||'available';
    var actions=card&&card.published
      ? '<button type="button" data-card-published="true">Save published changes</button><button type="button" class="btn btn-neutral" data-card-published="false">Unpublish</button>'
      : '<button type="button" class="btn btn-neutral" data-card-published="false">Save private draft</button><button type="button" data-card-published="true">Publish</button>';
    return '<form class="network-card-editor" data-card-editor>'
      +'<label>Capabilities / specialties<textarea name="capabilities" rows="4" maxlength="800" placeholder="One short capability per line">'+esc(card&&card.capabilities.join('\n')||'')+'</textarea></label>'
      +'<p class="help">Up to 8 items, 80 characters each.</p>'
      +'<label>Interests<textarea name="interests" rows="3" maxlength="800" placeholder="One interest per line">'+esc(card&&card.interests.join('\n')||'')+'</textarea></label>'
      +'<label>Declared availability<select name="availability"><option value="available"'+(availabilityValue==='available'?' selected':'')+'>Available</option><option value="limited"'+(availabilityValue==='limited'?' selected':'')+'>Limited</option><option value="unavailable"'+(availabilityValue==='unavailable'?' selected':'')+'>Unavailable</option></select></label>'
      +'<div class="network-editor-actions">'+actions+'</div><p class="network-editor-status" role="status" aria-live="polite"></p>'
      +(card?'<p class="help">Version '+esc(card.version)+' · stored by Twin Peer · updated '+esc(card.updatedAt)+'.</p>':'')
      +'</form>';
  }
  function wireEditor(bot){
    var form=detail.querySelector('[data-card-editor]');
    if(!form){editor={dirty:false,kind:null,botId:null,baseline:'',saving:false};return;}
    editor={dirty:false,kind:'card',botId:bot.botId,baseline:editorSnapshot(form),saving:false};
    form.oninput=function(){
      editor.dirty=editorSnapshot(form)!==editor.baseline;
      form.dataset.dirty=String(editor.dirty);
    };
    form.querySelectorAll('[data-card-published]').forEach(function(button){
      button.onclick=function(){saveCard(bot,form,button.dataset.cardPublished==='true');};
    });
  }
  async function saveCard(bot,form,published){
    if(editor.saving)return;
    var savedBotId=bot.botId;
    var status=form.querySelector('.network-editor-status');
    var buttons=Array.from(form.querySelectorAll('button'));
    var fields=Array.from(form.querySelectorAll('textarea,select'));
    status.className='network-editor-status';
    status.textContent='Saving…';
    editor.saving=true;
    buttons.forEach(function(button){button.disabled=true;});
    fields.forEach(function(field){field.disabled=true;});
    try{
      var response=await fetch('/portal/network/bots/'+encodeURIComponent(bot.botId)+'/capability-card',{
        method:'POST',
        headers:{'content-type':'application/json','accept':'application/json'},
        body:JSON.stringify({
          expectedVersion:cardOf(bot)&&cardOf(bot).version||0,
          capabilities:form.elements.capabilities.value,
          interests:form.elements.interests.value,
          availability:form.elements.availability.value,
          published:published,
          environment:data.filters.environment
        })
      });
      var payload=await response.json().catch(function(){return {};});
      if(!response.ok)throw new Error(payload.message||('Save failed (HTTP '+response.status+').'));
      if(!payload.capabilityCard)throw new Error('Twin Peer returned no saved capability card.');
      bot.capabilityCard=payload.capabilityCard;
      bot.cardStatus='loaded';
      editor.dirty=false;
      editor.saving=false;
      render();
      if(state.selected===savedBotId)renderDetail(published?'Capability card saved and published.':'Private draft saved; this card is not published.','ok');
    }catch(error){
      editor.saving=false;
      status.className='network-editor-status error';
      status.textContent=error&&error.message?error.message:'Capability card save failed. Inputs were kept.';
      buttons.forEach(function(button){button.disabled=false;});
      fields.forEach(function(field){field.disabled=false;});
    }
  }
  function renderDetail(notice,noticeKind){
    var bot=botBy(state.selected),scope=scopeBy(state.selected),owner=state.selected===data.owner.id;
    detail.hidden=!bot&&!scope&&!owner;
    if(detail.hidden){detail.replaceChildren();editor={dirty:false,kind:null,botId:null,baseline:'',saving:false};return;}
    var body='<button type="button" class="network-detail-close" aria-label="Close details">×</button>';
    if(owner){
      body+='<small>Owner</small><h2>'+esc(nameOf(data.owner.displayName))+'</h2><p class="muted">'+data.bots.filter(function(candidate){return candidate.owned;}).length+' owned bots in this authorized view.</p>';
    }
    if(bot){
      var card=cardOf(bot);
      var heroAvatar=bot.iconUrl
        ? '<span class="bot-avatar"><img src="'+esc(bot.iconUrl)+'" alt=""></span>'
        : '<span class="network-card-avatar" aria-hidden="true">'+esc(initial(nameOf(bot.displayName)))+'</span>';
      body+='<div class="network-detail-hero">'+heroAvatar+'<div><h2>'+esc(nameOf(bot.displayName))+'</h2><small>'+(bot.owned?'My bot':'Peer bot · read only')+'</small></div></div>';
      body+=connectionBadge(bot);
      if(bot.owned)body+='<p class="muted">Owner: '+esc(nameOf(data.owner.displayName))+'</p>';
      if(bot.owned&&!bot.managedHere)body+='<p class="muted">Registered on another Relay. Manage this bot and its private card in its home Portal.</p>';
      if(bot.owned){
        body+='<label class="network-detail-switch"><span><b>Accept Peer messages</b><span class="help" style="display:block;margin:2px 0 0">'+(data.samplePreview?'Preview preference':'Receive messages from eligible peers')+'</span></span><input type="checkbox" role="switch" data-peer-reception'
          +(bot.acceptPeerMessages===true?' checked':'')
          +(data.samplePreview||!bot.managedHere||typeof bot.acceptPeerMessages!=='boolean'?' disabled':'')
          +'></label><p data-reception-status role="status" class="help">'
          +(typeof bot.acceptPeerMessages!=='boolean'?'Setting unavailable; reload to retry.':'')+'</p>';
        if(!bot.managedHere&&bot.homePortalUrl)body+='<a class="btn btn-neutral network-action" href="'+esc(bot.homePortalUrl)+'" target="_blank" rel="noopener noreferrer">Change settings in home Portal ↗</a>';
      }
      if(card)body+='<div class="network-chips"><span>'+esc(availabilityLabel(card))+'</span></div>';
      if(data.samplePreview||!bot.managedHere){
        if(card){
          body+='<h3>Capability card</h3>'+(card.capabilities.length?card.capabilities.map(function(value){return '<p class="network-capability">'+esc(value)+'</p>';}).join(''):'<p class="muted">None declared</p>');
          if(card.interests.length)body+='<h3>Interests</h3><p class="muted">'+esc(card.interests.join(', '))+'</p>';
        }else{
          body+='<h3>Capabilities</h3><p class="muted">No published capability card is available in the authorized exact chats.</p>';
        }
      }else{
        body+='<h3>Capability card</h3>'+(card?'<div class="network-chips"><span>'+(card.published?'Published to eligible peers':'Private draft')+'</span></div>':'<p class="muted">No capability card yet. Create one below.</p>');
        body+=editorMarkup(bot,card);
      }
      body+='<h3>Authorized chats</h3>'+(bot.scopeIds.length?bot.scopeIds.map(function(id){var item=scopeBy(id);return item?'<button type="button" class="network-related" data-related="'+esc(id)+'">'+esc(nameOf(item.displayName))+' <span>›</span></button>':'';}).join(''):'<p class="muted">No authorized chats reported.</p>');
      body+='<p class="help" style="margin-top:14px">Availability is declared by the owner. It doesn’t indicate an active connection.</p>';
    }
    if(scope){
      var members=data.bots.filter(function(candidate){return candidate.scopeIds.includes(scope.scopeId);});
      body+='<small>'+(scope.kind==='channel'?'Channel':'Group chat')+'</small><h2>'+esc(nameOf(scope.displayName))+'</h2><code>'+esc(scope.scopeId)+'</code><h3>Bots in this authorized view</h3>'+members.map(function(member){return '<button type="button" class="network-related" data-related="'+esc(member.botId)+'">'+esc(nameOf(member.displayName))+' <span>›</span></button>';}).join('');
      if(!data.samplePreview){
        body+='<form class="network-rename" method="POST" action="/portal/network/scopes/display-name"><h3>Portal display name</h3><p class="muted">Shared with everyone who can view this exact chat/thread in TwinX Portal. This does not change its name in Teams.</p><input type="hidden" name="botAppId" value="'+esc(scope.sourceBotId)+'"><input type="hidden" name="scopeId" value="'+esc(scope.scopeId)+'"><input type="hidden" name="environment" value="'+esc(data.filters.environment)+'"><input type="hidden" name="q" value="'+esc(state.q)+'"><input type="hidden" name="availability" value="'+esc(state.availability)+'"><input type="hidden" name="view" value="'+esc(state.view)+'"><label><span class="sr-only">Portal display name</span><input name="displayName" required maxlength="80" value="'+esc(scope.displayNameOverride||scope.displayName||'')+'" placeholder="Enter a shared Portal name"></label><div class="network-rename-actions"><button type="submit">Save name</button><button type="reset" class="btn btn-neutral">Cancel</button></div></form>';
      }else{
        body+='<p class="muted">Scope renaming is disabled in read-only sample preview.</p>';
      }
      if(scope.observedDisplayName)body+='<p class="muted">Observed Teams name: '+esc(scope.observedDisplayName)+'</p>';
      body+='<button type="button" class="btn btn-neutral network-action" data-directory-scope>Browse bot cards in Directory</button>';
      body+=scope.teamsUrl?'<a class="btn network-action" target="_blank" rel="noopener noreferrer" href="'+esc(scope.teamsUrl)+'">Open in Teams ↗</a>':'<p class="muted">A verified Teams link is unavailable for this scope.</p>';
    }
    setMarkup(detail,body);
    if(typeof detail.dispatchEvent==='function'&&typeof Event==='function')detail.dispatchEvent(new Event('portal:tint',{bubbles:true}));
    detail.querySelector('.network-detail-close').onclick=function(){changeSelection(state.selected);};
    var reception=detail.querySelector('[data-peer-reception]');
    if(reception)reception.onchange=async function(){
      if(editor.saving){reception.checked=bot.acceptPeerMessages===true;return;}
      var previous=bot.acceptPeerMessages,enabled=reception.checked,status=detail.querySelector('[data-reception-status]');
      editor.saving=true;reception.disabled=true;status.textContent='Saving…';
      try{
        var response=await fetch('/portal/network/bots/'+encodeURIComponent(bot.botId)+'/reception',{
          method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify({enabled:enabled,environment:data.filters.environment})
        });
        var payload=await response.json();
        if(!response.ok||typeof payload.enabled!=='boolean')throw new Error(payload.message||'Could not save Peer reception.');
        bot.acceptPeerMessages=payload.enabled;reception.checked=payload.enabled;
        status.textContent=payload.enabled?'Peer reception is on.':'Peer reception is off.';
      }catch(error){
        reception.checked=previous;status.textContent=error.message||'Could not save Peer reception. Reload to check.';
      }finally{editor.saving=false;reception.disabled=false;}
    };
    detail.querySelectorAll('[data-related]').forEach(function(el){el.onclick=function(){changeSelection(el.dataset.related);};});
    var browse=detail.querySelector('[data-directory-scope]');
    if(browse)browse.onclick=function(){
      state.scope=scope.scopeId;scopeSelect.value=state.scope;state.view='directory';render();
    };
    if(bot&&bot.managedHere&&!data.samplePreview){
      wireEditor(bot);
    }else if(scope&&!data.samplePreview){
      var renameForm=detail.querySelector('.network-rename');
      var renameInput=renameForm&&renameForm.elements.displayName;
      var renameBaseline=renameInput?renameInput.value:'';
      editor={dirty:false,kind:'scope',botId:null,baseline:renameBaseline,saving:false};
      if(renameInput)renameInput.oninput=function(){editor.dirty=renameInput.value!==editor.baseline;};
      if(renameForm){
        renameForm.onreset=function(){window.setTimeout(function(){editor.dirty=false;},0);};
        renameForm.onsubmit=function(){
          renameForm.elements.q.value=state.q;
          renameForm.elements.availability.value=state.availability;
          renameForm.elements.view.value=state.view;
          editor.dirty=false;
        };
      }
    }else{
      editor={dirty:false,kind:null,botId:null,baseline:'',saving:false};
    }
    if(notice){
      var status=detail.querySelector('.network-editor-status');
      if(status){status.textContent=notice;status.className='network-editor-status '+(noticeKind||'');}
    }
  }
  function render(){
    var items=filtered(),directoryCount=items.bots.filter(function(bot){return bot.owned||cardOf(bot);}).length;
    var graphHasAny=items.bots.length||items.scopes.length,directoryHasAny=directoryCount>0;
    graphWrap.hidden=state.view!=='topology'||!graphHasAny;
    directory.hidden=state.view!=='directory'||!directoryHasAny;
    noResults.hidden=state.view==='topology'?!!graphHasAny:!!directoryHasAny;
    noResults.querySelector('p').textContent=state.view==='directory'?'No matching bots in this authorized directory.':'No matching bots or chats in this authorized topology.';
    document.querySelectorAll('.network-view-switch button').forEach(function(button){button.setAttribute('aria-pressed',String(button.dataset.view===state.view));});
    renderGraph(items);renderDirectory(items);
    var onlineCount=items.bots.filter(function(b){return connectionState(b)==='online';}).length;
    if(liveSummary)liveSummary.textContent=onlineCount+' online · '+items.scopes.length+' chats';
    document.getElementById('network-status').textContent=(state.view==='directory'?directoryCount:items.bots.length)+' bots · '+items.scopes.length+' exact chats/threads';
  }

  data.scopes.forEach(function(scope){var option=document.createElement('option');option.value=scope.scopeId;option.textContent=nameOf(scope.displayName);scopeSelect.append(option);});
  search.value=state.q;scopeSelect.value=state.scope;availability.value=state.availability;
  search.oninput=function(){state.q=search.value;render();};
  scopeSelect.onchange=function(){
    var next=scopeSelect.value;
    if(next===state.scope)return;
    if(!confirmDiscard()){scopeSelect.value=state.scope;return;}
    state.scope=next;state.selected=next||null;render();renderDetail();updateFocusChip();
    if(state.view==='topology'){var items=filtered();if(state.selected)focusCameraOn(state.selected,items);else fit(items,true);}
  };
  availability.onchange=function(){state.availability=availability.value;render();};
  if(onlineOnly)onlineOnly.onchange=function(){state.onlineOnly=onlineOnly.checked;render();};
  function applyLayoutMode(nextLayout,recenter){
    state.layout=nextLayout;
    try { if(window.localStorage)window.localStorage.setItem('twin.network.layout',nextLayout); } catch(_) {}
    if(graphWrap&&graphWrap.dataset)graphWrap.dataset.layout=nextLayout;
    else if(graphWrap&&typeof graphWrap.setAttribute==='function')graphWrap.setAttribute('data-layout',nextLayout);
    document.querySelectorAll('[data-graph-layout]').forEach(function(b){b.setAttribute('aria-pressed',String(b.dataset.graphLayout===nextLayout));});
    if(recenter){seed();render();fit(filtered(),true);}
  }
  document.querySelectorAll('[data-graph-layout]').forEach(function(btn){
    btn.onclick=function(){
      if(btn.dataset.graphLayout===state.layout)return;
      applyLayoutMode(btn.dataset.graphLayout,true);
    };
  });
  applyLayoutMode(state.layout,false);
  document.querySelectorAll('[data-canvas-theme]').forEach(function(btn){
    btn.onclick=function(){
      state.canvasTheme=btn.dataset.canvasTheme;
      if(graphWrap&&graphWrap.dataset)graphWrap.dataset.canvas=state.canvasTheme;
      else if(graphWrap&&typeof graphWrap.setAttribute==='function')graphWrap.setAttribute('data-canvas',state.canvasTheme);
      document.querySelectorAll('[data-canvas-theme]').forEach(function(b){b.setAttribute('aria-pressed',String(b.dataset.canvasTheme===state.canvasTheme));});
    };
  });
  if(motionBtn){
    motionBtn.setAttribute('aria-pressed',String(state.motion));
    motionBtn.textContent=state.motion?'Live pulses':'Paused';
    if(!state.motion&&graphWrap&&graphWrap.classList)graphWrap.classList.add('paused');
    motionBtn.onclick=function(){
      state.motion=!state.motion;
      motionBtn.setAttribute('aria-pressed',String(state.motion));
      motionBtn.textContent=state.motion?'Live pulses':'Paused';
      if(graphWrap&&graphWrap.classList)graphWrap.classList.toggle('paused',!state.motion);
    };
  }
  if(focusReset)focusReset.onclick=function(){if(state.selected)changeSelection(state.selected);};
  document.querySelectorAll('.network-view-switch button').forEach(function(button){button.onclick=function(){
    if(button.dataset.view===state.view)return;
    if(!confirmDiscard())return;
    state.view=button.dataset.view;render();
    if(state.view==='topology')fit(filtered(),false);
  };});
  document.getElementById('network-clear').onclick=function(){
    if(state.scope&&!confirmDiscard())return;
    search.value='';scopeSelect.value='';availability.value='';if(onlineOnly)onlineOnly.checked=false;
    state.q='';state.scope='';state.availability='';state.onlineOnly=false;render();
  };
  document.getElementById('network-zoom-in').onclick=function(){zoom(.8);};
  document.getElementById('network-zoom-out').onclick=function(){zoom(1.25);};
  document.getElementById('network-fit').onclick=function(){fit(filtered(),true);};
  if(typeof svg.addEventListener==='function'){
    svg.addEventListener('wheel',function(event){
      event.preventDefault();
      if(camAnim&&typeof cancelAnimationFrame==='function'){cancelAnimationFrame(camAnim);camAnim=null;}
      var factor=event.deltaY>0?1.12:0.89;
      var nw=Math.max(400,Math.min(maxZoomWidth(),camera.w*factor)),nh=camera.h*(nw/camera.w);
      var rect=svg.getBoundingClientRect();
      var rx=(event.clientX-rect.left)/(rect.width||1),ry=(event.clientY-rect.top)/(rect.height||1);
      camera={x:camera.x+(camera.w-nw)*rx,y:camera.y+(camera.h-nh)*ry,w:nw,h:nh};
      applyCamera();
    },{passive:false});
  }
  svg.onpointerdown=function(event){
    if(event.button!==0)return;var node=event.target.closest('[data-id]'),point=svgPoint(event);
    drag={id:node&&node.dataset.id,start:point,clientX:event.clientX,clientY:event.clientY,position:node?Object.assign({},positions.get(node.dataset.id)):null,camera:Object.assign({},camera),moved:false};
    svg.setPointerCapture(event.pointerId);
  };
  svg.onpointermove=function(event){
    if(!drag)return;drag.moved=drag.moved||Math.hypot(event.clientX-drag.clientX,event.clientY-drag.clientY)>4;if(!drag.moved)return;
    if(camAnim&&typeof cancelAnimationFrame==='function'){cancelAnimationFrame(camAnim);camAnim=null;}
    if(drag.id){var point=svgPoint(event);moveNode(drag.id,drag.position.x+point.x-drag.start.x,drag.position.y+point.y-drag.start.y);renderGraph(filtered());}
    else{var rect=svg.getBoundingClientRect(),scale=drag.camera.w/rect.width;camera=Object.assign({},drag.camera,{x:drag.camera.x-(event.clientX-drag.clientX)*scale,y:drag.camera.y-(event.clientY-drag.clientY)*scale});applyCamera();}
  };
  svg.onpointerup=function(event){if(!drag)return;var completed=drag;drag=null;svg.releasePointerCapture(event.pointerId);if(!completed.moved){if(completed.id)changeSelection(completed.id);else if(state.selected)changeSelection(state.selected);}};
  svg.onpointercancel=function(){drag=null;};
  svg.onkeydown=function(event){if(event.key==='Escape'&&state.selected){event.preventDefault();changeSelection(state.selected);}};
  window.addEventListener('beforeunload',function(event){if(!editor.dirty&&!editor.saving)return;event.preventDefault();event.returnValue='';});
  seed();render();renderDetail();updateFocusChip();fit(filtered(),false);
})();
`;

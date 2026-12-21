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
        <div class="network-view-switch" aria-label="Network view">
          <button type="button" data-view="directory" aria-pressed="false">Directory</button>
          <button type="button" data-view="topology" aria-pressed="false">Topology</button>
        </div>
      </div>
    </div>
    <section class="network-workspace" aria-label="Your authorized Twin network">
      <div class="network-content">
        <div class="network-main">
          <div id="network-graph-wrap">
            <svg id="network-graph" viewBox="0 0 1100 650" role="group" aria-label="Owner, bots, and exact chats"></svg>
            <div class="network-graph-tools" aria-label="Graph controls"><button type="button" id="network-zoom-out" aria-label="Zoom out">−</button><button type="button" id="network-fit">Fit</button><button type="button" id="network-zoom-in" aria-label="Zoom in">+</button></div>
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
  var state = {
    q:data.filters.q||'',
    scope:data.filters.scope||'',
    availability:data.filters.availability||'',
    selected:data.focusBotId||data.focusScopeId||null,
    view:data.filters.view||(matchMedia('(max-width:760px)').matches?'directory':'topology')
  };
  var editor = { dirty:false, kind:null, botId:null, baseline:'', saving:false };
  var camera = { x:0, y:0, w:1100, h:650 };
  var positions = new Map();
  var drag = null;
  var ownedCount=data.bots.filter(function(b){return b.owned;}).length;
  var ownerColumns=Math.max(1,Math.min(3,Math.ceil(ownedCount/9)));
  var ownerWidth=ownerColumns*180+36;
  var ownerHeight=(Math.max(1,Math.ceil(ownedCount/ownerColumns))-1)*88+136;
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

  function seed(){
    var owned=data.bots.filter(function(b){return b.owned;}), peers=data.bots.filter(function(b){return !b.owned;});
    var peerColumns=Math.max(1,Math.min(3,Math.ceil(peers.length/7)));
    var peerRows=Math.ceil(peers.length/peerColumns),peerHeight=Math.max(68,(peerRows-1)*88+68);
    var stacked=peers.length>0&&owned.length+peers.length<=10&&data.scopes.length>0;
    if(stacked){
      var totalBots=owned.length+peers.length;
      var height=Math.max(totalBots*86+90,data.scopes.length*116+90,380);
      ownerColumns=1; ownerWidth=216; ownerHeight=Math.max(1,owned.length)*86+44;
      var botX=150, scopeX=570;
      var ownerTop=56;
      positions.set(data.owner.id,{x:botX,y:ownerTop+ownerHeight/2});
      owned.forEach(function(bot,index){
        positions.set(bot.botId,{x:botX,y:ownerTop+68+index*86});
      });
      peers.sort(function(a,b){
        var first=function(bot){var index=data.scopes.findIndex(function(scope){return bot.scopeIds.includes(scope.scopeId);});return index<0?data.scopes.length:index;};
        return first(a)-first(b)||nameOf(a.displayName).localeCompare(nameOf(b.displayName));
      });
      var peerStart=ownerTop+ownerHeight+48;
      peers.forEach(function(bot,index){
        positions.set(bot.botId,{x:botX,y:peerStart+index*86});
      });
      var totalH=Math.max(height,peerStart+peers.length*86+24);
      data.scopes.forEach(function(scope,index){
        positions.set(scope.scopeId,{x:scopeX,y:totalH*(index+1)/(data.scopes.length+1)});
      });
      return;
    }
    var height=Math.max(ownerHeight,peerHeight,data.scopes.length*112,300)+48;
    var owner={x:ownerWidth/2+24,y:height/2},scopeX=ownerWidth+174;
    positions.set(data.owner.id,owner);
    owned.forEach(function(bot,index){
      positions.set(bot.botId,{x:owner.x+(index%ownerColumns-(ownerColumns-1)/2)*180,y:owner.y-ownerHeight/2+78+Math.floor(index/ownerColumns)*88});
    });
    data.scopes.forEach(function(scope,index){
      positions.set(scope.scopeId,{x:scopeX,y:height*(index+1)/(data.scopes.length+1)});
    });
    peers.sort(function(a,b){
      var first=function(bot){var index=data.scopes.findIndex(function(scope){return bot.scopeIds.includes(scope.scopeId);});return index<0?data.scopes.length:index;};
      return first(a)-first(b)||nameOf(a.displayName).localeCompare(nameOf(b.displayName));
    });
    peers.forEach(function(bot,index){
      positions.set(bot.botId,{x:scopeX+210+(index%peerColumns)*180,y:(height-peerHeight)/2+34+Math.floor(index/peerColumns)*88});
    });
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
  function applyCamera(){svg.setAttribute('viewBox',[camera.x,camera.y,camera.w,camera.h].join(' '));}
  function zoom(factor){var w=Math.max(420,Math.min(2200,camera.w*factor)),h=camera.h*w/camera.w;camera={x:camera.x+(camera.w-w)/2,y:camera.y+(camera.h-h)/2,w:w,h:h};applyCamera();}
  function svgPoint(event){return new DOMPoint(event.clientX,event.clientY).matrixTransform(svg.getScreenCTM().inverse());}
  function moveNode(id,x,y){
    var before=positions.get(id),bot=botBy(id);
    if(id===data.owner.id){
      data.bots.filter(function(candidate){return candidate.owned;}).forEach(function(candidate){var p=positions.get(candidate.botId);positions.set(candidate.botId,{x:p.x+x-before.x,y:p.y+y-before.y});});
    }else if(bot&&bot.owned){
      var center=positions.get(data.owner.id);
      x=Math.max(center.x-ownerWidth/2+94,Math.min(center.x+ownerWidth/2-94,x));
      y=Math.max(center.y-ownerHeight/2+78,Math.min(center.y+ownerHeight/2-46,y));
    }
    positions.set(id,{x:x,y:y});
  }
  function fit(items){
    var ids=[data.owner.id].concat(items.bots.map(function(b){return b.botId;}),items.scopes.map(function(s){return s.scopeId;}));
    var bounds=ids.map(function(id){var p=positions.get(id);if(!p)return null;var owner=id===data.owner.id;return {left:p.x-(owner?ownerWidth/2:82),right:p.x+(owner?ownerWidth/2:82),top:p.y-(owner?ownerHeight/2:34),bottom:p.y+(owner?ownerHeight/2:34)};}).filter(Boolean);if(!bounds.length)return;
    var left=Math.min.apply(null,bounds.map(function(b){return b.left;}))-32,right=Math.max.apply(null,bounds.map(function(b){return b.right;}))+32;
    var top=Math.min.apply(null,bounds.map(function(b){return b.top;}))-48,bottom=Math.max.apply(null,bounds.map(function(b){return b.bottom;}))+74;
    camera={x:left,y:top,w:Math.max(660,right-left),h:Math.max(460,bottom-top)};applyCamera();
  }
  function renderGraph(items){
    var visibleScopes=new Set(items.scopes.map(function(s){return s.scopeId;}));
    var selectedBot=items.bots.find(function(bot){return bot.botId===state.selected;});
    var selectedScope=visibleScopes.has(state.selected),selectedOwner=state.selected===data.owner.id;
    var focused=!!selectedBot||selectedScope||selectedOwner,related=new Set();
    if(focused){
      related.add(state.selected);
      if(selectedBot){
        selectedBot.scopeIds.forEach(function(id){related.add(id);});
        if(selectedBot.owned)related.add(data.owner.id);
      }else{
        items.bots.forEach(function(bot){
          if(selectedOwner?bot.owned:bot.scopeIds.includes(state.selected)){
            related.add(bot.botId);
            if(bot.owned)related.add(data.owner.id);
            if(selectedOwner)bot.scopeIds.forEach(function(id){related.add(id);});
          }
        });
      }
    }
    var dimmed=function(id){return focused&&!related.has(id)?' dimmed':'';};
    var edges=[];
    items.bots.forEach(function(bot){bot.scopeIds.forEach(function(scopeId){if(visibleScopes.has(scopeId))edges.push([bot.botId,scopeId]);});});
    var paths=edges.map(function(edge){var a=positions.get(edge[0]),b=positions.get(edge[1]),direction=a.x<b.x?1:-1,start=a.x+direction*82,end=b.x-direction*82,middle=(start+end)/2;var active=edge.includes(state.selected)||(selectedOwner&&botBy(edge[0]).owned);return '<path class="network-edge'+(focused?(active?' selected':' dimmed'):'')+'" d="M'+start+' '+a.y+' C'+middle+' '+a.y+' '+middle+' '+b.y+' '+end+' '+b.y+'"/>';}).join('');
    var owner='<g class="network-node owner'+dimmed(data.owner.id)+(state.selected===data.owner.id?' selected':'')+'" data-id="'+esc(data.owner.id)+'" tabindex="0" role="button" transform="translate('+positions.get(data.owner.id).x+','+positions.get(data.owner.id).y+')"><rect x="'+(-ownerWidth/2)+'" y="'+(-ownerHeight/2)+'" width="'+ownerWidth+'" height="'+ownerHeight+'" rx="18"/><text text-anchor="middle" y="'+(-ownerHeight/2+28)+'">'+esc(nameOf(data.owner.displayName))+' (you)</text></g>';
    var chats=items.scopes.map(function(scope){var p=positions.get(scope.scopeId),name=nameOf(scope.displayName),icon=scope.kind==='channel'?'#':'💬';return '<g class="network-node chat'+dimmed(scope.scopeId)+(state.selected===scope.scopeId?' selected':'')+'" data-id="'+esc(scope.scopeId)+'" tabindex="0" role="button" transform="translate('+p.x+','+p.y+')"><rect x="-82" y="-22" width="164" height="44" rx="22"/><text x="-67" y="5" aria-hidden="true">'+icon+'</text><text x="-43" y="5">'+esc(name.length>23?name.slice(0,22)+'…':name)+'</text><title>'+esc((scope.kind==='channel'?'Channel: ':'Group chat: ')+name)+'</title></g>';}).join('');
    var botIconMarkup=function(bot){
      return bot.iconUrl
        ? '<img src="'+esc(bot.iconUrl)+'" alt="" loading="lazy"/>'
        : '';
    };
    var colHeaders='';
    if(items.bots.length&&items.scopes.length){
      var firstBotPos=positions.get(items.bots[0].botId),firstScopePos=positions.get(items.scopes[0].scopeId);
      if(firstBotPos&&firstScopePos){
        var headerY=Math.min(positions.get(data.owner.id).y-ownerHeight/2,firstScopePos.y-36)-18;
        colHeaders='<text class="network-col-label" x="'+(firstBotPos.x-82)+'" y="'+headerY+'">Bots</text>'
          +'<text class="network-col-label" x="'+(firstScopePos.x-82)+'" y="'+headerY+'">Shared chats</text>';
      }
    }
    var bots=items.bots.map(function(bot){
      var p=positions.get(bot.botId),name=nameOf(bot.displayName),klass=bot.owned?' own':' peer',connection=connectionState(bot),width=connection==='unknown'?116:76;
      return '<g class="network-node bot'+klass+dimmed(bot.botId)+(state.selected===bot.botId?' selected':'')+'" data-id="'+esc(bot.botId)+'" tabindex="0" role="button" aria-label="'+esc(name)+' · '+connectionLabel(bot)+'" transform="translate('+p.x+','+p.y+')"><rect x="-82" y="-34" width="164" height="68" rx="12"/><circle cx="-57" r="16"/><foreignObject x="-73" y="-16" width="32" height="32" aria-hidden="true"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-avatar" data-initial="'+esc(initial(name))+'">'+botIconMarkup(bot)+'</div></foreignObject><foreignObject x="-31" y="-25" width="106" height="22"><div xmlns="http://www.w3.org/1999/xhtml" class="network-topology-label">'+esc(name)+'</div></foreignObject> '
        +'<g class="network-graph-presence '+connection+'" aria-hidden="true" transform="translate(18,16)"><rect x="'+(-width/2)+'" y="-11" width="'+width+'" height="22" rx="11"/><circle cx="'+(-width/2+13)+'" r="3.5"/><text x="7" y="4" text-anchor="middle">'+connectionLabel(bot)+'</text></g><title>'+esc(name)+' · '+connectionLabel(bot)+' · '+connectionDescription(bot)+'</title></g>';
    }).join('');
    setMarkup(svg,colHeaders+owner+paths+chats+bots);
    svg.querySelectorAll('[data-id]').forEach(function(el){
      el.setAttribute('aria-pressed',String(el.dataset.id===state.selected));
      el.onkeydown=function(e){
        if(e.key==='Enter'||e.key===' '){e.preventDefault();changeSelection(el.dataset.id);return;}
        if(!e.key.startsWith('Arrow'))return;
        e.preventDefault();var p=positions.get(el.dataset.id);
        moveNode(el.dataset.id,p.x+(e.key==='ArrowLeft'?-12:e.key==='ArrowRight'?12:0),p.y+(e.key==='ArrowUp'?-12:e.key==='ArrowDown'?12:0));
        renderGraph(filtered());var moved=svg.querySelector('[data-id="'+CSS.escape(el.dataset.id)+'"]');if(moved)moved.focus();
      };
    });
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
  function changeSelection(id){
    var next=state.selected===id?null:id;
    if(next===state.selected)return;
    if(!confirmDiscard())return;
    state.selected=next;
    render();
    renderDetail();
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
    document.getElementById('network-status').textContent=(state.view==='directory'?directoryCount:items.bots.length)+' bots · '+items.scopes.length+' exact chats/threads';
  }

  data.scopes.forEach(function(scope){var option=document.createElement('option');option.value=scope.scopeId;option.textContent=nameOf(scope.displayName);scopeSelect.append(option);});
  search.value=state.q;scopeSelect.value=state.scope;availability.value=state.availability;
  search.oninput=function(){state.q=search.value;render();};
  scopeSelect.onchange=function(){
    var next=scopeSelect.value;
    if(next===state.scope)return;
    if(!confirmDiscard()){scopeSelect.value=state.scope;return;}
    state.scope=next;state.selected=next||null;render();renderDetail();
  };
  availability.onchange=function(){state.availability=availability.value;render();};
  document.querySelectorAll('.network-view-switch button').forEach(function(button){button.onclick=function(){
    if(button.dataset.view===state.view)return;
    if(!confirmDiscard())return;
    state.view=button.dataset.view;render();
  };});
  document.getElementById('network-clear').onclick=function(){
    if(state.scope&&!confirmDiscard())return;
    search.value='';scopeSelect.value='';availability.value='';state.q='';state.scope='';state.availability='';render();
  };
  document.getElementById('network-zoom-in').onclick=function(){zoom(.8);};
  document.getElementById('network-zoom-out').onclick=function(){zoom(1.25);};
  document.getElementById('network-fit').onclick=function(){fit(filtered());};
  svg.onpointerdown=function(event){
    if(event.button!==0)return;var node=event.target.closest('[data-id]'),point=svgPoint(event);
    drag={id:node&&node.dataset.id,start:point,clientX:event.clientX,clientY:event.clientY,position:node?Object.assign({},positions.get(node.dataset.id)):null,camera:Object.assign({},camera),moved:false};
    svg.setPointerCapture(event.pointerId);
  };
  svg.onpointermove=function(event){
    if(!drag)return;drag.moved=drag.moved||Math.hypot(event.clientX-drag.clientX,event.clientY-drag.clientY)>4;if(!drag.moved)return;
    if(drag.id){var point=svgPoint(event);moveNode(drag.id,drag.position.x+point.x-drag.start.x,drag.position.y+point.y-drag.start.y);renderGraph(filtered());}
    else{var rect=svg.getBoundingClientRect(),scale=drag.camera.w/rect.width;camera=Object.assign({},drag.camera,{x:drag.camera.x-(event.clientX-drag.clientX)*scale,y:drag.camera.y-(event.clientY-drag.clientY)*scale});applyCamera();}
  };
  svg.onpointerup=function(event){if(!drag)return;var completed=drag;drag=null;svg.releasePointerCapture(event.pointerId);if(!completed.moved){if(completed.id)changeSelection(completed.id);else if(state.selected)changeSelection(state.selected);}};
  svg.onpointercancel=function(){drag=null;};
  svg.onkeydown=function(event){if(event.key==='Escape'&&state.selected){event.preventDefault();changeSelection(state.selected);}};
  window.addEventListener('beforeunload',function(event){if(!editor.dirty&&!editor.saving)return;event.preventDefault();event.returnValue='';});
  seed();render();renderDetail();fit(filtered());
})();
`;

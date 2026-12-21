// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { queryAdminBots } from '../dist/portal/routes.js';
import { renderAdminBots } from '../dist/portal/pages.js';

const bot = (id, status = 'active') => ({
  botAppId:id, displayName:`Bot ${id}`, ownerDisplayName:'Owner', ownerUpn:'owner@example.test',
  ownerOid:'owner', status, createdAt:1, updatedAt:1, adminEnabled:null, revision:'r',
  iconColor:null, iconOutline:null, presetSlug:null,
});
test('provider column uses actual binding, supports local/remote OR and cross-column AND', () => {
  const bots = [bot('a'),bot('b'),bot('c'),bot('d','disabled')];
  const providers = { b:'group-a', c:'group-b', d:'group-a' };
  const fleet = { b:{connected:true},c:{connected:false},d:{connected:true} };
  assert.deepEqual(queryAdminBots(bots,fleet,{provider:'__local__'},providers).rows.map(b=>b.botAppId),['a']);
  assert.deepEqual(queryAdminBots(bots,fleet,{provider:['__local__','group-a'],status:'active'},providers).rows.map(b=>b.botAppId),['a','b']);
  const selected = queryAdminBots(bots,fleet,{provider:'group-a',connection:'online',status:'active'},providers);
  assert.deepEqual(selected.rows.map(b=>b.botAppId),['b']);
  assert.deepEqual(selected.list.facets.find(f=>f.key==='provider').options.map(o=>o.value),['group-a']);
  assert.equal(queryAdminBots(bots,fleet,{provider:'missing'},providers).list.total,0);
  assert.equal(queryAdminBots(bots,fleet,{},{}).list.facets.find(f=>f.key==='provider').options[0].label,'Local');
});
test('provider facets cover off-page rows and rendering preserves selected filter', () => {
  const bots = Array.from({length:30},(_,i)=>bot(`b${String(i).padStart(2,'0')}`));
  const providers=Object.fromEntries(bots.map((b,i)=>[b.botAppId,i===29?'group-b':'group-a']));
  const all=queryAdminBots(bots,{}, {pageSize:'10',page:'2'}, providers);
  assert.deepEqual(all.list.facets.find(f=>f.key==='provider').options.map(o=>o.value),['group-a','group-b']);
  const filtered=queryAdminBots(bots,{}, {provider:'group-a',pageSize:'10'}, providers);
  const html=renderAdminBots({session:{oid:'owner',upn:'owner@example.test',name:'Owner'},bots:filtered.rows,
    fleetConnections:{},botProviders:providers,list:filtered.list});
  assert.match(html,/Filter Provider \(1 selected\)/);
  assert.match(html,/name="provider" value="group-a"/);
  assert.match(html,/identity\/providers\/group-a\/edit/);
  assert.match(html,/provider=group-a/);
});

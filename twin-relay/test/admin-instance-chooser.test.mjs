import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { shell, renderAdminTabs } from '../dist/portal/pages.js';

const session = { oid: 'owner', upn: 'owner@example.test', name: 'Owner', exp: Date.now() + 60_000 };
test('explicit TEST environment marks every instance without marking production', t => {
  const previous = { environment: process.env.TWIN_ENVIRONMENT, instance: process.env.TWIN_INSTANCE_ID };
  t.after(() => {
    if (previous.environment === undefined) delete process.env.TWIN_ENVIRONMENT; else process.env.TWIN_ENVIRONMENT = previous.environment;
    if (previous.instance === undefined) delete process.env.TWIN_INSTANCE_ID; else process.env.TWIN_INSTANCE_ID = previous.instance;
  });
  for (const id of ['0', '1', '12']) {
    process.env.TWIN_INSTANCE_ID = id;
    process.env.TWIN_ENVIRONMENT = 'test';
    const html = shell('Notes', session, '', { isAdmin: true });
    assert.match(html, /<title>\[Test\] Notes · TwinX Portal<\/title>/);
    assert.match(html, /<span class="brand-title"><a [^>]+>TwinX Portal \[Test\]<\/a><\/span>/);
    assert.doesNotMatch(html, /class="test-environment"|#fff3cd/);
    assert.match(html, /\.brand \{ display: flex; align-items: center; flex-wrap: wrap;/);
    assert.match(html, new RegExp(`<small class="instance-meta">instance ${id}</small>`));
  }
  process.env.TWIN_INSTANCE_ID = '1';
  for (const env of ['prod', '']) {
    process.env.TWIN_ENVIRONMENT = env;
    const html = shell('Notes', session, '');
    assert.match(html, /<title>Notes · TwinX Portal<\/title>/);
    assert.doesNotMatch(html, /\[Test\]/);
  }
});

test('Admin entry is one accessible instance chooser and Routing is an existing Admin tab', (t) => {
  const prevShortlink = process.env.TWIN_PORTAL_SHORTLINK;
  process.env.TWIN_PORTAL_SHORTLINK = 'https://portal.contoso.example';
  t.after(() => {
    if (prevShortlink === undefined) delete process.env.TWIN_PORTAL_SHORTLINK;
    else process.env.TWIN_PORTAL_SHORTLINK = prevShortlink;
  });
  const html = shell('Routing', session, renderAdminTabs('routing'), { isAdmin: true });
  assert.match(html, /id="admin-instance-open" aria-haspopup="dialog">admin<\/a>/);
  assert.match(html, /<span class="brand-title"><a [^>]+>TwinX Portal<\/a><\/span>\s*<button [^>]+class="portal-link"[^>]+>[\s\S]*?<\/button>\s*<small class="instance-meta">instance [^<]+<\/small>/);
  assert.doesNotMatch(html, /href="\/portal\/admin\/routing">routing<\/a>/);
  assert.match(html, /href="\/portal\/admin\/routing" class="active">Routing<\/a>/);
  assert.match(html, /<dialog id="admin-instance-dialog" aria-labelledby="admin-instance-title"/);
  assert.match(html, /id="admin-instance-title" tabindex="-1">Select an instance<\/h2>/);
  assert.match(html, /class="ai-guidance"><b>Adding a new user\?<\/b> Open the default instance and add them to Creators\./);
  assert.match(html, /width: min\(640px, calc\(100% - 32px\)\)/);
  assert.match(html, /header \.instance-meta \{ color: var\(--text-muted\)/);
  assert.doesNotMatch(html, /without forcing user routing|Your existing home is unchanged/);
  assert.match(html, /dialog\.showModal/);
  assert.match(html, /opener\.focus/);
  assert.match(html, /\[current\]/);
  assert.match(html, /\[default\]/);
  assert.match(html, /new URL\('\/portal\/admin\/users', url\)/);
  assert.doesNotMatch(html, /\/portal\/admin\/users\?forceRouting/);
  assert.match(html, /Open Admin on this instance/);
});

async function openChooser(data, ok = true) {
  const node = () => ({
    children: [], handlers: {},
    addEventListener(name, handler) { this.handlers[name] = handler; },
    appendChild(child) { this.children.push(child); },
    replaceChildren() { this.children = []; },
    showModal() { this.open = true; },
    focus() {},
  });
  const elements = Object.fromEntries(['open', 'dialog', 'close', 'status', 'options', 'title']
    .map(id => [`admin-instance-${id}`, node()]));
  const html = shell('Portal', session, '', { isAdmin: true });
  const scripts = [...html.matchAll(/<script>([\s\S]*?)<\/script>/gi)].map(m => m[1]);
  const chooserScript = scripts.find(s => s.includes('admin-instance-open'));
  assert.ok(chooserScript);
  runInNewContext(chooserScript, {
    URL,
    document: {
      getElementById: id => elements[id],
      createElement: node,
      createTextNode: textContent => ({ textContent }),
    },
    fetch: async () => ({ ok, status: 503, json: async () => data }),
  });
  await elements['admin-instance-open'].handlers.click({ preventDefault() {} });
  return { status: elements['admin-instance-status'].textContent, rows: elements['admin-instance-options'].children };
}

test('chooser counts configured instances, pluralizes, and highlights the default without forcing routing', async () => {
  const instances = [
    { instanceId: '1', baseUrl: 'https://one.example.test', healthy: false },
    { instanceId: '2', baseUrl: 'https://two.example.test', healthy: true },
  ];
  for (const count of [0, 1, 2]) {
    const { status, rows } = await openChooser({ instances: instances.slice(0, count), currentInstanceId: '2', defaultInstanceId: '1' });
    assert.ok(status.startsWith(`We currently have ${count} instance${count === 1 ? '' : 's'}. Each instance has its own users and bots. The Routing tab controls where users are redirected.`));
    assert.equal(rows.length, count);
    if (count) {
      assert.equal(rows[0].className, 'ai-choice ai-default');
      assert.equal(rows[0].href, 'https://one.example.test/portal/admin/users');
      assert.equal(rows[0].children[0].children[0].textContent, 'Instance 1');
      assert.equal(rows[0].children[0].children[1].textContent, '- https://one.example.test');
      assert.equal(rows[0].children[1].children[0].textContent, '[default]');
    } else {
      assert.match(status, /Current-instance Admin remains available/);
    }
    if (count === 2) {
      assert.equal(rows[1].href, 'https://two.example.test/portal/admin/users');
      assert.equal(rows[1].children[1].children[0].textContent, '[current]');
    }
  }
});

test('directory failure keeps the local Admin recovery link', async () => {
  const { status, rows } = await openChooser(null, false);
  assert.match(status, /Instance directory unavailable \(HTTP 503\)/);
  assert.equal(rows.length, 0);
  assert.match(shell('Portal', session, '', { isAdmin: true }), /href="\/portal\/admin\/users">Open Admin on this instance<\/a>/);
});
test('nonadmins do not receive the instance chooser or its directory request', () => {
  const html = shell('Portal', session, '<p>Home</p>', { isAdmin: false });
  assert.doesNotMatch(html, /id="admin-instance-dialog"|\/portal\/admin\/routing\/instances/);
});

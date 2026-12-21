// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import test from 'node:test';

const script = readFileSync(new URL('../handbook/customization.js', import.meta.url), 'utf8');
const css = readFileSync(new URL('../handbook/customization.css', import.meta.url), 'utf8');
const { home } = JSON.parse(readFileSync(new URL('../dist/public/handbook/book.json', import.meta.url), 'utf8'));
const initialReply = 'Thursday is provisional. Sign-in validation and release approval are still open.';

function fixture() {
  const element = (properties = {}) => {
    const attributes = new Map();
    const handlers = new Map();
    const node = {
      textContent: '', disabled: true, ...properties,
      setAttribute: (key, value) => attributes.set(key, value),
      getAttribute: key => attributes.get(key) ?? null,
      removeAttribute: key => { attributes.delete(key); if (key === 'src') delete node.src; },
      addEventListener: (event, handler) => handlers.set(event, handler),
      emit: event => handlers.get(event)?.(),
      classList: { toggle() {} },
    };
    return node;
  };
  const name = element({ value: "Alex's Twin" });
  const portrait = element({ src: 'robot.png' });
  const mini = element({ src: 'robot.png' });
  const thumb = element({ hidden: true });
  const upload = element();
  const changePhoto = element({ hidden: true });
  const input = element({ files: [], click: () => { input.clicked = true; } });
  const status = element();
  const reply = element({ textContent: initialReply });
  const voiceLabel = element({ textContent: 'Concise' });
  const reset = element();
  const labels = [element(), element(), element()];
  const icons = Object.fromEntries(['robot', 'fox', 'rocket', 'owl', 'unicorn'].map(icon => {
    const button = element({ querySelector: () => ({ src: `${icon}.png` }) });
    button.setAttribute('aria-label', `${icon} avatar`);
    button.setAttribute('data-ct-icon', icon);
    button.setAttribute('aria-pressed', String(icon === 'robot'));
    return [icon, button];
  }));
  const voiceInputs = ['concise', 'warm', 'playful'].map(value =>
    element({ value, checked: value === 'concise', defaultChecked: value === 'concise' }));
  const controls = [name, upload, changePhoto, input, reset, ...Object.values(icons), ...voiceInputs];
  const elements = { '#ct-name': name, '#ct-portrait': portrait, '#ct-mini': mini,
    '#ct-upload': upload, '#ct-upload-preview': thumb, '#ct-change-photo': changePhoto,
    '#ct-file': input, '#ct-status': status, '#ct-reply': reply, '#ct-reset': reset, '#ct-voice-label': voiceLabel };
  const groups = {
    '[data-ct-icon]': Object.values(icons), '[name="ct-voice"]': voiceInputs,
    '[disabled]': controls, '[data-ct-name]': labels,
  };
  const root = {
    querySelector: key => elements[key],
    querySelectorAll: key => groups[key],
  };
  let nextUrl = 0;
  let decode = () => Promise.resolve();
  let pixels = 512;
  const revoked = [];
  runInNewContext(script, {
    document: { getElementById: () => root },
    URL: { createObjectURL: () => `blob:${++nextUrl}`, revokeObjectURL: url => revoked.push(url) },
    Image: class {
      naturalWidth = pixels;
      naturalHeight = pixels;
      decode() { return decode(); }
    },
  });
  const file = (properties = {}) => ({
    type: 'image/png', size: 100,
    slice: () => ({ arrayBuffer: async () => Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10]).buffer }),
    ...properties,
  });
  return {
    name, portrait, mini, thumb, upload, changePhoto, input, status, reply, reset,
    labels, icons, voiceInputs, voiceLabel, controls, revoked, file,
    decode: fn => { decode = fn; }, pixels: value => { pixels = value; },
    setVoice(value) {
      for (const voice of voiceInputs) voice.checked = voice.value === value;
      voiceInputs.find(voice => voice.checked).emit('change');
    },
    async choose(value) { input.files = value ? [value] : []; await input.emit('change'); },
  };
}

test('customization connects personal ownership to a Teams preview with independent accessible choices', () => {
  const start = home.indexOf('id="customize"');
  assert.ok(start > home.indexOf('id="your-twin"'));
  assert.ok(start < home.indexOf('id="handbook"'));
  assert.doesNotMatch(home, /__CT_|<!--CUSTOMIZATION-->|file:\/\/\//);
  const section = home.match(/<section class="ct"[\s\S]*?<\/section>/)?.[0];
  assert.ok(section);
  assert.match(section, /class="section-head ct-heading"/);
  assert.match(section, /Make it yours/);
  assert.match(section, /Your Twin\.<br><em>Unmistakably yours\.<\/em>/);
  assert.match(section, /A name you choose\. A look you love\. A voice that feels right\./);
  assert.match(section, /data:image\/png;base64,/);
  assert.doesNotMatch(section, /data:image\/jpeg|Stock model|pexels|ct-persona|ct-wire|ct-art|<textarea/);
  assert.match(section, /<label for="ct-name">Name your Twin<\/label>/);
  assert.match(section, /<legend>Give it a look<\/legend>/);
  assert.match(section, /<legend>Find its voice<\/legend>/);
  assert.equal([...section.matchAll(/data-ct-icon=/g)].length, 5);
  assert.match(section, /data-ct-icon="robot" aria-label="Robot avatar" aria-pressed="true" disabled/);
  assert.match(section, /aria-label="Use your image"/);
  assert.equal([...section.matchAll(/type="radio" name="ct-voice"/g)].length, 3);
  assert.equal([...section.matchAll(/name="ct-voice" value="[^"]+" checked disabled/g)].length, 1);
  assert.match(section, /class="demo ct-preview"/);
  assert.match(section, /Is Thursday&rsquo;s launch confirmed\?/);
  assert.ok(section.includes(initialReply));
  assert.match(section, /id="ct-reply" aria-live="polite" aria-atomic="true"/);
  assert.match(section, /class="bot-badge">Bot/);
  assert.match(section, /Replies are examples, not generated/);
  assert.match(section, /Choices aren&rsquo;t saved or carried into setup/);
  assert.match(section, /class="button" href="\/portal\/register">Build your Twin/);
  assert.match(section, /href="\/portal\/guides\/context-and-control">How to personalize your Twin/);
  assert.equal([...section.matchAll(/class="ct-actions"/g)].length, 1, 'one action row, not duplicated above and below the preview');
  assert.ok(section.indexOf('class="ct-actions"') < section.indexOf('class="ct-studio"'),
    'anchor navigation reaches the actions before the taller interactive preview');
  assert.doesNotMatch(script, /\bfetch\s*\(|XMLHttpRequest|localStorage|sessionStorage|setInterval|innerHTML/);
  for (const [, size] of css.matchAll(/font-size:\s*(\d+)px/g)) {
    assert.ok(Number(size) >= 12, 'customization keeps the product page typography floor');
  }
});

test('name and avatar edits preserve the chosen voice and render names as text', () => {
  const f = fixture();
  assert.ok(f.controls.every(c => !c.disabled));
  f.name.value = '<img src=x onerror=alert(1)>';
  f.name.emit('input');
  assert.ok(f.labels.every(l => l.textContent === f.name.value));
  f.setVoice('warm');
  const response = f.reply.textContent;
  for (const [slug, icon] of Object.entries(f.icons)) {
    icon.emit('click');
    assert.equal(f.portrait.src, `${slug}.png`);
    assert.equal(f.mini.src, `${slug}.png`);
    assert.equal(f.name.value, '<img src=x onerror=alert(1)>');
    assert.ok(f.labels.every(l => l.textContent === f.name.value));
    assert.equal(f.reply.textContent, response);
    assert.equal(f.voiceLabel.textContent, 'Warm');
    assert.equal(icon.getAttribute('aria-pressed'), 'true');
    assert.equal(Object.values(f.icons).filter(i => i.getAttribute('aria-pressed') === 'true').length, 1);
    assert.equal(f.upload.getAttribute('aria-pressed'), 'false');
  }
  f.name.value = '  Scout  ';
  f.name.emit('input');
  assert.ok(f.labels.every(l => l.textContent === 'Scout'));
  f.name.value = '   ';
  f.name.emit('input');
  assert.ok(f.labels.every(l => l.textContent === 'Your Twin'));
  assert.equal(f.reply.textContent, response);
  assert.equal(f.portrait.src, 'unicorn.png');
  f.icons.fox.querySelector = () => ({ src: 'javascript:alert(1)' });
  f.icons.fox.emit('click');
  assert.equal(f.portrait.src, 'unicorn.png');
  assert.equal(f.mini.src, 'unicorn.png');
});

test('voice examples vary tone without changing facts, name or avatar', () => {
  const f = fixture();
  f.name.value = 'Scout';
  f.name.emit('input');
  f.icons.fox.emit('click');
  const replies = new Set();
  for (const voice of f.voiceInputs) {
    f.setVoice(voice.value);
    replies.add(f.reply.textContent);
    assert.match(f.reply.textContent, /Thursday/);
    assert.match(f.reply.textContent, /Sign-in validation and release approval/);
    assert.match(f.reply.textContent, /still (?:open|need to be completed)/);
    assert.equal(f.voiceLabel.textContent.toLowerCase(), voice.value);
    assert.equal(f.name.value, 'Scout');
    assert.ok(f.labels.every(label => label.textContent === f.name.value));
    assert.equal(f.portrait.src, 'fox.png');
  }
  assert.equal(replies.size, 3);
});

test('image previews can be reselected and replaced without losing the name or voice', async () => {
  const f = fixture();
  f.name.value = 'My Twin';
  f.name.emit('input');
  f.setVoice('playful');
  const response = f.reply.textContent;
  f.upload.emit('click');
  assert.equal(f.input.clicked, true);
  await f.choose(f.file());
  assert.equal(f.portrait.src, 'blob:1');
  assert.equal(f.mini.src, 'blob:1');
  assert.equal(f.thumb.src, 'blob:1');
  assert.equal(f.thumb.hidden, false);
  assert.equal(f.changePhoto.hidden, false);
  assert.equal(f.upload.getAttribute('data-has-image'), '');
  assert.equal(f.name.value, 'My Twin');
  assert.equal(f.reply.textContent, response);
  f.icons.fox.emit('click');
  f.input.clicked = false;
  f.upload.emit('click');
  assert.equal(f.portrait.src, 'blob:1');
  assert.equal(f.input.clicked, false, 'reselecting your image does not reopen the picker');
  assert.deepEqual(f.revoked, []);
  f.changePhoto.emit('click');
  assert.equal(f.input.clicked, true);
  await f.choose(f.file());
  assert.equal(f.portrait.src, 'blob:2');
  assert.deepEqual(f.revoked, ['blob:1']);
  assert.equal(f.name.value, 'My Twin');
  assert.equal(f.reply.textContent, response);
});

test('local image previews reject invalid files and preserve the previous selection', async () => {
  const f = fixture();
  await f.choose(f.file());
  assert.equal(f.portrait.src, 'blob:1');
  assert.equal(f.mini.src, 'blob:1');
  assert.equal(f.thumb.src, 'blob:1');
  assert.match(f.status.textContent, /Nothing uploaded/);
  await f.choose(null);
  assert.equal(f.portrait.src, 'blob:1');
  await f.choose(f.file({ type: 'image/svg+xml' }));
  assert.match(f.status.textContent, /PNG, JPEG or WebP/);
  await f.choose(f.file({ size: 8 * 1024 * 1024 + 1 }));
  assert.match(f.status.textContent, /8 MB/);
  await f.choose(f.file({ slice: () => ({ arrayBuffer: async () => new ArrayBuffer(12) }) }));
  assert.match(f.status.textContent, /not a supported image/);
  await f.choose(f.file({ slice: () => ({ arrayBuffer: async () => { throw new Error('read failed'); } }) }));
  assert.match(f.status.textContent, /file could not be read/);
  f.decode(() => Promise.reject(new Error('bad image')));
  await f.choose(f.file());
  assert.match(f.status.textContent, /could not be read/);
  assert.equal(f.portrait.src, 'blob:1');
  f.decode(() => Promise.resolve());
  f.pixels(5000);
  await f.choose(f.file());
  assert.match(f.status.textContent, /16 megapixels/);
  f.pixels(512);
  await f.choose(f.file());
  assert.equal(f.portrait.src, 'blob:4');
  assert.ok(f.revoked.includes('blob:1'));
});

test('reset restores the default identity and voice and releases the chosen image', async () => {
  const f = fixture();
  f.name.value = 'Scout';
  f.name.emit('input');
  f.setVoice('warm');
  await f.choose(f.file());
  f.reset.emit('click');
  assert.equal(f.portrait.src, 'robot.png');
  assert.equal(f.mini.src, 'robot.png');
  assert.equal(f.thumb.hidden, true);
  assert.equal(f.thumb.src, undefined);
  assert.equal(f.changePhoto.hidden, true);
  assert.equal(f.upload.getAttribute('data-has-image'), null);
  assert.equal(f.upload.getAttribute('aria-pressed'), 'false');
  assert.equal(f.icons.robot.getAttribute('aria-pressed'), 'true');
  assert.equal(f.name.value, "Alex's Twin");
  assert.ok(f.labels.every(l => l.textContent === "Alex's Twin"));
  assert.equal(f.voiceInputs.find(v => v.checked).value, 'concise');
  assert.equal(f.voiceLabel.textContent, 'Concise');
  assert.equal(f.reply.textContent, initialReply);
  assert.deepEqual(f.revoked, ['blob:1']);
  f.input.clicked = false;
  f.upload.emit('click');
  assert.equal(f.input.clicked, true, 'reset removes the previous image from the chooser');
});

test('a late image cannot overwrite a newer icon or reset selection', async () => {
  for (const action of ['icon', 'reset']) {
    const f = fixture();
    let finish;
    f.decode(() => new Promise(resolve => { finish = resolve; }));
    const pending = f.choose(f.file());
    await new Promise(resolve => setImmediate(resolve));
    if (action === 'icon') f.icons.fox.emit('click');
    else f.reset.emit('click');
    finish();
    await pending;
    assert.equal(f.portrait.src, action === 'icon' ? 'fox.png' : 'robot.png');
    assert.ok(f.revoked.includes('blob:1'));
    assert.equal(f.changePhoto.hidden, true);
  }
});

test('name and voice edits made while an image loads are preserved', async () => {
  const f = fixture();
  let finish;
  f.decode(() => new Promise(resolve => { finish = resolve; }));
  const pending = f.choose(f.file());
  await new Promise(resolve => setImmediate(resolve));
  f.name.value = 'My own Twin';
  f.name.emit('input');
  f.setVoice('warm');
  finish();
  await pending;
  assert.equal(f.portrait.src, 'blob:1');
  assert.equal(f.name.value, 'My own Twin');
  assert.ok(f.labels.every(l => l.textContent === f.name.value));
  assert.equal(f.voiceLabel.textContent, 'Warm');
  assert.match(f.reply.textContent, /We're aiming for Thursday!/);
});

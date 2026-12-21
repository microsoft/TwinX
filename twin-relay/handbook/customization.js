// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

(() => {
  const root = document.getElementById('customize');
  const name = root.querySelector('#ct-name');
  const portrait = root.querySelector('#ct-portrait');
  const mini = root.querySelector('#ct-mini');
  const upload = root.querySelector('#ct-upload');
  const thumb = root.querySelector('#ct-upload-preview');
  const changePhoto = root.querySelector('#ct-change-photo');
  const fileInput = root.querySelector('#ct-file');
  const status = root.querySelector('#ct-status');
  const reply = root.querySelector('#ct-reply');
  const voiceLabel = root.querySelector('#ct-voice-label');
  const buttons = [...root.querySelectorAll('[data-ct-icon]')];
  const voiceInputs = [...root.querySelectorAll('[name="ct-voice"]')];
  const initialName = name.value;
  const initialAvatar = buttons.find(button => button.getAttribute('aria-pressed') === 'true');
  const initialReply = reply.textContent;
  const voices = {
    concise: { label: 'Concise', reply: initialReply },
    warm: { label: 'Warm', reply: "We're aiming for Thursday! Sign-in validation and release approval still need to be completed." },
    playful: { label: 'Playful', reply: 'Thursday is the target, not the victory lap. Sign-in validation and release approval are still open.' },
  };
  let photoUrl;
  let selection = 0;

  function safeImgSrc(raw) {
    if (typeof raw !== 'string') return '';
    if (!/^(?:blob:|data:image\/(?:png|jpeg|webp);base64,[A-Za-z0-9+/=]+$|[a-z0-9._/-]+\.(?:png|jpe?g|webp)$|https?:\/\/)/i.test(raw)) {
      return '';
    }
    return encodeURI(raw);
  }

  function updateIdentity() {
    const value = name.value.trim() || 'Your Twin';
    for (const label of root.querySelectorAll('[data-ct-name]')) label.textContent = value;
  }

  function select(src, alt, photo, selected) {
    selection++;
    const safeSrc = safeImgSrc(src);
    if (safeSrc) {
      portrait.src = safeSrc;
      mini.src = safeSrc;
    }
    portrait.alt = alt;
    portrait.classList.toggle('ct-photo', photo);
    mini.classList.toggle('ct-photo', photo);
    for (const button of [...buttons, upload]) button.setAttribute('aria-pressed', String(button === selected));
  }

  function updateVoice(value) {
    reply.textContent = voices[value].reply;
    voiceLabel.textContent = voices[value].label;
  }

  for (const button of buttons) {
    button.addEventListener('click', () => {
      select(button.querySelector('img').src, button.getAttribute('aria-label'), false, button);
      status.textContent = `${button.getAttribute('aria-label')} selected. Your name and voice stay yours.`;
    });
  }
  name.addEventListener('input', updateIdentity);
  for (const voice of voiceInputs) {
    voice.addEventListener('change', () => {
      if (voice.checked) updateVoice(voice.value);
    });
  }
  upload.addEventListener('click', () => {
    if (photoUrl) {
      select(photoUrl, 'Your chosen image', true, upload);
      status.textContent = 'Previewing your image on this device. Nothing uploaded or saved.';
    } else {
      fileInput.click();
    }
  });
  changePhoto.addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', async () => {
    const file = fileInput.files[0];
    fileInput.value = '';
    if (!file) return;
    const request = ++selection;
    if (!['image/png', 'image/jpeg', 'image/webp'].includes(file.type) || file.size > 8 * 1024 * 1024) {
      status.textContent = 'Choose a PNG, JPEG or WebP image up to 8 MB.';
      return;
    }
    let bytes;
    try {
      bytes = new Uint8Array(await file.slice(0, 12).arrayBuffer());
    } catch {
      if (request === selection) status.textContent = 'This file could not be read. Please choose another.';
      return;
    }
    if (request !== selection) return;
    const png = [137, 80, 78, 71, 13, 10, 26, 10].every((b, i) => bytes[i] === b);
    const jpeg = bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255;
    const webp = String.fromCharCode(...bytes.slice(0, 4)) === 'RIFF'
      && String.fromCharCode(...bytes.slice(8, 12)) === 'WEBP';
    if (!(png || jpeg || webp)) {
      status.textContent = 'That file is not a supported image. Choose PNG, JPEG or WebP.';
      return;
    }
    const url = URL.createObjectURL(file);
    const image = new Image();
    image.src = url;
    try {
      await image.decode();
    } catch {
      URL.revokeObjectURL(url);
      if (request === selection) status.textContent = 'This image could not be read. Please choose another.';
      return;
    }
    if (request !== selection) { URL.revokeObjectURL(url); return; }
    if (image.naturalWidth * image.naturalHeight > 16_000_000) {
      URL.revokeObjectURL(url);
      status.textContent = 'Choose a smaller image (up to 16 megapixels).';
      return;
    }
    const previous = photoUrl;
    const safePhotoUrl = safeImgSrc(url);
    photoUrl = safePhotoUrl;
    thumb.src = safePhotoUrl;
    thumb.hidden = false;
    upload.setAttribute('data-has-image', '');
    changePhoto.hidden = false;
    select(safePhotoUrl, 'Your chosen image', true, upload);
    if (previous) URL.revokeObjectURL(previous);
    status.textContent = 'Previewing your image on this device. Nothing uploaded or saved.';
  });
  root.querySelector('#ct-reset').addEventListener('click', () => {
    select(initialAvatar.querySelector('img').src, initialAvatar.getAttribute('aria-label'), false, initialAvatar);
    thumb.removeAttribute('src');
    thumb.hidden = true;
    upload.removeAttribute('data-has-image');
    changePhoto.hidden = true;
    if (photoUrl) URL.revokeObjectURL(photoUrl);
    photoUrl = undefined;
    name.value = initialName;
    for (const voice of voiceInputs) voice.checked = voice.defaultChecked;
    updateVoice(voiceInputs.find(voice => voice.checked).value);
    updateIdentity();
    status.textContent = 'Preview reset. Pick an icon, or use your own image.';
  });
  for (const control of root.querySelectorAll('[disabled]')) control.disabled = false;
  status.textContent = 'Your image can be PNG, JPEG or WebP, up to 8 MB.';
})();

// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

(() => {
  const root = document.documentElement;
  const storageKey = `twin.console.theme:${window.location.pathname.replace(/\/+$/, '')}`;
  const defaults = { mode: 'light', accent: null };
  const accentProperties = ['--accent', '--accent-hover', '--accent-bg', '--accent-ring', '--accent-fg',
    '--brand-bg', '--brand-bg-hover', '--brand-bg-pressed', '--brand-fg', '--brand-border'];
  let current = defaults;
  let avatarAccent = null;
  let avatarUrl = null;
  let loadError = null;

  function normalizeAccent(accent) {
    if (accent === null) return null;
    if (typeof accent !== 'string' || !/^#[0-9a-f]{6}$/i.test(accent)) {
      throw new TypeError('Appearance requires a dark/light theme and a six-digit accent color or null.');
    }
    return accent.toLowerCase();
  }

  function validate(value) {
    if (!value || !['dark', 'light'].includes(value.mode)) {
      throw new TypeError('Appearance requires a dark/light theme and a six-digit accent color or null.');
    }
    return { mode: value.mode, accent: normalizeAccent(value.accent) };
  }

  const rgb = hex => [1, 3, 5].map(index => parseInt(hex.slice(index, index + 2), 16));
  const luminance = channels => channels
    .map(channel => channel / 255)
    .map(channel => channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4)
    .reduce((sum, channel, index) => sum + channel * [0.2126, 0.7152, 0.0722][index], 0);
  const hex = channels => '#' + channels.map(channel => channel.toString(16).padStart(2, '0')).join('');
  function dominantColor(rgba) {
    if (!rgba || rgba.length < 4) return null;
    const chromatic = new Map();
    const neutral = new Map();
    let opaqueCount = 0;
    let chromaCount = 0;
    for (let i = 0; i + 3 < rgba.length; i += 4) {
      if (rgba[i + 3] < 128) continue;
      opaqueCount += 1;
      const r = rgba[i], g = rgba[i + 1], b = rgba[i + 2];
      const max = Math.max(r, g, b), min = Math.min(r, g, b);
      const delta = max - min;
      const l = (max + min) / 510;
      const s = delta === 0 ? 0 : delta / (255 * (1 - Math.abs(2 * l - 1)));
      if (s >= 0.2 && l >= 0.12 && l <= 0.88) {
        chromaCount += 1;
        let hue = max === r ? ((g - b) / delta) % 6
          : max === g ? (b - r) / delta + 2
          : (r - g) / delta + 4;
        hue = (hue * 60 + 360) % 360;
        const bin = Math.floor(hue / 15) % 24;
        const bucket = chromatic.get(bin) ?? [0, 0, 0, 0];
        bucket[0] += 1; bucket[1] += r; bucket[2] += g; bucket[3] += b;
        chromatic.set(bin, bucket);
      }
      if (l >= 0.08 && l <= 0.92) {
        const bin = ((r >> 5) << 6) | ((g >> 5) << 3) | (b >> 5);
        const bucket = neutral.get(bin) ?? [0, 0, 0, 0];
        bucket[0] += 1; bucket[1] += r; bucket[2] += g; bucket[3] += b;
        neutral.set(bin, bucket);
      }
    }
    const source = chromaCount * 50 >= opaqueCount && chromatic.size ? chromatic : neutral;
    let best = null;
    let bestBin = Infinity;
    for (const [bin, bucket] of source) {
      if (!best || bucket[0] > best[0] || (bucket[0] === best[0] && bin < bestBin)) {
        best = bucket;
        bestBin = bin;
      }
    }
    if (!best) return null;
    return hex([
      Math.round(best[1] / best[0]),
      Math.round(best[2] / best[0]),
      Math.round(best[3] / best[0]),
    ]);
  }
  function extractImageColor(image) {
    if (!image || !image.naturalWidth || !image.naturalHeight) return null;
    try {
      const size = 32;
      const canvas = document.createElement('canvas');
      canvas.width = size;
      canvas.height = size;
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      if (!ctx) return null;
      ctx.drawImage(image, 0, 0, size, size);
      return dominantColor(ctx.getImageData(0, 0, size, size).data);
    } catch {
      return null;
    }
  }
  function readableColor(channels, backgrounds, lighten) {
    const contrast = () => Math.min(...backgrounds.map(background => {
      const foreground = luminance(channels);
      return (Math.max(foreground, background) + 0.05) / (Math.min(foreground, background) + 0.05);
    }));
    while (contrast() < 4.5) {
      channels = channels.map(channel => lighten
        ? Math.min(255, channel + Math.max(1, Math.ceil((255 - channel) * 0.1)))
        : Math.max(0, channel - Math.max(1, Math.ceil(channel * 0.1))));
    }
    return channels;
  }

  function apply(value) {
    root.dataset.theme = value.mode;
    for (const property of accentProperties) root.style.removeProperty(property);
    if (value.accent) {
      const style = getComputedStyle(root);
      const surface = rgb(style.getPropertyValue('--bg-elev').trim());
      const canvas = rgb(style.getPropertyValue('--bg').trim());
      // Filled actions need white text; links need contrast against their surfaces.
      const brand = readableColor(rgb(value.accent), [1], false);
      const backdrop = value.mode === 'dark' ? canvas : surface;
      const selected = brand.map((channel, index) => channel * 0.18 + backdrop[index] * 0.82);
      const backgrounds = [
        luminance(surface),
        luminance(canvas),
        luminance(rgb(style.getPropertyValue('--bg-elev2').trim())),
        luminance(rgb(style.getPropertyValue('--bg-hover').trim())),
        luminance(selected),
      ];
      const accent = hex(readableColor(rgb(value.accent), backgrounds, value.mode === 'dark'));
      const fill = hex(brand);
      root.style.setProperty('--accent', accent);
      root.style.setProperty('--accent-hover', `color-mix(in srgb, ${accent} 80%, ${value.mode === 'dark' ? 'white' : 'black'})`);
      root.style.setProperty('--accent-bg', `color-mix(in srgb, ${fill} 18%, var(--${value.mode === 'dark' ? 'bg' : 'bg-elev'}))`);
      root.style.setProperty('--accent-ring', accent + '59');
      root.style.setProperty('--accent-fg', accent);
      root.style.setProperty('--brand-bg', fill);
      root.style.setProperty('--brand-bg-hover', `color-mix(in srgb, ${fill} 90%, black)`);
      root.style.setProperty('--brand-bg-pressed', `color-mix(in srgb, ${fill} 75%, black)`);
      root.style.setProperty('--brand-fg', accent);
      root.style.setProperty('--brand-border', accent);
    }
    current = value;
    window.dispatchEvent(new Event('twin-theme-change'));
  }

  window.__twinTheme = {
    get: () => ({ ...current }),
    getAvatar: () => (avatarAccent ? { accent: avatarAccent, url: avatarUrl } : null),
    dominantColor,
    extractImageColor,
    get error() { return loadError; },
    set(value) {
      const next = validate(value);
      localStorage.setItem(storageKey, JSON.stringify(next));
      apply(next);
      loadError = null;
    },
    sync(value) {
      const next = value === null ? defaults : validate(value);
      try {
        if (value === null) localStorage.removeItem(storageKey);
        else localStorage.setItem(storageKey, JSON.stringify(next));
      } catch { /* storage unavailable: apply for this page without blocking bot-backed theme */ }
      if (next.mode !== current.mode || next.accent !== current.accent) {
        apply(next);
      }
      loadError = null;
      return { ...current };
    },
    setAvatarAccent(accent, sourceUrl = null) {
      const nextAccent = normalizeAccent(accent);
      const nextUrl = nextAccent && typeof sourceUrl === 'string' && sourceUrl ? sourceUrl : null;
      if (nextAccent === avatarAccent && nextUrl === avatarUrl) return;
      avatarAccent = nextAccent;
      avatarUrl = nextUrl;
      window.dispatchEvent(new Event('twin-theme-change'));
    },
    reset() {
      localStorage.removeItem(storageKey);
      apply(defaults);
      loadError = null;
    },
  };

  let initial = defaults;
  try {
    const stored = localStorage.getItem(storageKey);
    if (stored !== null) initial = validate(JSON.parse(stored));
  } catch (error) {
    loadError = `Saved appearance could not be loaded; using default colors. ${error.message}`;
    console.warn('[twin] Console appearance could not be loaded', { error: String(error) });
  }
  apply(initial);

  // Page zoom lives here so the saved scale applies before first paint.
  const zoomKey = `twin.console.zoom:${window.location.pathname.replace(/\/+$/, '')}`;
  const zoomSteps = [0.8, 0.9, 1, 1.1, 1.25, 1.4];
  let zoom = 1;
  function applyZoom(value) {
    zoom = zoomSteps.includes(value) ? value : 1;
    if (zoom === 1) {
      root.style.removeProperty('zoom');
      root.style.removeProperty('--twin-zoom');
    } else {
      root.style.zoom = String(zoom);
      // Viewport units are not divided by CSS zoom; CSS uses this to keep full-height layouts on screen.
      root.style.setProperty('--twin-zoom', String(zoom));
    }
  }
  try {
    applyZoom(Number(localStorage.getItem(zoomKey) ?? 1));
  } catch {
    applyZoom(1);
  }
  window.__twinZoom = {
    steps: zoomSteps,
    get: () => zoom,
    set(value) {
      applyZoom(value);
      try {
        if (zoom === 1) localStorage.removeItem(zoomKey);
        else localStorage.setItem(zoomKey, String(zoom));
      } catch { /* storage unavailable: keep the zoom for this page only */ }
      window.dispatchEvent(new Event('twin-zoom-change'));
      return zoom;
    },
  };
})();

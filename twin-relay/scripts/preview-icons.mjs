// Generate a standalone, offline preview of the portal bot-icon picker so you
// can eyeball the featured grid + "More icons" expander (search + category
// filter) without booting the relay. Reads public/preset-icons/manifest.json
// and writes public/preset-icons-preview.html with the manifest inlined and
// thumbnails referenced by RELATIVE path, so it works straight off file://.
//
//   node scripts/preview-icons.mjs
//   start public/preset-icons-preview.html   (Windows)

import { readFile, writeFile } from 'node:fs/promises';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = dirname(__dirname);
const ICON_DIR = join(ROOT, 'public', 'preset-icons');
const OUT = join(ROOT, 'public', 'preset-icons-preview.html');

const manifest = JSON.parse(await readFile(join(ICON_DIR, 'manifest.json'), 'utf8'));
const featured = manifest.filter((p) => p.featured);
const more = manifest.filter((p) => !p.featured);
const featuredList = featured.length ? featured : manifest;
const moreList = featured.length ? more : [];
const groups = [...new Set(moreList.map((p) => p.group).filter(Boolean))].sort();

const esc = (s) => String(s).replace(/[&<>"']/g, (c) =>
  ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

// Relative path: this html sits in public/, icons in public/preset-icons/.
const thumb = (p) => `
      <button type="button" class="preset-thumb" data-slug="${esc(p.slug)}" data-label="${esc(p.label.toLowerCase())}" data-group="${esc(p.group || '')}" title="${esc(p.label)}">
        <img src="preset-icons/${esc(p.slug)}/color-thumb.png" alt="${esc(p.label)}" width="56" height="56" loading="lazy">
      </button>`;

const html = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Bot icon picker — preview</title>
<style>
  body { font-family: -apple-system, Segoe UI, Roboto, Helvetica, Arial, sans-serif; color: #1f2328; margin: 0; background: #f6f8fa; }
  .wrap { max-width: 720px; margin: 24px auto; background: #fff; border: 1px solid #d0d7de; border-radius: 10px; padding: 24px; }
  h1 { font-size: 18px; margin: 0 0 4px; }
  .muted { color: #57606a; }
  h3 { margin-top: 24px; }
  .preset-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(64px, 1fr)); gap: 8px; margin: 8px 0; }
  .preset-thumb { background: #fff; border: 2px solid transparent; border-radius: 8px; padding: 4px; cursor: pointer; transition: border-color .12s, transform .12s; }
  .preset-thumb:hover { border-color: #b6e3ff; transform: translateY(-1px); }
  .preset-thumb.selected { border-color: #0969da; background: #ddf4ff; }
  .preset-thumb img { display: block; }
  .preset-more { margin-top: 10px; }
  .preset-more-toggle { font-size: 13px; padding: 5px 12px; border: 1px solid #d0d7de; background: #f6f8fa; border-radius: 6px; cursor: pointer; }
  .preset-more-body[hidden] { display: none; }
  .preset-filters { display: flex; gap: 8px; margin: 10px 0 4px; }
  .preset-search { flex: 1; box-sizing: border-box; padding: 7px 10px; border: 1px solid #d0d7de; border-radius: 6px; font-size: 13px; }
  .preset-group { box-sizing: border-box; padding: 7px 10px; border: 1px solid #d0d7de; border-radius: 6px; font-size: 13px; background: #fff; max-width: 200px; }
  .preset-grid-more { max-height: 320px; overflow-y: auto; padding: 2px; }
  .preset-preview { display: flex; align-items: center; gap: 12px; margin-top: 12px; }
  .preset-preview-imgs { display: inline-flex; gap: 8px; align-items: center; }
</style>
</head>
<body>
  <div class="wrap">
    <h1>Bot icon picker — local preview</h1>
    <p class="muted" style="font-size:13px;">Faithful copy of the relay register-form picker. ${manifest.length} icons total — ${featuredList.length} featured (default grid), ${moreList.length} in “More icons”. This file is generated; not committed.</p>

    <h3 style="margin-top: 24px;">Icon</h3>
    <div class="preset-pane">
      <div class="preset-grid">${featuredList.map(thumb).join('')}</div>

      <div class="preset-more">
        <button type="button" class="preset-more-toggle">Show more icons (${moreList.length})</button>
        <div class="preset-more-body" hidden>
          <div class="preset-filters">
            <input type="search" class="preset-search" placeholder="Search ${moreList.length} icons…" autocomplete="off">
            <select class="preset-group" aria-label="Filter by category">
              <option value="">All categories</option>
              ${groups.map((g) => `<option value="${esc(g)}">${esc(g)}</option>`).join('')}
            </select>
          </div>
          <div class="preset-grid preset-grid-more">${moreList.map(thumb).join('')}</div>
          <p class="muted preset-search-empty" hidden style="font-size:12px;">No icons match your search.</p>
        </div>
      </div>

      <div class="preset-preview">
        <span class="muted preset-selected-label">—</span>
        <span class="preset-preview-imgs">
          <span style="display:inline-block; border:1px solid #ddd; padding:4px; border-radius:6px; background:#fff;" title="Teams color icon (192×192)"><img class="iconColorPreview" width="48" height="48" alt="color preview"></span>
          <span style="display:inline-block; border:1px solid #ddd; padding:4px; border-radius:6px; background:#333;" title="Teams outline icon (32×32)"><img class="iconOutlinePreview" width="32" height="32" alt="outline preview"></span>
        </span>
      </div>
    </div>
  </div>

<script>
(function(){
  var presets = ${JSON.stringify(manifest)};
  var presetMap = {};
  presets.forEach(function(p){ presetMap[p.slug] = p; });
  var root = document.querySelector('.preset-pane');
  var thumbs = root.querySelectorAll('.preset-thumb');
  var colorPreview = root.querySelector('.iconColorPreview');
  var outlinePreview = root.querySelector('.iconOutlinePreview');
  var selectedLabel = root.querySelector('.preset-selected-label');

  function selectPreset(slug) {
    var p = presetMap[slug];
    if (!p) return;
    if (selectedLabel) selectedLabel.textContent = (p.emoji ? p.emoji + ' ' : '') + p.label + (p.group ? '  ·  ' + p.group : '');
    thumbs.forEach(function(t){ t.classList.toggle('selected', t.getAttribute('data-slug') === slug); });
    if (colorPreview) colorPreview.src = 'preset-icons/' + slug + '/color-192.png';
    if (outlinePreview) outlinePreview.src = 'preset-icons/' + slug + '/outline-32.png';
  }
  thumbs.forEach(function(t){
    t.addEventListener('click', function(e){ e.preventDefault(); selectPreset(t.getAttribute('data-slug')); });
  });

  var moreToggle = root.querySelector('.preset-more-toggle');
  var moreBody = root.querySelector('.preset-more-body');
  var moreGrid = root.querySelector('.preset-grid-more');
  var search = root.querySelector('.preset-search');
  var groupSel = root.querySelector('.preset-group');
  var searchEmpty = root.querySelector('.preset-search-empty');
  if (moreToggle && moreBody) {
    var moreCount = moreGrid ? moreGrid.querySelectorAll('.preset-thumb').length : 0;
    moreToggle.addEventListener('click', function(){
      var show = moreBody.hidden;
      moreBody.hidden = !show;
      moreToggle.textContent = show ? 'Hide more icons' : 'Show more icons (' + moreCount + ')';
      if (show && search) search.focus();
    });
  }
  function applyFilter() {
    if (!moreGrid) return;
    var q = search ? search.value.trim().toLowerCase() : '';
    var g = groupSel ? groupSel.value : '';
    var shown = 0;
    moreGrid.querySelectorAll('.preset-thumb').forEach(function(t){
      var hit = (!q || t.getAttribute('data-label').indexOf(q) !== -1) && (!g || t.getAttribute('data-group') === g);
      t.style.display = hit ? '' : 'none';
      if (hit) shown++;
    });
    if (searchEmpty) searchEmpty.hidden = shown !== 0;
  }
  if (search) search.addEventListener('input', applyFilter);
  if (groupSel) groupSel.addEventListener('change', applyFilter);

  if (thumbs.length) selectPreset(thumbs[0].getAttribute('data-slug'));
})();
</script>
</body>
</html>`;

await writeFile(OUT, html, 'utf8');
console.log('Wrote preview:', OUT);
console.log(`  ${manifest.length} icons (${featuredList.length} featured, ${moreList.length} more, ${groups.length} categories)`);

/* Task pane: reads the slide the user has selected in PowerPoint, lets them map folder images
   onto its pictures, then puts the edited slide back in the same place.

   Flow in PowerPoint (needs PowerPointApi 1.8, Microsoft 365):
     getSelectedSlides() -> slide.exportAsBase64()   (a one-slide .pptx)
     PptxCore swaps the pictures inside that file    (frames untouched)
     insertSlidesFromBase64(after the original) -> delete the original -> select the new slide

   Outside PowerPoint (plain browser) the page runs in test mode: pick a .pptx, pick a slide,
   and "Áp dụng" downloads the edited file. */
(function () {
  'use strict';
  const { parsePptx, buildPptx, revoke, base64ToBytes, blobToBase64, extOf, MIME } = window.PptxCore;
  const $ = id => document.getElementById(id);

  const state = {
    inOffice: false,
    parsed: null,        // PptxCore result for the file being edited
    slideIdx: 0,         // slide inside `parsed` (always 0 in PowerPoint: the export holds one slide)
    slideId: null,       // PowerPoint slide id of the selected slide
    slideNumber: null,
    assign: new Map(),   // picIndex -> folder image id
    active: null,        // picIndex
    folder: [],          // {id, name, file, url, w, h}
    mode: 'fill',
    busy: false,
    devFile: null,
  };

  function toast(msg) { const t = $('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(t._h); t._h = setTimeout(() => t.classList.remove('show'), 2400); }
  function banner(kind, html, actions) {
    const b = $('banner'); b.innerHTML = '';
    if (!kind) return;
    const d = document.createElement('div'); d.className = 'banner ' + kind; d.innerHTML = html;
    if (actions) { const row = document.createElement('div'); row.className = 'row'; for (const [label, fn] of actions) { const btn = document.createElement('button'); btn.className = 'btn small'; btn.textContent = label; btn.onclick = fn; row.appendChild(btn); } d.appendChild(row); }
    b.appendChild(d);
  }
  function setBusy(on, label) {
    state.busy = on; document.body.classList.toggle('busy', on);
    $('applyBtn').textContent = on ? (label || 'Đang xử lý…') : 'Áp dụng vào slide';
    updateApply();
  }
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const slide = () => state.parsed && state.parsed.slides[state.slideIdx];
  const folderById = id => state.folder.find(f => f.id === id);

  /* ======================= PowerPoint ======================= */
  async function loadSelectedSlide() {
    if (state.busy) return;
    setBusy(true, 'Đang đọc slide…');
    try {
      await PowerPoint.run(async ctx => {
        const sel = ctx.presentation.getSelectedSlides(); sel.load('items/id');
        const all = ctx.presentation.slides; all.load('items/id');
        await ctx.sync();
        if (!sel.items.length) { setSlide(null); banner('info', 'Chọn một slide trong PowerPoint để bắt đầu.'); return; }
        const s = sel.items[0];
        const b64 = s.exportAsBase64();
        await ctx.sync();
        const parsed = await parsePptx(base64ToBytes(b64.value));
        setSlide(parsed, 0, s.id, all.items.findIndex(x => x.id === s.id) + 1);
        banner(sel.items.length > 1 ? 'info' : null, `Đang chọn ${sel.items.length} slide, tool dùng slide đầu tiên (slide ${state.slideNumber}).`);
      });
    } catch (err) {
      console.error(err);
      banner('error', 'Không đọc được slide: ' + esc(err.message || err));
    } finally { setBusy(false); }
  }

  let selTimer = null;
  function onSelectionChanged() {
    clearTimeout(selTimer);
    selTimer = setTimeout(async () => {
      if (state.busy) return;
      try {
        let id = null, number = null;
        await PowerPoint.run(async ctx => {
          const sel = ctx.presentation.getSelectedSlides(); sel.load('items/id');
          const all = ctx.presentation.slides; all.load('items/id');
          await ctx.sync();
          if (sel.items.length) { id = sel.items[0].id; number = all.items.findIndex(x => x.id === id) + 1; }
        });
        if (!id || id === state.slideId) return;
        if (!state.assign.size) return loadSelectedSlide();
        banner('warn', `Bạn vừa chuyển sang <b>slide ${number}</b>. Các hình đã map cho slide ${state.slideNumber} chưa được áp dụng.`, [
          ['Áp dụng cho slide ' + state.slideNumber, apply],
          ['Bỏ, mở slide ' + number, () => { state.assign.clear(); loadSelectedSlide(); }],
        ]);
      } catch (err) { console.error(err); }
    }, 350);
  }

  async function applyInPowerPoint(b64) {
    let newId = null;
    await PowerPoint.run(async ctx => {
      const slides = ctx.presentation.slides; slides.load('items/id');
      await ctx.sync();
      const idx = slides.items.findIndex(s => s.id === state.slideId);
      if (idx < 0) throw new Error('Không tìm thấy slide gốc (có thể đã bị xóa hoặc di chuyển sang file khác).');
      ctx.presentation.insertSlidesFromBase64(b64, { formatting: $('formatting').value, targetSlideId: state.slideId });
      await ctx.sync();
      const after = ctx.presentation.slides; after.load('items/id');
      await ctx.sync();
      const inserted = after.items[idx + 1];
      if (!inserted || inserted.id === state.slideId) throw new Error('Chèn slide không thành công.');
      newId = inserted.id;
      after.getItem(state.slideId).delete();
      await ctx.sync();
      ctx.presentation.setSelectedSlides([newId]);
      await ctx.sync();
    });
    return newId;
  }

  /* ======================= Apply ======================= */
  async function apply() {
    if (!state.parsed || !state.assign.size || state.busy) return;
    setBusy(true, 'Đang thay hình…');
    try {
      const imgs = new Map([...state.assign].map(([pi, id]) => [pi, folderById(id)]).filter(([, f]) => f));
      const blob = await buildPptx(state.parsed, new Map([[state.slideIdx, imgs]]), state.mode);
      const count = imgs.size;
      if (state.inOffice) {
        await applyInPowerPoint(await blobToBase64(blob));
        state.assign.clear();
        setBusy(false);
        await loadSelectedSlide();
        banner('ok', `Đã thay ${count} hình trên slide ${state.slideNumber}. Nếu chưa ưng, bấm Ctrl+Z trong PowerPoint hoặc map lại.`);
      } else {
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = state.devFile.name.replace(/\.pptx$/i, '') + '_mapped.pptx';
        a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
        banner('ok', `Đã thay ${count} hình trên slide ${state.slideIdx + 1} và tải về <b>${esc(a.download)}</b>.`);
        window.__lastBlob = blob; // for automated checks
      }
    } catch (err) {
      console.error(err);
      banner('error', 'Áp dụng không thành công: ' + esc(err.message || err));
    } finally { if (state.busy) setBusy(false); }
  }

  /* ======================= Test mode (no PowerPoint) ======================= */
  async function devLoad(file) {
    try {
      const parsed = await parsePptx(await file.arrayBuffer());
      state.devFile = file;
      const sel = $('devSlide'); sel.innerHTML = ''; sel.hidden = false;
      parsed.slides.forEach((s, i) => { const o = document.createElement('option'); o.value = i; o.textContent = `Slide ${i + 1} (${s.pics.length} hình)`; sel.appendChild(o); });
      const first = Math.max(0, parsed.slides.findIndex(s => s.pics.length));
      sel.value = first;
      setSlide(parsed, first, null, first + 1);
      banner(null);
    } catch (err) { banner('error', 'Không đọc được file: ' + esc(err.message)); }
  }

  /* ======================= State changes ======================= */
  function setSlide(parsed, idx, id, number) {
    if (state.parsed && state.parsed !== parsed) revoke(state.parsed);
    Object.assign(state, { parsed, slideIdx: idx || 0, slideId: id, slideNumber: number, assign: new Map() });
    const s = slide();
    state.active = s && s.pics.length ? 0 : null;
    render();
  }
  function switchDevSlide(idx) { state.slideIdx = idx; state.slideNumber = idx + 1; state.assign = new Map(); state.active = slide().pics.length ? 0 : null; render(); }

  function assign(imgId, target = state.active) {
    const s = slide();
    if (!s || target == null) { toast('Chọn một khung hình trên slide trước'); return; }
    state.assign.set(target, imgId);
    const n = s.pics.length;
    let next = target;
    for (let k = 1; k <= n; k++) { const c = (target + k) % n; if (!state.assign.has(c)) { next = c; break; } }
    state.active = next;
    render();
  }
  function autoMap() {
    const s = slide(); if (!s) return;
    const free = [...s.pics.keys()].filter(i => !state.assign.has(i));
    const used = new Set(state.assign.values());
    const imgs = visibleFolder().filter(f => !used.has(f.id));
    if (!free.length) return toast('Slide này đã map hết rồi');
    if (!imgs.length) return toast('Không còn hình chưa dùng');
    free.forEach((pi, i) => { if (imgs[i]) state.assign.set(pi, imgs[i].id); });
    render();
  }

  let seq = 0;
  async function addFiles(list, replace) {
    const files = [...list].filter(f => f.type.startsWith('image/') || MIME[extOf(f.name)]);
    if (replace) { for (const f of state.folder) URL.revokeObjectURL(f.url); state.folder = []; state.assign.clear(); }
    const added = [];
    for (const file of files) {
      const url = URL.createObjectURL(file);
      try {
        const img = await new Promise((ok, bad) => { const i = new Image(); i.onload = () => ok(i); i.onerror = bad; i.src = url; });
        added.push({ id: ++seq, name: file.webkitRelativePath || file.name, file, url, w: img.naturalWidth, h: img.naturalHeight });
      } catch { URL.revokeObjectURL(url); }
    }
    added.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));
    state.folder.push(...added);
    const skipped = files.length - added.length;
    toast(`Đã thêm ${added.length} hình` + (skipped ? `, bỏ qua ${skipped} file không đọc được` : ''));
    render();
  }
  function visibleFolder() { const q = $('search').value.trim().toLowerCase(); return q ? state.folder.filter(f => f.name.toLowerCase().includes(q)) : state.folder; }

  /* ======================= Render ======================= */
  const pct = (v, t) => (v / t * 100) + '%';
  function updateApply() { $('applyBtn').disabled = state.busy || !state.parsed || !state.assign.size; }
  function render() { renderHeader(); renderStage(); renderSlots(); renderFolder(); updateApply(); }

  function renderHeader() {
    const s = slide();
    if (!s) { $('slideTitle').textContent = state.inOffice ? 'Chưa chọn slide' : 'Chưa mở file'; $('slideSub').textContent = ''; return; }
    $('slideTitle').textContent = `Slide ${state.slideNumber}`;
    $('slideSub').textContent = s.pics.length ? `${s.pics.length} hình · đã map ${state.assign.size}` : 'Slide này không có hình để thay';
  }

  function renderStage() {
    const area = $('stageArea'), s = slide();
    if (!s) { area.innerHTML = `<div class="empty">${state.inOffice ? 'Chọn một slide trong PowerPoint.' : 'Chọn file PPTX ở trên để thử.'}</div>`; return; }
    const { W, H } = state.parsed;
    area.innerHTML = '';
    const wrap = document.createElement('div'); wrap.className = 'stage-wrap';
    const stage = document.createElement('div'); stage.className = 'stage'; stage.style.aspectRatio = `${W} / ${H}`;
    wrap.appendChild(stage); area.appendChild(wrap);
    const place = (el, b) => Object.assign(el.style, { left: pct(b.x, W), top: pct(b.y, H), width: pct(b.w, W), height: pct(b.h, H) });

    for (const sh of s.shapes) {
      const d = document.createElement('div'); d.className = 'shape' + (sh.emptyPic ? ' emptyph' : '');
      place(d, sh.box); d.textContent = sh.emptyPic ? 'Khung hình trống' : sh.text.slice(0, 60);
      stage.appendChild(d);
    }
    s.pics.forEach((pic, i) => {
      const img = folderById(state.assign.get(i));
      const d = document.createElement('div');
      d.className = 'slot' + (img ? ' mapped' : '') + (state.active === i ? ' active' : '');
      place(d, pic.box);
      if (pic.rot) d.style.transform = `rotate(${pic.rot / 60000}deg)`;
      d.title = pic.name + (img ? ' → ' + img.name : '');
      const src = img ? img.url : pic.url;
      if (src) { const im = document.createElement('img'); im.src = src; im.style.objectFit = img ? (state.mode === 'fill' ? 'cover' : 'contain') : 'fill'; d.appendChild(im); }
      else { const n = document.createElement('div'); n.className = 'noprev'; n.textContent = (pic.ext || '?').toUpperCase(); d.appendChild(n); }
      const b = document.createElement('div'); b.className = 'badge'; b.textContent = i + 1; d.appendChild(b);
      d.onclick = () => { state.active = i; render(); };
      d.ondragover = e => { e.preventDefault(); d.classList.add('dragover'); };
      d.ondragleave = () => d.classList.remove('dragover');
      d.ondrop = e => { e.preventDefault(); const id = +e.dataTransfer.getData('text/x-img'); if (id) assign(id, i); };
      stage.appendChild(d);
    });
    if (s.shapes.some(x => x.emptyPic)) {
      const n = document.createElement('div'); n.className = 'muted'; n.style.cssText = 'font-size:11px;margin-top:6px';
      n.textContent = 'Khung sọc cam là khung hình trống (placeholder chưa có hình): bản này chưa thay được.';
      area.appendChild(n);
    }
  }

  function renderSlots() {
    const box = $('slotList'), s = slide();
    box.innerHTML = '';
    if (!s || !s.pics.length) return;
    const list = document.createElement('div'); list.className = 'slots';
    const cm = v => (v / 360000).toFixed(1);
    s.pics.forEach((pic, i) => {
      const img = folderById(state.assign.get(i));
      const r = document.createElement('div');
      r.className = 'srow' + (img ? ' mapped' : '') + (state.active === i ? ' active' : '');
      r.innerHTML = `<div class="num">${i + 1}</div>
        <div class="nm" title="${esc(pic.name)}">${esc(pic.name)}<small>${cm(pic.box.w)} × ${cm(pic.box.h)} cm</small></div>
        ${pic.url ? `<img class="thumb" src="${pic.url}">` : '<div class="thumb none"></div>'}
        <div class="arrow">→</div>
        ${img ? `<img class="thumb" src="${img.url}" title="${esc(img.name)}">` : '<div class="thumb none"></div>'}`;
      const x = document.createElement('button'); x.className = 'x'; x.textContent = '✕'; x.title = 'Bỏ hình đã map';
      x.style.visibility = img ? 'visible' : 'hidden';
      x.onclick = e => { e.stopPropagation(); state.assign.delete(i); state.active = i; render(); };
      r.appendChild(x);
      r.onclick = () => { state.active = i; render(); };
      list.appendChild(r);
    });
    box.appendChild(list);
  }

  function renderFolder() {
    const area = $('folderArea');
    $('folderCount').textContent = state.folder.length ? `(${state.folder.length})` : '';
    area.innerHTML = '';
    if (!state.folder.length) {
      const z = document.createElement('div'); z.className = 'dropzone'; z.textContent = 'Bấm "Mở folder" hoặc kéo-thả hình vào đây';
      area.appendChild(z); return;
    }
    const used = new Map();
    for (const [pi, id] of state.assign) (used.get(id) || used.set(id, []).get(id)).push(pi + 1);
    const grid = document.createElement('div'); grid.className = 'grid';
    for (const f of visibleFolder()) {
      const d = document.createElement('div'); d.className = 'fimg'; d.draggable = true;
      d.title = `${f.name} (${f.w}×${f.h})`;
      d.innerHTML = `<img src="${f.url}" loading="lazy"><div class="nm">${esc(f.name.split('/').pop())}</div>`;
      const u = used.get(f.id);
      if (u) { const b = document.createElement('div'); b.className = 'used'; b.innerHTML = u.map(n => `<span>${n}</span>`).join(''); d.appendChild(b); }
      d.onclick = () => assign(f.id);
      d.ondragstart = e => e.dataTransfer.setData('text/x-img', f.id);
      grid.appendChild(d);
    }
    area.appendChild(grid);
  }

  /* ======================= Wiring ======================= */
  $('folderInput').onchange = e => { addFiles(e.target.files, true); e.target.value = ''; };
  $('filesInput').onchange = e => { addFiles(e.target.files, false); e.target.value = ''; };
  $('search').oninput = renderFolder;
  $('autoMap').onclick = autoMap;
  $('applyBtn').onclick = apply;
  $('devPptx').onchange = e => { const f = e.target.files[0]; if (f) devLoad(f); e.target.value = ''; };
  $('devSlide').onchange = e => switchDevSlide(+e.target.value);
  $('refreshBtn').onclick = () => {
    if (!state.inOffice) return render();
    // alert/confirm are blocked inside Office add-ins, so ask with a banner
    if (state.assign.size) return banner('warn', 'Đọc lại slide sẽ bỏ các hình đã map nhưng chưa áp dụng.', [
      ['Đọc lại', () => { state.assign.clear(); loadSelectedSlide(); }], ['Thôi', () => banner(null)],
    ]);
    loadSelectedSlide();
  };
  for (const [id, mode] of [['modeFill', 'fill'], ['modeFit', 'fit']]) $(id).onclick = () => {
    state.mode = mode; $('modeFill').classList.toggle('on', mode === 'fill'); $('modeFit').classList.toggle('on', mode === 'fit'); render();
  };
  const folderBlock = $('folderArea').closest('.block');
  folderBlock.ondragover = e => { if (e.dataTransfer.types.includes('Files')) { e.preventDefault(); folderBlock.querySelector('.dropzone')?.classList.add('over'); } };
  folderBlock.ondragleave = () => folderBlock.querySelector('.dropzone')?.classList.remove('over');
  folderBlock.ondrop = e => { if (e.dataTransfer.files.length) { e.preventDefault(); addFiles(e.dataTransfer.files, false); } };

  function startTestMode() {
    state.inOffice = false;
    $('devBar').hidden = false;
    $('refreshBtn').hidden = true;
    render();
  }

  if (window.Office && Office.onReady) {
    Office.onReady(info => {
      if (info.host !== Office.HostType.PowerPoint) return startTestMode();
      state.inOffice = true;
      if (!Office.context.requirements.isSetSupported('PowerPointApi', '1.8')) {
        render();
        banner('error', 'PowerPoint trên máy này chưa hỗ trợ tool (cần Microsoft 365 bản mới, PowerPointApi 1.8). Hãy cập nhật Office: File → Account → Update Options → Update Now.');
        return;
      }
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
      loadSelectedSlide();
    });
  } else {
    startTestMode(); // office.js could not load (offline / plain browser)
  }

  window.__taskpane = { state, devLoad, addFiles, assign, autoMap, apply, switchDevSlide };
})();

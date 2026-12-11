/* Task pane: reads the slide the user has selected in PowerPoint, lets them map folder images
   onto its pictures, then puts the edited slide back in the same place.

   Flow in PowerPoint (needs PowerPointApi 1.8, Microsoft 365):
     getSelectedSlides() -> slide.exportAsBase64()   (a one-slide .pptx)
     PptxCore swaps the pictures inside that file    (frames untouched)
     insertSlidesFromBase64(after the original) -> delete the original -> select the new slide

   Outside PowerPoint (plain browser) the page runs in test mode: pick a .pptx, pick a slide,
   and "Apply" downloads the edited file. */
(function () {
  'use strict';
  const { parsePptx, buildPptx, revoke, base64ToBytes, blobToBase64, extOf, MIME } = window.PptxCore;
  const { t } = window.I18n;
  const $ = id => document.getElementById(id);
  const INSERT_FORMATTING = 'UseDestinationTheme'; // keep the deck's own master/layout, no duplicate masters
  const RULE_KEY = 'imgtool.rule';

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
    busyKey: null,
    devFile: null,
    banner: null,        // {kind, items: [{key, params}], actions: [{key, params, fn}]}
    ruleFilter: null,    // filter text set by the last auto map
    slideB64: null,      // the selected slide as it was read (for Undo)
    lastApply: null,     // {slideId, b64}: what Undo puts back
  };

  /* ======================= small UI helpers ======================= */
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const slide = () => state.parsed && state.parsed.slides[state.slideIdx];
  const folderById = id => state.folder.find(f => f.id === id);

  function toast(msg) { const el = $('toast'); el.textContent = msg; el.classList.add('show'); clearTimeout(el._h); el._h = setTimeout(() => el.classList.remove('show'), 2600); }

  /** kind: 'info' | 'ok' | 'warn' | 'error' | null; items: key, {key, params} or a list of them */
  function banner(kind, items, actions) {
    if (!kind) { state.banner = null; return renderBanner(); }
    const list = (Array.isArray(items) ? items : [items]).map(i => (typeof i === 'string' ? { key: i } : i));
    state.banner = { kind, items: list, actions: actions || [] };
    renderBanner();
  }
  function renderBanner() {
    const box = $('banner'); box.innerHTML = '';
    const b = state.banner; if (!b) return;
    const d = document.createElement('div'); d.className = 'banner ' + b.kind;
    const texts = b.items.map(i => t(i.key, i.params));
    d.innerHTML = texts.length > 1 ? '<ul>' + texts.map(x => `<li>${x}</li>`).join('') + '</ul>' : texts[0];
    if (b.actions.length) {
      const row = document.createElement('div'); row.className = 'row';
      for (const a of b.actions) { const btn = document.createElement('button'); btn.className = 'btn small'; btn.textContent = t(a.key, a.params); btn.onclick = a.fn; row.appendChild(btn); }
      d.appendChild(row);
    }
    box.appendChild(d);
  }
  const errText = err => esc((err && err.message) || err);

  function setBusy(on, key) {
    state.busy = on; state.busyKey = on ? (key || 'busy.default') : null;
    document.body.classList.toggle('busy', on);
    updateApply();
  }

  /* ======================= PowerPoint ======================= */
  const sleep = ms => new Promise(r => setTimeout(r, ms));

  /** Read a slide into the pane: the selected one, or the slide with this id */
  async function loadSlide(slideId) {
    if (state.busy) return;
    setBusy(true, 'busy.reading');
    try {
      await PowerPoint.run(async ctx => {
        const all = ctx.presentation.slides; all.load('items/id');
        let sel = null;
        if (!slideId) { sel = ctx.presentation.getSelectedSlides(); sel.load('items/id'); }
        await ctx.sync();
        const id = slideId || (sel.items[0] && sel.items[0].id);
        if (!id || !all.items.some(x => x.id === id)) { setSlide(null); banner('info', 'banner.selectSlide'); return; }
        const b64 = all.getItem(id).exportAsBase64();
        await ctx.sync();
        const parsed = await parsePptx(base64ToBytes(b64.value));
        setSlide(parsed, 0, id, all.items.findIndex(x => x.id === id) + 1);
        state.slideB64 = b64.value; // kept so "Undo" can put this exact slide back
        if (sel && sel.items.length > 1) banner('info', { key: 'banner.multiSel', params: { c: sel.items.length, n: state.slideNumber } });
        else banner(null);
      });
    } catch (err) {
      console.error(err);
      banner('error', { key: 'banner.readError', params: { e: errText(err) } });
    } finally { setBusy(false); }
  }
  const loadSelectedSlide = () => loadSlide(null);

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
        if (!id || id === state.slideId || state.busy) return;
        if (!state.assign.size) return loadSelectedSlide();
        banner('warn', { key: 'banner.switched', params: { n: number, o: state.slideNumber } }, [
          { key: 'btn.applyTo', params: { n: state.slideNumber }, fn: apply },
          { key: 'btn.discardOpen', params: { n: number }, fn: () => { state.assign.clear(); loadSelectedSlide(); } },
        ]);
      } catch (err) { console.error(err); }
    }, 350);
  }

  /**
   * Put `b64` (a one-slide .pptx) in place of the slide `targetId` and return the new slide's id.
   * Never leaves two copies behind:
   *  - the new slide is found by its id (an id that was not there before), not by position,
   *    and PowerPoint gets a few seconds to show it (the web version can be slow);
   *  - the old slide is deleted and checked; if it cannot be removed, the new slide is removed again.
   */
  async function replaceSlide(targetId, b64) {
    return PowerPoint.run(async ctx => {
      const ids = async () => { const c = ctx.presentation.slides; c.load('items/id'); await ctx.sync(); return c.items.map(x => x.id); };
      const before = await ids();
      if (!before.includes(targetId)) throw new Error(t('err.noOriginal'));

      ctx.presentation.insertSlidesFromBase64(b64, { formatting: INSERT_FORMATTING, targetSlideId: targetId });
      await ctx.sync();

      let newId = null;
      for (let i = 0; i < 20 && !newId; i++) {
        const now = await ids();
        const added = now.filter(id => !before.includes(id));
        newId = added.find(id => now.indexOf(id) === now.indexOf(targetId) + 1) || added[0] || null;
        if (!newId) await sleep(250);
      }
      if (!newId) throw new Error(t('err.insertFail'));

      let gone = false;
      for (let i = 0; i < 3 && !gone; i++) {
        try { ctx.presentation.slides.getItem(targetId).delete(); await ctx.sync(); } catch (e) { console.warn('delete old slide', e); }
        gone = !(await ids()).includes(targetId);
        if (!gone) await sleep(300);
      }
      if (!gone) {
        // Take the new copy out again so the deck is as it was; say so plainly if even that fails
        let rolledBack = false;
        for (let i = 0; i < 3 && !rolledBack; i++) {
          try { ctx.presentation.slides.getItem(newId).delete(); await ctx.sync(); } catch (e) { console.warn('roll back new slide', e); }
          rolledBack = !(await ids()).includes(newId);
          if (!rolledBack) await sleep(300);
        }
        throw new Error(t(rolledBack ? 'err.deleteFail' : 'err.leftCopy', { n: (await ids()).indexOf(newId) + 1 }));
      }
      try { ctx.presentation.setSelectedSlides([newId]); await ctx.sync(); } catch (e) { console.warn('select new slide', e); }
      return newId;
    });
  }

  /** Put the slide back exactly as it was before the last "Apply" */
  async function undo() {
    const last = state.lastApply;
    if (!last || state.busy) return;
    setBusy(true, 'busy.undoing');
    try {
      const id = await replaceSlide(last.slideId, last.b64);
      state.lastApply = null;
      state.assign.clear();
      setBusy(false);
      await loadSlide(id);
      banner('ok', 'banner.undone');
    } catch (err) {
      console.error(err);
      banner('error', { key: 'banner.undoError', params: { e: errText(err) } });
    } finally { if (state.busy) setBusy(false); }
  }

  /* ======================= Apply ======================= */
  async function apply() {
    if (!state.parsed || !state.assign.size || state.busy) return;
    setBusy(true, 'busy.applying');
    try {
      const imgs = new Map([...state.assign].map(([pi, id]) => [pi, folderById(id)]).filter(([, f]) => f));
      const blob = await buildPptx(state.parsed, new Map([[state.slideIdx, imgs]]), state.mode);
      const count = imgs.size;
      if (state.inOffice) {
        const before = state.slideB64, number = state.slideNumber;
        const newId = await replaceSlide(state.slideId, await blobToBase64(blob));
        state.assign.clear();
        setBusy(false);
        await loadSlide(newId); // read the new slide by id, not by selection (selection can lag behind)
        state.lastApply = { slideId: newId, b64: before };
        banner('ok', { key: 'banner.applied', params: { c: count, n: number } }, [{ key: 'btn.undo', fn: undo }]);
      } else {
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = state.devFile.name.replace(/\.pptx$/i, '') + '_mapped.pptx';
        a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
        banner('ok', { key: 'banner.downloaded', params: { c: count, n: state.slideIdx + 1, f: esc(a.download) } });
        window.__lastBlob = blob; // for automated checks
      }
    } catch (err) {
      console.error(err);
      banner('error', { key: 'banner.applyError', params: { e: errText(err) } });
    } finally { if (state.busy) setBusy(false); }
  }

  /* ======================= Export PDF ======================= */
  function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  const docBaseName = () => {
    const url = (Office.context.document && Office.context.document.url) || '';
    return (decodeURIComponent(url.split(/[\\/]/).pop() || '').replace(/\.pptx?$/i, '').replace(/[\\/:*?"<>|]+/g, '-').trim()) || 'Slides';
  };

  /** Each selected slide -> its own PDF named after the Veeva number, saved in a folder the user picks */
  async function exportPdf() {
    if (state.busy) return;
    if (!state.inOffice) return banner('info', 'pdf.onlyOffice');
    // Ask for the folder first, while the click still counts as the user's action
    let dir = null;
    if (window.showDirectoryPicker) {
      try { dir = await window.showDirectoryPicker({ id: 'imgtool-pdf', mode: 'readwrite' }); }
      catch (e) { if (e.name === 'AbortError') return; console.warn('folder picker', e); }
    }
    setBusy(true, 'busy.pdf');
    try {
      // 1. selected slides in deck order, and the Veeva number of each
      const sel = await PowerPoint.run(async ctx => {
        const all = ctx.presentation.slides; all.load('items/id');
        const picked = ctx.presentation.getSelectedSlides(); picked.load('items/id');
        await ctx.sync();
        const ids = all.items.map(x => x.id);
        const chosen = picked.items.map(x => x.id).filter(id => ids.includes(id)).sort((a, b) => ids.indexOf(a) - ids.indexOf(b));
        const exports = chosen.map(id => all.getItem(id).exportAsBase64());
        await ctx.sync();
        return { count: ids.length, items: chosen.map((id, k) => ({ index: ids.indexOf(id), number: ids.indexOf(id) + 1, b64: exports[k].value })) };
      });
      if (!sel.items.length) throw new Error(t('pdf.err.noSel'));
      for (const it of sel.items) {
        const parsed = await parsePptx(base64ToBytes(it.b64));
        it.codes = MapRules.helpers.tableValues(parsed.slides[0], /veeva/i);
        PptxCore.revoke(parsed); delete it.b64;
      }
      // 2. the whole deck as PDF, then one page per selected slide
      const src = await PdfExport.openPdf(await PdfExport.getWholeFile(Office.FileType.Pdf));
      const map = await PdfExport.pageMap(src.getPageCount(), sel.count,
        async () => PdfExport.hiddenFlags(await PdfExport.getWholeFile(Office.FileType.Compressed)));
      const names = PdfExport.fileNames(sel.items);
      const files = [], hidden = [];
      for (const [k, it] of sel.items.entries()) {
        const page = map[it.index];
        if (page == null) { hidden.push(it.number); continue; }
        files.push({ name: names[k], data: await PdfExport.extract(src, page) });
      }
      if (!files.length) throw new Error(t('pdf.err.allHidden'));
      // 3. save
      const msgs = [], list = esc(files.map(f => f.name).join(', '));
      if (dir) {
        const replaced = await PdfExport.writeToFolder(dir, files);
        msgs.push({ key: 'pdf.saved', params: { c: files.length, f: esc(dir.name), names: list } });
        if (replaced.length) msgs.push({ key: 'pdf.replaced', params: { names: esc(replaced.join(', ')) } });
      } else if (files.length === 1) {
        download(new Blob([files[0].data], { type: 'application/pdf' }), files[0].name);
        msgs.push({ key: 'pdf.downloaded', params: { names: list } });
      } else {
        const zipName = docBaseName() + '_PDF.zip';
        download(await PptxCore.zipFiles(files), zipName);
        msgs.push({ key: 'pdf.zipped', params: { c: files.length, f: esc(zipName), names: list } });
      }
      if (hidden.length) msgs.push({ key: 'pdf.hidden', params: { n: hidden.join(', ') } });
      if (state.assign.size) msgs.push({ key: 'pdf.unapplied' });
      banner(hidden.length || state.assign.size ? 'warn' : 'ok', msgs);
      window.__lastPdfFiles = files; // for automated checks
    } catch (err) {
      console.error(err);
      banner('error', { key: 'pdf.error', params: { e: errText(err) } });
    } finally { setBusy(false); }
  }

  /* ======================= Test mode (no PowerPoint) ======================= */
  async function devLoad(file) {
    try {
      const parsed = await parsePptx(await file.arrayBuffer());
      state.devFile = file;
      const first = Math.max(0, parsed.slides.findIndex(s => s.pics.length));
      setSlide(parsed, first, null, first + 1);
      renderDevSlides();
      banner(null);
    } catch (err) { banner('error', { key: 'banner.fileError', params: { e: errText(err) } }); }
  }
  function renderDevSlides() {
    const sel = $('devSlide');
    if (!state.parsed || state.inOffice) { sel.hidden = true; return; }
    sel.innerHTML = ''; sel.hidden = false;
    state.parsed.slides.forEach((s, i) => { const o = document.createElement('option'); o.value = i; o.textContent = t('dev.slideOpt', { n: i + 1, c: s.pics.length }); sel.appendChild(o); });
    sel.value = state.slideIdx;
  }
  function switchDevSlide(idx) {
    state.slideIdx = idx; state.slideNumber = idx + 1; state.assign = new Map();
    clearRuleFilter();
    state.active = slide().pics.length ? 0 : null;
    banner(null); render();
  }

  /* ======================= State changes ======================= */
  /** The filter box text the last auto map put there is cleared on slide change (what the user typed stays) */
  function clearRuleFilter() {
    if (state.ruleFilter != null && $('search').value === state.ruleFilter) $('search').value = '';
    state.ruleFilter = null;
  }
  function setSlide(parsed, idx, id, number) {
    clearRuleFilter();
    if (state.parsed && state.parsed !== parsed) revoke(state.parsed);
    Object.assign(state, { parsed, slideIdx: idx || 0, slideId: id, slideNumber: number, assign: new Map() });
    const s = slide();
    state.active = s && s.pics.length ? 0 : null;
    render();
  }

  function nextEmpty(from) {
    const s = slide(); const n = s ? s.pics.length : 0;
    for (let k = 1; k <= n; k++) { const c = (from + k) % n; if (!state.assign.has(c)) return c; }
    return from;
  }
  function assign(imgId, target = state.active) {
    if (!slide() || target == null) { toast(t('toast.pickSlot')); return; }
    state.assign.set(target, imgId);
    state.active = nextEmpty(target);
    render();
  }

  function autoMap() {
    const s = slide(); if (!s) return;
    if (!state.folder.length) return toast(t('toast.noImages'));
    if (s.pics.every((_, i) => state.assign.has(i))) return toast(t('toast.allMapped'));
    const rule = window.MapRules.find(r => r.id === $('ruleSelect').value) || window.MapRules[0];
    const res = rule.run({ slide: s, images: state.folder, assigned: state.assign, filter: filterTerms(), helpers: window.MapRules.helpers });
    if (res.filter != null) { $('search').value = res.filter; state.ruleFilter = res.filter; }
    for (const [pi, id] of res.assign || []) if (!state.assign.has(pi)) state.assign.set(pi, id);
    const firstEmpty = s.pics.findIndex((_, i) => !state.assign.has(i));
    state.active = firstEmpty >= 0 ? firstEmpty : state.active;
    const msgs = (res.messages || []).map(m => ({ key: m.key, params: escParams(m.params) }));
    if (msgs.length) banner((res.messages || []).some(m => m.type === 'warn') ? 'warn' : 'ok', msgs);
    render();
  }
  const escParams = p => { if (!p) return p; const o = {}; for (const k in p) o[k] = esc(p[k]); return o; };

  /* ---------- images ---------- */
  let seq = 0;
  // items: [{file, path}] ; replace = start a new list (a folder was chosen)
  async function addImages(items, replace) {
    const list = items.filter(it => it.file.type.startsWith('image/') || MIME[extOf(it.file.name)]);
    if (replace) { for (const f of state.folder) URL.revokeObjectURL(f.url); state.folder = []; state.assign.clear(); $('search').value = ''; }
    const added = [];
    for (const it of list) {
      const url = URL.createObjectURL(it.file);
      try {
        const img = await new Promise((ok, bad) => { const i = new Image(); i.onload = () => ok(i); i.onerror = bad; i.src = url; });
        added.push({ id: ++seq, name: it.path || it.file.name, file: it.file, url, w: img.naturalWidth, h: img.naturalHeight });
      } catch { URL.revokeObjectURL(url); }
    }
    added.sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));
    state.folder.push(...added);
    const skipped = list.length - added.length;
    toast(t('toast.added', { n: added.length }) + (skipped ? t('toast.skipped', { n: skipped }) : ''));
    render();
    return added;
  }
  const fromFileList = files => [...files].map(f => ({ file: f, path: f.webkitRelativePath || f.name }));

  /** Files from a drop, walking into dropped folders. Entries must be taken during the event. */
  async function dropToImages(dt) {
    const entries = [...(dt.items || [])].filter(i => i.kind === 'file').map(i => (i.webkitGetAsEntry ? i.webkitGetAsEntry() : null)).filter(Boolean);
    if (!entries.length) return { items: fromFileList(dt.files || []), hasDir: false };
    const items = []; let hasDir = false;
    const fileOf = e => new Promise((ok, bad) => e.file(ok, bad));
    const readAll = async dir => { const r = dir.createReader(), all = []; for (;;) { const b = await new Promise((ok, bad) => r.readEntries(ok, bad)); if (!b.length) return all; all.push(...b); } };
    async function walk(entry, prefix) {
      if (entry.isFile) items.push({ file: await fileOf(entry), path: prefix + entry.name });
      else if (entry.isDirectory) { hasDir = true; for (const e of await readAll(entry)) await walk(e, prefix + entry.name + '/'); }
    }
    for (const e of entries) await walk(e, '');
    return { items, hasDir };
  }
  const hasFiles = e => e.dataTransfer && [...e.dataTransfer.types].includes('Files');

  /** Filter terms: "SG26OB00172, SG26OB00182; abc" -> any of them (comma, semicolon, space or new line) */
  const filterTerms = () => $('search').value.split(/[,;\s]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
  function visibleFolder() {
    const terms = filterTerms();
    return terms.length ? state.folder.filter(f => terms.some(q => f.name.toLowerCase().includes(q))) : state.folder;
  }

  /* ======================= Render ======================= */
  const pct = (v, total) => (v / total * 100) + '%';
  function updateApply() {
    const b = $('applyBtn');
    b.disabled = state.busy || !state.parsed || !state.assign.size;
    b.textContent = state.busy ? t(state.busyKey) : t('apply');
    $('pdfBtn').disabled = state.busy;
  }
  function render() { I18n.apply(); renderHeader(); renderBanner(); renderStage(); renderSlots(); renderFolder(); renderDevSlides(); updateApply(); }

  function renderHeader() {
    const s = slide();
    if (!s) { $('slideTitle').textContent = t(state.inOffice ? 'hdr.noSlide' : 'hdr.noFile'); $('slideSub').textContent = ''; return; }
    $('slideTitle').textContent = t('hdr.slide', { n: state.slideNumber });
    $('slideSub').textContent = s.pics.length ? t('hdr.sub', { c: s.pics.length, m: state.assign.size }) : t('hdr.noPics');
  }

  function renderStage() {
    const area = $('stageArea'), s = slide();
    if (!s) { area.innerHTML = `<div class="empty">${t(state.inOffice ? 'stage.selectSlide' : 'stage.pickFile')}</div>`; return; }
    const { W, H } = state.parsed;
    area.innerHTML = '';
    const wrap = document.createElement('div'); wrap.className = 'stage-wrap';
    const stage = document.createElement('div'); stage.className = 'stage'; stage.style.aspectRatio = `${W} / ${H}`;
    wrap.appendChild(stage); area.appendChild(wrap);
    const place = (el, b) => Object.assign(el.style, { left: pct(b.x, W), top: pct(b.y, H), width: pct(b.w, W), height: pct(b.h, H) });

    for (const sh of s.shapes) {
      const d = document.createElement('div'); d.className = 'shape' + (sh.emptyPic ? ' emptyph' : '');
      place(d, sh.box); d.textContent = sh.emptyPic ? t('stage.emptyPh') : sh.text.slice(0, 60);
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
      makeDropTarget(d, i);
      stage.appendChild(d);
    });
    if (s.shapes.some(x => x.emptyPic)) {
      const n = document.createElement('div'); n.className = 'muted'; n.style.cssText = 'font-size:11px;margin-top:6px';
      n.textContent = t('stage.emptyPhNote');
      area.appendChild(n);
    }
  }

  /** A box (on the slide or in the list) accepts an image from the grid, or image files from the computer */
  function makeDropTarget(el, picIndex) {
    el.ondragover = e => { e.preventDefault(); e.stopPropagation(); el.classList.add('dragover'); };
    el.ondragleave = () => el.classList.remove('dragover');
    el.ondrop = async e => {
      e.preventDefault(); e.stopPropagation(); el.classList.remove('dragover');
      const id = +e.dataTransfer.getData('text/x-img');
      if (id) return assign(id, picIndex);
      if (hasFiles(e)) {
        const { items } = await dropToImages(e.dataTransfer);
        const added = await addImages(items, false);
        if (added[0]) assign(added[0].id, picIndex);
      }
    };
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
        <div class="arrow">→</div>`;
      const target = document.createElement('div');
      target.className = 'target' + (img ? ' filled' : '');
      if (img) { target.innerHTML = `<img src="${img.url}">`; target.title = img.name; }
      else target.textContent = t('slot.drop');
      makeDropTarget(target, i);
      r.appendChild(target);
      const x = document.createElement('button'); x.className = 'x'; x.textContent = '✕'; x.title = t('slot.clear');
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
    $('clearBtn').hidden = !state.folder.length;
    area.innerHTML = '';
    const zone = document.createElement('div');
    zone.className = 'dropzone' + (state.folder.length ? ' small' : '');
    zone.textContent = t(state.folder.length ? 'drop.more' : 'drop.empty');
    zone.onclick = () => $('folderInput').click();
    if (!state.folder.length) { area.appendChild(zone); return; }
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
      d.ondragstart = e => { e.dataTransfer.setData('text/x-img', String(f.id)); e.dataTransfer.effectAllowed = 'copy'; };
      grid.appendChild(d);
    }
    area.appendChild(grid);
    area.appendChild(zone);
  }

  /* ======================= Wiring ======================= */
  for (const r of window.MapRules) { const o = document.createElement('option'); o.value = r.id; o.textContent = r.label; $('ruleSelect').appendChild(o); }
  try { const saved = localStorage.getItem(RULE_KEY); if (saved && window.MapRules.some(r => r.id === saved)) $('ruleSelect').value = saved; } catch { /* storage blocked */ }
  $('ruleSelect').onchange = e => { try { localStorage.setItem(RULE_KEY, e.target.value); } catch { /* storage blocked */ } };

  $('folderInput').onchange = e => { addImages(fromFileList(e.target.files), true); e.target.value = ''; };
  $('filesInput').onchange = e => { addImages(fromFileList(e.target.files), false); e.target.value = ''; };
  $('clearBtn').onclick = () => { for (const f of state.folder) URL.revokeObjectURL(f.url); state.folder = []; state.assign.clear(); $('search').value = ''; render(); };
  $('search').oninput = renderFolder;
  $('autoMap').onclick = autoMap;
  $('applyBtn').onclick = apply;
  $('pdfBtn').onclick = exportPdf;
  $('devPptx').onchange = e => { const f = e.target.files[0]; if (f) devLoad(f); e.target.value = ''; };
  $('devSlide').onchange = e => switchDevSlide(+e.target.value);
  $('refreshBtn').onclick = () => {
    if (!state.inOffice) return render();
    // alert/confirm are blocked inside Office add-ins, so ask with a banner
    if (state.assign.size) return banner('warn', 'banner.reloadWarn', [
      { key: 'btn.reload', fn: () => { state.assign.clear(); loadSelectedSlide(); } },
      { key: 'btn.cancel', fn: () => banner(null) },
    ]);
    loadSelectedSlide();
  };
  for (const [id, mode] of [['modeFill', 'fill'], ['modeFit', 'fit']]) $(id).onclick = () => {
    state.mode = mode; $('modeFill').classList.toggle('on', mode === 'fill'); $('modeFit').classList.toggle('on', mode === 'fit'); render();
  };
  function setLang(l) { I18n.setLang(l); $('langEn').classList.toggle('on', l === 'en'); $('langVi').classList.toggle('on', l === 'vi'); render(); }
  $('langEn').onclick = () => setLang('en');
  $('langVi').onclick = () => setLang('vi');
  setLang(I18n.lang);

  // Drop a folder (or images) anywhere on the image block: a folder replaces the list, loose images are added
  const fb = $('folderBlock');
  fb.ondragover = e => { if (hasFiles(e)) { e.preventDefault(); fb.querySelector('.dropzone')?.classList.add('over'); } };
  fb.ondragleave = e => { if (!fb.contains(e.relatedTarget)) fb.querySelector('.dropzone')?.classList.remove('over'); };
  fb.ondrop = async e => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    fb.querySelector('.dropzone')?.classList.remove('over');
    const { items, hasDir } = await dropToImages(e.dataTransfer);
    addImages(items, hasDir);
  };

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
      render();
      if (!Office.context.requirements.isSetSupported('PowerPointApi', '1.8')) return banner('error', 'banner.unsupported');
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
      loadSelectedSlide();
    });
  } else {
    startTestMode(); // office.js could not load (offline / plain browser)
  }

  window.__taskpane = { state, devLoad, addImages, assign, autoMap, apply, switchDevSlide, setLang, replaceSlide, undo, loadSlide, exportPdf };
})();

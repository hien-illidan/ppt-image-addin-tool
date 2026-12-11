/* Export the selected slides, one PDF per slide, named after the slide's Veeva number.

   Office.js cannot export a single slide as PDF, so:
     1. Office.context.document.getFileAsync(Pdf) gives the whole presentation as one PDF;
     2. pdf-lib (src/lib/pdf-lib.min.js, MIT) copies the page of each selected slide into its own PDF.
   PowerPoint may leave hidden slides out of the PDF. When the page count is lower than the slide
   count, the .pptx is read too, to learn which slides are hidden and match pages to slides.
*/
(function () {
  'use strict';
  const { openPackage, readRels, NS } = PptxCore;

  /* ---------------- pdf-lib, loaded on first use (500 KB) ---------------- */
  let libPromise = null;
  function loadPdfLib() {
    if (window.PDFLib) return Promise.resolve(window.PDFLib);
    if (!libPromise) libPromise = new Promise((resolve, reject) => {
      const s = document.createElement('script');
      const v = (document.querySelector('script[src*="pdf-export.js"]')?.src.match(/\?v=[\d.]+/) || [''])[0];
      s.src = 'lib/pdf-lib.min.js' + v;
      s.onload = () => resolve(window.PDFLib);
      s.onerror = () => { libPromise = null; reject(new Error('pdf-lib could not be loaded')); };
      document.head.appendChild(s);
    });
    return libPromise;
  }

  /* ---------------- the whole document from Office, in slices ---------------- */
  function getWholeFile(fileType) {
    return new Promise((resolve, reject) => {
      Office.context.document.getFileAsync(fileType, { sliceSize: 4194304 }, res => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(new Error(res.error && res.error.message));
        const file = res.value, parts = [];
        const done = err => file.closeAsync(() => (err ? reject(err) : resolve(concat(parts))));
        const next = i => {
          if (i >= file.sliceCount) return done();
          file.getSliceAsync(i, r => {
            if (r.status !== Office.AsyncResultStatus.Succeeded) return done(new Error(r.error && r.error.message));
            parts.push(toBytes(r.value.data));
            next(i + 1);
          });
        };
        next(0);
      });
    });
  }
  const toBytes = d => (d instanceof Uint8Array ? d : d instanceof ArrayBuffer ? new Uint8Array(d) : Uint8Array.from(d));
  function concat(parts) {
    const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
    let o = 0; for (const p of parts) { out.set(p, o); o += p.length; }
    return out;
  }

  /** Hidden flag of every slide, in deck order, read from the .pptx (<p:sld show="0">) */
  async function hiddenFlags(pptxBytes) {
    const pkg = openPackage(pptxBytes);
    const pres = await pkg.xml('ppt/presentation.xml');
    const rels = await readRels(pkg, 'ppt/presentation.xml');
    const flags = [];
    for (const s of pres.getElementsByTagNameNS(NS.p, 'sldId')) {
      const rel = rels.map[s.getAttributeNS(NS.r, 'id')];
      const doc = rel && rel.path ? await pkg.xml(rel.path) : null;
      flags.push(!!doc && doc.documentElement.getAttribute('show') === '0');
    }
    return flags;
  }

  /**
   * Page of the PDF for each slide index (null when the slide is not in the PDF).
   * `loadHidden` is only called when the counts differ.
   */
  async function pageMap(pageCount, slideCount, loadHidden) {
    if (pageCount === slideCount) return [...Array(slideCount).keys()];
    const hidden = await loadHidden();
    const visible = hidden.map((h, i) => (h ? -1 : i)).filter(i => i >= 0);
    if (hidden.length !== slideCount || visible.length !== pageCount) throw new Error(I18n.t('pdf.err.pages', { p: pageCount, s: slideCount }));
    return hidden.map((h, i) => (h ? null : visible.indexOf(i)));
  }

  /* ---------------- file names ---------------- */
  const cleanName = s => s.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, '-').replace(/\s+/g, ' ').trim().slice(0, 120);
  /**
   * items: [{number, codes: []}] in deck order -> "SG26OB00181.pdf".
   * Several codes on one slide are joined with "_"; a slide without a code is "Slide_12".
   * When a name is used by more than one slide, all of them are numbered: CODE_1.pdf, CODE_2.pdf, ...
   */
  function fileNames(items) {
    const bases = items.map(it => cleanName(it.codes.length ? it.codes.join('_') : 'Slide_' + it.number) || 'Slide_' + it.number);
    const total = {}, seen = {};
    for (const b of bases) total[b.toLowerCase()] = (total[b.toLowerCase()] || 0) + 1;
    return bases.map(b => {
      const k = b.toLowerCase();
      if (total[k] === 1) return b + '.pdf';
      seen[k] = (seen[k] || 0) + 1;
      return `${b}_${seen[k]}.pdf`;
    });
  }

  /** Open the whole-deck PDF once; extract() then copies single pages out of it */
  const openPdf = async bytes => (await loadPdfLib()).PDFDocument.load(bytes);
  async function extract(src, pageIndex) {
    const { PDFDocument } = await loadPdfLib();
    const doc = await PDFDocument.create();
    const [page] = await doc.copyPages(src, [pageIndex]);
    doc.addPage(page);
    return doc.save();
  }

  /* ---------------- saving ---------------- */
  /** Write files into a folder picked with showDirectoryPicker; returns the names that already existed */
  async function writeToFolder(dir, files) {
    const replaced = [];
    for (const f of files) {
      try { await dir.getFileHandle(f.name); replaced.push(f.name); } catch (e) { /* new file */ }
      const h = await dir.getFileHandle(f.name, { create: true });
      const w = await h.createWritable();
      await w.write(f.data);
      await w.close();
    }
    return replaced;
  }

  window.PdfExport = { loadPdfLib, getWholeFile, hiddenFlags, pageMap, fileNames, openPdf, extract, writeToFolder };
})();

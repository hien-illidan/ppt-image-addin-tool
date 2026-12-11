/* PptxCore: read a .pptx, list the pictures of each slide, and swap them for new images
   while keeping each picture's frame (position, size, rotation, group, z-order) untouched.
   No library needed: ZIP is read/written by hand, deflate uses the browser's (De)CompressionStream. */
(function () {
  'use strict';

  const NS = {
    p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
    ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
  };
  const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
  const REL_LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
  const REL_MASTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster';
  const SVG_BLIP_EXT = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp' };
  const PPT_OK_EXT = ['png', 'jpg', 'jpeg', 'gif', 'bmp'];

  /* ---------------- ZIP ---------------- */
  const CRC_TABLE = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  const streamBytes = (u8, t) => new Response(new Blob([u8]).stream().pipeThrough(t)).arrayBuffer().then(b => new Uint8Array(b));

  function readZip(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength), td = new TextDecoder();
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 22 - 65535); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('File không phải PPTX hợp lệ');
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const entries = [];
    for (let k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('ZIP bị lỗi');
      const method = dv.getUint16(p + 10, true), crc = dv.getUint32(p + 16, true), cs = dv.getUint32(p + 20, true), us = dv.getUint32(p + 24, true);
      const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
      const name = td.decode(u8.subarray(p + 46, p + 46 + nl));
      const start = lo + 30 + dv.getUint16(lo + 26, true) + dv.getUint16(lo + 28, true);
      entries.push({ name, method, crc, cs, us, raw: u8.subarray(start, start + cs) });
      p += 46 + nl + xl + cl;
    }
    return entries;
  }
  async function entryBytes(e) {
    if (e.method === 0) return e.raw;
    if (e.method === 8) return streamBytes(e.raw, new DecompressionStream('deflate-raw'));
    throw new Error('Kiểu nén không hỗ trợ: ' + e.method);
  }
  async function writeZip(list) {
    const te = new TextEncoder(), parts = [], central = [];
    let offset = 0;
    for (const it of list) {
      let raw = it.raw, method = it.method, crc = it.crc, us = it.us;
      if (it.data) {
        crc = crc32(it.data); us = it.data.length;
        if (it.compress) { raw = await streamBytes(it.data, new CompressionStream('deflate-raw')); method = 8; }
        else { raw = it.data; method = 0; }
      }
      const name = te.encode(it.name);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, method, true);
      lh.setUint16(10, 0, true); lh.setUint16(12, 0x21, true); lh.setUint32(14, crc, true); lh.setUint32(18, raw.length, true);
      lh.setUint32(22, us, true); lh.setUint16(26, name.length, true);
      parts.push(new Uint8Array(lh.buffer), name, raw);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true);
      ch.setUint16(10, method, true); ch.setUint16(14, 0x21, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, raw.length, true); ch.setUint32(24, us, true); ch.setUint16(28, name.length, true); ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + raw.length;
    }
    const cdSize = central.reduce((s, b) => s + b.length, 0);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(8, list.length, true); end.setUint16(10, list.length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    return new Blob([...parts, ...central, new Uint8Array(end.buffer)], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' });
  }

  /* ---------------- package helpers ---------------- */
  class Pkg {
    constructor(entries) { this.entries = entries; this.map = new Map(entries.map(e => [e.name, e])); this.cache = new Map(); }
    has(name) { return this.map.has(name); }
    async bytes(name) {
      if (!this.map.has(name)) return null;
      if (!this.cache.has(name)) this.cache.set(name, await entryBytes(this.map.get(name)));
      return this.cache.get(name);
    }
    async xml(name) { // always a fresh DOM, so building never touches what was parsed for display
      const b = await this.bytes(name);
      return b ? new DOMParser().parseFromString(new TextDecoder().decode(b), 'application/xml') : null;
    }
  }
  function resolvePath(fromPart, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = fromPart.split('/'); parts.pop();
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg); }
    return parts.join('/');
  }
  function relsPath(part) { const i = part.lastIndexOf('/'); return part.slice(0, i) + '/_rels/' + part.slice(i + 1) + '.rels'; }
  async function readRels(pkg, part) {
    const doc = await pkg.xml(relsPath(part)), map = {};
    if (doc) for (const r of doc.getElementsByTagNameNS(NS.rel, 'Relationship')) {
      const ext = r.getAttribute('TargetMode') === 'External';
      map[r.getAttribute('Id')] = { type: r.getAttribute('Type'), target: r.getAttribute('Target'), path: ext ? null : resolvePath(part, r.getAttribute('Target')) };
    }
    return { doc, map };
  }
  const kid = (el, ns, name) => { if (!el) return null; for (const c of el.children) if (c.namespaceURI === ns && c.localName === name) return c; return null; };
  const extOf = n => (String(n).split('.').pop() || '').toLowerCase();
  function readXfrm(spPr) {
    const x = kid(spPr, NS.a, 'xfrm'); if (!x) return null;
    const off = kid(x, NS.a, 'off'), ext = kid(x, NS.a, 'ext'); if (!off || !ext) return null;
    const chOff = kid(x, NS.a, 'chOff'), chExt = kid(x, NS.a, 'chExt');
    return {
      x: +off.getAttribute('x'), y: +off.getAttribute('y'), w: +ext.getAttribute('cx'), h: +ext.getAttribute('cy'),
      rot: +(x.getAttribute('rot') || 0),
      chOff: chOff ? { x: +chOff.getAttribute('x'), y: +chOff.getAttribute('y') } : null,
      chExt: chExt ? { w: +chExt.getAttribute('cx'), h: +chExt.getAttribute('cy') } : null,
    };
  }
  const ID_TF = { ox: 0, oy: 0, sx: 1, sy: 1, cx: 0, cy: 0 };
  const applyTf = (tf, b) => ({ x: tf.ox + (b.x - tf.cx) * tf.sx, y: tf.oy + (b.y - tf.cy) * tf.sy, w: b.w * tf.sx, h: b.h * tf.sy });
  const getPh = nvPr => { const ph = kid(nvPr, NS.p, 'ph'); return ph ? { type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx') } : null; };

  async function findPhBox(pkg, part, ph, depth = 0) {
    if (depth > 2) return null;
    const rels = await readRels(pkg, part);
    const next = Object.values(rels.map).find(r => r.type === (depth === 0 ? REL_LAYOUT : REL_MASTER));
    if (!next) return null;
    const doc = await pkg.xml(next.path);
    for (const el of doc.getElementsByTagNameNS(NS.p, 'nvPr')) {
      const p2 = getPh(el); if (!p2) continue;
      const match = (ph.idx != null && p2.idx === ph.idx) || (ph.idx == null && p2.type === ph.type) || (depth === 1 && p2.type === ph.type);
      if (!match) continue;
      const xf = readXfrm(kid(el.parentElement.parentElement, NS.p, 'spPr'));
      if (xf) return xf;
    }
    return findPhBox(pkg, next.path, ph, depth + 1);
  }

  /* ---------------- parse ---------------- */
  async function parsePptx(buf) {
    const pkg = new Pkg(readZip(buf));
    const pres = await pkg.xml('ppt/presentation.xml');
    if (!pres) throw new Error('Không tìm thấy ppt/presentation.xml');
    const sz = pres.getElementsByTagNameNS(NS.p, 'sldSz')[0];
    const W = sz ? +sz.getAttribute('cx') : 12192000, H = sz ? +sz.getAttribute('cy') : 6858000;
    const presRels = await readRels(pkg, 'ppt/presentation.xml');
    const slides = [];
    for (const [i, s] of [...pres.getElementsByTagNameNS(NS.p, 'sldId')].entries()) {
      const rel = presRels.map[s.getAttributeNS(NS.r, 'id')];
      if (rel && rel.path) slides.push(await parseSlide(pkg, rel.path, i));
    }
    return { pkg, W, H, slides };
  }

  async function parseSlide(pkg, path, index) {
    const doc = await pkg.xml(path), rels = await readRels(pkg, path);
    const allPics = [...doc.getElementsByTagNameNS(NS.p, 'pic')];
    const pics = [], shapes = [], pending = [];

    (function walk(container, tf) {
      for (const el of container.children) {
        if (el.localName === 'AlternateContent') { const ch = el.firstElementChild; if (ch) walk(ch, tf); continue; }
        if (el.namespaceURI !== NS.p) continue;
        if (el.localName === 'grpSp') {
          const g = readXfrm(kid(el, NS.p, 'grpSpPr'));
          let ntf = tf;
          if (g && g.chExt && g.chOff) {
            const abs = applyTf(tf, g);
            ntf = { ox: abs.x, oy: abs.y, sx: abs.w / (g.chExt.w || 1), sy: abs.h / (g.chExt.h || 1), cx: g.chOff.x, cy: g.chOff.y };
          }
          walk(el, ntf);
        } else if (el.localName === 'pic') {
          const nv = kid(el, NS.p, 'nvPicPr'), cNvPr = kid(nv, NS.p, 'cNvPr');
          const blip = kid(kid(el, NS.p, 'blipFill'), NS.a, 'blip');
          const rid = blip && blip.getAttributeNS(NS.r, 'embed');
          const xf = readXfrm(kid(el, NS.p, 'spPr'));
          const pic = {
            domIndex: allPics.indexOf(el), name: cNvPr ? cNvPr.getAttribute('name') : 'Picture',
            media: rid && rels.map[rid] ? rels.map[rid].path : null,
            box: xf ? applyTf(tf, xf) : null, rot: xf ? xf.rot : 0, ph: getPh(kid(nv, NS.p, 'nvPr')),
            linked: !!(blip && !rid),
          };
          if (!pic.box && pic.ph) pending.push(pic);
          pics.push(pic);
        } else if (el.localName === 'sp') {
          const xf = readXfrm(kid(el, NS.p, 'spPr'));
          const ph = getPh(kid(kid(el, NS.p, 'nvSpPr'), NS.p, 'nvPr'));
          const text = [...el.getElementsByTagNameNS(NS.a, 't')].map(t => t.textContent).join(' ').trim();
          shapes.push({ box: xf ? applyTf(tf, xf) : null, ph, text, emptyPic: !!(ph && ph.type === 'pic') });
        }
      }
    })(doc.getElementsByTagNameNS(NS.p, 'spTree')[0], ID_TF);

    for (const pic of pending) { const xf = await findPhBox(pkg, path, pic.ph); if (xf) pic.box = { x: xf.x, y: xf.y, w: xf.w, h: xf.h }; }
    for (const sh of shapes) if (!sh.box && sh.ph) { const xf = await findPhBox(pkg, path, sh.ph); if (xf) sh.box = { x: xf.x, y: xf.y, w: xf.w, h: xf.h }; }

    for (const pic of pics) {
      if (pic.media && pkg.has(pic.media)) {
        pic.ext = extOf(pic.media);
        if (MIME[pic.ext]) pic.url = URL.createObjectURL(new Blob([await pkg.bytes(pic.media)], { type: MIME[pic.ext] }));
      }
    }
    // Table text, row by row (used by auto-map rules, e.g. the "Veeva number" row)
    const cellText = tc => [...tc.getElementsByTagNameNS(NS.a, 'p')]
      .map(p => [...p.getElementsByTagNameNS(NS.a, 't')].map(t => t.textContent).join('')).join(' ').replace(/\s+/g, ' ').trim();
    const tables = [...doc.getElementsByTagNameNS(NS.a, 'tbl')].map(tbl =>
      [...tbl.getElementsByTagNameNS(NS.a, 'tr')].map(tr => [...tr.children].filter(c => c.localName === 'tc').map(cellText)));

    return { path, index, pics: pics.filter(p => p.box && !p.linked), shapes: shapes.filter(s => s.box), tables };
  }

  function revoke(parsed) { if (parsed) for (const s of parsed.slides) for (const p of s.pics) if (p.url) URL.revokeObjectURL(p.url); }

  /* ---------------- build ---------------- */
  // srcRect in 1/1000 %. fill = crop so the image covers the frame; fit = negative crop (padding) so it is fully visible.
  function srcRect(boxW, boxH, imgW, imgH, mode) {
    const boxR = boxW / boxH, imgR = imgW / imgH, r = { l: 0, t: 0, r: 0, b: 0 };
    if (!isFinite(boxR) || !isFinite(imgR) || Math.abs(boxR - imgR) < 1e-4) return r;
    let v;
    if (mode === 'fill') {
      if (imgR > boxR) { v = Math.round((1 - boxR / imgR) / 2 * 100000); r.l = r.r = v; }
      else { v = Math.round((1 - imgR / boxR) / 2 * 100000); r.t = r.b = v; }
    } else {
      if (imgR > boxR) { v = -Math.round((imgR / boxR - 1) / 2 * 100000); r.t = r.b = v; }
      else { v = -Math.round((boxR / imgR - 1) / 2 * 100000); r.l = r.r = v; }
    }
    return r;
  }

  // img: {id, file, url, w, h}. Returns bytes PowerPoint can open (webp/avif/... become PNG).
  async function imageForPpt(img) {
    const ext = extOf(img.file.name);
    if (PPT_OK_EXT.includes(ext)) return { bytes: new Uint8Array(await img.file.arrayBuffer()), ext: ext === 'jpeg' ? 'jpg' : ext };
    const el = new Image(); el.src = img.url; await el.decode();
    const c = document.createElement('canvas'); c.width = el.naturalWidth; c.height = el.naturalHeight;
    c.getContext('2d').drawImage(el, 0, 0);
    const blob = await new Promise(ok => c.toBlob(ok, 'image/png'));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), ext: 'png' };
  }

  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  // Browsers differ on keeping the original <?xml ?> line: always write exactly one
  const ser = doc => new TextEncoder().encode(XML_DECL + new XMLSerializer().serializeToString(doc).replace(/^\s*<\?xml[^>]*\?>\s*/, ''));

  /**
   * parsed: result of parsePptx
   * assignments: Map<slideIndex, Map<picIndex, img>>
   * mode: 'fill' | 'fit'
   */
  async function buildPptx(parsed, assignments, mode) {
    const { pkg } = parsed, out = new Map(), usedExt = new Set();
    const names = new Set(pkg.entries.map(e => e.name));
    const mediaFor = new Map();
    let n = 1;

    for (const [si, slide] of parsed.slides.entries()) {
      const forSlide = assignments.get(si);
      if (!forSlide || !forSlide.size) continue;
      const doc = await pkg.xml(slide.path);
      let relsDoc = (await readRels(pkg, slide.path)).doc;
      if (!relsDoc) relsDoc = new DOMParser().parseFromString(`<Relationships xmlns="${NS.rel}"/>`, 'application/xml');
      const relRoot = relsDoc.documentElement;
      const ids = new Set([...relRoot.getElementsByTagNameNS(NS.rel, 'Relationship')].map(r => r.getAttribute('Id')));
      const allPics = [...doc.getElementsByTagNameNS(NS.p, 'pic')];

      for (const [pi, img] of forSlide) {
        const pic = slide.pics[pi]; if (!pic) continue;
        let media = mediaFor.get(img.id);
        if (!media) {
          const { bytes, ext } = await imageForPpt(img);
          do { media = `ppt/media/image_replaced${n++}.${ext}`; } while (names.has(media));
          names.add(media); mediaFor.set(img.id, media); usedExt.add(ext);
          out.set(media, { data: bytes, compress: false });
        }
        let rid, i = 1; do { rid = 'rIdImg' + i++; } while (ids.has(rid)); ids.add(rid);
        const rel = relsDoc.createElementNS(NS.rel, 'Relationship');
        rel.setAttribute('Id', rid); rel.setAttribute('Type', REL_IMAGE);
        rel.setAttribute('Target', '../media/' + media.split('/').pop());
        relRoot.appendChild(rel);

        const el = allPics[pic.domIndex];
        const blipFill = kid(el, NS.p, 'blipFill'), blip = kid(blipFill, NS.a, 'blip');
        blip.setAttributeNS(NS.r, 'r:embed', rid);
        const extLst = kid(blip, NS.a, 'extLst'); // drop the SVG copy, otherwise PowerPoint keeps showing the old picture
        if (extLst) { for (const e of [...extLst.children]) if (e.getAttribute('uri') === SVG_BLIP_EXT) e.remove(); if (!extLst.children.length) extLst.remove(); }
        const old = kid(blipFill, NS.a, 'srcRect'); if (old) old.remove();
        const tile = kid(blipFill, NS.a, 'tile'); if (tile) tile.remove();
        const r = srcRect(pic.box.w, pic.box.h, img.w, img.h, mode);
        const sr = doc.createElementNS(NS.a, 'a:srcRect');
        for (const k of ['l', 't', 'r', 'b']) if (r[k]) sr.setAttribute(k, r[k]);
        blip.after(sr);
        if (!kid(blipFill, NS.a, 'stretch')) {
          const st = doc.createElementNS(NS.a, 'a:stretch'); st.appendChild(doc.createElementNS(NS.a, 'a:fillRect'));
          blipFill.appendChild(st);
        }
      }
      out.set(slide.path, { data: ser(doc), compress: true });
      out.set(relsPath(slide.path), { data: ser(relsDoc), compress: true });
    }

    const ct = await pkg.xml('[Content_Types].xml');
    const have = new Set([...ct.getElementsByTagNameNS(NS.ct, 'Default')].map(d => d.getAttribute('Extension').toLowerCase()));
    for (const ext of usedExt) if (!have.has(ext)) {
      const d = ct.createElementNS(NS.ct, 'Default'); d.setAttribute('Extension', ext); d.setAttribute('ContentType', MIME[ext]);
      ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
    }
    out.set('[Content_Types].xml', { data: ser(ct), compress: true });

    const list = [];
    for (const e of pkg.entries) list.push(out.has(e.name) ? { name: e.name, ...out.get(e.name) } : e);
    for (const [name, v] of out) if (!pkg.has(name)) list.push({ name, ...v });
    return writeZip(list);
  }

  /* ---------------- base64 ---------------- */
  function base64ToBytes(b64) {
    const bin = atob(b64), u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  }
  function blobToBase64(blob) {
    return new Promise((ok, bad) => { const fr = new FileReader(); fr.onload = () => ok(String(fr.result).split(',')[1]); fr.onerror = bad; fr.readAsDataURL(blob); });
  }

  /** Open a .pptx for reading parts (used by the PDF export to find hidden slides) */
  const openPackage = buf => new Pkg(readZip(buf));
  /** Pack files [{name, data: Uint8Array}] into a .zip Blob (stored, no compression: PDFs are already compressed) */
  const zipFiles = async files => new Blob([await writeZip(files.map(f => ({ name: f.name, data: f.data, compress: false })))], { type: 'application/zip' });

  window.PptxCore = { parsePptx, buildPptx, revoke, srcRect, base64ToBytes, blobToBase64, extOf, MIME, openPackage, readRels, zipFiles, NS };
})();

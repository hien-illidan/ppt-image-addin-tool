/* Auto-map rules. Each rule shows up in the "Auto-map rule" list of the task pane.

   To add a rule, push another object to window.MapRules:
     {
       id: 'myrule',            // unique, stored in settings
       label: 'My rule',        // text shown in the list
       run(ctx) { ... return { assign, filter, messages }; }
     }

   ctx = {
     slide:    { pics: [{ name, box: {x, y, w, h} }], tables: [[[cellText, ...], ...]] },
     images:   [{ id, name, w, h }],          // images loaded from the folder
     filter:   ['term', ...],                 // what the user typed in the filter box, split into terms
     assigned: Map(picIndex -> imageId),      // what the user already mapped (keep it)
     helpers:  MapRules.helpers,
   }
   return {
     assign:   Map(picIndex -> imageId),      // new mappings (only for boxes not in ctx.assigned)
     filter:   'text, text',                  // optional: put this in the search box (comma = OR)
     messages: [{ type: 'ok' | 'warn', key: 'i18n key', params: {...} }],
   } */
(function () {
  'use strict';

  /* ---------------- helpers shared by rules ---------------- */
  const SIZE_RE = /(?:^|[^0-9a-z])(\d{1,2})\s*x\s*(\d{1,2})(?=[^0-9a-z]|$)/i;
  const DUMMY_RE = /^\s*(picture|image|graphic|pic|photo|hình ảnh|hình|ảnh|content placeholder|picture placeholder)\s*\d*\s*$/i;

  /** "NYE_..._Carousel_9x16_Card2" -> "9x16" (null if the name has no size) */
  const sizeOf = name => { const m = SIZE_RE.exec(String(name)); return m ? `${+m[1]}x${+m[2]}` : null; };
  const ratioOfSize = size => { const [a, b] = size.split('x').map(Number); return a / b; };
  /** "Picture 10", "Graphic 3", "Image" ... = placeholder names PowerPoint gives by default */
  const isDummy = name => DUMMY_RE.test(String(name));
  const tokensOf = name => String(name).replace(/\.[a-z0-9]{2,4}$/i, '').toLowerCase().split(/[^a-z0-9]+/).filter(Boolean);
  /** two ratios are "the same shape" when within ~12% */
  const sameShape = (r1, r2) => Math.abs(Math.log(r1 / r2)) < 0.12;
  const imgRatio = img => { const s = sizeOf(img.name); return s ? ratioOfSize(s) : img.w / img.h; };
  const boxRatio = pic => { const s = sizeOf(pic.name); return s ? ratioOfSize(s) : pic.box.w / pic.box.h; };

  /** Values on the table row whose first cell matches `label` (e.g. /veeva/i), split into codes */
  function tableValues(slide, label) {
    const out = [];
    for (const table of slide.tables || []) for (const row of table) {
      if (!row.length || !label.test(row[0])) continue;
      for (const cell of row.slice(1)) for (const part of cell.split(/[\s,;/|]+/)) {
        if (/^(?=.*[a-z])(?=.*\d)[a-z0-9-]{6,}$/i.test(part) && !out.includes(part.toUpperCase())) out.push(part.toUpperCase());
      }
    }
    return out;
  }

  /** Best one-to-one pairing of boxes and images: highest score first, each image used once. */
  function pairUp(slots, images, scoreFn) {
    const pairs = [];
    for (const s of slots) for (const img of images) { const sc = scoreFn(s, img); if (sc != null) pairs.push([sc, s, img]); }
    pairs.sort((a, b) => b[0] - a[0]);
    const takenSlot = new Set(), takenImg = new Set(), result = new Map();
    for (const [, s, img] of pairs) {
      if (takenSlot.has(s.index) || takenImg.has(img.id)) continue;
      takenSlot.add(s.index); takenImg.add(img.id); result.set(s.index, img.id);
    }
    return result;
  }

  /** Boxes without a size in their name: give each the image closest to its shape, but only when
      that image is clearly closer than any other choice. Ambiguous boxes are left out.
      MAX_DIST 0.3 ≈ shapes within ~35% (a 6.0×4.2 cm box still takes a 16:9 image);
      MARGIN 0.15 = the runner-up must be at least that much further away. */
  function matchByShape(slots, images, dist, MAX_DIST = 0.3, MARGIN = 0.15) {
    const result = new Map(), taken = new Set();
    let todo = slots.slice();
    for (;;) {
      let pick = null;
      for (const s of todo) {
        const ranked = images.filter(img => !taken.has(img.id)).map(img => ({ img, d: dist(s, img) })).sort((a, b) => a.d - b.d);
        if (!ranked.length || ranked[0].d > MAX_DIST) continue;
        // images of the same size as the best one are a tie: we cannot tell which to use
        const rival = ranked.slice(1).find(r => r.img.id !== ranked[0].img.id);
        if (rival && rival.d - ranked[0].d < MARGIN) continue;
        // and no other open box may want the same image just as much
        const contest = todo.some(o => o !== s && Math.abs(dist(o, ranked[0].img) - ranked[0].d) < MARGIN);
        if (contest) continue;
        if (!pick || ranked[0].d < pick.d) pick = { s, img: ranked[0].img, d: ranked[0].d };
      }
      if (!pick) return result;
      result.set(pick.s.index, pick.img.id); taken.add(pick.img.id);
      todo = todo.filter(s => s !== pick.s);
    }
  }

  const helpers = { sizeOf, ratioOfSize, isDummy, tokensOf, sameShape, imgRatio, boxRatio, tableValues, pairUp, matchByShape };

  /* ---------------- Novo ----------------
     1. Read the Veeva number(s) from the table row "Veeva number (add to content)".
        No such row: use the codes typed in the filter box ("SG26OB00172, SG26OB00182").
     2. Keep the images whose file name contains one of those numbers.
     3. Boxes named with a size (…_1x1…, …_9x16_Card2) get the image with the same size;
        when several images share a size, the one sharing most name parts wins (e.g. Card2).
     4. A slide with a single box named "Picture N" gets the Veeva image closest to its shape.
     5. Two or more "Picture N" boxes: each gets the Veeva image closest to its shape when the
        choice is clear (see matchByShape); the rest are left for the user, list filtered by Veeva. */
  const novo = {
    id: 'novo',
    label: 'Novo',
    run({ slide, images, assigned, filter }) {
      const messages = [], assign = new Map();
      let veeva = tableValues(slide, /veeva/i);
      const fromTable = veeva.length > 0;
      // No Veeva row on the slide: use the codes the user typed in the filter box
      if (!fromTable) veeva = (filter || []).map(x => x.toUpperCase()).filter(x => /^(?=.*[A-Z])(?=.*\d)[A-Z0-9-]{6,}$/.test(x));
      if (!veeva.length) return { assign, messages: [{ type: 'warn', key: 'rule.noVeeva' }] };
      const v = veeva.join(', ');
      const shownFilter = fromTable ? v : undefined; // leave the user's own filter text alone
      const cands = images.filter(img => veeva.some(code => img.name.toUpperCase().includes(code)));
      if (!cands.length) return { assign, filter: shownFilter, messages: [{ type: 'warn', key: 'rule.noImages', params: { v } }] };

      const used = new Set(assigned.values());
      const free = cands.filter(img => !used.has(img.id));
      const slots = slide.pics.map((p, index) => ({ ...p, index })).filter(s => !assigned.has(s.index));
      const dummies = slots.filter(s => isDummy(s.name));
      const named = slots.filter(s => !isDummy(s.name));

      // Named boxes: same size first, then most shared name parts
      const byName = pairUp(named, free, (s, img) => {
        const ss = sizeOf(s.name), is = sizeOf(img.name);
        const fits = ss && is ? ss === is : sameShape(boxRatio(s), imgRatio(img));
        if (!fits) return null;
        const it = new Set(tokensOf(img.name));
        return tokensOf(s.name).filter(tk => it.has(tk)).length;
      });
      byName.forEach((id, i) => assign.set(i, id));

      const left = () => free.filter(img => ![...assign.values()].includes(img.id));
      const dist = (s, img) => Math.abs(Math.log(imgRatio(img) / boxRatio(s)));
      if (slide.pics.length === 1 && dummies.length === 1) {
        // Single "Picture N" box on the slide: closest shape among the Veeva images
        const best = left().sort((a, b) => dist(dummies[0], a) - dist(dummies[0], b))[0];
        if (best) assign.set(dummies[0].index, best.id);
      } else if (dummies.length) {
        // Several "Picture N" boxes: map by frame shape, only where the choice is clear
        const byShape = matchByShape(dummies, left(), dist);
        byShape.forEach((id, i) => assign.set(i, id));
        const shaped = dummies.filter(d => byShape.has(d.index));
        const manual = dummies.filter(d => !byShape.has(d.index));
        if (shaped.length) messages.push({ type: 'warn', key: 'rule.byShape', params: { names: shaped.map(d => d.name).join(', ') } });
        if (manual.length) messages.push({ type: 'warn', key: 'rule.dummy', params: { names: manual.map(d => d.name).join(', '), v } });
      }

      const missed = named.filter(s => !assign.has(s.index));
      if (missed.length) messages.push({ type: 'warn', key: 'rule.unmatched', params: { names: missed.map(s => s.name).join(', ') } });
      if (assign.size || !messages.length) messages.unshift({ type: assign.size ? 'ok' : 'warn', key: 'rule.mapped', params: { m: assign.size, t: slots.length, v } });
      return { assign, filter: shownFilter, messages };
    },
  };

  window.MapRules = [novo];
  window.MapRules.helpers = helpers;
})();

/* pptx-export-skill / extract.js  (Phase 1)
 * Reads a rendered HTML design and returns a layer JSON: frames -> layers.
 * Layer types: shape | text | image | svg.  Units: CSS px, relative to the frame.
 * Usage: PptxEngine.extract(document)  ->  { version, frames, fonts, warnings }
 */
(function (g) {
  'use strict';
  const INLINE = new Set(['SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'SMALL', 'MARK', 'SUP', 'SUB', 'A', 'BR']);
  const num = (v) => parseFloat(v) || 0;
  const r1 = (v) => Math.round(v * 100) / 100;

  function color(c) {
    const m = /rgba?\(([^)]+)\)/.exec(c || '');
    if (!m) return null;
    const p = m[1].split(/[ ,\/]+/).filter(Boolean).map(Number);
    const a = p.length > 3 ? p[3] : 1;
    if (a === 0) return null;
    return { hex: p.slice(0, 3).map((n) => Math.round(n).toString(16).padStart(2, '0')).join('').toUpperCase(), alpha: r1(a) };
  }

  function splitTop(s) {
    const out = []; let d = 0, cur = '';
    for (const ch of s) {
      if (ch === '(') d++;
      if (ch === ')') d--;
      if (ch === ',' && d === 0) { out.push(cur.trim()); cur = ''; } else cur += ch;
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }

  const DIRS = { 'to top': 0, 'to right': 90, 'to bottom': 180, 'to left': 270, 'to top right': 45, 'to right top': 45,
    'to bottom right': 135, 'to right bottom': 135, 'to bottom left': 225, 'to left bottom': 225, 'to top left': 315, 'to left top': 315 };

  function gradient(str, warn) {
    const m = /^(?:repeating-)?(linear|radial|conic)-gradient\((.*)\)$/s.exec(str.trim());
    if (!m) return null;
    const parts = splitTop(m[2]);
    let angle = 180, i = 0;
    if (m[1] !== 'linear') warn(m[1] + '-gradient is not supported; exported as linear');
    if (/^-?[\d.]+deg/.test(parts[0])) { angle = parseFloat(parts[0]); i = 1; }
    else if (DIRS[parts[0]] !== undefined) { angle = DIRS[parts[0]]; i = 1; }
    else if (!/^rgb/.test(parts[0])) i = 1;
    const stops = parts.slice(i).map((p) => {
      const c = /rgba?\([^)]*\)/.exec(p);
      const pos = /(-?[\d.]+)%/.exec(c ? p.replace(c[0], '') : p);
      return { ...(color(c && c[0]) || { hex: '000000', alpha: 0 }), pos: pos ? parseFloat(pos[1]) / 100 : null };
    });
    if (stops.length < 2) return null;
    if (stops[0].pos === null) stops[0].pos = 0;
    if (stops[stops.length - 1].pos === null) stops[stops.length - 1].pos = 1;
    for (let k = 1; k < stops.length - 1; k++) if (stops[k].pos === null) {
      let j = k; while (stops[j].pos === null) j++;
      const a = stops[k - 1].pos, b = stops[j].pos;
      for (let t = k; t < j; t++) stops[t].pos = a + ((b - a) * (t - k + 1)) / (j - k + 1);
    }
    return { type: 'gradient', angle: r1(angle), stops };
  }

  function shadows(str) {
    if (!str || str === 'none') return [];
    return splitTop(str).map((s) => {
      const c = color(s);
      const n = (s.replace(/rgba?\([^)]*\)/, '').match(/-?[\d.]+px/g) || []).map(parseFloat);
      return { x: n[0] || 0, y: n[1] || 0, blur: n[2] || 0, spread: n[3] || 0, hex: c ? c.hex : '000000', alpha: c ? c.alpha : 1, inset: /inset/.test(s) };
    });
  }

  const nameOf = (el) => el.getAttribute('data-layer') || el.id ||
    (typeof el.className === 'string' && el.className.trim().split(/\s+/)[0]) || el.tagName.toLowerCase();
  const groupsOf = (el) => { const o = []; for (let e = el.parentElement; e; e = e.parentElement) if (e.hasAttribute('data-group')) o.unshift(e.getAttribute('data-group')); return o; };
  const effOpacity = (el) => { let o = 1; for (let e = el; e && e.nodeType === 1; e = e.parentElement) o *= num(getComputedStyle(e).opacity || 1); return r1(o); };

  function radius(cs, w, h) {
    const f = (k) => {
      const v = cs['border' + k + 'Radius'].split(' ');
      const px = (s, d) => (s.endsWith('%') ? (parseFloat(s) / 100) * d : num(s));
      return Math.min(px(v[0], w), px(v[1] || v[0], h), Math.min(w, h) / 2);
    };
    const R = { tl: f('TopLeft'), tr: f('TopRight'), br: f('BottomRight'), bl: f('BottomLeft') };
    for (const k in R) R[k] = r1(R[k]);
    return R;
  }

  function extractFrame(frame, ctx) {
    const fname = frame.getAttribute('data-frame') || 'Slide';
    const fr = frame.getBoundingClientRect();
    const layers = []; let order = 0;
    const warn = (el, msg, level) => ctx.warnings.push({ level: level || 'warn', frame: fname, layer: nameOf(el), msg });
    const rel = (r) => ({ x: r1(r.left - fr.left), y: r1(r.top - fr.top), w: r1(r.width), h: r1(r.height) });
    const zKey = (el) => { const k = []; for (let e = el; e && e !== frame.parentElement; e = e.parentElement) { const c = getComputedStyle(e); k.unshift(c.position !== 'static' && c.zIndex !== 'auto' ? parseInt(c.zIndex) : 0); } return k; };
    const push = (el, layer) => { layer.name = nameOf(el); layer.group = groupsOf(el); layer.opacity = effOpacity(el); layer._z = zKey(el); layer._o = order++; layers.push(layer); return layer; };

    function rotation(el, cs) {
      if (cs.transform === 'none') return 0;
      const m = /^matrix\(([^)]+)\)$/.exec(cs.transform);
      if (!m) { warn(el, '3D transform ignored'); return 0; }
      const [a, b] = m[1].split(',').map(Number);
      if (Math.abs(Math.hypot(a, b) - 1) > 0.01) warn(el, 'scale/skew transform ignored; size may differ');
      return r1((Math.atan2(b, a) * 180) / Math.PI);
    }

    function paint(el, nameOverride) {
      const cs = getComputedStyle(el);
      const bgImg = cs.backgroundImage;
      let fill = null, bgUrl = null;
      if (/gradient\(/.test(bgImg)) fill = gradient(bgImg, (m) => warn(el, m));
      else if (/url\(/.test(bgImg)) bgUrl = /url\("?([^")]+)"?\)/.exec(bgImg)[1];
      if (!fill) { const c = color(cs.backgroundColor); if (c) fill = { type: 'solid', ...c }; }
      const bw = ['Top', 'Right', 'Bottom', 'Left'].map((s) => (cs['border' + s + 'Style'] === 'none' ? 0 : num(cs['border' + s + 'Width'])));
      const bc = color(cs.borderTopColor);
      let border = null;
      if (bw.some(Boolean) && bc) {
        if (bw.every((w) => w === bw[0])) border = { width: bw[0], ...bc, dash: cs.borderTopStyle };
        else warn(el, 'per-side borders are not supported; border skipped');
      }
      const sh = shadows(cs.boxShadow);
      if (sh.some((s) => s.inset)) warn(el, 'inset shadow ignored');
      const outer = sh.filter((s) => !s.inset);
      if (outer.length > 1) warn(el, 'only the first box-shadow is exported');
      if (cs.filter !== 'none' || cs.backdropFilter !== 'none') warn(el, 'filter/backdrop-filter ignored');
      if (cs.mixBlendMode !== 'normal') warn(el, 'mix-blend-mode ignored');
      if (cs.clipPath !== 'none') warn(el, 'clip-path ignored');
      if (!fill && !bgUrl && !border && !outer.length) return;
      const rot = rotation(el, cs);
      let rects = Array.from(el.getClientRects());
      if (rot && el.offsetWidth) {
        const b = el.getBoundingClientRect();
        rects = [{ left: b.left + b.width / 2 - el.offsetWidth / 2, top: b.top + b.height / 2 - el.offsetHeight / 2, width: el.offsetWidth, height: el.offsetHeight }];
      }
      for (const r of rects) {
        if (r.width < 0.5 || r.height < 0.5) continue;
        const R = radius(cs, r.width, r.height);
        if (fill || border || outer.length) {
          const l = push(el, { type: 'shape', rect: rel(r), radius: R, rotation: rot, fill, border, shadow: outer[0] || null });
          if (nameOverride) l.name = nameOverride;
        }
        if (bgUrl) push(el, { type: 'image', kind: 'background', src: bgUrl, rect: rel(r), radius: R });
      }
    }

    function runStyle(cs) {
      const fam = (cs.fontFamily.split(',')[0] || '').trim().replace(/^["']|["']$/g, '');
      ctx.fonts.add(fam);
      const c = color(cs.color) || { hex: '000000', alpha: 1 };
      return { font: fam, size: r1(num(cs.fontSize)), weight: parseInt(cs.fontWeight) || 400, italic: cs.fontStyle === 'italic',
        color: c.hex, alpha: c.alpha, spacing: r1(num(cs.letterSpacing)),
        underline: /underline/.test(cs.textDecorationLine), strike: /line-through/.test(cs.textDecorationLine) };
    }

    function text(el, cs) {
      if (cs.textShadow !== 'none') warn(el, 'text-shadow ignored');
      if (num(cs.webkitTextStrokeWidth) || /text/.test(cs.webkitBackgroundClip || cs.backgroundClip)) warn(el, 'text stroke / gradient text ignored');
      const lines = []; let cur = null;
      const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      for (let n; (n = tw.nextNode());) {
        const pcs = getComputedStyle(n.parentElement);
        if (pcs.display === 'none' || pcs.visibility === 'hidden') continue;
        const st = runStyle(pcs), key = JSON.stringify(st), rg = document.createRange();
        let i = 0;
        for (const raw of n.data) {
          const at = i; i += raw.length;
          rg.setStart(n, at); rg.setEnd(n, at + raw.length);
          const rs = rg.getClientRects(); if (!rs.length) continue;
          const r = rs[0], ws = /\s/.test(raw);
          if (ws && r.width === 0) continue;
          let ch = raw;
          if (pcs.textTransform === 'uppercase') ch = raw.toUpperCase();
          else if (pcs.textTransform === 'lowercase') ch = raw.toLowerCase();
          if (!cur || r.top - cur.top > Math.max(2, r.height * 0.6)) {
            if (ws) continue;
            cur = { top: r.top, l: r.left, t: r.top, r: r.right, b: r.bottom, runs: [] }; lines.push(cur);
          }
          if (!ws) { cur.l = Math.min(cur.l, r.left); cur.r = Math.max(cur.r, r.right); cur.t = Math.min(cur.t, r.top); cur.b = Math.max(cur.b, r.bottom); }
          const last = cur.runs[cur.runs.length - 1];
          if (last && last.key === key) last.text += ch; else cur.runs.push({ key, style: st, text: ch });
        }
      }
      const out = lines.map((L) => {
        const runs = L.runs.map((r) => ({ text: r.text, ...r.style }));
        if (runs.length) { runs[0].text = runs[0].text.replace(/^\s+/, ''); runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, ''); }
        return { rect: rel({ left: L.l, top: L.t, width: L.r - L.l, height: L.b - L.t }), runs: runs.filter((r) => r.text) };
      }).filter((L) => L.runs.length);
      if (!out.length) return;
      const x0 = Math.min(...out.map((L) => L.rect.x)), y0 = Math.min(...out.map((L) => L.rect.y));
      const x1 = Math.max(...out.map((L) => L.rect.x + L.rect.w)), y1 = Math.max(...out.map((L) => L.rect.y + L.rect.h));
      const f0 = out[0].runs[0], mc = document.createElement('canvas').getContext('2d');
      mc.font = `${f0.italic ? 'italic ' : ''}${f0.weight} ${f0.size}px "${f0.font}"`;
      const ascent = r1(mc.measureText('Hg').fontBoundingBoxAscent || f0.size * 0.8);
      const rtl = cs.direction === 'rtl';
      let align = cs.textAlign; if (align === 'start' || align === 'justify' || align === 'match-parent') align = rtl ? 'right' : 'left'; else if (align === 'end') align = rtl ? 'left' : 'right';
      const b = el.getBoundingClientRect();
      push(el, { type: 'text', rect: { x: r1(x0), y: r1(y0), w: r1(x1 - x0), h: r1(y1 - y0) },
        boxRect: rel({ left: b.left + num(cs.paddingLeft), top: b.top + num(cs.paddingTop), width: b.width - num(cs.paddingLeft) - num(cs.paddingRight), height: b.height - num(cs.paddingTop) - num(cs.paddingBottom) }),
        direction: cs.direction, align, ascent, lineHeightPx: out.length > 1 ? r1(out[1].rect.y - out[0].rect.y) : null, lines: out });
    }

    function image(el, cs) {
      const r = el.getBoundingClientRect();
      let src = el.currentSrc || el.src, embedded = /^data:/.test(src);
      if (!embedded) {
        try {
          const c = document.createElement('canvas'); c.width = el.naturalWidth; c.height = el.naturalHeight;
          c.getContext('2d').drawImage(el, 0, 0);
          src = /\.jpe?g/i.test(src) ? c.toDataURL('image/jpeg', 0.93) : c.toDataURL('image/png'); embedded = true;
        } catch (e) { warn(el, 'image could not be embedded (cross-origin); URL kept'); }
      }
      push(el, { type: 'image', kind: 'img', src, embedded, rect: rel(r), radius: radius(cs, r.width, r.height),
        objectFit: cs.objectFit, objectPosition: cs.objectPosition, natural: { w: el.naturalWidth, h: el.naturalHeight }, alt: el.getAttribute('alt') || '' });
    }

    function isTextHost(el) {
      if (!el.textContent.trim()) return false;
      const kids = Array.from(el.children);
      const direct = Array.from(el.childNodes).some((n) => n.nodeType === 3 && n.textContent.trim());
      const inlineOnly = kids.every((k) => INLINE.has(k.tagName) && getComputedStyle(k).display.startsWith('inline'));
      if (direct && !inlineOnly) warn(el, 'text mixed with block children: the direct text is skipped; wrap it in its own element');
      return inlineOnly;
    }

    function walk(el) {
      const cs = getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden' || num(cs.opacity) === 0) return;
      if (/^(SCRIPT|STYLE|LINK|META|HEAD|BR)$/.test(el.tagName)) return;
      for (const p of ['::before', '::after']) { const c = getComputedStyle(el, p).content; if (c !== 'none' && c !== 'normal') warn(el, p + ' content is ignored; use real elements'); }
      if (el.tagName === 'IMG') { paint(el); image(el, cs); return; }
      if (el.tagName.toLowerCase() === 'svg') {
        paint(el);
        push(el, { type: 'svg', rect: rel(el.getBoundingClientRect()), markup: new XMLSerializer().serializeToString(el) });
        warn(el, 'SVG is exported as an image in Phase 2', 'info'); return;
      }
      paint(el);
      if (isTextHost(el)) { el.querySelectorAll('*').forEach((c) => paint(c)); text(el, cs); return; }
      for (const c of el.children) walk(c);
    }

    const before = layers.length;
    paint(frame, 'Background');
    const bg = layers.slice(before);
    for (const c of frame.children) walk(c);
    layers.sort((a, b) => {
      for (let i = 0; i < Math.max(a._z.length, b._z.length); i++) { const d = (a._z[i] || 0) - (b._z[i] || 0); if (d) return d; }
      return a._o - b._o;
    });
    layers.forEach((l, i) => { l.id = i + 1; delete l._z; delete l._o; });
    return { name: fname, width: frame.offsetWidth, height: frame.offsetHeight, notes: frame.getAttribute('data-notes') || '', hasBackgroundLayer: bg.length > 0, layers };
  }

  g.PptxEngine = g.PptxEngine || {};
  g.PptxEngine.extract = function (root) {
    root = root || document;
    const ctx = { warnings: [], fonts: new Set() };
    const frames = Array.from(root.querySelectorAll('[data-frame]')).map((f) => extractFrame(f, ctx));
    if (!frames.length) ctx.warnings.push({ level: 'error', msg: 'No [data-frame] element found' });
    return { version: 1, dir: document.documentElement.dir || 'ltr', frames, fonts: Array.from(ctx.fonts), warnings: ctx.warnings };
  };
})(typeof window !== 'undefined' ? window : globalThis);

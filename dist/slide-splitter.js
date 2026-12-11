/* pptx-export-skill / splitter.js  (Phase 3a)
 * A flat slide image + a ROUGH spec written by an AI (boxes in Gemini's 0-1000 [ymin,xmin,ymax,xmax] format)
 * -> layer JSON refined against the real pixels (same format as extract.js, so export-pptx.js can consume it).
 * Splitter.build(spec, imgElement, { frameWidth }) -> Promise<layerJSON>
 * spec = { elements: [ {type:'text'|'shape'|'image', name, box, ...} ] }  (bottom -> top order)
 */
(function (g) {
  'use strict';
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const r2 = (v) => Math.round(v * 100) / 100;
  const toHex = (c) => c.map((v) => Math.round(v).toString(16).padStart(2, '0')).join('').toUpperCase();
  const cdist = (a, b) => Math.hypot(a[0] - b[0], a[1] - b[1], a[2] - b[2]);

  function loadPixels(img) {
    const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight;
    const x = c.getContext('2d', { willReadFrequently: true }); x.drawImage(img, 0, 0);
    return { w: c.width, h: c.height, d: x.getImageData(0, 0, c.width, c.height).data };
  }
  const at = (I, x, y) => { const i = (y * I.w + x) * 4; return [I.d[i], I.d[i + 1], I.d[i + 2]]; };
  const pbox = (I, b) => ({ x0: clamp(Math.round(b[1] / 1000 * I.w), 0, I.w - 1), y0: clamp(Math.round(b[0] / 1000 * I.h), 0, I.h - 1), x1: clamp(Math.round(b[3] / 1000 * I.w), 0, I.w - 1), y1: clamp(Math.round(b[2] / 1000 * I.h), 0, I.h - 1) });

  // dominant colour of a region (or of its outer ring)
  function modeColor(I, B, ring, skip) {
    const hist = new Map(), step = Math.max(1, Math.floor(Math.sqrt(((B.x1 - B.x0) * (B.y1 - B.y0)) / 40000)));
    const rw = ring ? Math.max(ring, step * 2) : 0;
    for (let y = B.y0; y <= B.y1; y += step) for (let x = B.x0; x <= B.x1; x += step) {
      if (skip && skip.some((q) => x >= q.x0 && x <= q.x1 && y >= q.y0 && y <= q.y1)) continue;
      if (rw && x > B.x0 + rw && x < B.x1 - rw && y > B.y0 + rw && y < B.y1 - rw) continue;
      const i = (y * I.w + x) * 4, r = I.d[i], gg = I.d[i + 1], b = I.d[i + 2], k = ((r >> 4) << 8) | ((gg >> 4) << 4) | (b >> 4);
      let e = hist.get(k); if (!e) { e = [0, 0, 0, 0]; hist.set(k, e); } e[0]++; e[1] += r; e[2] += gg; e[3] += b;
    }
    let best = null; for (const e of hist.values()) if (!best || e[0] > best[0]) best = e;
    return [best[1] / best[0], best[2] / best[0], best[3] / best[0]];
  }

  function flood(I, sx, sy, col, tol, L) {
    const vis = new Uint8Array(I.w * I.h), q = [sx, sy]; vis[sy * I.w + sx] = 1;
    let mnx = sx, mxx = sx, mny = sy, mxy = sy, cnt = 0;
    for (let qi = 0; qi < q.length; qi += 2) {
      const x = q[qi], y = q[qi + 1]; cnt++;
      if (x < mnx) mnx = x; if (x > mxx) mxx = x; if (y < mny) mny = y; if (y > mxy) mxy = y;
      for (const [nx, ny] of [[x + 1, y], [x - 1, y], [x, y + 1], [x, y - 1]]) {
        if (nx < L.x0 || nx > L.x1 || ny < L.y0 || ny > L.y1) continue;
        const k = ny * I.w + nx; if (vis[k]) continue; vis[k] = 1;
        if (cdist(at(I, nx, ny), col) <= tol) q.push(nx, ny);
      }
    }
    return { x0: mnx, y0: mny, x1: mxx, y1: mxy, count: cnt };
  }

  const mctx = document.createElement('canvas').getContext('2d');
  function metrics(text, family, weight, rtl) {
    mctx.font = `${weight} 100px "${family}", sans-serif`; mctx.direction = rtl ? 'rtl' : 'ltr'; mctx.textAlign = 'left'; mctx.textBaseline = 'alphabetic';
    const m = mctx.measureText(text);
    return { abl: m.actualBoundingBoxLeft, abr: m.actualBoundingBoxRight, aa: m.actualBoundingBoxAscent, ad: m.actualBoundingBoxDescent, adv: m.width, fa: m.fontBoundingBoxAscent, fd: m.fontBoundingBoxDescent };
  }

  // ---------- text: measure the real ink, then fit font size / weight by synthesis ----------
  function analyzeText(I, t, S, warn, inkMask) {
    const B = pbox(I, t.box), padY = Math.max(5, Math.round((B.y1 - B.y0) * 0.08)), padX = Math.max(5, Math.round((B.x1 - B.x0) * 0.03));
    const P = { x0: clamp(B.x0 - padX, 0, I.w - 1), y0: clamp(B.y0 - padY, 0, I.h - 1), x1: clamp(B.x1 + padX, 0, I.w - 1), y1: clamp(B.y1 + padY, 0, I.h - 1) };
    const w = P.x1 - P.x0 + 1, h = P.y1 - P.y0 + 1, bg = modeColor(I, P, 5), dd = new Float32Array(w * h), hist = new Uint32Array(450);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { const v = cdist(at(I, P.x0 + x, P.y0 + y), bg); dd[y * w + x] = v; hist[Math.min(449, v | 0)]++; }
    let acc = 0, thr = 449; for (let k = 449; k >= 0; k--) { acc += hist[k]; if (acc >= w * h * 0.005) { thr = k; break; } }
    if (thr < 40) { warn(t, 'text has too little contrast; skipped'); return null; }
    let sr = 0, sg = 0, sb = 0, n = 0;
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (dd[y * w + x] >= thr) { const c = at(I, P.x0 + x, P.y0 + y); sr += c[0]; sg += c[1]; sb += c[2]; n++; }
    const tc = [sr / n, sg / n, sb / n], ink = new Uint8Array(w * h), rows = new Int32Array(h);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
      const v = dd[y * w + x]; if (v > 35 && cdist(at(I, P.x0 + x, P.y0 + y), tc) < v) { ink[y * w + x] = 1; rows[y]++; inkMask[(P.y0 + y) * I.w + P.x0 + x] = 1; }
    }
    const texts = t.text.split('\n'); let runs = [], s = -1;
    for (let y = 0; y <= h; y++) { const on = y < h && rows[y] >= 2; if (on && s < 0) s = y; if (!on && s >= 0) { runs.push([s, y - 1]); s = -1; } }
    while (runs.length > texts.length) { let bi = 0, bg2 = 1e9; for (let i = 0; i < runs.length - 1; i++) { const gp = runs[i + 1][0] - runs[i][1]; if (gp < bg2) { bg2 = gp; bi = i; } } runs.splice(bi, 2, [runs[bi][0], runs[bi + 1][1]]); }
    if (runs.length < texts.length) { warn(t, `found ${runs.length} text lines, spec has ${texts.length}`); texts.length = runs.length; }
    if (!runs.length) return null;
    const lines = runs.map(([a, b], i) => {
      let x0 = w, x1 = -1; for (let y = a; y <= b; y++) for (let x = 0; x < w; x++) if (ink[y * w + x]) { if (x < x0) x0 = x; if (x > x1) x1 = x; }
      return { text: texts[i], lx0: P.x0 + x0, lx1: P.x0 + x1, ly0: P.y0 + a, ly1: P.y0 + b };
    });
    const rtl = t.dir === 'rtl', fam = t.font || 'Poppins', guess = t.weight || 400;
    let best = null;
    for (const wt of t.forceWeight ? [t.forceWeight] : [guess - 100, guess, guess + 100].filter((v) => v >= 300 && v <= 800)) {
      let err = 0, tw = 0, sW = 0, sH = 0;
      for (const L of lines) {
        const m = metrics(L.text, fam, wt, rtl), iw = L.lx1 - L.lx0 + 1, ih = L.ly1 - L.ly0 + 1, a = iw / (m.abl + m.abr) * 100, b = ih / (m.aa + m.ad) * 100;
        err += Math.abs(a - b) / a * iw; tw += iw; sW += a * iw; sH += b * iw;
      }
      err = err / tw + 0.03 * Math.abs(wt - guess) / 100;
      if (!best || err < best.err) best = { wt, err, sW: sW / tw, sH: sH / tw };
    }
    let size = best.sW, spacing = 0, big = lines.reduce((a, L) => (L.lx1 - L.lx0 > a.lx1 - a.lx0 ? L : a), lines[0]);
    if (!/[\u0590-\u08FF]/.test(t.text) && Math.abs(best.sH - best.sW) / best.sW > 0.07 && (big.ly1 - big.ly0) >= 18) {
      size = best.sH; const m = metrics(big.text, fam, best.wt, rtl);
      spacing = (big.lx1 - big.lx0 + 1 - (m.abl + m.abr) * size / 100) / Math.max(1, [...big.text].length - 1);
    }
    if (spacing < 0) { size = best.sW; spacing = 0; }
    if (t.forceSize) { size = t.forceSize / S; spacing = 0; }
    const sc = size / 100, geo = lines.map((L) => {
      const m = metrics(L.text, fam, best.wt, rtl), b1 = L.ly0 + m.aa * sc, b2 = L.ly1 - m.ad * sc, base = (b1 + b2) / 2;
      return { text: L.text, base, x: L.lx0 + m.abl * sc, adv: m.adv * sc + spacing * ([...L.text].length), fa: m.fa * sc, fd: m.fd * sc, l: L.lx0, r: L.lx1 };
    });
    let align = t.align || (rtl ? 'right' : 'left');
    if (geo.length > 1) {
      const sp = (arr) => Math.max(...arr) - Math.min(...arr);
      const cand = { left: sp(geo.map((q) => q.l)), right: sp(geo.map((q) => q.r)), center: sp(geo.map((q) => (q.l + q.r) / 2)) };
      align = Object.keys(cand).sort((a, b) => cand[a] - cand[b])[0];
    }
    const bk = new Map(); let mx = 0; for (let k = 0; k < w * h; k++) if (ink[k] && dd[k] > mx) mx = dd[k];
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (ink[y * w + x] && dd[y * w + x] >= 0.6 * mx) { const c = at(I, P.x0 + x, P.y0 + y), key = (c[0] >> 3) * 1024 + (c[1] >> 3) * 32 + (c[2] >> 3); let e = bk.get(key); if (!e) { e = [0, 0, 0, 0]; bk.set(key, e); } e[0]++; e[1] += c[0]; e[2] += c[1]; e[3] += c[2]; }
    let bb = null; for (const e of bk.values()) if (!bb || e[0] > bb[0]) bb = e;
    const col = t.forceColor ? String(t.forceColor).replace('#', '').toUpperCase() : bb ? toHex([bb[1] / bb[0], bb[2] / bb[0], bb[3] / bb[0]]) : toHex(tc), run = (L) => ({ text: L.text, font: fam, size: r2(size * S), weight: best.wt, italic: false, color: col, alpha: 1, spacing: r2(spacing * S), underline: false, strike: false });
    const out = geo.map((q) => ({ rect: { x: r2(q.x * S), y: r2((q.base - q.fa) * S), w: r2(q.adv * S), h: r2((q.fa + q.fd) * S) }, runs: [run(q)] }));
    const x0 = Math.min(...out.map((o) => o.rect.x)), y0 = Math.min(...out.map((o) => o.rect.y)), x1 = Math.max(...out.map((o) => o.rect.x + o.rect.w)), y1 = Math.max(...out.map((o) => o.rect.y + o.rect.h));
    const rect = { x: r2(x0), y: r2(y0), w: r2(x1 - x0), h: r2(y1 - y0) };
    return { debug: { name: t.name, weight: best.wt, sizePx: r2(size * S), spacing: r2(spacing * S), color: col, align, lines: lines.length },
      layer: { type: 'text', rect, boxRect: rect, direction: rtl ? 'rtl' : 'ltr', align, ascent: r2(geo[0].fa * S), lineHeightPx: geo.length > 1 ? r2((geo[1].base - geo[0].base) * S) : null, lines: out } };
  }

  // ---------- shapes: dominant colour, snapped box, corner radius ----------
  function analyzeShape(I, sh, S, mask, warn, above) {
    let B = pbox(I, sh.box); const fill = modeColor(I, B, 0, above), tol = 10;
    const cx = (B.x0 + B.x1) >> 1, cy = (B.y0 + B.y1) >> 1; let seed = null, bd = 1e9;
    const st = Math.max(1, Math.floor(Math.min(B.x1 - B.x0, B.y1 - B.y0) / 40));
    for (let y = B.y0; y <= B.y1; y += st) for (let x = B.x0; x <= B.x1; x += st) if (cdist(at(I, x, y), fill) <= tol && !above.some((q) => x >= q.x0 && x <= q.x1 && y >= q.y0 && y <= q.y1)) { const d = Math.hypot(x - cx, y - cy); if (d < bd) { bd = d; seed = [x, y]; } }
    const bw = B.x1 - B.x0, bh = B.y1 - B.y0;
    if (seed) {
      const L = { x0: clamp(B.x0 - Math.round(bw * 0.05), 0, I.w - 1), y0: clamp(B.y0 - Math.round(bh * 0.1), 0, I.h - 1), x1: clamp(B.x1 + Math.round(bw * 0.05), 0, I.w - 1), y1: clamp(B.y1 + Math.round(bh * 0.1), 0, I.h - 1) };
      const f = flood(I, seed[0], seed[1], fill, tol, L);
      if (f.count > 0.35 * bw * bh) B = { x0: f.x0, y0: f.y0, x1: f.x1, y1: f.y1 };
    }
    const w = B.x1 - B.x0 + 1, h = B.y1 - B.y0 + 1, half = Math.min(w, h) / 2;
    let rad = 0;
    if (sh.shape === 'ellipse') rad = half;
    else if (sh.shape === 'roundRect') {
      const ds = [];
      for (const [sx, sy, dx, dy] of [[B.x0, B.y0, 1, 1], [B.x1, B.y0, -1, 1], [B.x0, B.y1, 1, -1], [B.x1, B.y1, -1, -1]]) {
        for (let k = 0; k < half; k++) if (cdist(at(I, sx + dx * k, sy + dy * k), fill) <= 6 && cdist(at(I, sx + dx * (k + 1), sy + dy * (k + 1)), fill) <= 6) { if (k < half * 0.9) ds.push(k); break; }
      }
      ds.sort((a, b) => a - b); rad = ds.length ? Math.min(half, ds[ds.length >> 1] * 3.414) : half * 0.4;
    }
    const m = (sh.shadow ? 26 : 3);
    for (let y = Math.max(0, B.y0 - m); y <= Math.min(I.h - 1, B.y1 + m); y++) for (let x = Math.max(0, B.x0 - m); x <= Math.min(I.w - 1, B.x1 + m); x++) mask[y * I.w + x] = 1;
    const R = r2(rad * S);
    return { debug: { name: sh.name, fill: toHex(fill), box: B, radius: R },
      layer: { type: 'shape', rect: { x: r2(B.x0 * S), y: r2(B.y0 * S), w: r2(w * S), h: r2(h * S) }, radius: { tl: R, tr: R, br: R, bl: R }, rotation: 0,
        fill: { type: 'solid', hex: toHex(fill), alpha: 1 }, border: sh.border ? { width: 1, hex: String(sh.border).replace('#', '').toUpperCase(), alpha: 1, dash: 'solid' } : null,
        shadow: sh.shadow ? { x: 0, y: 6, blur: 20, spread: 0, hex: '23304A', alpha: 0.1, inset: false } : null } };
  }

  // ---------- pictures: crop (optionally with background removed by edge flood-fill) ----------
  function analyzeImage(I, el, S, mask) {
    let B = pbox(I, el.box); const pad = Math.round(Math.min(B.x1 - B.x0, B.y1 - B.y0) * (el.cutout ? 0.02 : 0));
    B = { x0: clamp(B.x0 - pad, 0, I.w - 1), y0: clamp(B.y0 - pad, 0, I.h - 1), x1: clamp(B.x1 + pad, 0, I.w - 1), y1: clamp(B.y1 + pad, 0, I.h - 1) };
    const w = B.x1 - B.x0 + 1, h = B.y1 - B.y0 + 1, c = document.createElement('canvas'); c.width = w; c.height = h;
    const cx = c.getContext('2d'), id = cx.createImageData(w, h), alpha = new Float32Array(w * h).fill(1);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) { const i = ((B.y0 + y) * I.w + B.x0 + x) * 4, o = (y * w + x) * 4; id.data[o] = I.d[i]; id.data[o + 1] = I.d[i + 1]; id.data[o + 2] = I.d[i + 2]; id.data[o + 3] = 255; }
    if (el.cutout) {
      const bg = modeColor(I, B, 5), lo = 6, hi = 30, vis = new Uint8Array(w * h), q = [];
      const dist = (x, y) => cdist(at(I, B.x0 + x, B.y0 + y), bg);
      const push = (x, y) => { const k = y * w + x; if (!vis[k] && dist(x, y) <= hi) { vis[k] = 1; q.push(x, y); } };
      for (let x = 0; x < w; x++) { push(x, 0); push(x, h - 1); } for (let y = 0; y < h; y++) { push(0, y); push(w - 1, y); }
      for (let qi = 0; qi < q.length; qi += 2) { const x = q[qi], y = q[qi + 1]; alpha[y * w + x] = clamp((dist(x, y) - lo) / (hi - lo), 0, 1); if (x + 1 < w) push(x + 1, y); if (x > 0) push(x - 1, y); if (y + 1 < h) push(x, y + 1); if (y > 0) push(x, y - 1); }
      for (let k = 0; k < w * h; k++) id.data[k * 4 + 3] = Math.round(alpha[k] * 255);
    }
    cx.putImageData(id, 0, 0);
    for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (alpha[y * w + x] > 0.5) mask[(B.y0 + y) * I.w + B.x0 + x] = 1;
    const rad = el.round ? Math.min(w, h) / 2 * S : 0;
    return { debug: { name: el.name, box: B, cutout: !!el.cutout },
      layer: { type: 'image', kind: 'img', src: c.toDataURL('image/png'), embedded: true, rect: { x: r2(B.x0 * S), y: r2(B.y0 * S), w: r2(w * S), h: r2(h * S) }, radius: { tl: rad, tr: rad, br: rad, bl: rad }, objectFit: 'fill', natural: { w, h }, alt: el.name } };
  }

  function dilate(m, w, h, r) {
    const t = new Uint8Array(m.length), o = new Uint8Array(m.length);
    for (let y = 0; y < h; y++) { let last = -1e9; for (let x = 0; x < w; x++) { if (m[y * w + x]) last = x; if (x - last <= r) t[y * w + x] = 1; } last = 1e9; for (let x = w - 1; x >= 0; x--) { if (m[y * w + x]) last = x; if (last - x <= r) t[y * w + x] = 1; } }
    for (let x = 0; x < w; x++) { let last = -1e9; for (let y = 0; y < h; y++) { if (t[y * w + x]) last = y; if (y - last <= r) o[y * w + x] = 1; } last = 1e9; for (let y = h - 1; y >= 0; y--) { if (t[y * w + x]) last = y; if (last - y <= r) o[y * w + x] = 1; } }
    return o;
  }

  // fill masked pixels by interpolating along rows and columns (good for flat / smooth backgrounds)
  function inpaint(I, mask) {
    const { w, h, d } = I, out = new Uint8ClampedArray(d), H = new Float32Array(w * h * 3), V = new Float32Array(w * h * 3);
    const lerp = (get, L, R, p, c) => { const a = L >= 0 ? get(L, c) : null, b = R >= 0 ? get(R, c) : null; return a !== null && b !== null ? a + ((b - a) * (p - L)) / (R - L) : a !== null ? a : b !== null ? b : 128; };
    for (let y = 0; y < h; y++) { let x = 0; while (x < w) { if (!mask[y * w + x]) { x++; continue; } const s = x; while (x < w && mask[y * w + x]) x++; const L = s - 1, R = x < w ? x : -1;
      for (let xx = s; xx < x; xx++) for (let c = 0; c < 3; c++) H[(y * w + xx) * 3 + c] = lerp((p, cc) => d[(y * w + p) * 4 + cc], L, R, xx, c); } }
    for (let x = 0; x < w; x++) { let y = 0; while (y < h) { if (!mask[y * w + x]) { y++; continue; } const s = y; while (y < h && mask[y * w + x]) y++; const L = s - 1, R = y < h ? y : -1;
      for (let yy = s; yy < y; yy++) for (let c = 0; c < 3; c++) V[(yy * w + x) * 3 + c] = lerp((p, cc) => d[(p * w + x) * 4 + cc], L, R, yy, c); } }
    for (let k = 0; k < w * h; k++) if (mask[k]) for (let c = 0; c < 3; c++) out[k * 4 + c] = (H[k * 3 + c] + V[k * 3 + c]) / 2;
    return out;
  }

  async function build(spec, img, opts) {
    opts = opts || {};
    const I = loadPixels(img), FW = opts.frameWidth || 1280, S = FW / I.w, FH = Math.round(I.h * S);
    const warnings = [], debug = [], fonts = new Set(), mask = new Uint8Array(I.w * I.h), inkMask = new Uint8Array(I.w * I.h);
    const warn = (el, msg) => warnings.push({ layer: el.name, msg });
    for (const el of spec.elements) if (el.type === 'text') { const f = el.font || 'Poppins'; fonts.add(f); await Promise.all([300, 400, 500, 600, 700, 800].map((w) => document.fonts.load(`${w} 40px "${f}"`, el.text))); }
    const layers = [];
    for (const el of spec.elements) {
      let r = null;
      if (el.type === 'text') r = analyzeText(I, el, S, warn, inkMask);
      else if (el.type === 'shape') r = analyzeShape(I, el, S, mask, warn, spec.elements.slice(spec.elements.indexOf(el) + 1).filter((q) => q.type === 'shape').map((q) => pbox(I, q.box)));
      else if (el.type === 'image') r = analyzeImage(I, el, S, mask);
      if (!r) continue;
      r.layer.name = el.name; r.layer.group = el.group ? [el.group] : []; r.layer.opacity = 1; debug.push(r.debug); layers.push(r.layer);
    }
    const full = dilate(mask, I.w, I.h, 2), ink = dilate(inkMask, I.w, I.h, 3);
    for (let k = 0; k < full.length; k++) if (ink[k]) full[k] = 1;
    const filled = inpaint(I, full), c = document.createElement('canvas'); c.width = I.w; c.height = I.h;
    c.getContext('2d').putImageData(new ImageData(filled, I.w, I.h), 0, 0);
    layers.unshift({ type: 'image', kind: 'img', src: c.toDataURL('image/jpeg', 0.92), embedded: true, rect: { x: 0, y: 0, w: FW, h: FH }, radius: { tl: 0, tr: 0, br: 0, bl: 0 }, objectFit: 'fill', natural: { w: I.w, h: I.h }, alt: 'Background plate', name: 'Background plate', group: [], opacity: 1 });
    layers.forEach((l, i) => (l.id = i + 1));
    return { version: 1, dir: 'ltr', frames: [{ name: spec.name || 'Slide 1', width: FW, height: FH, notes: spec.notes || '', layers }], fonts: [...fonts], warnings, debug };
  }

  g.Splitter = { build, version: '0.1' };
})(typeof window !== 'undefined' ? window : globalThis);
/* pptx-export-skill / export-pptx.js  (Phase 2)
 * Layer JSON (from extract.js or from the image-splitter) -> editable PPTX.
 * exportPptx(data, { PptxGenJS, rasterizeSvg?, textDy? }) -> { pres, warnings }
 */
(function (g) {
  'use strict';
  const PT = 0.75;                       // 1 CSS px = 0.75 pt
  const inch = (px) => px / 96;
  const WEIGHT_NAMES = { 100: 'Thin', 200: 'ExtraLight', 300: 'Light', 500: 'Medium', 600: 'SemiBold', 800: 'ExtraBold', 900: 'Black' };
  const STATIC_WEIGHT_FAMILIES = ['Poppins', 'Inter', 'Montserrat', 'Cairo', 'Tajawal', 'Almarai', 'Roboto', 'Noto Sans Arabic', 'IBM Plex Sans Arabic'];
  const DASH = { dashed: 'dash', dotted: 'sysDot' };
  const lname = (l) => [...(l.group || []), l.name].join(' / ');
  const transp = (alpha, op) => Math.round((1 - alpha * op) * 100);

  async function exportPptx(data, opts) {
    opts = opts || {};
    const pres = new opts.PptxGenJS();
    const warnings = [];
    const warn = (l, m) => warnings.push({ layer: l ? lname(l) : '-', msg: m });
    const textDy = opts.textDy || 0;
    const F = data.frames[0];
    pres.defineLayout({ name: 'FRAME', width: inch(F.width), height: inch(F.height) });
    pres.layout = 'FRAME';
    const SHAPE = pres.ShapeType;

    for (const frame of data.frames) {
      if (frame.width !== F.width || frame.height !== F.height) warnings.push({ layer: frame.name, msg: 'frame size differs from the first frame; PowerPoint decks have one slide size' });
      const slide = pres.addSlide();
      if (frame.notes) slide.addNotes(frame.notes);

      for (const l of frame.layers) {
        const r = l.rect, box = { x: inch(r.x), y: inch(r.y), w: inch(r.w), h: inch(r.h) }, objectName = lname(l);

        if (l.type === 'shape') {
          if (l.name === 'Background' && l.fill && l.fill.type === 'solid' && r.w >= frame.width - 1 && r.h >= frame.height - 1) {
            slide.background = { color: l.fill.hex, transparency: transp(l.fill.alpha, l.opacity) }; continue;
          }
          const R = l.radius, half = Math.min(r.w, r.h) / 2;
          const uniform = R.tl === R.tr && R.tr === R.br && R.br === R.bl;
          let type = SHAPE.rect; const o = { ...box, objectName };
          if (uniform && R.tl >= half - 0.5 && Math.abs(r.w - r.h) < 1) type = SHAPE.ellipse;
          else if (R.tl + R.tr + R.br + R.bl > 1) {
            if (!uniform) warn(l, 'different corner radii: average radius used (custom geometry planned for Phase 3)');
            type = SHAPE.roundRect; o.rectRadius = inch((R.tl + R.tr + R.br + R.bl) / 4);
          }
          if (l.fill && l.fill.type === 'gradient') {
            const s0 = l.fill.stops[0]; warn(l, 'gradient exported as its first color (gradient post-processing planned for Phase 3)');
            o.fill = { color: s0.hex, transparency: transp(s0.alpha, l.opacity) };
          } else if (l.fill) o.fill = { color: l.fill.hex, transparency: transp(l.fill.alpha, l.opacity) };
          else o.fill = { color: 'FFFFFF', transparency: 100 };
          o.line = l.border ? { color: l.border.hex, width: l.border.width * PT, transparency: transp(l.border.alpha, l.opacity), dashType: DASH[l.border.dash] || 'solid' } : { type: 'none' };
          if (l.shadow) {
            const s = l.shadow;
            o.shadow = { type: 'outer', color: s.hex, blur: s.blur * PT, offset: Math.hypot(s.x, s.y) * PT, angle: (Math.round((Math.atan2(s.y, s.x) * 180) / Math.PI) + 360) % 360, opacity: Math.min(1, s.alpha * l.opacity) };
          }
          if (l.rotation) o.rotate = l.rotation;
          slide.addShape(type, o);

        } else if (l.type === 'text') {
          const lines = l.lines, maxW = Math.max(...lines.map((L) => L.rect.w));
          const w = maxW + (l.direction === 'rtl' ? Math.max(4, maxW * 0.02) : Math.max(8, maxW * 0.06));
          const x = l.align === 'right' ? r.x + r.w - w : l.align === 'center' ? r.x + r.w / 2 - w / 2 : r.x;
          const runs = [];
          lines.forEach((L, li) => L.runs.forEach((t, ri) => {
            let face = t.font, bold = false;
            if (t.weight >= 700 && t.weight < 800) bold = true;
            else if (WEIGHT_NAMES[t.weight] && STATIC_WEIGHT_FAMILIES.includes(t.font)) face = t.font + ' ' + WEIGHT_NAMES[t.weight];
            else if (t.weight >= 600) bold = true;
            const o = { fontFace: face, fontSize: t.size * PT, bold, italic: t.italic, color: t.color, transparency: transp(t.alpha, l.opacity), charSpacing: t.spacing * PT };
            if (t.underline) o.underline = { style: 'sng' };
            if (t.strike) o.strike = 'sngStrike';
            if (li > 0 && ri === 0) o.softBreakBefore = true;
            runs.push({ text: t.text, options: o });
          }));
          // exact line spacing puts the first baseline at 0.8 x line height; compensate with the font ascent
          const dyAuto = lines.length > 1 && l.lineHeightPx && l.ascent ? l.ascent - 0.8 * l.lineHeightPx : 0;
          const to = { x: inch(x), y: inch(r.y + textDy + dyAuto), w: inch(w), h: inch(r.h), margin: 0, valign: 'top', align: l.align, wrap: false, fit: 'none', isTextBox: true, objectName };
          if (l.direction === 'rtl') to.rtlMode = true;
          if (lines.length > 1 && l.lineHeightPx) to.lineSpacing = l.lineHeightPx * PT;
          slide.addText(runs, to);

        } else if (l.type === 'image' || l.type === 'svg') {
          let img;
          if (l.type === 'svg') {
            if (!opts.rasterizeSvg) { warn(l, 'SVG skipped: no rasterizer provided'); continue; }
            img = await opts.rasterizeSvg(l.markup, r.w, r.h);
          } else {
            if (!l.embedded) { warn(l, 'image is not embedded; skipped'); continue; }
            img = l.src.replace(/^data:/, '');
          }
          const o = { data: img, ...box, objectName, altText: l.alt || l.name };
          if (l.opacity < 1) o.transparency = Math.round((1 - l.opacity) * 100);
          if (l.type === 'image' && l.radius) {
            const rr = l.radius.tl, half = Math.min(r.w, r.h) / 2;
            if (rr >= half - 0.5 && Math.abs(r.w - r.h) < 1) o.rounding = true;
            else if (rr > 0.5) warn(l, 'rounded corners on pictures are not exported yet');
          }
          if (l.type === 'image' && l.natural && l.natural.w && Math.abs(l.natural.w / l.natural.h - r.w / r.h) > 0.02 && l.objectFit !== 'fill') warn(l, 'object-fit cropping not exported yet; picture stretched');
          slide.addImage(o);
        }
      }
    }
    return { pres, warnings };
  }

  if (typeof module !== 'undefined' && module.exports) module.exports = { exportPptx };
  else { g.PptxEngine = g.PptxEngine || {}; g.PptxEngine.exportPptx = exportPptx; }
})(typeof window !== 'undefined' ? window : globalThis);
/* pptx-export-skill / app.js — the page that Gemini's HTML file turns into.
 * Reads <script type="application/json" id="spec">, lets the user drop the slide image(s),
 * splits them into layers, previews the result over the original, and downloads an editable PPTX. */
(function () {
  'use strict';
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', main); else main();
  function main() {
  const PPTX_CDN = 'https://cdn.jsdelivr.net/npm/pptxgenjs@4.0.1/dist/pptxgen.bundle.js';
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const rgba = (hex, a) => `rgba(${parseInt(hex.slice(0, 2), 16)},${parseInt(hex.slice(2, 4), 16)},${parseInt(hex.slice(4, 6), 16)},${a})`;

  const spec = JSON.parse(document.getElementById('spec').textContent);
  const slides = (spec.slides || [{ name: spec.name, notes: spec.notes, elements: spec.elements }]).map((s, i) => ({ name: s.name || 'Slide ' + (i + 1), notes: s.notes || '', elements: JSON.parse(JSON.stringify(s.elements)) }));
  const state = slides.map(() => ({ img: null, url: null, result: null }));
  const families = [...new Set(slides.flatMap((s) => s.elements.filter((e) => e.type === 'text').map((e) => e.font || 'Poppins')))];
  let deck = null;

  document.documentElement.lang = 'ar'; document.documentElement.dir = 'rtl';
  document.head.insertAdjacentHTML('beforeend', `<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(spec.title || 'Slides → PowerPoint')}</title>
  <style>
   body{margin:0;font:15px/1.6 system-ui,'Segoe UI',Tahoma,sans-serif;background:#f5f6f8;color:#1f2a44}
   main{max-width:860px;margin:0 auto;padding:24px 16px 80px}
   h1,h3{unicode-bidi:plaintext;text-align:start}h1{font-size:22px;margin:0 0 4px}.sub{color:#5b6478;margin:0 0 18px}
   #drop{display:block;border:2px dashed #9aa6c2;border-radius:14px;background:#fff;padding:34px 16px;text-align:center;cursor:pointer}
   #drop.on{border-color:#4f46e5;background:#eef0ff}
   .card{background:#fff;border-radius:14px;padding:16px;margin-top:18px;box-shadow:0 2px 10px rgba(20,30,60,.06)}
   .card h3{margin:0 0 10px;font-size:16px}
   .pv{position:relative;overflow:hidden;border-radius:8px;background:#fff;box-shadow:0 0 0 1px #dfe3ec;direction:ltr}
   .pv .f{position:absolute;left:0;top:0;transform-origin:0 0;overflow:hidden}
   .pv .f>*{position:absolute}.pv .ln{white-space:pre}
   .pv img.ov{position:absolute;left:0;top:0;width:100%;height:100%;opacity:0;pointer-events:none}
   .row{display:flex;gap:16px;flex-wrap:wrap;align-items:center;margin-top:10px;color:#44506b}
   table{width:100%;border-collapse:collapse;margin-top:8px;font-size:14px}td,th{padding:4px 6px;border-bottom:1px solid #edf0f5;text-align:start}
   input[type=number]{width:70px}button{font:inherit;padding:10px 22px;border:0;border-radius:10px;background:#4f46e5;color:#fff;cursor:pointer}
   button[disabled]{background:#b9bdd6;cursor:not-allowed}.warn{color:#9a5b00;font-size:13px}.muted{color:#6b7488;font-size:13px}
  </style>`);
  const addFont = (f, w) => { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = 'https://fonts.googleapis.com/css2?family=' + encodeURIComponent(f).replace(/%20/g, '+') + (w ? ':wght@' + w : '') + '&display=swap'; if (w === '300;400;500;600;700;800') l.onerror = () => addFont(f, '400;700'); else if (w) l.onerror = () => addFont(f, ''); document.head.append(l); };
  families.forEach((f) => addFont(f, '300;400;500;600;700;800'));
  document.body.innerHTML = `<main><h1>${esc(spec.title || 'تحويل الشرائح إلى PowerPoint قابل للتعديل')}</h1>
   <p class="sub">${slides.length > 1 ? `هذا الملف يصف ${slides.length} شرائح.` : 'هذا الملف يصف شريحة واحدة.'} أسقط صورة الشريحة الأصلية${slides.length > 1 ? ' (كل الصور، مرتبة بأسمائها)' : ''} هنا.</p>
   <label id="drop">اسحب الصورة إلى هنا أو انقر للاختيار<input id="file" type="file" accept="image/*" ${slides.length > 1 ? 'multiple' : ''} hidden></label>
   <div id="status" class="muted" style="margin-top:10px"></div><div id="cards"></div>
   <div class="card" id="foot" hidden><div class="row"><button id="dl" disabled>تنزيل PowerPoint (.pptx)</button><span id="dlmsg" class="muted"></span></div>
   <p class="muted" id="fonts"></p><div id="warns" class="warn"></div></div></main>`;
  const $ = (s) => document.querySelector(s);
  const drop = $('#drop'), input = $('#file');
  drop.addEventListener('dragover', (e) => { e.preventDefault(); drop.classList.add('on'); });
  drop.addEventListener('dragleave', () => drop.classList.remove('on'));
  drop.addEventListener('drop', (e) => { e.preventDefault(); drop.classList.remove('on'); handle([...e.dataTransfer.files]); });
  input.addEventListener('change', () => handle([...input.files]));

  const loadImage = (file) => new Promise((ok, no) => { const u = URL.createObjectURL(file), im = new Image(); im.onload = () => ok({ im, u }); im.onerror = no; im.src = u; });
  const loadScript = (src) => new Promise((ok, no) => { if (window.PptxGenJS) return ok(); const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('تعذر تحميل مكتبة PowerPoint. تحقق من الإنترنت.')); document.head.append(s); });

  async function handle(files) {
    files = files.filter((f) => f.type.startsWith('image/')).sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true }));
    if (!files.length) return;
    if (files.length !== slides.length) $('#status').textContent = `تنبيه: عدد الصور (${files.length}) لا يساوي عدد الشرائح (${slides.length}).`;
    await Promise.all(families.map((f) => Promise.all([300, 400, 500, 600, 700, 800].map((w) => document.fonts.load(`${w} 24px "${f}"`)))));
    $('#cards').innerHTML = '';
    for (let i = 0; i < Math.min(files.length, slides.length); i++) {
      $('#status').textContent = `جارٍ معالجة الشريحة ${i + 1} من ${slides.length}…`;
      const { im, u } = await loadImage(files[i]); state[i].img = im; state[i].url = u;
      await rebuild(i); await new Promise((r) => setTimeout(r, 0));
    }
    $('#status').textContent = 'تمت المعالجة. قارن الناتج بالأصل بالشريط، ثم نزّل الملف.';
    finish();
  }

  async function rebuild(i) {
    const r = await Splitter.build(slides[i], state[i].img); state[i].result = r; renderCard(i);
  }

  function finish() {
    deck = { version: 1, dir: 'ltr', fonts: families, frames: state.map((s) => s.result && s.result.frames[0]).filter(Boolean), warnings: state.flatMap((s) => (s.result ? s.result.warnings : [])) };
    $('#foot').hidden = false; $('#dl').disabled = !deck.frames.length;
    $('#fonts').innerHTML = 'الخطوط المستخدمة (ثبّتها على جهازك ليظهر PowerPoint مثل المعاينة): ' + families.map((f) => `<a href="https://fonts.google.com/specimen/${encodeURIComponent(f)}" target="_blank" rel="noopener">${esc(f)}</a>`).join('، ');
    $('#warns').innerHTML = deck.warnings.map((w) => '⚠ ' + esc(w.layer + ': ' + w.msg)).join('<br>');
  }

  function renderCard(i) {
    const st = state[i], fr = st.result.frames[0], scale = Math.min(1, 800 / fr.width);
    let card = document.getElementById('card' + i);
    if (!card) { card = document.createElement('section'); card.className = 'card'; card.id = 'card' + i; $('#cards').append(card); }
    const texts = slides[i].elements.map((e, k) => [e, k]).filter(([e]) => e.type === 'text');
    card.innerHTML = `<h3>الشريحة ${i + 1}: ${esc(slides[i].name)}</h3>
      <div class="pv" style="width:${fr.width * scale}px;height:${fr.height * scale}px"><div class="f" style="width:${fr.width}px;height:${fr.height}px;transform:scale(${scale})">${fr.layers.map(layerHtml).join('')}</div><img class="ov" src="${st.url}"></div>
      <div class="row"><label>الأصل فوق الناتج <input type="range" min="0" max="100" value="0" data-ov="${i}"></label><label><input type="checkbox" data-df="${i}"> عرض الفرق</label></div>
      <details><summary>تعديل النصوص (إن كان الوزن أو الحجم غير مطابق)</summary><table><tr><th>الطبقة</th><th>الوزن</th><th>الحجم px</th><th>اللون</th></tr>${texts.map(([e, k]) => {
        const d = st.result.debug.find((x) => x.name === e.name) || {};
        return `<tr><td>${esc(e.name)}</td><td><select data-k="${i}:${k}:forceWeight">${[300, 400, 500, 600, 700, 800].map((w) => `<option ${w === d.weight ? 'selected' : ''}>${w}</option>`).join('')}</select></td><td><input type="number" step="0.5" value="${d.sizePx || ''}" data-k="${i}:${k}:forceSize"></td><td><input type="color" value="#${d.color || '000000'}" data-k="${i}:${k}:forceColor"></td></tr>`;
      }).join('')}</table></details>`;
    const ov = card.querySelector('img.ov');
    card.querySelector('[data-ov]').oninput = (e) => (ov.style.opacity = e.target.value / 100);
    card.querySelector('[data-df]').onchange = (e) => (ov.style.mixBlendMode = e.target.checked ? 'difference' : 'normal');
    card.querySelectorAll('[data-k]').forEach((c) => (c.onchange = async () => { const [si, k, key] = c.dataset.k.split(':'); slides[si].elements[k][key] = key === 'forceColor' ? c.value : parseFloat(c.value); $('#status').textContent = 'جارٍ إعادة الحساب…'; await rebuild(+si); finish(); $('#status').textContent = 'تم التحديث.'; }));
  }

  function layerHtml(l) {
    const R = l.rect, pos = `left:${R.x}px;top:${R.y}px;width:${R.w}px;height:${R.h}px;`, rd = l.radius ? `border-radius:${l.radius.tl}px ${l.radius.tr}px ${l.radius.br}px ${l.radius.bl}px;` : '';
    if (l.type === 'shape') return `<div style="${pos}${rd}background:${l.fill ? rgba(l.fill.hex, l.fill.alpha) : 'none'};${l.border ? `border:${l.border.width}px solid ${rgba(l.border.hex, l.border.alpha)};box-sizing:border-box;` : ''}${l.shadow ? `box-shadow:${l.shadow.x}px ${l.shadow.y}px ${l.shadow.blur}px ${rgba(l.shadow.hex, l.shadow.alpha)};` : ''}"></div>`;
    if (l.type === 'image') return `<img src="${l.src}" style="${pos}${rd}">`;
    if (l.type === 'text') return l.lines.map((L) => { const t = L.runs[0]; return `<div class="ln" style="left:${L.rect.x}px;top:${L.rect.y}px;height:${L.rect.h}px;line-height:${L.rect.h}px;font:${t.weight} ${t.size}px/${L.rect.h}px '${t.font}',sans-serif;letter-spacing:${t.spacing}px;color:#${t.color};direction:${l.direction}">${esc(L.runs.map((r) => r.text).join(''))}</div>`; }).join('');
    return '';
  }

  $('#dl').onclick = async () => {
    try {
      $('#dlmsg').textContent = 'جارٍ إنشاء الملف…'; await loadScript(PPTX_CDN);
      const { pres } = await PptxEngine.exportPptx(deck, { PptxGenJS: window.PptxGenJS });
      await pres.writeFile({ fileName: (spec.fileName || 'slides') + '.pptx' }); $('#dlmsg').textContent = 'تم التنزيل.';
    } catch (e) { $('#dlmsg').textContent = 'تعذر إنشاء الملف: ' + e.message; }
  };
}
})();

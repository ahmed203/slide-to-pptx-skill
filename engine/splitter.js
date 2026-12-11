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

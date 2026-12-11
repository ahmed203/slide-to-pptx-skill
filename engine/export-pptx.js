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

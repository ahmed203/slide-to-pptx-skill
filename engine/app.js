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

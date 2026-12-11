// node engine/export-node.js layers.json out.pptx [textDy]
const fs = require('fs');
const pptxgen = require('pptxgenjs');
const sharp = require('sharp');
const { exportPptx } = require('./export-pptx.js');

(async () => {
  const [, , jsonPath, outPath, dy] = process.argv;
  const data = JSON.parse(fs.readFileSync(jsonPath, 'utf8'));
  const rasterizeSvg = async (markup, w, h) => {
    const buf = await sharp(Buffer.from(markup), { density: 96 }).resize(Math.round(w * 3), Math.round(h * 3), { fit: 'fill' }).png().toBuffer();
    return 'image/png;base64,' + buf.toString('base64');
  };
  const { pres, warnings } = await exportPptx(data, { PptxGenJS: pptxgen, rasterizeSvg, textDy: parseFloat(dy) || 0 });
  await pres.writeFile({ fileName: outPath });
  warnings.forEach((w) => console.log('warn:', JSON.stringify(w)));
  console.log('written', outPath);
})();

# Slide image -> editable PowerPoint (a Gemini skill)

Turn a flat slide image (made by Gemini or any AI) into a `.pptx` with real, editable text boxes, shapes, groups and separate pictures. Arabic / RTL supported.

Inspired by the idea of [Callta-Editable-PSD-Export-Skill](https://github.com/callta-calltoaction/Callta-Editable-PSD-Export-Skill). This is a separate implementation (no code copied).

## How it works
1. Gemini looks at the image and writes a small HTML file with a rough JSON description (types, texts, boxes).
2. You open the file in Chrome and drop the original image onto it.
3. The engine measures the real pixels (font size, weight, colours, shape edges, corner radius), cuts out illustrations, builds a clean background and previews the result over the original.
4. You download the PowerPoint file.

## Setup (once, about 10 minutes)
1. Create a GitHub repository and upload this whole folder. Create a release/tag `v0.1.0`.
2. Your engine link is `https://cdn.jsdelivr.net/gh/YOUR-USER/YOUR-REPO@v0.1.0/dist/slide-splitter.js`.
3. In Gemini: *Explore Gems -> New Gem*. Paste `GEM-INSTRUCTIONS.md` into Instructions (put your link in `ENGINE_URL`) and upload `SKILL.md` as Knowledge.
4. Offline alternative: put `dist/slide-splitter.js` next to the saved HTML and use `<script src="slide-splitter.js">`.

## Files
- `engine/splitter.js` image + rough spec -> measured layers (text fitting, shape snapping, cut-outs, clean background)
- `engine/export-pptx.js` layers -> PowerPoint (PptxGenJS)
- `engine/app.js` the page (drop image, preview with overlay slider, edit text weight/size, download)
- `engine/extract.js` + `DESIGN-CONTRACT.md` alternative path: HTML designs -> PPTX
- `dist/slide-splitter.js` bundle used by the page (`./build.sh` rebuilds it)

## Known limits
- Gemini's boxes and weights are estimates; the page lets you fix weight/size/colour of any text.
- Gradients are exported as flat colour, per-corner radii are averaged, pictures with rounded (non-circular) corners stay square.
- Elements Gemini does not list stay in the background picture (visible, not editable).
- Install the fonts shown on the page, otherwise PowerPoint substitutes them.
- Tested with LibreOffice rendering; check text positions once in real PowerPoint.

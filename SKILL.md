# SKILL: slide image -> editable PowerPoint (Gemini)

You read a flat slide image (made by any AI) and describe its pieces. A browser engine then measures the real pixels, so
your job is to be **roughly right and complete**: find every element, give it a tight box, the right text and the right type.
The engine fixes sizes, colours, corner radius and positions from the pixels, and exports real text boxes, shapes and pictures.

## Output
One HTML file (template in GEM-INSTRUCTIONS.md) whose `<script type="application/json" id="spec">` holds the spec.

```json
{ "title": "Where Does Our Time Go?", "fileName": "title-slide",
  "elements": [
    {"type":"image","name":"Illustration","box":[145,532,904,943],"cutout":true},
    {"type":"shape","name":"Label highlight","shape":"rect","box":[210,54,230,286]},
    {"type":"shape","name":"Card","group":"Presenters card","shape":"roundRect","box":[633,59,872,425],"border":"#E3E8F0","shadow":true},
    {"type":"image","name":"Avatar 1","group":"Presenters card","box":[722,78,772,106],"round":true},
    {"type":"text","name":"Title","text":"Where Does\nOur Time Go?","box":[270,58,484,466],"font":"Poppins","weight":700},
    {"type":"text","name":"Name 1","group":"Presenters card","text":"Maya Lee","box":[735,114,762,229],"font":"Poppins","weight":400}
  ] }
```
For right-to-left slides use `"dir":"rtl"` and `"align":"right"` on the text elements (see the Arabic section).

## How to look at the image
1. **Order = back to front.** Background pictures and big pictures first, then shapes (a card behind a card comes first), then small pictures, then all text last.
2. **Boxes** are `[ymin,xmin,ymax,xmax]` in 0-1000. Tight is better than loose. Text boxes must **contain** all the ink (ascenders, descenders, punctuation) and must not touch neighbouring text.
3. **Text.** Copy the words exactly (any language). One `\n` per visual line. A text with two colours or weights: split it into separate text elements only when they are on different lines; otherwise keep one element.
4. **Weight.** Thin strokes 300, normal 400, a little thicker 500, clearly bold 600-700, heavy 800. Do not default everything to 400 or 700.
5. **Shapes.** Anything made of one flat colour: cards, pills, bars behind words (highlights), circles, blobs. For a shape partly hidden behind another, give only the visible part. Do not give colours; they are measured.
6. **Pictures.** Illustrations, photos, logos, icons, avatars. Artwork sitting on a flat background: `cutout:true`. Photos or pictures with their own background: `cutout:false`. Circular avatars: `round:true`.
7. **Leave out** sparkles, tiny dots, paper texture, big soft background blobs that run off the slide: they stay in the background picture, still visible.
8. **Names must be unique** (they become layer names in PowerPoint).

## Arabic and other right-to-left text
- `"dir":"rtl"`, `"align":"right"` (or `"center"`). Use an Arabic font: Cairo, Tajawal, Almarai, Noto Sans Arabic, IBM Plex Sans Arabic.
- Keep each line as one text element, never one element per word.
- Numbers and English words inside an Arabic sentence stay in the same element.

## Fonts and weights
Choose from: Poppins, Inter, Montserrat, Roboto (Latin) and Cairo, Tajawal, Almarai, Noto Sans Arabic, IBM Plex Sans Arabic (Arabic).
The user must install the same fonts on their computer (the page lists them) so PowerPoint looks like the preview.

## Common mistakes
- A box that cuts the last letters or the descenders of a line.
- Wrong line breaks (`\n`) compared with the image, which changes the measured size.
- Putting shapes after text (the text would be hidden behind them).
- Giving a whole illustration as many tiny pictures; use one `image` with `cutout:true`.
- Inventing text that is not in the image.

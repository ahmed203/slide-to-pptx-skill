# Design Contract (v0.1)

Rules an AI (Gemini, Claude, ChatGPT) must follow when writing HTML that will be exported to an **editable PowerPoint**.
Everything outside this contract may be dropped or approximated by the exporter, and the exporter prints a warning for it.

## 1. Structure
- One slide = one `<div data-frame="Slide name">` with fixed `width`/`height` in px (16:9 = `1280x720`, carousel = `1080x1350`), `position:relative; overflow:hidden`.
- No CSS transform on the frame, no zoom, no scaling to fit the window.
- Every direct child of the frame (and of a group) is `position:absolute` with explicit `left/top` (and `width/height` for boxes and images). **No flexbox/grid for layout.** Compute positions.
- Name every layer: `data-layer="Title"`. Names become layer names in PowerPoint's Selection Pane.
- Group related layers with a wrapper `<div data-group="Header">` styled `position:absolute; left:0; top:0; width:100%; height:100%` (no background). Its children are positioned relative to the frame.
- Speaker notes: `data-notes="..."` on the frame.

## 2. Supported CSS (exported as live, editable objects)
| Need | Use |
|---|---|
| Box / card | `div` with `background` (solid color or `linear-gradient`), `border` (all sides equal), `border-radius` (any per-corner values), one `box-shadow`, `opacity` |
| Highlight behind text | a separate absolute `div` placed **before** the text in the DOM |
| Text | one element per text block; `font-family`, `font-size` (px), `font-weight`, `font-style`, `color`, `letter-spacing`, `line-height` (px), `text-align`, `text-transform`, `text-decoration`, `white-space:nowrap` for single lines |
| Mixed styles inside a text block | inline `<span>`/`<b>` with color/weight changes (a `background` on a span becomes a highlight shape) |
| Pictures | `<img>` with `src`, explicit `width/height`, optional `border-radius` and `object-fit` |
| Rotation | `transform: rotate(Ndeg)` only |
| Icons / vector art | inline `<svg>` with explicit size (exported as a picture) |

## 3. Not supported (avoid)
`filter`, `backdrop-filter`, `mix-blend-mode`, `clip-path`, `::before/::after` content, inset shadows, per-side borders, text-shadow, gradient text, radial/conic gradients (approximated), `scale`/`skew`, CSS animations, `position:fixed`, text directly mixed with block children.

## 4. Text rules
- Use real text, never text inside images. Keep each block's lines short enough that **you control line breaks** with `<br>` where the design needs them.
- Use fonts from Google Fonts only (add the `<link>`); the exporter reports the list of fonts to install on the PowerPoint machine.
- **Arabic / RTL:** put `dir="rtl"` and `lang="ar"` on `<html>`, use `text-align:right`, and prefer Arabic fonts that exist in PowerPoint setups (Cairo, Tajawal, Noto Sans Arabic, Almarai). Never split Arabic words into separate elements (this breaks letter joining).

## 5. Images
- Photos and illustrations are separate image files or inline `data:` URIs (not CSS backgrounds when avoidable). One `<img>` per picture so each stays replaceable in PowerPoint.
- Decorative blobs/circles are `div`s with `border-radius`, not images, so they stay editable.

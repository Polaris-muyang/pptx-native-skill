# Standard Structured Decks with `pptxgenjs`

Use this reference when building a standard structured corporate deck via Node.js (`pptxgenjs`) instead of the Python high-craft visual engine (`ooxml_visual_kit.py`).

## Creating with `pptxgenjs` — Gotchas

`pptxgenjs` is preinstalled — do not run `npm install` first; write the script and `require('pptxgenjs')` directly. Only if that require fails: `npm install pptxgenjs`.

- **Set `pres.layout` before adding slides.** The default canvas is `LAYOUT_16x9` = **10" × 5.625"**, not 13.3" wide. Coordinates past the edge are written, not clamped — the shape just isn't on the slide. (`LAYOUT_WIDE` is 13.3" × 7.5".)
- **Hex colors: never `#`, never 8 digits.** `color: "FF0000"`. Both `"#FF0000"` and alpha baked into the hex (`"00000020"`) **corrupt the file**. For translucency: `transparency: 0-100` on fills and images, `opacity: 0.0-1.0` on shadows — each is silently ignored on the other.
- **pptxgenjs mutates option objects in place** (converts values to EMU on first use). Never share one `shadow`/options object across two `add*` calls — build a fresh object each time.
- **Shadow `offset` must be ≥ 0** — a negative offset corrupts the file. To cast a shadow upward, use `angle: 270` with a positive offset.
- **`letterSpacing` is silently ignored** — the real option is `charSpacing`.
- **Lists:** `bullet: true` on each item, never a literal `•` (renders double bullets). Set `breakLine: true` on every array item except the last. Space bulleted paragraphs with `paraSpaceAfter`, not `lineSpacing` (huge gaps).
- **One `new pptxgen()` per output file** — never reuse an instance.
- **`rectRadius` only works on `ROUNDED_RECTANGLE`**, not `RECTANGLE`.
- **Gradient fills aren't supported** — use a gradient image as the background instead (or switch to `ooxml_visual_kit.py` for native DrawingML gradients).
- **Every `addText` call without a `placeholder` needs `isTextBox: true`** — without it the shape lacks `txBox="1"`, so screen readers announce the text as a "graphic" instead of a text box.
- **Text boxes have built-in internal padding** — set `margin: 0` whenever text must align with a shape, line, or icon at the same x.
- **Speaker notes go in `slide.addNotes("...")`** (plain text, once per slide), never in a text box on the slide.
- **Keep charts native.** Use `addChart()` for everything PowerPoint can chart (pass an array of `{type, data, options}` for combos). Default charts render bare: set `showTitle` + `title`, `showValue: true` + `dataLabelPosition`, `chartColors: [...]` from your palette, and quiet the frame (`catAxisLabelColor`/`valAxisLabelColor`, `valGridLine: { color, size }`, `catGridLine: { style: "none" }`, `showLegend: false` for a single series).
- **On a stacked bar or column chart, `dataLabelPosition` must be `ctr`, `inEnd`, or `inBase`.** `outEnd` **corrupts the file**.
- **A combo series using `secondaryValAxis`/`secondaryCatAxis` needs both `valAxes` and `catAxes` on the chart options, two entries each.** Without them pptxgenjs writes axis *ids* it never declares, and PowerPoint **discards that chart** and reports the file as corrupt.
- **After `writeFile()`, run `python scripts/office/validate.py deck.pptx`.** Fix failures in your generator, not by hand-editing packed XML.
- **Never reorder the children of `<p:presentation>`.**
- **Icons:** render `react-icons` to SVG (`ReactDOMServer.renderToStaticMarkup`), rasterize with `sharp` at ≥256px, and insert via `addImage({ data: "image/png;base64," + buf.toString("base64") })`.
- **`defineSlideMaster()` creates a slide *layout*, not a master** — one `slideLayoutN.xml` per call, under a single master.
- **`pres.company` and a `defineSlideMaster()` `title` are written into XML unescaped** — write `&amp;` for `&` there and in the matching `masterName`.

---

## Structured Decks (Theme, Layouts, Placeholders, Sections)

A deck built on a theme, layouts, placeholders, and sections can be restyled in one place and edited in PowerPoint without fighting it.

1. **Theme first:** `const THEME = { name, headFontFace, bodyFontFace, colors: { dk1, lt1, dk2, lt2, accent1 … accent6, hlink, folHlink } }`, colors in hex. `pres.theme` takes the two fonts and nothing else. Name no font after that except on chart text, where `*FontFace` takes `"+mn-lt"` (body) or `"+mj-lt"` (heading).
2. **`const C = pres.SchemeColor` for every color** — `C.text1`/`C.text2` are `dk1`/`dk2`, `C.background1`/`C.background2` are `lt1`/`lt2`. Hex-only fields (`valGridLine.color`, `catGridLine.color`, `shadow.color`, multi-color `chartColors`) read directly from `THEME`.
3. **Sections:** `pres.addSection({ title })` just before that section's first slide, then `sectionTitle` on every `addSlide`.
4. **One layout per slide frame** (`defineSlideMaster()`): title, section divider, title only, chart + commentary, table. Footer text, logo, and `slideNumber` go on the layout, never on a slide.
5. **Fill by name:** `addSlide({ masterName, sectionTitle })`, then `addText("…", { placeholder: "title" })`. For `addImage({ placeholder })` pass `w`/`h` too; for `addTable({ placeholder })` pass `w`, `x`, `y`, and `autoPageSlideStartY`.
6. **Write, then apply the theme:**
   ```js
   const { applyTheme } = require("<skill_dir>/scripts/apply_theme.js");
   await pres.writeFile({ fileName: "deck.pptx" });
   await applyTheme("deck.pptx", THEME);
   ```
   Or via CLI: `node scripts/apply_theme.js deck.pptx theme.json`.

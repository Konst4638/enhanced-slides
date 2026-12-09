---
name: enhanced-slides
description: Create PowerPoint presentations in the "Enhanced Slides" style - dark slides tinted to the topic with one accent colour, white Arial Black text, light-grey line icons, and a Morph transition on every slide so each click adds exactly one new element. Use this skill instead of a generic pptx skill whenever the user asks to create a new presentation, Präsentation, Referat, Vortrag, PowerPoint, .pptx, deck or slides and has not asked for a different design, template or brand; also when they mention Morph or invoke /enhanced-slides. Produces a .pptx from a JSON storyboard with a bundled generator.
---

# Enhanced Slides

Build presentations that tell their content click by click: one dark canvas, one font,
line icons, and PowerPoint's Morph transition doing all the animation. The bundled
generator turns a JSON storyboard into a finished `.pptx`.

Read these before writing the storyboard:
- `references/style-rules.md`: the design rules (colours, sizes, text economy, deck ritual).
- `references/storyboard-format.md`: every pattern and element the generator accepts.

Scripts (paths relative to this skill's directory):

| Script | Purpose |
|---|---|
| `scripts/build_deck.py story.json -o deck.pptx` | build the deck and lint it |
| `scripts/find_icon.py word word …` | find Lucide icon names (English search terms) |
| `scripts/palette.py BASE ACCENT --png p.png` | turn a topic colour + accent into a checked theme, with a preview image |
| `scripts/find_image.py word word …` | search freely licensed photos on Wikimedia Commons (prints download URL and credit line) |
| `scripts/fetch_image.py URL -o img/x.jpg --credit "…"` | download (or copy) an image, clean and resize it, record its credit |
| `scripts/preview.py deck.pptx` | render slides to PNG + contact sheets (PowerPoint on Windows, else LibreOffice) |

Requirements: Python 3.9+ with `python-pptx` (`pip install python-pptx`). Optional:
`pymupdf` for crisp icon fallbacks in old viewers. PowerPoint 2019 / Microsoft 365 is
needed to play Morph; older versions show a fade.

## Workflow

### 1. Clarify (briefly)
Ask only what you cannot infer: topic and angle, language, talk length, solo or group
(presenter names per chapter), and whether the user has images to include. Default:
German if the user writes German, 10 minutes, no images.

### 2. Look at the topic: colours and images
Before planning, think about the world of the topic: what it looks like, which colours
people connect with it, which real things the audience should see.

**Palette (always, unless the user wants the classic grey or names colours):**
- Pick one dark **base** colour from the topic's world and one **accent** that is its
  signature colour. Examples: honey bees → dark amber brown `3B2A12` + honey yellow
  `F2B705`; moon landing → night blue `0B1D3A` + silver white `E8E8F0`; rainforest →
  deep green `1F3A2A` + leaf green `8BD36B`; French Revolution → dark wine red `4A1520` +
  gold `E0B040`; oceans → deep teal `0E3440` + foam turquoise `6FE3E0`; neutral or
  technical topics → classic grey (no palette).
- Run `python scripts/palette.py BASE ACCENT --title "<Titel>" --png <dir>/palette.png`,
  open the preview image and judge it: calm, dark, readable, fitting the topic? Adjust
  and rerun until it exits with 0, then copy the printed `"theme"` block into the
  storyboard.
- The generator derives everything else (tinted light icons and lines, readable
  background). The accent only colours the icons of big titles (cover, outline, section
  titles, headers). Never use more colours than base + accent (+ diagram accents with
  meaning).

**Images (sometimes, not by default):**
- Use a photo only where the audience must *see* something real that an icon cannot
  show: a place or building, a person, an animal or plant, a historic photo, a painting,
  a map. Abstract ideas, reasons, numbers and processes stay with icons. Typical decks
  have 0 to 3 photos: maybe a full-bleed cover photo, one `image` zoom, an image in a
  `collect` item or a `boxes` slide.
- If the user supplied images, use those first (`fetch_image.py <local file> -o img/…`).
- Otherwise search with `python scripts/find_image.py <english terms>`, pick a landscape
  photo whose description really matches, and download it with
  `python scripts/fetch_image.py <download URL> -o img/<name>.jpg --credit "<credit line>"`.
  Only use URLs that `find_image.py` printed. Open every downloaded image and look at it;
  replace it if it is wrong, blurry, has text or watermarks, or does not fit.
- Credits are stored in `img/credits.json`; the `sources` pattern adds them under
  "Bilder:" automatically. Never use an image without a licence that allows it.
- No network or nothing fitting found: go on with icons only and tell the user.

### 3. Plan the story
- 2 to 4 chapters. Each chapter = one `section` + 1 to 3 content patterns.
- Pick the pattern from the content shape:
  - dates, history, process over time → `timeline`
  - several reasons, features, advantages, consequences → `collect`
  - before/after, pro/contra, then/now → `compare`
  - background facts, causes, results → `boxes`
  - a chain of short statements about one object → `statement`
  - a map, photo or painting → `image` (zoom)
  - a mechanism you need to draw (eye + screen, a cycle, forces) → `free` steps
- Vary patterns between chapters. Never two `collect` in a row.
- Length check: about 4 to 6 slides per minute of talk are normal in this style, because
  each click is a slide. A 10 minute talk ≈ 40 to 60 slides.

### 4. Write the content
- On-screen text = keywords and short sentences (≤ 8 words). No bullet lists.
- Put what the speaker says into the notes fields (1 to 4 sentences, in the talk
  language). **Every slide gets its own text**: besides item `notes` fill `intro_notes`,
  `outro_notes`, `anchor_notes`, `note_notes`, `row_notes` and per-cell compare notes
  (table in `references/storyboard-format.md`). Split a long item text across its clicks
  instead of repeating it.
- Choose one icon per section, outline item and collect item. Find names with
  `python scripts/find_icon.py <english terms>`; only use names it returns.
- Facts must be correct. If unsure about a date or number, say so to the user instead of
  inventing it. Fill the `sources` pattern with real sources the user gave or that you
  actually used; otherwise leave a clear placeholder entry and tell the user.

### 5. Write the storyboard
Save it next to where the user wants the deck (e.g. `thema.json`), with any images in a
subfolder. Start from `examples/eiffel-tower.json` in the plugin root as a template.

### 6. Build and lint
```bash
python <skill-dir>/scripts/build_deck.py thema.json -o thema.pptx
```
Fix every lint issue (shorten text, split items, lower a size within the rules) and
rebuild until it reports no issues.

### 7. Look at it
```bash
python <skill-dir>/scripts/preview.py thema.pptx
```
Open the printed contact sheets and check: text cut off or overlapping, icons that do not
fit the meaning, crowded slides, a chapter that drags (too many clicks) or rushes.
Rebuild after fixes. If no renderer is available, say so and rely on the lint.

### 8. Deliver
Give the path of the `.pptx`, the slide count, the chapter list, the palette you chose
(in one sentence, why it fits), the photos you used with their source, and anything the user
must still do (add their own images, check facts marked as uncertain, fill sources).
Remind them to present in slideshow mode so Morph plays.

## Editing an existing deck in this style
Edit the storyboard and rebuild; do not patch the `.pptx` by hand. If the user only has
a `.pptx` from this generator, reconstruct the storyboard from its text
(`python -c "from pptx import Presentation"` …) and keep the ids consistent.

## Rules that are easy to forget
- Morph matches shapes by name (`!!id`). The generator handles this; in `free` steps,
  reuse an id when an object should move, use a new id when a new object should come in.
  Never reuse an id with a different text (ghost cross-fade).
- Nothing may pop in or vanish in place: the generator parks entering and leaving
  elements just outside the slide so they fly. Do not set `"enter"/"exit": "fade"`
  unless the user asks for it.
- Outline items must have exactly the same text as their `section` titles: the summary
  zoom links each thumbnail to the section with that title.
- Do not add anything the style forbids: bullet lists, footers, slide numbers, colour
  bars, shadows, light backgrounds, a second font, a third colour.
- Accent colours only with meaning inside diagrams.

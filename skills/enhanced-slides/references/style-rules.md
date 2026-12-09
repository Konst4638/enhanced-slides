# Enhanced Slides: style rules

These rules come from analysing three hand-made decks (197 slides) that share one
consistent style. Follow them unless the user overrides a rule explicitly.

## 1. The core idea: the deck is an animation, not a document

- **Every slide uses the Morph transition (speed: slow).** No other transitions, no
  click animations. Movement comes only from Morph between consecutive slides.
- **One click = one new thing.** Each slide adds, moves or removes one element (or one
  tightly linked pair, e.g. an icon and its label). The audience never reads ahead.
- Because of this a 10 to 15 minute talk has **35 to 85 slides**. That is correct.
  Count "ideas", not slides: roughly one idea per 30 to 60 seconds of talking.
- Objects that continue from one slide to the next keep the **same name** (`!!id`), so
  Morph moves and resizes them smoothly. Never give one id a different text on the next
  slide: Morph then cross-fades the two texts and leaves ghost letters. Use a new id.
- **Nothing ever fades in or out in place.** In the originals 40 to 63 % of all shapes sit
  outside the visible slide. An element that appears next is already parked just past the
  edge on the slide before and flies in. An element that leaves is parked off-slide on
  the next slide and flies out. Elements that pop in or vanish make the Morph look cut
  off. The generator does this parking automatically; directions per pattern:
  - statements scroll: new sentence from below, old one out at the top
  - timeline: axis from the left, ticks grow out of the axis, texts from above, icons from
    below, the whole timeline leaves to the right
  - collect: next item from the left, its label leaves to the right, the row (lines and
    small icons) sinks below the slide and rises again
  - compare: left cells from the left, right cells from the right
  - sources: text from the left, out to the right
  - everything else: in from below, out at the top
- **Paths never cross.** No text may slide over another text, an icon or a line while
  Morph plays. Everything that leaves together moves as one rigid block (same distance,
  same direction), so nothing overtakes anything. If the preferred direction would still
  cross something, the generator picks the next best one: a slight diagonal, another
  side, or letting the element grow out of its own spot (timeline texts grow out of
  their tick). It never splits a group such as the collect row.
- The outline is a **PowerPoint summary zoom** (thumbnails of the chapter title slides
  with a thin light-grey outline, two rows with the smaller row on top). The show zooms
  into each chapter and back out to the summary when the chapter ends, the last chapter
  (with sources and end) included.
- **Dive zoom**: at big steps (cover to outline, last chapter to sources, sources to end)
  the show flies into a tiny point in the middle of an icon or title and comes out on the
  next slide.
- Typical motions:
  - A centred title shrinks and moves to the top (section start).
  - A big spotlight icon shrinks into a slot in a row (collect).
  - A small thumbnail grows to full screen (image zoom), then disappears.
  - The summary zoom dives into a chapter thumbnail, which becomes the section title.
  - The cover dives into its icon, the last chapter dives into its title to reach the
    sources.

## 2. Canvas and colour

| Role | Value |
|---|---|
| Format | 16:9, 13.333 × 7.5 in |
| Background | one solid dark colour on every slide: classic `#595959`, or a dark colour from the topic's world |
| Text | white `#FFFFFF` |
| Icons, lines, frames | light grey `#D9D9D9`, or a light tint of the background colour |
| Highlight | icons of big titles (cover, outline, section, header): the light tint, or one topic accent colour |
| Accents (diagrams only) | red `#C00000`, yellow `#FFFF00`, blue `#0070C0`, screen blue `#5BB8E8` |

- A topic palette is exactly two colours: a dark, calm base (white text needs a contrast
  of at least 7:1) and one accent that is the topic's signature colour. `palette.py`
  derives and checks the rest.
- No gradients, no textures, no pictures as background (except a full-bleed photo
  moment), no colour bars, no stripes, no logos.
- Accent colours carry meaning only: a red double arrow for a distance, yellow rays for
  light, a coloured screen for a monitor. Never decorative.
- Photos appear as they are (no frames, no rounded corners, no shadows).

## 3. Typography

- **One font: Arial Black**, bold, for everything. No second font.
- Text is centred by default. Left aligned only for source lists and timeline-style
  labels sitting next to a marker.

| Use | Size |
|---|---|
| Cover title | 54 pt |
| Section title (centre) | 66 pt (up to 88 pt for one short word) |
| Subsection title (centre) | 54 pt |
| Header (top of content slides) | 40 pt |
| Statement (centre sentence) | 32 pt |
| Spotlight label under a big icon | 24 pt |
| Body, table cells, notes with arrow | 18 pt |
| Box text, timeline text | 14 to 16 pt |
| Source list | 11 pt (only place below 12 pt) |

- Headers end without a period. A colon is fine for a label header ("Bedeutung:").
- Titles that sit next to an icon: icon on the left, same height as the capitals.

## 4. Text economy

- **Never bullet lists.** Never paragraphs on the slide.
- A text element holds a keyword or one short sentence: **max. ~8 words**.
- Fewer than ~25 words on screen per slide; the full spoken text goes into the
  **speaker notes** of each slide (1 to 4 sentences).
- Consequences or explanations are shown as an **arrow note**: a short white arrow
  followed by text ("→ Scharfstellen der Objekte"). This is the house replacement for a
  sub-bullet.
- Date + short caption is the pattern for history; number + unit for facts.

## 5. Icons

- Monochrome **line icons**, light grey, thin stroke, on the dark background.
  No filled clip-art, no colourful emoji, no 3D icons.
- Every section title and spotlight item gets an icon.
- Bundled icons: Lucide (2,500 icons). Search with `scripts/find_icon.py <english words>`.
  Custom black PNG icons are brightened to light grey automatically (`tint: light`).
- Realistic illustrations are allowed when the topic is visual (coins, an eye cross
  section, a stadium photo). Use cut-out PNGs with transparent background, no box.

## 6. Lines, frames and structure

- Structure is drawn with **light grey lines** (6.25 pt), not with filled shapes:
  - vertical slot dividers running off the bottom edge (collect row),
  - a long arrow axis entering from the left edge (timeline),
  - a vertical centre divider + horizontal row lines bleeding off the edges (compare).
- Boxes are **outline only** (0.75 pt light grey), no fill, white text inside: outline
  cards and fact boxes.
- Lines may bleed off the slide edge on purpose. Everything else keeps ≥ 0.4 in margin.

## 7. Deck structure (ritual)

1. **Cover**: optional empty first slide, then title (+ icon) appears. Optionally a
   full-bleed photo first.
2. **Outline**: "Gliederung"/"Outline" centred, then it moves up and a summary zoom with
   one thumbnail per chapter flies in.
3. For each chapter:
   - **Section title** big in the centre with its icon (the summary zoom dives into it).
     In group talks add the presenter as an arrow note ("→ Von Anna").
   - Content patterns (timeline, collect, compare, boxes, statement, image zoom). The
     section title shrinks into the header.
   - The chapter ends on its last content slide; the show zooms back to the summary.
4. **Sources** (part of the last chapter, reached by a dive zoom): title centred → list →
   title centred again, then back to the summary.

## 8. What to avoid

- Template layouts with title/body placeholders, bullet points, slide numbers, footers.
- Text-heavy slides, more than one new idea per click, several things appearing at once
  (exception: the thumbnails of the summary zoom).
- Light backgrounds, cream or beige backgrounds, multi-colour palettes, accents used
  for decoration.
- Stock photos for abstract ideas; photos with text, watermarks or unclear licences.
- Shadows, glow, 3D, WordArt, decorative underlines under titles.
- Click animations and non-Morph transitions.
- Mixing the style: if a teammate's part uses a different design, restyle it to match
  (one of the source decks contains a light, small-caps part that does not fit).

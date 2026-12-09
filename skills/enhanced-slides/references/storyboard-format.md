# Storyboard format

`scripts/build_deck.py story.json -o deck.pptx` turns a storyboard into a finished
`.pptx`. The storyboard is a list of **patterns**; each pattern expands into several
slides (one per click). Element ids stay stable across slides so Morph animates them.

```json
{
  "meta":  { "title": "…", "author": "…", "language": "de" },
  "theme": { "header": "center" },
  "slides": [ { "pattern": "cover", … }, { "pattern": "section", … }, … ]
}
```

Units are inches (canvas 13.333 × 7.5), font sizes are points. Paths for images are
relative to the storyboard file.

## Speaker notes: one text per slide

Every slide must get its own speaker text. Each click has a notes field:

| Field | Slide it belongs to |
|---|---|
| `notes` on a pattern | its main slide (section title, axis, compare grid, anchor, sources title) |
| `intro_notes` | the centred title slide of a pattern with `title`, the blank cover slide, the outline title |
| `outro_notes` | on `section`: the slide where the previous section title returns (with a summary zoom it is added to the last slide of the previous chapter); on `sources`: the last slide |
| `notes` on an item | the click that shows the item |
| `note_notes` | the extra click that adds an item's arrow `note` (statement) |
| `row_notes` | the click where a collect item moves into the row |
| `anchor_notes` | the click where a statement anchor moves to the corner |
| `left_notes` / `right_notes` | compare cells (rows given as objects) |
| `before_notes`, `page_notes` | sources: previous header back in the centre, the list page |

Empty fields are filled from the neighbouring slide and the lint reports any slide
without notes, but duplicated text reads badly: write every field.

## Motion (automatic)

The generator parks every element that appears or disappears just outside the slide, so
Morph moves it instead of fading it (see style-rules §1). Each pattern sets sensible
directions. In `free` and `slide` elements you can set them yourself:
`"enter"` and `"exit"` take `"left"`, `"right"`, `"top"`, `"bottom"`, `"scale"` (grow
out of / shrink into its own spot, `"scale_at"`: `"center"`, `"top"`, `"bottom"`), `"fade"`
or, for lines, `"grow"` (with `"grow_to": "start"` or `"end"`). Defaults: enter from the
bottom, exit at the top. Never reuse an id with a different text; the lint warns about it.

These are preferences. Before rendering, the generator simulates every Morph and changes
a direction when a text would cross another text, an icon or a line on the way. Elements
with the same `"group"` always move together; `"alt": ["scale"]` names the fallback to
try first. Anything it cannot solve is reported as "… cross during the Morph".

## Theme overrides (optional)

Topic palette (recommended, see SKILL.md step 2): give a dark base colour and one
accent; the generator derives background, light icon/line tints and the highlight
colour and keeps all contrasts readable.

```json
"theme": { "palette": { "base": "3B2A12", "accent": "F2B705" } }
```

Single values set next to `palette` win over the derived ones. Without `palette` the
classic grey is used. The lint reports colours with too little contrast.

All keys:

```json
"theme": {
  "background": "595959", "text": "FFFFFF", "icon": "D9D9D9", "line": "D9D9D9", "highlight": "D9D9D9",
  "font": "Arial Black", "header": "center",
  "icon_stroke": 1.5, "morph_speed": "slow", "section_outro": true,
  "accent": { "red": "C00000", "yellow": "FFFF00", "blue": "0070C0", "screen": "5BB8E8" },
  "sizes": { "section": 66, "subsection": 54, "header": 40, "statement": 32, "label": 24 }
}
```

`header`: `"center"` (header centred at the top) or `"left"` (icon + header top left).

## Patterns

### cover
```json
{ "pattern": "cover", "intro": "blank", "image": "img/photo.jpg", "icon": "crown",
  "title": "Die Französische\nRevolution", "subtitle": "…", "byline": "Von Anna und Ben" }
```
`intro: "blank"` adds an empty slide first so the title rises in from below. `image` adds a
full-bleed photo slide before the title. `\n` breaks a long title.

### outline
```json
{ "pattern": "outline", "title": "Gliederung", "icon": "clipboard-list",
  "items": [ { "text": "Geschichte", "icon": "landmark" }, { "text": "Fakten", "icon": "info" } ] }
```
2 slides: title centred, then the title moves up and a PowerPoint **summary zoom** flies
in: one thumbnail per item, showing the first slide of the `section` with the **same
title** (spelling must match). Every chapter becomes a PowerPoint section. In the
slideshow a click on the summary zooms into chapter 1. At its end (the title back in the
last slide) PowerPoint zooms out to the summary, the next click zooms into chapter 2,
and so on. Chapters end without an outro slide. `sources` and `end` belong to the last
chapter, so the show also returns to the summary after them. 1 to 3 thumbnails in one
row, more in two rows with the smaller row on top. Thumbnails have a thin light-grey
outline and no shadow.

### Dive zoom
Between some slides the show dives into a point instead of morphing: a tiny slide zoom
sits in the middle of an element and PowerPoint flies into it until the next slide fills
the screen. It is added automatically after the cover (into the cover icon), before
`sources` (into the current section title) and before `end` (into the last title). Any
pattern can ask for one with `"dive": true`; the dive starts on the previous slide at the
element named by `"dive_at"` (an element id such as `cover.icon`), otherwise in the
middle of the slide. `"dive": false` on `cover`, `sources` or `end` turns the automatic
dive off.

The thumbnails are rendered with PowerPoint (Windows) or LibreOffice after the build. If
neither is available they are text-only previews until the deck is opened in PowerPoint
(`--no-thumbs` skips this step).

`"style": "cards"` instead draws outlined cards (icon + text) and fakes the zoom with
Morph; `card_size` (default 12 pt) sets their text size.

### section
```json
{ "pattern": "section", "title": "Geschichte", "icon": "landmark", "presenter": "Von Anna",
  "via_outline": false, "outro": true, "header_style": "left" }
```
Big centred title. If a previous section exists, its title first returns to the centre
(`outro`, default on). `via_outline: true` shows the outline cards again first and zooms
from the matching card. Following content patterns use this title as their header.

### timeline
```json
{ "pattern": "timeline", "title": "optional subsection", "per_row": 5,
  "items": [ { "date": "1923", "text": "Stadion eröffnet", "icon": "flag", "notes": "…" } ] }
```
Axis arrow appears, then one event per click, alternating above/below the axis
(text on one side, icon on the other). More than `per_row` events start a fresh axis.
Keep `text` to ~5 words.

### collect (spotlight and collect)
```json
{ "pattern": "collect", "title": "Nachteile", "icon": "trending-down", "show_labels": false,
  "items": [ { "icon": "scale", "label": "Ungleiche Steuern", "note": "optional arrow note",
               "image": "optional.png", "notes": "…" } ] }
```
The signature pattern. Per item: the icon appears big in the centre with its label
(spotlight), then it shrinks into its slot in a row of vertical dividers (collect).
2 to 6 items. With `title` the subsection title first shows centred, then becomes the
header. `show_labels: true` adds small labels under the icons in the row (use `short`
for a shorter row label).

### compare
```json
{ "pattern": "compare", "left": "Vor der Abschaffung:", "right": "Nach der Abschaffung:",
  "order": "alternate",
  "rows": [ ["Jede Region hatte eigene Zölle", "Freier Warenverkehr"], ["…", "…"] ] }
```
Full-screen two-column grid. First the empty grid, then one cell per click (left, right,
left, right… or `"order": "columns"`). 2 to 6 rows, ≤ 8 words per cell. For speaker notes
per cell give rows as objects:
`{ "left": "…", "right": "…", "left_notes": "…", "right_notes": "…" }`.

### boxes
```json
{ "pattern": "boxes", "title": "Historischer Hintergrund", "cols": 3,
  "items": ["Revolution beginnt 1789", { "text": "Ziel: Freiheit", "icon": "flag" }],
  "image": "img/painting.jpg", "image_focus": true }
```
Outlined fact boxes appear one by one in a grid. With `image` the picture appears next to
the boxes at the end; `image_focus` then enlarges it on its own slide.

### statement
```json
{ "pattern": "statement", "title": "optional header",
  "anchor": { "image": "img/coin.png", "label": "Livre tournois" },
  "items": [ { "text": "Eingeführt im 13. Jahrhundert" },
             { "text": "Er hatte viele Nachteile", "note": "→ wird erklärt" } ] }
```
Narration with a persistent anchor: the anchor (image or `icon`) appears big with an arrow
label, moves to the top left, then one centred sentence per click. `note` adds an arrow
note on an extra click.

### image
```json
{ "pattern": "image", "path": "img/map.png", "caption": "Liegt in London", "mode": "zoom" }
```
`zoom`: caption centred with a thumbnail bottom left, next click the image fills the
screen. `"mode": "show"`: one slide, image large under the header.

### sources
```json
{ "pattern": "sources", "title": "Quellen", "icon": "book-open",
  "groups": [ { "heading": "Informationen:", "entries": ["…"] }, { "heading": "Bilder:", "entries": ["…"] } ] }
```
Title centred → list (auto-paged at `per_page`, default 24 lines) → title centred.
Credits of images fetched with `fetch_image.py` (stored in `credits.json` next to the
images) are added automatically under "Bilder:" (`images_heading` changes the heading,
`"image_credits": false` turns it off).

### end
```json
{ "pattern": "end", "text": "Danke!", "icon": "smile", "subtitle": "Fragen?" }
```

### free (diagram builder)
For custom step-by-step diagrams (eye + monitor + distance arrow, processes, maps).
Each `free` step copies the previous slide and applies changes in this order:
`clear` → `keep` → `remove` → `set` → `add`.

```json
{ "pattern": "free", "clear": true, "add": [
  { "type": "header" },
  { "id": "eye", "type": "icon", "name": "eye", "cx": 3, "cy": 4, "size": 1.4 } ] },
{ "pattern": "free", "add": [
  { "id": "tv", "type": "icon", "name": "monitor", "cx": 10, "cy": 4, "size": 1.8, "color": "screen" } ] },
{ "pattern": "free", "add": [
  { "id": "dist", "type": "line", "x1": 4.2, "y1": 4, "x2": 8.6, "y2": 4, "width": 3, "color": "red", "arrow": "both" },
  { "id": "dist.lbl", "type": "text", "text": "40–70 cm", "size": 14, "color": "red", "cx": 6.4, "cy": 3.6 } ] },
{ "pattern": "free", "set": { "eye": { "cx": 2, "size": 1.0 } }, "remove": ["dist", "dist.lbl"] }
```

`{ "type": "header" }` inserts the current section header. `{ "pattern": "slide",
"elements": [...] }` defines one slide completely instead of as a change.
`{ "pattern": "section_header", "title": "…", "icon": "…" }` sets the header silently.

## Elements (for free / slide)

Every element needs an `id` if it should morph to the next slide. Position with `x`,`y`
(top-left) or `cx`,`cy` (centre).

| type | fields |
|---|---|
| `title` | `text`, `icon`, `size`, `cx`/`x`+`align:"left"`, `cy` (icon left of text, auto-shrinks to fit) |
| `text` | `text` or `paras:[{text,size,color}]`, `size`, `w`, `h`, `align` (center/left/right), `anchor` (middle/top/bottom), `color` |
| `arrow_note` | `text`, `size`, `cx` or `x`, `cy` |
| `icon` | `name` (Lucide name, or path to .svg/.png), `size`, `color`, `stroke`, `tint` |
| `image` | `path`, `w`, `h`, `fit` (contain/cover), `bleed: true` (full screen) |
| `line` | `x1`,`y1`,`x2`,`y2`, `width` (pt, default 6.25), `color`, `arrow` (start/end/both) |
| `box` | `x`,`y`,`w`,`h`, `text`, `icon`, `size` (outlined card) |
| `rect` | `w`,`h`, `fill`, `line`, `radius` (0 to 0.5) |
| `brace` | `cx`, `cy`, `w` (span), `direction` (up/down), `color` — a curly brace; add a text label separately |

Colours: `text`, `muted`, `icon`, `line`, an accent name (`red`, `yellow`, `blue`,
`screen`, `green`, `orange`) or a hex value like `"FF9900"`.

## Build output

The builder prints the slide count and a lint list: text overflow, text wider than its
box, fonts below 12 pt, elements past the slide edge, too many words on a slide,
missing icons or images. Fix every item before delivering.

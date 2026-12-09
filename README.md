# Enhanced Slides

**Claude Code plugin for PowerPoint presentations that build up click by click.**

A dark canvas in colours that fit the topic, white Arial Black, light line icons,
freely licensed photos where they help, and a **Morph transition on every slide**: each
click adds, moves or removes exactly one element. Titles shrink into headers, icons fly
from a spotlight into a row, a summary zoom dives into each chapter and back, and
timelines grow one event at a time.

## What it does
Give Claude a topic. It plans the story, writes a storyboard and builds a finished
`.pptx` with Morph transitions, speaker notes and matching icons.

```
/enhanced-slides:enhanced-slides A 10 minute talk about the French Revolution, group: Anna and Ben
```

Or just ask: *"Make me a presentation about the water cycle."*

Slides are written in the language you ask in, so German, French or any other language
works as well as English.

## Install
```bash
/plugin marketplace add konst4638/enhanced-slides
/plugin install enhanced-slides@enhanced-slides
```
Requires Python 3.9+ and `pip install -r requirements.txt`. Playing Morph needs
PowerPoint 2019 or Microsoft 365 (older versions fall back to a fade).

## Colours and images
Claude looks at the topic and picks a palette for it: a dark base colour from the world
of the topic and one accent (for example honey bees: dark amber brown and honey yellow).
`palette.py` checks the contrast and renders a preview. Where the audience needs to see
something real (a place, a person, an animal, a historic photo), Claude searches freely
licensed photos on Wikimedia Commons, and the image credits are added to the sources
slide automatically.

## Patterns
| Pattern | Used for |
|---|---|
| `cover` | Title slide, optionally with a photo |
| `outline` | Agenda cards that zoom into each chapter |
| `section` | Chapter title large in the centre, then it moves up into the header |
| `timeline` | Timeline, one event per click |
| `collect` | Large icon in the centre that then flies into a row (advantages, effects …) |
| `compare` | Before/after table, cell by cell |
| `boxes` | Fact boxes one after another, optionally with an image |
| `statement` | One object stays top left while sentences appear one by one |
| `image` | Thumbnail that grows to full screen |
| `sources` | Source list |
| `free` | Your own step-by-step diagrams |

The style rules are in [`skills/enhanced-slides/references/style-rules.md`](skills/enhanced-slides/references/style-rules.md),
the storyboard format in [`storyboard-format.md`](skills/enhanced-slides/references/storyboard-format.md).

## Use it without Claude
```bash
python skills/enhanced-slides/scripts/build_deck.py examples/eiffel-tower.json -o eiffel-tower.pptx
python skills/enhanced-slides/scripts/preview.py eiffel-tower.pptx
```

## How it works
- `skills/enhanced-slides/SKILL.md`: the workflow Claude follows.
- `scripts/build_deck.py`: storyboard JSON → `.pptx` (python-pptx, Morph injected as
  OOXML, icons embedded as native SVG), plus a lint for overflow and text density.
- `scripts/find_icon.py`: searches the 2,500 bundled Lucide icons.
- `scripts/palette.py`: turns a topic colour and an accent into a contrast-checked theme.
- `scripts/find_image.py` / `fetch_image.py`: search freely licensed photos on Wikimedia
  Commons, download, clean and credit them (credits go to the sources slide).
- `scripts/preview.py`: renders slides via PowerPoint (Windows) or LibreOffice and builds
  contact sheets so Claude can check its own work.

## License
MIT. Bundled icons: [Lucide](https://lucide.dev), ISC License.

Microsoft and PowerPoint are trademarks of Microsoft Corporation. This project is
independent and not affiliated with or endorsed by Microsoft.

# Enhanced Slides

**Claude Code plugin for PowerPoint presentations that build up click by click.**

A dark canvas in colours that fit the topic, white Arial Black, light line icons,
freely licensed photos where they help, and a **Morph transition on every slide**: each click adds, moves or removes exactly one element. Titles shrink
into headers, icons fly from a spotlight into a row, a summary zoom dives into each chapter
and back, and timelines grow one event at a time.

[Deutsch](#deutsch) · [English](#english)

---

## Deutsch

### Was es macht
Du sagst Claude ein Thema, Claude plant die Geschichte, schreibt ein Storyboard und baut
daraus eine fertige `.pptx` mit Morph-Übergängen, Sprechernotizen und passenden Icons.

```
/enhanced-slides:enhanced-slides Referat über die Französische Revolution, 10 Minuten, Gruppe: Anna und Ben
```

Oder einfach: *„Mach mir eine Präsentation über den Wasserkreislauf im Morph-Story-Stil.“*

### Installation
```bash
/plugin marketplace add konst4638/enhanced-slides
/plugin install enhanced-slides@enhanced-slides
```
Voraussetzungen: Python 3.9+ und `pip install python-pptx`. Zum Abspielen der
Morph-Übergänge PowerPoint 2019 oder Microsoft 365.

### Farben und Bilder
Claude schaut sich das Thema an und denkt sich eine passende Palette aus: eine dunkle
Grundfarbe aus der Welt des Themas und eine Akzentfarbe (z. B. Honigbienen: dunkles
Bernsteinbraun + Honiggelb). `palette.py` prüft die Kontraste und zeigt eine Vorschau.
Wo das Publikum etwas Echtes sehen muss (Ort, Person, Tier, historisches Foto), sucht
Claude frei lizenzierte Fotos auf Wikimedia Commons; die Bildnachweise landen
automatisch auf der Quellenfolie.

### Die Muster
| Muster | Wofür |
|---|---|
| `cover` | Titelfolie, optional mit Foto davor |
| `outline` | Gliederung mit Karten, aus denen die Kapitel herauszoomen |
| `section` | Kapiteltitel groß in der Mitte, wandert danach nach oben |
| `timeline` | Zeitstrahl, ein Ereignis pro Klick |
| `collect` | Icon groß in der Mitte, dann fliegt es in eine Reihe (Vorteile, Folgen …) |
| `compare` | Vorher/Nachher-Tabelle, Zelle für Zelle |
| `boxes` | Faktenkästen nacheinander, optional mit Bild |
| `statement` | Ein Objekt bleibt oben links, Sätze erscheinen nacheinander |
| `image` | Vorschaubild wird zum Vollbild |
| `sources` | Quellenliste |
| `free` | Eigene Schritt-für-Schritt-Diagramme |

Die Stilregeln stehen in [`skills/enhanced-slides/references/style-rules.md`](skills/enhanced-slides/references/style-rules.md),
das Storyboard-Format in [`storyboard-format.md`](skills/enhanced-slides/references/storyboard-format.md).

### Ohne Claude benutzen
```bash
python skills/enhanced-slides/scripts/build_deck.py examples/eiffelturm.json -o eiffelturm.pptx
python skills/enhanced-slides/scripts/preview.py eiffelturm.pptx
```

---

## English

### What it does
Give Claude a topic; it plans the story, writes a storyboard and builds a finished
`.pptx` with Morph transitions, speaker notes and matching icons.

```
/enhanced-slides:enhanced-slides A 10 minute talk about Wembley Stadium
```

### Install
```bash
/plugin marketplace add konst4638/enhanced-slides
/plugin install enhanced-slides@enhanced-slides
```
Requires Python 3.9+ and `pip install python-pptx`. Playing Morph needs PowerPoint 2019
or Microsoft 365 (older versions fall back to a fade).

### How it works
- `skills/enhanced-slides/SKILL.md`: the workflow Claude follows.
- `scripts/build_deck.py`: storyboard JSON → `.pptx` (python-pptx, Morph injected as
  OOXML, icons embedded as native SVG), plus a lint for overflow and text density.
- `scripts/find_icon.py`: searches the 2,500 bundled Lucide icons.
- `scripts/palette.py`: turns a topic colour and an accent into a contrast-checked theme.
- `scripts/find_image.py` / `fetch_image.py`: search freely licensed photos on Wikimedia
  Commons, download, clean and credit them (credits go to the sources slide).
- `scripts/preview.py`: renders slides via PowerPoint (Windows) or LibreOffice and builds
  contact sheets so Claude can check its own work.

### License
MIT. Bundled icons: [Lucide](https://lucide.dev), ISC License.

Microsoft and PowerPoint are trademarks of Microsoft Corporation. This project is
independent and not affiliated with or endorsed by Microsoft.

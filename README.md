# Sister Callista Roy — Roy Adaptation Model

University-level BSN nursing presentation for a ten-member group, built entirely with
Python (python-pptx + Pillow) so that every slide, diagram and text box stays editable in
PowerPoint.

**Deliverable:** `presentation/Sister_Callista_Roy_Roy_Adaptation_Model.pptx`
— 49 slides, 16:9 widescreen (13.33 × 7.5 in), speaker notes on 39 slides.

## Structure

| Slides | Content |
| --- | --- |
| 1 | Artistic cover with duotone portrait of Sister Callista Roy |
| 2 | Meet the presenting team (all ten members) |
| 3 | Presentation roadmap |
| 4 | Learning objectives |
| 5 | Roy Adaptation Model overview infographic |
| 6–45 | Ten sections, each an editorial section divider + three member slides |
| 46 | Complete theory summary diagram |
| 47 | Key learning points |
| 48 | Academic references (APA 7) + source map |
| 49 | Thank you / questions |

Sections and presenters: 01 Qusain Ali (introduction) · 02 M. Zaid (history) ·
03 Muskan (definition, philosophy, purpose) · 04 S. Zehra (major concepts) ·
05 Nadia Nabi (person, environment, health, nursing) · 06 Saba Salam (stimuli) ·
07 Ansar (coping mechanisms) · 08 Awais (four adaptive modes) ·
09 M. Shoaib (nursing process) · 10 Noor Muhammad (clinical application and conclusion).

## Design

Editorial art-magazine direction: painted splashes, organic shapes and translucent washes,
asymmetric layouts, Georgia display type with Calibri body text, and a strict green/violet
palette (emerald, forest, sage, mint, deep violet, royal purple, lavender). Clinical
photographs are duotoned into the same palette.

## Build

```bash
python3 -m venv .venv && .venv/bin/pip install python-pptx pillow numpy
.venv/bin/python art.py            # regenerate artwork + duotone photo set
.venv/bin/python build_deck.py     # write the PPTX
.venv/bin/python validate.py       # content, numbering and palette audit
.venv/bin/python render_preview.py # PIL page renders + overflow audit -> build/preview
```

`RENDER SCALE` in `render_preview.py` is an approximate page renderer (DejaVu standing in
for Calibri/Georgia), used for layout QA where LibreOffice is unavailable.

## Files

- `art.py` — procedural splashes, corner art, washes, grain and duotone treatment.
- `decklib.py` — palette, fonts, and slide-building primitives (text, bullets, cards,
  chips, framed photos, emblems, section dividers, footers, notes, alt text).
- `member_slides.py` — the thirty member slides.
- `build_deck.py` — front matter, section order, back matter; assembles and saves the deck.
- `validate.py` — checks 30+ member slides, ≥3 per member, slide numbers, palette usage.
- `assets/art/`, `assets/img/` — generated artwork and duotone photography.

References used for the academic content are listed on slide 48 (Alligood, 2018; Boston
College finding aid; Fawcett & DeSanto-Madeya, 2013; Helson, 1964; Roy, 1970, 1976, 2009;
Roy & Andrews, 1991, 1999; Roy & Roberts, 1981).

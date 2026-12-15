# Test results of conversion_ppt.py v2.1 (15 December 2026)

`tests/regress_all.sh` on the 32 decks in `tests/decks/`: each deck converted by each of four
LibreOffice versions, each inside its own Ubuntu root (`tests/setup_lo_versions.sh`); the whole
converter runs inside that root, so Python is that system's own (3.8 on Ubuntu 20.04).
Decks named `*_loNN.odp` were saved by that version - converting with the same version is the
realistic case; the others show what happens when a deck made elsewhere is converted.

* **CHECK 1** content: text, spacing, bullets, pictures byte-identical, tables, charts, equations,
  notes, every animation effect, transitions, links, footers.
* **CHECK 2** geometry: every element within 0.1 mm of the ODP.
* **CHECK 3 visual**: Impress's drawing of the ODP and LibreOffice's drawing of the PPTX at 50 dpi,
  a slide passes when no more than 0.3 % of pixels differ by more than 0.5 mm.
* **CHECK 3 overlay** (superimposable): 150 dpi, every drawn pixel must have a pixel of nearly the
  same brightness within one pixel (0.17 mm) in the other picture. Areas PowerPoint draws its own
  way (SVG pictures, equations, arrowheads that cannot be sized exactly, the up-and-down position
  of bullet symbols) are left out and named in the report.

## All 32 decks, every version

| LibreOffice | decks | CHECK 1 pass | CHECK 2 pass | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 (Ubuntu 20.04, Python 3.8) | 32 | 29/32 | 32/32 | 522/522 slides | 520/522 slides |
| 7.3.7 (22.04, Python 3.10) | 32 | 29/32 | 32/32 | 522/522 slides | 521/522 slides |
| 24.2.7 (24.04, Python 3.13) | 32 | 29/32 | 32/32 | 506/522 slides | 504/522 slides |
| 26.8.2 (26.10, Python 3.14) | 32 | 29/32 | 32/32 | 522/522 slides | 521/522 slides |

CHECK 1 fails only on the three `anim_*` decks made by 7.3, 24.2 and 26.8: their slide 26 holds
LibreOffice "physics" effects (fall, shoot …), which PowerPoint does not have (the deck made by
6.4 has none).
The report names each one and advises choosing another effect.

## Decks converted by the LibreOffice version that saved them (the realistic case)

| LibreOffice | decks | CHECK 1 | CHECK 2 | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 | anim, pictures, seminar61 | 3/3 | 3/3 | 95/95 slides | 95/95 slides |
| 7.3.7 | anim, colours, connectors, pictures, pptcheck, seminar61 | 5/6 (physics) | 6/6 | 103/103 slides | 102/103 slides (pptcheck, see below) |
| 24.2.7 | anim, colours, mirror, pictures, seminar61 | 4/5 (physics) | 5/5 | 100/100 slides | 100/100 slides |
| 26.8.2 | anim, pictures, seminar61 | 2/3 (physics) | 3/3 | 95/95 slides | 95/95 slides |

## Every remaining warning, explained

* **pptcheck_lo73, slides 1-2 (all versions).** This deck draws red marker lines exactly on
  Impress's text baselines (it is meant for a screenshot in PowerPoint). A line that sits on a
  baseline makes a 1-pixel rounding difference visible in the overlay; the text baselines
  themselves are within 0.05 mm. In LibreOffice 6.4 only, its PPTX *reader* draws the title of slide
  1 0.15 mm lower and some lines of slide 2 up to 0.2 mm off; the same file read by 7.3 shows only
  the 1-pixel rounding on slide 2 that every version shows.
* **seminar61_lo268 converted by 24.2 (16 slides).** The deck was saved by 26.8. Impress 24.2
  paints "automatic" text in the dark table cells black, Impress 26.8 (where the author made it)
  white. The PPTX keeps white, as the author saw it, and the report says the file was saved by a
  newer LibreOffice. Converted by 26.8 itself, the deck passes everything.
* **Physics animations** as above.

## What changed, measured on these decks

The overlay check is new in v2.1. Its first runs were made before this round's repairs (left);
v2.1 is on the right (slides that can be laid exactly on top of the Impress slide):

| Deck | before | v2.1 |
|---|---|---|
| seminar61 (61 slides, four versions × four decks) | 41-43 of 61 | 61 of 61 (24.2 with the 26.8 deck: 44, see above) |
| deck1, deck1a | 3 of 5 | 5 of 5 |
| rich2 | 2 of 3 | 3 of 3 |
| anim (29 slides) | 28 of 29 | 29 of 29 |
| mirror_lo24 converted by 6.4 and 26.8 | 0 of 2 | 2 of 2 |
| colours (new): automatic text on dark fills, dark slide and dark master | text would be black in PowerPoint | Impress's colour written, 3 of 3 |

Also measured on a separate 24.2 deck with table designs: 1.7 % of pixels differed (rows grew
because PowerPoint's cell padding is larger, and white text where Impress draws black); now 0.00 %.

## Validation

`tests/validate.sh` on all 128 outputs (32 decks × 4 versions):

* package rules (content types, relationships, ids, well-formed XML): 128 of 128 without problems
* Microsoft Open XML SDK 3.5.1 (Office 365 rules): 128 of 128 with 0 errors
* XSD schemas (`OOXML_XSD_VALIDATOR` = office/validate.py of Anthropic's pptx skill): 128 of 128 valid

The converter is also checked with Python 3.8 (`py64 -m py_compile`), pyflakes clean.

## What cannot be proven here

PowerPoint does not run on Linux. "Looks the same" is measured against LibreOffice's PPTX reader,
which follows PowerPoint's line model. Things PowerPoint is known to do its own way are listed in
the report of every conversion (bullet height, hyperlink underline, arrowhead sizes, "shrink text
on overflow"). A screenshot of the converted `tests/decks/pptcheck_lo73.odp` in PowerPoint
(red lines at Impress's text baselines and under its bullets) would settle the bullet position.

# Test results of conversion_ppt.py v2.2 (15 December 2026)

What is new in v2.2:

* **Arrowheads drawn exactly.** PowerPoint has nine arrowhead sizes. Where none of them matches
  Impress's arrowhead (more than 0.1 mm off), the arrow is now drawn as one shape exactly as Impress
  draws it: the line and its arrowhead(s), with the same name, colour, width, dashes and transparency.
  This works for straight lines, connectors, curves ("curly" arrows), polylines and arcs, also
  inside groups. The shape stays movable, resizable and recolourable; a connector redrawn this way
  no longer follows its shapes (the report says how many).
* **Equations at Impress's size and place.** The size is taken from Impress's own drawing of the
  formula. The stored view area that v2.1 used is not reliable: LibreOffice 24.2 can write it in
  twips, and on `deck1` it gave 48 pt where Impress draws 63.6 pt. Impress does not centre a formula
  in its frame (up to 1.7 mm off on `deck1`, up to 0.6 mm on `equations_lo*`), so the PowerPoint
  equation is centred on the spot where Impress draws it.
* **Fixed: equations under LibreOffice 26.8.** 26.8 writes its own picture of each equation, with the
  same shape number, next to the PowerPoint equation. v2.1 therefore skipped every equation under
  26.8 (PowerPoint showed them at 18 pt). Now 30 of 30 are repaired with every version.
* **Fixed: arrowheads on arcs** were never resized: every LibreOffice version writes the arc's end
  arrow as the PowerPoint "tail end", and v2.1 looked for the other end.
* New test decks: `arrows_lo73/lo24` (reaction, dashed, equilibrium, hairline, red, transparent,
  curly, polyline, arc and grouped arrows) and `equations_lo73/lo24` (ten chemistry formulas, one
  enlarged, one on a coloured panel), with their generators `tests/make_arrow_deck.py` and
  `tests/make_equation_deck.py`.

## All 36 decks, every version

`tests/regress_all.sh`: each deck converted by each of four LibreOffice versions, each inside its
own Ubuntu root (`tests/setup_lo_versions.sh`).

| LibreOffice | decks | CHECK 1 pass | CHECK 2 pass | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 (Ubuntu 20.04, Python 3.8) | 36 | 33/36 | 36/36 | 530/530 slides | 528/530 slides |
| 7.3.7 (22.04, Python 3.10) | 36 | 33/36 | 36/36 | 530/530 slides | 529/530 slides |
| 24.2.7 (24.04, Python 3.13) | 36 | 33/36 | 36/36 | 514/530 slides | 512/530 slides |
| 26.8.2 (26.10, Python 3.14) | 36 | 33/36 | 36/36 | 530/530 slides | 529/530 slides |

Compared deck by deck with v2.1: no deck changed its result; the four new decks pass every check on
every version. Per version, 70 arrows are drawn exactly and 30 equations are repaired.
Largest CHECK 2 deviation per conversion: 0.00 mm in 91, 0.01 mm in 42, 0.02 mm in 7, 0.03 mm in 2,
0.04 mm in 2 (144 conversions).

CHECK 1 fails only on the three `anim_*` decks made by 7.3, 24.2 and 26.8: their slide 26 holds
LibreOffice "physics" effects (fall, shoot …), which PowerPoint does not have. The report names
each one and advises choosing another effect.

## Decks converted by the LibreOffice version that saved them (the realistic case)

| LibreOffice | decks | CHECK 1 | CHECK 2 | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 | anim, pictures, seminar61 | 3/3 | 3/3 | 95/95 slides | 95/95 slides |
| 7.3.7 | anim, arrows, colours, connectors, equations, pictures, pptcheck, seminar61 | 7/8 (physics) | 8/8 | 107/107 slides | 106/107 slides (pptcheck) |
| 24.2.7 | anim, arrows, colours, equations, mirror, pictures, seminar61 | 6/7 (physics) | 7/7 | 104/104 slides | 104/104 slides |
| 26.8.2 | anim, pictures, seminar61 | 2/3 (physics) | 3/3 | 95/95 slides | 95/95 slides |

## Every remaining warning, explained

Unchanged from v2.1:

* **pptcheck_lo73, slides 1-2.** Marker lines lie exactly on Impress's text baselines, so a 1-pixel
  rounding difference shows in the overlay (the baselines themselves are within 0.05 mm). LibreOffice
  6.4's PPTX *reader* also draws a few of its lines up to 0.2 mm off.
* **seminar61_lo268 converted by 24.2 (16 slides).** Saved by 26.8; Impress 24.2 paints
  "automatic" text in dark table cells black, 26.8 (where the author made it) white. The PPTX keeps
  the author's white and the report says the deck was saved by a newer LibreOffice.
* **Physics animations** as above.

## Further checks

* Validation of all 144 outputs (`tests/validate.sh`): package rules 144/144, Microsoft Open XML SDK
  3.5.1 144/144 with 0 errors, XSD schemas 144/144 valid. The exactly drawn arrows (custom geometry
  with `fill="none"` line paths and `stroke="0"` head paths) are schema-valid.
* Python 3.8 compile, pyflakes clean.
* Without numpy and fontTools: converts and checks; the report says the pixel overlay needs numpy
  and names the one CFF font that could not be embedded.
* Folder with a broken file: the others are converted, the broken one gets a plain message.
* The arrow and equation decks again after the last change: output identical.

## What cannot be proven here

PowerPoint does not run on Linux, and its math font Cambria Math is not available here. Arrows are
proven exact through LibreOffice's PPTX reader, which draws custom shapes the way PowerPoint does.
Equations: size and centre are Impress's. Cambria Math is shaped a little differently from Impress's
formula fonts, so a formula can come out slightly wider or narrower; where PowerPoint puts it up and
down inside its centred box can only be seen in PowerPoint. Screenshots of the converted
`tests/decks/equations_lo73.odp`, `arrows_lo73.odp` and `pptcheck_lo73.odp` in PowerPoint would
settle these.

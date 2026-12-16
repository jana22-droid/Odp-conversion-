# Test results of conversion_ppt.py v2.3 (16 December 2026)

v2.3 answers the report of a real 46-slide talk converted by v2.2 with LibreOffice 24.2. The new rule
asked for: **every object within 0.01 mm of the .odp** (CHECK 2; before: 0.1 mm). 0.01 mm is the
smallest step an .odp file stores.

## What the report showed, and what each line was

Each failure type was rebuilt in a test deck (`tests/decks/transform_lo24/lo73.odp`, made by
`tests/make_transform_deck.py`) and measured on LibreOffice 6.4, 7.3, 24.2 and 26.8.

| Report line (v2.2) | What it was | v2.3 |
|---|---|---|
| `'shape': off by 14.15 mm, rotation off by 90.00 deg` | A turned polygon, polyline or curve. LibreOffice writes the turn into the points of the drawing (box without turn). The drawing was in the right place (0.00 % of pixels differ); v2.2 compared boxes. | CHECK 2 compares such shapes point by point with Impress's own drawing. |
| `'shape': off by 0.00 mm, rotation off by 180.00 deg` (12 shapes) | A shape flipped up-down. Impress stores "flip vertical" of rectangles, ellipses, polygons and pictures as a half turn, PowerPoint as a flip: the same placement. | CHECK 2 compares where the four corners land, so turn and mirror are measured together, whichever way a file writes them. |
| `'text': off by 0.11 mm … 4.06 mm` (19 boxes) | Text boxes whose size Impress recalculates when the file opens (auto-growing). | Found a v2.2 bug that gives this pattern ("auto-growing boxes put back", below); fixed. Without the .odp it cannot be proven that these are the same boxes. |
| `Geometry put back … slide 7 '' (0.59 mm) …` | Unnamed objects moved back to their stored size. For auto-growing boxes that stored size is outdated. | Fixed (below). Unnamed objects are now named in the report by kind, first words and place on the slide. |
| `"Abyssinica SIL" / "Linux Libertine O" is not installed on this PC` | The fonts are missing on the converting PC. | Unchanged, true: install `fonts-sil-abyssinica`, `fonts-linuxlibertine` and `python3-fonttools` (Linux Libertine O is a CFF font). Tested: hiding a font does not by itself make CHECK 2 or CHECK 3 fail (seminar61_lo24 without Abyssinica SIL: 170/170, 61/61, 61/61). |
| `"Standard Symbols PS" could not be embedded` | The font's licence allows only read-only embedding. | Unchanged, true. |

Bugs found and fixed:

* **Auto-growing boxes put back to an outdated size.** A text box or custom shape whose file says
  nothing about growing *does* grow in Impress (the default; measured on all four versions: a box
  saved 1 cm high is drawn and exported at the height of its text). v2.2 read "nothing" as "does not
  grow" and put such boxes back to their stored size, also boxes turned by a quarter turn: 16-33 mm
  on the test deck. CHECK 2 compared against the same outdated numbers and passed, and LibreOffice's
  re-render grew the boxes again, so only PowerPoint would have shown it.
* **Lines 0.02 mm short (LibreOffice 6.4).** Impress draws polygons, polylines and curves one 0.01 mm
  step larger than their stored size (measured on all four versions with a hand-edited file). 6.4's
  export has that right; v2.2 shortened them to the stored size. Polygons, polylines and curves are
  now placed on the points Impress draws (`fix_drawn_outlines` where the export is off).
* **Grown callouts (26.8, deck saved by 24.2).** Impress 26.8 lays some shapes with text out 0.02 mm
  taller than 24.2 saved them. A callout's drawing reaches beyond its box (the tail), so its size
  cannot be read from the drawing. A third reading was added: the .odp saved once more by the same
  LibreOffice (about 1.7 s for 61 slides). A size is taken when it and the export agree.

Negative test (`tests/geom_negative.py`): the converted transform deck is damaged on purpose. A lost
up-down mirror, an extra half turn, one polygon point 0.05 mm off, a picture's lost mirror and a text
box moved 0.02 mm are each reported; the untouched file passes.

## All 38 decks, every version

`tests/regress_all.sh`: each deck converted by each of four LibreOffice versions, each inside its
own Ubuntu root (`tests/setup_lo_versions.sh`). Run twice in full (the table is the second run),
then the key decks (transform ×2, mirror, arrows, anim, connectors, shapes, deck1) a third time on
every version with the file exactly as delivered: all pass CHECK 2, CHECK 3 visual and overlay.

| LibreOffice | decks | CHECK 1 pass | CHECK 2 pass (0.01 mm) | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 (Ubuntu 20.04, Python 3.8) | 38 | 35/38 | 38/38 | 544/544 slides | 542/544 slides |
| 7.3.7 (22.04, Python 3.10) | 38 | 35/38 | 38/38 | 544/544 slides | 543/544 slides |
| 24.2.7 (24.04, Python 3.13) | 38 | 35/38 | 38/38 | 528/544 slides | 526/544 slides |
| 26.8.2 (26.10, Python 3.14) | 38 | 35/38 | 38/38 | 544/544 slides | 543/544 slides |

Largest CHECK 2 deviation per conversion: 0.00 mm in 118, 0.01 mm in 34 (152 conversions; v2.2 at
its 0.1 mm rule: up to 0.04 mm). Compared deck by deck with v2.2: every one of the 36 older decks
has the same result on every version, now under the ten times stricter CHECK 2. The two new
transform decks pass every check on every version.

CHECK 1 fails only on the three `anim_*` decks made by 7.3, 24.2 and 26.8: LibreOffice "physics"
effects (fall, shoot …), which PowerPoint does not have; the report names each one.

### Decks converted by the LibreOffice version that saved them (the realistic case)

| LibreOffice | decks | CHECK 1 | CHECK 2 | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 | anim, pictures, seminar61 | 3/3 | 3/3 | 95/95 slides | 95/95 slides |
| 7.3.7 | anim, arrows, colours, connectors, equations, pictures, pptcheck, seminar61, transform | 8/9 (physics) | 9/9 | 114/114 slides | 113/114 slides (pptcheck) |
| 24.2.7 | anim, arrows, colours, equations, mirror, pictures, seminar61, transform | 7/8 (physics) | 8/8 | 111/111 slides | 111/111 slides |
| 26.8.2 | anim, pictures, seminar61 | 2/3 (physics) | 3/3 | 95/95 slides | 95/95 slides |

Every remaining warning is one already explained in `docs/results_v2.2.md`: the `pptcheck_lo73`
marker lines that lie exactly on text baselines (1-pixel rounding; 6.4's PPTX reader), the 26.8-saved
`seminar61_lo268` opened in 24.2 (automatic text colour in dark table cells differs between those
two LibreOffice versions; the report says the deck was saved by a newer LibreOffice), and the
physics animations.

## Further checks

* Validation of all 152 outputs of the second full run (`tests/validate.sh`): package rules 152/152,
  Microsoft Open XML SDK 3.5.1 152/152 with 0 errors, XSD schemas 152/152 valid.
* `tests/geom_negative.py` on the converted transform deck: the untouched file passes, all five
  planted faults are caught.
* Python 3.8 compile, pyflakes clean.
* Without numpy and fontTools (`python3 -S`, as on a PC without them): converts and checks; the
  report says the pixel overlay needs numpy and names the one CFF font that could not be embedded.
* Folder with a good, a corrupt and an empty file, with spaces and accents in the names: the good
  one is converted, the other two get a plain message, the folder run continues.

## What cannot be proven here

PowerPoint does not run on Linux. "Looks the same" is proven through LibreOffice's PPTX reader, which
follows PowerPoint's line model. Two limits remain:

* Mirrored custom shapes: Impress's own rounding places them up to 0.02-0.03 mm differently in the
  stored box, its export and its drawing (size unchanged). The PPTX gets the stored box, so CHECK 2
  passes; the difference to Impress's drawing is below what the overlay can see (0.17 mm).
* Text in a framed box (visible outline or fill) without a top margin can sit up to about 0.5 mm
  lower in PowerPoint than in Impress, where PowerPoint puts the first line lower (the report says
  how much). A text box without outline is moved up instead (invisible), but a framed box would
  show the move, and PowerPoint has no negative spacing above the first line.

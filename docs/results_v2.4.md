# Test results of conversion_ppt.py v2.4 (18 December 2026)

v2.4 comes from a review of another version of the script that the user received from a different
AI assistant (described in a PDF the user shared). The question was whether that version works
better, worse or the same as v2.3, and whether anything in it should be taken over. Both were run
on the same 38 test decks with the same four LibreOffice versions (6.4.7, 7.3.7, 24.2.7, 26.8.2):
152 conversions each.

## The other version, measured

What it is: v2.2 with 393 lines added and 62 removed. It prints "2.3", but it has none of v2.3's
fixes, and its CHECK 2 still allows 0.1 mm (v2.3: 0.01 mm). It adds:

1. **A pixel-exact check.** Every slide of the .pptx must give exactly the same pixels as the .odp at
   150 dpi; otherwise the file ends with "✖ Result: Differences remain or verification is
   incomplete".
2. **Text "alignment".** It renders both files with LibreOffice, measures where the words land, and
   moves the text inside its box (by trading left/right and top/bottom margins) until LibreOffice's
   rendering of the .pptx matches.
3. Smaller things: CHECK 1 errors that used to be silent become problems, a lock-file refusal, an
   atomic report write, options anywhere on the command line, exit code 130 on Ctrl-C.

Results (each line: all 38 decks):

| | other version | v2.3 |
|---|---|---|
| decks ending "✖ Result" | 152/152 (every deck, every version) | - |
| pixel-exact slides ("Exact" ok) | 0/152 decks | - |
| other ✖ lines, 24.2 / 7.3 / 26.8 | 53 / 53 / 53 (the same as v2.2) | 15 / 15 / 15 |
| other ✖ lines, 6.4 | 63 | 15 |
| `transform_lo24/lo73`, CHECK 2 failures per deck | 19 (6.4: 24) | 0 |
| run time against v2.2 (24.2 / 7.3; one run each, other tests running at the same time) | about +52 % / +60 % | - |
| package rules, Open XML SDK (24.2 and 6.4 outputs) | 76/76 valid, 0 errors | valid |

* **The 15 ✖ lines of v2.3** are the LibreOffice "physics" animations of the three `anim_*` decks
  (fall, shoot …), which PowerPoint does not have. The other version reports them too.
* **The 38 extra ✖ lines** are on the two transform decks. They are the false alarms that v2.3
  removed ("polygon_rot90 off by 20.01 mm, rotation off by 90°": a turned polygon whose drawing is
  in the right place). Under 6.4 there are also the polylines that v2.2 made 0.02 mm short.
* **A real fault the other version keeps:** auto-growing text boxes put back to their outdated
  stored size (transform deck: 16-33 mm, for example "grow_top off by 33.36 mm"). Its pixel check
  cannot see this, because LibreOffice grows the boxes again when it reads the .pptx; PowerPoint
  would not.
* **Why "pixel-exact" fails every deck.** Example `s80` (one slide, six fonts) with v2.3 under 24.2:
  15,027 of 1.54 million pixels differ, yet in the two PDFs LibreOffice writes, every word lies
  within 0.010 mm sideways and 0.050 mm up and down (the 0.05 mm is PowerPoint's whole-percent line
  spacing; see the v2.3 results). The total amount of ink is the same (ratio 0.9999-1.0001). The
  differences come from the rasteriser placing glyph edges on whole pixels (0.17 mm at 150 dpi): a
  line 0.01 mm lower can land one pixel lower. A rule that fails every file, however close, tells
  the user nothing, so it was not taken over. v2.3's overlay (every pixel must find a match of nearly
  the same brightness within one pixel) measures the same thing and passes these.
* **The text "alignment".** Under 24.2 it moved the text of 1,643 boxes in 27 decks (2,912 margin
  changes). 2,902 of them are 0.01-0.03 mm: LibreOffice's own rounding step. They make LibreOffice's
  reader agree pixel by pixel, but LibreOffice's reader is not PowerPoint: in PowerPoint's line
  model the same nudge moves text away from Impress's position as often as towards it (example: the
  "auto start" line went from 0.009 mm too high to 0.011 mm too low). No picture or table was moved,
  and its SVG preview step kept nothing.
* **Its one real catch:** `deck1` slide 5, a box with "Shrink text on overflow", moved 0.71 mm.
  Following this up found a fault in every version so far, including the other one (below).

## Fixed in v2.4: "Shrink text on overflow"

PowerPoint draws such text at the size stored in the file (`fontScale`) and shrinks it again only
when the text is edited. LibreOffice's export stores a size that is not the one Impress shows:

| LibreOffice | deck1 | rich2 | seminar | seminar61_lo24 |
|---|---|---|---|---|
| 6.4: stored → Impress shows | 1.4 → 11.2 pt | 5.8 → 11.5 pt | 25.6 → 27.5 pt | 18.3 → 19.6 pt |
| 7.3 | within 0.05 pt | within 0.05 pt | within 0.05 pt | within 0.05 pt |
| 24.2 | 12.1 → 12.0 pt | 13.5 → 14.0 pt | 26.5 → 26.0 pt | 17.9 → 18.0 pt |
| 26.8 | 11.2 → 11.0 pt | within 0.05 pt | 29.6 → 30.0 pt | 20.4 → 20.0 pt |

v2.4 stores the size Impress shows (read from Impress's own drawing, the SVG export) and gives the
lines the spacing Impress gives shrunk text. How Impress does that was taken from LibreOffice's
source code (editeng `impedit3.cxx`, svx `svdotext.cxx`, oox `drawingml.cxx`, branches 6.4, 7.3,
24.2 and master):

* 7.3 and older stretch the font height and the paragraph gaps by one whole percentage, cut to whole
  1/100 mm; they write that percentage and never a spacing reduction.
* 24.2 and newer round the shrunk font to whole points and shrink line heights and paragraph gaps
  by a separate spacing scale (written as `lnSpcReduction`). 26.8 uses PowerPoint's steps (92.5 %,
  85 %, 77.5 % … with 90 % or 80 % spacing).
* Which rule applies is read from what the export writes, not from the version number. 24.2 can
  write a whole percentage without a spacing reduction (base font 18, 36, 54 or 72 pt at 25, 50 or
  75 %), so one box that shows the newer rule decides for all boxes of that file.

Where the lines land (PowerPoint's line model against the baselines Impress draws; largest error of
any line in the box):

| LibreOffice | deck1 | rich2 | seminar | seminar61_lo24 |
|---|---|---|---|---|
| 6.4 v2.3 → v2.4 | −22.30 → −0.06 mm | −13.09 → 0.00 mm | −0.95 → −0.01 mm | −0.80 → −0.01 mm |
| 7.3 | +0.08 → −0.06 mm | +0.07 → 0.00 mm | +3.74 → −0.01 mm | +3.49 → −0.01 mm |
| 24.2 | −0.72 → +0.12 mm | −1.80 → +0.03 mm | +0.65 → 0.00 mm | −0.35 → 0.00 mm |
| 26.8 | −0.62 → −0.07 mm | −0.97 → +0.03 mm | −1.15 → −0.02 mm | +3.27 → −0.01 mm |

What remains (up to 0.12 mm on the 7th line of deck1 under 24.2) is PowerPoint's line spacing in
whole percents, the same limit as for all wrapped text: there the best whole percent (75 %) leaves
0.02 mm per line (74 % would give −0.18 mm). Also measured, with the same result: deck1a on all four
versions (−0.06 / −0.06 / +0.12 / −0.07 mm) and seminar61 saved and converted by the same version
(6.4, 7.3, 26.8: −0.01 mm). Boxes that are not shrunk are not touched: in all 152 conversions the
files differ from v2.3's only on the slides with shrunk text (deck1/deck1a slide 5, rich2 slide 3,
seminar slide 1, slide 2 of the four seminar61 decks).

This cannot be shown by rendering: all four LibreOffice versions ignore the stored size when they
read a .pptx and shrink the text again by their own rule (tested by writing 60 %: same picture). So
CHECK 1 now compares the stored size with the size Impress draws (to 0.05 pt) and lists it
("2/2 text sizes in 'Shrink text on overflow' boxes"), and CHECK 3 leaves these boxes out of the
picture comparison as before. The user's own 46-slide deck has no such box (its report has no
"Autofit" line).

## Taken over from the other version

* CHECK 1: a comparison that could not run (bullets, footers, links, now also shrunk text sizes) is
  named in a warning ("could not be compared … look at them in PowerPoint") instead of being skipped
  silently. Not taken: making it a ✖, because the file itself may be fine.
* Exit code 130 after Ctrl-C. Tested: the interrupted file's report now says "✖ Stopped … the PPTX
  next to this report is unfinished … convert the file again" (before, it could read "0 problems"
  next to LibreOffice's raw export), and the console says the same.
* Options may come before, between or after the file names.
* The report is written to a temporary file and renamed, so a full disk leaves no half report; if it
  cannot be written, the console says so (tested with a folder where the report should go).
* In a milder form: a LibreOffice lock file next to the .odp (Impress has it open) gives a warning,
  because changes not saved yet are not in the PPTX. The other version refuses to convert such a
  file; a lock file left behind after a crash would then block it for good, so v2.4 converts and
  warns.

Found while checking v2.4 three times, and fixed:

* A repair that fails is undone (as before), and now so are the notes it left for later steps and
  the checks (for example the shrink data, the deliberate paragraph-gap changes), and its "✔ … done"
  lines are taken out of the report. Tested by planting a fault after the shrink repair: the box
  keeps LibreOffice's values, the line model does not use the undone data, and CHECK 1 says
  "PowerPoint will show its text at 12.13 pt, Impress shows it at 11.99 pt … look at this box once
  in PowerPoint". The line model also uses the shrink data only if the box still carries the scale
  the repair wrote.
* The first draft told 24.2's way of shrinking from 7.3's by the box alone. 24.2's source (and the
  same arithmetic run in Python) shows that it, too, can write a whole percentage without a spacing
  reduction - 16 of the 179 possible values for an 18 pt base font - and such a box would have had its
  paragraph gaps scaled like 7.3's. Now one telling box anywhere in the file decides (tested on a
  made-up 18 pt box at 50 %: drawn 9.0 pt, gaps unscaled).

Not taken over: pixel-exact pass/fail and text nudging (above), and the 0.1 mm CHECK 2.

## All 38 decks, every version

`tests/regress_all.sh`, run twice in full: once before the last three safety changes (the
newer-engine rule, the rollback of notes, the lock-file warning) and once with the file exactly as
delivered. The two runs give the same files (apart from time stamps inside embedded fonts and chart
workbooks) and the same results.

| LibreOffice | decks | CHECK 1 pass | CHECK 2 pass (0.01 mm) | CHECK 3 visual | CHECK 3 overlay |
|---|---|---|---|---|---|
| 6.4.7 (Ubuntu 20.04, Python 3.8) | 38 | 35/38 | 38/38 | 544/544 slides | 542/544 slides |
| 7.3.7 (22.04, Python 3.10) | 38 | 35/38 | 38/38 | 544/544 slides | 543/544 slides |
| 24.2.7 (24.04, Python 3.13) | 38 | 35/38 | 38/38 | 528/544 slides | 526/544 slides |
| 26.8.2 (26.10, Python 3.14) | 38 | 35/38 | 38/38 | 544/544 slides | 543/544 slides |

This is v2.3's table, line for line: every check result of all 152 conversions is the same as v2.3's,
and the files differ from v2.3's only on the slides with shrunk text. Largest CHECK 2 deviation:
0.00 mm in 118 conversions, 0.01 mm in 34. CHECK 1 fails only on the LibreOffice "physics"
animations of the three `anim_*` decks; the warnings are those explained in `docs/results_v2.3.md`
(`pptcheck_lo73` marker lines on text baselines; `seminar61_lo268` opened in the older 24.2).

Further checks, with the delivered file:

* Validation of all 152 outputs (`tests/validate.sh`): package rules 152/152, Microsoft Open XML SDK
  3.5.1 152/152 with 0 errors, XSD schemas 152/152 valid.
* `tests/geom_negative.py` on the converted transform deck: the untouched file passes, all five
  planted faults are caught.
* Python 3.8 compile (and the whole 6.4 run under Python 3.8), pyflakes clean.
* Without numpy and fontTools (`python3 -S`): converts and checks deck1, writes the same font scale
  for the shrunk box, and the report names what is missing.
* Folder with a good, a corrupt and an empty file, with spaces and accents in the names: the good
  one is converted, the other two get a plain message, the folder run continues; no half-written file
  is left. Interactive prompt (no arguments) works. Ctrl-C: exit code 130, report says "unfinished".
* Fault test: a repair that fails after doing its work is undone completely (see above).

## What cannot be proven here

PowerPoint does not run on Linux. The two limits of v2.3 remain (mirrored custom shapes rounded by
Impress itself by up to 0.02-0.03 mm; framed text boxes without a top margin). For shrunk text it is
not known here whether PowerPoint rounds a scaled size such as 28 pt × 39.888 % to a step of its
own; the stored scale is the one that gives Impress's size exactly. Opening `deck1.odp` converted
(slide 5) in PowerPoint settles this: the text must fill the box as it does in Impress.

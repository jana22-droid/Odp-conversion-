# conversion_ppt — ODP → PPTX converter (handoff for Claude Code)

> The full, authoritative brief is **conversion_ppt_brief.pdf** (the user gives it to you). This file
> is the short version plus the current state. If they disagree, the PDF wins.

You are continuing an existing, working project. **Do not start from scratch.**
**All building and testing happens in your own environment** — the user only runs the install
commands you give them and the finished script on their Ubuntu machine. Read this file, then
`conversion_ppt.py` (≈6,500 lines, single file, Python 3.8+ standard library only; `fontTools`,
`numpy` and `ffmpeg` are optional speed/quality extras).

## 1. What the user needs (their words, condensed)

The user (MSc Chemistry) makes talks in **LibreOffice Impress (.odp) on Linux** and presents on
**Windows PCs with Microsoft PowerPoint** (carried on a pen drive). Plain LibreOffice export moves
things around. Requirements, in priority order:

1. **Nothing lost, nothing moved.** Every text box, picture, table, chart, equation, GIF (all
   frames), video/sound, speaker note, hyperlink, font, slide transition and **every animation**
   must arrive in the PPTX; positions and sizes must match the ODP to well under 0.1 mm; text must
   wrap and break into lines exactly as in Impress. Pictures byte-for-byte where possible.
2. **Fully editable in PowerPoint** (and still correct when reopened in Impress). Never flatten
   slides or text to images.
3. **No manual corrections.** The tool repairs what LibreOffice gets wrong, then *proves* it with
   its own checks, and explains anything it could not guarantee in plain language.
4. **Any Impress version.** The conversion engine is whatever LibreOffice is installed (the user has
   **LibreOffice 7.3.7.2 on Ubuntu 22.04**; an older machine runs **Ubuntu 20.04 = LibreOffice 6.4**).
   After 7.6, LibreOffice switched to year-based numbers (24.2, 24.8, 25.2 … 26.8); there is no
   "LibreOffice 8". The script handles *what each version actually writes*, never branches on
   version numbers.
5. Script asks for a path (a file **or** a folder containing .odp files), recognises the decks, lets
   the user pick, converts a whole folder. Crash-free: any failure inside one repair rolls that
   repair back and the file is still written; a broken file in a folder does not stop the others.
6. User's standing rule for code: triple-check and test before delivering; fool-proof.

## 2. How the script works (pipeline in `convert_one`)

1. LibreOffice headless export (`LibreOffice.convert`, private profile, retry). Binary chosen by
   env `CONVERSION_PPT_SOFFICE`, else `soffice`/`libreoffice`/common paths (`find_soffice`).
   Empty and password-protected files are refused with a plain message before that.
2. Scan both sides: `OdpDoc`/`scan_odp`, `scan_pptx`, pairing with `pair_elements` (difflib on
   element classes; footer/date/slide-number placeholders only pair with each other; leftovers by
   name). `odp_layout_boxes` reads LibreOffice's SVG export for the laid-out size of auto-growing
   text boxes (Impress recalculates them on load; the stored size can be stale) and for which custom
   shapes Impress actually draws.
3. Repairs, each wrapped in `safe(name, fn, …)` = snapshot → run → roll back on exception + warning.
   Order: Fonts → Names → Footers → Tables(merged text) → Tables(cell anchor) → Paragraphs → Text →
   Equations → Text boxes → Text wrap → Links → Autofit → Charts → Charts(styles) → Pictures →
   Pictures(tile fills) → Colours → Shapes(geometry) → Shapes(undrawn) → Images(linked) → Media →
   Animations → Tables(grid) → Geometry → (snapshot for the visual check) → Tables(line model) →
   Package(content types).
4. Integrity test (package reopens), publish final file (fallback to raw export if broken).
5. Checks (each `guarded`): **CHECK 1** content (text, paragraph spacing/indents, bullets and
   numbering per paragraph, pictures byte-identical, GIF frames, tables/cells, charts, equations,
   notes, every animation effect, transitions, footer fields, hyperlink targets), **CHECK 2**
   geometry (0.1 mm), **CHECK 3** visual (LibreOffice renders ODP and PPTX → pdftoppm 50 DPI →
   1-pixel-shift-tolerant diff, warn above 0.3 % of pixels per slide).
6. Report `<name>_conversion_report.txt` next to the output + console summary + exit code.

### Repairs and the measured models behind them (keep these — they were measured, not guessed)
* **Fonts** (`fix_fonts`): non-Windows fonts embedded as uncompressed EOT `.fntdata` (`ttf_to_eot`,
  fsType licence check, CFF→TTF via fontTools; works without `cu2qu` too); metric twins renamed.
* **Line model** (`_layout_paragraphs`, `_line_metrics`, `_line_split`): Impress line height =
  font ascent+descent; PowerPoint/LibreOffice-PPTX use 1.2 × size with ascent = 1.0 × size.
  Proportional spacing P: P<1 → ascent' = min(asc, 0.8·P·H), height = P·H; P>1 → ascent' =
  asc + (P−1)·H. Fixed F → ascent' = F − desc. `spcPct` read as integer percent. Super/subscript:
  escaped run counts at full size and again at 58 % shifted by esc·size.
* **Paragraph gaps**: Impress max(after, before), PowerPoint adds; first space-before ignored;
  ascent/descent split absorbed; deliberate changes recorded in `pkg.gap_corr` for CHECK 1.
* **First-line offset** via insets; borderless top-anchored boxes start higher (`pkg.lifted`,
  honoured by `fix_geometry` and CHECK 2).
* **Table cells**: compensation via `marT/marB` + lnSpc; LibreOffice ignores it on reopen, so CHECK 3
  renders a reference copy taken before that step. Merged cells: covered text moved to the anchor.
  6.4 writes the cell anchor only on bodyPr → copied to `a:tcPr anchor` (`fix_table_anchor`).
* **Names** (`fix_names`): 6.4 drops object names → restored (PowerPoint's selection/animation pane).
* **Footers** (`fix_footers`): 6.4 drops slide footer/date/number placeholders → re-added from the
  layout/master. All versions write them last (on top); Impress draws master objects *behind* the
  slide → moved to the front of `spTree` (`_footers_to_back`).
* **Auto-growing text boxes** (`apply_layout_boxes`): true laid-out size from the SVG export;
  `fix_geometry` leaves boxes alone whose laid-out size is unknown.
* **Undrawn shapes** (`fix_undrawn_shapes`): type-only custom shapes Impress draws nothing for
  (e.g. "frame") get an empty geometry instead of a guessed outline.
* **Paragraph properties** (`fix_paragraph_props`): LO 7.3 drops spacing/indents → filled from ODP.
* **Links** (`fix_hyperlink_color`): Impress paints a link in its link colour (dark blue #000080)
  unless the linked words or their paragraph carry a colour of their own — colours from shape or
  placeholder *styles* do not count (measured identical on 6.4/7.3/24.2/26.8). Run colour set
  accordingly + `ahyp:hlinkClr val="tx"`. PowerPoint always underlines links (reported).
* **Colours** (`fix_theme_colors`): 7.6+ keeps a theme link next to each colour; when stale the
  export writes the theme colour → plain colour restored on shapes, lines, picture borders and
  table cells (`odp_cell_fills`).
* **Pictures**: original bytes restored; GIF frames kept; SVG kept as `asvg:svgBlip`; TIFF/EMF/WMF
  byte-identical; linked pictures embedded. Tiled picture fills: ≤7.3 writes a bare `<a:tile/>`
  (starts top-left) → tile settings from the ODP, reference point default centre (`fix_tile_fills`).
* **Charts**: minimal xlsx built for 'Edit Data'; empty charts get a valid type; 26.x chart style
  parts rewritten to pass the schema (`fix_chart_styles`: `cs:schemeClr`→`a:schemeClr`, empty
  `cs:dataPointMarkerLayout`).
* **Equations** (`fix_math`): OMML sizes from BaseFontHeight × scale; accents as combining marks
  (`^`→U+0302 …); `mc:Fallback` PNG crop for LibreOffice.
* **Media**: 7.3 drops videos → re-added (`p14:media`, poster frame).
* **Shapes**: broken custGeom of round-rect/octagon/cross → presets; exact outlines from the ODF
  enhanced-geometry evaluator for stretched legacy shapes (`OUTLINE_SHAPES`).
* **Animations** (`fix_animations`): effect-by-effect comparison of ODP `anim:*` and PPTX `p:timing`
  (class, preset, target, paragraph builds, trigger, delay, duration, repeat, rewind, sound);
  LibreOffice drops accel/decel (all), repeatCount (6.4), sounds and physics nodes (26.8) — restored
  where PowerPoint has an equivalent. LibreOffice "physics" effects have none: reported plainly.
* **CHECK 3 helpers**: explain areas (slides that differ only inside SVG pictures or equations →
  info line, not a warning); a reader-adjusted copy works around LibreOffice-reader faults that
  PowerPoint does not have (6.4 highlight leak, link colour/underline) — the delivered file is
  never changed for this.

## 3. Test setup

* **Four LibreOffice versions side by side**: `sudo tests/setup_lo_versions.sh` builds Ubuntu
  chroots — focal (6.4.7, Python 3.8), jammy (7.3.7), stonking/26.10 (26.8.2) — with wrappers
  `soffice64/73/268` and `py64/73/268` in /usr/local/bin; the host's own LibreOffice (24.2) is the
  fourth. The whole converter runs inside each root: `py73 conversion_ppt.py deck.odp -o out -y`.
* `tests/regress_all.sh OUT` runs `tests/regress.sh` for all four in parallel over `tests/decks/`.
  Decks named `*_loNN.odp` were saved by that LibreOffice version (made with the generator below
  run by that version's python) — the realistic case is converting with the same version.
* Generators (UNO; honour env `SOFFICE`, `UNO_PORT`): `make_student_seminar_deck.py` (61 slides:
  Abyssinica SIL + DejaVu Serif, 19 tables with merges/sub-superscripts, 44 pictures, lists,
  equations, chart, video, footers, link, transitions, 124 build effects), `make_anim_deck.py`
  (every effect family, triggers, timing, text builds, transitions), `make_picture_deck.py` (TIFF,
  EMF, WMF, cropped SVG/PNG, grouped pictures, stretched/tiled picture fills), `make_test_deck*.py`,
  `make_paragraph_deck.py`, `make_seminar_deck.py`, `make_rich_deck.py`, `make_rich2_deck.py`,
  `make_inset_deck.py`, `make_shapes_deck.py` (60 shapes), `make_spacing_deck.py`/`measure_pitch.py`.
  Run the edge-case deck in place (`tests/my talks/edge cases deck.odp`; it links `../assets/grid.png`).
* **Validation**: `tests/validate.sh OUT` = `package_check.py` (content types, relationships, ids,
  well-formed XML) + `ooxml_check/` (Open XML SDK 3.5.1, Office 365 rules; needs the .NET 8 SDK) +
  optional XSD validator (env `OOXML_XSD_VALIDATOR`, e.g. the office/validate.py of Anthropic's
  pptx skill). Verify embedded fonts with `eot2ttf` (libeot) + fontTools.
* `tests/compare_render.sh SOFFICE ODP PPTX OUT.png PAGE…` → side-by-side ODP | PPTX | diff.
* Python 3.8 must keep working (`py64 -m py_compile conversion_ppt.py`); also test with numpy and
  fontTools absent (pure-Python diff path, no CFF conversion).

## 4. Current status (v2.0)

Regression: 27 decks × LibreOffice 6.4.7 / 7.3.7 / 24.2.7 / 26.8.2 — see `docs/results_v2.0.md`.
All outputs pass the package rules, the Open XML SDK (0 errors) and the XSD schemas.
Error paths tested: missing / empty / corrupt / password-protected file, wrong extension, unicode
and spaces in names, read-only output folder, existing protected output, no LibreOffice, no
pdftoppm, no numpy/fontTools, interactive prompt, folder with good and broken files.

Known items (report them honestly):
* LibreOffice "physics" animations (fall, shoot …) have no PowerPoint equivalent → CHECK 1 ✖ with
  advice to pick another effect.
* A deck saved by a *newer* LibreOffice and converted with an *older* one: the older Impress may
  show theme-based table colours differently from how the author saw them (LibreOffice's own
  cross-version difference; seen with 26.8 decks in 24.2). Same-version conversion is clean. The
  report says so (`newer_deck_note`: meta:generator of the ODP vs `soffice --version`, info line only).
* PowerPoint cannot run here: "looks the same" is proven against LibreOffice's PPTX reader, which
  follows PowerPoint's line model. Hyperlinks are always underlined in PowerPoint. "Shrink text on
  overflow" is recomputed by each program. Equations reopen in Impress as pictures. SVG: PowerPoint
  2019/365 draw the vector; 2016 and older the stand-in PNG Impress stored (~64 DPI).

## 5. TODO (in order)

1. Ask the user to run v2.0 on the real "STUDENT SEMINAR.odp" and paste the report; fix what it shows.
   (`docs/user_report_STUDENT_SEMINAR_LO7.3.txt` is from an older build: a crash "list index out of
   range" and merged-cell text on slide 50 - both fixed by v1.9; `tests/decks/seminar61_lo*.odp`
   imitate that deck.)
2. Ask for a PowerPoint screenshot of a few slides (tables, equations, bullets, links) from Windows.
3. CHECK 1: list indents for levels > 0; tile fills with absolute tile size or offsets are left as
   LibreOffice writes them (not compared).
4. Optional: approximate LibreOffice physics effects with motion paths.

## 6. Ground rules for changes

* Every repair inside `safe(...)`; never let one repair stop the file being written.
* Never replace editable content with pictures. Never change an element's geometry unless the
  change is invisible and recorded for CHECK 2 (see `pkg.lifted`).
* When a repair deliberately makes the PPTX differ from the raw values, teach the matching check
  to expect it (`gap_corr`, `lifted`, CHECK 3 reference copy / explain areas).
* Never hide a real difference; report lines are read by a chemist: plain words, say what to do.
* After every change: pyflakes clean, regression on all four LibreOffice versions, `tests/validate.sh`,
  Python 3.8 compile.

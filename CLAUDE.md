# conversion_ppt — ODP → PPTX converter (handoff for Claude Code)

> The full, authoritative brief is **conversion_ppt_brief.pdf** (the user gives it to you; it also
> carries this project as an attachment). This file is the short version. If they disagree, the PDF wins.

You are continuing an existing, working project. **Do not start from scratch.**
**All building and testing happens in your own environment** — the user only runs the install
commands you give them and the finished script on their Ubuntu machine. Read this
file, then `conversion_ppt.py` (≈4,200 lines, single file, Python 3.8+ standard library only;
`fontTools` and `numpy` are optional speed/quality extras).

## 1. What the user needs (their words, condensed)

The user (MSc Chemistry, IISER Thiruvananthapuram) makes talks in **LibreOffice Impress (.odp) on
Linux** and presents on **Windows PCs with Microsoft PowerPoint** (carried on a pen drive). Plain
LibreOffice export moves things around. Requirements, in priority order:

1. **Nothing lost, nothing moved.** Every text box, picture, table, chart, equation, GIF (all
   frames), video/sound, speaker note, hyperlink, font, slide transition and **every animation**
   must arrive in the PPTX; positions and sizes must match the ODP to well under 0.1 mm; text must
   wrap and break into lines exactly as in Impress. Pictures byte-for-byte where possible.
2. **Fully editable in PowerPoint** (and still correct when reopened in Impress). Never flatten
   slides or text to images.
3. **No manual corrections.** The tool must repair what LibreOffice gets wrong, then *prove* it
   with its own checks, and explain anything it could not guarantee in plain language.
4. **Any Impress version.** The conversion engine is whatever LibreOffice is installed (the user has
   **LibreOffice 7.3.7.2 on Ubuntu 22.04**; an older machine runs **Ubuntu 20.04 = LibreOffice 6.4**).
   Note for the user if asked: after 7.6, LibreOffice switched to year-based numbers (24.2, 24.8,
   25.2 …); there is no "LibreOffice 8". The script must handle *what each version actually
   writes*, not branch on version numbers.
5. Script asks for a path (a file **or** a folder containing .odp files), recognises the decks, lets
   the user pick, converts a whole folder of lab presentations. Crash-free: any failure inside one
   repair rolls that repair back and the file is still written.
6. User's standing rule for code: triple-check and test before delivering; fool-proof.

The user's real 61-slide deck ("STUDENT SEMINAR.odp", fonts Abyssinica SIL + DejaVu Serif,
45 pictures, 19 tables) produced `docs/user_report_STUDENT_SEMINAR_LO7.3.txt` with an older build:
a crash ("list index out of range") and a merged-table-cell text mismatch. **Both are fixed** in the
current build (see §4), but it has not been re-run on the user's real file yet.

## 2. How the script works (pipeline in `convert_one`)

1. LibreOffice headless export (`LibreOffice.convert`, private profile, retry). Binary chosen by
   env `CONVERSION_PPT_SOFFICE`, else `soffice`/`libreoffice`/common paths (`find_soffice`).
   The raw export is published immediately as a safety net.
2. Scan both sides: `OdpDoc`/`scan_odp` (elements, geometry in EMU, kinds), `scan_pptx`, pairing
   with `pair_elements` (difflib on element classes + names).
3. Repairs, each wrapped in `safe(name, fn, …)` = snapshot → run → roll back on exception and add a
   warning. Order: Fonts → Tables(merged text) → Paragraphs → Text → Equations → Text boxes →
   Text wrap → Links → Autofit → Charts → Pictures → Shapes → Images(linked) → Media → Geometry →
   (snapshot for the visual check) → Tables(line model) → Package(content types).
4. Integrity test (package reopens), publish final file (fallback to raw export if broken).
5. Checks (each `guarded`, exceptions become warnings): **CHECK 1** content, **CHECK 2** geometry
   (0.1 mm), **CHECK 3** visual (LibreOffice renders ODP and PPTX to PDF → pdftoppm 50 DPI →
   1-pixel-shift-tolerant diff, warn above 0.3 % of pixels per slide).
6. Report `<name>_conversion_report.txt` next to the output + console summary + exit code.

### Repairs and the measured models behind them (keep these — they were measured, not guessed)
* **Fonts** (`fix_fonts`): non-Windows fonts are embedded as uncompressed EOT `.fntdata`
  (`ttf_to_eot`, `<p:embeddedFontLst>`, fsType licence check, CFF→TTF via fontTools if present);
  metric twins renamed (Liberation Sans→Arial, Liberation Serif→Times New Roman, Carlito→Calibri,
  Caladea→Cambria …).
* **Line model** (`_layout_paragraphs`, `_line_metrics`, `_line_split`): Impress line height =
  font ascent+descent (hhea / OS/2 typo if USE_TYPO_METRICS); PowerPoint and LibreOffice's PPTX
  import use 1.2 × size with ascent = 1.0 × size. Proportional spacing P (LibreOffice engine):
  P<1 → ascent' = min(asc, 0.8·P·H), height = P·H; P>1 → ascent' = asc + (P−1)·H. Fixed spacing F
  → ascent' = F − desc. LibreOffice reads `spcPct` as an integer percent → round to whole %.
  **Super/subscript**: an escaped run counts at full size and again at 58 % size shifted by
  esc·size (LibreOffice text engine). `newp = P·H_imp/H_ppt` (+ autofit `lnSpcReduction`, which
  PowerPoint *subtracts*, Impress multiplies).
* **Paragraph gaps**: Impress uses max(after, before), PowerPoint adds them; first paragraph's
  space-before ignored. The gap also absorbs the different ascent/descent split between the two
  models (`want = max(aft,bef) + (d_imp_prev + a_imp_next) − (d_ppt_prev + a_ppt_next)`).
  Deliberate gap changes are recorded in `pkg.gap_corr[(part, shape_id)]` so CHECK 1 expects them.
* **First-line offset**: moved via insets for anchor t/ctr/b (`_shift_insets`). For top-anchored
  borderless boxes with no top inset, the box starts higher and ends at the same place
  (`pkg.lifted`, honoured by `fix_geometry` and CHECK 2). Bordered boxes: reported as info.
* **Table cells**: same compensation via `marT/marB` + lnSpc (PowerPoint otherwise grows rows).
  LibreOffice ignores it on reopen, so CHECK 3 renders a reference copy taken *before* that step.
* **Merged cells** (`fix_table_merged_text`): text Impress shows from covered cells is moved into
  the anchor cell (PowerPoint hides hMerge/vMerge cells) — this was the user's "107 vs 108".
* **Paragraph properties** (`fix_paragraph_props`): LO 7.3 drops spacing/indents for placeholder
  and plain paragraphs; missing values are filled from the ODP style chain (`odf_para_props`).
* **Pictures** (`fix_pictures`): original bytes restored when LibreOffice only re-encoded (same
  pixel size); GIF frames preserved; SVG kept as `asvg:svgBlip` (7.3 flattens SVG to PNG).
  Linked pictures/media embedded (`fix_linked_images`); missing links reported.
* **Media** (`fix_media`): LO 7.3 drops videos — re-added as `p:pic` + `a:videoFile` + `p14:media`
  with a poster (first frame via ffmpeg if present, else generated PNG).
* **Shapes** (`fix_shape_geometry`): LO 7.3 writes broken custGeom for non-square round-rect,
  octagon, cross → presets with correct adj; ring → exact outline; and a general ODF
  enhanced-geometry evaluator (`EnhancedGeometry`, `enhanced_outline`, `odp_shape_outline`) writes
  exact outlines for stretched legacy shapes in `OUTLINE_SHAPES` (block-arc, circular-arrow,
  callouts, forbidden, octagon-bevel, …) only when the shape is non-square.
* **Text wrap** (`fix_text_wrap`): classic `draw:rect/ellipse/…` never wrap in Impress → `wrap="none"`.
* **Links** (`fix_hyperlink_color`): `ahyp:hlinkClr val="tx"` so link text keeps its colour.
* **Equations** (`fix_math`): OMML sizes from BaseFontHeight × ViewArea scale; empty
  `mc:Fallback` filled with a PNG crop of the ODP render (LibreOffice cannot read OMML back).
* **Charts** (`fix_charts`): LO writes no embedded workbook → minimal xlsx built (stdlib).

## 3. Test setup

* `tests/regress.sh OUTDIR [SOFFICE]` converts every deck in `tests/decks/` and prints results.
  Run the edge-case deck in place (`tests/my talks/edge cases deck.odp`) — it links
  `../assets/grid.png` relatively, so copying it elsewhere breaks the link on purpose.
* Generators (UNO, run with LibreOffice's python3 + `soffice` on PATH): `make_test_deck.py`
  (+`patch_test_deck.py` animations); `make_paragraph_deck.py` (spacing/indents); all generators honour env `SOFFICE`, `make_test_deck2.py`, `make_seminar_deck.py` (merged table,
  animated GIF), `make_rich_deck.py` (sub/superscripts, picture effects, bitmap fills, styled table,
  master logo, video), `make_rich2_deck.py` (footers, lists, default table, no-wrap shape, autofit),
  `make_inset_deck.py` (zero-padding boxes, all anchors, Abyssinica SIL), `make_shapes_deck.py`
  (60 shape types), `make_spacing_deck.py`/`measure_pitch.py` (line-pitch calibration).
* `tests/compare_render.sh SOFFICE ODP PPTX OUT.png PAGE…` → side-by-side ODP | PPTX | diff image.
* **Several LibreOffice versions side by side** (this is how 7.3 was tested on a 24.2 machine):
  download the distro .debs from archive.ubuntu.com (jammy for 7.3.7, **focal for 6.4.7**) with
  `apt-get download` against a private sources.list, `dpkg-deb -x` them into `/opt/loXX`, fix the
  bootstrap (`fundamentalrc` BRAND_BASE_DIR, `unorc`, registry xcd paths), and use a wrapper:
  ```sh
  #!/bin/sh
  export LD_LIBRARY_PATH=/opt/lo73/usr/lib/libreoffice/program:/opt/lo73/usr/lib/x86_64-linux-gnu
  export SAL_USE_VCLPLUGIN=svp
  exec /opt/lo73/usr/lib/libreoffice/program/soffice "$@"
  ```
  Then `CONVERSION_PPT_SOFFICE=soffice73 python3 conversion_ppt.py …`. (Or use AppImages /
  official tarballs from download.documentfoundation.org if reachable.)
* Validate every output against the OOXML schema (an XSD-based validator; the earlier one used was
  Anthropic's pptx skill `validate.py`; alternatives: Open XML SDK validator). All current outputs
  pass. Verify embedded fonts round-trip with `eot2ttf` (libeot) + fontTools.
* Python 3.8 must keep working (`from __future__ import annotations` is in place). Also test with
  numpy absent (pure-Python diff path in `_diff_pct`) and fontTools absent.

## 4. Current status (latest build)

Regression on **LibreOffice 7.3.7 and 24.2**, 12 decks each: all CHECK 1/2/3 pass except the
known items below; all 22 outputs schema-valid; 17 embedded fonts round-trip; py3.8 compiles.

| Area | Status |
|---|---|
| Crash from user's report | fixed (`first_line`, guarded checks, PPTX written before checks) |
| Merged-cell hidden text | fixed, grid-based comparison |
| LO 7.3 placeholder spacing loss | fixed |
| Super/subscript line positions | fixed (pixel-exact at 200 DPI) |
| Zero-padding text boxes (user's "0.91 mm left") | fixed for borderless boxes; bordered → info |
| Video dropped by 7.3 | fixed (re-added) |
| GIF / JPEG / PNG / BMP bytes | identical; SVG kept as vector |
| Schema: gif/bmp declared only by Override | fixed (`fix_content_types`) |

## 5. TODO (do these next, in order)

1. **LibreOffice 6.4 (Ubuntu 20.04)**: install side by side, run `regress.sh` on it, fix every
   version-specific export difference (expect: fewer pPr written, older animation export,
   different shape/table output). Also try the newest LibreOffice (25.x/26.x) if obtainable.
2. **Animations, effect by effect** (currently CHECK 1 only *counts* effects): build an
   animation-heavy test deck (entrance/emphasis/exit/motion paths, on-click / with-previous /
   after-previous, delays, durations, repeat, by-paragraph text builds, triggers, effects on
   grouped shapes and pictures/GIFs, slide transitions incl. duration and auto-advance). Compare
   ODP `anim:*`/`smil:*` timing trees with PPTX `p:timing` (preset class/id/subtype, target spid,
   node type, dur, delay, build paragraph ranges) and repair what each LibreOffice version drops
   or maps wrongly. Add transitions to CHECK 1.
3. **Shapes**: `frame` (built-in definition, no path in ODP) still 5.9 % off when stretched —
   find Impress's real frame definition (svx `EnhancedCustomShapeGeometry.cxx`, mso_sptFrame)
   before re-adding it to `OUTLINE_SHAPES`; on 24.2 slides "circle"/"octagon-bevel"/"mso-spt100"
   in `shapes.odp` differ (18 %/18 %/11 %) — investigate.
4. Equation accent: LO exports `m:chr "^"` (U+005E); consider mapping to combining U+0302 etc.
5. Lists: compare bullet/number presence, character, size and colour per paragraph in CHECK 1
   (indents are compared for level 0 only today).
6. Re-run error-path tests (missing file, corrupt odp, read-only folder, spaces/unicode in names,
   locked output open in another program, no LibreOffice installed, no pdftoppm).
7. Re-run the user's real deck (ask the user to run it and paste the new report) and fix whatever
   it shows.

Known limits to keep reporting honestly: PowerPoint itself cannot be run on Linux, so "looks the
same" is proven against LibreOffice's PPTX reader, which follows PowerPoint's line model;
hyperlinks are always underlined in PowerPoint; "Shrink text on overflow" boxes are re-shrunk by
each program with its own rules; equations reopen in Impress as pictures.

## 6. Ground rules for changes

* Every repair must be inside `safe(...)`; never let one repair stop the file being written.
* Never replace editable content with pictures. Never change an element's geometry unless the
  change is invisible and recorded for CHECK 2 (see `pkg.lifted`).
* When a repair deliberately makes the PPTX differ from the raw values, teach the matching check
  to expect it (see `gap_corr`, `lifted`, CHECK 3 reference copy / skip areas).
* Report lines are read by a chemist, not a programmer: plain words, say what to do.
* After every change: pyflakes clean, regression on all LibreOffice versions installed, schema
  validation, Python 3.8.

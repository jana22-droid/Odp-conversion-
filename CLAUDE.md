# conversion_ppt — ODP → PPTX converter (handoff for Claude Code)

> The full, authoritative brief is **conversion_ppt_brief.pdf** (the user gives it to you). This file
> is the short version plus the current state. If they disagree, the PDF wins.

You are continuing an existing, working project. **Do not start from scratch.**
**All building and testing happens in your own environment** — the user only runs the install
commands you give them and the finished script on their Ubuntu machine. Read this file, then
`conversion_ppt.py` (≈8,700 lines, single file, Python 3.8+ standard library only; `fontTools`,
`numpy` and `ffmpeg` are optional speed/quality extras).

## 1. What the user needs (their words, condensed)

The user (MSc Chemistry) makes talks in **LibreOffice Impress (.odp) on Linux** and presents on
**Windows PCs with Microsoft PowerPoint** (carried on a pen drive). Plain LibreOffice export moves
things around. Requirements, in priority order:

1. **Nothing lost, nothing moved.** Every text box, picture, table, chart, equation, GIF (all
   frames), video/sound, speaker note, hyperlink, font, slide transition and **every animation**
   must arrive in the PPTX; positions and sizes must match the ODP to 0.01 mm (user's rule since
   v2.3; 0.01 mm is the smallest step an ODP stores); text must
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
   name). `odp_layout_boxes` reads LibreOffice's SVG export of
   the ODP — Impress's own drawing of every slide — for: the laid-out size of auto-growing text boxes
   (Impress recalculates them on load; the stored size can be stale), which custom shapes Impress
   actually draws, the route of every connector (`ConnectorShape` path), the ink box of every bullet
   symbol (`BulletChar`), where Impress breaks each paragraph into lines (`_svg_text_lines`:
   non-space characters per line, keyed by the paragraph's text), and the font size Impress draws each
   piece of text at (`_svg_text_sizes`; shrunk text).
3. Repairs, each wrapped in `safe(name, fn, …)` = snapshot → run → roll back on exception + warning.
   The rollback also restores the notes repairs leave on `pkg` (gap_corr, lifted, autofit …) and takes
   the failed repair's "ok" lines out of the report (v2.4).
   Order: Bullets(OpenSymbol) → Fonts → Bullets(finish) → Names → Slide size → Footers →
   Footers(props) → Tables(merged text) → Tables(cell anchor) → Tables(cell padding) → Paragraphs →
   Text(letter spacing) → Autofit(shrunk text) → Text(line model) → Equations → Text boxes → Text wrap →
   Links → Text(auto colour) → Autofit(note) → Charts → Charts(styles) → Pictures →
   Pictures(tile fills) → Colours → Shapes(mirrored) → Shapes(geometry) → Shapes(undrawn) →
   Shapes(preset outlines) → Shapes(text area) → Images(linked) → Media → Animations → Tables(grid) → Geometry →
   Shapes(drawn outlines) → Connector →
   Arrows → (snapshot for the visual check) → Tables(line model) → Package(content types).
4. Integrity test (package reopens), publish final file (fallback to raw export if broken).
5. Checks (each `guarded`): **CHECK 1** content (text, paragraph spacing/indents, bullets and
   numbering per paragraph, pictures byte-identical, GIF frames, tables/cells, charts, equations,
   notes, every animation effect, transitions, footer fields, hyperlink targets), **CHECK 2**
   geometry (0.01 mm, `GEOM_TOLERANCE_EMU` = 360; see "CHECK 2" below), **CHECK 3** visual: (a) LibreOffice renders ODP and PPTX → pdftoppm 50 DPI →
   1-pixel-shift-tolerant diff, warn above 0.3 % of pixels per slide; (b) the **overlay** ("can the
   two slides be laid on top of each other", needs numpy): 150 DPI, every pixel must have a match of
   nearly the same brightness within one pixel (0.17 mm) in the other picture; 24-px tiles with ≥ 6
   unmatched pixels are reported per slide with the object there and the shift that lines the tile
   up (`_moved_tiles`, `_page_objects`). Areas PowerPoint draws its own way are left out of (b) and
   named in the report ("explain areas": SVG pictures, equations, arrowheads that cannot be sized
   exactly, the up-and-down position of bullet symbols).
6. Report `<name>_conversion_report.txt` next to the output + console summary + exit code.

### Repairs and the measured models behind them (keep these — they were measured, not guessed)
* **Fonts** (`fix_fonts`): non-Windows fonts embedded as uncompressed EOT `.fntdata` (`ttf_to_eot`,
  fsType licence check, CFF→TTF via fontTools; works without `cu2qu` too); metric twins renamed.
* **Line model** (`_layout_paragraphs`, `_line_metrics`, `_line_split`): Impress line height =
  font ascent+descent; PowerPoint/LibreOffice-PPTX use 1.2 × size with ascent = 1.0 × size.
  Proportional spacing P: P<1 → ascent' = min(asc, 0.8·P·H), height = P·H; P>1 → ascent' =
  asc + (P−1)·H. Fixed F → ascent' = F − desc. `spcPct` read as integer percent. Super/subscript: escaped run counts at full size and again at 58 % shifted by esc·size.
  Spacing is written as a whole percent. Impress rounds font ascent/descent on a 600-dpi reference
  device (`_impress_font_metrics`, `IMPRESS_REF_DPI`).
* **Lines that differ inside one paragraph** (`_lines_of`, `_fit_line_spacing`): PowerPoint has one
  spacing per paragraph, but a wrapped paragraph whose subscript sits on line 1 only has a taller
  line 1 in Impress. With the line breaks from the SVG export the spacing is the whole percent that
  keeps *every* baseline nearest to Impress's (baseline-to-baseline pitch, not line height — e.g.
  99 % instead of 96 %); what is left at the last line is taken up by the next paragraph gap
  (`drift`). Paragraphs without SVG line data keep the single-composition model.
* **Letter spacing** (`fix_letter_spacing`): LibreOffice ≤ 24.x writes "no spacing" as `spc="-1"`
  (integer division) and PowerPoint adds it after every letter → written as Impress has it.
* **Shrink text on overflow** (`fix_autofit`, v2.4; `_autofit_rows`, `_autofit_analysis`,
  `_shrunk_line_split`): PowerPoint draws such text at the stored `fontScale` and does not shrink it
  again on opening (only when the text is edited). LibreOffice's export writes a scale that is not what
  Impress draws: 6.4 badly (deck1: 5 % = 1.4 pt where Impress draws 11.2 pt), 24.2/26.8 before Impress's
  rounding to whole points (up to 4 %); 7.3 is right. The repair writes the scale of the size Impress draws
  (SVG export), takes `lnSpcReduction` out, and the line model gets Impress's own rule for shrunk lines
  (`pkg.autofit` → `_layout_paragraphs(af=…)`), from LibreOffice's source:
  - 24.2 and newer (editeng impedit3.cxx; svdotext.cxx; 26.8: PowerPoint's steps 92.5/85/77.5 … % with
    spacing 90/80 %): font = round_pt(round_pt(size) × scale); spacing scale s = 1 − lnSpcReduction;
    single spacing: ascent min(asc, s·H), height s·H; P<100 %: P·s with the 80 % ascent rule; P>100 %:
    height P·s·H, ascent asc − (H − P·s·H); fixed/at-least and paragraph gaps × s.
  - 7.3 and older: one whole percentage (`fontScale` = percent × 1000, never `lnSpcReduction`); font
    height int(int(size in 1/100 mm) × pct / 100); proportional spacing unscaled; fixed and gaps × pct.
  - Which rule: a box with `lnSpcReduction` or a scale that is not a whole percent - anywhere in the same
    export (`_autofit_newer_engine`; 24.2 writes a whole percent for 18/36/54/72 pt base fonts at
    25/50/75 %) - means the newer engine. All four PPTX readers ignore the stored scale and shrink
    again themselves, so no LibreOffice render can show this: CHECK 1 compares stored scale × size with
    Impress's drawn size (0.05 pt). Measured (PowerPoint line model vs Impress's SVG baselines, worst
    line): v2.3 −22.3 mm (6.4 deck1), +3.7 mm (7.3 seminar), −1.8 mm (24.2 rich2) → v2.4 ≤ 0.12 mm (the
    whole-percent spacing over 7 lines).
* **Slide size** (`fix_slide_size`): the export rounds 28 cm to 28.0017 cm → exact size from the ODP.
* **Paragraph gaps**: Impress max(after, before), PowerPoint adds; first space-before ignored;
  ascent/descent split absorbed; deliberate changes recorded in `pkg.gap_corr` for CHECK 1.
* **First-line offset** via insets; borderless top-anchored boxes start higher (`pkg.lifted`,
  honoured by `fix_geometry` and CHECK 2).
* **Table cells**: compensation via `marT/marB` + lnSpc; LibreOffice ignores it on reopen, so CHECK 3
  renders a reference copy taken before that step. Merged cells: covered text moved to the anchor.
  6.4 writes the cell anchor only on bodyPr → copied to `a:tcPr anchor` (`fix_table_anchor`).
  Cell padding (`fix_cell_padding`, `odp_cell_padding`): LibreOffice writes marL/marR but never
  marT/marB, so PowerPoint uses 0.127 cm where Impress has 0.125 cm (cells without a table design
  follow the graphic style "standard" - *not* the table frame's own style) or a design's cell style
  (24.2+ designs 0.1 cm, 7.3 designs 0.13 cm; a padding set by hand is in the cell's automatic style).
  In rows only as tall as their text the difference made rows grow and the table drift (0.3 mm on
  seminar61 slide 28) → the ODP's values are written into every cell before the line model.
* **Names** (`fix_names`): 6.4 drops object names → restored (PowerPoint's selection/animation pane).
  Report lines name unnamed objects by kind, first words and position (`elem_label`, `_page_objects`).
* **CHECK 2** (`check_geometry`, 0.01 mm): compares where the object's four corners land
  (`placed_corners`: rotation clockwise in y-down coordinates; mirror *before* the turn for pictures
  - `style:mirror`, like a PowerPoint flip - and *after* it for custom shapes - enhanced-geometry
  `mirror-*`, LibreOffice's rule: ODP rotate 90° + mirror-vertical ≡ PPTX rot 90° + flipV). Impress
  turns "flip vertical" of rect/ellipse/polygon/picture into rotate(180°) (+ `style:mirror` for
  pictures). LibreOffice writes turned or flipped polygons/polylines/beziers with the turn baked into
  the points (bounding box, rot 0) - v2.2 called that "20 mm / 90° off" (the user's 14.15 mm). Those
  are compared point by point (`pptx_drawing_points` vs Impress's SVG drawing, `drawing_apart`; with
  arrowheads the ODP points, `odp_drawing_points`). Lines by their end points. A failure whose corner
  *sets* agree is reported as "turned or mirrored differently". Objects inside turned groups:
  checked visually only. Negative test `tests/geom_negative.py ODP PPTX` (transform_lo24 converted by
  24.2): flipV dropped, rect turned 180° more, polygon point +0.05 mm, picture flipH dropped, text box
  moved 0.02 mm - each must be caught.
* **Impress draws draw:polygon/polyline/path one 0.01 mm step larger** than the stored svg:width/
  height (the viewBox maps onto stored + 0.01 mm; measured on all four versions with a hand-edited
  file). 6.4 exports a polyline as `w="9001"` (correct); v2.2's `fix_geometry` shrank it to the stored
  value (0.02 mm short) → `fix_geometry` skips polygons/polylines/paths that have an Impress drawing;
  `fix_drawn_outlines` fits their points (per-axis scale + shift, least squares, residual ≤ 0.005 mm,
  move ≤ 1 mm) onto the points Impress draws when the export is off by more than 0.01 mm.
* Mirrored custom shapes: Impress's own integer rounding moves them up to 0.02-0.03 mm between the
  stored box, the export and the drawing (size unchanged); `fix_geometry` puts the stored box back.
* **Footers** (`fix_footers`): 6.4 drops slide footer/date/number placeholders → re-added from the
  layout/master. All versions write them last (on top); Impress draws master objects *behind* the
  slide → moved to the front of `spTree` (`_footers_to_back`). `fix_footer_props` writes their inherited
  size/font/margins onto the slide so the line model can place their text.
* **Auto-growing text boxes** (`apply_layout_boxes`): true laid-out size from the SVG export;
  `fix_geometry` leaves boxes alone whose laid-out size is unknown. `odp_grows`: a text box or custom
  shape with no `draw:auto-grow-height` anywhere in its style chain *grows* (default true; measured
  on 6.4/7.3/24.2/26.8: stored 1 cm high, drawn and exported at its text height) - v2.2 read "absent"
  as "does not grow" and put such boxes back to their stale stored size (16-33 mm on the transform
  deck). Three readings, a size is taken only when two agree: the SVG BoundingBox (= drawing ± half
  the line, counted inclusively: one 0.01 mm step more; a borderless text frame gives (x, y, w+1,
  h+1) exactly), LibreOffice's PPTX export (writes the box as laid out on opening), and
  `odp_relaid_geoms` (the ODP saved once more by the same LibreOffice, ~1.7 s for 61 slides) - the
  last one for drawings that reach beyond the box (callout tails: 26.8 lays seminar callouts saved by
  24.2 out 0.02 mm taller; its re-saved ODP and its export agree). Export size = stored size →
  `layout_ok` (stored box holds; the BoundingBox of a callout includes its tail and once moved
  callouts 25 mm). Shapes without text are skipped. Quarter/half turns are measured via the turned
  extent.
* **Undrawn shapes** (`fix_undrawn_shapes`): type-only custom shapes Impress draws nothing for
  (e.g. "frame") get an empty geometry instead of a guessed outline.
* **Paragraph properties** (`fix_paragraph_props`): LO 7.3 drops spacing/indents → filled from ODP.
* **Links** (`fix_hyperlink_color`): Impress paints a link in its link colour (dark blue #000080)
  unless the linked words or their paragraph carry a colour of their own — colours from shape or
  placeholder *styles* do not count (measured identical on 6.4/7.3/24.2/26.8). Run colour set
  accordingly + `ahyp:hlinkClr val="tx"`. PowerPoint always underlines links (reported).
* **Automatic text colour** (`fix_auto_text_color`, colours from the SVG export: `_svg_text_colors`,
  keyed by paragraph text, k-th occurrence when a text appears several times): Impress paints
  "automatic" text white on dark fills/backgrounds (7.3/6.4 shapes: fill luminance ≲ 60, e.g. #000000,
  #1F3864, #C00000 white, #404040 and #4472C4 black; 24.2 shapes white unless ~#729FCF or lighter;
  table cells black in 7.3/24.2 even on black, white on dark cells in 26.8; title/body/text boxes on a
  dark slide or master background white). 7.3/6.4 write no colour and no master `p:txStyles`, so
  PowerPoint would use tx1 black → the drawn colour is written on runs without a fill (shapes, tables
  and placeholders; for placeholders always when the layout/master sets colours of its own).
  24.2 writes white for automatic text in dark table cells (also its dark table designs) where its
  Impress draws black → a plain srgbClr in a table cell that Impress does not draw is replaced -
  not for a deck saved by a newer LibreOffice (`newer_deck`): there the export's colour is what the
  author saw (26.8 paints it white itself).
* **Colours** (`fix_theme_colors`): 7.6+ keeps a theme link next to each colour; when stale the
  export writes the theme colour → plain colour restored on shapes, lines, picture borders and
  table cells (`odp_cell_fills`).
* **Pictures**: original bytes restored; GIF frames kept; SVG kept as `asvg:svgBlip`; TIFF/EMF/WMF
  byte-identical; linked pictures embedded. Tiled picture fills: ≤7.3 writes a bare `<a:tile/>`
  (starts top-left) → tile settings from the ODP, reference point default centre (`fix_tile_fills`).
* **Charts**: minimal xlsx built for 'Edit Data'; empty charts get a valid type; 26.x chart style
  parts rewritten to pass the schema (`fix_chart_styles`: `cs:schemeClr`→`a:schemeClr`, empty
  `cs:dataPointMarkerLayout`).
* **Equations** (`fix_math`): OMML in Cambria Math at the size Impress *draws* the formula's main text
  (SVG export: the largest font size of its letters, digits and relation signs - big operators are
  drawn larger, scripts smaller); BaseFontHeight × frame/ViewArea is only the fallback (the stored
  view area is unreliable: 24.2 can write it in twips, and deck1's gave 48 pt where Impress draws
  63.6 pt). Impress does not centre a formula in its frame (up to 1.7 mm off in deck1) → the ink box
  is measured on the ODP's PDF (`ink_box`, plain background only) and asymmetric insets put the
  centre of the box (anchor ctr, anchorCtr, algn ctr, wrap none) on the ink centre; xfrm unchanged.
  Accents as combining marks (`^`→U+0302 …); `mc:Fallback` PNG crop for LibreOffice. 26.8 writes its
  own EMF fallback *with the same shape id* → `_choice_span` finds the mc:Choice shape (before v2.2
  the repair silently skipped every equation under 26.8).
* **Media**: 7.3 drops videos → re-added (`p14:media`, poster frame).
* **Shapes**: broken custGeom of round-rect/octagon/cross → presets; exact outlines from the ODF
  enhanced-geometry evaluator for stretched legacy shapes (`OUTLINE_SHAPES`). `fix_preset_outlines`
  evaluates every preset with LibreOffice's own presets file (`lo_presets`, DrawingML formulas) and
  writes Impress's outline where the two differ by > 0.05 mm; `fix_shape_text_area` gives custom
  shapes Impress's text area (outlines) or puts the difference into the text margins (presets);
  mirrored shapes are handled only when `_flips_agree`. `fix_mirrored_shapes` (runs first): 6.4
  writes some mirrored shapes (arrows, triangles, chevrons …) as an already-mirrored custGeom without
  flipH/flipV - text area = whole box (readers then shrink the shape to its text, PowerPoint would on
  editing) and up-down mirrored text stays upright. The path is mirrored back and the flip added,
  only where the drawing is proven to be Impress's outline mirrored (`_custgeom_polys` vs
  `odp_outline_polys`, 0.05 mm); a lost mirror (unmirrored drawing) just gets the flip.
* **Connectors** (`fix_connectors`): the route Impress draws comes from the SVG export (the ODP's
  svg:d can be stale). 24.2/26.8 write straight-down standard/curved connectors back to front
  (`_reverse_connector`). LibreOffice names other glue points than Impress (24.2/26.8 swap 1↔3, which
  is wrong for ellipses) → `stCxn/endCxn idx` set to the site at Impress's end point
  (`_connection_sites`: `CXN_RECT4`, `CXN_ELLIPSE8`, presets-file glue points, custGeom `cxnLst`; a
  custGeom target gets a new site; a preset without one → end kept in place, unglued). Orthogonal
  routes → `bentConnector2..5` with fitted adj values (`_bent_connector`). Slanted/curved routes have no
  PowerPoint connector and LibreOffice redraws a `p:cxnSp` from the box corners → a plain `p:sp` line
  along the exact route, unglued (`pkg.cxn_drawn` lets the final pairing treat it as the connector).
  PowerPoint does not reroute connectors on opening; LibreOffice does.
* **Arrowheads** (`fix_arrowheads`): the export always writes `w/len="med"`. PowerPoint sizes heads
  as factor × max(line width, 2 pt), factors sm 2 / med 3 / lg 5 (open "arrow" +0.5); Impress scales
  the marker outline to `draw:marker-end-width`. The nearest of the nine sizes is written. Where even
  that is > 0.01 mm off, the shape is redrawn exactly as Impress draws it (SVG export: per
  `_DRAWN_FAMILY` group one `fill="none"` stroke path, shortened under the heads, then one filled path
  per head) as one custGeom: stroke path `fill="none"`, head paths `stroke="0"`, shape fill = the
  line's solidFill, `a:ln` kept (width, dashes, alpha, join) minus head/tailEnd; same id/name; a
  `p:cxnSp` becomes `p:sp` (unglued, `pkg.cxn_drawn`). Lines, connectors, curves/polylines
  (draw:path/polyline/polygon form one family: a path without curves is drawn as a polyline) and
  arcs. Matched to ODP elements by drawing order per family (counts must agree) and accepted only when
  each marked end lies in a drawn head and each other end at the drawn line's end (0.05 mm), line and
  heads one colour, nothing else drawn, groups untransformed, no text. CHECK 2 measures such a shape
  by its old box (`pkg.exact_arrows`). 6.4 draws transparency through an SVG mask (ignored). Arcs:
  every version writes marker-end as `tailEnd` (v2.1 swapped them - wrong). Heads left at a nearest
  size and still > 0.01 mm off are marked for CHECK 3 (`pkg.arrow_marks`).
* **Bullet symbols**: `fix_bullet_fonts`/`finish_bullet_fonts` put Impress's OpenSymbol characters
  back (font embedded) instead of LibreOffice's Wingdings/Symbol stand-ins. Vertical position: Impress
  centres a symbol bullet on its line (editeng `outliner.cxx`, `ImpCalcBulletArea`), LibreOffice's PPTX
  reader centres it on PowerPoint's 1.2 × line, PowerPoint itself is reported (forums) to set it on the
  baseline. DrawingML has no vertical bullet offset → CHECK 3 leaves out only the up-and-down play
  around each bullet's ink box (a bullet out of place sideways is still caught) and the report asks
  for one look in PowerPoint.
* **Animations** (`fix_animations`): effect-by-effect comparison of ODP `anim:*` and PPTX `p:timing`
  (class, preset, target, paragraph builds, trigger, delay, duration, repeat, rewind, sound);
  LibreOffice drops accel/decel (all), repeatCount (6.4), sounds and physics nodes (26.8) — restored
  where PowerPoint has an equivalent. LibreOffice "physics" effects have none: reported plainly.
* **CHECK 3 helpers**: explain areas (slides that differ only inside SVG pictures, equations,
  arrowheads or bullet positions → info line, not a warning); a reader-adjusted copy works around
  LibreOffice-reader faults that PowerPoint does not have (6.4 highlight leak, link colour/underline,
  a straight line of zero height drawn slightly slanted; 26.8 turns a flipV shape half a turn about
  its corner instead of its centre → the copy writes rot+180° plus flipH, the same shape, which all four
  readers draw in place) — the delivered file is never changed for this.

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
  `make_inset_deck.py`, `make_shapes_deck.py` (60 shapes), `make_spacing_deck.py`/`measure_pitch.py`,
  `make_mirror_deck.py` (mirrored custom shapes with text), `make_connector_deck.py` (glued standard/
  straight/curved/"lines" connectors between eight shape kinds; arrowheads of many sizes),
  `make_powerpoint_check_deck.py` (red lines at Impress's baselines and under its bullets: open the
  converted `tests/decks/pptcheck_lo73.odp` in PowerPoint and take a screenshot),
  `make_colour_deck.py` (automatic text on a dark slide, a dark master, fills black→white as
  rectangles and table cells), `make_arrow_deck.py` (reaction arrows, dashed, equilibrium, hairline,
  red, transparent, curly/Bézier, polyline, arc, grouped), `make_equation_deck.py` (ten chemistry
  formulas at the size Impress gives them, one enlarged, one on a coloured panel). Note: the formula
  frames of `seminar61_lo64/lo73` are 367 cm wide (a headless-generation quirk of those two decks);
  use `equations_lo*.odp` and `deck1.odp` for equations. `make_transform_deck.py` (rectangle,
  ellipse, arrow with text, brace, triangle, text box, polygon, polyline, Bézier curve and picture,
  each turned 90°/270°/180°, flipped up-down / left-right (Impress's own Flip commands) and turned +
  flipped; slide 7: auto-growing text boxes with a stale stored height, one without any grow
  setting, turned auto-growing labels, a custom shape with text).
  Run the edge-case deck in place (`tests/my talks/edge cases deck.odp`; it links `../assets/grid.png`).
* **Validation**: `tests/validate.sh OUT` = `package_check.py` (content types, relationships, ids,
  well-formed XML) + `ooxml_check/` (Open XML SDK 3.5.1, Office 365 rules; needs the .NET 8 SDK) +
  optional XSD validator (env `OOXML_XSD_VALIDATOR`, e.g. the office/validate.py of Anthropic's
  pptx skill). Verify embedded fonts with `eot2ttf` (libeot) + fontTools.
* `tests/compare_render.sh SOFFICE ODP PPTX OUT.png PAGE…` → side-by-side ODP | PPTX | diff.
* Python 3.8 must keep working (`py64 -m py_compile conversion_ppt.py`); also test with numpy and
  fontTools absent (pure-Python diff path, no CFF conversion).

## 4. Current status (v2.4)

v2.4 (`docs/results_v2.4.md`): review of an alternative version the user received from another
assistant (v2.2 + 393 / − 62 lines, labelled 2.3 but without the v2.3 fixes, CHECK 2 at 0.1 mm;
pixel-exact "Result" check that fails every deck, text insets nudged by 0.01-0.03 mm to match
LibreOffice's reader). Tested on all 38 decks × 4 versions: worse than v2.3 (all v2.2 false alarms and
the auto-grow bug), but its one real catch (a shrink-on-overflow box 0.71 mm off) led to the
autofit repair above. Taken over: CHECK 1 says which comparisons could not run, exit code 130 on Ctrl-C
(and the report of an interrupted file says it is unfinished), options anywhere on the command line,
report written whole or not at all. Not taken: pixel-exact pass/fail (s80: every word within 0.010 mm
sideways and 0.050 mm up-down in the two PDFs, yet 15,027 of 1.54 million pixels differ at 150 dpi
because glyph edges snap to whole pixels of 0.17 mm - it fails all 152 conversions), nudging text to
LibreOffice's reader (moves PowerPoint away from Impress as often as towards it), refusing files with
a lock file (v2.4 converts and warns that unsaved changes are not included).
Regression: 38 decks × LibreOffice 6.4.7 / 7.3.7 / 24.2.7 / 26.8.2 — see `docs/results_v2.4.md` (v2.4:
every check result as v2.3's, files changed only on slides with shrunk text) and `docs/results_v2.3.md`
(v2.3: CHECK 2 at 0.01 mm measuring corners/points, turn and mirror; auto-growing boxes without a grow
setting no longer shrunk to their stale size; 6.4 lines no longer 0.02 mm short; re-saved ODP as a
third reading of laid-out boxes; unnamed objects named in the report; answers the report of the
user's own 46-slide deck converted by v2.2 with LibreOffice 24.2). v2.2 results in `docs/results_v2.2.md`: exact
arrowheads, equations at Impress's drawn size and ink centre).
All outputs pass the package rules, the Open XML SDK (0 errors) and the XSD schemas.
Error paths tested: missing / empty / corrupt / password-protected file, wrong extension, unicode
and spaces in names, read-only output folder, existing protected output, no LibreOffice, no
pdftoppm, no numpy/fontTools, interactive prompt, folder with good and broken files.

Known items (report them honestly):
* CHECK 2 compares with the ODP to 0.01 mm. Impress itself rounds mirrored custom shapes by up to
  0.02-0.03 mm between stored box, export and drawing (size unchanged); the PPTX gets the stored box.
* Fonts missing on the converting PC (user: Abyssinica SIL, Linux Libertine O) are reported; a font
  whose fsType allows only read-only embedding (user: "Standard Symbols PS") is not embedded.
* LibreOffice "physics" animations (fall, shoot …) have no PowerPoint equivalent → CHECK 1 ✖ with
  advice to pick another effect.
* A deck saved by a *newer* LibreOffice and converted with an *older* one: the older Impress may
  show theme-based table colours differently from how the author saw them (LibreOffice's own
  cross-version difference; seen with 26.8 decks in 24.2: "automatic" text in dark table cells is
  white in 26.8, black in 24.2 - the PPTX keeps the author's white, so CHECK 3 names 16 slides of
  seminar61_lo268 in 24.2). Same-version conversion is clean. The report says so
  (`newer_deck_note`: meta:generator of the ODP vs `soffice --version`, info line only).
* `pptcheck_lo73`: slide 2 has marker lines exactly on text baselines, so a pixel-rounding
  difference shows up in the overlay (the text baselines themselves are within 0.05 mm); the 6.4
  PPTX *reader* draws the title of slide 1 0.15 mm lower and some lines of slide 2 up to 0.2 mm off
  (the same file read by 7.3 shows only the 1-pixel rounding).
* Not exactly representable in PowerPoint (named in the report, left out of the overlay): bullet
  symbols' up-and-down position (DrawingML has no vertical bullet offset; the user accepts
  PowerPoint's rule), equations (Cambria Math differs in shape from Impress's formula fonts; size and
  centre are Impress's), one line spacing per paragraph (the per-line fit keeps every baseline
  nearest), slanted/curved connectors and exactly drawn arrows become unglued shapes. Arrowheads are
  exact (drawn as Impress draws them) unless the drawing could not be matched (then nearest size).
* PowerPoint cannot run here: "looks the same" is proven against LibreOffice's PPTX reader, which
  follows PowerPoint's line model. Hyperlinks are always underlined in PowerPoint. "Shrink text on
  overflow": PowerPoint shows the stored scale (Impress's size since v2.4) until the text is edited,
  then shrinks by its own steps; whether PowerPoint rounds a scaled size (e.g. 28 pt × 39.888 %) is
  not known here. Equations reopen in Impress as pictures. SVG: PowerPoint
  2019/365 draw the vector; 2016 and older the stand-in PNG Impress stored (~64 DPI).

## 5. TODO (in order)

1. Ask the user to run v2.4 on their real decks (the 46-slide deck of the v2.2 report, "STUDENT
   SEMINAR.odp") and paste the reports, or share the .odp files; fix what they show. The v2.2 report had 19 text
   boxes 0.11-4.06 mm off and CHECK 3 warnings on many slides - matched by the v2.2 auto-grow bug
   in the test decks, not yet proven on the real file. Its info line "boxes with a visible
   outline/fill have no top margin ... up to 0.51 mm left" is a real remaining offset (first line
   lower in PowerPoint in framed boxes without top inset; a negative inset or a first-paragraph
   line-spacing trick would need checking in real PowerPoint).
   (`docs/user_report_STUDENT_SEMINAR_LO7.3.txt` is from an older build: a crash "list index out of
   range" and merged-cell text on slide 50 - both fixed by v1.9; `tests/decks/seminar61_lo*.odp`
   imitate that deck.)
2. Ask for PowerPoint screenshots from Windows: the converted `tests/decks/pptcheck_lo73.odp`
   (red lines at Impress's baselines and under its bullets - settles the bullet position and the
   line model in real PowerPoint), `colours_lo73.odp` (automatic colours), `equations_lo73.odp`
   next to Impress's slide (settles where PowerPoint's Cambria Math lands vertically inside the
   centred box), `arrows_lo73.odp`, `deck1.odp` slide 5 (shrink-on-overflow box: the text must fill
   the box as in Impress, not overflow or stay small), and a few slides of the user's own deck.
3. CHECK 1: list indents for levels > 0; tile fills with absolute tile size or offsets are left as
   LibreOffice writes them (not compared).
4. Optional: approximate LibreOffice physics effects with motion paths.
5. Optional, line model: the per-line fit puts a paragraph's first baseline exactly and lets the
   whole-percent error grow to its last line (24.2 deck1 slide 5: 75 % leaves +0.02 mm per line,
   +0.12 mm at line 7). Centring that error would halve it; writing spcPct in 1/1000 % would make
   PowerPoint exact, but LibreOffice and Impress read whole percents (CHECK 3 and reopening in Impress
   would then differ). Changes every deck: needs the full four-version regression.

## 6. Ground rules for changes

* Every repair inside `safe(...)`; never let one repair stop the file being written.
* Never replace editable content with pictures. Never change an element's geometry unless the
  change is invisible and recorded for CHECK 2 (see `pkg.lifted`).
* When a repair deliberately makes the PPTX differ from the raw values, teach the matching check
  to expect it (`gap_corr`, `lifted`, CHECK 3 reference copy / explain areas).
* Never hide a real difference; report lines are read by a chemist: plain words, say what to do.
* After every change: pyflakes clean, regression on all four LibreOffice versions, `tests/validate.sh`,
  Python 3.8 compile.

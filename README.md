# conversion_ppt — Impress (.odp) to PowerPoint (.pptx) without things moving

`conversion_ppt.py` turns LibreOffice Impress presentations into PowerPoint files that look and
behave the same on a Windows PC with Microsoft PowerPoint. It lets LibreOffice do the export, then
repairs what that export gets wrong and checks the result three ways:

* **CHECK 1, content.** Text, spacing, bullets, pictures, tables, charts, equations, notes,
  hyperlinks, footers, transitions and every animation effect, compared one by one.
* **CHECK 2, position and size.** Every object is checked against the .odp, to within 0.01 mm (the
  smallest step an .odp stores): where its corners are, so position, size, turn and mirror together.
  Lines, polygons and curves are checked point by point against Impress's own drawing.
* **CHECK 3, picture.** Each slide is drawn from the .odp and from the .pptx, and the two
  pictures are compared: first for anything moved by more than 0.5 mm, then laid on top of each
  other at 150 dpi, where nothing may be drawn more than one pixel (0.17 mm) away from where
  Impress draws it.

Everything stays editable; nothing is turned into a picture. Each converted file gets a plain-language
report (`<name>_conversion_report.txt`) next to it.

## Install (Ubuntu 20.04 / 22.04 / 24.04 or newer)

```
sudo apt update
sudo apt install -y libreoffice-impress libreoffice-math poppler-utils fontconfig ffmpeg python3-fonttools python3-numpy fonts-crosextra-carlito fonts-crosextra-caladea
```

Only LibreOffice and Python 3.8 or newer are required. Without the others the script still works,
with less: no CHECK 3 without poppler-utils (the report says so), no embedding of .otf fonts
without python3-fonttools (the report says so), a slower CHECK 3 without python3-numpy, and a plain
dark cover picture instead of the video's first frame without ffmpeg.

## Run

```
python3 conversion_ppt.py                         # asks for a file or a folder, lets you pick
python3 conversion_ppt.py "/path/to/talks"        # every .odp in the folder
python3 conversion_ppt.py "talk.odp" -y           # one file, replace an existing talk.pptx
python3 conversion_ppt.py "/path/to/talks" -o ~/Desktop/pptx -r   # sub-folders too, results elsewhere
```

At the end the script prints one line per file:

* **DONE - all checks passed**: nothing to do.
* **warnings worth a look**: the report names the slides to look at.
* **PROBLEM(S) FOUND**: the report says what is wrong and what to do about it.

The .pptx is written in every case.

## Good to know

* Install the fonts your talk uses on the Linux PC before converting (for example
  `sudo apt install fonts-sil-abyssinica fonts-linuxlibertine python3-fonttools`). A font that is
  missing there is replaced by another one in Impress's own layout, so the sizes of text boxes and
  the line breaks change, and it cannot be embedded for PowerPoint either. The report names every
  missing font. A font whose licence allows only read-only embedding is not embedded (PowerPoint
  would lock editing); the report names it too.
* Use the same LibreOffice version that the talk was made with, if you can. When a file was saved
  by a newer LibreOffice, the report says so.
* There is no "LibreOffice 8". After 7.6 the version numbers became year-based (24.2, 24.8,
  25.2 …). The script works with whatever LibreOffice is installed.
* PowerPoint always underlines hyperlinks; Impress does not.
* PowerPoint has no "automatic" text colour. Such text gets the colour Impress shows it in (for
  example white on a dark box or a dark slide background), so it stays readable in PowerPoint.
* PowerPoint has only nine arrowhead sizes, set in steps of the line width. Where none of them
  matches Impress's arrowhead, the arrow (straight, curved, polyline, arc or connector) is drawn as
  one shape exactly as Impress draws it: line and arrowhead together. It stays a shape you can move,
  resize and recolour (fill and outline). Where one of the nine sizes matches, it is used.
* Connectors keep their glue where PowerPoint has a matching connection point. A connector with a
  slanted or curved middle part (PowerPoint has no such connector) becomes a line along exactly the
  same route; it no longer follows its shapes when they are moved.
* Impress centres a bullet symbol on its line; PowerPoint is reported to set it on the baseline of
  the text. No PowerPoint setting moves a bullet up or down on its own, so small bullets may sit a
  little lower in PowerPoint. Please look at one slide with bullets in PowerPoint.
* LibreOffice's "physics" animations (fall, shoot …) have no PowerPoint equivalent. The report
  names them so you can choose another effect.
* Text boxes with "Shrink text on overflow": PowerPoint shows such text at the size stored in the
  file and does not shrink it again when it opens the file. The script stores the size Impress shows
  it at (LibreOffice's own export can store a quite different size, with LibreOffice 6.4 even about
  one eighth of it), with Impress's line spacing. Only when you edit that text in PowerPoint does
  PowerPoint shrink it again by its own rule, which may come out a little different.
* Equations become PowerPoint equations (PowerPoint's math font, Cambria Math), at the size Impress
  draws them and centred where Impress draws them. Cambria Math is shaped a little differently from
  Impress's formula fonts, so a formula can be slightly wider or narrower. If you open the .pptx in
  Impress again, equations show as pictures.

Developer notes: `CLAUDE.md`. Test results: `docs/results_v2.4.md`.

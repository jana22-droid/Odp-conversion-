# conversion_ppt — Impress (.odp) to PowerPoint (.pptx) without things moving

`conversion_ppt.py` turns LibreOffice Impress presentations into PowerPoint files that look and
behave the same on a Windows PC with Microsoft PowerPoint. It lets LibreOffice do the export, then
repairs what that export gets wrong and checks the result three ways:

* **CHECK 1, content.** Text, spacing, bullets, pictures, tables, charts, equations, notes,
  hyperlinks, footers, transitions and every animation effect, compared one by one.
* **CHECK 2, position and size.** Every object is checked against the .odp, to within 0.1 mm.
* **CHECK 3, picture.** Each slide is drawn from the .odp and from the .pptx, and the two
  pictures are compared.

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

* Use the same LibreOffice version that the talk was made with, if you can. When a file was saved
  by a newer LibreOffice, the report says so.
* There is no "LibreOffice 8". After 7.6 the version numbers became year-based (24.2, 24.8,
  25.2 …). The script works with whatever LibreOffice is installed.
* PowerPoint always underlines hyperlinks; Impress does not.
* LibreOffice's "physics" animations (fall, shoot …) have no PowerPoint equivalent. The report
  names them so you can choose another effect.
* Equations become PowerPoint equations. If you open the .pptx in Impress again, they show as
  pictures.

Developer notes: `CLAUDE.md`. Test results: `docs/results_v2.0.md`.

#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
conversion_ppt.py -- ODP -> PPTX converter that keeps the layout, and proves it.

Why plain "Save as PPTX" drifts (all measured with LibreOffice's own renderer):
  * Line height.  Impress spaces lines by each font's own ascent+descent
    (Liberation Sans 1.12 x size, DejaVu 1.16, Carlito 1.22 ...); PowerPoint
    spaces every line at 1.20 x size.  Multi-line text grows or shrinks, then
    overflows, auto-shrinks or pushes the layout around.
  * Paragraph gaps.  Impress uses the larger of "space below"/"space above",
    PowerPoint adds the two together.
  * LibreOffice's PPTX export silently drops space above/below and all indents
    of plain left-aligned paragraphs.
  * Linux fonts (DejaVu, Noto, Fira, Ubuntu ...) do not exist on Windows.
  * Equations are written without a size (PowerPoint draws them at 18 pt) and
    LibreOffice cannot read them back; charts get no data sheet ("Edit Data"
    fails in PowerPoint); auto-growing text boxes become fixed boxes.

What this script does for every .odp (or .fodp) file:
  1. scans each slide element of the ODP (position, size, rotation, text,
     paragraphs, pictures, tables, chart values, equations, notes, animations);
  2. converts with LibreOffice itself (headless, private profile, so an open
     LibreOffice window cannot interfere);
  3. repairs the PPTX: per-paragraph line-spacing compensation, paragraph gaps,
     restored indents/spacing, embedded fonts (metric-identical Windows twins for
     Liberation/Carlito/Caladea), real-size editable equations with a picture
     for LibreOffice, chart data sheets, linked pictures embedded, auto-growing
     boxes kept, and any element that moved is put back;
  4. checks the written PPTX three independent ways and writes a report:
       CHECK 1 content  - slides, every text block, paragraph spacing/indents,
                          pictures, table cells, chart data points, equations,
                          speaker notes, animation effects, hidden slides
       CHECK 2 geometry - position / size / turn / mirror of every element (0.01 mm)
       CHECK 3 visual   - ODP and PPTX rendered by LibreOffice and compared
                          pixel by pixel (shifts above ~0.5 mm are reported)

Usage
  python3 conversion_ppt.py                    asks for a file or folder path
  python3 conversion_ppt.py talk.odp           one file
  python3 conversion_ppt.py ~/Talks            every .odp in the folder
  python3 conversion_ppt.py ~/Talks -r         ... including sub-folders
  python3 conversion_ppt.py talk.odp -o /media/$USER/PENDRIVE

Options
  -o DIR / --outdir DIR   write the .pptx files to DIR (default: next to each .odp)
  -y / --yes              overwrite existing .pptx files without asking
  -r / --recursive        search sub-folders too
  --no-visual-check       skip CHECK 3 (faster)
  --no-font-embedding     do not embed fonts (smaller file)
  --keep-temp             keep the working folder (for debugging)

The .odp is never modified.  Each .pptx gets a <name>_conversion_report.txt.
Needs Python 3.8+ and LibreOffice.  Uses fontconfig (fc-list, fc-match) to find
fonts and poppler-utils (pdftoppm) for CHECK 3 and equation pictures; both are
standard on Linux desktops.  Optional: numpy (faster CHECK 3) and fonttools
(lets .otf/CFF fonts be embedded): sudo apt install python3-numpy python3-fonttools
Nothing outside the Python standard library is required.
"""

from __future__ import annotations

import argparse
import colorsys
import copy
import difflib
import glob
import html
import io
import math
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import time
import urllib.parse
import xml.etree.ElementTree as ET
import zipfile
from xml.sax.saxutils import escape as xml_escape

__version__ = "2.4"

# --------------------------------------------------------------------------- #
#  Constants
# --------------------------------------------------------------------------- #
NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "presentation": "urn:oasis:names:tc:opendocument:xmlns:presentation:1.0",
    "anim": "urn:oasis:names:tc:opendocument:xmlns:animation:1.0",
    "smil": "urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0",
    "dr3d": "urn:oasis:names:tc:opendocument:xmlns:dr3d:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
    "math": "http://www.w3.org/1998/Math/MathML",
    # OOXML
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "a14": "http://schemas.microsoft.com/office/drawing/2010/main",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
REL_FONT = REL + "font"
REL_PACKAGE = REL + "package"
REL_IMAGE = REL + "image"
CT_FONTDATA = "application/x-fontdata"
CT_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
IMAGE_CT = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg", "gif": "image/gif",
            "bmp": "image/bmp", "tif": "image/tiff", "tiff": "image/tiff", "svg": "image/svg+xml",
            "emf": "image/x-emf", "wmf": "image/x-wmf", "webp": "image/webp"}

CLSID_MATH = "078b7aba-54fc-457f-8551-6147e776a997"
CLSID_CHART = "12dcae26-281f-416f-a234-c3086127382e"

GEOM_TOLERANCE_EMU = 360           # 0.01 mm: the finest step an ODP stores
GEOM_FIX_MAX_EMU = 360000 * 5      # never "fix" by more than 5 cm (would mean a mis-pairing)
VISUAL_DPI = 50
VISUAL_PIXEL_THRESHOLD = 48        # 0..255 difference that counts as "changed"
VISUAL_SLIDE_LIMIT_PCT = 0.3       # % of pixels (beyond a 1-pixel shift) above which a slide is flagged
VISUAL_FINE_DPI = 150              # "superimposed" check (needs numpy): 1 pixel = 0.17 mm
VISUAL_FINE_TILE = 24              # pixels (4 mm): each tile that differs is lined up again by shifting it
VISUAL_FINE_MIN_PIXELS = 6         # pixels in one tile drawn more than 1 pixel away from Impress: not superimposable

# Linux fonts whose character widths are identical to a Windows font.
METRIC_TWINS = {
    "liberation sans": "Arial", "liberation sans narrow": "Arial Narrow",
    "liberation serif": "Times New Roman", "liberation mono": "Courier New",
    "arimo": "Arial", "tinos": "Times New Roman", "cousine": "Courier New",
    "carlito": "Calibri", "caladea": "Cambria", "gelasio": "Georgia",
    "albany": "Arial", "albany amt": "Arial", "thorndale": "Times New Roman",
    "thorndale amt": "Times New Roman", "cumberland": "Courier New", "cumberland amt": "Courier New",
}
# Bullet / symbol fonts (LibreOffice maps OpenSymbol bullets onto these on export).
SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", "mt extra",
                "opensymbol", "starsymbol"}
# Fonts present on a standard Windows 10/11 + Microsoft Office PC.
WINDOWS_FONTS = {f.lower() for f in """
Arial|Arial Black|Arial Narrow|Arial Rounded MT Bold|Bahnschrift|Book Antiqua|Bookman Old Style|
Calibri|Calibri Light|Cambria|Cambria Math|Candara|Candara Light|Century|Century Gothic|Comic Sans MS|
Consolas|Constantia|Corbel|Corbel Light|Courier New|Ebrima|Franklin Gothic Book|Franklin Gothic Medium|
Gabriola|Gadugi|Garamond|Georgia|Gill Sans MT|HoloLens MDL2 Assets|Impact|Ink Free|Javanese Text|
Leelawadee UI|Lucida Bright|Lucida Console|Lucida Sans|Lucida Sans Typewriter|Lucida Sans Unicode|
Malgun Gothic|Marlett|Microsoft Himalaya|Microsoft JhengHei|Microsoft New Tai Lue|Microsoft PhagsPa|
Microsoft Sans Serif|Microsoft Tai Le|Microsoft YaHei|Microsoft Yi Baiti|MingLiU-ExtB|Mongolian Baiti|
Monotype Corsiva|MS Gothic|MS Mincho|MS PGothic|MS UI Gothic|MV Boli|Myanmar Text|Nirmala UI|
Palatino Linotype|Rockwell|Segoe Fluent Icons|Segoe MDL2 Assets|Segoe Print|Segoe Script|Segoe UI|
Segoe UI Black|Segoe UI Emoji|Segoe UI Historic|Segoe UI Light|Segoe UI Semibold|Segoe UI Semilight|
Segoe UI Symbol|SimSun|SimSun-ExtB|Sitka Banner|Sitka Display|Sitka Heading|Sitka Small|Sitka Subheading|
Sitka Text|Sylfaen|Symbol|Tahoma|Times New Roman|Trebuchet MS|Tw Cen MT|Verdana|Webdings|Wingdings|
Wingdings 2|Wingdings 3|Yu Gothic|Yu Gothic UI|Aptos|Aptos Display|Aptos Narrow|Aptos Mono|Aptos Serif|
Agency FB|Bodoni MT|Britannic Bold|Brush Script MT|Calisto MT|Castellar|Centaur|Cooper Black|
Copperplate Gothic Bold|Copperplate Gothic Light|Edwardian Script ITC|Elephant|Felix Titling|Footlight MT Light|
Gill Sans MT Condensed|Goudy Old Style|Haettenschweiler|High Tower Text|Lucida Calligraphy|Lucida Fax|
Lucida Handwriting|Maiandra GD|MS Reference Sans Serif|MS Reference Specialty|Perpetua|Rockwell Condensed|
Tw Cen MT Condensed|Wide Latin""".replace("\n", "").split("|") if f.strip()}

# --------------------------------------------------------------------------- #
#  Small helpers
# --------------------------------------------------------------------------- #
def q(prefix: str, tag: str) -> str:
    return "{%s}%s" % (NS[prefix], tag)


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def ga(el, prefix: str, name: str, default=None):
    return el.get(q(prefix, name), default)


_UNICODE_OK = True
try:
    "✔⚠✖".encode(sys.stdout.encoding or "ascii")
except Exception:
    _UNICODE_OK = False
SYM = {"ok": "✔" if _UNICODE_OK else "OK", "warn": "⚠" if _UNICODE_OK else "!!",
       "fail": "✖" if _UNICODE_OK else "XX", "info": "•" if _UNICODE_OK else "-"}
_COLOR = sys.stdout.isatty() and os.environ.get("NO_COLOR") is None
_COL = {"ok": "\033[32m", "warn": "\033[33m", "fail": "\033[31m", "info": "\033[36m"}


class Report:
    """Collects findings for one file; prints them live and saves them as text."""

    def __init__(self, src: str):
        self.src = src
        self.lines: list[tuple[str, str, str]] = []

    def add(self, level: str, topic: str, msg: str, quiet: bool = False):
        self.lines.append((level, topic, msg))
        if not quiet:
            sym = SYM[level]
            if _COLOR:
                sym = _COL[level] + sym + "\033[0m"
            first, *rest = msg.split("\n")
            print("   %s %-9s %s" % (sym, topic, first))
            for r in rest:
                print("     %-9s %s" % ("", r))

    def count(self, level: str) -> int:
        return sum(1 for l, _, _ in self.lines if l == level)

    def text(self) -> str:
        out = ["conversion_ppt.py %s report" % __version__, "Source : %s" % self.src,
               "Time   : %s" % time.strftime("%Y-%m-%d %H:%M:%S"), ""]
        for level, topic, msg in self.lines:
            out.append("%s %-9s %s" % (SYM[level], topic, msg.replace("\n", "\n" + " " * 13)))
        out.append("")
        out.append("Summary: %d ok, %d warnings, %d problems" %
                   (self.count("ok"), self.count("warn"), self.count("fail")))
        return "\n".join(out) + "\n"


def run(cmd, timeout=300, **kw):
    return subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=timeout, **kw)


def mm(emu: float) -> str:
    return "%.2f mm" % (emu / 36000.0)


# --------------------------------------------------------------------------- #
#  LibreOffice
# --------------------------------------------------------------------------- #
def find_soffice() -> list | None:
    env = os.environ.get("CONVERSION_PPT_SOFFICE")
    if env and shutil.which(env):
        return [shutil.which(env)]
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return [p]
    cands = ["/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
             "/usr/lib64/libreoffice/program/soffice", "/snap/bin/libreoffice",
             "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    cands += sorted(glob.glob("/opt/libreoffice*/program/soffice"), reverse=True)
    for c in cands:
        if os.path.isfile(c) and os.access(c, os.X_OK):
            return [c]
    if shutil.which("flatpak"):
        r = run(["flatpak", "info", "org.libreoffice.LibreOffice"], timeout=30)
        if r.returncode == 0:
            return ["flatpak", "run", "--command=soffice", "org.libreoffice.LibreOffice"]
    return None


def _lo_release(text: str):
    """(major, minor) from 'LibreOffice 7.3.7.2 30(Build:2)' or a meta:generator such as
    'LibreOffice/26.8.2.2$Linux_X86_64 ...'; None for anything else."""
    m = re.search(r"LibreOffice(?:Dev)?[ /](\d+)\.(\d+)", text or "")
    return (int(m.group(1)), int(m.group(2))) if m else None


def newer_deck_note(odp_path: str, lo_version: str) -> str:
    """A plain note when the file was last saved by a newer LibreOffice than the one converting it:
    the older Impress may show some things (theme colours of tables, for example) differently from
    how the author saw them, and the export follows what the older Impress shows."""
    try:
        with zipfile.ZipFile(odp_path) as zz:
            meta = zz.read("meta.xml").decode("utf-8", "replace")
    except Exception:
        return ""
    m = re.search(r"<meta:generator>([^<]*)</meta:generator>", meta)
    saved, conv = _lo_release(m.group(1) if m else ""), _lo_release(lo_version)
    if not saved or not conv or saved <= conv:
        return ""
    return ("this file was last saved by LibreOffice %d.%d, which is newer than the LibreOffice %d.%d "
            "used for the conversion. The older version may show a few things differently from how they "
            "looked when the file was saved (for example table colours taken from the theme, or 'automatic' "
            "text colour in table cells), and the visual check compares with what the older version shows, so "
            "it may name slides for that reason. For the most faithful result, convert on the computer "
            "where the file was made, or install LibreOffice %d.%d or newer here." % (saved + conv + saved))


class LibreOffice:
    def __init__(self, cmd: list, workdir: str):
        self.cmd = cmd
        self.profile = os.path.join(workdir, "lo_profile")
        os.makedirs(self.profile, exist_ok=True)
        self.version = ""
        try:
            r = run(cmd + ["--version"], timeout=60)
            self.version = r.stdout.decode("utf-8", "replace").strip().splitlines()[0]
        except Exception:
            pass

    def convert(self, src: str, fmt: str, outdir: str, timeout=600) -> str:
        """Run soffice --convert-to; return the produced file path."""
        os.makedirs(outdir, exist_ok=True)
        url = "file://" + urllib.parse.quote(os.path.abspath(self.profile))
        cmd = self.cmd + ["-env:UserInstallation=" + url, "--headless", "--invisible", "--norestore",
                          "--nologo", "--nodefault", "--nolockcheck",
                          "--convert-to", fmt, "--outdir", outdir, src]
        ext = fmt.split(":")[0]
        expected = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "." + ext)
        if os.path.exists(expected):
            os.remove(expected)
        last = ""
        for attempt in range(2):          # the very first start creates the profile; retry once
            try:
                r = run(cmd, timeout=timeout)
                last = (r.stdout + r.stderr).decode("utf-8", "replace").strip()
            except subprocess.TimeoutExpired:
                last = "LibreOffice did not finish within %d s" % timeout
            if os.path.exists(expected) and os.path.getsize(expected) > 0:
                return expected
            time.sleep(1)
        raise RuntimeError("LibreOffice could not convert %s:\n%s" % (os.path.basename(src), last))


# --------------------------------------------------------------------------- #
#  ODP reading
# --------------------------------------------------------------------------- #
_LEN_RE = re.compile(r"\s*([-+]?\d*\.?\d+(?:[eE][-+]?\d+)?)\s*([a-zA-Z%]*)")
_UNIT_EMU = {"cm": 360000.0, "mm": 36000.0, "in": 914400.0, "inch": 914400.0, "pt": 12700.0,
             "pc": 152400.0, "px": 9525.0, "": 9525.0}


def length_emu(v) -> float | None:
    if v is None:
        return None
    m = _LEN_RE.match(v)
    if not m or m.group(2).lower() not in _UNIT_EMU:
        return None
    return float(m.group(1)) * _UNIT_EMU[m.group(2).lower()]


def parse_transform(t: str):
    ops = re.findall(r"([a-zA-Z]+)\s*\(([^)]*)\)", t or "")
    return [(o.lower(), [s for s in re.split(r"[\s,]+", a.strip()) if s]) for o, a in ops]


FIELD_TAGS = {"page-number", "page-count", "date", "time", "title", "subject", "author-name",
              "file-name", "sender-firstname", "header", "footer", "date-time", "slide-name",
              "page-name", "initial-creator", "creation-date", "chapter"}


def odf_para_text(p) -> str:
    out = []

    def walk(e):
        tag = local(e.tag)
        if e.tag.startswith("{%s}" % NS["text"]) and tag in FIELD_TAGS:
            out.append("<F>")
            if e.tail:
                out.append(e.tail)
            return
        if tag == "s" and e.tag == q("text", "s"):
            out.append(" " * int(ga(e, "text", "c", "1") or 1))
        elif tag == "tab" and e.tag == q("text", "tab"):
            out.append("\t")
        elif tag == "line-break":
            out.append("\n")
        elif e.tag.startswith("{%s}" % NS["draw"]) or e.tag.startswith("{%s}" % NS["svg"]) \
                or tag in ("note", "annotation", "bookmark-ref"):
            if e.tail:
                out.append(e.tail)
            return
        else:
            if e is not p and e.text:
                out.append(e.text)
        for c in e:
            walk(c)
        if e is not p and e.tail:
            out.append(e.tail)

    if p.text:
        out.append(p.text)
    for c in p:
        walk(c)
    return "".join(out)


def odf_text(el) -> str:
    """All paragraphs of a shape (not of nested shapes), joined with newlines."""
    paras = []

    def walk(e):
        for c in e:
            t = local(c.tag)
            if c.tag in (q("text", "p"), q("text", "h")):
                paras.append(odf_para_text(c))
            elif c.tag.startswith("{%s}" % NS["text"]) and t in ("list", "list-item", "list-header", "section"):
                walk(c)
            elif c.tag == q("draw", "text-box"):
                walk(c)
    walk(el)
    return "\n".join(paras)


def odf_paragraphs(el):
    """[(text:p element, list level)] of a shape, in order (0 = not in a list)."""
    out = []

    def walk(e, level):
        for c in e:
            t = local(c.tag)
            if c.tag in (q("text", "p"), q("text", "h")):
                out.append((c, level))
            elif c.tag == q("text", "list"):
                walk(c, level + 1)
            elif c.tag.startswith("{%s}" % NS["text"]) and t in ("list-item", "list-header", "section"):
                walk(c, level)
            elif c.tag == q("draw", "text-box"):
                walk(c, level)
    walk(el, 0)
    return out


PARA_PROPS = ("margin-top", "margin-bottom", "margin-left", "margin-right", "text-indent")


def _outline_level_style(doc, shape_el, level):
    """Name of Impress' outline style for this level (e.g. 'Default-outline2'), or None."""
    name = ga(shape_el, "presentation", "style-name")
    seen = set()
    while name and name not in seen:
        seen.add(name)
        m = re.match(r"^(.*-outline)(\d+)$", name)
        if m:
            return "%s%d" % (m.group(1), max(1, min(level, 9)))
        st = doc.st.get(("presentation", name))
        name = ga(st, "style", "parent-style-name") if st is not None else None
    return None


def odf_para_props(doc, shape_el, p_el, level=0):
    """Resolved paragraph spacing/indents (EMU) of one paragraph, following Impress' style chain
    (paragraph style, outline level style for placeholders, shape styles, defaults)."""
    chain = [("paragraph", ga(p_el, "text", "style-name"))]
    if ga(shape_el, "presentation", "class") == "outline":
        lvl = _outline_level_style(doc, shape_el, level or 1)
        if lvl:
            chain.append(("presentation", lvl))
    chain += [("presentation", ga(shape_el, "presentation", "style-name")),
              ("paragraph", ga(shape_el, "draw", "text-style-name")),
              ("graphic", ga(shape_el, "draw", "style-name"))]
    res = {}
    for prop in PARA_PROPS:
        v = None
        for fam, name in chain:
            if name:
                v = doc.style_prop(fam, name, "fo", prop, sub="paragraph-properties")
                if v is not None:
                    break
        if v is None:
            res[prop] = 0.0
        elif "%" in v:
            res[prop] = None
        else:
            res[prop] = length_emu(v) or 0.0
    return res


def norm_text(s: str) -> str:
    s = s.replace("\u00a0", " ").replace("\u200b", "").replace("\r", "")
    return re.sub(r"\s+", " ", s).strip()


class OdpDoc:
    def __init__(self, path: str):
        self.path = path
        self.dir = os.path.dirname(os.path.abspath(path))
        self.zip = zipfile.ZipFile(path)
        self.names = set(self.zip.namelist())
        self.content = ET.fromstring(self.zip.read("content.xml"))
        self.styles = ET.fromstring(self.zip.read("styles.xml")) if "styles.xml" in self.names else None
        self._style_index()

    def read(self, name: str) -> bytes | None:
        name = name.lstrip("./") if name.startswith("./") else name
        try:
            return self.zip.read(name)
        except KeyError:
            return None

    # ---- styles ---------------------------------------------------------
    def _style_index(self):
        self.st = {}
        self.defaults = {}
        for root in (self.styles, self.content):
            if root is None:
                continue
            for s in root.iter(q("style", "style")):
                self.st[(ga(s, "style", "family"), ga(s, "style", "name"))] = s
            for s in root.iter(q("style", "default-style")):
                self.defaults[ga(s, "style", "family")] = s

    def style_prop(self, family: str, name: str | None, prefix: str, attr: str, sub="graphic-properties"):
        seen = set()
        while name and (family, name) not in seen:
            seen.add((family, name))
            s = self.st.get((family, name))
            if s is None:
                break
            for pr in s.findall(q("style", sub)):
                v = ga(pr, prefix, attr)
                if v is not None:
                    return v
            name = ga(s, "style", "parent-style-name")
        d = self.defaults.get(family)
        if d is not None:
            for pr in d.findall(q("style", sub)):
                v = ga(pr, prefix, attr)
                if v is not None:
                    return v
        return None

    def shape_prop(self, el, prefix: str, attr: str):
        v = self.style_prop("graphic", ga(el, "draw", "style-name"), prefix, attr)
        if v is None:
            v = self.style_prop("presentation", ga(el, "presentation", "style-name"), prefix, attr)
        return v

    # ---- slides ---------------------------------------------------------
    def pages(self):
        body = self.content.find(q("office", "body"))
        pres = body.find(q("office", "presentation")) if body is not None else None
        return pres.findall(q("draw", "page")) if pres is not None else []

    def slide_size(self):
        if self.styles is None:
            return None
        masters = {ga(m, "style", "name"): m for m in self.styles.iter(q("style", "master-page"))}
        layouts = {ga(l, "style", "name"): l for l in self.styles.iter(q("style", "page-layout"))}
        pages = self.pages()
        mname = ga(pages[0], "draw", "master-page-name") if pages else None
        m = masters.get(mname)
        if m is None and masters:
            m = list(masters.values())[0]
        if m is None:
            return None
        pl = layouts.get(ga(m, "style", "page-layout-name"))
        if pl is None:
            return None
        pp = pl.find(q("style", "page-layout-properties"))
        if pp is None:
            return None
        return length_emu(ga(pp, "fo", "page-width")), length_emu(ga(pp, "fo", "page-height"))

    def page_prop(self, page, prefix, attr):
        return self.style_prop("drawing-page", ga(page, "draw", "style-name"), prefix, attr,
                               sub="drawing-page-properties")

    def page_sound(self, page):
        """Sound file (href) played with the slide transition, or None."""
        st = self.st.get(("drawing-page", ga(page, "draw", "style-name")))
        for pr in (st.findall(q("style", "drawing-page-properties")) if st is not None else []):
            snd = pr.find(q("presentation", "sound"))
            if snd is not None:
                return ga(snd, "xlink", "href", "") or ""
        return None


# --- ODP element scan --------------------------------------------------------
SHAPE_TAGS = {"custom-shape", "rect", "ellipse", "circle", "polygon", "polyline", "path",
              "regular-polygon", "caption", "measure", "line", "connector", "frame", "g", "control"}


def odp_geometry(el):
    """(x, y, w, h, rot_deg_clockwise) in EMU, or None."""
    tag = local(el.tag)
    if tag in ("line", "connector", "measure"):
        xs = [length_emu(ga(el, "svg", "x1")), length_emu(ga(el, "svg", "x2"))]
        ys = [length_emu(ga(el, "svg", "y1")), length_emu(ga(el, "svg", "y2"))]
        if None in xs or None in ys:
            return None
        if ga(el, "draw", "transform"):
            return None
        return (min(xs), min(ys), abs(xs[1] - xs[0]), abs(ys[1] - ys[0]), 0.0)
    w, h = length_emu(ga(el, "svg", "width")), length_emu(ga(el, "svg", "height"))
    if w is None or h is None:
        return None
    t = ga(el, "draw", "transform")
    if t:
        ops = parse_transform(t)
        a, tx, ty = 0.0, 0.0, 0.0
        for op, args in ops:
            if op == "rotate" and len(args) == 1:
                a += float(args[0])
            elif op == "translate" and len(args) in (1, 2):
                tx += length_emu(args[0]) or 0.0
                ty += (length_emu(args[1]) or 0.0) if len(args) == 2 else 0.0
            elif op == "skewx" and len(args) == 1 and abs(float(args[0])) < 1e-9:
                pass
            elif op == "scale" and all(abs(float(x) - 1) < 1e-9 for x in args):
                pass
            else:
                return None
        if any(op == "translate" for op, _ in ops) and any(op == "rotate" for op, _ in ops):
            # rotation precedes translation in LibreOffice's output
            if ops[0][0] != "rotate":
                return None
        cx = (w / 2) * math.cos(a) + (h / 2) * math.sin(a) + tx
        cy = -(w / 2) * math.sin(a) + (h / 2) * math.cos(a) + ty
        return (cx - w / 2, cy - h / 2, w, h, (-math.degrees(a)) % 360.0)
    x, y = length_emu(ga(el, "svg", "x")), length_emu(ga(el, "svg", "y"))
    if x is None or y is None:
        return None
    return (x, y, w, h, 0.0)


def odp_mirror(doc: OdpDoc, el):
    """How Impress mirrors an object: (left-right, up-down, order).  order 'slide': a custom shape is
    turned first and then mirrored on the slide (LibreOffice's own rule, which is why its export
    writes the turn the other way round where a single mirror is set); 'local': a picture is mirrored
    inside its frame and then turned, as a PowerPoint flip is.  Other objects have no mirror setting:
    Impress stores their mirror in the drawing itself or as a half turn."""
    if el.tag == q("draw", "custom-shape"):
        eg = el.find(q("draw", "enhanced-geometry"))
        if eg is None:
            return (False, False, "slide")
        return (ga(eg, "draw", "mirror-horizontal") == "true", ga(eg, "draw", "mirror-vertical") == "true", "slide")
    if el.tag == q("draw", "frame") and el.find(q("draw", "image")) is not None:
        words = (doc.shape_prop(el, "style", "mirror") or "none").lower().split()
        return ("horizontal" in words, "vertical" in words, "local")
    return (False, False, "local")


def placed_corners(geom, mh=False, mv=False, order="local"):
    """The four corners of an object's own box (top-left, top-right, bottom-right, bottom-left of its
    drawing before any turn or mirror) where they land on the slide, EMU.  geom = (x, y, w, h,
    clockwise turn in degrees) of the unturned box; mh/mv: mirrored left-right/up-down, before
    ('local', as PowerPoint flips) or after ('slide') the turn.  Two objects with the same corners
    in the same order are placed identically, whatever mix of turn and mirror each file uses."""
    x, y, w, h, rot = geom
    cx, cy = x + w / 2.0, y + h / 2.0
    a = math.radians(rot)
    ca, sa = math.cos(a), math.sin(a)
    out = []
    for ux, uy in ((-1, -1), (1, -1), (1, 1), (-1, 1)):
        dx, dy = ux * w / 2.0, uy * h / 2.0
        if order == "local":
            dx, dy = (-dx if mh else dx), (-dy if mv else dy)
        rx, ry = dx * ca - dy * sa, dx * sa + dy * ca
        if order == "slide":
            rx, ry = (-rx if mh else rx), (-ry if mv else ry)
        out.append((cx + rx, cy + ry))
    return out


def odp_drawing_points(el):
    """Every point (corners, ends and curve control points) of an ODP polygon, polyline or curve on the
    slide, EMU, from its own drawing data and turn; None for anything else (arcs inside a path,
    skewed or scaled objects)."""
    tag = local(el.tag)
    if tag not in ("polygon", "polyline", "path"):
        return None
    w, h = length_emu(ga(el, "svg", "width")), length_emu(ga(el, "svg", "height"))
    try:
        vb = [float(v) for v in (ga(el, "svg", "viewBox") or "").replace(",", " ").split()]
        if tag == "path":
            pts = [pt for _op, ps in _svg_path_segments(ga(el, "svg", "d", "")) for pt in ps]
        else:
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?",
                                                  ga(el, "draw", "points", ""))]
            pts = [(nums[k], nums[k + 1]) for k in range(0, len(nums) - 1, 2)]
    except (ValueError, KeyError, IndexError, TypeError):
        return None
    if w is None or h is None or len(vb) != 4 or not pts or len(pts) > 1500:
        return None
    a, tx, ty = 0.0, length_emu(ga(el, "svg", "x")) or 0.0, length_emu(ga(el, "svg", "y")) or 0.0
    t = ga(el, "draw", "transform")
    if t:
        ops = parse_transform(t)
        tx = ty = 0.0
        for op, args in ops:
            try:
                if op == "rotate" and len(args) == 1:
                    a += float(args[0])
                elif op == "translate" and len(args) in (1, 2):
                    tx += length_emu(args[0]) or 0.0
                    ty += (length_emu(args[1]) or 0.0) if len(args) == 2 else 0.0
                else:
                    return None
            except ValueError:
                return None
        if ops and ops[0][0] != "rotate" and any(op == "rotate" for op, _ in ops):
            return None
    ca, sa = math.cos(a), math.sin(a)
    out = []
    for px, py in pts:
        lx = (px - vb[0]) * w / vb[2] if vb[2] else 0.0
        ly = (py - vb[1]) * h / vb[3] if vb[3] else 0.0
        out.append((lx * ca + ly * sa + tx, -lx * sa + ly * ca + ty))
    return out


def pptx_drawing_points(p):
    """Every point of a PPTX shape's own drawing (custGeom of plain numbers) on the slide, EMU, with
    its flips and turn; None for preset shapes and drawings with formulas or arcs."""
    if p.get("tag") != "sp" or not p.get("geom") or p.get("turned_group"):
        return None
    sp = p["el"].find(q("p", "spPr"))
    cg = sp.find(q("a", "custGeom")) if sp is not None else None
    pl = cg.find(q("a", "pathLst")) if cg is not None else None
    if pl is None:
        return None
    X, Y, W, H, rot = p["geom"]
    fh, fv = p.get("flip", (False, False))
    a = math.radians(rot)
    ca, sa = math.cos(a), math.sin(a)
    out = []
    try:
        for path in pl.findall(q("a", "path")):
            pw, ph = float(path.get("w", "0")), float(path.get("h", "0"))
            for step in path:
                st = local(step.tag)
                if st == "close":
                    continue
                if st not in ("moveTo", "lnTo", "cubicBezTo", "quadBezTo"):
                    return None
                for pt in step.findall(q("a", "pt")):
                    px, py = float(int(pt.get("x"))), float(int(pt.get("y")))
                    lx = px * W / pw if pw else px      # no path size: the numbers are EMU of the box
                    ly = py * H / ph if ph else py
                    lx, ly = (W - lx if fh else lx), (H - ly if fv else ly)
                    dx, dy = lx - W / 2.0, ly - H / 2.0
                    out.append((X + W / 2.0 + dx * ca - dy * sa, Y + H / 2.0 + dx * sa + dy * ca))
    except (TypeError, ValueError):
        return None
    return out if 0 < len(out) <= 1500 else None


def points_apart(A, B) -> float:
    """How far apart two sets of points are: the largest distance (along x or y) from any point of
    one set to the nearest point of the other."""
    def one_way(P, Q):
        worst = 0.0
        for px, py in P:
            best = min(max(abs(px - qx), abs(py - qy)) for qx, qy in Q)
            worst = max(worst, best)
        return worst
    return max(one_way(A, B), one_way(B, A))


def drawing_apart(svg_paths, pts):
    """How far a PPTX drawing (points, EMU) is from Impress's (SVG paths, 1/100 mm): every PPTX point
    must lie on a point Impress draws, and every point of at least one of Impress's paths (its outline:
    the fill and the line are the same path, a shadow is a moved copy) on a PPTX point.  None when
    Impress's drawing cannot be read."""
    polys = []
    for d in svg_paths:
        try:
            pl = [(x * 360.0, y * 360.0) for x, y in _svg_path_points(d)]
        except (ValueError, IndexError):
            return None
        if pl:
            polys.append(pl)
    if not polys or sum(len(pl) for pl in polys) > 1500:
        return None

    def one_way(P, Q):
        return max(min(max(abs(px - qx), abs(py - qy)) for qx, qy in Q) for px, py in P)
    every = [pt for pl in polys for pt in pl]
    return max(one_way(pts, every), min(one_way(pl, pts) for pl in polys))


_KIND_WORD = {"text": "text box", "shape": "shape", "image": "picture", "table": "table", "chart": "chart",
              "math": "equation", "line": "line", "media": "video/sound", "ole": "object", "frame": "frame",
              "connector": "connector", "group": "group", "3d": "3D object"}
_TAG_WORD = {"polygon": "polygon", "polyline": "polyline", "path": "curve", "rect": "rectangle",
             "ellipse": "ellipse", "circle": "circle", "regular-polygon": "polygon"}


def elem_label(o, p=None) -> str:
    """How the report names an object: its name, or for an unnamed one what it is, its first words and
    where it sits, so it can be found on the slide."""
    nm = o.get("name") or (p or {}).get("name") or ""
    if nm:
        return "'%s'" % nm
    el = o.get("el")
    word = _KIND_WORD.get(o.get("kind"), o.get("kind") or "object")
    if o.get("kind") == "shape" and el is not None:
        word = _TAG_WORD.get(local(el.tag), word)
        if el.tag == q("draw", "custom-shape"):
            eg = el.find(q("draw", "enhanced-geometry"))
            typ = ga(eg, "draw", "type", "") if eg is not None else ""
            if typ and not typ.startswith(("ooxml-non-primitive", "non-primitive")):
                word = "shape '%s'" % typ
    if o.get("pclass") in ("title", "subtitle"):
        word = o["pclass"]
    t = " ".join((o.get("text") or "").split())
    out = word
    if t:
        out += ' "%s"' % (t[:40] + ("..." if len(t) > 40 else ""))
    g = o.get("geom")
    if g:
        out += " (%.1f cm from the left, %.1f cm from the top)" % (g[0] / 360000.0, g[1] / 360000.0)
    return out


def odp_kind(doc: OdpDoc, el):
    tag = local(el.tag)
    if tag == "g":
        return "group", {}
    if tag == "connector":
        return "connector", {}
    if tag in ("line", "measure"):
        return "line", {}
    if el.tag.startswith("{%s}" % NS["dr3d"]):
        return "3d", {}
    if tag == "frame":
        for c in el:
            ct = local(c.tag)
            if c.tag == q("draw", "text-box"):
                return "text", {}
            if c.tag == q("draw", "image"):
                return "image", {"href": ga(c, "xlink", "href", "")}
            if c.tag == q("table", "table"):
                return "table", {"table": c}
            if c.tag == q("draw", "plugin"):
                return "media", {"href": ga(c, "xlink", "href", "")}
            if ct in ("object", "object-ole"):
                href = ga(c, "xlink", "href", "") or ""
                obj = href[2:] if href.startswith("./") else href
                clsid = (ga(c, "draw", "class-id", "") or "").lower()
                kind = "ole"
                if clsid == CLSID_MATH or c.find(q("math", "math")) is not None:
                    kind = "math"
                elif clsid == CLSID_CHART:
                    kind = "chart"
                else:
                    sub = doc.read(obj + "/content.xml") if obj else None
                    if sub:
                        if b"<office:chart" in sub or b"<chart:chart" in sub:
                            kind = "chart"
                        elif re.search(rb"<(?:[A-Za-z_][\w.-]*:)?math[\s>]", sub):
                            kind = "math"
                return kind, {"obj": obj}
        return "frame", {}
    return "shape", {}


PPTX_CLASS = {"text": "sp", "shape": "sp", "line": "sp", "math": "sp", "frame": "sp",
              "connector": "cxn", "image": "pic", "media": "pic", "table": "gf", "chart": "gf",
              "ole": "gf", "group": "grp", "3d": "other"}


def scan_odp(doc: OdpDoc):
    slides = []
    for idx, page in enumerate(doc.pages()):
        elems = []

        def walk(container, depth):
            for el in container:
                tag = local(el.tag)
                if el.tag == q("draw", "a"):          # hyperlink wrapper
                    walk(el, depth)
                    continue
                is_shape = (el.tag.startswith("{%s}" % NS["draw"]) and tag in SHAPE_TAGS) or \
                    el.tag == q("dr3d", "scene")
                if not is_shape:
                    continue
                kind, extra = odp_kind(doc, el)
                rec = {"el": el, "kind": kind, "name": ga(el, "draw", "name", "") or "",
                       "geom": odp_geometry(el) if kind != "group" else None,
                       "mirror": odp_mirror(doc, el),
                       "arrowheads": kind in ("shape", "line", "connector") and any(
                           (doc.shape_prop(el, "draw", "marker-" + sd) or "").strip()
                           for sd in ("start", "end")),
                       "pclass": ga(el, "presentation", "class"),
                       "placeholder": ga(el, "presentation", "placeholder") == "true",
                       "depth": depth, **extra}
                if kind == "table":
                    rec["cells"] = odp_table_cells(extra["table"])
                    rec["text"] = ""
                elif kind in ("text", "shape", "line", "connector", "frame"):
                    rec["text"] = odf_text(el.find(q("draw", "text-box")) if kind == "text" else el)
                else:
                    rec["text"] = ""
                if rec["placeholder"]:
                    rec["text"] = ""          # empty placeholder shows only a prompt
                elems.append(rec)
                if kind == "group":
                    walk(el, depth + 1)
        walk(page, 0)
        notes_el = page.find(q("presentation", "notes"))
        notes = ""
        if notes_el is not None:
            for fr in notes_el.iter(q("draw", "frame")):
                if ga(fr, "presentation", "class") == "notes":
                    tb = fr.find(q("draw", "text-box"))
                    if tb is not None:
                        notes = odf_text(tb)
        effects = 0
        for par in page.iter(q("anim", "par")):
            if ga(par, "presentation", "node-type") in ("on-click", "with-previous", "after-previous") \
                    and ga(par, "presentation", "preset-class") not in (None, "media-call"):
                effects += 1
        trans = doc.page_prop(page, "smil", "type") or doc.page_prop(page, "presentation", "transition-style")
        hidden = doc.page_prop(page, "presentation", "visibility") == "hidden" or \
            doc.page_prop(page, "presentation", "display") == "false"
        slides.append({"index": idx, "name": ga(page, "draw", "name", ""), "elems": elems, "notes": notes,
                       "page": page,
                       "effects": effects, "transition": bool(trans and trans not in ("none",)),
                       "hidden": hidden})
    return slides


def odp_table_cells(tbl):
    cells = []
    for row in tbl.iter(q("table", "table-row")):
        for c in row:
            if c.tag == q("table", "table-cell"):
                cells.append(norm_text(odf_text(c)))
            elif c.tag == q("table", "covered-table-cell"):
                cells.append("")
    return cells


def odp_chart_values(doc: OdpDoc, obj: str):
    data = doc.read(obj + "/content.xml") if obj else None
    if not data:
        return None
    root = ET.fromstring(data)
    vals = []
    for cell in root.iter(q("table", "table-cell")):
        if ga(cell, "office", "value-type") in ("float", "percentage", "currency"):
            try:
                vals.append(float(ga(cell, "office", "value")))
            except (TypeError, ValueError):
                pass
    return vals


def odp_math_scale(doc: OdpDoc, obj: str, geom) -> float:
    """How much Impress scales the formula to fill its frame (1.0 = natural size)."""
    data = doc.read(obj + "/settings.xml") if obj else None
    if not data or not geom:
        return 1.0
    w = re.search(rb'config:name="ViewAreaWidth"[^>]*>\s*(\d+)\s*<', data)
    h = re.search(rb'config:name="ViewAreaHeight"[^>]*>\s*(\d+)\s*<', data)
    if not w or not h or int(w.group(1)) <= 0 or int(h.group(1)) <= 0:
        return 1.0
    sw = geom[2] / (int(w.group(1)) * 360.0)
    sh = geom[3] / (int(h.group(1)) * 360.0)
    sc = min(sw, sh)
    return sc if 0.05 < sc < 50 else 1.0


def odp_math_base_size(doc: OdpDoc, obj: str) -> float:
    data = doc.read(obj + "/settings.xml") if obj else None
    if data:
        m = re.search(rb'config:name="BaseFontHeight"[^>]*>\s*([\d.]+)\s*<', data)
        if m:
            try:
                v = float(m.group(1))
                if 4 <= v <= 200:
                    return v
            except ValueError:
                pass
    return 12.0


def odp_embedded_fonts(doc: OdpDoc):
    """family -> list of font file bytes embedded in the ODP (File > Properties > Font)."""
    out = {}
    for root in (doc.styles, doc.content):
        if root is None:
            continue
        for ff in root.iter(q("style", "font-face")):
            fam = (ga(ff, "svg", "font-family") or ga(ff, "style", "name") or "").strip("'\" ")
            for uri in ff.iter(q("svg", "font-face-uri")):
                data = doc.read(ga(uri, "xlink", "href", "") or "")
                if data:
                    out.setdefault(fam.lower(), []).append(data)
    return out


# --------------------------------------------------------------------------- #
#  PPTX package
# --------------------------------------------------------------------------- #
class Package:
    """A zip package held in memory; parts are edited as text and written back."""

    def __init__(self, path: str):
        with zipfile.ZipFile(path) as z:
            self.order = [i.filename for i in z.infolist()]
            self.parts = {n: z.read(n) for n in self.order}

    def text(self, name: str) -> str:
        return self.parts[name].decode("utf-8")

    def set_text(self, name: str, s: str):
        self.parts[name] = s.encode("utf-8")

    def add(self, name: str, data: bytes):
        if name not in self.parts:
            self.order.append(name)
        self.parts[name] = data

    def unique_name(self, pattern: str) -> str:
        i = 1
        while pattern % i in self.parts:
            i += 1
        return pattern % i

    def rels_name(self, part: str) -> str:
        d, b = os.path.split(part)
        return (d + "/" if d else "") + "_rels/" + b + ".rels"

    def rels(self, part: str):
        """list of (id, type, target, mode)"""
        rn = self.rels_name(part)
        if rn not in self.parts:
            return []
        root = ET.fromstring(self.parts[rn])
        return [(r.get("Id"), r.get("Type"), r.get("Target"), r.get("TargetMode"))
                for r in root.findall(q("pr", "Relationship"))]

    def resolve(self, part: str, target: str) -> str:
        if target.startswith("/"):
            return target.lstrip("/")
        base = os.path.dirname(part)
        return os.path.normpath(os.path.join(base, target)).replace("\\", "/")

    def add_rel(self, part: str, rtype: str, target: str, mode: str | None = None) -> str:
        rn = self.rels_name(part)
        if rn not in self.parts:
            self.add(rn, b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                         b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                         b'</Relationships>')
        s = self.text(rn)
        used = set(re.findall(r'Id="([^"]+)"', s))
        n = 1
        while "rId%d" % n in used:
            n += 1
        rid = "rId%d" % n
        rel = '<Relationship Id="%s" Type="%s" Target="%s"%s/>' % (
            rid, rtype, xml_escape(target, {'"': "&quot;"}),
            ' TargetMode="%s"' % mode if mode else "")
        s = s.replace("</Relationships>", rel + "</Relationships>", 1)
        self.set_text(rn, s)
        return rid

    def ensure_default_ct(self, ext: str, ctype: str):
        s = self.text("[Content_Types].xml")
        if re.search(r'<Default[^>]*Extension="%s"' % re.escape(ext), s, re.I):
            return
        s = re.sub(r"(<Types[^>]*>)", r'\1<Default Extension="%s" ContentType="%s"/>' % (ext, ctype), s, count=1)
        self.set_text("[Content_Types].xml", s)

    def save(self, path: str):
        tmp = path + ".part"
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            order = ["[Content_Types].xml"] + [n for n in self.order if n != "[Content_Types].xml"]
            for n in order:
                z.writestr(zipfile.ZipInfo(n, date_time=time.localtime()[:6]), self.parts[n],
                           compress_type=zipfile.ZIP_DEFLATED)
        os.replace(tmp, path)

    # ---- structure ------------------------------------------------------
    def slide_parts(self):
        pres = "ppt/presentation.xml"
        root = ET.fromstring(self.parts[pres])
        rels = {rid: self.resolve(pres, t) for rid, _, t, _ in self.rels(pres)}
        lst = root.find(q("p", "sldIdLst"))
        out = []
        if lst is not None:
            for sid in lst.findall(q("p", "sldId")):
                rid = sid.get(q("r", "id"))
                if rid in rels:
                    out.append(rels[rid])
        return out

    def related(self, part: str, rtype_suffix: str):
        return [self.resolve(part, t) for _, typ, t, mode in self.rels(part)
                if typ and typ.endswith(rtype_suffix) and mode != "External"]


# --- PPTX element scan -------------------------------------------------------
def pptx_text(container) -> str:
    """Text of a txBody (paragraphs joined with newlines); fields become <F>."""
    paras = []
    for p in container.iter(q("a", "p")):
        out = []
        for c in p:
            if c.tag == q("a", "r"):
                tt = c.find(q("a", "t"))
                out.append(tt.text or "" if tt is not None else "")
            elif c.tag == q("a", "fld"):
                out.append("<F>")
            elif c.tag == q("a", "br"):
                out.append("\n")
        paras.append("".join(out))
    return "\n".join(paras)


def _xfrm_flips(el, tag):
    """(flipH, flipV) of shape element el."""
    if tag == "graphicFrame":
        x = el.find(q("p", "xfrm"))
    else:
        sp = el.find(q("p", "grpSpPr" if tag == "grpSp" else "spPr"))
        x = sp.find(q("a", "xfrm")) if sp is not None else None
    if x is None:
        return (False, False)
    return (x.get("flipH") in ("1", "true"), x.get("flipV") in ("1", "true"))


def _xfrm(el, tag):
    """(off, ext, rot, chOff, chExt) of shape element el."""
    if tag == "graphicFrame":
        x = el.find(q("p", "xfrm"))
    elif tag == "grpSp":
        gp = el.find(q("p", "grpSpPr"))
        x = gp.find(q("a", "xfrm")) if gp is not None else None
    else:
        sp = el.find(q("p", "spPr"))
        x = sp.find(q("a", "xfrm")) if sp is not None else None
    if x is None:
        return None
    off, ext = x.find(q("a", "off")), x.find(q("a", "ext"))
    if off is None or ext is None:
        return None
    cho, che = x.find(q("a", "chOff")), x.find(q("a", "chExt"))
    f = lambda e, k: float(e.get(k, "0"))
    return ((f(off, "x"), f(off, "y")), (f(ext, "cx"), f(ext, "cy")),
            float(x.get("rot", "0")) / 60000.0,
            (f(cho, "x"), f(cho, "y")) if cho is not None else None,
            (f(che, "cx"), f(che, "cy")) if che is not None else None)


def scan_pptx_slide(pkg: Package, part: str):
    root = ET.fromstring(pkg.parts[part])
    elems = []
    csld = root.find(q("p", "cSld"))
    tree = csld.find(q("p", "spTree")) if csld is not None else None
    ph_geom = placeholder_geometry(pkg, part)

    def walk(container, tf, depth, turned=False):
        for child in container:
            el = child
            if local(el.tag) == "AlternateContent":
                ch = el.find(q("mc", "Choice"))
                if ch is None or len(ch) == 0:
                    ch = el.find(q("mc", "Fallback"))
                if ch is None or len(ch) == 0:
                    continue
                el = ch[0]
            tag = local(el.tag)
            if tag not in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
                continue
            nv = el.find(q("p", {"sp": "nvSpPr", "pic": "nvPicPr", "graphicFrame": "nvGraphicFramePr",
                                 "cxnSp": "nvCxnSpPr", "grpSp": "nvGrpSpPr"}[tag]))
            c = nv.find(q("p", "cNvPr")) if nv is not None else None
            nvpr = nv.find(q("p", "nvPr")) if nv is not None else None
            ph = nvpr.find(q("p", "ph")) if nvpr is not None else None
            rec = {"tag": tag, "id": int(c.get("id", "0")) if c is not None else 0,
                   "name": c.get("name", "") if c is not None else "", "part": part,
                   "depth": depth, "el": el, "ph": ph is not None, "text": "", "math": False,
                   "phtype": ph.get("type") if ph is not None else None,
                   "flip": _xfrm_flips(el, tag), "turned_group": turned}
            xf = _xfrm(el, tag)
            if xf is None and ph is not None:
                xf = ph_geom.get((ph.get("type", "obj"), ph.get("idx", "")))
                xf = xf or ph_geom.get((ph.get("type", "obj"), None))
            if xf:
                (ox, oy), (cx, cy), rot, cho, che = xf
                sx, sy, tx, ty = tf
                rec["geom"] = (ox * sx + tx, oy * sy + ty, cx * sx, cy * sy, rot % 360.0)
            else:
                rec["geom"] = None
            if tag == "sp":
                rec["cls"] = "sp"
                tb = el.find(q("p", "txBody"))
                if tb is not None:
                    rec["text"] = pptx_text(tb)
                    rec["math"] = tb.find(".//" + q("a14", "m")) is not None
            elif tag == "pic":
                rec["cls"] = "pic"
                nvp = el.find(q("p", "nvPicPr"))
                rec["media"] = nvp is not None and (nvp.find(".//" + q("a", "videoFile")) is not None or
                                                    nvp.find(".//" + q("a", "audioFile")) is not None)
            elif tag == "cxnSp":
                rec["cls"] = "cxn"
            elif tag == "grpSp":
                rec["cls"] = "grp"
            else:
                rec["cls"] = "gf"
                gd = el.find(".//" + q("a", "graphicData"))
                uri = gd.get("uri", "") if gd is not None else ""
                rec["gf"] = "table" if uri.endswith("/table") else "chart" if uri.endswith("/chart") else "ole"
                if rec["gf"] == "table":
                    cells = []
                    for tr in el.iter(q("a", "tr")):
                        for tc in tr.findall(q("a", "tc")):
                            tb = tc.find(q("a", "txBody"))
                            cells.append(norm_text(pptx_text(tb)) if tb is not None else "")
                    rec["cells"] = cells
                if rec["gf"] == "chart":
                    ch = gd.find(q("c", "chart")) if gd is not None else None
                    rec["chart_rid"] = ch.get(q("r", "id")) if ch is not None else None
            elems.append(rec)
            if tag == "grpSp" and xf:
                (ox, oy), (cx, cy), _, cho, che = xf
                cho = cho or (ox, oy)
                che = che or (cx, cy)
                ksx = cx / che[0] if che[0] else 1.0
                ksy = cy / che[1] if che[1] else 1.0
                sx, sy, tx, ty = tf
                ntf = (sx * ksx, sy * ksy, sx * (ox - cho[0] * ksx) + tx, sy * (oy - cho[1] * ksy) + ty)
                walk(el, ntf, depth + 1, turned or bool(xf[2] % 360.0) or any(rec["flip"]))
            elif tag == "grpSp":
                walk(el, tf, depth + 1, turned)

    if tree is not None:
        walk(tree, (1.0, 1.0, 0.0, 0.0), 0)
    return root, elems


def placeholder_geometry(pkg: Package, slide_part: str):
    out = {}
    chain = []
    lay = pkg.related(slide_part, "/slideLayout")
    if lay:
        chain.append(lay[0])
        mas = pkg.related(lay[0], "/slideMaster")
        if mas:
            chain.append(mas[0])
    for part in reversed(chain):             # master first, layout overrides
        try:
            root = ET.fromstring(pkg.parts[part])
        except Exception:
            continue
        for sp in root.iter(q("p", "sp")):
            ph = sp.find(".//" + q("p", "ph"))
            xf = _xfrm(sp, "sp")
            if ph is not None and xf:
                out[(ph.get("type", "obj"), ph.get("idx", ""))] = xf
                out[(ph.get("type", "obj"), None)] = xf
    return out


def scan_pptx(pkg: Package):
    slides = []
    for part in pkg.slide_parts():
        root, elems = scan_pptx_slide(pkg, part)
        notes = ""
        for np_ in pkg.related(part, "/notesSlide"):
            nroot = ET.fromstring(pkg.parts[np_])
            for sp in nroot.iter(q("p", "sp")):
                ph = sp.find(".//" + q("p", "ph"))
                if ph is not None and ph.get("type") == "body":
                    tb = sp.find(q("p", "txBody"))
                    if tb is not None:
                        notes = pptx_text(tb)
        effects = sum(1 for c in root.iter(q("p", "cTn")) if c.get("presetClass") and
                      c.get("presetClass") != "mediacall")
        tr = root.find(q("p", "transition"))
        if tr is None:
            for ac in root.findall(q("mc", "AlternateContent")):
                if ac.find(".//" + q("p", "transition")) is not None:
                    tr = ac
        slides.append({"part": part, "elems": elems, "notes": notes, "effects": effects,
                       "transition": tr is not None, "hidden": root.get("show") in ("0", "false")})
    return slides


def pair_elements(odp_elems, pptx_elems):
    # footer / date / slide-number / header placeholders only ever pair with each other, wherever they
    # stand in the drawing order (they come from the master in Impress)
    a = ["ftr" if e.get("pclass") in ("footer", "date-time", "page-number", "header")
         else PPTX_CLASS.get(e["kind"], "other") for e in odp_elems]
    # a connector the repairs redrew as a line shape (fix_connectors) still stands for the ODP connector
    b = ["ftr" if e.get("phtype") in ("dt", "ftr", "sldNum", "hdr") else
         "cxn" if e.get("cxn_drawn") else e["cls"] for e in pptx_elems]
    pairs = []
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal" or (op == "replace" and i2 - i1 == j2 - j1):
            for k in range(i2 - i1):
                pairs.append((odp_elems[i1 + k], pptx_elems[j1 + k]))
    # Second chance: pair leftovers by identical non-empty name
    used_o = {id(o) for o, _ in pairs}
    used_p = {id(p) for _, p in pairs}
    by_name = {}
    for p in pptx_elems:
        if id(p) not in used_p and p["name"]:
            by_name.setdefault(p["name"], []).append(p)
    for o in odp_elems:
        if id(o) in used_o or not o["name"]:
            continue
        lst = by_name.get(o["name"])
        if lst:
            pairs.append((o, lst.pop(0)))
    return pairs


# --------------------------------------------------------------------------- #
#  Text surgery helpers for the PPTX XML
# --------------------------------------------------------------------------- #
def shape_span(xml: str, shape_id: int, tag: str):
    """(start, end) of the <p:TAG> element whose cNvPr has this id, or None."""
    ms = list(re.finditer(r'<p:cNvPr\s+id="%d"[\s/>]' % shape_id, xml))
    if len(ms) != 1:
        return None
    pos = ms[0].start()
    starts = [xml.rfind("<p:%s>" % tag, 0, pos), xml.rfind("<p:%s " % tag, 0, pos)]
    start = max(starts)
    if start < 0:
        return None
    end = xml.find("</p:%s>" % tag, pos)
    if end < 0:
        return None
    return start, end + len("</p:%s>" % tag)


# --------------------------------------------------------------------------- #
#  Fonts
# --------------------------------------------------------------------------- #
class FontFile:
    def __init__(self, data: bytes, source: str, index: int = 0):
        self.data, self.source = data, source
        self.ok = False
        self.reason = ""
        self.collection = False
        try:
            self._parse(index)
            self.ok = True
        except Exception as ex:          # noqa
            self.reason = "unreadable font file (%s)" % ex

    def _parse(self, index=0):
        d = self.data
        tag = d[:4]
        if tag in (b"wOFF", b"wOF2"):
            raise ValueError("web font")
        base = 0
        if tag == b"ttcf":               # collection: readable for metrics, not embeddable as is
            self.collection = True
            nfonts = struct.unpack(">I", d[8:12])[0]
            if index >= nfonts:
                raise ValueError("bad collection index")
            base = struct.unpack(">I", d[12 + 4 * index:16 + 4 * index])[0]
            tag = d[base:base + 4]
        self.cff = tag == b"OTTO"
        num = struct.unpack(">H", d[base + 4:base + 6])[0]
        self.tables = {}
        for i in range(num):
            t, _, off, ln = struct.unpack(">4sIII", d[base + 12 + 16 * i: base + 28 + 16 * i])
            self.tables[t.decode("latin-1")] = (off, ln)
        for need in ("name", "OS/2", "head"):
            if need not in self.tables:
                raise ValueError("no %s table" % need)
        self.variable = "fvar" in self.tables
        o, ln = self.tables["OS/2"]
        self.os2 = d[o:o + ln]
        self.fstype = struct.unpack(">H", self.os2[8:10])[0]
        self.weight = struct.unpack(">H", self.os2[4:6])[0]
        self.fsselection = struct.unpack(">H", self.os2[62:64])[0]
        self.italic = bool(self.fsselection & 1)
        self.bold = bool(self.fsselection & 0x20)
        o, ln = self.tables["head"]
        self.csa = struct.unpack(">I", d[o + 8:o + 12])[0]
        self.names = self._names()
        self.family = self.names.get(1, "")
        self.subfamily = self.names.get(2, "")
        self.upm = struct.unpack(">H", d[o + 18:o + 20])[0] or 1000

    def vertical_metrics(self):
        """(ascent, descent) per em, chosen the way LibreOffice's VCL does it."""
        d = self.data
        asc = desc = 0.0
        if "hhea" in self.tables:
            o, _ = self.tables["hhea"]
            a, de = struct.unpack(">hh", d[o + 4:o + 8])
            if a >= 0 and de <= 0:
                asc, desc = a, -de
        os2 = self.os2
        if len(os2) >= 78:
            ta, td = struct.unpack(">hh", os2[68:72])
            wa, wd = struct.unpack(">HH", os2[74:78])
            if asc == 0 and desc == 0:
                asc, desc = wa, wd
            if self.fsselection & 0x80 and ta >= 0 and td <= 0 and (ta or td):
                asc, desc = ta, -td
        if asc + desc <= 0:
            return None
        return asc / self.upm, desc / self.upm

    def _names(self):
        d = self.data
        o, _ = self.tables["name"]
        _, count, stroff = struct.unpack(">HHH", d[o:o + 6])
        best = {}
        for i in range(count):
            pid, eid, lid, nid, ln, noff = struct.unpack(">HHHHHH", d[o + 6 + 12 * i:o + 18 + 12 * i])
            raw = d[o + stroff + noff:o + stroff + noff + ln]
            if pid == 3 and eid in (0, 1, 10):
                s, pr = raw.decode("utf-16-be", "replace"), (0 if lid == 0x409 else 1)
            elif pid == 0:
                s, pr = raw.decode("utf-16-be", "replace"), 2
            elif pid == 1 and eid == 0:
                s, pr = raw.decode("mac_roman", "replace"), 3
            else:
                continue
            if nid not in best or pr < best[nid][0]:
                best[nid] = (pr, s)
        return {k: v[1] for k, v in best.items()}

    def embeddable(self):
        if self.fstype & 0x0200:
            return False, "the font's licence allows bitmap embedding only"
        if self.fstype & 0x0002:
            return False, "the font's licence forbids embedding (restricted)"
        if self.fstype & 0x0004 and not self.fstype & 0x0008:
            return False, "the font's licence allows read-only embedding (PowerPoint would lock editing)"
        return True, ""

    def slot(self):
        return {(False, False): "regular", (True, False): "bold", (False, True): "italic",
                (True, True): "boldItalic"}[(self.bold, self.italic)]


class _CubicToQuadPen:
    """Cubic -> quadratic curves for fontTools versions without cu2qu (Ubuntu 20.04 ships 4.5):
    every cubic is cut into n pieces, each replaced by the quadratic through the midpoint of its
    control points; n is chosen so the error stays below max_err font units."""

    def __init__(self, other, max_err=1.0):
        self.o, self.max_err, self.cur = other, max_err, None

    def moveTo(self, pt):
        self.cur = pt
        self.o.moveTo(pt)

    def lineTo(self, pt):
        self.cur = pt
        self.o.lineTo(pt)

    def qCurveTo(self, *pts):
        self.cur = pts[-1]
        self.o.qCurveTo(*pts)

    def curveTo(self, *pts):
        if len(pts) != 3:                       # several cubics in one call: split into single ones
            on = pts[-1]
            offs = pts[:-1]
            if len(offs) % 2:
                self.o.lineTo(on)
                self.cur = on
                return
            for i in range(0, len(offs) - 2, 2):
                mid = ((offs[i + 1][0] + offs[i + 2][0]) / 2.0, (offs[i + 1][1] + offs[i + 2][1]) / 2.0)
                self.curveTo(offs[i], offs[i + 1], mid)
            self.curveTo(offs[-2], offs[-1], on)
            return
        p0, (p1, p2, p3) = self.cur, pts
        d = math.hypot(p3[0] - 3 * p2[0] + 3 * p1[0] - p0[0], p3[1] - 3 * p2[1] + 3 * p1[1] - p0[1])
        n = max(1, min(64, int(math.ceil((d * math.sqrt(3) / 36.0 / self.max_err) ** (1 / 3.0)))))

        def at(t):
            mt = 1 - t
            return tuple(mt ** 3 * a + 3 * mt * mt * t * b + 3 * mt * t * t * c + t ** 3 * e
                         for a, b, c, e in zip(p0, p1, p2, p3))

        def deriv(t):
            mt = 1 - t
            return tuple(3 * (mt * mt * (b - a) + 2 * mt * t * (c - b) + t * t * (e - c))
                         for a, b, c, e in zip(p0, p1, p2, p3))
        for i in range(n):
            t0, t1 = i / float(n), (i + 1) / float(n)
            a, b = at(t0), at(t1)
            da, db = deriv(t0), deriv(t1)
            h = (t1 - t0) / 3.0                  # control points of this cubic piece
            c1 = (a[0] + da[0] * h, a[1] + da[1] * h)
            c2 = (b[0] - db[0] * h, b[1] - db[1] * h)
            qc = ((3 * (c1[0] + c2[0]) - a[0] - b[0]) / 4.0, (3 * (c1[1] + c2[1]) - a[1] - b[1]) / 4.0)
            self.o.qCurveTo(qc, b)
        self.cur = p3

    def closePath(self):
        self.o.closePath()

    def endPath(self):
        self.o.endPath()

    def addComponent(self, name, tf):
        self.o.addComponent(name, tf)


def cff_to_truetype(data: bytes) -> bytes:
    """Convert a CFF-flavoured OpenType font to TrueType outlines (needs fonttools)."""
    from fontTools.ttLib import TTFont, newTable          # noqa
    from fontTools.pens.ttGlyphPen import TTGlyphPen       # noqa
    try:
        from fontTools.pens.cu2quPen import Cu2QuPen       # noqa
    except ImportError:                                    # old fontTools: own converter, same direction
        from fontTools.pens.reverseContourPen import ReverseContourPen  # noqa

        def Cu2QuPen(pen, max_err=1.0, reverse_direction=True):
            return _CubicToQuadPen(ReverseContourPen(pen) if reverse_direction else pen, max_err)
    font = TTFont(io.BytesIO(data))
    order = font.getGlyphOrder()
    gs = font.getGlyphSet()
    glyf = newTable("glyf")
    glyf.glyphOrder = order
    glyf.glyphs = {}
    for name in order:
        pen = TTGlyphPen(gs)
        gs[name].draw(Cu2QuPen(pen, max_err=1.0, reverse_direction=True))
        glyf.glyphs[name] = pen.glyph()
    font["loca"] = newTable("loca")
    font["glyf"] = glyf
    font["head"].glyphDataFormat = 0
    maxp = newTable("maxp")
    maxp.tableVersion = 0x00010000
    for k in ("maxZones",):
        setattr(maxp, k, 1)
    for k in ("maxTwilightPoints", "maxStorage", "maxFunctionDefs", "maxInstructionDefs",
              "maxStackElements", "maxSizeOfInstructions"):
        setattr(maxp, k, 0)
    maxp.maxComponentElements = max((len(getattr(g, "components", []) or []) for g in glyf.glyphs.values()),
                                    default=0)
    font["maxp"] = maxp
    post = font["post"]
    post.formatType = 2.0
    post.extraNames = []
    post.mapping = {}
    post.glyphOrder = order
    for t in ("CFF ", "CFF2", "VORG"):
        if t in font:
            del font[t]
    font.sfntVersion = "\x00\x01\x00\x00"
    out = io.BytesIO()
    font.save(out)
    return out.getvalue()


def ttf_to_eot(ttf: bytes) -> bytes:
    """Wrap a TrueType font in an uncompressed EOT container (what PowerPoint calls .fntdata)."""
    ff = FontFile(ttf, "")
    if not ff.ok:
        raise ValueError(ff.reason)
    os2 = ff.os2
    panose = os2[32:42]
    ur = struct.unpack(">4I", os2[42:58])
    cp = struct.unpack(">2I", os2[78:86]) if len(os2) >= 86 else (0, 0)
    names = b""
    for nid in (1, 2, 5, 4):            # family, style, version, full name
        b = ff.names.get(nid, "").encode("utf-16-le")
        names += struct.pack("<H", len(b)) + b + struct.pack("<H", 0)
    names += struct.pack("<H", 0)       # RootStringSize
    head_len = 82
    total = head_len + len(names) + len(ttf)
    header = struct.pack("<IIII", total, len(ttf), 0x00020001, 0) + panose + \
        struct.pack("<BBIHH", 1, 1 if ff.italic else 0, ff.weight, ff.fstype, 0x504C) + \
        struct.pack("<4I", *ur) + struct.pack("<2I", *cp) + struct.pack("<I", ff.csa) + \
        b"\x00" * 16 + struct.pack("<H", 0)
    assert len(header) == head_len
    return header + names + ttf


class FontLocator:
    def __init__(self):
        self.have_fc = shutil.which("fc-list") is not None
        self._list = None
        self._match = {}
        self._parsed = {}

    def _fc_list(self):
        if self._list is None:
            self._list = []
            if self.have_fc:
                try:
                    r = run(["fc-list", "-f", "%{file}\t%{index}\t%{family}\n"], timeout=120)
                    for line in r.stdout.decode("utf-8", "replace").splitlines():
                        parts = line.split("\t")
                        if len(parts) == 3:
                            fams = [f.strip().lower() for f in parts[2].split(",")]
                            self._list.append((parts[0], parts[1], fams))
                except Exception:
                    pass
        return self._list

    def installed(self, family: str) -> bool:
        f = family.lower()
        return any(f in fams for _, _, fams in self._fc_list())

    def rendered_as(self, family: str) -> str:
        """Which family fontconfig hands to LibreOffice for this name."""
        if family not in self._match:
            res = ""
            if self.have_fc:
                try:
                    r = run(["fc-match", "-f", "%{family[0]}", family], timeout=60)
                    res = r.stdout.decode("utf-8", "replace").strip()
                except Exception:
                    pass
            self._match[family] = res
        return self._match[family]

    def metrics(self, family: str):
        """Vertical metrics of the font file LibreOffice uses for this family name, or None."""
        key = family.lower()
        if not hasattr(self, "_metrics"):
            self._metrics = {}
        if key in self._metrics:
            return self._metrics[key]
        res = None
        if self.have_fc:
            try:
                r = run(["fc-match", "-f", "%{file}\t%{index}", family + ":style=Regular"], timeout=60)
                path, _, idx = r.stdout.decode("utf-8", "replace").partition("\t")
                if path and os.path.isfile(path):
                    with open(path, "rb") as fh:
                        ff = FontFile(fh.read(), path, int(idx or 0))
                    if ff.ok:
                        res = ff.vertical_metrics()
            except Exception:
                res = None
        self._metrics[key] = res
        return res

    def files_for(self, family: str, extra: list | None = None):
        """slot -> FontFile for the Windows-style (nameID 1) family."""
        f = family.lower()
        cands = []
        for path, index, fams in self._fc_list():
            if f in fams and index in ("0", ""):
                if path not in self._parsed:
                    try:
                        with open(path, "rb") as fh:
                            self._parsed[path] = FontFile(fh.read(), path)
                    except OSError:
                        continue
                cands.append(self._parsed[path])
        for i, data in enumerate(extra or []):
            cands.append(FontFile(data, "embedded in the ODP"))
        slots = {}
        problems = []
        for ff in cands:
            if not ff.ok:
                problems.append(ff.reason)
                continue
            if ff.family.lower() != f:
                continue
            if ff.collection:
                problems.append("it is stored in a font collection (.ttc), which cannot be embedded")
                continue
            s = ff.slot()
            cur = slots.get(s)
            if cur is None or (cur.cff and not ff.cff):
                slots[s] = ff
        return slots, problems


def collect_typefaces(pkg: Package):
    """typeface -> set of part names where it's used for Latin text / symbols / bullets."""
    used = {}
    pat = re.compile(r'<a:(?:latin|sym|buFont)\s+[^>]*?typeface="([^"]*)"')
    for name in pkg.order:
        if not name.endswith(".xml") or not name.startswith("ppt/"):
            continue
        if name.startswith(("ppt/notesSlides/", "ppt/notesMasters/", "ppt/handoutMasters/")):
            continue
        for m in pat.finditer(pkg.parts[name].decode("utf-8", "replace")):
            tf = m.group(1)
            if tf and not tf.startswith("+"):
                used.setdefault(tf, set()).add(name)
    return used


def fix_fonts(pkg: Package, doc: OdpDoc, rep: Report, embed: bool, loc: FontLocator):
    used = collect_typefaces(pkg)
    # 1) metric twins -> Windows names (identical character widths, so identical line breaks)
    renamed = {}
    for tf in list(used):
        twin = METRIC_TWINS.get(tf.lower())
        if twin:
            renamed[tf] = twin
    if renamed:
        pat = re.compile(r'(typeface=")(%s)(")' % "|".join(re.escape(t) for t in renamed))
        for name in pkg.order:
            if name.startswith("ppt/") and name.endswith(".xml"):
                s = pkg.parts[name].decode("utf-8", "replace")
                s2 = pat.sub(lambda m: m.group(1) + renamed[m.group(2)] + m.group(3), s)
                if s2 != s:
                    pkg.set_text(name, s2)
        rep.add("ok", "Fonts", "mapped to metric-identical Windows fonts: " +
                ", ".join("%s -> %s" % kv for kv in sorted(renamed.items())))
        used = collect_typefaces(pkg)

    # 2) what will Windows not have?
    odp_fonts = odp_embedded_fonts(doc)
    to_embed, missing_local, not_embeddable = {}, [], []
    for tf in sorted(used, key=str.lower):
        low = tf.lower()
        if low in SYMBOL_FONTS and low != "opensymbol":
            continue                     # bullet/symbol fonts: glyph mapping, not text layout (OpenSymbol
                                         # only appears where fix_bullet_fonts put Impress's bullets back)
        if low in WINDOWS_FONTS:
            if loc.have_fc and not loc.installed(tf):
                got = loc.rendered_as(tf)
                twin_ok = METRIC_TWINS.get(got.lower(), "").lower() == low
                if not twin_ok:
                    rep.add("warn", "Fonts",
                            '"%s" is not installed here, so LibreOffice drew it with "%s".\n'
                            'PowerPoint will use the real "%s", whose letters have other widths, so line\n'
                            'breaks can differ. Fix: install "%s" on this PC (or switch that text to an\n'
                            'installed font) and convert again.' % (tf, got or "a substitute", tf, tf))
            continue
        if not loc.have_fc and low not in odp_fonts:
            not_embeddable.append((tf, "fontconfig (fc-list) is not available to locate the font"))
            continue
        if loc.have_fc and not loc.installed(tf) and low not in odp_fonts:
            missing_local.append(tf)
            continue
        to_embed[tf] = odp_fonts.get(low, [])
    for tf in missing_local:
        got = loc.rendered_as(tf)
        rep.add("warn", "Fonts",
                '"%s" is not installed on this PC (LibreOffice showed "%s" instead) and is not a\n'
                'Windows font either, so PowerPoint will substitute it too. Install the font and convert\n'
                'again, or change that text to an installed font.' % (tf, got or "a substitute"))

    if not to_embed:
        if not renamed:
            rep.add("ok", "Fonts", "all fonts are standard Windows fonts - nothing to embed")
        return
    if not embed:
        rep.add("warn", "Fonts", "not embedded (--no-font-embedding): " + ", ".join(to_embed) +
                "\nPowerPoint on Windows will substitute these, so line breaks can change.")
        return

    import importlib.util
    have_ft = importlib.util.find_spec("fontTools") is not None

    embedded, total_bytes = [], 0
    pres = "ppt/presentation.xml"
    entries = []
    for tf, extra in to_embed.items():
        slots, problems = loc.files_for(tf, extra)
        if not slots:
            why = problems[0] if problems else "no TrueType/OpenType file with this exact family name was found"
            not_embeddable.append((tf, why))
            continue
        rids = {}
        notes = []
        for slot in ("regular", "bold", "italic", "boldItalic"):
            ff = slots.get(slot)
            if ff is None:
                continue
            ok, why = ff.embeddable()
            if not ok:
                notes.append("%s: %s" % (slot, why))
                continue
            data = ff.data
            if ff.cff:
                if not have_ft:
                    notes.append("%s: .otf (CFF) font - install python3-fonttools ('sudo apt install "
                                 "python3-fonttools') to embed it" % slot)
                    continue
                try:
                    data = cff_to_truetype(data)
                except Exception as ex:
                    notes.append("%s: could not convert CFF outlines (%s)" % (slot, ex))
                    continue
            if len(data) > 30 * 1024 * 1024:
                notes.append("%s: font file too large to embed (%d MB)" % (slot, len(data) // 2 ** 20))
                continue
            try:
                eot = ttf_to_eot(data)
            except Exception as ex:
                notes.append("%s: %s" % (slot, ex))
                continue
            part = pkg.unique_name("ppt/fonts/font%d.fntdata")
            pkg.add(part, eot)
            total_bytes += len(eot)
            rids[slot] = pkg.add_rel(pres, REL_FONT, part[len("ppt/"):])
            if ff.variable:
                notes.append("%s: variable font - PowerPoint shows its default instance" % slot)
        if rids:
            entries.append((tf, rids))
            embedded.append("%s (%s)" % (tf, ", ".join(rids)))
        grouped = {}
        for n in notes:
            slot, _, why = n.partition(": ")
            grouped.setdefault(why, []).append(slot)
        for why, slots_ in grouped.items():
            if not rids:
                not_embeddable.append((tf, why))
            else:
                rep.add("warn", "Fonts", '"%s" (%s): %s' % (tf, ", ".join(slots_), why))

    if entries:
        pkg.ensure_default_ct("fntdata", CT_FONTDATA)
        s = pkg.text(pres)
        xml = "".join(
            '<p:embeddedFont><p:font typeface="%s"/>%s</p:embeddedFont>' % (
                xml_escape(tf, {'"': "&quot;"}),
                "".join('<p:%s r:id="%s"/>' % (slot, rid) for slot, rid in rids.items()))
            for tf, rids in entries)
        if "<p:embeddedFontLst>" in s:
            s = s.replace("</p:embeddedFontLst>", xml + "</p:embeddedFontLst>", 1)
        else:
            # schema order: ... sldSz, notesSz, smartTags, embeddedFontLst, custShowLst, ...
            m = None
            for pattern in (r"<p:smartTags\b[^>]*/>", r"</p:smartTags>", r"<p:notesSz\b[^>]*/>",
                            r"<p:sldSz\b[^>]*/>"):
                m = re.search(pattern, s)
                if m:
                    break
            if not m:
                raise RuntimeError("presentation.xml has no notesSz/sldSz element")
            s = s[:m.end()] + "<p:embeddedFontLst>" + xml + "</p:embeddedFontLst>" + s[m.end():]
        if "embedTrueTypeFonts=" not in s:
            s = re.sub(r"<p:presentation\b", '<p:presentation embedTrueTypeFonts="1"', s, count=1)
        pkg.set_text(pres, s)
        rep.add("ok", "Fonts", "embedded so Windows shows them exactly: %s  (+%.1f MB)" %
                ("; ".join(embedded), total_bytes / 2 ** 20))
    for tf, why in not_embeddable:
        rep.add("warn", "Fonts", '"%s" could not be embedded: %s.\nPowerPoint will substitute it; '
                'line breaks in that text can change.' % (tf, why))


# --------------------------------------------------------------------------- #
#  Text layout: the core of the "alignment" problem
# --------------------------------------------------------------------------- #
# Impress (ODP) spaces lines by each font's own ascent+descent and, between two
# paragraphs, uses the LARGER of "space below" and "space above".
_SPC_ATTR = re.compile(r'(<a:(?:rPr|defRPr|endParaRPr)\b[^>]*?\sspc=")(-?\d+)(")')


def fix_letter_spacing(pkg: Package, doc: OdpDoc, rep: Report):
    """LibreOffice up to 24.x converts letter spacing k (1/100 mm) to PPTX as (k*720 - 360) / 254 with
    integer division: 'no spacing' becomes spc="-1" (-0.01 pt after every letter) and 0.2 cm becomes
    5.65 pt instead of 5.67 pt. LibreOffice reads its own values back almost unchanged, PowerPoint does
    not: it adds the spacing after every character, so the error grows along a line. The values are
    written as Impress has them (26.x writes them correctly; nothing changes then)."""
    used, exact = set(), {}
    for root in (doc.content, doc.styles):
        if root is None:
            continue
        for el in root.iter(q("style", "text-properties")):
            v = ga(el, "fo", "letter-spacing")
            e = length_emu(v) if v and v != "normal" else None
            if e is None:
                continue
            k = int(round(e / 360.0))                    # LibreOffice keeps 1/100 mm
            ex = int(round(k * 720 / 254.0))
            num = k * 720 - 360
            old = num // 254 if num >= 0 else -((-num) // 254)   # C++ division truncates toward zero
            used.add(ex)
            if old != ex:
                exact[old] = ex
    for k in list(exact):                   # never "correct" a value that is exact for another spacing
        if k in used:
            del exact[k]
    cnt = {"zero": 0, "round": 0}

    def sub(m):
        v = int(m.group(2))
        if v == -1 and -1 not in used:
            cnt["zero"] += 1
            return m.group(1) + "0" + m.group(3)
        if v in exact:
            cnt["round"] += 1
            return m.group(1) + str(exact[v]) + m.group(3)
        return m.group(0)
    for name in list(pkg.order):
        if not (name.startswith("ppt/") and name.endswith(".xml")):
            continue
        xml = pkg.text(name)
        if ' spc="' not in xml:
            continue
        new = _SPC_ATTR.sub(sub, xml)
        if new != xml:
            pkg.set_text(name, new)
    if cnt["zero"] or cnt["round"]:
        parts = []
        if cnt["zero"]:
            parts.append("removed the tiny letter spacing (-0.01 pt) that LibreOffice's export puts on %d "
                         "piece(s) of text that have none in Impress" % cnt["zero"])
        if cnt["round"]:
            parts.append("restored the exact letter spacing of %d piece(s) of text (LibreOffice rounds it)"
                         % cnt["round"])
        rep.add("ok", "Text", "; ".join(parts) + " - PowerPoint adds letter spacing after every letter, "
                "so it now spaces the letters as Impress does")


# PowerPoint (and LibreOffice itself when it opens a PPTX) spaces every line at
# 1.2 x font size, puts the first baseline 1.0 x font size below the top, and ADDS
# "space below" and "space above".  Left alone, every multi-line block grows
# taller in PowerPoint, overflows, and then auto-shrinks or pushes things around.
# We rewrite each paragraph so the PowerPoint model produces the ODP geometry.
PPT_LINE = 1.2
# Impress lays text out on a 600-dpi reference device: a font's ascent and descent are whole
# pixels there, turned back into 1/100 mm one by one; a line is as tall as the larger of that sum
# and the text height (ascent + descent converted in one go).  Measured on 6.4, 7.3, 24.2 and 26.8
# for six fonts at 10-40 pt and 90/100/115 % spacing: exact to 0.01 mm, where the font file's
# ratios alone are off by up to 0.05 mm per line.
IMPRESS_REF_DPI = 600.0


def _half_up(x: float) -> int:
    return int(math.floor(x + 0.5))


def _impress_font_metrics(size_pt: float, asc_ratio: float, desc_ratio: float):
    """(ascent, descent) in pt of a font as Impress's text engine uses them for line heights."""
    hmm = _half_up(size_pt * 2540.0 / 72.0)                  # font height in 1/100 mm
    px = _half_up(hmm * IMPRESS_REF_DPI / 2540.0)            # ... in pixels of the reference device
    if px <= 0:
        return size_pt * asc_ratio, size_pt * desc_ratio
    to_pt, k = 72.0 / 2540.0, 2540.0 / IMPRESS_REF_DPI
    apx, dpx = _half_up(asc_ratio * px), _half_up(desc_ratio * px)
    asc = _half_up(apx * k)
    height = max(asc + _half_up(dpx * k), _half_up((apx + dpx) * k))
    return asc * to_pt, (height - asc) * to_pt

_RPR_RE = re.compile(r"<a:(rPr|endParaRPr)\b([^>]*?)(/>|>(.*?)</a:\1>)", re.S)


def _attr(attrs: str, name: str):
    m = re.search(r'\b%s="([^"]*)"' % name, attrs)
    return m.group(1) if m else None


def _para_runs(p_inner: str):
    """[(size_pt, typeface, escapement)] for the runs of a paragraph (endParaRPr if it has no runs).
    escapement: superscript (>0) / subscript (<0) raise as a fraction of the font size."""
    runs, endp = [], []
    for m in _RPR_RE.finditer(p_inner):
        sz = _attr(m.group(2), "sz")
        base = _attr(m.group(2), "baseline")
        lat = re.search(r'<a:latin\b[^>]*\btypeface="([^"]*)"', m.group(4) or "")
        try:
            esc = max(-1.0, min(1.0, int(base) / 100000.0)) if base else 0.0
        except ValueError:
            esc = 0.0
        item = (float(sz) / 100.0 if sz else None, lat.group(1) if lat else None,
                0.0 if m.group(1) == "endParaRPr" else esc)
        (endp if m.group(1) == "endParaRPr" else runs).append(item)
    return runs or endp


ESC_PROP = 0.58          # size of raised/lowered text (LibreOffice's and PowerPoint's default)


def _line_metrics(runs):
    """(ascent, descent) of a line built from [(size, asc_ratio, desc_ratio, esc)], following
    LibreOffice's text engine: escaped text counts at full size and again shifted at 58 % size."""
    asc = desc = 0.0
    for sz, a, d, esc in runs:
        asc = max(asc, sz * a)
        desc = max(desc, sz * d)
        if esc > 0:
            asc = max(asc, sz * a * ESC_PROP + esc * sz)
        elif esc < 0:
            desc = max(desc, sz * d * ESC_PROP - esc * sz)
    return asc, desc


def _set_child(ppr_inner: str, tag: str, xml: str, order: list) -> str:
    """Replace or insert <a:TAG>...</a:TAG> inside a pPr, respecting the schema order."""
    pat = re.compile(r"<a:%s>.*?</a:%s>|<a:%s/>" % (tag, tag, tag), re.S)
    if pat.search(ppr_inner):
        return pat.sub(xml, ppr_inner, count=1)
    later = order[order.index(tag) + 1:]
    pos = len(ppr_inner)
    for t in later:
        m = re.search(r"<a:%s\b" % t, ppr_inner)
        if m:
            pos = min(pos, m.start())
    return ppr_inner[:pos] + xml + ppr_inner[pos:]


PPR_ORDER = ["lnSpc", "spcBef", "spcAft", "buClrTx", "buClr", "buSzTx", "buSzPct", "buSzPts", "buFontTx",
             "buFont", "buNone", "buAutoNum", "buChar", "buBlip", "tabLst", "defRPr", "extLst"]


def _rewrite_ppr(p_xml: str, changes: dict) -> str:
    """p_xml is '<a:p>...</a:p>'; changes maps tag -> xml."""
    m = re.match(r"<a:p>(\s*)<a:pPr\b([^>]*?)(/>|>(.*?)</a:pPr>)", p_xml, re.S)
    if m:
        inner = m.group(4) or ""
        for tag, xml in changes.items():
            inner = _set_child(inner, tag, xml, PPR_ORDER)
        new_ppr = "<a:pPr%s>%s</a:pPr>" % (m.group(2), inner)
        return "<a:p>" + m.group(1) + new_ppr + p_xml[m.end():]
    inner = ""
    for tag, xml in changes.items():
        inner = _set_child(inner, tag, xml, PPR_ORDER)
    return "<a:p><a:pPr>%s</a:pPr>" % inner + p_xml[len("<a:p>"):]


def _spacing_pts(p_xml: str, tag: str):
    m = re.search(r"<a:pPr\b[^>]*>.*?</a:pPr>", p_xml, re.S)
    if not m:
        return 0.0
    mm_ = re.search(r"<a:%s>\s*<a:spcPts val=\"(\d+)\"\s*/>\s*</a:%s>" % (tag, tag), m.group(0))
    if mm_:
        return int(mm_.group(1)) / 100.0
    if "<a:%s>" % tag in m.group(0):
        return None                      # percentage spacing: leave alone
    return 0.0


def _ppr_explicit(p_xml: str):
    """Explicit pPr values of a paragraph: dict with marL/marR/indent (EMU or None) and
    spcBef/spcAft (pt, None if absent, 'pct' if percentage)."""
    m = re.match(r"<a:p>\s*<a:pPr\b([^>]*?)(/>|>(.*?)</a:pPr>)", p_xml, re.S)
    attrs, inner = (m.group(1), m.group(3) or "") if m else ("", "")
    out = {}
    for k in ("marL", "marR", "indent"):
        v = _attr(attrs, k)
        out[k] = float(v) if v is not None else None
    for k in ("spcBef", "spcAft"):
        mm_ = re.search(r"<a:%s>\s*<a:(spcPts|spcPct) val=\"(-?\d+)\"" % k, inner)
        out[k] = None if not mm_ else ("pct" if mm_.group(1) == "spcPct" else int(mm_.group(2)) / 100.0)
    return out


def _set_ppr(p_xml: str, attrs: dict, children: dict) -> str:
    """Set pPr attributes and child elements of '<a:p>...</a:p>'."""
    m = re.match(r"<a:p>(\s*)<a:pPr\b([^>]*?)(/>|>(.*?)</a:pPr>)", p_xml, re.S)
    if m:
        a, inner, rest = m.group(2), m.group(4) or "", p_xml[m.end():]
    else:
        a, inner, rest = "", "", p_xml[len("<a:p>"):]
    for k, v in attrs.items():
        if re.search(r'\b%s="' % k, a):
            a = re.sub(r'\b%s="[^"]*"' % k, '%s="%d"' % (k, v), a)
        else:
            a += ' %s="%d"' % (k, v)
    for tag, xml in children.items():
        inner = _set_child(inner, tag, xml, PPR_ORDER)
    return "<a:p><a:pPr%s>%s</a:pPr>%s" % (a, inner, rest)


def fix_paragraph_props(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report):
    """LibreOffice leaves out paragraph spacing and indents in several situations (plain
    left-aligned paragraphs; every placeholder/bullet paragraph in LibreOffice 7.x).
    Fill in every missing value from the ODP, so PowerPoint never falls back to its own defaults."""
    restored = 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if p["tag"] != "sp" or o["kind"] not in ("text", "shape") or p.get("math") or o["placeholder"]:
                continue
            el = o["el"].find(q("draw", "text-box")) if o["kind"] == "text" else o["el"]
            if el is None:
                continue
            oparas = odf_paragraphs(el)
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            tb = re.search(r"<p:txBody>.*?</p:txBody>", blk, re.S)
            if not tb:
                continue
            body = tb.group(0)
            pparas = list(re.finditer(r"<a:p>.*?</a:p>", body, re.S))
            if len(pparas) != len(oparas) or not oparas:
                continue
            out, last, changed = [], 0, False
            for (pe, level), mp in zip(oparas, pparas):
                p_xml = mp.group(0)
                pr = odf_para_props(doc, o["el"], pe, level)
                ex = _ppr_explicit(p_xml)
                attrs, kids = {}, {}
                for tag, key in (("spcBef", "margin-top"), ("spcAft", "margin-bottom")):
                    if ex[tag] is None and pr[key] is not None:
                        kids[tag] = '<a:%s><a:spcPts val="%d"/></a:%s>' % (tag, round(pr[key] / 127.0), tag)
                if level == 0:                    # bullets/numbering indents are LibreOffice's job
                    for a_, key in (("marL", "margin-left"), ("marR", "margin-right"), ("indent", "text-indent")):
                        if ex[a_] is None and pr[key] is not None and (pr[key] or o["pclass"]):
                            attrs[a_] = round(pr[key])
                if attrs or kids:
                    p_xml = _set_ppr(p_xml, attrs, kids)
                    restored += 1
                    changed = True
                out.append(body[last:mp.start()])
                out.append(p_xml)
                last = mp.end()
            if changed:
                out.append(body[last:])
                blk = blk[:tb.start()] + "".join(out) + blk[tb.end():]
                pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
    if restored:
        rep.add("ok", "Paragraphs", "filled in space above/below and indents for %d paragraph(s) that "
                "LibreOffice's PPTX export leaves out" % restored)


def _int(v, default=1):
    try:
        return max(1, int(v))
    except (TypeError, ValueError):
        return default


def odp_table_grid(tbl):
    """{(row, col): {"text", "covered", "rs", "cs"}} for an ODF table (repeats expanded)."""
    grid, r = {}, 0
    for row in tbl.iter(q("table", "table-row")):
        rrep = min(_int(ga(row, "table", "number-rows-repeated")), 500)
        cells = [c for c in row if c.tag in (q("table", "table-cell"), q("table", "covered-table-cell"))]
        for _ in range(rrep):
            c = 0
            for cell in cells:
                crep = min(_int(ga(cell, "table", "number-columns-repeated")), 500)
                for _ in range(crep):
                    grid[(r, c)] = {"text": norm_text(odf_text(cell)),
                                    "covered": cell.tag == q("table", "covered-table-cell"),
                                    "rs": _int(ga(cell, "table", "number-rows-spanned")),
                                    "cs": _int(ga(cell, "table", "number-columns-spanned"))}
                    c += 1
            r += 1
    return grid


def pptx_table_grid(tbl):
    grid = {}
    for r, tr in enumerate(tbl.findall(q("a", "tr"))):
        for c, tc in enumerate(tr.findall(q("a", "tc"))):
            tb = tc.find(q("a", "txBody"))
            grid[(r, c)] = {"text": norm_text(pptx_text(tb)) if tb is not None else "",
                            "covered": tc.get("hMerge") in ("1", "true") or tc.get("vMerge") in ("1", "true"),
                            "rs": _int(tc.get("rowSpan")), "cs": _int(tc.get("gridSpan"))}
    return grid


def visible_cells(grid):
    """{anchor (r, c): text shown in that (possibly merged) cell, in Impress' reading order}."""
    owner = {}
    for (r, c), cell in sorted(grid.items()):
        if not cell["covered"]:
            for dr in range(cell["rs"]):
                for dc in range(cell["cs"]):
                    owner.setdefault((r + dr, c + dc), (r, c))
    vis = {}
    for pos in sorted(grid):
        o = owner.get(pos, pos)
        vis.setdefault(o, [])
        if grid[pos]["text"]:
            vis[o].append(grid[pos]["text"])
    return {k: " ".join(v) for k, v in vis.items()}


def fix_table_merged_text(pkg: Package, rep: Report):
    """Text left inside a merged-away cell is shown by Impress but hidden by PowerPoint.
    Move it into the visible merged cell, after that cell's own text, as Impress shows it."""
    moved = 0
    for part in pkg.slide_parts():
        s = pkg.text(part)

        def do_table(mt):
            nonlocal moved
            tbl = mt.group(0)
            rows = list(re.finditer(r"<a:tr\b[^>]*>.*?</a:tr>", tbl, re.S))
            cells = {}            # (r, c) -> [absolute start, end, attrs, inner]
            for r, mr in enumerate(rows):
                for c, mc in enumerate(re.finditer(r"<a:tc\b([^>]*?)(?:/>|>(.*?)</a:tc>)", mr.group(0), re.S)):
                    cells[(r, c)] = [mr.start() + mc.start(), mr.start() + mc.end(), mc.group(1), mc.group(2) or ""]
            owner = {}
            for (r, c), (_, _, attrs, _) in sorted(cells.items()):
                if re.search(r'\b[hv]Merge="(1|true)"', attrs):
                    continue
                rs = _int(_attr(attrs, "rowSpan"))
                cs = _int(_attr(attrs, "gridSpan"))
                for dr in range(rs):
                    for dc in range(cs):
                        owner.setdefault((r + dr, c + dc), (r, c))
            extra = {}
            cleared = set()
            for pos, (_, _, attrs, inner) in sorted(cells.items()):
                if not re.search(r'\b[hv]Merge="(1|true)"', attrs):
                    continue
                if not re.search(r"<a:t>[^<]*\S[^<]*</a:t>", inner):
                    continue
                anc = owner.get(pos)
                if anc is None or anc == pos:
                    continue
                paras = re.findall(r"<a:p>.*?</a:p>", inner, re.S)
                if paras:
                    extra.setdefault(anc, []).extend(paras)
                    cleared.add(pos)
            if not extra:
                return tbl
            # rebuild the table text from the back so offsets stay valid
            edits = []
            for pos in cleared:
                a, b, attrs, inner = cells[pos]
                new_inner = re.sub(r"(<a:txBody>.*?)(<a:p>.*</a:p>|<a:p/>)(\s*</a:txBody>)",
                                   lambda m: m.group(1) + "<a:p/>" + m.group(3), inner, count=1, flags=re.S)
                edits.append((a, b, "<a:tc%s>%s</a:tc>" % (attrs, new_inner)))
            for anc, paras in extra.items():
                a, b, attrs, inner = cells[anc]
                if "</a:txBody>" in inner:
                    new_inner = inner.replace("</a:txBody>", "".join(paras) + "</a:txBody>", 1)
                else:
                    new_inner = "<a:txBody><a:bodyPr/><a:lstStyle/>%s</a:txBody>" % "".join(paras) + inner
                edits.append((a, b, "<a:tc%s>%s</a:tc>" % (attrs, new_inner)))
                moved += 1
            for a, b, txt in sorted(edits, reverse=True):
                tbl = tbl[:a] + txt + tbl[b:]
            return tbl

        s2 = re.sub(r"<a:tbl>.*?</a:tbl>", do_table, s, flags=re.S)
        if s2 != s:
            pkg.set_text(part, s2)
    if moved:
        rep.add("ok", "Tables", "%d merged table cell(s) had text hidden under the merge; it now shows in "
                "the merged cell exactly as in Impress (PowerPoint would have hidden it)" % moved)


def _line_split(ascent: float, height: float, prop: float, fixed: float | None = None):
    """(space above the baseline, space below it) of one line, as LibreOffice's text engine lays it
    out for proportional line spacing `prop` (or a fixed line height in pt)."""
    if fixed is not None:
        return fixed - (height - ascent), height - ascent
    if prop < 1.0:
        a = min(ascent, height * prop * 0.8)
        return a, height * prop - a
    return ascent + (prop - 1.0) * height, height - ascent


def _shrunk_line_split(ascent: float, height: float, prop: float, fixed=None, s: float = 1.0):
    """(space above the baseline, space below it) of one line in a 'shrink text on overflow' box whose
    line spacing Impress 24.2 and newer scale by s (editeng impedit3.cxx, ImpEditEngine::CreateLines):
    single spacing cuts the ascent to s x the line height and makes the line s x as high; proportional
    spacing below 100 % works as prop x s (with its 80 % ascent rule); above 100 % the line is prop x s
    high and the difference comes off the ascent; `fixed` (pt) is already scaled."""
    if fixed is not None:
        return fixed - (height - ascent), height - ascent
    if prop < 1.0:
        return _line_split(ascent, height, prop * s)
    if prop > 1.0:
        a = ascent + (prop * s - 1.0) * height
        return a, height * prop * s - a
    a = min(ascent, height * s)
    return a, height * s - a


def _lines_of(p_xml: str, mets, lines_by_text):
    """The paragraph's runs line by line as Impress breaks them: [[(size, asc, desc, esc), ...], ...]
    (mets: the runs' metrics in the order of _para_runs), or None when the line breaks are unknown."""
    if not lines_by_text:
        return None
    texts = []
    for m in _RPR_RE.finditer(p_xml):                 # the same runs, in the same order, as _para_runs
        if m.group(1) == "endParaRPr":
            continue
        tail = p_xml[m.end():]
        stop = re.search(r"</a:(?:r|fld|br)>|<a:br\b", tail)
        texts.append("".join(unescape_xml(t) for t in re.findall(r"<a:t>([^<]*)</a:t>", tail[:stop.start()]))
                     if stop else "")
    if not texts or len(texts) != len(mets):
        return None
    counts = lines_by_text.get("".join("".join(texts).split()))
    if not counts or sum(counts) != sum(len("".join(t.split())) for t in texts):
        return None
    out = [[] for _ in counts]
    line, left = 0, counts[0]
    for t, mt in zip(texts, mets):
        n = len("".join(t.split()))
        while left == 0 and n and line < len(counts) - 1:
            line += 1
            left = counts[line]
        out[line].append(mt)                          # a run belongs to every line it has text on
        while n > left and line < len(counts) - 1:
            n -= left
            line += 1
            left = counts[line]
            out[line].append(mt)
        left -= min(n, left)
    return out if all(out) else None


def _fit_line_spacing(per_line, P_imp: float, red: float, newp0: float, imp_split=None):
    """Whole-percent PowerPoint line spacing for a paragraph whose lines (per_line, see _lines_of)
    differ: the one that keeps every line's baseline nearest to Impress's.  Returns (spacing, Impress
    (above, below), PowerPoint (above, below)) for the first line's top and the last line's bottom,
    and how far (pt) PowerPoint's last baseline ends up from Impress's (the next paragraph gap takes
    it up)."""
    imp, ppt_m = [], []
    for mets in per_line:
        a, d = _line_metrics(mets)
        imp.append(imp_split(a, a + d, P_imp, None) if imp_split else _line_split(a, a + d, P_imp))
        pa, pd = _line_metrics([(sz, 1.0, PPT_LINE - 1.0, esc) for sz, _, _, esc in mets])
        ppt_m.append((pa, pa + pd))
    best = None
    lo_, hi_ = max(1, int(round(newp0 * 100)) - 40), int(round(newp0 * 100)) + 40
    for q in range(lo_, hi_ + 1):
        if q / 100.0 - red <= 0:
            continue
        ppt = [_line_split(a, h, q / 100.0 - red) for a, h in ppt_m]
        e, worst = 0.0, 0.0
        for k in range(1, len(ppt)):
            e += (ppt[k - 1][1] + ppt[k][0]) - (imp[k - 1][1] + imp[k][0])
            worst = max(worst, abs(e))
        key = (round(worst, 4), abs(q / 100.0 - newp0))
        if best is None or key < best[0]:
            best = (key, q / 100.0, ppt, e)
    _key, q, ppt, e = best
    return q, (imp[0][0], imp[-1][1]), (ppt[0][0], ppt[-1][1]), e


def _layout_paragraphs(body: str, loc: FontLocator, st: dict, af=None):
    """Rewrite line spacing and paragraph gaps of one text body.
    Returns (new_body, first_d) where first_d (pt) is how much lower PowerPoint would put
    the first line than Impress does.  af: how Impress shrinks the text of a 'shrink text on overflow'
    box (fix_autofit): {'size': nominal pt -> pt Impress draws, 'k': PowerPoint's fontScale, 'split':
    Impress's (above, below) of a line, 'fixed': scale of a fixed line height, 'gap': scale of
    paragraph gaps}."""
    if "<a14:m" in body or "<m:oMath" in body:
        return body, None
    if not re.search(r"<a:t>[^<]*\S[^<]*</a:t>", body):
        return body, None                    # no visible text: nothing to lay out
    paras = list(re.finditer(r"<a:p>.*?</a:p>", body, re.S))
    if not paras:
        return body, None
    xmls = [mp.group(0) for mp in paras]
    changes = [dict() for _ in paras]
    info = [None] * len(paras)           # (above, below) per paragraph line: Impress and PowerPoint
    first_d = None
    # "Shrink text on overflow": Impress scales line spacing by (1 - r); PowerPoint subtracts r
    # from the spacing percentage (ECMA-376 normAutofit/@lnSpcReduction) - aim at the same result
    na = re.search(r"<a:normAutofit\b[^>]*>", body)
    red = float(_attr(na.group(0), "lnSpcReduction") or 0) / 100000.0 if na else 0.0
    red = red if 0.0 <= red < 0.9 else 0.0
    if af:                               # only as fix_autofit left the box (font scale it wrote, no reduction)
        want_fs = int(round(af["k"] * 100000))
        want_fs = str(max(1000, want_fs)) if want_fs < 100000 else None
        if not na or _attr(na.group(0), "lnSpcReduction") or _attr(na.group(0), "fontScale") != want_fs:
            af = None
    if af:
        red = 0.0                        # fix_autofit took it out: PowerPoint spaces the lines as written
    drift = [0.0] * len(paras)           # how far the last line ends up from Impress's (pt)
    for i, p_xml in enumerate(xmls):
        runs = _para_runs(p_xml)
        spc = re.search(r"<a:lnSpc>\s*<a:(spcPct|spcPts) val=\"(\d+)\"\s*/>\s*</a:lnSpc>", p_xml)
        fixed = int(spc.group(2)) / 100.0 if spc and spc.group(1) == "spcPts" else None
        P = int(spc.group(2)) / 100000.0 if spc and fixed is None else 1.0
        if not runs or not all(sz and tf for sz, tf, _ in runs):
            continue
        mets, pmets = [], []
        for sz, tf, esc in runs:
            mt = loc.metrics(tf)
            if mt is None:
                st["unknown"].add(tf)
                break
            isz = af["size"](sz) if af else sz        # the size Impress draws (shrunk text)
            fa, fd = _impress_font_metrics(isz, mt[0], mt[1])
            mets.append((isz, fa / isz, fd / isz, esc))
            pmets.append((sz * af["k"] if af else sz, 1.0, PPT_LINE - 1.0, esc))
        else:
            asc, desc = _line_metrics(mets)                       # Impress: real font metrics
            pasc, pdesc = _line_metrics(pmets)
            if af:
                # shrunk text: Impress's own rule for its lines; PowerPoint gets the spacing written out
                fixed_i = fixed * af["fixed"] if fixed is not None else None
                imp = af["split"](asc, asc + desc, P, fixed_i)
                newp = P
                if fixed is None:
                    newp = round((imp[0] + imp[1]) / (pasc + pdesc) * 100) / 100.0
                ppt = _line_split(pasc, pasc + pdesc, newp, fixed_i)
                per_line = _lines_of(p_xml, mets, st.get("lines")) if fixed is None else None
                if per_line and len(per_line) > 1:
                    newp, imp, ppt, drift[i] = _fit_line_spacing(per_line, P, 0.0, newp, af["split"])
                    st["lined"] = st.get("lined", 0) + 1
                if fixed is None and abs(newp - P) > 0.0005:
                    changes[i]["lnSpc"] = '<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % round(newp * 100000)
                    st["par"] += 1
                elif fixed is not None and abs(fixed_i - fixed) > 0.005:
                    changes[i]["lnSpc"] = '<a:lnSpc><a:spcPts val="%d"/></a:lnSpc>' % round(fixed_i * 100)
                    st["par"] += 1
                info[i] = (imp, ppt)
                if i == 0:
                    first_d = ppt[0] - imp[0]
                continue
            newp = P
            if fixed is None:
                # whole percent: LibreOffice reads line spacing as an integer percentage
                newp = round((P * (1.0 - red) * (asc + desc) / (pasc + pdesc) + red) * 100) / 100.0
            imp = _line_split(asc, asc + desc, P * (1.0 - red) if fixed is None else P, fixed)
            ppt = _line_split(pasc, pasc + pdesc, newp - red if fixed is None else newp, fixed)
            per_line = _lines_of(p_xml, mets, st.get("lines")) if fixed is None else None
            if per_line and len(per_line) > 1:
                # the lines as Impress breaks them: the spacing that keeps every line nearest to where
                # Impress puts it (one spacing serves the whole paragraph in PowerPoint)
                newp, imp, ppt, drift[i] = _fit_line_spacing(per_line, P * (1.0 - red), red, newp)
                st["lined"] = st.get("lined", 0) + 1
            if fixed is None and abs(newp - P) > 0.0005:
                changes[i]["lnSpc"] = '<a:lnSpc><a:spcPct val="%d"/></a:lnSpc>' % round(newp * 100000)
                st["par"] += 1
            info[i] = (imp, ppt)
            if i == 0:
                first_d = ppt[0] - imp[0]
    # paragraph gaps: Impress takes max(after, before), PowerPoint adds them; where the two
    # programs split a line differently above/below its baseline, the gap absorbs the difference
    for i in range(1, len(paras)):
        bef = _spacing_pts(xmls[i], "spcBef")
        aft = _spacing_pts(xmls[i - 1], "spcAft")
        if bef is None or aft is None:
            continue                         # spacing given as a percentage: leave it alone
        if "spcAft" in changes[i - 1]:
            aft = changes[i - 1]["_aft"]
        want = max(aft, bef) * (af["gap"] if af else 1.0)     # shrunk text: Impress scales the gaps too
        if info[i - 1] and info[i]:
            corr = (info[i - 1][0][1] + info[i][0][0]) - (info[i - 1][1][1] + info[i][1][0]) - drift[i - 1]
            want += corr
            st.setdefault("corr", {})[i] = max(want, 0.0) - max(aft, bef)
        elif af:
            st.setdefault("corr", {})[i] = max(want, 0.0) - max(aft, bef)
        nb = want - aft
        if nb < 0:
            na = max(0.0, aft + nb)
            nb = 0.0
            if abs(na - aft) > 0.005:
                changes[i - 1]["spcAft"] = '<a:spcAft><a:spcPts val="%d"/></a:spcAft>' % round(na * 100)
                changes[i - 1]["_aft"] = na
        if abs(nb - bef) > 0.005:
            changes[i]["spcBef"] = '<a:spcBef><a:spcPts val="%d"/></a:spcBef>' % round(nb * 100)
            st["gap"] += 1
    out, last = [], 0
    for mp, p_xml, ch in zip(paras, xmls, changes):
        ch = {k: v for k, v in ch.items() if not k.startswith("_")}
        out.append(body[last:mp.start()])
        out.append(_rewrite_ppr(p_xml, ch) if ch else p_xml)
        last = mp.end()
    out.append(body[last:])
    return "".join(out), first_d


def _shift_insets(attrs: str, top: str, bottom: str, first_d, st: dict, anchor: str = "t"):
    """Move the text up by first_d points by trading top inset for bottom inset.
    Returns (new_attrs, left_emu): left_emu is the part that could not be absorbed (top anchoring
    with too little top inset)."""
    if not first_d or abs(first_d) <= 0.05:
        return attrs, 0.0
    t = float(_attr(attrs, top) or 45720)
    b = float(_attr(attrs, bottom) or 45720)
    if t < 0 or b < 0:                     # unusual insets written on purpose: leave them
        return attrs, 0.0
    d = first_d * 12700.0
    left = 0.0
    if anchor == "ctr":
        # the text block is centred between the insets: moving it by d needs t - b to change by 2d
        delta = t - b - 2 * d
        nt = max(0.0, t - d)
        nbv = nt - delta
        if nbv < 0:
            nbv, nt = 0.0, delta
    elif anchor == "b":
        nbv = b + d
        nt = t - d
        if nbv < 0:
            nbv = 0.0
        nt = max(0.0, nt)
    else:
        nt = t - d
        if nt < 0:
            left = -nt
            nt = 0.0
        nbv = max(0.0, b + (d - left))
    st["left"] = max(st["left"], left)
    out = attrs
    for name, val in ((top, nt), (bottom, nbv)):
        if re.search(r'\b%s="' % name, out):
            out = re.sub(r'\b%s="[^"]*"' % name, '%s="%d"' % (name, round(val)), out)
        else:
            out += ' %s="%d"' % (name, round(val))
    return out, left


def _invisible_box(sp_xml: str) -> bool:
    """True for a shape without fill, outline, shadow or rotation (a plain text box)."""
    m = re.search(r"<p:spPr\b[^>]*>(.*?)</p:spPr>", sp_xml, re.S)
    if not m:
        return False
    sppr = m.group(1)
    if re.search(r'<a:xfrm\b[^>]*\b(rot|flipV|flipH)="(?!0)', sppr):
        return False
    if "<a:custGeom" in sppr or "<a:effectLst>" in sppr or "<a:effectDag" in sppr:
        return False
    body = re.sub(r"<a:xfrm\b.*?</a:xfrm>|<a:prstGeom\b.*?</a:prstGeom>", "", sppr, flags=re.S)
    ln = re.search(r"<a:ln\b[^>]*?(/>|>(.*?)</a:ln>)", body, re.S)
    fill = re.sub(r"<a:ln\b.*?(/>|</a:ln>)", "", body, flags=re.S)
    if not re.search(r"<a:noFill\s*/>", fill) or re.search(r"<a:(solidFill|gradFill|blipFill|pattFill)", fill):
        return False
    if ln is None or not re.search(r"<a:noFill\s*/>", ln.group(0)):
        return False
    st_ = re.search(r"<p:style>.*?</p:style>", sp_xml, re.S)
    if st_ and re.search(r'<a:(lnRef|fillRef|effectRef) idx="[1-9]', st_.group(0)):
        return False
    return True


def fix_text_layout(pkg: Package, loc: FontLocator, rep: Report, tables: bool = False, para_lines=None):
    """tables=False: text boxes and shapes; tables=True: table cells only.
    para_lines: {slide part: {paragraph text: characters on each line}} as Impress breaks the lines
    (odp_layout_boxes), so that paragraphs whose lines differ (raised or lowered text on some of
    them) get the spacing that puts every line where Impress puts it."""
    st = {"par": 0, "gap": 0, "box": 0, "cell": 0, "left": 0.0, "unknown": set()}
    parts = list(pkg.slide_parts())
    if not tables:      # text boxes drawn on the master (on every slide), e.g. an institute's name
        parts += [n for n in pkg.order if re.match(r"ppt/slide(?:Master|Layout)s/slide(?:Master|Layout)\d+\.xml$", n)]
    for part in parts:
        s = pkg.text(part)
        on_master = not part.startswith("ppt/slides/")
        st["lines"] = (para_lines or {}).get(part) or {}

        raise_boxes = []

        def do_shape_body(mb):
            if on_master:       # placeholders there only pass their settings on to the slides: leave them,
                sp0 = max(s.rfind("<p:sp>", 0, mb.start()), s.rfind("<p:sp ", 0, mb.start()))
                head = s[sp0:mb.start()] if sp0 >= 0 else ""
                # except footer fields: LibreOffice draws the master's own on every slide when it opens
                # a PPTX (PowerPoint draws the slide's, which carry their own values)
                if sp0 < 0 or ("<p:ph" in head and not re.search(r'<p:ph\b[^>]*\btype="(?:dt|ftr|sldNum)"', head)):
                    return mb.group(0)
            st["corr"] = {}
            ids = re.findall(r'<p:cNvPr\s+id="(\d+)"', s[:mb.start()])
            af = getattr(pkg, "autofit", {}).get((part, int(ids[-1]))) if ids and not on_master else None
            body, first_d = _layout_paragraphs(mb.group(0), loc, st, af)
            if st["corr"] and ids:            # deliberate gap changes, so CHECK 1 can expect them
                corr_map = getattr(pkg, "gap_corr", None)
                if corr_map is None:
                    corr_map = pkg.gap_corr = {}
                corr_map[(part, int(ids[-1]))] = dict(st["corr"])
            bm = re.search(r"<a:bodyPr\b([^>]*?)(/?)>", body)
            if first_d is not None and bm and not re.search(r'\bvert="(?!horz)', bm.group(1)):
                anchor = _attr(bm.group(1), "anchor") or "t"
                attrs2, left = _shift_insets(bm.group(1), "tIns", "bIns", first_d, st, anchor)
                if attrs2 != bm.group(1):
                    body = body[:bm.start()] + "<a:bodyPr%s%s>" % (attrs2, bm.group(2)) + body[bm.end():]
                    st["box"] += 1
                if left > 0 and ids:
                    raise_boxes.append((int(ids[-1]), left))
            return body

        def do_cell(mc):
            cell = mc.group(0)
            tb = re.search(r"<a:txBody>.*?</a:txBody>", cell, re.S)
            if not tb:
                return cell
            body, first_d = _layout_paragraphs(tb.group(0), loc, st)
            cell = cell[:tb.start()] + body + cell[tb.end():]
            tp = re.search(r"<a:tcPr\b([^>]*?)(/?)>", cell)
            if first_d is not None and tp and not re.search(r'\bvert="(?!horz)', tp.group(1)):
                attrs2, _ = _shift_insets(tp.group(1), "marT", "marB", first_d, st,
                                          _attr(tp.group(1), "anchor") or "t")
                if attrs2 != tp.group(1):
                    cell = cell[:tp.start()] + "<a:tcPr%s%s>" % (attrs2, tp.group(2)) + cell[tp.end():]
                    st["cell"] += 1
            return cell

        if not tables:
            s2 = re.sub(r"<p:txBody>.*?</p:txBody>", do_shape_body, s, flags=re.S)
        else:
            # Table cells: PowerPoint lays out cell text with the same fixed line model and grows
            # rows whose text no longer fits - compensating keeps every row at its Impress height.
            s2 = re.sub(r"<a:tc\b[^>]*(?<!/)>.*?</a:tc>", do_cell, s, flags=re.S)
        # Top-anchored text boxes with no top inset left: an invisible box can simply start a little
        # higher (and end at the same place), which lifts its text exactly as far as needed.
        for sid, left in raise_boxes:
            span = shape_span(s2, sid, "sp")
            if not span:
                continue
            blk = s2[span[0]:span[1]]
            off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*/>', blk)
            if not off or not _invisible_box(blk):
                continue                   # (a placeholder qualifies too: off/ext are its own, not inherited)
            lift = int(round(left))
            new_xf = '<a:off x="%s" y="%d"/><a:ext cx="%s" cy="%d"/>' % (
                off.group(1), int(off.group(2)) - lift, off.group(3), int(off.group(4)) + lift)
            blk = blk[:off.start()] + new_xf + blk[off.end():]
            s2 = s2[:span[0]] + blk + s2[span[1]:]
            lifted = getattr(pkg, "lifted", None)
            if lifted is None:
                lifted = pkg.lifted = {}
            lifted[(part, sid)] = lift
            st["lift"] = st.get("lift", 0) + 1
            st["left_after"] = st.get("left_after", 0.0)
        for sid, left in raise_boxes:
            if (part, sid) not in getattr(pkg, "lifted", {}):
                st["left_after"] = max(st.get("left_after", 0.0), left)
        if s2 != s:
            pkg.set_text(part, s2)
    if (st["par"] or st["gap"]) and not tables:
        rep.add("ok", "Text", "line spacing matched to Impress in %d paragraph(s), %d paragraph gap(s) "
                "and the first-line position of %d text box(es)\n(PowerPoint spaces lines differently; "
                "without this, text blocks grow taller and wrap or shrink)" % (st["par"], st["gap"], st["box"]))
    if (st["par"] or st["gap"]) and tables:
        rep.add("ok", "Tables", "line spacing of %d table paragraph(s) matched to Impress, so PowerPoint keeps "
                "every row at its Impress height (it would otherwise grow rows and push the table down)"
                % st["par"])
    st_holder = getattr(pkg, "_layout_stats", {})
    st_holder["tables" if tables else "shapes"] = st["par"] + st["gap"] + st["cell"]
    pkg._layout_stats = st_holder
    if st.get("lift"):
        rep.add("ok", "Text", "%d borderless text box(es) with no top margin start slightly higher so their "
                "first line sits exactly where Impress draws it (the box outline is invisible)" % st["lift"])
    if st.get("left_after", 0.0) > 1800:
        rep.add("info", "Text", "some boxes with a visible outline/fill have no top margin to absorb the "
                "first-line offset (up to %s left)" % mm(st["left_after"]), quiet=True)
    for tf in sorted(st["unknown"]):
        rep.add("warn", "Text", 'no metrics for font "%s" - its line spacing was left unchanged' % tf)


# --------------------------------------------------------------------------- #
#  Other repairs
# --------------------------------------------------------------------------- #
def pdf_page_map(oslides):
    """slide index -> 1-based page in LibreOffice's PDF export (hidden slides are not exported)."""
    out, page = {}, 0
    for i, sl in enumerate(oslides):
        if not sl["hidden"]:
            page += 1
            out[i] = page
    return out


def crop_png(pdf: str, page: int, geom, workdir: str, dpi=300) -> bytes | None:
    """Rasterise one rectangle (EMU geometry) of a PDF page to PNG with pdftoppm."""
    if not pdf or not shutil.which("pdftoppm"):
        return None
    x, y, w, h = [v / 914400.0 * dpi for v in geom[:4]]
    prefix = os.path.join(workdir, "crop_%d_%d_%d" % (page, int(x), int(y)))
    r = run(["pdftoppm", "-f", str(page), "-l", str(page), "-r", str(dpi), "-x", str(int(x)), "-y", str(int(y)),
             "-W", str(max(1, int(round(w)))), "-H", str(max(1, int(round(h)))), "-png", "-singlefile",
             pdf, prefix], timeout=300)
    if r.returncode != 0 or not os.path.exists(prefix + ".png"):
        return None
    with open(prefix + ".png", "rb") as fh:
        return fh.read()


def ink_box(pdf: str, page: int, rect, workdir: str, dpi=200):
    """(x0, y0, x1, y1) in slide EMU of what is drawn inside rect (EMU x, y, w, h) of a PDF page, on a
    plain background; None when the background is not one colour, nothing is drawn, or the drawing
    runs out of the rectangle (then it is not known where it ends)."""
    if not pdf or not shutil.which("pdftoppm"):
        return None
    x, y, w, h = [v / 914400.0 * dpi for v in rect[:4]]
    if x < 0 or y < 0 or w < 4 or h < 4:
        return None
    prefix = os.path.join(workdir, "ink_%d_%d_%d" % (page, int(x), int(y)))
    r = run(["pdftoppm", "-f", str(page), "-l", str(page), "-r", str(dpi), "-x", str(int(round(x))),
             "-y", str(int(round(y))), "-W", str(int(round(w))), "-H", str(int(round(h))), "-singlefile",
             pdf, prefix], timeout=300)
    if r.returncode != 0 or not os.path.exists(prefix + ".ppm"):
        return None
    pw, ph, px = _read_ppm(prefix + ".ppm")
    if pw < 4 or ph < 4 or abs(pw - w) > 2 or abs(ph - h) > 2:
        return None                                  # cut off at the page edge
    rows = [px[k * pw * 3:(k + 1) * pw * 3] for k in range(ph)]
    border = [bytes(rows[0][i:i + 3]) for i in range(0, pw * 3, 3)] + \
             [bytes(rows[-1][i:i + 3]) for i in range(0, pw * 3, 3)] + \
             [bytes(rw[0:3]) for rw in rows] + [bytes(rw[-3:]) for rw in rows]
    counts = {}
    for c in border:
        counts[c] = counts.get(c, 0) + 1
    bg = max(counts, key=counts.get)                 # the most frequent colour round the edge
    near = sum(n for c, n in counts.items() if max(abs(a - b) for a, b in zip(c, bg)) <= 12)
    if near < 0.97 * len(border):
        return None                                  # a picture or another object behind it
    plain = bg * pw
    x0, y0, x1, y1 = pw, ph, -1, -1
    for k, rw in enumerate(rows):
        if rw == plain:
            continue
        hit = [i // 3 for i in range(0, pw * 3, 3)
               if max(abs(rw[i] - bg[0]), abs(rw[i + 1] - bg[1]), abs(rw[i + 2] - bg[2])) > 60]
        if hit:
            x0, x1 = min(x0, hit[0]), max(x1, hit[-1])
            y0, y1 = min(y0, k), max(y1, k)
    if x1 < 0 or x0 == 0 or y0 == 0 or x1 == pw - 1 or y1 == ph - 1:
        return None
    k = 914400.0 / dpi
    return (rect[0] + x0 * k, rect[1] + y0 * k, rect[0] + (x1 + 1) * k, rect[1] + (y1 + 1) * k)


# LibreOffice writes equation accents as spacing characters (^, ~, ´ ...); Word and PowerPoint write the
# combining marks, which they size and place over the accented letters.
MATH_ACCENTS = {"^": "\u0302", "\u02c6": "\u0302", "~": "\u0303", "\u02dc": "\u0303", "\u00b4": "\u0301",
                "`": "\u0300", "\u00af": "\u0305", "\u02c9": "\u0305", "\u02d8": "\u0306", "\u02c7": "\u030c",
                "\u02da": "\u030a", "\u00a8": "\u0308", "\u02d9": "\u0307"}


def _fix_accents(xml: str):
    """(xml, count) with the accent characters of <m:acc> equations as combining marks."""
    n = 0

    def sub(m):
        nonlocal n
        ch = unescape_xml(m.group(2))
        if ch not in MATH_ACCENTS:
            return m.group(0)
        n += 1
        return m.group(1) + MATH_ACCENTS[ch] + m.group(3)
    xml = re.sub(r'(<m:accPr>(?:(?!</m:accPr>).)*?<m:chr\s+m:val=")([^"]*)("\s*/>)', sub, xml, flags=re.S)
    return xml, n


def _choice_span(xml: str, shape_id: int, tag: str = "sp"):
    """(start, end) of the shape in mc:Choice when the same shape stands again in mc:Fallback (26.x
    writes its own picture of an equation there, with the same id); None otherwise."""
    ms = list(re.finditer(r'<p:cNvPr\s+id="%d"[\s/>]' % shape_id, xml))
    if len(ms) != 2:
        return None
    pos = ms[0].start()
    ch = xml.rfind("<mc:Choice", 0, pos)
    fb = xml.find("<mc:Fallback", pos)
    if ch < 0 or fb < 0 or not (fb < ms[1].start() < xml.find("</mc:Fallback>", fb)) or \
            xml.find("</mc:Choice>", ch) < pos:
        return None
    start = max(xml.rfind("<p:%s>" % tag, ch, pos), xml.rfind("<p:%s " % tag, ch, pos))
    end = xml.find("</p:%s>" % tag, pos)
    if start < 0 or end < 0 or end > fb:
        return None
    return start, end + len("</p:%s>" % tag)


def fix_math(pkg: Package, doc: OdpDoc, oslides, pairs_by_slide, rep: Report, odp_pdf, workdir, drawn=None):
    """Equations stay PowerPoint equations (Cambria Math), sized as Impress sizes them, centred on the
    spot where Impress draws the formula (its ink, measured on Impress's own rendering - Impress does
    not centre a formula in its frame), with a picture for LibreOffice in mc:Fallback.  The size is the
    one Impress draws the formula's main text at (drawn: from odp_layout_boxes), else BaseFontHeight
    times the frame's scale (the stored view area is not always in the unit it claims)."""
    done = fallbacks = accents = placed = 0
    pages = pdf_page_map(oslides)
    sz_slide = doc.slide_size()
    for si, slide_pairs in enumerate(pairs_by_slide):
        for o, p in slide_pairs:
            if o["kind"] != "math" or not p.get("math"):
                continue
            base = odp_math_base_size(doc, o.get("obj", ""))
            scale = odp_math_scale(doc, o.get("obj", ""), o["geom"])
            sz = max(100, min(400000, int(round(base * scale * 100))))
            g = o["geom"]
            seen = [f for f in ((drawn or {}).get(oslides[si]["name"]) or [])
                    if g and f[1] and max(abs(f[0][k] - g[k]) for k in range(4)) < 3600]
            if len(seen) == 1:                         # the size Impress draws the formula at
                sz_drawn = int(round(seen[0][1] / 12700.0 * 100))
                if 100 <= sz_drawn <= 400000 and abs(sz_drawn - sz) > max(10, sz * 0.01):
                    sz = sz_drawn
            part = p["part"]
            s = pkg.text(part)
            span = shape_span(s, p["id"], "sp") or _choice_span(s, p["id"])
            if not span:
                continue
            blk = s[span[0]:span[1]]
            new = blk
            # body: centred both ways, no wrapping; the insets move the centre onto Impress's formula
            ins = [0, 0, 0, 0]                         # left, top, right, bottom
            if g and si in pages and abs(g[4]) < 0.01 and sz_slide and \
                    g[0] + g[2] <= sz_slide[0] + 36000 and g[1] + g[3] <= sz_slide[1] + 36000:
                try:
                    mg = 36000                         # 1 mm round the frame: a formula may overhang it
                    ink = ink_box(odp_pdf, pages[si], (g[0] - mg, g[1] - mg, g[2] + 2 * mg, g[3] + 2 * mg), workdir)
                except (OSError, ValueError, IndexError):
                    ink = None
                if ink:
                    dx = (ink[0] + ink[2] - (2 * g[0] + g[2])) / 2.0
                    dy = (ink[1] + ink[3] - (2 * g[1] + g[3])) / 2.0
                    if abs(2 * dx) < g[2] * 0.5 and abs(2 * dy) < g[3] * 0.5 and max(abs(dx), abs(dy)) >= 720:
                        ins = [max(0, round(2 * dx)), max(0, round(2 * dy)), max(0, round(-2 * dx)),
                               max(0, round(-2 * dy))]
                        placed += 1
            new = re.sub(r"<a:bodyPr\s*/>|<a:bodyPr\s*>\s*</a:bodyPr>",
                         '<a:bodyPr wrap="none" lIns="%d" tIns="%d" rIns="%d" bIns="%d" anchor="ctr" '
                         'anchorCtr="1"><a:noAutofit/></a:bodyPr>' % tuple(ins), new, count=1)
            new = re.sub(r"<a:p>(\s*<a14:m>)", r'<a:p><a:pPr algn="ctr"/>\1', new)

            def add_rpr(m):
                inner = m.group(1)
                if "<a:rPr" in inner:
                    return m.group(0)
                rpr = '<a:rPr lang="en-US" sz="%d"><a:latin typeface="Cambria Math"/></a:rPr>' % sz
                mm_ = re.match(r"(\s*<m:rPr>.*?</m:rPr>|\s*<m:rPr\s*/>)", inner, re.S)
                if mm_:
                    inner = inner[:mm_.end()] + rpr + inner[mm_.end():]
                else:
                    inner = rpr + inner
                return "<m:r>" + inner + "</m:r>"
            new = re.sub(r"<m:r>(.*?)</m:r>", add_rpr, new, flags=re.S)
            new, k = _fix_accents(new)
            accents += k
            if new != blk:
                s = s[:span[0]] + new + s[span[1]:]
                span = (span[0], span[0] + len(new))
                done += 1
            # LibreOffice cannot read PowerPoint equations back; give it a picture in mc:Fallback
            ac0 = s.rfind("<mc:AlternateContent", 0, span[0])
            ac1 = s.find("</mc:AlternateContent>", span[1])
            if ac0 >= 0 and ac1 > 0 and si in pages and o["geom"] and abs(o["geom"][4]) < 0.01:
                seg = s[span[1]:ac1]
                fm = re.search(r"<mc:Fallback\s*/>|<mc:Fallback>\s*</mc:Fallback>", seg)
                if not fm and re.search(r"<mc:Fallback>.*?(?:<p:pic\b|<a:blip\b)", seg, re.S):
                    fallbacks += 1                 # LibreOffice (26.x) put a picture there itself
                png = crop_png(odp_pdf, pages[si], o["geom"], workdir) if fm else None
                if png:
                    media = pkg.unique_name("ppt/media/equation%d.png")
                    pkg.add(media, png)
                    pkg.ensure_default_ct("png", "image/png")
                    rid = pkg.add_rel(part, REL_IMAGE, "../media/" + os.path.basename(media))
                    g = o["geom"]
                    pic = ('<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr>'
                           '<a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill>'
                           '<a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>'
                           '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect">'
                           '<a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback>' % (
                               p["id"], xml_escape(p["name"], {'"': "&quot;"}), rid,
                               round(g[0]), round(g[1]), round(g[2]), round(g[3])))
                    a, b = span[1] + fm.start(), span[1] + fm.end()
                    s = s[:a] + pic + s[b:]
                    fallbacks += 1
            pkg.set_text(part, s)
    if done:
        rep.add("ok", "Equations", "%d equation(s) stay editable PowerPoint equations, sized as in Impress "
                "(PowerPoint would otherwise draw them at 18 pt)%s%s" % (
                    done, "; %d accent mark(s) (hat, tilde, dot ...) written the way PowerPoint places them over "
                    "the letter" % accents if accents else "",
                    "; %d centred on the spot where Impress draws the formula, which is not the middle of its "
                    "frame" % placed if placed else ""))
        rep.add("info", "Equations", "PowerPoint draws equations in its own math font (Cambria Math), whose "
                "letters are shaped and spaced a little differently from Impress's: each formula is centred "
                "where Impress draws it and has Impress's size, but it can come out slightly wider or narrower")
    if fallbacks:
        rep.add("info", "Equations", "%d equation(s) also carry a picture for LibreOffice, which cannot read "
                "PowerPoint equations back (edit equations in the .odp on Linux)" % fallbacks)
    elif done:
        rep.add("warn", "Equations", "if this PPTX is reopened in LibreOffice the equations will not show "
                "(LibreOffice cannot read PowerPoint equations); install poppler-utils so a picture "
                "can be added for it")


def note_autofit(pkg: Package, rep: Report):
    where = []
    for i, part in enumerate(pkg.slide_parts()):
        n = len(re.findall(r"<a:normAutofit\b[^>]*\bfontScale=", pkg.text(part)))
        if n:
            where.append("slide %d" % (i + 1) + (" (%d boxes)" % n if n > 1 else ""))
    if where:
        rep.add("info", "Autofit", "'Shrink text on overflow' is active on %s: PowerPoint shows the text at the "
                "size stored in the file and only shrinks it by its own rule when you edit that text"
                % ", ".join(where))


def _round_pt(x: float) -> float:
    return float(_half_up(x))


def _autofit_rows(blk: str, sizes_by_text):
    """For a shape with 'shrink text on overflow' (blk: its PPTX XML; sizes_by_text: {paragraph text:
    [[(piece, EMU)] each time it is drawn]} from Impress's SVG export): (fontScale, lnSpcReduction as
    written, [(nominal size, size Impress draws, characters) of each paragraph's main text], {nominal
    size: characters}) or None.  Raised/lowered text is left out (drawn smaller on purpose)."""
    na = re.search(r"<a:normAutofit\b[^>]*>", blk)
    tb = re.search(r"<p:txBody>.*?</p:txBody>", blk, re.S)
    if not na or not tb or not sizes_by_text:
        return None
    fs, red = _attr(na.group(0), "fontScale"), _attr(na.group(0), "lnSpcReduction")
    try:
        fs = int(fs) / 100000.0 if fs else 1.0
        red = int(red) / 100000.0 if red else 0.0
    except ValueError:
        return None
    if not 0.0 < fs <= 1.0 or not 0.0 <= red < 0.9:
        return None
    rows, weights = [], {}
    for pm in re.finditer(r"<a:p>.*?</a:p>", tb.group(0), re.S):
        p_xml = pm.group(0)
        main = []
        for m in _RPR_RE.finditer(p_xml):
            if m.group(1) == "endParaRPr":
                continue
            tail = p_xml[m.end():]
            stop = re.search(r"</a:(?:r|fld)>|<a:br\b", tail)
            t = "".join(unescape_xml(x) for x in re.findall(r"<a:t>([^<]*)</a:t>", tail[:stop.start()] if stop else ""))
            sz, base = _attr(m.group(2), "sz"), _attr(m.group(2), "baseline")
            n = len("".join(t.split()))
            if n and sz and (not base or base == "0"):
                main.append((float(sz) / 100.0, n))
        text = "".join("".join(unescape_xml(x) for x in re.findall(r"<a:t>([^<]*)</a:t>", p_xml)).split())
        drawn = sizes_by_text.get(text) if text else None
        if not main or not drawn or any(d != drawn[0] for d in drawn[1:]):
            continue                 # not drawn, or the same text drawn at different sizes: unknown
        nom = max(z for z, _n in main)
        rows.append((nom, max(z for _t, z in drawn[0]) / 12700.0, sum(n for _z, n in main)))
        for z, n in main:
            weights[z] = weights.get(z, 0) + n
    return (fs, red, rows, weights) if rows else None


def _autofit_newer_engine(slide_xmls) -> bool:
    """True when this export shows the text engine of LibreOffice 24.2 and newer: a shrunk box written with
    a spacing reduction or a font scale that is not a whole percent.  6.4 and 7.3 write whole percents
    (fScaleY * 1000) and never lnSpcReduction; 24.2 writes the scale of its 0.1 pt search and a 0, 10 or
    20 % spacing reduction, 26.8 PowerPoint's steps with 10 or 20 % (oox drawingml.cxx, svdotext.cxx,
    impedit3.cxx).  24.2 can still write a whole percent with no reduction (base font 18/36/54/72 pt at
    25/50/75 %), so one telling box decides for all boxes of the export."""
    for xml in slide_xmls:
        for tag in re.findall(r"<a:normAutofit\b[^>]*>", xml):
            fs, red = _attr(tag, "fontScale"), _attr(tag, "lnSpcReduction")
            try:
                if (red and int(red) > 0) or (fs and int(fs) % 1000 != 0):
                    return True
            except ValueError:
                continue
    return False


def _autofit_analysis(blk: str, sizes_by_text, newer_engine: bool = False):
    """How Impress shrinks the text of one 'shrink text on overflow' shape, from what LibreOffice wrote
    and what Impress draws (see _autofit_rows) -> None if that cannot be told, else {'n': nominal size
    (pt) of its main text, 'd': the size Impress draws it at, 'k': the fontScale that makes PowerPoint
    draw it so, 'mismatch': pt the other sizes then differ by, 'fs'/'red': as LibreOffice wrote them,
    and 'size', 'split', 'fixed', 'gap' for the line model (_layout_paragraphs)}.
    Impress 24.2 and newer (editeng impedit3.cxx) round a shrunk font to whole points and scale line
    heights and paragraph gaps by a separate spacing scale, which the export writes as lnSpcReduction;
    older versions stretch font sizes and gaps by one percentage.  newer_engine: see _autofit_newer_engine."""
    got = _autofit_rows(blk, sizes_by_text)
    if not got:
        return None
    fs, red, rows, weights = got
    tol = 0.04                       # pt: the SVG export counts in 1/100 mm (0.028 pt)

    def fits(fn, t=tol):
        return all(abs(fn(nom) - dr) <= t for nom, dr, _c in rows)

    newer = red > 0 or round(fs * 100000) % 1000 != 0 or (newer_engine and fs < 1.0)
    if newer or (fs < 1.0 and not fits(lambda n: n * fs) and fits(lambda n: _round_pt(_round_pt(n) * fs))):
        if fs < 1.0:
            def size(n, fs=fs):
                return _round_pt(_round_pt(n) * fs)
        else:
            def size(n):
                return n
        if not fits(size):
            return None
        s_ = 1.0 - red

        def split(a, h, prop, fixed, s_=s_):
            return _shrunk_line_split(a, h, prop, fixed, s_)
        fixed_k = gap_k = s_
    else:
        # 7.3 and older stretch by a whole percentage in integer 1/100 mm (editeng impedit3.cxx:
        # height * nStretchY / 100, the height itself cut to whole 1/100 mm); the SVG export rounds
        if fits(lambda n: n * fs):
            k = fs
        else:                        # what LibreOffice wrote is not what Impress draws (6.4): measure
            k = sum(dr / nom * c for nom, dr, c in rows) / float(sum(c for _n, _d, c in rows))
        pct = int(round(k * 100))
        if pct >= 100:               # not shrunk: the text engine leaves sizes and gaps alone
            if fs >= 1.0:
                return None          # nothing to change

            def size(n):
                return n
        else:
            def size(n, pct=pct):
                return int(int(n * 2540.0 / 72.0) * pct / 100) * 72.0 / 2540.0
        if pct <= 0 or not fits(size):
            return None

        def split(a, h, prop, fixed):
            return _line_split(a, h, prop, fixed)
        fixed_k = gap_k = min(pct, 100) / 100.0
    n_main = max(weights.items(), key=lambda kv: (kv[1], kv[0]))[0]
    d_main = size(n_main)
    kp = d_main / n_main
    mismatch = max(abs(n * kp - size(n)) for n in weights)
    return {"n": n_main, "d": d_main, "k": kp, "mismatch": mismatch, "fs": fs, "red": red,
            "size": size, "split": split, "fixed": fixed_k, "gap": gap_k}


def fix_autofit(pkg: Package, pairs_by_slide, para_sizes, rep: Report):
    """'Shrink text on overflow': PowerPoint does not shrink text when it opens a file - it draws it at the
    stored fontScale until the text is edited - and LibreOffice's export writes Impress's scale wrongly
    (6.4: 5 % where Impress draws 40 %) or before Impress's rounding to whole points (24.2 and newer).
    The scale Impress draws (SVG export) is written; lnSpcReduction is taken out (how PowerPoint applies it
    to paragraph gaps is not defined) and the line model (fix_text_layout) writes the spacing Impress
    gives the shrunk lines (pkg.autofit)."""
    info, fixed_boxes, mixed, new_xml = {}, [], [], {}
    newer_engine = _autofit_newer_engine(pkg.text(part) for part in pkg.slide_parts())
    for si, pairs in enumerate(pairs_by_slide):
        for o, p in pairs:
            if p["tag"] != "sp":
                continue
            part = p["part"]
            xml = new_xml.get(part) or pkg.text(part)
            span = shape_span(xml, p["id"], "sp")
            if not span:
                continue
            blk = xml[span[0]:span[1]]
            a = _autofit_analysis(blk, (para_sizes or {}).get(part), newer_engine)
            if not a:
                continue
            na = re.search(r"<a:normAutofit\b[^>]*>", blk)
            tag = na.group(0)
            new = re.sub(r'\s(?:fontScale|lnSpcReduction)="[^"]*"', "", tag)
            kv = int(round(a["k"] * 100000))
            if kv < 100000:
                new = new.replace("<a:normAutofit", '<a:normAutofit fontScale="%d"' % max(1000, kv), 1)
            if new != tag:
                blk = blk[:na.start()] + new + blk[na.end():]
                new_xml[part] = xml[:span[0]] + blk + xml[span[1]:]
            info[(part, p["id"])] = a
            if abs(a["n"] * a["fs"] - a["d"]) > 0.05:
                fixed_boxes.append("slide %d %s %.1f pt (LibreOffice wrote %.1f pt)"
                                   % (si + 1, elem_label(o, p), a["d"], a["n"] * a["fs"]))
            if a["mismatch"] > 0.25:
                mixed.append("slide %d %s" % (si + 1, elem_label(o, p)))
    for part, xml in new_xml.items():
        pkg.set_text(part, xml)
    pkg.autofit = info
    if fixed_boxes:
        rep.add("ok", "Autofit", "the text of %d 'Shrink text on overflow' box(es) is now stored at the size "
                "Impress shows it (PowerPoint draws the stored size and does not shrink text when it opens a "
                "file): %s" % (len(fixed_boxes), "; ".join(fixed_boxes)))
    if mixed:
        rep.add("info", "Autofit", "%s: text in several sizes - Impress rounds each shrunk size to whole points, "
                "PowerPoint scales them all by one factor, so the smaller or larger text may be a fraction of a "
                "point different" % ", ".join(mixed))


def fix_autogrow(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report):
    done = 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if o["kind"] != "text" or o["pclass"] or p["tag"] != "sp":
                continue
            if not odp_grows(doc, o["el"], "height"):
                continue
            if (doc.shape_prop(o["el"], "style", "shrink-to-fit") or "").lower() == "true":
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            if blk.count("<a:noAutofit/>") != 1:
                continue
            s = s[:span[0]] + blk.replace("<a:noAutofit/>", "<a:spAutoFit/>") + s[span[1]:]
            pkg.set_text(p["part"], s)
            done += 1
    if done:
        rep.add("ok", "Text boxes", "%d auto-growing text box(es) will keep growing while you type, "
                "as in Impress" % done)


# drawing classes of LibreOffice's SVG export -> the ODP elements they come from, in drawing order
# (a draw:path without curves is drawn as a polyline or polygon, so all of those form one family)
_DRAWN_FAMILY = {"LineShape": "line", "ConnectorShape": "connector", "EllipseShape": "ellipse",
                 "PolyLineShape": "poly", "PolyPolygonShape": "poly", "OpenBezierShape": "poly",
                 "ClosedBezierShape": "poly", "OpenFreeHandShape": "poly", "ClosedFreeHandShape": "poly",
                 "PolyLinePathShape": "poly", "PolyPolygonPathShape": "poly"}
_DRAWN_ELEMENTS = {"line": ("line",), "connector": ("connector",), "ellipse": ("circle", "ellipse"),
                   "poly": ("path", "polyline", "polygon", "regular-polygon")}


def odp_layout_boxes(lo, odp_path: str, workdir: str, slide_w=None):
    """Every object's box as LibreOffice lays the slides out: ({page name: [(x, y, w, h) EMU]},
    {page name: [((x, y, w, h), drawn)]} for the custom shapes in drawing order, {page name: [SVG path
    of each connector's route, in drawing order]}, {page name: [((x0, y0, x1, y1) ink box, font size)
    EMU of each bullet symbol]}, {page name: {paragraph text without white space: non-space characters
    on each of its lines, or None if the same text is broken in different ways}}, {page name: {paragraph
    text without white space: [[(piece of it, (r, g, b) Impress paints it in)] for each time the text
    is drawn, in drawing order]}}, {page name: {family of _DRAWN_FAMILY ('line', 'connector', 'poly',
    'ellipse'): [how Impress draws each line, connector, curve or ellipse, in drawing order:
    {'stroke': [SVG path of the line, shortened under its arrowheads], 'heads': [SVG path of each
    arrowhead], 'color': (r, g, b) of the line, 'head_colors': [(r, g, b)], 'other': True if anything
    else is drawn, 'paths': [every SVG path drawn for it, fill and shadow included]}]}}, {page name: [((x, y, w, h) EMU, size EMU of the main text or None) of each
    embedded object (formula, chart ...), in drawing order]}, {page name: {paragraph text without white
    space: [[(piece of it, font size in EMU Impress draws it at)] for each time the text is drawn]}}).
    Read from LibreOffice's SVG export, which formats the text first.  Needed because an
    auto-growing text box is stored with the size it had when the file was last saved (files
    written by scripts or opened with other fonts), while Impress recalculates it on opening."""
    svg = lo.convert(odp_path, "svg", os.path.join(workdir, "layout_svg"), timeout=300)
    with open(svg, "r", encoding="utf-8", errors="replace") as fh:
        s = fh.read()
    root = re.search(r"<svg\b[^>]*>", s)
    if not root:
        return {}, {}, {}, {}, {}, {}, {}, {}, {}
    vb = re.search(r'viewBox="\s*(-?[\d.]+)[\s,]+(-?[\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)\s*"', root.group(0))
    if not vb or float(vb.group(3)) <= 0:
        return {}, {}, {}, {}, {}, {}, {}, {}, {}
    unit = 360.0                                   # the SVG counts in 1/100 mm: the view box is the slide
    if slide_w and abs(float(vb.group(3)) * unit - slide_w) > 3600:
        return {}, {}, {}, {}, {}, {}, {}, {}, {}
    marks = []
    for m in re.finditer(r'<g\b[^>]*\bclass="Page"[^>]*>', s):
        nm = re.search(r'\booo:name="([^"]*)"', m.group(0))
        if nm:
            marks.append((m.start(), unescape_xml(nm.group(1))))
    marks.append((len(s), None))
    num = r'"(-?[\d.]+)"'
    box_re = re.compile(r'<rect class="BoundingBox"[^>]*?\sx=%s\s+y=%s\s+width=%s\s+height=%s' % (num, num, num, num))
    out, custom, routes, bullets, lines, colors, drawings, formulas = {}, {}, {}, {}, {}, {}, {}, {}
    sizes = {}
    # bullet symbols: one glyph outline per character (font units, y up), placed by translate + scale
    glyph_box = {}
    for m in re.finditer(r'<g id="bullet-char-template-(\d+)"\s+transform="scale\(([-\d.eE]+),\s*([-\d.eE]+)\)"'
                         r'[^>]*>\s*<path\b[^>]*\sd="([^"]*)"', s):
        try:
            pts = _svg_path_points(m.group(4))     # end and control points: a box that holds the glyph
            if pts:
                kx, ky = float(m.group(2)), float(m.group(3))
                xs, ys = [pt[0] * kx for pt in pts], [pt[1] * ky for pt in pts]
                glyph_box[m.group(1)] = (min(xs), min(ys), max(xs), max(ys))
        except (ValueError, IndexError, TypeError):
            continue
    bullet_re = re.compile(r'class="BulletChar"[^>]*>\s*<g transform="translate\(([-\d.]+),\s*([-\d.]+)\)"[^>]*>\s*'
                           r'<use transform="scale\(([-\d.]+),\s*([-\d.]+)\)"\s+xlink:href="#bullet-char-template-(\d+)"')
    shape_re = re.compile(r'<g\b[^>]*\bclass="(?:com\.sun\.star\.drawing\.)?CustomShape"[^>]*>')
    conn_re = re.compile(r'<g\b[^>]*\bclass="(?:com\.sun\.star\.drawing\.)?ConnectorShape"[^>]*>')
    line_re = re.compile(r'<g\b[^>]*\bclass="(?:com\.sun\.star\.drawing\.)?(%s)"[^>]*>' % "|".join(_DRAWN_FAMILY))
    path_re = re.compile(r'<path\b([^>]*?)\sd="([^"]*)"')
    any_g = re.compile(r'<g\b[^>]*\bclass="')
    ole_re = re.compile(r'<g\b[^>]*\bclass="(?:com\.sun\.star\.drawing\.)?OLE2(?:Shape)?"[^>]*>')
    drawn_re = re.compile(r'<(?:path|polygon|polyline|ellipse|circle|line|image|use)\b|<rect\b(?![^>]*BoundingBox)')
    for (a, name), (b, _) in zip(marks, marks[1:]):
        out[name] = [tuple(float(v) * unit for v in m.groups()) for m in box_re.finditer(s, a, b)]
        # custom shapes in drawing order: their box and whether LibreOffice drew any outline/fill
        lst = []
        for m in shape_re.finditer(s, a, b):
            nxt = any_g.search(s, m.end(), b)
            seg = s[m.end():nxt.start() if nxt else b]
            bb = box_re.search(seg)
            if bb:
                lst.append((tuple(float(v) * unit for v in bb.groups()), bool(drawn_re.search(seg))))
        custom[name] = lst
        # connectors in drawing order: the route Impress draws (shortened under arrowheads)
        rts = []
        for m in conn_re.finditer(s, a, b):
            nxt = any_g.search(s, m.end(), b)
            pm = re.search(r'<path\b[^>]*\sd="([^"]*)"', s[m.end():nxt.start() if nxt else b])
            rts.append(pm.group(1) if pm else None)
        routes[name] = rts
        # lines, connectors, curves, polylines and ellipses (arcs) as Impress draws them: the line,
        # then one filled outline per arrowhead
        drw = {fam: [] for fam in set(_DRAWN_FAMILY.values())}
        for m in line_re.finditer(s, a, b):
            nxt = any_g.search(s, m.end(), b)
            item = {"stroke": [], "heads": [], "color": None, "head_colors": [], "other": False, "paths": []}
            seg = s[m.end():nxt.start() if nxt else b]
            # transparency is drawn through a mask (6.4: a grey rectangle): its definition is no part
            seg = re.sub(r"<defs\b.*?</defs>", "", re.sub(r"<mask\b.*?</mask>", "", seg, flags=re.S), flags=re.S)
            for pm in path_re.finditer(seg):
                at = pm.group(1)
                item["paths"].append(pm.group(2))
                fm, sm_ = re.search(r'\bfill="([^"]*)"', at), re.search(r'\bstroke="([^"]*)"', at)
                fill, stroke = (fm.group(1) if fm else ""), (sm_.group(1) if sm_ else "")
                if fill == "none" and stroke not in ("", "none") and not item["heads"]:
                    item["stroke"].append(pm.group(2))
                    item["color"] = item["color"] or _svg_rgb(stroke)
                elif stroke == "none" and fill not in ("", "none"):
                    item["heads"].append(pm.group(2))
                    item["head_colors"].append(_svg_rgb(fill))
                else:
                    item["other"] = True              # anything else (shadow, text ...): not used
            drw[_DRAWN_FAMILY[m.group(1)]].append(item)
        drawings[name] = drw
        # formulas (and other embedded objects) in drawing order: their box and the size of their
        # main text as Impress draws it - the largest size of its letters, digits and relation signs
        # (big operators such as sum, integral and root are drawn larger, scripts and limits smaller)
        fl = []
        for m in ole_re.finditer(s, a, b):
            nxt = any_g.search(s, m.end(), b)
            seg = s[m.end():nxt.start() if nxt else b]
            bb = box_re.search(seg)
            main = []
            for tm in re.finditer(r"<text\b.*?</text>", seg, re.S):
                fs = re.search(r'font-size="([\d.]+)px"', tm.group(0))
                t = unescape_xml(re.sub(r"<[^>]+>", "", tm.group(0)).strip())
                if fs and (any(ch.isalnum() for ch in t) or set(t) & set("=+\u2212-\u00d7\u00b7<>\u2264\u2265"
                                                                         "\u2248\u2260\u2192\u21cc")):
                    main.append(float(fs.group(1)))
            if bb:
                fl.append((tuple(float(v) * unit for v in bb.groups()), max(main) * unit if main else None))
        formulas[name] = fl
        bl = []
        for m in bullet_re.finditer(s, a, b):
            gb = glyph_box.get(m.group(5))
            if gb:
                tx, ty, sx, sy = (float(v) for v in m.groups()[:4])
                xs, ys = (tx + sx * gb[0], tx + sx * gb[2]), (ty + sy * gb[1], ty + sy * gb[3])
                bl.append(((min(xs) * unit, min(ys) * unit, max(xs) * unit, max(ys) * unit), abs(sy) * unit))
        bullets[name] = bl
        # every paragraph's line breaks (non-space characters per line), by the paragraph's text
        by_text = {}
        for text, counts in _svg_text_lines(s[a:b]):
            if by_text.get(text, counts) != counts:
                counts = None                      # the same text broken differently: ambiguous
            by_text[text] = counts
        lines[name] = by_text
        by_text = {}
        for text, pieces in _svg_text_colors(s[a:b]):
            by_text.setdefault(text, []).append(pieces)
        colors[name] = by_text
        by_text = {}
        for text, pieces in _svg_text_sizes(s[a:b]):
            by_text.setdefault(text, []).append(pieces)
        sizes[name] = by_text
    return out, custom, routes, bullets, lines, colors, drawings, formulas, sizes


_SVG_TOK = re.compile(r"<tspan\b([^>]*?)(/?)>|</tspan>|<text\b[^>]*>|</text>|([^<]+)|<[^>]*>")


def _svg_text_lines(seg: str):
    """[(text without white space, (non-space characters on each line, ...))] for every paragraph of
    the text LibreOffice's SVG export draws in seg, in order.  A line is a baseline of the paragraph's
    largest text; raised and lowered (smaller) text belongs to the nearest one.  Paragraphs whose
    lines cannot be told apart this way are left out."""
    out, para, stack, y = [], None, [], None

    def num(attrs, name):
        m = re.search(r'\b%s="(-?[\d.]+)(?:px)?"' % name, attrs)
        return float(m.group(1)) if m else None

    def close_para(pr):
        if not pr or not pr["parts"]:
            return
        top = max(sz for sz, _y, _t in pr["parts"])
        bases = sorted({round(y_) for sz, y_, _t in pr["parts"] if sz >= 0.9 * top})
        if not bases:
            return
        counts = [0] * len(bases)
        for sz, y_, t in pr["parts"]:
            k = min(range(len(bases)), key=lambda j: abs(bases[j] - y_))
            if abs(bases[k] - y_) > 0.7 * top:
                return
            counts[k] += len("".join(t.split()))
        text = "".join("".join(t for _sz, _y, t in pr["parts"]).split())
        if text:
            out.append((text, tuple(counts)))

    for m in _SVG_TOK.finditer(seg):
        tok = m.group(0)
        if tok.startswith("<tspan"):
            attrs = m.group(1)
            cls = re.search(r'\bclass="([^"]*)"', attrs)
            cls = cls.group(1) if cls else ""
            if cls in ("TextParagraph", "ListItem"):
                close_para(para)
                para = {"size": num(attrs, "font-size") or 0.0, "parts": []}
            if cls == "TextPosition" and num(attrs, "y") is not None:
                y = num(attrs, "y")
            if not m.group(2):
                fs = num(attrs, "font-size")
                stack.append(fs if fs is not None else (stack[-1] if stack else None))
        elif tok == "</tspan>":
            if stack:
                stack.pop()
        elif tok.startswith("<text") or tok == "</text>":
            close_para(para)
            para, stack = None, []
        elif m.group(3) is not None and para is not None and stack and y is not None:
            t = unescape_xml(m.group(3))
            sz = stack[-1] or para["size"]
            if t and sz:
                para["parts"].append((sz, y, t))
    close_para(para)
    return out


def _svg_rgb(v):
    m = re.match(r"\s*rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)\s*$", v or "")
    if m:
        return tuple(min(255, int(x)) for x in m.groups())
    return _hex_rgb(v) if (v or "").strip().startswith("#") else None


def _svg_text_colors(seg: str):
    """[(text without white space, [(piece without white space, (r, g, b) or None)])] for every paragraph
    of the text LibreOffice's SVG export draws in seg: the colour Impress paints each piece of text in
    (an 'automatic' colour already decided, white or black, as Impress shows it)."""
    out, para, stack = [], None, []

    def close_para(pr):
        if pr and pr["parts"]:
            text = "".join(t for t, _c in pr["parts"])
            if text:
                out.append((text, pr["parts"]))

    for m in _SVG_TOK.finditer(seg):
        tok = m.group(0)
        if tok.startswith("<tspan"):
            attrs = m.group(1)
            cls = re.search(r'\bclass="([^"]*)"', attrs)
            if cls and cls.group(1) in ("TextParagraph", "ListItem"):
                close_para(para)
                para = {"parts": []}
            if not m.group(2):
                fm = re.search(r'\bfill="([^"]*)"', attrs)
                stack.append(_svg_rgb(fm.group(1)) if fm else (stack[-1] if stack else None))
        elif tok == "</tspan>":
            if stack:
                stack.pop()
        elif tok.startswith("<text") or tok == "</text>":
            close_para(para)
            para, stack = None, []
        elif m.group(3) is not None and para is not None and stack:
            t = "".join(unescape_xml(m.group(3)).split())
            if t:
                para["parts"].append((t, stack[-1]))
    close_para(para)
    return out


def _svg_text_sizes(seg: str):
    """[(text without white space, [(piece without white space, font size in EMU)])] for every paragraph
    of the text LibreOffice's SVG export draws in seg: the size Impress draws each piece of text at
    (for 'shrink text on overflow' boxes: after Impress has shrunk it)."""
    out, para, stack = [], None, []

    def close_para(pr):
        if pr and pr["parts"]:
            text = "".join(t for t, _z in pr["parts"])
            if text:
                out.append((text, pr["parts"]))

    for m in _SVG_TOK.finditer(seg):
        tok = m.group(0)
        if tok.startswith("<tspan"):
            attrs = m.group(1)
            cls = re.search(r'\bclass="([^"]*)"', attrs)
            if cls and cls.group(1) in ("TextParagraph", "ListItem"):
                close_para(para)
                fs = re.search(r'\bfont-size="([\d.]+)(?:px)?"', attrs)
                para = {"parts": [], "size": float(fs.group(1)) * 360.0 if fs else None}
            if not m.group(2):
                fs = re.search(r'\bfont-size="([\d.]+)(?:px)?"', attrs)
                stack.append(float(fs.group(1)) * 360.0 if fs else (stack[-1] if stack else None))
        elif tok == "</tspan>":
            if stack:
                stack.pop()
        elif tok.startswith("<text") or tok == "</text>":
            close_para(para)
            para, stack = None, []
        elif m.group(3) is not None and para is not None:
            t = "".join(unescape_xml(m.group(3)).split())
            z = (stack[-1] if stack else None) or para["size"]
            if t and z:
                para["parts"].append((t, z))
    close_para(para)
    return out


def unescape_xml(v: str) -> str:
    return (v.replace("&quot;", '"').replace("&apos;", "'").replace("&lt;", "<")
            .replace("&gt;", ">").replace("&amp;", "&"))


def odp_grows(doc: OdpDoc, el, which: str = "height") -> bool:
    """Does Impress resize this object to its text ('height' or 'width')?  A text box or custom shape
    whose file says nothing about it grows in height: Impress's default (measured the same on 6.4, 7.3,
    24.2 and 26.8: such a box saved 1 cm high is drawn and exported at the height of its text)."""
    v = doc.shape_prop(el, "draw", "auto-grow-" + which)
    if v is not None:
        return v.strip().lower() == "true"
    if which != "height":
        return False
    return el.tag == q("draw", "custom-shape") or \
        (el.tag == q("draw", "frame") and el.find(q("draw", "text-box")) is not None)


def odp_relaid_geoms(lo, odp_path: str, workdir: str, oslides):
    """{id(ODP element): (x, y, w, h, turn) EMU} as LibreOffice stores the object after opening the
    file and laying it out again: the ODP saved once more by the same LibreOffice (a third reading of
    the laid-out boxes, next to the SVG drawing and the PPTX export).  Only slides whose objects come
    back as the same kinds in the same order are read; anything doubtful is left out."""
    out = {}
    path = lo.convert(odp_path, "odp", os.path.join(workdir, "relaid"), timeout=300)
    doc2 = OdpDoc(path)
    try:
        slides2 = scan_odp(doc2)
    finally:
        doc2.zip.close()
    if len(slides2) != len(oslides):
        return out
    for sl, sl2 in zip(oslides, slides2):
        a, b = sl["elems"], sl2["elems"]
        if len(a) != len(b) or any(o["el"].tag != o2["el"].tag or o["kind"] != o2["kind"] or o["depth"] != o2["depth"]
                                   or (o["name"] and o2["name"] and o["name"] != o2["name"])
                                   for o, o2 in zip(a, b)):
            continue
        for o, o2 in zip(a, b):
            if o2.get("geom"):
                out[id(o["el"])] = o2["geom"]
    return out


def apply_layout_boxes(doc: OdpDoc, oslides, boxes, rep: Report, pairs=None, relaid=None):
    """Give auto-growing text boxes the size Impress shows (see odp_layout_boxes).  Only a box
    that matches exactly one laid-out box - same width (or height) and the same anchored edge -
    is changed, so a doubtful match never moves anything.  The SVG export's bounding box is the
    drawing's extent plus half the line on each side, counted inclusively (one 0.01 mm step more):
    taken off again, a box without a line comes back exactly.  Boxes turned by a quarter, half or
    three-quarter turn are measured through their turned extent.  pairs: the ODP elements paired with
    LibreOffice's own export, which writes the box as it laid it out on opening - a second, independent
    reading.  A size is only taken when both readings agree: a box without a line gets the drawing's
    exact size, others the export's.  Where the drawing reaches beyond the box (a callout's tail),
    relaid - the boxes of the ODP saved once more by the same LibreOffice (odp_relaid_geoms) - must
    agree with the export instead."""
    tol = 3 * 360.0                                     # 0.03 mm: the SVG rounds to 0.01 mm
    step = 360.0                                        # the SVG's inclusive count adds one 0.01 mm step
    changed = []
    exported = {}
    for slide_pairs in pairs or []:
        for o_, p_ in slide_pairs:
            if p_.get("geom") and not p_.get("turned_group"):
                exported[id(o_["el"])] = p_["geom"]

    def close(a, b):
        return abs(a - b) <= tol

    def axis_ok(o0, osz, t0, tsz, grows):
        if not grows:
            return close(o0, t0) and close(osz, tsz)
        return close(o0, t0) or close(o0 + osz, t0 + tsz) or close(o0 + osz / 2, t0 + tsz / 2)

    for si, sl in enumerate(oslides):
        page = sl.get("page")
        cands = boxes.get(ga(page, "draw", "name")) if page is not None else None
        if not cands:
            continue
        for o in sl["elems"]:
            g = o.get("geom")
            if o["kind"] not in ("text", "shape") or not g:
                continue
            quarter = round((g[4] % 360.0) / 90.0) % 4
            if abs((g[4] % 360.0) - 90.0 * round((g[4] % 360.0) / 90.0)) > 0.01:
                continue                                # turned at another angle: its extent is not its box
            gh, gw = odp_grows(doc, o["el"], "height"), odp_grows(doc, o["el"], "width")
            if not (gh or gw) or (doc.shape_prop(o["el"], "style", "shrink-to-fit") or "").lower() == "true":
                continue
            if not (o.get("text") or "").strip() and not o.get("placeholder"):
                continue                                # nothing to grow to: its stored size is what is drawn
            o["autogrow"] = True
            x, y, w, h = g[:4]
            side = quarter % 2 == 1                     # a quarter turn: width and height swap on the slide
            cx, cy = x + w / 2.0, y + h / 2.0
            ew, eh = (h, w) if side else (w, h)         # the turned extent on the slide
            ex, ey = cx - ew / 2.0, cy - eh / 2.0
            egw, egh = (gh, gw) if side else (gw, gh)   # which extent grows
            hits = []
            for bx, by, bw, bh in cands:
                bw, bh = bw - step, bh - step
                # a box with an outline is drawn half the line width larger on every side
                infl = (ey - by) if egw and not egh else (0.0 if egw else ex - bx)
                if not (-tol <= infl <= 72000):
                    continue
                infl = max(infl, 0.0)
                tx, ty, tw, th = bx + infl, by + infl, bw - 2 * infl, bh - 2 * infl
                if axis_ok(ex, ew, tx, tw, egw) and axis_ok(ey, eh, ty, th, egh):
                    if not egw:
                        tx, tw = ex, ew                 # the axis that does not grow keeps its exact values
                    if not egh:
                        ty, th = ey, eh
                    hits.append((tx, ty, tw, th))
            ex_ = exported.get(id(o["el"]))
            if ex_ is not None and abs(ex_[2] - w) <= 360.5 and abs(ex_[3] - h) <= 360.5:
                o["layout_ok"] = True                   # laid out at its stored size: the stored box holds
                continue
            found = None
            if len(hits) == 1:
                tx, ty, tw, th = hits[0]
                nw, nh = (th, tw) if side else (tw, th)     # back to the unturned box
                ncx, ncy = tx + tw / 2.0, ty + th / 2.0
                nx, ny = ncx - nw / 2.0, ncy - nh / 2.0
                if ex_ is not None and max(abs(nx - ex_[0]), abs(ny - ex_[1]), abs(nw - ex_[2]),
                                           abs(nh - ex_[3])) <= tol:
                    found = (nx, ny, nw, nh)
                    if (doc.shape_prop(o["el"], "draw", "stroke") or "solid") != "none" or o["kind"] != "text":
                        found = tuple(ex_[:4])          # a drawn line widens the drawing by a rounded amount
            rl = (relaid or {}).get(id(o["el"]))
            if found is None and ex_ is not None and rl is not None and \
                    max(abs(rl[k] - ex_[k]) for k in range(4)) <= 360.5:
                # the drawing reaches beyond the box (a callout's tail) or was not matched, but
                # LibreOffice's export and its own re-saved file agree on the laid-out box
                found = tuple(ex_[:4])
            if found is None:
                continue                                # the readings disagree: size not known
            nx, ny, nw, nh = found
            d = max(abs(x - nx), abs(y - ny), abs(w - nw), abs(h - nh))
            if d > GEOM_FIX_MAX_EMU:
                continue
            o["layout_ok"] = True
            if d <= GEOM_TOLERANCE_EMU:
                continue
            o["geom_stored"] = g
            o["geom"] = (nx, ny, nw, nh, g[4])
            changed.append("slide %d %s (%s)" % (si + 1, elem_label(o), mm(d)))
    if changed:
        rep.add("ok", "Text boxes", "%d auto-growing text box(es) were saved in the ODP with an outdated size; "
                "Impress recalculates it when the file opens, and the PPTX now gets the size Impress shows: %s"
                % (len(changed), "; ".join(changed)))


# Footer fields (footer text, date, slide number) are drawn from the master page in Impress and
# switched on per slide; PowerPoint shows them only where the slide has its own placeholder.
# LibreOffice 6.4 writes none of these placeholders on the slides.
FOOTER_CLASSES = (("footer", "ftr", "display-footer", "use-footer-name"),
                  ("date-time", "dt", "display-date-time", "use-date-time-name"),
                  ("page-number", "sldNum", "display-page-number", None))
FOOTER_WORD = {"ftr": "footer text", "dt": "date", "sldNum": "slide number"}


def odp_footer_items(doc: OdpDoc, page):
    """{'ftr': text, 'dt': text or None (current date), 'sldNum': True} for the footer fields that
    Impress shows on this slide."""
    out = {}
    if page is None or doc.styles is None:
        return out
    mname = ga(page, "draw", "master-page-name")
    master = None
    for m in doc.styles.iter(q("style", "master-page")):
        if ga(m, "style", "name") == mname:
            master = m
            break
    if master is None:
        return out
    classes = {ga(f, "presentation", "class") for f in master.iter(q("draw", "frame"))}
    decls = {}
    for tag in ("footer-decl", "date-time-decl"):
        for d in doc.content.iter(q("presentation", tag)):
            decls[(tag, ga(d, "presentation", "name"))] = (ga(d, "presentation", "source", "fixed"),
                                                           "".join(d.itertext()))
    for cls, ph, disp, use in FOOTER_CLASSES:
        if cls not in classes or (doc.page_prop(page, "presentation", disp) or "").lower() != "true":
            continue
        if ph == "sldNum":
            out[ph] = True
            continue
        d = decls.get(("footer-decl" if ph == "ftr" else "date-time-decl", ga(page, "presentation", use)))
        if not d:
            continue
        if ph == "dt" and d[0] == "current":
            out[ph] = None
        elif d[1].strip():
            out[ph] = d[1]
    return out


def _footer_block(src: str, ph: str, value, nid: int, number: int):
    """A slide placeholder made from the layout/master placeholder `src`, showing `value`."""
    import uuid
    blk = re.sub(r"<p:cNvPr\b[^>]*?(/?)>", lambda m: '<p:cNvPr id="%d" name="PlaceHolder %d"%s>'
                 % (nid, nid, m.group(1)), src, count=1)
    tb = re.search(r"<p:txBody>.*?</p:txBody>", blk, re.S)
    if not tb:
        return None
    body = tb.group(0)
    para = re.search(r"<a:p>.*?</a:p>|<a:p/>", body, re.S)
    if not para:
        return None
    px = para.group(0)
    ppr = re.match(r"<a:p>\s*(<a:pPr\b[^>]*/>|<a:pPr\b[^>]*>.*?</a:pPr>)", px, re.S)
    rpr = re.search(r"<a:rPr\b[^>]*/>|<a:rPr\b[^>]*>.*?</a:rPr>", px, re.S)
    end = re.search(r"<a:endParaRPr\b[^>]*/>|<a:endParaRPr\b[^>]*>.*?</a:endParaRPr>", px, re.S)
    rpr = rpr.group(0) if rpr else ""
    if ph == "sldNum":
        run = '<a:fld id="{%s}" type="slidenum">%s<a:t>%d</a:t></a:fld>' % (
            str(uuid.uuid4()).upper(), rpr, number)
    elif ph == "dt" and value is None:
        run = '<a:fld id="{%s}" type="datetime1">%s<a:t>%s</a:t></a:fld>' % (
            str(uuid.uuid4()).upper(), rpr, time.strftime("%m/%d/%Y").lstrip("0").replace("/0", "/"))
    else:
        run = "<a:r>%s<a:t>%s</a:t></a:r>" % (rpr, xml_escape(value))
    newp = "<a:p>%s%s%s</a:p>" % (ppr.group(1) if ppr else "", run, end.group(0) if end else "")
    body = body[:para.start()] + newp + "</p:txBody>"
    return blk[:tb.start()] + body + blk[tb.end():]


def _ph_source(xml: str, ph: str):
    m = re.search(r'<p:sp>(?:(?!</p:sp>).)*?<p:ph\b[^>]*\btype="%s"[^>]*/>.*?</p:sp>' % ph, xml or "", re.S)
    return m.group(0) if m else None


def _add_rpr_props(rpr: str, sz, latin) -> str:
    """A run-properties tag with sz and <a:latin> added where it has none of its own."""
    m = re.match(r"<a:(rPr|endParaRPr)\b([^>]*?)(/?)>", rpr)
    if not m:
        return rpr
    tag, attrs, empty = m.groups()
    if sz and not re.search(r'\bsz="', attrs):
        attrs += ' sz="%s"' % sz
    inner = "" if empty else rpr[m.end():rpr.rfind("</a:%s>" % tag)]
    if latin and "<a:latin" not in inner:
        k = re.search(r"<a:(?:ea|cs|sym|hlinkClick|hlinkMouseOver|rtl|extLst)\b", inner)
        k = k.start() if k else len(inner)
        inner = inner[:k] + '<a:latin typeface="%s"/>' % latin + inner[k:]
    return "<a:%s%s>%s</a:%s>" % (tag, attrs, inner, tag) if inner else "<a:%s%s/>" % (tag, attrs)


def fix_footer_props(pkg: Package):
    """LibreOffice writes the slide's date / footer / slide-number fields as bare text: size, font, margins
    and anchoring are only inherited from the master. Written out on the slide (same values, so nothing
    changes by itself), the text-layout repair can place their text where Impress draws it - without them
    it cannot measure the text and PowerPoint's line model puts it about 1.5 pt lower."""
    n = 0
    for part in pkg.slide_parts():
        s = pkg.text(part)
        sources = []
        for lay in pkg.related(part, "/slideLayout"):
            sources.append(pkg.text(lay))
            sources += [pkg.text(m) for m in pkg.related(lay, "/slideMaster")]

        def one(mm):
            blk = mm.group(0)
            ph = re.search(r'<p:ph\b[^>]*\btype="(dt|ftr|sldNum)"', blk).group(1)
            inh_body, sz, latin = {}, None, None
            for src in (_ph_source(x, ph) for x in sources):
                if not src:
                    continue
                bp = re.search(r"<a:bodyPr\b([^>]*?)/?>", src)
                for a in ("lIns", "tIns", "rIns", "bIns", "anchor"):
                    v = _attr(bp.group(1), a) if bp else None
                    if v is not None and a not in inh_body:
                        inh_body[a] = v
                l1 = re.search(r"<a:lvl1pPr\b(?:[^>]*[^/>])?>(.*?)</a:lvl1pPr>", src, re.S)
                d = re.search(r"<a:defRPr\b([^>]*?)(/>|>(.*?)</a:defRPr>)", l1.group(1), re.S) if l1 else None
                if d:
                    sz = sz or _attr(d.group(1), "sz")
                    lt = re.search(r'<a:latin\b[^>]*\btypeface="([^"]*)"', d.group(3) or "")
                    latin = latin or (lt.group(1) if lt else None)
            out = blk
            bp = re.search(r"<a:bodyPr\b([^>]*?)(/?)>", out)
            if bp:
                attrs = bp.group(1)
                for a in ("lIns", "tIns", "rIns", "bIns", "anchor"):
                    if a in inh_body and not re.search(r'\b%s="' % a, attrs):
                        attrs += ' %s="%s"' % (a, inh_body[a])
                out = out[:bp.start()] + "<a:bodyPr%s%s>" % (attrs, bp.group(2)) + out[bp.end():]
            if sz or latin:     # runs and fields without properties of their own get an empty set first
                out = re.sub(r"<a:r>(?!\s*<a:rPr\b)", "<a:r><a:rPr/>", out)
                out = re.sub(r"(<a:fld\b[^>]*[^/]>)(?!\s*<a:rPr\b)", r"\1<a:rPr/>", out)
            out = re.sub(r"<a:(rPr|endParaRPr)\b[^>]*/>|<a:(rPr|endParaRPr)\b[^>]*>.*?</a:\2>",
                         lambda r: _add_rpr_props(r.group(0), sz, latin), out, flags=re.S)
            return out
        s2 = _FOOTER_SP_RE.sub(one, s)
        if s2 != s:
            pkg.set_text(part, s2)
            n += 1
    return n


def fix_footers(pkg: Package, doc: OdpDoc, oslides, rep: Report):
    added = []
    for si, (part, sl) in enumerate(zip(pkg.slide_parts(), oslides)):
        items = odp_footer_items(doc, sl.get("page"))
        if not items:
            continue
        s = pkg.text(part)
        have = set(re.findall(r'<p:ph\b[^>]*\btype="(dt|ftr|sldNum)"', s))
        missing = [t for t in ("dt", "ftr", "sldNum") if t in items and t not in have]
        if not missing or "</p:spTree>" not in s:
            continue
        sources = []
        for lay in pkg.related(part, "/slideLayout"):
            sources.append(pkg.text(lay))
            sources += [pkg.text(m) for m in pkg.related(lay, "/slideMaster")]
        nid = max([int(x) for x in re.findall(r'<p:cNvPr\s+id="(\d+)"', s)] + [1]) + 1
        blocks = []
        for ph in missing:
            src = None
            for x in sources:
                m = re.search(r'<p:sp>(?:(?!</p:sp>).)*?<p:ph\b[^>]*\btype="%s"[^>]*/>.*?</p:sp>' % ph, x, re.S)
                if m:
                    src = m.group(0)
                    break
            blk = _footer_block(src, ph, items[ph], nid, si + 1) if src else None
            if blk:
                blocks.append(blk)
                added.append("slide %d %s" % (si + 1, FOOTER_WORD[ph]))
                nid += 1
        if blocks:
            k = s.rfind("</p:spTree>")
            pkg.set_text(part, s[:k] + "".join(blocks) + s[k:])
    if added:
        n_sl = len({a.split(" ")[1] for a in added})
        rep.add("ok", "Footers", "%d footer field(s) put back on %d slide(s) (LibreOffice left out the footer "
                "text, date or slide number that Impress shows there)" % (len(added), n_sl))
    moved = 0
    for part in pkg.slide_parts():
        s = pkg.text(part)
        s2 = _footers_to_back(s)
        if s2 != s:
            pkg.set_text(part, s2)
            moved += 1
    if moved:
        rep.add("ok", "Footers", "footer text, date and slide number drawn behind the slide's own content on %d "
                "slide(s), as Impress draws them (PowerPoint would draw them on top of anything covering "
                "them)" % moved)


_FOOTER_SP_RE = re.compile(r'<p:sp\b[^>]*>(?:(?!<p:sp\b).)*?<p:ph\b[^>]*\btype="(?:dt|ftr|sldNum)"'
                           r'(?:(?!<p:sp\b).)*?</p:sp>', re.S)


def _footers_to_back(s: str) -> str:
    """Slide XML with its date / footer / slide-number placeholders first in the shape tree, i.e. behind
    every other shape (Impress draws them on the master page, below the slide's content)."""
    t = s.find("<p:spTree>")
    if t < 0:
        return s
    g = re.compile(r"<p:grpSpPr\b[^>]*/>|</p:grpSpPr>").search(s, t)
    if not g:
        return s
    blocks = []
    for m in _FOOTER_SP_RE.finditer(s, g.end()):
        before = s[:m.start()]
        if len(re.findall(r"<p:grpSp[\s>]", before)) != before.count("</p:grpSp>"):
            continue                                   # inside a group: leave it alone
        blocks.append(m)
    if not blocks:
        return s
    out, last = [], g.end()
    for m in blocks:
        out.append(s[last:m.start()])
        last = m.end()
    out.append(s[last:])
    return s[:g.end()] + "".join(m.group(0) for m in blocks) + "".join(out)


def compare_footers(doc: OdpDoc, oslides, pkg: Package):
    """(found, expected, problems) for the footer fields Impress shows on each slide."""
    n = ok = 0
    probs = []
    for si, (part, sl) in enumerate(zip(pkg.slide_parts(), oslides)):
        items = odp_footer_items(doc, sl.get("page"))
        if not items:
            continue
        s = pkg.text(part)
        for ph, val in items.items():
            n += 1
            m = re.search(r'<p:sp>(?:(?!</p:sp>).)*?<p:ph\b[^>]*\btype="%s"[^>]*/>.*?</p:sp>' % ph, s, re.S)
            txt = unescape_xml("".join(re.findall(r"<a:t>([^<]*)</a:t>", m.group(0)))) if m else None
            if m and (ph != "ftr" and not (ph == "dt" and val) or (txt or "").strip() == val.strip()):
                ok += 1
            elif m:
                probs.append("slide %d: %s reads '%s' instead of '%s'" % (si + 1, FOOTER_WORD[ph], txt, val))
            else:
                probs.append("slide %d: the %s%s is missing" % (
                    si + 1, FOOTER_WORD[ph], " ('%s')" % val if isinstance(val, str) else ""))
    return ok, n, probs


# A custom shape stored with only a type name (no outline), whose type this LibreOffice has no
# built-in definition for, is drawn as nothing but its text in Impress; LibreOffice's export then
# guesses an outline (a rectangle, a pie ...).  Seen in files written by scripts.
EMPTY_GEOM = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
              '<a:pathLst/></a:custGeom>')


def fix_undrawn_shapes(pkg: Package, doc: OdpDoc, oslides, pairs_by_slide, custom, rep: Report):
    done = []
    tol = 3 * 360.0
    for si, (sl, slide_pairs) in enumerate(zip(oslides, pairs_by_slide)):
        page = sl.get("page")
        lst = custom.get(ga(page, "draw", "name")) if page is not None else None
        if not lst:
            continue
        cs = []

        def walk(el):
            for ch in el:
                if ch.tag == q("presentation", "notes"):
                    continue
                if ch.tag == q("draw", "custom-shape"):
                    cs.append(ch)
                walk(ch)
        walk(page)
        if len(cs) != len(lst):
            continue                      # not sure which is which: change nothing on this slide
        drawn = {id(el): (bb, d) for el, (bb, d) in zip(cs, lst)}
        for o, p in slide_pairs:
            if o["kind"] != "shape" or p["tag"] != "sp" or id(o["el"]) not in drawn or not o["geom"]:
                continue
            eg = o["el"].find(q("draw", "enhanced-geometry"))
            if eg is None or ga(eg, "draw", "enhanced-path") or not ga(eg, "draw", "type"):
                continue
            bb, d = drawn[id(o["el"])]
            x, y, w, h = o["geom"][:4]
            if d or not (bb[0] >= x - tol and bb[1] >= y - tol and bb[0] + bb[2] <= x + w + tol
                         and bb[1] + bb[3] <= y + h + tol):
                continue                  # drawn, or its text box is not inside it: leave it
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            g = re.search(r"<a:prstGeom\b.*?</a:prstGeom>|<a:prstGeom\b[^>]*/>|<a:custGeom>.*?</a:custGeom>", blk, re.S)
            if not g or g.group(0) == EMPTY_GEOM:
                continue
            blk = blk[:g.start()] + EMPTY_GEOM + blk[g.end():]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            done.append("slide %d '%s' (%s)" % (si + 1, o["name"] or p["name"], ga(eg, "draw", "type")))
    if done:
        rep.add("ok", "Shapes", "%d shape(s) whose type Impress cannot draw (it shows only their text) no longer get "
                "an outline LibreOffice guessed: %s" % (len(done), "; ".join(done)))


# LibreOffice 6.4 writes a table cell's vertical alignment only on the cell's text body, which
# PowerPoint ignores for table cells; PowerPoint reads it from a:tcPr/@anchor (default: top).
def fix_table_anchor(pkg: Package, rep: Report):
    done = 0
    for part in pkg.slide_parts():
        s = pkg.text(part)
        if "<a:tbl>" not in s:
            continue

        def one(mc):
            nonlocal done
            cell = mc.group(0)
            bp = re.search(r"<a:bodyPr\b[^>]*>", cell)
            tp = re.search(r"<a:tcPr\b([^>]*?)(/?)>", cell)
            anchor = _attr(bp.group(0), "anchor") if bp else None
            if anchor not in ("ctr", "b") or (tp and _attr(tp.group(0), "anchor")):
                return cell
            done += 1
            if not tp:                                  # a:tcPr follows the text body
                k = cell.rfind("</a:txBody>")
                if k < 0:
                    return cell
                k += len("</a:txBody>")
                return cell[:k] + '<a:tcPr anchor="%s"/>' % anchor + cell[k:]
            return cell[:tp.start()] + '<a:tcPr anchor="%s"%s%s>' % (anchor, tp.group(1), tp.group(2)) + cell[tp.end():]
        s2 = re.sub(r"<a:tc\b[^>]*(?<!/)>.*?</a:tc>", one, s, flags=re.S)
        if s2 != s:
            pkg.set_text(part, s2)
    if done:
        rep.add("ok", "Tables", "vertical alignment (centre/bottom) of %d table cell(s) written where PowerPoint "
                "reads it (it would otherwise put their text at the top)" % done)


# LibreOffice 6.4 writes its own names ("TextShape 3") instead of the names given in Impress;
# PowerPoint shows the names in its Selection Pane and Animation Pane.
def fix_names(pkg: Package, pairs_by_slide, rep: Report):
    done = 0
    for slide_pairs in pairs_by_slide:
        onames = {o["name"] for o, _ in slide_pairs if o["name"]}
        for o, p in slide_pairs:
            if not o["name"] or p["name"] == o["name"] or p["name"] in onames:
                continue
            og, pg = o.get("geom"), p.get("geom")
            if og and pg and max(abs(og[i] - pg[i]) for i in range(4)) > 360000:
                continue                          # more than 1 cm apart: not sure it is the same object
            s = pkg.text(p["part"])
            ms = list(re.finditer(r'<p:cNvPr\s+id="%d"[^>]*>' % p["id"], s))
            if len(ms) != 1:
                continue
            tag = ms[0].group(0)
            val = xml_escape(o["name"], {'"': "&quot;"})
            if re.search(r'\sname="[^"]*"', tag):
                tag2 = re.sub(r'(\sname=")[^"]*(")', lambda m: m.group(1) + val + m.group(2), tag, count=1)
            else:
                tag2 = tag.replace('id="%d"' % p["id"], 'id="%d" name="%s"' % (p["id"], val), 1)
            pkg.set_text(p["part"], s[:ms[0].start()] + tag2 + s[ms[0].end():])
            p["name"] = o["name"]
            done += 1
    if done:
        rep.add("ok", "Names", "%d object name(s) given back (LibreOffice had replaced them with its own, "
                "e.g. 'TextShape 3'); PowerPoint shows them in its Selection and Animation panes" % done)


# Classic Impress drawing objects (not text boxes, not the newer "basic shapes") never wrap their
# text in Impress: a long line simply runs past the outline.  PowerPoint would wrap it.
LEGACY_TEXT_TAGS = ("rect", "ellipse", "circle", "polygon", "polyline", "path", "regular-polygon", "caption")


def _set_attr(tag_xml: str, name: str, value: str) -> str:
    """Set (or replace) one attribute in a start tag such as '<a:bodyPr ...>'."""
    if re.search(r'\s%s="[^"]*"' % re.escape(name), tag_xml):
        return re.sub(r'(\s%s=")[^"]*(")' % re.escape(name), lambda m: m.group(1) + value + m.group(2),
                      tag_xml, count=1)
    end = len(tag_xml) - (2 if tag_xml.endswith("/>") else 1)
    return tag_xml[:end] + ' %s="%s"' % (name, value) + tag_xml[end:]


def _hex_rgb(v):
    v = (v or "").strip().lstrip("#")
    return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4)) if re.match(r"^[0-9a-fA-F]{6}$", v) else None


def theme_colors(pkg: Package, slide_part: str):
    """{scheme name: (r, g, b)} for a slide, following its master's colour map (bg1 -> lt1 ...)."""
    lay = pkg.related(slide_part, "/slideLayout")
    mas = pkg.related(lay[0], "/slideMaster") if lay else []
    th = pkg.related(mas[0], "/theme") if mas else []
    if not th:
        return {}
    root = ET.fromstring(pkg.parts[th[0]])
    cols = {}
    cs = root.find(".//" + q("a", "clrScheme"))
    for c in (cs if cs is not None else []):
        v = c.find(q("a", "srgbClr"))
        rgb = _hex_rgb(v.get("val")) if v is not None else None
        if rgb is None:
            v = c.find(q("a", "sysClr"))
            rgb = _hex_rgb(v.get("lastClr")) if v is not None else None
        if rgb:
            cols[local(c.tag)] = rgb
    cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    m = ET.fromstring(pkg.parts[mas[0]]).find(q("p", "clrMap"))
    if m is not None:
        cmap.update({k: v for k, v in m.attrib.items() if k in cmap})
    for k, v in cmap.items():
        if v in cols:
            cols[k] = cols[v]
    return cols


def scheme_rgb(val, mods, cols):
    """RGB PowerPoint shows for <a:schemeClr val=...> with lumMod/lumOff; None if other modifiers are used."""
    rgb = cols.get(val)
    if rgb is None:
        return None
    h, l, s_ = colorsys.rgb_to_hls(*[c / 255.0 for c in rgb])
    for n, v in mods:
        if n == "lumMod":
            l *= v / 100000.0
        elif n == "lumOff":
            l += v / 100000.0
        elif n != "alpha":
            return None
    l = min(1.0, max(0.0, l))
    return tuple(int(round(c * 255)) for c in colorsys.hls_to_rgb(h, l, s_))


_SCHEME_RE = re.compile(r'<a:schemeClr val="(\w+)"\s*(?:/>|>(.*?)</a:schemeClr>)', re.S)


def _fix_scheme_in(seg, want, cols):
    """Replace the first schemeClr in seg by want (r, g, b) if it shows another colour."""
    m = _SCHEME_RE.search(seg)
    if not m or want is None:
        return seg, False
    mods = [(n, int(v)) for n, v in re.findall(r'<a:(\w+) val="(-?\d+)"\s*/>', m.group(2) or "")]
    shown = scheme_rgb(m.group(1), mods, cols)
    if shown is None or max(abs(a - b) for a, b in zip(shown, want)) <= 3:
        return seg, False
    alpha = "".join(re.findall(r'<a:alpha val="\d+"\s*/>', m.group(2) or ""))
    hexv = "%02X%02X%02X" % tuple(want)
    new = '<a:srgbClr val="%s">%s</a:srgbClr>' % (hexv, alpha) if alpha else '<a:srgbClr val="%s"/>' % hexv
    return seg[:m.start()] + new + seg[m.end():], True


def fix_theme_colors(pkg: Package, doc: OdpDoc, pairs, rep: Report):
    """LibreOffice 7.6+ keeps a 'theme colour' link next to each colour. When the two disagree (the colour
    was changed by a macro, another program or an older version), Impress shows the plain colour but the
    PPTX export writes the theme colour - write the colour Impress shows instead."""
    n = 0
    for sl in pairs:
        by_part = {}
        for o, p in sl:
            if p["tag"] in ("sp", "cxnSp", "pic") and o["kind"] in ("shape", "text", "line", "connector", "frame",
                                                                    "image", "media"):
                by_part.setdefault(p["part"], []).append((o, p))
        for part, lst in by_part.items():
            cols = theme_colors(pkg, part)
            if not cols:
                continue
            xml = pkg.text(part)
            orig = xml
            for o, p in lst:
                span = shape_span(xml, p["id"], p["tag"])
                if not span:
                    continue
                seg = xml[span[0]:span[1]]
                sp0, sp1 = seg.find("<p:spPr"), seg.find("</p:spPr>")
                if sp0 < 0 or sp1 < 0:
                    continue
                sppr = seg[sp0:sp1]
                ln = sppr.find("<a:ln")
                fill_part, line_part = (sppr[:ln], sppr[ln:]) if ln >= 0 else (sppr, "")
                el, changed = o["el"], False
                if (doc.shape_prop(el, "draw", "fill") or "solid") == "solid" and "<a:solidFill>" in fill_part:
                    fill_part, c1 = _fix_scheme_in(fill_part, _hex_rgb(doc.shape_prop(el, "draw", "fill-color")), cols)
                    changed |= c1
                if line_part and (doc.shape_prop(el, "draw", "stroke") or "solid") != "none":
                    lp_end = line_part.find("</a:ln>")
                    head = line_part[:lp_end] if lp_end >= 0 else line_part
                    if "<a:solidFill>" in head:
                        head2, c2 = _fix_scheme_in(head, _hex_rgb(doc.shape_prop(el, "svg", "stroke-color")), cols)
                        if c2:
                            line_part = head2 + line_part[len(head):]
                            changed = True
                if changed:
                    seg = seg[:sp0] + fill_part + line_part + seg[sp1:]
                    xml = xml[:span[0]] + seg + xml[span[1]:]
                    n += 1
            if xml != orig:
                pkg.set_text(part, xml)
    n_cells = 0
    for sl in pairs:
        for o, p in sl:
            if o["kind"] != "table" or p["tag"] != "graphicFrame" or o.get("table") is None:
                continue
            cols = theme_colors(pkg, p["part"])
            if not cols:
                continue
            fills = odp_cell_fills(doc, o["table"])
            xml = pkg.text(p["part"])
            span = shape_span(xml, p["id"], "graphicFrame")
            if not span:
                continue
            seg = xml[span[0]:span[1]]
            out, last, r = [], 0, -1
            for mrow in re.finditer(r"<a:tr\b[^>]*>.*?</a:tr>", seg, re.S):
                r += 1
                row = mrow.group(0)
                parts_, lr = [], 0
                for ci, mc in enumerate(re.finditer(r"<a:tc\b[^>]*(?<!/)>.*?</a:tc>", row, re.S)):
                    want = fills.get((r, ci))
                    tc = mc.group(0)
                    tp = re.search(r"<a:tcPr\b[^>]*>(.*?)</a:tcPr>", tc, re.S)
                    if not want or not tp or "<a:schemeClr" not in tp.group(1):
                        continue
                    inner = tp.group(1)
                    cut = min([k for k in (inner.find("<a:solidFill>"),) if k >= 0] or [-1])
                    if cut < 0:
                        continue
                    head, c1 = _fix_scheme_in(inner[cut:], want, cols)
                    if not c1:
                        continue
                    tc2 = tc[:tp.start(1)] + inner[:cut] + head + tc[tp.end(1):]
                    parts_.append(row[lr:mc.start()] + tc2)
                    lr = mc.end()
                    n_cells += 1
                if parts_:
                    out.append(seg[last:mrow.start()] + "".join(parts_) + row[lr:])
                    last = mrow.end()
            if out:
                seg2 = "".join(out) + seg[last:]
                pkg.set_text(p["part"], xml[:span[0]] + seg2 + xml[span[1]:])
    if n or n_cells:
        rep.add("ok", "Colours", "%s carried an outdated theme-colour link: they now have the colour Impress "
                "shows (LibreOffice's export would have used the theme colour)" % " and ".join(
                    x for x in ("%d object(s)" % n if n else "", "%d table cell(s)" % n_cells if n_cells else "") if x))


def odp_cell_fills(doc: OdpDoc, tbl):
    """{(row, col): (r, g, b)} for table cells with a solid fill colour of their own."""
    def fill_of(name):
        seen = set()
        while name and name not in seen:
            seen.add(name)
            st = doc.st.get(("table-cell", name))
            if st is None:
                return None
            for pr in st:
                if local(pr.tag) == "graphic-properties":
                    if (ga(pr, "draw", "fill") or "solid") == "none":
                        return None
                    v = ga(pr, "draw", "fill-color")
                    if v:
                        return _hex_rgb(v)
            name = ga(st, "style", "parent-style-name")
        return None
    out, r = {}, 0
    for row in tbl.iter(q("table", "table-row")):
        rrep = min(_int(ga(row, "table", "number-rows-repeated")), 500)
        dflt = ga(row, "table", "default-cell-style-name")
        cells = [c for c in row if c.tag in (q("table", "table-cell"), q("table", "covered-table-cell"))]
        for _ in range(rrep):
            c = 0
            for cell in cells:
                rgb = fill_of(ga(cell, "table", "style-name") or dflt)
                for _ in range(min(_int(ga(cell, "table", "number-columns-repeated")), 500)):
                    if rgb:
                        out[(r, c)] = rgb
                    c += 1
            r += 1
    return out



def odp_cell_padding(doc: OdpDoc, tbl):
    """{(row, col): (top, bottom) in EMU}: the space Impress keeps above and below the text of each table
    cell - from the cell's own style, then its row's cell style (a table design's style, with its
    parents), then the drawing style 'standard', which cells without a design fall back to."""
    cache = {}

    def find(names, attr):
        for name in names:
            seen = set()
            while name and name not in seen:
                seen.add(name)
                st = doc.st.get(("table-cell", name))
                if st is None:
                    break
                for pr in st:
                    if local(pr.tag) == "graphic-properties":
                        v = ga(pr, "fo", attr)
                        v = ga(pr, "fo", "padding") if v is None else v
                        if v is not None:
                            return length_emu(v)
                name = ga(st, "style", "parent-style-name")
        v = doc.style_prop("graphic", "standard", "fo", attr)
        v = doc.style_prop("graphic", "standard", "fo", "padding") if v is None else v
        return length_emu(v)

    def pad(names):
        if names not in cache:
            t, b = find(names, "padding-top"), find(names, "padding-bottom")
            cache[names] = (t, b) if t is not None and b is not None and t >= 0 and b >= 0 else None
        return cache[names]
    out, r = {}, 0
    for row in tbl.iter(q("table", "table-row")):
        rrep = min(_int(ga(row, "table", "number-rows-repeated")), 500)
        dflt = ga(row, "table", "default-cell-style-name")
        cells = [c for c in row if c.tag in (q("table", "table-cell"), q("table", "covered-table-cell"))]
        for _ in range(rrep):
            c = 0
            for cell in cells:
                v = pad((ga(cell, "table", "style-name"), dflt))
                for _ in range(min(_int(ga(cell, "table", "number-columns-repeated")), 500)):
                    if v:
                        out[(r, c)] = v
                    c += 1
            r += 1
    return out


def fix_cell_padding(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report):
    """LibreOffice writes the left and right space inside table cells but not the space above and below
    the text, so PowerPoint uses its own 0.127 cm where Impress has e.g. 0.125 cm (or a design's 0.1 cm).
    In a row only just tall enough for its text that is enough for the row to grow, and down a table
    the rows drift.  The ODP's values are written into every cell."""
    n = 0
    for sl in pairs_by_slide:
        for o, p in sl:
            if o["kind"] != "table" or p["tag"] != "graphicFrame" or o.get("table") is None:
                continue
            pads = odp_cell_padding(doc, o["table"])
            if not pads:
                continue
            xml = pkg.text(p["part"])
            span = shape_span(xml, p["id"], "graphicFrame")
            if not span:
                continue
            seg = xml[span[0]:span[1]]
            r = -1

            def one_row(mrow):
                nonlocal r
                r += 1
                ci = -1

                def one_cell(mc):
                    nonlocal ci, n
                    ci += 1
                    want = pads.get((r, ci))
                    tc = mc.group(0)
                    if not want:
                        return tc
                    add = "".join(' %s="%d"' % (a, round(v)) for a, v in (("marT", want[0]), ("marB", want[1])))
                    tp = re.search(r"<a:tcPr\b([^>]*?)(/?)>", tc)
                    if tp and re.search(r'\bmar[TB]="', tp.group(1)):
                        return tc                     # LibreOffice wrote them: left as they are
                    if all(abs(v - 45720) < 1 for v in want):
                        return tc                     # PowerPoint's default already
                    n += 1
                    if not tp:
                        k = tc.rfind("</a:txBody>")
                        if k < 0:
                            n -= 1
                            return tc
                        k += len("</a:txBody>")
                        return tc[:k] + "<a:tcPr%s/>" % add + tc[k:]
                    return tc[:tp.start()] + "<a:tcPr%s%s%s>" % (tp.group(1), add, tp.group(2)) + tc[tp.end():]
                return re.sub(r"<a:tc\b[^>]*(?<!/)>.*?</a:tc>", one_cell, mrow.group(0), flags=re.S)
            seg2 = re.sub(r"<a:tr\b[^>]*>.*?</a:tr>", one_row, seg, flags=re.S)
            if seg2 != seg:
                pkg.set_text(p["part"], xml[:span[0]] + seg2 + xml[span[1]:])
    if n:
        rep.add("ok", "Tables", "the space above and below the text of %d table cell(s) written as Impress has it "
                "(LibreOffice leaves it out, and PowerPoint's own is slightly larger, which lets rows grow)" % n)


_TILE_ALIGN = {"top-left": "tl", "top": "t", "top-right": "tr", "left": "l", "center": "ctr", "right": "r",
               "bottom-left": "bl", "bottom": "b", "bottom-right": "br"}


def fix_tile_fills(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report):
    """A picture repeated as a shape fill: LibreOffice 7.3 and older write a bare <a:tile/>, which starts
    the tiles at the top-left corner; Impress starts them from the fill's reference point (the centre
    unless set otherwise). The tile settings are written out from the ODP."""
    n = 0
    for sl in pairs_by_slide:
        for o, p in sl:
            if p["tag"] != "sp" or o["kind"] not in ("shape", "text", "frame"):
                continue
            el = o["el"]
            if (doc.shape_prop(el, "draw", "fill") or "") != "bitmap" or \
                    (doc.shape_prop(el, "style", "repeat") or "repeat") != "repeat":
                continue
            ref = doc.shape_prop(el, "draw", "fill-image-ref-point") or "center"
            if any((doc.shape_prop(el, "draw", a) or "0%").strip() not in ("0%", "0")
                   for a in ("fill-image-ref-point-x", "fill-image-ref-point-y")):
                continue                     # an extra offset: leave LibreOffice's own export alone
            scale = []
            for a in ("fill-image-width", "fill-image-height"):
                v = (doc.shape_prop(el, "draw", a) or "").strip()
                if not v or v in ("0", "0cm", "0in", "0mm", "0pt"):
                    scale.append(100000)
                elif v.endswith("%"):
                    try:
                        scale.append(int(round(float(v[:-1]) * 1000)))
                    except ValueError:
                        scale.append(None)
                else:
                    scale.append(None)       # an absolute tile size: not handled here
            if None in scale or ref not in _TILE_ALIGN:
                continue
            xml = pkg.text(p["part"])
            span = shape_span(xml, p["id"], "sp")
            if not span:
                continue
            seg = xml[span[0]:span[1]]
            m = re.search(r"<a:tile\s*/>|<a:tile\s*>\s*</a:tile>", seg)
            if not m:
                continue
            tile = '<a:tile tx="0" ty="0" sx="%d" sy="%d" flip="none" algn="%s"/>' % (
                scale[0], scale[1], _TILE_ALIGN[ref])
            seg = seg[:m.start()] + tile + seg[m.end():]
            pkg.set_text(p["part"], xml[:span[0]] + seg + xml[span[1]:])
            n += 1
    if n:
        rep.add("ok", "Pictures", "%d picture fill(s) repeated from the same starting point as in Impress "
                "(LibreOffice's export would start the pattern at the top-left corner)" % n)


def fix_text_wrap(pkg: Package, pairs_by_slide, rep: Report):
    done = 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if o["kind"] != "shape" or local(o["el"].tag) not in LEGACY_TEXT_TAGS or p["tag"] != "sp":
                continue
            if not o.get("text"):
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            m = re.search(r"<a:bodyPr\b[^>]*>", blk)
            if not m or 'wrap="none"' in m.group(0):
                continue
            blk = blk[:m.start()] + _set_attr(m.group(0), "wrap", "none") + blk[m.end():]
            s = s[:span[0]] + blk + s[span[1]:]
            pkg.set_text(p["part"], s)
            done += 1
    if done:
        rep.add("ok", "Text wrap", "%d classic drawing shape(s) keep their text on one line as in Impress "
                "(PowerPoint would wrap it inside the outline)" % done)


# Impress paints a link in the 'unvisited link' application colour (dark blue by default) unless the
# linked words or their paragraph carry a colour of their own; colours that only come from a style
# (shape style, placeholder style, default) do not count.  Measured on LibreOffice 6.4, 7.3, 24.2, 26.8.
LINK_AUTO_RGB = "000080"


def _own_text_color(doc: OdpDoc, family: str, name):
    """'auto', 'set' or None: the colour one automatic style gives its text by itself."""
    s = doc.st.get((family, name)) if name else None
    if s is None:
        return None
    for pr in s.findall(q("style", "text-properties")):
        if ga(pr, "style", "use-window-font-color") == "true":
            return "auto"
        if ga(pr, "fo", "color"):
            return "set"
    return None


def odp_text_links(doc: OdpDoc, el):
    """[(href, auto)] for the text hyperlinks of one element in document order; auto = True when
    Impress shows the link in its link colour instead of a colour of the text."""
    parent = {c: p for p in el.iter() for c in p}
    out = []
    for a in el.iter(q("text", "a")):
        state = _own_text_color(doc, "text", ga(a, "text", "style-name"))
        if state is None:
            for sp in a.iter(q("text", "span")):
                state = _own_text_color(doc, "text", ga(sp, "text", "style-name"))
                break
        e = parent.get(a)
        while state is None and e is not None:
            if e.tag == q("text", "span"):
                state = _own_text_color(doc, "text", ga(e, "text", "style-name"))
            elif e.tag in (q("text", "p"), q("text", "h")):
                state = _own_text_color(doc, "paragraph", ga(e, "text", "style-name"))
                break
            e = parent.get(e)
        out.append((ga(a, "xlink", "href") or "", state != "set"))
    return out


def _link_key(href: str) -> str:
    """Comparable form of a link target ('#' for a jump inside the presentation)."""
    h = (href or "").strip()
    if not h or h.startswith("#"):
        return "#"
    try:
        h = urllib.parse.unquote(h)
    except Exception:
        pass
    return h.rstrip("/").lower()


def pptx_text_links(pkg: Package, part: str, seg: str):
    """[(match of the run's <a:rPr>, link key)] for the text hyperlinks inside one shape's XML."""
    rels = {r[0]: r for r in pkg.rels(part)}
    out = []
    for m in re.finditer(r"<a:rPr\b[^>]*>(?:(?!</a:rPr>).)*?</a:rPr>", seg, re.S):
        h = re.search(r'<a:hlinkClick\b([^>]*)', m.group(0))
        if not h:
            continue
        rid = re.search(r'\br:id="([^"]*)"', h.group(1))
        act = re.search(r'\baction="([^"]*)"', h.group(1))
        rel = rels.get(rid.group(1)) if rid else None
        if (act and "hlinksldjump" in act.group(1)) or (rel and rel[3] != "External"):
            key = "#"
        else:
            key = _link_key(rel[2] if rel else "")
        out.append((m, key))
    return out


def _set_run_fill(rpr: str, rgb: str) -> str:
    """The run properties with a solid text colour (an existing text fill is replaced)."""
    fill = '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % rgb
    head = rpr.find(">") + 1
    body = rpr[head:]
    ln = re.match(r"\s*<a:ln\b(?:[^>]*/>|.*?</a:ln>)", body, re.S)
    k = ln.end() if ln else 0
    m = re.match(r"\s*<a:(solidFill|gradFill|pattFill|noFill|grpFill|blipFill)\b(?:[^>]*/>|.*?</a:\1>)",
                 body[k:], re.S)
    body = body[:k] + fill + (body[k + m.end():] if m else body[k:])
    return rpr[:head] + body


def _link_plan(doc: OdpDoc, o, keys):
    """For each PPTX link key of an element: True/False (Impress link colour or not) or None (unknown)."""
    links = odp_text_links(doc, o["el"])
    if not links:
        return [None] * len(keys)
    flags = {}
    for href, auto in links:
        flags.setdefault(_link_key(href), set()).add(auto)
    if [_link_key(h) for h, _ in links] == keys:
        return [a for _, a in links]
    return [next(iter(flags[k])) if len(flags.get(k, ())) == 1 else None for k in keys]


_RPR_AFTER_FILL = ("<a:effectLst", "<a:effectDag", "<a:highlight", "<a:uLnTx", "<a:uLn>", "<a:uLn ", "<a:uFillTx",
                   "<a:uFill>", "<a:latin", "<a:ea ", "<a:cs ", "<a:sym ", "<a:hlinkClick", "<a:hlinkMouseOver",
                   "<a:rtl", "<a:extLst")
_RPR_FILLS = re.compile(r"<a:(?:solidFill|gradFill|noFill|blipFill|pattFill|grpFill)\b")


def _rpr_has_fill(rpr: str) -> bool:
    inner = re.sub(r"<a:ln\b.*?</a:ln>|<a:highlight>.*?</a:highlight>|<a:uFill>.*?</a:uFill>", "", rpr, flags=re.S)
    return bool(_RPR_FILLS.search(inner))


def _rpr_with_fill(rpr: str, rgb) -> str:
    """A run's properties with a plain text colour added (in the place the schema wants it)."""
    fill = '<a:solidFill><a:srgbClr val="%02X%02X%02X"/></a:solidFill>' % tuple(rgb)
    tag = re.match(r"<a:(\w+)", rpr).group(1)
    if rpr.endswith("/>"):
        return rpr[:-2] + ">" + fill + "</a:%s>" % tag
    start = rpr.find(">") + 1
    ln = re.match(r"\s*(?:<a:ln\b[^>]*/>|<a:ln\b.*?</a:ln>)", rpr[start:], re.S)
    if ln:
        k = start + ln.end()
    else:
        cut = [rpr.find(t, start) for t in _RPR_AFTER_FILL if rpr.find(t, start) >= 0]
        k = min(cut) if cut else rpr.rfind("</a:%s>" % tag)
    return rpr[:k] + fill + rpr[k:]


def _inherited_text_rgb(pkg: Package, part: str):
    """The colour PowerPoint gives text without a colour of its own in a shape or table that is no
    placeholder: the master's 'other' text style, else the presentation's default text style, else the
    theme's text colour.  None when it cannot be told."""
    cols = theme_colors(pkg, part)
    lay = pkg.related(part, "/slideLayout")
    mas = pkg.related(lay[0], "/slideMaster") if lay else []
    srcs = []
    if mas:
        m = re.search(r"<p:otherStyle>.*?</p:otherStyle>", pkg.text(mas[0]), re.S)
        srcs.append(m.group(0) if m else "")
    if "ppt/presentation.xml" in pkg.parts:
        m = re.search(r"<p:defaultTextStyle>.*?</p:defaultTextStyle>", pkg.text("ppt/presentation.xml"), re.S)
        srcs.append(m.group(0) if m else "")
    for src in srcs:
        lv = re.search(r"<a:lvl1pPr\b.*?</a:lvl1pPr>", src, re.S)
        d = re.search(r"<a:defRPr\b[^>]*>(.*?)</a:defRPr>", lv.group(0), re.S) if lv else None
        f = re.search(r"<a:solidFill>\s*<a:(srgbClr|schemeClr|sysClr)\b([^>]*)", d.group(1), re.S) if d else None
        if f:
            if f.group(1) == "srgbClr":
                return _hex_rgb(_attr(f.group(2), "val"))
            if f.group(1) == "sysClr":
                return _hex_rgb(_attr(f.group(2), "lastClr"))
            return cols.get(_attr(f.group(2), "val") or "")
    return cols.get("tx1")


def fix_auto_text_color(pkg: Package, para_colors, rep: Report, newer_deck=False):
    """Text whose colour is 'automatic' in Impress is painted white on a dark fill and black otherwise.
    LibreOffice 7.3 and older write no colour for it; PowerPoint then uses its default text colour
    (black), so white text on a dark box would turn dark.  Every run without a colour of its own, in
    shapes and table cells that are no placeholders, gets the colour Impress paints it in (read from
    Impress's own drawing of the slide, the SVG export) where that differs from PowerPoint's default.
    LibreOffice 7.3 also writes masters without any text colour, so on a dark slide PowerPoint would show
    titles and body text black: placeholders are treated the same way, and where the master or layout
    sets text colours of its own, Impress's colour is always written out.  LibreOffice 24.2 writes white
    for automatic text in dark table cells (also in its dark table designs) although Impress draws it
    black: a plain colour in a table cell that Impress does not show is replaced by Impress's colour -
    not in a file saved by a newer LibreOffice (26.8 paints such text white itself, so there the export's
    colour is what the author saw).
    A paragraph is found by its text; a text drawn more than once on a slide in different colours is
    matched by its order on the slide, and left alone if the two do not count the same."""
    done = fixed = 0
    plain_fill = re.compile(r'<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"\s*/>\s*</a:solidFill>')
    para_re = re.compile(r"<a:p>.*?</a:p>|<a:p\b[^>]*[^/]>.*?</a:p>", re.S)
    run_re = re.compile(r"<a:(r|fld)\b[^>]*>.*?</a:\1>", re.S)

    def run_texts(p_xml):
        runs = list(run_re.finditer(p_xml))
        return runs, ["".join(unescape_xml("".join(re.findall(r"<a:t>([^<]*)</a:t>", r.group(0)))).split())
                      for r in runs]
    for part, by_text in (para_colors or {}).items():
        if not by_text or part not in pkg.parts:
            continue
        s = pkg.text(part)
        default = _inherited_text_rgb(pkg, part)
        lay = pkg.related(part, "/slideLayout")
        mas = pkg.related(lay[0], "/slideMaster") if lay else []
        coloured = re.compile(r"<a:(?:rPr|defRPr)\b[^>]*[^/]>(?:(?!</a:(?:rPr|defRPr)>).)*?<a:(?:solidFill|gradFill)>", re.S)
        ph_default = default
        for lp in (lay[:1] + mas[:1]):          # text colours set on the layout or master: not followed here
            if any(coloured.search(seg) for seg in re.findall(
                    r"<p:txStyles>.*?</p:txStyles>|<p:txBody>.*?</p:txBody>", pkg.text(lp), re.S)):
                ph_default = None
        bodies = list(re.finditer(r"<p:txBody>.*?</p:txBody>|<a:txBody>.*?</a:txBody>", s, re.S))
        count = {}
        for mb in bodies:                         # how often each paragraph text is on the slide
            for mp in para_re.finditer(mb.group(0)):
                t = "".join(run_texts(mp.group(0))[1])
                count[t] = count.get(t, 0) + 1
        seen = {}

        def do_para(mp, placeholder, in_table):
            nonlocal done, fixed
            p_xml = mp.group(0)
            runs, texts = run_texts(p_xml)
            whole = "".join(texts)
            k = seen.get(whole, 0)
            seen[whole] = k + 1
            occ = by_text.get(whole)
            if not whole or not occ:
                return p_xml
            if all(o == occ[0] for o in occ):
                pieces = occ[0]
            elif len(occ) == count.get(whole) and k < len(occ):
                pieces = occ[k]
            else:
                return p_xml
            chars = [c for t, c in pieces for _ in t]
            if len(chars) != len(whole):
                return p_xml
            out, last, pos = [], 0, 0
            for r, t in zip(runs, texts):
                want = set(chars[pos:pos + len(t)])
                pos += len(t)
                rm = re.search(r"<a:rPr\b[^>]*/>|<a:rPr\b.*?</a:rPr>", r.group(0), re.S)
                if not t or len(want) != 1 or None in want or not rm:
                    continue
                rgb = want.pop()
                if _rpr_has_fill(rm.group(0)):
                    rpr = rm.group(0)
                    pf = plain_fill.findall(rpr)
                    if newer_deck or not in_table or len(pf) != 1 or "<a:ln" in rpr or "Shdw" in rpr or \
                            len(_RPR_FILLS.findall(rpr)) != 1:
                        continue
                    if max(abs(a - b) for a, b in zip(rgb, _hex_rgb(pf[0]))) <= 2:
                        continue
                    run = r.group(0)
                    rpr2 = plain_fill.sub('<a:solidFill><a:srgbClr val="%02X%02X%02X"/></a:solidFill>' % tuple(rgb),
                                          rpr)
                    out.append(p_xml[last:r.start()] + run[:rm.start()] + rpr2 + run[rm.end():])
                    last = r.end()
                    fixed += 1
                    continue
                base = ph_default if placeholder else default
                if base is not None and max(abs(a - b) for a, b in zip(rgb, base)) <= 2:
                    continue                      # PowerPoint shows that colour anyway
                run = r.group(0)
                run = run[:rm.start()] + _rpr_with_fill(rm.group(0), rgb) + run[rm.end():]
                out.append(p_xml[last:r.start()] + run)
                last = r.end()
                done += 1
            return "".join(out) + p_xml[last:] if out else p_xml

        pieces_out, last = [], 0
        for mb in bodies:
            body = mb.group(0)
            placeholder, in_table = False, body.startswith("<a:txBody>")
            if body.startswith("<p:txBody>"):
                sp0 = max(s.rfind("<p:sp>", 0, mb.start()), s.rfind("<p:sp ", 0, mb.start()))
                placeholder = sp0 >= 0 and "<p:ph" in s[sp0:mb.start()]
            body2 = para_re.sub(lambda mp: do_para(mp, placeholder, in_table), body)
            pieces_out.append(s[last:mb.start()] + body2)
            last = mb.end()
        s2 = "".join(pieces_out) + s[last:]
        if s2 != s:
            pkg.set_text(part, s2)
    if done:
        rep.add("ok", "Text", "%d piece(s) of text got the colour Impress shows written out (such as 'automatic' "
                "text, which Impress paints white on a dark fill; PowerPoint has no automatic colour and would "
                "have used its default colour)" % done)
    if fixed:
        rep.add("ok", "Text", "%d piece(s) of table text get the colour Impress shows instead of the one "
                "LibreOffice's export wrote (LibreOffice 24.2 writes white for 'automatic' text in dark cells, "
                "where its Impress draws it black)" % fixed)


def fix_hyperlink_color(pkg: Package, rep: Report, doc: OdpDoc = None, pairs=None):
    """Linked text gets the colour Impress shows: its own colour, or Impress' link colour (dark blue)
    when the text has no colour of its own. PowerPoint would paint every link in the theme's link colour."""
    ext = ('<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp='
           '"http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>')
    blue = 0
    for sl in pairs or []:
        for o, p in sl:
            if p["tag"] not in ("sp", "graphicFrame") or o["kind"] in ("group", "image", "media", "chart", "math"):
                continue
            xml = pkg.text(p["part"])
            span = shape_span(xml, p["id"], p["tag"])
            if not span:
                continue
            seg = xml[span[0]:span[1]]
            found = pptx_text_links(pkg, p["part"], seg)
            if not found:
                continue
            plan = _link_plan(doc, o, [k for _, k in found])
            out, last, n = [], 0, 0
            for (m, _), auto in zip(found, plan):
                if auto:
                    out.append(seg[last:m.start()])
                    out.append(_set_run_fill(m.group(0), LINK_AUTO_RGB))
                    last = m.end()
                    n += 1
            if n:
                out.append(seg[last:])
                pkg.set_text(p["part"], xml[:span[0]] + "".join(out) + xml[span[1]:])
                blue += n
    done = 0
    for part in pkg.slide_parts():
        s = pkg.text(part)

        def sub(m):
            nonlocal done
            done += 1
            return m.group(1) + ">" + ext + "</a:hlinkClick>"
        # only links on text runs (inside <a:rPr>), not on whole shapes
        s2 = re.sub(r'(<a:rPr\b[^>]*>(?:(?!</a:rPr>).)*?<a:hlinkClick\b[^>]*?r:id="[^"]+"[^>]*?)\s*/>',
                    sub, s, flags=re.S)
        if s2 != s:
            pkg.set_text(part, s2)
    if done:
        msg = "%d hyperlink(s) keep the colour they have in Impress" % done
        if blue:
            msg += " (%d of them dark blue, as Impress shows links whose text has no colour of its own)" % blue
        rep.add("ok", "Links", msg + "; PowerPoint always underlines linked text, Impress does not")


_RPR_AFTER_HIGHLIGHT = ("<a:uLnTx", "<a:uLn>", "<a:uLn ", "<a:uFillTx", "<a:uFill>", "<a:latin", "<a:ea ",
                        "<a:cs ", "<a:sym ", "<a:hlinkClick", "<a:hlinkMouseOver", "<a:rtl", "<a:extLst")


def reader_workaround_parts(parts: dict) -> int:
    """For CHECK 3 only: work around LibreOffice PPTX-reader faults in a copy of the slides, so the
    picture shows what PowerPoint does with the delivered file (that file is not changed):
    - LibreOffice 6.4 keeps a text highlight on for every later run of the text body;
    - LibreOffice 6.4 ignores 'keep the text colour' on links and paints them in the theme's link
      colour (the link itself is left out of the copy; its text keeps its own colour);
    - LibreOffice gives a straight line of zero height (or width) a height of 0.01 mm, so a
      horizontal line is drawn very slightly slanted and a thin one comes out faint in the picture
      (the copy draws it as a freeform whose two ends lie at the same height);
    - LibreOffice 26.8 turns a shape that is flipped up-down (flipV) half a turn about its corner
      instead of its centre, so it lands a shape's width and height away (the copy writes the same
      shape as a half turn plus a left-right flip, which every version draws in its place).
    Returns how many places were adjusted."""
    clear = '<a:highlight><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:highlight>'
    n = 0

    def add_highlight(rpr):
        nonlocal n
        if "<a:highlight>" in rpr:
            return rpr
        n += 1
        if rpr.endswith("/>"):
            return rpr[:-2] + ">" + clear + "</a:rPr>"
        cut = [rpr.find(t) for t in _RPR_AFTER_HIGHLIGHT if rpr.find(t) > 0]
        k = min(cut) if cut else rpr.rfind("</a:rPr>")
        return rpr[:k] + clear + rpr[k:]

    def body(m):
        t = m.group(0)
        if "<a:highlight>" not in t:
            return t
        t = re.sub(r"<a:r>(?!\s*<a:rPr)", "<a:r><a:rPr/>", t)
        return re.sub(r"<a:rPr\b[^>]*/>|<a:rPr\b[^>]*>.*?</a:rPr>", lambda mr: add_highlight(mr.group(0)), t,
                      flags=re.S)

    def link(m):
        nonlocal n
        n += 1
        return ""

    def flat_line(m):
        nonlocal n
        cx, cy = int(m.group(2)), int(m.group(3))
        if cx and cy:
            return m.group(0)
        n += 1
        end = '<a:pt x="1" y="0"/>' if cy == 0 else '<a:pt x="0" y="1"/>'
        return m.group(1) + ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
                             '<a:pathLst><a:path w="1" h="1" fill="none"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
                             '<a:lnTo>%s</a:lnTo></a:path></a:pathLst></a:custGeom>' % end)
    def half_turn(m):
        nonlocal n
        b = m.group(0)
        xm = re.search(r"<a:xfrm\b[^>]*>", b)
        if not xm or not re.search(r'\bflipV="(1|true)"', xm.group(0)) \
                or re.search(r'<a:prstGeom prst="(?:line|straightConnector1)"', b):
            return b
        t = xm.group(0)
        rm = re.search(r'\brot="(-?\d+)"', t)
        rot = ((int(rm.group(1)) if rm else 0) + 10800000) % 21600000
        fh = bool(re.search(r'\bflipH="(1|true)"', t))
        t = re.sub(r'\s(?:rot|flipH|flipV)="[^"]*"', "", t)
        extra = (' rot="%d"' % rot if rot else "") + ("" if fh else ' flipH="1"')
        t = t[:-2] + extra + "/>" if t.endswith("/>") else t[:-1] + extra + ">"
        n += 1
        return b[:xm.start()] + t + b[xm.end():]
    for name in list(parts):
        if not re.match(r"ppt/slides/slide\d+\.xml$", name):
            continue
        s = parts[name].decode("utf-8") if isinstance(parts[name], bytes) else parts[name]
        s2 = re.sub(r"<(p|a):txBody>.*?</\1:txBody>", body, s, flags=re.S)
        s2 = re.sub(r"<p:sp>(?:(?!</p:sp>).)*</p:sp>", half_turn, s2, flags=re.S)
        s2 = re.sub(r'<a:hlinkClick\b[^>]*>(?:(?!</a:hlinkClick>).)*?<ahyp:hlinkClr\b[^>]*val="tx"[^>]*/>'
                    r'(?:(?!</a:hlinkClick>).)*?</a:hlinkClick>', link, s2, flags=re.S)
        s2 = re.sub(r'(<a:ext cx="(\d+)" cy="(\d+)"\s*/>\s*</a:xfrm>\s*)<a:prstGeom prst="(?:line|straightConnector1)">'
                    r'\s*(?:<a:avLst\s*/>)?\s*</a:prstGeom>', flat_line, s2)
        if s2 != s:
            parts[name] = s2.encode("utf-8")
    return n


def fix_content_types(pkg: Package, rep: Report):
    """Every file extension in the package gets a <Default> content type (strict readers want one,
    even where LibreOffice only wrote a per-file <Override>)."""
    ct = pkg.text("[Content_Types].xml")
    over = {m.group(1).lstrip("/").lower(): m.group(2) for m in
            re.finditer(r'<Override\b[^>]*PartName="([^"]+)"[^>]*ContentType="([^"]+)"', ct)}
    known = dict(IMAGE_CT)
    known.update(MEDIA_CT)
    known.update({"fntdata": "application/x-fontdata", "xlsx": "application/vnd.openxmlformats-officedocument."
                  "spreadsheetml.sheet", "bin": "application/vnd.openxmlformats-officedocument.oleObject",
                  "svg": "image/svg+xml", "emf": "image/x-emf", "wmf": "image/x-wmf"})
    added = []
    for name in list(pkg.parts):
        if name == "[Content_Types].xml" or "/" not in name and name.startswith("["):
            continue
        ext = os.path.splitext(name)[1].lower().lstrip(".")
        if not ext or ext in ("xml", "rels") or ext in added:
            continue
        if re.search(r'<Default[^>]*Extension="%s"' % re.escape(ext), pkg.text("[Content_Types].xml"), re.I):
            continue
        ctype = over.get(name.lower()) or known.get(ext)
        if ctype and (name.lower() in over or name.startswith("ppt/media/") or name.startswith("ppt/fonts/")
                      or name.startswith("ppt/embeddings/")):
            pkg.ensure_default_ct(ext, ctype)
            added.append(ext)


# --- shapes -------------------------------------------------------------------
# Impress shape type -> (PowerPoint preset, default modifier).  LibreOffice 7.x writes these
# as hand-made paths with wrong arc sizes whenever the shape is not square; newer releases
# write the built-in preset, which is exactly what this restores.
PRESET_FROM_ODF = {"round-rectangle": ("roundRect", 3600.0), "octagon": ("octagon", 5000.0),
                   "cross": ("plus", 5400.0)}


# Impress stretches these with the shape (thickness follows width and height separately);
# PowerPoint's presets keep the thickness equal, so they are written as exact outlines.
STRETCH_SHAPES = {"ring": 5400.0}


def _stretch_geometry(kind: str, mod: float):
    m = max(0.0, min(10800.0, mod))
    pt = lambda x, y: '<a:pt x="%d" y="%d"/>' % (round(x), round(y))
    head = '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>' \
           '<a:pathLst><a:path w="21600" h="21600">'
    tail = '</a:path></a:pathLst></a:custGeom>'
    if kind == "ring":
        r = 10800 - m
        if r <= 0:
            return None
        return head + (
            '<a:moveTo>%s</a:moveTo><a:arcTo wR="10800" hR="10800" stAng="0" swAng="21600000"/><a:close/>'
            '<a:moveTo>%s</a:moveTo><a:arcTo wR="%d" hR="%d" stAng="0" swAng="-21600000"/><a:close/>' % (
                pt(21600, 10800), pt(10800 + r, 10800), round(r), round(r))) + tail
    return None


# Impress (and PowerPoint-97-style) shapes whose outline Impress stretches with the shape, while
# the PowerPoint preset LibreOffice writes keeps proportions - they look different whenever the
# shape is not square.  They are written as exact outlines computed from the ODP's own geometry.
OUTLINE_SHAPES = {"block-arc", "circular-arrow", "round-rectangular-callout", "cloud-callout",
                  "forbidden", "octagon-bevel", "mso-spt100", "mso-spt89", "flowchart-or"}
# shapes Impress draws from a built-in definition when the ODP stores no path
BUILTIN_PATHS = {"frame": ("M 0 0 L 21600 0 21600 21600 0 21600 Z M ?f0 ?f0 L ?f0 ?f1 ?f1 ?f1 ?f1 ?f0 Z N",
                           ["$0", "21600-$0"], [2700.0], "?f0 ?f0 ?f1 ?f1")}

_EG_FUNCS = {"abs", "sqrt", "sin", "cos", "tan", "atan", "atan2", "min", "max", "if"}
_EG_CONSTS = {"pi", "left", "top", "right", "bottom", "xstretch", "ystretch", "hasstroke", "hasfill",
              "width", "height", "logwidth", "logheight"}
_EG_TOKEN = re.compile(r"\?f\d+|\$\d+|(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z][A-Za-z0-9]*|[-+*/(),]|\S")


class EnhancedGeometry:
    """Evaluates an ODF draw:enhanced-geometry (equations and path) to plain outlines."""

    def __init__(self, formulas, modifiers, consts):
        self.code = []
        for f in formulas:
            self.code.append(self._compile(f))
        self.mods = modifiers
        self.consts = consts
        self.cache = {}
        self.busy = set()
        self.stretch = None          # (x ratio, y ratio, viewBox width, viewBox height) of a stretched shape

    def stretch_point(self, tx, x, ty, y):
        """A point as Impress reads it in a shape with a stretch point: a plain number equal to the
        full width (height) means the far edge, which moves out when the shape is wider (taller)."""
        xr, yr, vw, vh = self.stretch
        if re.match(r"\d+$", tx) and x == vw:
            x *= xr
        if re.match(r"\d+$", ty) and y == vh:
            y *= yr
        return x, y

    @staticmethod
    def _compile(formula: str):
        out = []
        for t in _EG_TOKEN.findall(formula or "0"):
            if t.startswith("?f"):
                out.append("F(%d)" % int(t[2:]))
            elif t.startswith("$"):
                out.append("M(%d)" % int(t[1:]))
            elif t[0].isdigit() or t[0] == ".":
                out.append(repr(float(t)))
            elif t in "+-*/(),":
                out.append(t)
            elif t in _EG_FUNCS:
                out.append("_" + t)
            elif t in _EG_CONSTS:
                out.append("C_" + t)
            else:
                raise ValueError("unsupported token %r in shape formula" % t)
        return compile("".join(out) or "0", "<shape formula>", "eval")

    def F(self, i: int) -> float:
        if i in self.cache:
            return self.cache[i]
        if i in self.busy or i >= len(self.code):
            raise ValueError("bad formula reference")
        self.busy.add(i)
        env = {"__builtins__": {}, "F": self.F, "M": self.M,
               "_abs": abs, "_sqrt": lambda v: math.sqrt(max(0.0, v)), "_sin": math.sin, "_cos": math.cos,
               "_tan": math.tan, "_atan": math.atan, "_atan2": math.atan2, "_min": min, "_max": max,
               "_if": lambda c, a, b: a if c > 0 else b}
        env.update({"C_" + k: v for k, v in self.consts.items()})
        try:
            v = float(eval(self.code[i], env))          # tokens checked in _compile: no names but ours
        except ZeroDivisionError:
            v = 0.0
        self.busy.discard(i)
        self.cache[i] = v
        return v

    def M(self, i: int) -> float:
        return float(self.mods[i]) if i < len(self.mods) else 0.0

    def value(self, tok: str) -> float:
        if tok.startswith("?f"):
            return self.F(int(tok[2:]))
        if tok.startswith("$"):
            return self.M(int(tok[1:]))
        if tok in self.consts:
            return float(self.consts[tok])
        return float(tok)


_K = 0.5522847498307936


def _arc_bez(cx, cy, rx, ry, t0, t1):
    """Cubic Bezier pieces of an ellipse arc (parametric angles in radians, y axis down)."""
    out = []
    n = max(1, int(math.ceil(abs(t1 - t0) / (math.pi / 2) - 1e-9)))
    step = (t1 - t0) / n
    for k in range(n):
        a, b = t0 + k * step, t0 + (k + 1) * step
        kk = 4.0 / 3.0 * math.tan((b - a) / 4.0)
        p0 = (cx + rx * math.cos(a), cy + ry * math.sin(a))
        p3 = (cx + rx * math.cos(b), cy + ry * math.sin(b))
        p1 = (p0[0] - kk * rx * math.sin(a), p0[1] + kk * ry * math.cos(a))
        p2 = (p3[0] + kk * rx * math.sin(b), p3[1] - kk * ry * math.cos(b))
        out.append(("C", p1, p2, p3))
    return out


def enhanced_outline(path: str, eg: EnhancedGeometry):
    """[(fill, stroke, [segments])] for an ODF enhanced path; segments are ("M", p), ("L", p),
    ("C", p1, p2, p3), ("Z",)."""
    toks = re.findall(r"\?f\d+|\$\d+|-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z]+", path)
    groups, segs = [], []
    fill, stroke = True, True
    cur = None
    start = None
    i = 0
    cmd = None

    def is_param(t):
        return t.startswith("?f") or t.startswith("$") or not t.isalpha() or t in _EG_CONSTS

    def take(n):
        nonlocal i
        if i + n > len(toks) or not all(is_param(t) for t in toks[i:i + n]):
            raise ValueError("short shape path")
        vals = [eg.value(t) for t in toks[i:i + n]]
        if eg.stretch and cmd not in "TU":       # points: Impress stretches a plain full width/height
            for k in range(0, n - 1, 2):
                vals[k], vals[k + 1] = eg.stretch_point(toks[i + k], vals[k], toks[i + k + 1], vals[k + 1])
        i += n
        return vals

    def lineto(p):
        nonlocal cur
        if cur is None:
            segs.append(("M", p))
        else:
            segs.append(("L", p))
        cur = p

    def moveto(p):
        nonlocal cur, start
        segs.append(("M", p))
        cur = start = p

    def arc(cx, cy, rx, ry, t0, t1, new):
        nonlocal cur
        p0 = (cx + rx * math.cos(t0), cy + ry * math.sin(t0))
        if new or cur is None:
            moveto(p0)
        else:
            lineto(p0)
        for sg in _arc_bez(cx, cy, rx, ry, t0, t1):
            segs.append(sg)
        cur = segs[-1][3]

    quad_x = True
    while i < len(toks):
        t = toks[i]
        if t.isalpha() and t not in _EG_CONSTS and len(t) == 1:
            cmd = t
            i += 1
            quad_x = cmd == "X"
            if cmd == "Z":
                segs.append(("Z",))
                cur = start
                continue
            if cmd == "N":
                if segs:
                    groups.append((fill, stroke, segs))
                segs, fill, stroke, cur = [], True, True, None
                continue
            if cmd == "F":
                fill = False
                continue
            if cmd == "S":
                stroke = False
                continue
            if cmd in "HIJK":                    # shading of the fill: darker or lighter than the fill colour
                if fill:
                    fill = {"H": "darken", "I": "darkenLess", "J": "lighten", "K": "lightenLess"}[cmd]
                continue
        elif not is_param(t):
            raise ValueError("unsupported shape command %r" % t)
        if cmd is None:
            raise ValueError("shape path without command")
        if cmd == "M":
            moveto(tuple(take(2)))
        elif cmd == "L":
            lineto(tuple(take(2)))
        elif cmd == "C":
            v = take(6)
            if cur is None:
                moveto((v[0], v[1]))
            segs.append(("C", (v[0], v[1]), (v[2], v[3]), (v[4], v[5])))
            cur = (v[4], v[5])
        elif cmd == "Q":
            v = take(4)
            if cur is None:
                moveto((v[0], v[1]))
            c1 = (cur[0] + 2.0 / 3 * (v[0] - cur[0]), cur[1] + 2.0 / 3 * (v[1] - cur[1]))
            c2 = (v[2] + 2.0 / 3 * (v[0] - v[2]), v[3] + 2.0 / 3 * (v[1] - v[3]))
            segs.append(("C", c1, c2, (v[2], v[3])))
            cur = (v[2], v[3])
        elif cmd in "TU":
            x, y, w, h, a0, a1 = take(6)
            if abs(w) < 1e-9 or abs(h) < 1e-9:
                continue
            full = int(a0) % 360 == int(a1) % 360
            r0 = math.radians(a0)
            r1 = r0 + 2 * math.pi if full else math.radians(a1)
            while not full and r1 <= r0:
                r1 += 2 * math.pi
            # ODF angles turn counter-clockwise on screen: parametric angle is the negative
            arc(x, y, abs(w), abs(h), -r0, -r1, cmd == "U")
        elif cmd in "ABWV":
            x1, y1, x2, y2, x3, y3, x4, y4 = take(8)
            cx, cy, rx, ry = (x1 + x2) / 2.0, (y1 + y2) / 2.0, abs(x2 - x1) / 2.0, abs(y2 - y1) / 2.0
            if rx < 1e-9 or ry < 1e-9:
                continue
            t0 = math.atan2((y3 - cy) / ry, (x3 - cx) / rx)
            t1 = math.atan2((y4 - cy) / ry, (x4 - cx) / rx)
            if cmd in "WV":                        # clockwise on screen: parametric angle grows
                while t1 <= t0 + 1e-12:
                    t1 += 2 * math.pi
            else:
                while t1 >= t0 - 1e-12:
                    t1 -= 2 * math.pi
            arc(cx, cy, rx, ry, t0, t1, cmd in "BV")
        elif cmd in "XY":
            x, y = take(2)
            if cur is None:
                moveto((x, y))
                continue
            p0, p1 = cur, (x, y)
            if quad_x:      # leaves p0 horizontally
                c1 = (p0[0] + _K * (p1[0] - p0[0]), p0[1])
                c2 = (p1[0], p1[1] + _K * (p0[1] - p1[1]))
            else:           # leaves p0 vertically
                c1 = (p0[0], p0[1] + _K * (p1[1] - p0[1]))
                c2 = (p1[0] + _K * (p0[0] - p1[0]), p1[1])
            segs.append(("C", c1, c2, p1))
            cur = p1
            quad_x = not quad_x
        else:
            raise ValueError("unsupported shape command %r" % cmd)
    if segs:
        groups.append((fill, stroke, segs))
    return groups


def _odp_enhanced(eg_el, size_emu):
    """The pieces Impress draws an ODP custom shape from, or None: (evaluator, path, text-area
    tokens, viewBox (x, y, w, h), stretch ratios (x, y)).  A shape with a stretch point keeps the
    part beyond it at its size when it is wider (taller) than square: Impress scales such a shape by
    its height (width) and moves the far edge ('right', 'bottom' and a plain full width) out."""
    kind = ga(eg_el, "draw", "type", "")
    path = ga(eg_el, "draw", "enhanced-path")
    eqs = eg_el.findall(q("draw", "equation"))
    if any(ga(e, "draw", "name", "") != "f%d" % k for k, e in enumerate(eqs)):
        return None                              # equations not in the usual f0, f1 ... order
    formulas = [ga(e, "draw", "formula", "0") for e in eqs]
    mods_txt = (ga(eg_el, "draw", "modifiers", "") or "").split()
    areas = ga(eg_el, "draw", "text-areas", "")
    if not path:
        if kind not in BUILTIN_PATHS:
            return None
        path, formulas, defaults, areas = BUILTIN_PATHS[kind]
        mods_txt = mods_txt or [str(v) for v in defaults]
    try:
        vx, vy, vw, vh = [float(v) for v in (ga(eg_el, "svg", "viewBox", "") or "0 0 21600 21600").split()]
        mods = [float(v) for v in mods_txt]
        xref = ga(eg_el, "draw", "path-stretchpoint-x")
        yref = ga(eg_el, "draw", "path-stretchpoint-y")
        xref = float(xref) if xref not in (None, "") else None
        yref = float(yref) if yref not in (None, "") else None
    except ValueError:
        return None
    w, h = float(size_emu[0]), float(size_emu[1])
    if vw <= 0 or vh <= 0 or w <= 0 or h <= 0:
        return None
    xr = w / h if xref is not None and w > h else 1.0
    yr = h / w if yref is not None and h > w else 1.0
    # as LibreOffice's EnhancedCustomShape2d: 'right' = (left + width) * ratio, and only a plain number
    # equal to the width (not left + width) is stretched - even for a viewBox that does not start at 0
    consts = {"pi": math.pi, "left": vx, "top": vy, "right": (vx + vw) * xr, "bottom": (vy + vh) * yr,
              "width": vw, "height": vh, "logwidth": w / 360.0, "logheight": h / 360.0,
              "xstretch": xref or 0.0, "ystretch": yref or 0.0, "hasstroke": 1.0, "hasfill": 1.0}
    eg = EnhancedGeometry(formulas, mods, consts)
    if xr != 1.0 or yr != 1.0:
        eg.stretch = (xr, yr, vw, vh)
    return eg, path, (areas or "").split(), (vx, vy, vw, vh), (xr, yr)


def odp_text_area(eg_el, size_emu):
    """(left, top, right, bottom) of the area Impress lays text out in inside a custom shape, in EMU
    from the shape's top-left corner (as if not mirrored), or None when the ODP names none.  Impress
    takes the first of draw:text-areas, and the whole shape when that area is empty or inverted; an
    area reaching outside the shape is kept as it is (EnhancedCustomShape2d::GetTextRect does not clamp)."""
    if not ga(eg_el, "draw", "enhanced-path"):
        return None                              # no outline stored: Impress uses the whole shape
    try:
        e = _odp_enhanced(eg_el, size_emu)
        if e is None or len(e[2]) < 4:
            return None
        eg, _path, toks, (vx, vy, vw, vh), (xr, yr) = e
        x0, y0 = eg.stretch_point(toks[0], eg.value(toks[0]), toks[1], eg.value(toks[1])) if eg.stretch \
            else (eg.value(toks[0]), eg.value(toks[1]))
        x1, y1 = eg.stretch_point(toks[2], eg.value(toks[2]), toks[3], eg.value(toks[3])) if eg.stretch \
            else (eg.value(toks[2]), eg.value(toks[3]))
    except Exception:                            # a formula this writer cannot follow
        return None
    w, h = float(size_emu[0]), float(size_emu[1])
    sx, sy = w / vw / xr, h / vh / yr
    l_, t_, r_, b_ = (x0 - vx) * sx, (y0 - vy) * sy, (x1 - vx) * sx, (y1 - vy) * sy
    if r_ - l_ < 360 or b_ - t_ < 360:           # (as Impress: below 0.01 mm the whole shape)
        return (0.0, 0.0, w, h)
    return (l_, t_, r_, b_)


def odp_shape_outline(eg_el, size_emu):
    """custGeom XML that draws an ODP custom shape exactly as Impress does (text area included),
    or None."""
    try:
        e = _odp_enhanced(eg_el, size_emu)
        if e is None:
            return None
        eg, path, _toks, (vx, vy, vw, vh), (xr, yr) = e
        groups = enhanced_outline(path, eg)
        rect = odp_text_area(eg_el, size_emu)
    except Exception:                            # any formula this writer cannot follow: keep LibreOffice's
        return None
    if not groups:
        return None
    S = 10.0                                     # path units: 1/10 of the shape's viewBox unit
    W, H = int(round(vw * xr * S)), int(round(vh * yr * S))

    def pt(p):
        return '<a:pt x="%d" y="%d"/>' % (round((p[0] - vx) * S), round((p[1] - vy) * S))
    paths = []
    for fill, stroke, segs in groups:
        body = []
        for sg in segs:
            if sg[0] == "M":
                body.append("<a:moveTo>%s</a:moveTo>" % pt(sg[1]))
            elif sg[0] == "L":
                body.append("<a:lnTo>%s</a:lnTo>" % pt(sg[1]))
            elif sg[0] == "C":
                body.append("<a:cubicBezTo>%s%s%s</a:cubicBezTo>" % (pt(sg[1]), pt(sg[2]), pt(sg[3])))
            else:
                body.append("<a:close/>")
        if not body or not body[0].startswith("<a:moveTo>"):
            return None
        paths.append('<a:path w="%d" h="%d"%s%s>%s</a:path>' % (
            W, H, ' fill="none"' if fill is False else ("" if fill is True else ' fill="%s"' % fill),
            "" if stroke else ' stroke="0"', "".join(body)))
    gd = ""
    rect_xml = '<a:rect l="l" t="t" r="r" b="b"/>'
    if rect:
        gd = "".join('<a:gd name="%s" fmla="*/ %s %d %d"/>' % (n, dim, round(v), round(full))
                     for n, dim, v, full in (("txL", "w", rect[0], size_emu[0]), ("txT", "h", rect[1], size_emu[1]),
                                             ("txR", "w", rect[2], size_emu[0]), ("txB", "h", rect[3], size_emu[1])))
        rect_xml = '<a:rect l="txL" t="txT" r="txR" b="txB"/>'
    return ('<a:custGeom><a:avLst/><a:gdLst>%s</a:gdLst><a:ahLst/><a:cxnLst/>%s<a:pathLst>%s</a:pathLst>'
            '</a:custGeom>' % (gd, rect_xml, "".join(paths)))


def _flips_agree(eg, blk: str) -> bool:
    """True when the PPTX shape is flipped exactly where Impress mirrors it: LibreOffice writes a mirrored
    shape as its unmirrored geometry plus flipH/flipV, so an unmirrored outline (and text area) from
    the ODP is then mirrored the same way."""
    xf = re.search(r"<a:xfrm\b[^>]*>", blk)
    fh = bool(xf and re.search(r'\bflipH="(1|true)"', xf.group(0)))
    fv = bool(xf and re.search(r'\bflipV="(1|true)"', xf.group(0)))
    return (fh == (ga(eg, "draw", "mirror-horizontal") == "true")
            and fv == (ga(eg, "draw", "mirror-vertical") == "true"))


_CG_PATH = re.compile(r"<a:path\b([^>]*?)(?:/>|>(.*?)</a:path>)", re.S)
_CG_STEP = re.compile(r"<a:(moveTo|lnTo|cubicBezTo|quadBezTo)>((?:<a:pt [^>]*/>)+)</a:\1>|<a:close/>")
_CG_PT = re.compile(r'<a:pt x="(-?\d+)" y="(-?\d+)"/>')


def _custgeom_paths(geo: str, W: float, H: float):
    """[(attrs, w, h, [(step, [(x, y) ...]) ...])] of a custGeom whose paths are plain numbers
    (moves, lines, curves, closes), or None for anything else (arcs, guides, connection sites)."""
    if re.search(r"<a:cxn\b|<a:arcTo\b", geo):
        return None
    out = []
    for m in _CG_PATH.finditer(geo):
        at, body = m.group(1), m.group(2) or ""
        wm, hm = re.search(r'\bw="(\d+)"', at), re.search(r'\bh="(\d+)"', at)
        pw, ph = (float(wm.group(1)) if wm else W), (float(hm.group(1)) if hm else H)
        steps, pos = [], 0
        for sm in _CG_STEP.finditer(body):
            if body[pos:sm.start()].strip():
                return None
            pos = sm.end()
            if sm.group(1):
                steps.append((sm.group(1), [(int(x), int(y)) for x, y in _CG_PT.findall(sm.group(2))]))
            else:
                steps.append(("close", []))
        if body[pos:].strip() or pw <= 0 or ph <= 0:
            return None
        out.append((at, pw, ph, steps))
    return out or None


def _custgeom_polys(paths, W: float, H: float, fh=False, fv=False):
    """The paths as polylines in EMU from the shape's top-left corner, mirrored when asked."""
    polys = []
    for _at, pw, ph, steps in paths:
        def tr(p):
            x, y = (pw - p[0] if fh else p[0]), (ph - p[1] if fv else p[1])
            return x * W / pw, y * H / ph
        poly, cur, start = [], None, None
        for st, pts in steps:
            if st == "moveTo":
                if len(poly) > 1:
                    polys.append(poly)
                cur = start = tr(pts[0])
                poly = [cur]
            elif st == "lnTo" and cur is not None:
                cur = tr(pts[0])
                poly.append(cur)
            elif st == "cubicBezTo" and cur is not None and len(pts) == 3:
                p3 = tr(pts[2])
                poly.extend(_flat_cubic(cur, tr(pts[0]), tr(pts[1]), p3))
                cur = p3
            elif st == "quadBezTo" and cur is not None and len(pts) == 2:
                c, p3 = tr(pts[0]), tr(pts[1])
                poly.extend(_flat_cubic(cur, (cur[0] + 2 * (c[0] - cur[0]) / 3.0, cur[1] + 2 * (c[1] - cur[1]) / 3.0),
                                        (p3[0] + 2 * (c[0] - p3[0]) / 3.0, p3[1] + 2 * (c[1] - p3[1]) / 3.0), p3))
                cur = p3
            elif st == "close" and start is not None:
                poly.append(start)
                cur = start
        if len(poly) > 1:
            polys.append(poly)
    return polys


def fix_mirrored_shapes(pkg: Package, pairs_by_slide, rep: Report):
    """A mirrored Impress shape is a shape plus 'mirrored left-right/up-down'; PowerPoint has the same
    (flipH/flipV), and newer LibreOffice writes it that way.  LibreOffice 6.4 writes some shapes
    (arrows, triangles, chevrons ...) as a drawing that is already mirrored, without the flip: the
    outline looks right, but the text area becomes the whole box (LibreOffice then shrinks the shape
    to its text, and so would PowerPoint once the text is edited) and text that Impress turns upside
    down stays upright.  Such shapes get their unmirrored drawing back plus the flip - only where the
    drawing is proven to be Impress's outline (within 0.05 mm) mirrored or, if the mirror was lost
    altogether, unmirrored."""
    done = 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if p["tag"] != "sp" or o["el"].tag != q("draw", "custom-shape"):
                continue
            eg = o["el"].find(q("draw", "enhanced-geometry"))
            g = o.get("geom")
            if eg is None or not g or g[2] <= 0 or g[3] <= 0:
                continue
            mh, mv = ga(eg, "draw", "mirror-horizontal") == "true", ga(eg, "draw", "mirror-vertical") == "true"
            if not (mh or mv):
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            xf = re.search(r"<a:xfrm\b[^>]*>", blk)
            if not xf or re.search(r'\bflip[HV]="', xf.group(0)) or _flips_agree(eg, blk):
                continue                          # flipped already (right or not: left as written)
            mc = re.search(r"<a:custGeom>.*?</a:custGeom>", blk, re.S)
            if not mc:
                continue
            geo = mc.group(0)
            rm = re.search(r"<a:rect\b[^>]*/>", geo)
            if rm:
                ra = dict(re.findall(r'\s([ltrb])="([^"]*)"', rm.group(0)))
                if ra.get("l") not in ("l", "0") or ra.get("t") not in ("t", "0") \
                        or ra.get("r") not in ("r", "w") or ra.get("b") not in ("b", "h"):
                    continue                      # a text area of its own: would need mirroring as well
            W, H = float(g[2]), float(g[3])
            try:
                paths = _custgeom_paths(geo, W, H)
                A = odp_outline_polys(eg, (W, H)) if paths else None
                if not A:
                    continue
                if not outlines_differ(A, _custgeom_polys(paths, W, H, mh, mv)):
                    unmirror = True               # the drawing is Impress's outline, mirrored
                elif not outlines_differ(A, _custgeom_polys(paths, W, H)):
                    unmirror = False              # the mirror was lost: the drawing is unmirrored
                else:
                    continue
            except Exception:                     # a formula this writer cannot follow: keep it as written
                continue
            if unmirror:
                pi = iter(paths)

                def path_sub(m, pi=pi):
                    at, pw, ph, steps = next(pi)
                    body = []
                    for st, pts in steps:
                        if st == "close":
                            body.append("<a:close/>")
                        else:
                            body.append("<a:%s>%s</a:%s>" % (st, "".join(
                                '<a:pt x="%d" y="%d"/>' % ((pw - x) if mh else x, (ph - y) if mv else y)
                                for x, y in pts), st))
                    return "<a:path%s>%s</a:path>" % (at.rstrip("/"), "".join(body))
                geo = _CG_PATH.sub(path_sub, geo)
            tag = xf.group(0)
            for a, on in (("flipH", mh), ("flipV", mv)):
                if on:
                    tag = _set_attr(tag, a, "1")
            blk = blk[:xf.start()] + tag + blk[xf.end():mc.start()] + geo + blk[mc.end():]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            done += 1
    if done:
        rep.add("ok", "Shapes", "%d mirrored shape(s) written as mirrored PowerPoint shapes (LibreOffice wrote a "
                "mirrored drawing instead, which moves their text and keeps upside-down text upright)" % done)


def fix_shape_geometry(pkg: Package, pairs_by_slide, rep: Report):
    fixed = 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if p["tag"] != "sp" or o["el"].tag != q("draw", "custom-shape"):
                continue
            eg = o["el"].find(q("draw", "enhanced-geometry"))
            if eg is None:
                continue
            kind = ga(eg, "draw", "type", "")
            if kind in OUTLINE_SHAPES:
                g = o["geom"]
                if not g or not g[2] or not g[3] or abs(g[2] / g[3] - 1.0) < 0.005:
                    continue                      # square shapes: LibreOffice's preset is already right
                geo = odp_shape_outline(eg, (g[2], g[3]))
                s = pkg.text(p["part"])
                span = shape_span(s, p["id"], "sp")
                if not geo or not span:
                    continue
                blk = s[span[0]:span[1]]
                if not _flips_agree(eg, blk):
                    continue
                mc = re.search(r"<a:prstGeom\b[^>]*?(?:/>|>.*?</a:prstGeom>)|<a:custGeom>.*?</a:custGeom>",
                               blk, re.S)
                if not mc:
                    continue
                blk = blk[:mc.start()] + geo + blk[mc.end():]
                pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
                fixed += 1
                continue
            if kind not in PRESET_FROM_ODF and kind not in STRETCH_SHAPES:
                continue
            vb = (ga(eg, "svg", "viewBox", "") or "").split()
            if vb != ["0", "0", "21600", "21600"] or not ga(eg, "draw", "enhanced-path"):
                continue
            default = PRESET_FROM_ODF[kind][1] if kind in PRESET_FROM_ODF else STRETCH_SHAPES[kind]
            mods = (ga(eg, "draw", "modifiers", "") or "").split()
            try:
                mod = float(mods[0]) if mods else default
            except ValueError:
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            if not _flips_agree(eg, blk):
                continue
            if kind in PRESET_FROM_ODF:
                mc = re.search(r"<a:custGeom>.*?</a:custGeom>", blk, re.S)
                if not mc:
                    continue                      # LibreOffice already wrote the preset
                adj = max(0, min(50000, round(mod / 21600.0 * 100000)))
                geo = '<a:prstGeom prst="%s"><a:avLst><a:gd name="adj" fmla="val %d"/></a:avLst></a:prstGeom>' % (
                    PRESET_FROM_ODF[kind][0], adj)
            else:
                mc = re.search(r"<a:prstGeom\b[^>]*?(?:/>|>.*?</a:prstGeom>)|<a:custGeom>.*?</a:custGeom>", blk, re.S)
                if not mc:
                    continue
                geo = _stretch_geometry(kind, mod)
                if not geo:
                    continue
            blk = blk[:mc.start()] + geo + blk[mc.end():]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            fixed += 1
    if fixed:
        rep.add("ok", "Shapes", "%d stretched shape(s) (rounded rectangles, octagons, crosses, rings, frames, "
                "arcs, callouts ...) redrawn exactly as Impress draws them (LibreOffice writes them distorted)"
                % fixed)


def lo_presets_file(cmd):
    """LibreOffice's own definitions of PowerPoint's preset shapes (its PPTX reader takes a shape's
    text rectangle from there - they follow the Office Open XML standard), or None."""
    name = "oox-drawingml-cs-presets"
    cands = []
    try:
        exe = os.path.realpath(shutil.which(cmd[0]) or cmd[0]) if cmd else ""
        if exe:
            prog = os.path.dirname(exe)
            cands += [os.path.join(prog, "..", "share", "filter", name),
                      os.path.join(prog, "..", "Resources", "filter", name)]
    except Exception:
        pass
    cands += ["/usr/lib/libreoffice/share/filter/" + name, "/usr/lib64/libreoffice/share/filter/" + name]
    cands += sorted(glob.glob("/opt/libreoffice*/share/filter/" + name), reverse=True)
    for c in cands:
        if os.path.isfile(c):
            return os.path.normpath(c)
    return None


def load_presets(path: str):
    """{preset: {...}} from LibreOffice's presets file: adjustment names and defaults, formulas, text
    frame, path coordinates, segments and sub-path coordinate sizes."""
    props, out, name, prop = {}, {}, None, None
    with open(path, encoding="utf-8", errors="replace") as f:
        for line in f:
            line = line.rstrip("\n")
            m = re.match(r"/\* (\S+) \*/$", line)
            if m:
                name, prop = m.group(1), None
                props[name] = {}
            elif name is not None:
                if prop is None:
                    prop = line.strip()
                else:
                    props[name][prop] = line
                    prop = None
    num = r"\((?:long|double|short)\) (-?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)"
    par = re.compile(r"Value = \(any\) \{ " + num + r" \}, Type = \(short\) (\d+)")
    for name, d in props.items():
        vb = re.findall(r"(Width|Height) = \(long\) (-?\d+)", d.get("ViewBox", ""))
        if any(v != "0" for _k, v in vb):
            continue                             # drawn in a coordinate box of its own: not handled
        adj = re.findall(r"Value = \(any\) \{ " + num + r" \}, State = [^,]*, Name = \"([^\"]*)\"",
                         d.get("AdjustmentValues", ""))
        pth = d.get("Path", "")
        chunks = {}
        marks = [(mm.start(), mm.group(1)) for mm in re.finditer(r'Name = "(\w+)"', pth)]
        for k, (pos, nm) in enumerate(marks):
            chunks[nm] = pth[pos:marks[k + 1][0] if k + 1 < len(marks) else len(pth)]
        frame = [(float(v), int(t)) for v, t in par.findall(chunks.get("TextFrames", ""))[:4]]
        glue = [(float(v), int(t)) for v, t in par.findall(chunks.get("GluePoints", ""))]
        coords = [(float(v), int(t)) for v, t in par.findall(chunks.get("Coordinates", ""))]
        segs = [(int(c), int(n)) for c, n in
                re.findall(r"Command = \(short\) (\d+), Count = \(short\) (\d+)", chunks.get("Segments", ""))]
        sub = [(int(w), int(h)) for w, h in
               re.findall(r"Width = \(long\) (\d+), Height = \(long\) (\d+)", chunks.get("SubViewSize", ""))]
        out[name] = {"adj": [n for _v, n in adj], "def": [float(v) for v, _n in adj],
                     "eqs": [re.sub(r"\?(\d+)", r"?f\1", e) for e in re.findall(r'"([^"]*)"', d.get("Equations", ""))],
                     "frame": frame if len(frame) == 4 else None,
                     "glue": list(zip(glue[0::2], glue[1::2])),
                     "coords": list(zip(coords[0::2], coords[1::2])), "segs": segs, "sub": sub}
    return out


def _preset_eval(d, av: dict, size_emu):
    """Evaluator for one preset at one size (LibreOffice evaluates in 1/100 mm)."""
    W, H = size_emu[0] / 360.0, size_emu[1] / 360.0
    consts = {k: 0.0 for k in _EG_CONSTS}
    consts.update({"pi": math.pi, "logwidth": W, "logheight": H, "hasstroke": 1.0, "hasfill": 1.0})
    return EnhancedGeometry(d["eqs"], [av.get(n, v) for n, v in zip(d["adj"], d["def"])], consts), W, H


def _preset_param(eg, v, t):
    if t == 0:
        return v
    if t == 1:
        return eg.F(int(v))
    if t == 2:
        return eg.M(int(v))
    raise ValueError("unsupported preset parameter")


def preset_text_rect(presets, prst: str, av: dict, size_emu):
    """(left, top, right, bottom) in EMU of the text rectangle of a preset shape, or None."""
    d = presets.get(prst)
    if not d or not d["frame"]:
        return None
    eg, _W, _H = _preset_eval(d, av, size_emu)
    l_, t_, r_, b_ = [_preset_param(eg, v, t) * 360.0 for v, t in d["frame"]]
    return (min(l_, r_), min(t_, b_), max(l_, r_), max(t_, b_))


def _flat_cubic(p0, c1, c2, p3, n=None):
    """Points along a cubic Bezier curve (without its start), about every 0.5 mm (in EMU)."""
    if n is None:
        ln = math.hypot(c1[0] - p0[0], c1[1] - p0[1]) + math.hypot(c2[0] - c1[0], c2[1] - c1[1]) \
            + math.hypot(p3[0] - c2[0], p3[1] - c2[1])
        n = max(8, min(2000, int(ln / 18000.0) + 1))
    out = []
    for k in range(1, n + 1):
        t = k / float(n)
        u = 1.0 - t
        out.append((u * u * u * p0[0] + 3 * u * u * t * c1[0] + 3 * u * t * t * c2[0] + t * t * t * p3[0],
                    u * u * u * p0[1] + 3 * u * u * t * c1[1] + 3 * u * t * t * c2[1] + t * t * t * p3[1]))
    return out


def preset_outline(presets, prst: str, av: dict, size_emu):
    """The visible outlines of a preset shape as PowerPoint and LibreOffice draw it: a list of
    polylines in EMU from the shape's top-left corner, or None for a preset this cannot follow."""
    d = presets.get(prst)
    if not d or not d["segs"]:
        return None
    eg, W, H = _preset_eval(d, av, size_emu)
    coords, sub = d["coords"], d["sub"]
    state = {"ci": 0, "si": 0}

    def scale():
        sw, sh = sub[state["si"]] if state["si"] < len(sub) else (0, 0)
        return (W / sw if sw else 1.0), (H / sh if sh else 1.0)

    def raw():
        if state["ci"] >= len(coords):
            raise ValueError("short preset path")
        (vx, tx), (vy, ty) = coords[state["ci"]]
        state["ci"] += 1
        return _preset_param(eg, vx, tx), _preset_param(eg, vy, ty)

    def pt():                                     # in EMU
        x, y = raw()
        fx, fy = scale()
        return x * fx * 360.0, y * fy * 360.0
    polys, poly, cur, start = [], [], None, None
    flags = {"fill": True, "stroke": True}

    def finish():
        if len(poly) > 1 and (flags["fill"] or flags["stroke"]):
            polys.append(list(poly))
        del poly[:]
    for cmd, cnt in d["segs"]:
        if cmd == 1:                              # move to
            for _k in range(max(cnt, 1)):
                finish()
                cur = start = pt()
                poly.append(cur)
        elif cmd == 2:                            # line to
            for _k in range(cnt):
                cur = pt()
                poly.append(cur)
        elif cmd in (3, 16):                      # cubic / quadratic curve to
            for _k in range(cnt):
                if cmd == 3:
                    c1, c2, p3 = pt(), pt(), pt()
                else:
                    q1, p3 = pt(), pt()
                    c1 = (cur[0] + 2.0 / 3 * (q1[0] - cur[0]), cur[1] + 2.0 / 3 * (q1[1] - cur[1]))
                    c2 = (p3[0] + 2.0 / 3 * (q1[0] - p3[0]), p3[1] + 2.0 / 3 * (q1[1] - p3[1]))
                poly.extend(_flat_cubic(cur, c1, c2, p3))
                cur = p3
        elif cmd == 17:                           # arc: radii, then start angle and swing in degrees
            for _k in range(cnt):
                wr, hr = raw()
                st, sw = raw()
                fx, fy = scale()
                wr, hr = abs(wr * fx) * 360.0, abs(hr * fy) * 360.0
                if wr < 1e-6 or hr < 1e-6 or cur is None:
                    continue
                t0 = math.atan2(wr * math.sin(math.radians(st)), hr * math.cos(math.radians(st)))
                if abs(sw) >= 360:
                    t1 = t0 + math.radians(sw)
                else:                             # the angles are measured on the stretched ellipse
                    t1 = math.atan2(wr * math.sin(math.radians(st + sw)), hr * math.cos(math.radians(st + sw)))
                    while sw > 0 and t1 < t0:
                        t1 += 2 * math.pi
                    while sw < 0 and t1 > t0:
                        t1 -= 2 * math.pi
                cx, cy = cur[0] - wr * math.cos(t0), cur[1] - hr * math.sin(t0)
                n = max(2, int(abs(t1 - t0) / math.radians(1)) + 1)
                for k in range(1, n + 1):
                    t = t0 + (t1 - t0) * k / n
                    poly.append((cx + wr * math.cos(t), cy + hr * math.sin(t)))
                cur = poly[-1]
        elif cmd == 4:                            # close
            if start is not None:
                poly.append(start)
                cur = start
        elif cmd == 5:                            # end of one path
            finish()
            flags["fill"], flags["stroke"] = True, True
            state["si"] += 1
        elif cmd == 6:
            flags["fill"] = False
        elif cmd == 7:
            flags["stroke"] = False
        elif cmd in (18, 19, 20, 21):             # shading
            pass
        else:
            raise ValueError("unsupported preset path command %d" % cmd)
    finish()
    return polys


def odp_outline_polys(eg_el, size_emu):
    """The visible outlines Impress draws for an ODP custom shape, as polylines in EMU from the
    shape's top-left corner (as if not mirrored), or None."""
    if not ga(eg_el, "draw", "enhanced-path"):
        return None
    e = _odp_enhanced(eg_el, size_emu)
    if e is None:
        return None
    eg, path, _t, (vx, vy, vw, vh), (xr, yr) = e
    sx, sy = size_emu[0] / vw / xr, size_emu[1] / vh / yr

    def tr(p):
        return (p[0] - vx) * sx, (p[1] - vy) * sy
    polys = []
    for fill, stroke, segs in enhanced_outline(path, eg):
        if not fill and not stroke:
            continue
        poly, cur, start = [], None, None
        for sg in segs:
            if sg[0] == "M":
                if len(poly) > 1:
                    polys.append(poly)
                cur = start = tr(sg[1])
                poly = [cur]
            elif sg[0] == "L":
                cur = tr(sg[1])
                poly.append(cur)
            elif sg[0] == "C":
                p3 = tr(sg[3])
                poly.extend(_flat_cubic(cur, tr(sg[1]), tr(sg[2]), p3))
                cur = p3
            elif start is not None:
                poly.append(start)
                cur = start
        if len(poly) > 1:
            polys.append(poly)
    return polys


def _outline_apart(A, B, tol):
    """True when some part of outline A lies farther than tol from every line of outline B."""
    cell = max(tol * 8.0, 1.0)
    grid = {}
    for pl in B:
        for p, q2 in zip(pl, pl[1:]):
            for gx in range(int(math.floor((min(p[0], q2[0]) - tol) / cell)),
                            int(math.floor((max(p[0], q2[0]) + tol) / cell)) + 1):
                for gy in range(int(math.floor((min(p[1], q2[1]) - tol) / cell)),
                                int(math.floor((max(p[1], q2[1]) + tol) / cell)) + 1):
                    grid.setdefault((gx, gy), []).append((p, q2))

    def near(x, y):
        for p, q2 in grid.get((int(math.floor(x / cell)), int(math.floor(y / cell))), ()):
            dx, dy = q2[0] - p[0], q2[1] - p[1]
            ll = dx * dx + dy * dy
            t = 0.0 if ll <= 0 else max(0.0, min(1.0, ((x - p[0]) * dx + (y - p[1]) * dy) / ll))
            ex, ey = p[0] + t * dx - x, p[1] + t * dy - y
            if ex * ex + ey * ey <= tol * tol:
                return True
        return False
    step = tol * 4.0
    for pl in A:
        for p, q2 in zip(pl, pl[1:]):
            n = max(1, int(math.hypot(q2[0] - p[0], q2[1] - p[1]) / step))
            for k in range(n + 1):
                if not near(p[0] + (q2[0] - p[0]) * k / n, p[1] + (q2[1] - p[1]) * k / n):
                    return True
    return False


def outlines_differ(A, B, tol=1800.0):
    """True when two outlines (polylines in EMU) differ anywhere by more than tol (0.05 mm)."""
    if not A or not B:
        return True
    return _outline_apart(A, B, tol) or _outline_apart(B, A, tol)


_PRESETS = {}


def lo_presets(soffice_cmd):
    """LibreOffice's preset definitions (cached); {} when the file cannot be found or read."""
    path = lo_presets_file(soffice_cmd)
    if not path:
        return {}
    if path not in _PRESETS:
        try:
            _PRESETS[path] = load_presets(path)
        except Exception:
            _PRESETS[path] = {}
    return _PRESETS[path]


def _preset_adjust(prst_body: str):
    """{name: value} of a prstGeom's avLst, or None for a formula other than 'val N'."""
    av = {}
    for gm in re.finditer(r'<a:gd name="(\w+)" fmla="([^"]*)"\s*/>', prst_body or ""):
        vm = re.match(r"val (-?\d+)$", gm.group(2))
        if not vm:
            return None
        av[gm.group(1)] = float(vm.group(1))
    return av


def fix_preset_outlines(pkg: Package, pairs_by_slide, rep: Report, soffice_cmd=None):
    """LibreOffice writes many Impress shapes as the PowerPoint shape of the same name; some of
    those are drawn differently (a folded corner that keeps its size, a flatter wave, a smile of
    another curve ...).  Each preset is compared with Impress's own outline at the shape's size;
    where they differ by more than 0.05 mm anywhere, Impress's exact outline is written instead
    (still an editable shape with its text, fill and line)."""
    presets = None
    done = {}
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if p["tag"] != "sp" or o["el"].tag != q("draw", "custom-shape"):
                continue
            eg = o["el"].find(q("draw", "enhanced-geometry"))
            g = o.get("geom")
            if eg is None or not g or g[2] <= 0 or g[3] <= 0 or not ga(eg, "draw", "enhanced-path") \
                    or ga(eg, "draw", "text-path") == "true":
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            if not _flips_agree(eg, blk):
                continue
            mp = re.search(r'<a:prstGeom prst="(\w+)"\s*(?:/>|>(.*?)</a:prstGeom>)', blk, re.S)
            if not mp:
                continue
            av = _preset_adjust(mp.group(2))
            if av is None:
                continue
            if presets is None:
                presets = lo_presets(soffice_cmd)
            try:
                B = preset_outline(presets, mp.group(1), av, (g[2], g[3]))
                A = odp_outline_polys(eg, (g[2], g[3])) if B else None
                if not A or not outlines_differ(A, B):
                    continue
            except Exception:                     # a formula this writer cannot follow: keep the preset
                continue
            geo = odp_shape_outline(eg, (g[2], g[3]))
            if not geo:
                continue
            blk = blk[:mp.start()] + geo + blk[mp.end():]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            kind = ga(eg, "draw", "type", "") or mp.group(1)
            done[kind] = done.get(kind, 0) + 1
    if done:
        rep.add("ok", "Shapes", "%d shape(s) drawn with Impress's exact outline, because PowerPoint's built-in "
                "shape of that name looks different: %s" % (sum(done.values()), ", ".join(
                    "%s%s" % (k, " (%d)" % v if v > 1 else "") for k, v in sorted(done.items()))))


_INSET_DEFAULT = {"lIns": 91440, "tIns": 45720, "rIns": 91440, "bIns": 45720}


def fix_shape_text_area(pkg: Package, pairs_by_slide, rep: Report, soffice_cmd=None):
    """Text inside custom shapes (triangles, arrows, stars, callouts ...) is laid out in the shape's
    text area.  LibreOffice writes outlines whose text area is the whole box, and presets whose
    text area differs from Impress's: the text then sits elsewhere.  Outlines get Impress's area;
    presets keep their identity and the difference goes into the text margins."""
    presets, done, kept = None, 0, 0
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if p["tag"] != "sp" or o["el"].tag != q("draw", "custom-shape"):
                continue
            eg = o["el"].find(q("draw", "enhanced-geometry"))
            g = o.get("geom")
            if eg is None or ga(eg, "draw", "text-path") == "true" or not g or g[2] <= 0 or g[3] <= 0:
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            if not re.search(r"<a:t>[^<]", blk):
                continue                          # no text: nothing is placed in the area
            area = odp_text_area(eg, (g[2], g[3]))
            if area is None:
                continue
            W, H = float(g[2]), float(g[3])
            mc = re.search(r"<a:custGeom>.*?</a:custGeom>", blk, re.S)
            mp = re.search(r'<a:prstGeom prst="(\w+)"\s*(?:/>|>(.*?)</a:prstGeom>)', blk, re.S)
            if not _flips_agree(eg, blk):
                continue
            if mc:
                geo = mc.group(0)
                rm = re.search(r"<a:rect\b[^>]*/>", geo)
                if rm:
                    ra = dict(re.findall(r'\s([ltrb])="([^"]*)"', rm.group(0)))
                    if ra.get("l") not in ("l", "0") or ra.get("t") not in ("t", "0") \
                            or ra.get("r") not in ("r", "w") or ra.get("b") not in ("b", "h"):
                        continue                  # a text rectangle of its own (already Impress's)
                if max(abs(area[0]), abs(area[1]), abs(W - area[2]), abs(H - area[3])) < 360:
                    continue                      # the area is the whole box (within 0.01 mm)
                if re.search(r'<a:gd name="tx[LTRB]"', geo):
                    continue
                gd = "".join('<a:gd name="%s" fmla="*/ %s %d %d"/>' % (n, dim, round(v), round(full))
                             for n, dim, v, full in (("txL", "w", area[0], W), ("txT", "h", area[1], H),
                                                     ("txR", "w", area[2], W), ("txB", "h", area[3], H)))
                rect = '<a:rect l="txL" t="txT" r="txR" b="txB"/>'
                if "<a:gdLst/>" in geo:
                    geo = geo.replace("<a:gdLst/>", "<a:gdLst>%s</a:gdLst>" % gd, 1)
                elif "</a:gdLst>" in geo:
                    geo = geo.replace("</a:gdLst>", gd + "</a:gdLst>", 1)
                elif "<a:avLst/>" in geo:
                    geo = geo.replace("<a:avLst/>", "<a:avLst/><a:gdLst>%s</a:gdLst>" % gd, 1)
                else:
                    continue
                if rm:
                    geo = re.sub(r"<a:rect\b[^>]*/>", rect, geo, count=1)
                elif "<a:pathLst" in geo:
                    geo = geo.replace("<a:pathLst", rect + "<a:pathLst", 1)
                else:
                    continue
                blk = blk[:mc.start()] + geo + blk[mc.end():]
            elif mp:
                if presets is None:
                    presets = lo_presets(soffice_cmd)
                av = _preset_adjust(mp.group(2))
                pr = preset_text_rect(presets, mp.group(1), av, (W, H)) if av is not None else None
                if pr is None:
                    continue
                delta = {"lIns": area[0] - pr[0], "tIns": area[1] - pr[1],
                         "rIns": pr[2] - area[2], "bIns": pr[3] - area[3]}
                # both areas are worked out unmirrored; a mirrored shape mirrors them, and its margins
                # follow the text, which stays upright when mirrored left-right and turns upside down
                # when mirrored up-down (Impress, PowerPoint and LibreOffice alike): the left/right
                # margins change sides when exactly one mirror applies, top/bottom never do
                if (ga(eg, "draw", "mirror-horizontal") == "true") != (ga(eg, "draw", "mirror-vertical") == "true"):
                    delta["lIns"], delta["rIns"] = delta["rIns"], delta["lIns"]
                if max(abs(v) for v in delta.values()) < 360:
                    continue                      # the same area (within 0.01 mm)
                bm = re.search(r"<a:bodyPr\b[^>]*?/?>", blk)
                if not bm:
                    continue
                tag = bm.group(0)
                new = {}
                for a, dv in delta.items():
                    am = re.search(r'\s%s="(-?\d+)"' % a, tag)
                    new[a] = (int(am.group(1)) if am else _INSET_DEFAULT[a]) + int(round(dv))
                if min(new.values()) < 0:         # would need a negative margin: Impress's own outline,
                    geo = None                    # text area included, instead of the preset
                    if _flips_agree(eg, blk):
                        geo = odp_shape_outline(eg, (W, H))
                    if not geo:
                        kept += 1
                        continue
                    blk = blk[:mp.start()] + geo + blk[mp.end():]
                else:
                    for a, v in new.items():
                        tag = _set_attr(tag, a, str(v))
                    blk = blk[:bm.start()] + tag + blk[bm.end():]
            else:
                continue
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            done += 1
    if done:
        rep.add("ok", "Shapes", "the text inside %d shape(s) (triangles, arrows, stars, callouts ...) is placed "
                "in the same area of the shape as in Impress (LibreOffice moves it)" % done)
    if kept:
        rep.add("info", "Shapes", "the text area of %d shape(s) is larger in Impress than PowerPoint allows "
                "for that shape; their text may sit slightly differently" % kept)


# --- connectors and arrowheads -----------------------------------------------------
# PowerPoint's connection points of its built-in shapes, in its own order, for the shapes whose points
# follow one of two patterns (derived from the shape definitions of the Office Open XML standard, as
# LibreOffice 26.8 lists them): the middle of each side (top, left, bottom, right) ...
CXN_RECT4 = {"bracePair", "bracketPair", "diamond", "flowChartAlternateProcess", "flowChartDecision",
             "flowChartDelay", "flowChartDisplay", "flowChartInternalStorage", "flowChartMagneticTape",
             "flowChartOffpageConnector", "flowChartPredefinedProcess", "flowChartPreparation",
             "flowChartProcess", "flowChartPunchedCard", "flowChartSort", "flowChartTerminator",
             "foldedCorner", "frame", "leftRightArrowCallout", "plaque", "plus", "quadArrow",
             "quadArrowCallout", "rect", "round1Rect", "roundRect", "star24", "star32", "star4", "sun",
             "upDownArrowCallout"}
# ... or eight points around an ellipse (top, then counter-clockwise every 45 degrees).
CXN_ELLIPSE8 = {"donut", "ellipse", "flowChartConnector", "flowChartOr", "flowChartSummingJunction",
                "noSmoking", "smileyFace"}


def _dml_guides(gd_xml: str, w: float, h: float):
    """{name: value} of a DrawingML guide list for a w x h box (EMU); ValueError on anything unknown."""
    ss = min(w, h)
    v = {"w": w, "h": h, "l": 0.0, "t": 0.0, "r": w, "b": h, "hc": w / 2.0, "vc": h / 2.0, "ss": ss,
         "ls": max(w, h), "cd2": 10800000.0, "cd4": 5400000.0, "cd8": 2700000.0, "3cd4": 16200000.0,
         "3cd8": 8100000.0, "5cd8": 13500000.0, "7cd8": 18900000.0}
    for n in (2, 3, 4, 5, 6, 8, 10, 12, 16, 32):
        v["wd%d" % n], v["hd%d" % n], v["ssd%d" % n] = w / n, h / n, ss / n
    v["wd3"], v["hd3"] = w / 3.0, h / 3.0

    def val(t):
        return v[t] if t in v else float(t)
    rad = math.pi / 10800000.0
    for name, f in re.findall(r'<a:gd name="([^"]+)" fmla="([^"]*)"', gd_xml or ""):
        p = f.split()
        if not p:
            raise ValueError("empty formula")
        op, a = p[0], [val(x) for x in p[1:]]
        if op == "val":
            r = a[0]
        elif op == "*/":
            r = a[0] * a[1] / a[2]
        elif op == "+-":
            r = a[0] + a[1] - a[2]
        elif op == "+/":
            r = (a[0] + a[1]) / a[2]
        elif op == "?:":
            r = a[1] if a[0] > 0 else a[2]
        elif op == "abs":
            r = abs(a[0])
        elif op == "at2":
            r = math.atan2(a[1], a[0]) / rad
        elif op == "cat2":
            r = a[0] * math.cos(math.atan2(a[2], a[1]))
        elif op == "sat2":
            r = a[0] * math.sin(math.atan2(a[2], a[1]))
        elif op == "cos":
            r = a[0] * math.cos(a[1] * rad)
        elif op == "sin":
            r = a[0] * math.sin(a[1] * rad)
        elif op == "tan":
            r = a[0] * math.tan(a[1] * rad)
        elif op == "max":
            r = max(a[0], a[1])
        elif op == "min":
            r = min(a[0], a[1])
        elif op == "mod":
            r = math.sqrt(a[0] ** 2 + a[1] ** 2 + a[2] ** 2)
        elif op == "pin":
            r = a[0] if a[1] < a[0] else a[2] if a[1] > a[2] else a[1]
        elif op == "sqrt":
            r = math.sqrt(a[0])
        else:
            raise ValueError("unknown formula " + op)
        v[name] = r
    return v


def _connection_sites(blk: str, presets, w: float, h: float):
    """PowerPoint's connection points of one shape as [(x, y)] in EMU from its unrotated top-left
    corner, in PowerPoint's order; [] for an outline without any; None when they are not known."""
    mp = re.search(r'<a:prstGeom prst="(\w+)"\s*(?:/>|>(.*?)</a:prstGeom>)', blk, re.S)
    if mp:
        prst, d = mp.group(1), presets.get(mp.group(1))
        av = _preset_adjust(mp.group(2))
        if prst in CXN_RECT4:
            return [(w / 2.0, 0.0), (0.0, h / 2.0), (w / 2.0, h), (w, h / 2.0)]
        if prst in CXN_ELLIPSE8:                     # (24.2's list puts the ellipse's lowest point wrong)
            c = math.cos(math.pi / 4.0)
            il, ir, it, ib = w / 2.0 * (1 - c), w / 2.0 * (1 + c), h / 2.0 * (1 - c), h / 2.0 * (1 + c)
            return [(w / 2.0, 0.0), (il, it), (0.0, h / 2.0), (il, ib), (w / 2.0, h), (ir, ib),
                    (w, h / 2.0), (ir, it)]
        if d and d.get("glue") and av is not None:  # LibreOffice 24.2 lists 11 shapes, 26.8 all of them
            eg, _W, _H = _preset_eval(d, av, (w, h))
            return [(_preset_param(eg, vx, tx) * 360.0, _preset_param(eg, vy, ty) * 360.0)
                    for (vx, tx), (vy, ty) in d["glue"]]
        return None
    mc = re.search(r"<a:custGeom>(.*?)</a:custGeom>", blk, re.S)
    if not mc:
        return None
    cl = re.search(r"<a:cxnLst\s*/>|<a:cxnLst>(.*?)</a:cxnLst>", mc.group(1), re.S)
    if not cl or not cl.group(1):
        return []
    gd = re.search(r"<a:gdLst>(.*?)</a:gdLst>", mc.group(1), re.S)
    v = _dml_guides(gd.group(1) if gd else "", w, h)
    out = []
    for x, y in re.findall(r'<a:pos x="([^"]+)" y="([^"]+)"\s*/>', cl.group(1)):
        out.append((v[x] if x in v else float(x), v[y] if y in v else float(y)))
    return out


def _xfrm_attrs(blk: str):
    """(x, y, cx, cy, rot_deg, flipH, flipV) of the first a:xfrm in a shape block, or None."""
    m = re.search(r'<a:xfrm\b([^>]*)>\s*<a:off x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*/>', blk)
    if not m:
        return None
    at = m.group(1)
    rot = re.search(r'\brot="(-?\d+)"', at)
    return (float(m.group(2)), float(m.group(3)), float(m.group(4)), float(m.group(5)),
            int(rot.group(1)) / 60000.0 if rot else 0.0, bool(re.search(r'\bflipH="(1|true)"', at)),
            bool(re.search(r'\bflipV="(1|true)"', at)))


def _to_slide(xf, px: float, py: float):
    """A point of a shape's own box (EMU from its top-left corner) on the slide: flipped, then turned
    about the centre, as PowerPoint draws it."""
    x, y, w, h, rot, fh, fv = xf
    if fh:
        px = w - px
    if fv:
        py = h - py
    a = math.radians(rot)
    dx, dy = px - w / 2.0, py - h / 2.0
    return (x + w / 2.0 + dx * math.cos(a) - dy * math.sin(a), y + h / 2.0 + dx * math.sin(a) + dy * math.cos(a))


def _from_slide(xf, sx: float, sy: float):
    x, y, w, h, rot, fh, fv = xf
    a = -math.radians(rot)
    dx, dy = sx - x - w / 2.0, sy - y - h / 2.0
    px, py = w / 2.0 + dx * math.cos(a) - dy * math.sin(a), h / 2.0 + dx * math.sin(a) + dy * math.cos(a)
    return (w - px if fh else px), (h - py if fv else py)


def _top_level_blocks(s: str):
    """{id: (tag, start, end)} of shapes that lie directly on the slide (not inside a group)."""
    out, twice = {}, set()
    tree = re.search(r"<p:spTree>", s)
    if not tree:
        return out
    pos, depth, open_ = tree.end(), 0, None
    for m in re.finditer(r"<(/?)p:(sp|pic|cxnSp|grpSp|graphicFrame)\b[^>]*?(/?)>", s[pos:]):
        st = pos + m.start()
        if m.group(1):
            depth -= 1
            if depth == 0 and open_:
                tag, start = open_
                cm = re.search(r'<p:cNvPr\s+id="(\d+)"', s[start:st])
                if cm:
                    k = int(cm.group(1))
                    if k in out:                     # e.g. both halves of an mc:AlternateContent
                        twice.add(k)
                    out[k] = (tag, start, pos + m.end())
            continue
        if m.group(3):
            continue
        if depth == 0:
            open_ = (m.group(2), st)
        depth += 1
    for k in twice:
        del out[k]
    return out


def _svg_path_segments(d: str):
    """[(op, points)] of an SVG path with absolute coordinates: ('M', [p]), ('L', [p]) or ('C', [c1, c2, p]);
    ValueError for arcs."""
    toks = re.findall(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    nargs = {"M": 2, "L": 2, "T": 2, "H": 1, "V": 1, "C": 6, "S": 4, "Q": 4}
    out, cmd, i = [], None, 0
    x = y = sx = sy = 0.0
    last_c = None
    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd, i = t, i + 1
            if cmd in "Zz":
                out.append(("L", [(sx, sy)]))
                x, y, last_c = sx, sy, None
            elif cmd in "Aa":
                raise ValueError("arc in path")
            continue
        if cmd is None or cmd in "Zz":
            raise ValueError("bad path")
        up, rel = cmd.upper(), cmd.islower()
        n = nargs[up]
        if i + n > len(toks):
            break
        a = [float(v) for v in toks[i:i + n]]
        i += n
        if up == "H":
            a = [a[0] + (x if rel else 0.0), y]
        elif up == "V":
            a = [x, a[0] + (y if rel else 0.0)]
        elif rel:
            a = [v + (x if k % 2 == 0 else y) for k, v in enumerate(a)]
        pts = [(a[k], a[k + 1]) for k in range(0, len(a), 2)]
        if up in ("S", "T"):                          # smooth: mirror the previous control point
            c0 = (2 * x - last_c[0], 2 * y - last_c[1]) if last_c else (x, y)
            pts = [c0] + pts
            up = "C" if up == "S" else "Q"
        if up == "Q":                                 # quadratic -> cubic
            q, e = pts
            pts = [(x + 2.0 / 3 * (q[0] - x), y + 2.0 / 3 * (q[1] - y)),
                   (e[0] + 2.0 / 3 * (q[0] - e[0]), e[1] + 2.0 / 3 * (q[1] - e[1])), e]
            up = "C"
        if up == "M":
            out.append(("M", [pts[0]]))
            sx, sy = pts[0]
            cmd = "l" if rel else "L"
        elif up == "C":
            out.append(("C", pts))
        else:
            out.append(("L", [pts[0]]))
        last_c = pts[-2] if up == "C" else None
        x, y = pts[-1]
    return out


def _segments_polyline(segs):
    """The points along a path's segments (curves about every 0.5 mm)."""
    pl = []
    for op, pts in segs:
        if op == "C" and pl:
            pl.extend(_flat_cubic(pl[-1], pts[0], pts[1], pts[2]))
        else:
            pl.append(pts[-1])
    return pl


def _route_geometry(segs):
    """(xfrm, custGeom) XML drawing a connector exactly along segs (slide EMU)."""
    allp = [p for _op, pts in segs for p in pts]
    x0, y0 = min(p[0] for p in allp), min(p[1] for p in allp)
    w = max(1, int(round(max(p[0] for p in allp) - x0)))
    h = max(1, int(round(max(p[1] for p in allp) - y0)))

    def pt(p):
        return '<a:pt x="%d" y="%d"/>' % (round(p[0] - x0), round(p[1] - y0))
    body = []
    for op, pts in segs:
        if op == "M":
            body.append("<a:moveTo>%s</a:moveTo>" % pt(pts[0]))
        elif op == "L":
            body.append("<a:lnTo>%s</a:lnTo>" % pt(pts[0]))
        else:
            body.append("<a:cubicBezTo>%s</a:cubicBezTo>" % "".join(pt(p) for p in pts))
    xfrm = '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (round(x0), round(y0), w, h)
    geo = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
           '<a:pathLst><a:path w="%d" h="%d" fill="none">%s</a:path></a:pathLst></a:custGeom>' % (w, h, "".join(body)))
    return xfrm, geo


def _bent_connector(segs):
    """(xfrm, prstGeom) XML of PowerPoint's elbow connector (bentConnector2-5) or straight connector that
    runs exactly along a route of horizontal and vertical segments (slide EMU), or None."""
    if any(op != "L" for op, _ in segs[1:]):
        return None
    pts = [segs[0][1][0]] + [p[0] for _op, p in segs[1:]]
    clean = [pts[0]]
    for pt in pts[1:]:                                  # drop zero-length steps, merge straight runs
        if math.hypot(pt[0] - clean[-1][0], pt[1] - clean[-1][1]) < 360:
            continue
        if len(clean) >= 2:
            a, b = clean[-2], clean[-1]
            if abs((b[0] - a[0]) * (pt[1] - b[1]) - (b[1] - a[1]) * (pt[0] - b[0])) < 360 * math.hypot(pt[0] - a[0], pt[1] - a[1]):
                clean[-1] = pt
                continue
        clean.append(pt)
    n = len(clean) - 1
    if n < 1 or n > 5:
        return None
    for a, b in zip(clean, clean[1:]):
        if abs(a[0] - b[0]) > 720 and abs(a[1] - b[1]) > 720:
            return None                                 # a slanted part: not an elbow connector
    p0, pn = clean[0], clean[-1]
    d1 = (clean[1][0] - p0[0], clean[1][1] - p0[1])
    u = (d1[0] / math.hypot(*d1), d1[1] / math.hypot(*d1))
    v = (-u[1], u[0])
    net = (pn[0] - p0[0], pn[1] - p0[1])
    nu, nv = net[0] * u[0] + net[1] * u[1], net[0] * v[0] + net[1] * v[1]
    if n == 1:
        e, f, w, h = u, v, abs(nu), 0.0
    else:
        if abs(nu) < 360 or abs(nv) < 360:
            return None                                 # the ends line up: no box to stretch it in
        e = u if nu > 0 else (-u[0], -u[1])
        f = v if nv > 0 else (-v[0], -v[1])
        w, h = abs(nu), abs(nv)

    def loc(pt):                                        # a route point in the connector's own box
        dx, dy = pt[0] - p0[0], pt[1] - p0[1]
        return dx * e[0] + dy * e[1], dx * f[0] + dy * f[1]
    lp = [loc(pt) for pt in clean]
    prst = "straightConnector1" if n == 1 else "bentConnector%d" % n
    adj = []
    if n >= 3:
        adj.append(("adj1", lp[1][0] / w))
    if n >= 4:
        adj.append(("adj2", lp[2][1] / h))
    if n == 5:
        adj.append(("adj3", lp[3][0] / w))
    flip = e[0] * f[1] - e[1] * f[0] < 0
    ang = int(round(math.degrees(math.atan2(e[1], e[0])) % 360.0 * 60000)) % 21600000
    cx, cy = (p0[0] + pn[0]) / 2.0, (p0[1] + pn[1]) / 2.0
    xfrm = '<a:xfrm%s%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (
        ' rot="%d"' % ang if ang else "", ' flipV="1"' if flip else "",
        round(cx - w / 2.0), round(cy - h / 2.0), round(w), round(h))
    geo = '<a:prstGeom prst="%s"><a:avLst>%s</a:avLst></a:prstGeom>' % (
        prst, "".join('<a:gd name="%s" fmla="val %d"/>' % (k, round(val * 100000)) for k, val in adj))
    return xfrm, geo


def _impress_route(d: str, start, end):
    """Impress's connector route from the SVG drawing (1/100 mm, the line shortened under its arrowheads),
    in EMU from start to end, or None."""
    segs = [(op, [(p[0] * 360.0, p[1] * 360.0) for p in pts]) for op, pts in _svg_path_segments(d)]
    if len(segs) < 2 or segs[0][0] != "M" or any(op == "M" for op, _ in segs[1:]):
        return None
    first, last = segs[0][1][0], segs[-1][1][-1]
    if math.hypot(first[0] - start[0], first[1] - start[1]) > 360000 or \
            math.hypot(last[0] - end[0], last[1] - end[1]) > 360000:
        return None                                    # not this connector's ends (over 1 cm away)
    segs[0] = ("M", [start])                           # the full length, as the connector runs
    segs[-1] = (segs[-1][0], segs[-1][1][:-1] + [end])
    return segs


def _reverse_connector(blk: str, xf, odp_s, odp_e):
    """The connector block drawn from odp_s to odp_e when LibreOffice wrote it back to front (its
    arrowheads then point the wrong way in PowerPoint), the route unchanged; None if it cannot."""
    prst = re.search(r'<a:prstGeom prst="(\w+)"', blk).group(1)
    x, y, w, h, rot, fh, fv = xf
    xm = re.search(r"<a:xfrm\b[^>]*>.*?</a:xfrm>", blk, re.S)
    if prst in ("straightConnector1", "bentConnector3", "curvedConnector3"):
        # turned half round about its centre: same route, other way; the middle segment mirrors
        xt = re.match(r"<a:xfrm\b[^>]*>", xm.group(0)).group(0)
        new_x = _set_attr(xt, "rot", str(int(round((rot + 180.0) % 360.0 * 60000)) % 21600000)) + xm.group(0)[len(xt):]
        out = blk[:xm.start()] + new_x + blk[xm.end():]
        if prst != "straightConnector1":
            am = re.search(r'<a:gd name="adj1" fmla="val (-?\d+)"\s*/>', out)
            adj = int(am.group(1)) if am else 50000
            gd = '<a:gd name="adj1" fmla="val %d"/>' % (100000 - adj)
            if am:
                out = out.replace(am.group(0), gd, 1)
            else:
                out = re.sub(r'(<a:prstGeom prst="%s")\s*(?:/>|>\s*(?:<a:avLst\s*/>)?\s*</a:prstGeom>)' % prst,
                             lambda m: m.group(1) + "><a:avLst>%s</a:avLst></a:prstGeom>" % gd, out, count=1)
        return out
    if prst not in ("bentConnector2", "curvedConnector2"):
        return None
    # one bend: start, corner, end; drawn from the old end over the same corner to the old start
    S, C, E = _to_slide(xf, 0.0, 0.0), _to_slide(xf, w, 0.0), _to_slide(xf, w, h)
    w2, h2 = math.hypot(C[0] - E[0], C[1] - E[1]), math.hypot(S[0] - C[0], S[1] - C[1])
    if w2 < 1 and h2 < 1:
        return None
    u = ((C[0] - E[0]) / w2, (C[1] - E[1]) / w2) if w2 >= 1 else None
    v = ((S[0] - C[0]) / h2, (S[1] - C[1]) / h2) if h2 >= 1 else None
    if u is None:
        u = (v[1], -v[0])
    if v is None:
        v = (-u[1], u[0])
    flip = u[0] * v[1] - u[1] * v[0] < 0
    ang = math.degrees(math.atan2(u[1], u[0])) % 360.0
    cx, cy = (E[0] + S[0]) / 2.0, (E[1] + S[1]) / 2.0
    attrs = (' rot="%d"' % (int(round(ang * 60000)) % 21600000) if int(round(ang * 60000)) % 21600000 else "") + \
        (' flipV="1"' if flip else "")
    new = '<a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (
        attrs, round(cx - w2 / 2.0), round(cy - h2 / 2.0), round(w2), round(h2))
    return blk[:xm.start()] + new + blk[xm.end():]


def fix_connectors(pkg: Package, pairs_by_slide, rep: Report, soffice_cmd=None, oslides=None, routes=None):
    """A connector glued to a shape names one of the shape's connection points; PowerPoint re-routes
    the connector to that point as soon as the shape is moved, and LibreOffice does so when it opens
    the file.  LibreOffice 24.2 and newer write Impress's glue-point number, which is a different
    point on an ellipse and on many other shapes; the point that really lies under the connector's end
    is written instead.  Outlines get a connection point there; a built-in shape that has none there
    keeps the connector where it is, unglued (it would jump otherwise).
    Connectors written back to front are turned round; where PowerPoint's connector of that kind runs
    elsewhere than Impress's (Impress's 'line connector' has a slanted middle part, its curves bend
    their own way), the connector follows Impress's route exactly (routes: from odp_layout_boxes)."""
    presets, fixed, added, loose, turned, rerouted, drawn = None, 0, 0, 0, 0, 0, 0
    drawn_ids = pkg.cxn_drawn = {}                   # part -> ids of connectors now drawn as line shapes
    tol = 5400.0                                     # 0.15 mm
    odp_ends, odp_route = {}, {}                     # (part, id) -> ODP start and end point / route
    route_of = {}
    for si, sl in enumerate(oslides or []):
        conns = [el for el in sl["page"].iter(q("draw", "connector"))]
        rts = (routes or {}).get(sl["name"])
        if rts is not None and len(rts) == len(conns):
            for el, d in zip(conns, rts):
                route_of[id(el)] = d
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            el = o["el"]
            if p["tag"] == "cxnSp" and local(el.tag) == "connector" and not ga(el, "draw", "transform"):
                pts = [length_emu(ga(el, "svg", a)) for a in ("x1", "y1", "x2", "y2")]
                if None not in pts:
                    ends = ((pts[0], pts[1]), (pts[2], pts[3]))
                    odp_ends[(p["part"], p["id"])] = ends
                    if route_of.get(id(el)):
                        try:
                            odp_route[(p["part"], p["id"])] = _impress_route(route_of[id(el)], *ends)
                        except Exception:
                            pass
    for part in pkg.slide_parts():
        s = pkg.text(part)
        if "<p:cxnSp>" not in s:
            continue
        blocks = _top_level_blocks(s)
        edits = []                                   # (start, end, new text), applied back to front
        site_adds = {}                               # shape id -> [new local points]
        for cid, (tag, start, end) in blocks.items():
            if tag != "cxnSp":
                continue
            blk = s[start:end]
            cxf = _xfrm_attrs(blk)
            if not cxf or not re.search(r'<a:prstGeom prst="(?:straight|bent|curved)Connector\d"', blk):
                continue
            oe = odp_ends.get((part, cid))
            new_blk = blk
            if oe:
                ps, pe = _to_slide(cxf, 0.0, 0.0), _to_slide(cxf, cxf[2], cxf[3])

                def near(a, b):
                    return math.hypot(a[0] - b[0], a[1] - b[1]) <= tol
                if near(ps, oe[1]) and near(pe, oe[0]) and not near(ps, oe[0]):
                    rb = _reverse_connector(new_blk, cxf, oe[0], oe[1])
                    nxf = _xfrm_attrs(rb) if rb else None
                    if nxf and near(_to_slide(nxf, 0.0, 0.0), oe[0]) and near(_to_slide(nxf, nxf[2], nxf[3]), oe[1]):
                        new_blk, cxf = rb, nxf
                        turned += 1
                segs = odp_route.get((part, cid))
                mp = re.search(r'<a:prstGeom prst="(\w+)"\s*(?:/>|>(.*?)</a:prstGeom>)', new_blk, re.S)
                if segs and mp:
                    if presets is None:
                        presets = lo_presets(soffice_cmd)
                    av = _preset_adjust(mp.group(2))
                    try:
                        mine = preset_outline(presets, mp.group(1), av, (max(cxf[2], 1.0), max(cxf[3], 1.0))) \
                            if av is not None else None
                    except Exception:
                        mine = None
                    if mine:
                        mine = [[_to_slide(cxf, *pt) for pt in pl] for pl in mine]
                        route = [_segments_polyline(segs)]
                        if outlines_differ(route, mine):
                            fit = _bent_connector(segs)   # PowerPoint's own elbow connector if it can
                            if fit:
                                fx = _xfrm_attrs(fit[0])
                                fm = re.search(r'prst="(\w+)"><a:avLst>(.*?)</a:avLst>', fit[1])
                                try:
                                    fo = preset_outline(presets, fm.group(1), _preset_adjust(fm.group(2)),
                                                        (max(fx[2], 1.0), max(fx[3], 1.0)))
                                    if not fo or outlines_differ(route, [[_to_slide(fx, *pt) for pt in pl]
                                                                         for pl in fo]):
                                        fit = None
                                except Exception:
                                    fit = None
                            xfrm, geo = fit or _route_geometry(segs)
                            xm = re.search(r"<a:xfrm\b[^>]*>.*?</a:xfrm>", new_blk, re.S)
                            new_blk = new_blk[:xm.start()] + xfrm + new_blk[xm.end():]
                            new_blk = re.sub(r'<a:prstGeom prst="\w+"\s*(?:/>|>.*?</a:prstGeom>)',
                                             lambda m_: geo, new_blk, count=1, flags=re.S)
                            cxf = _xfrm_attrs(new_blk)
                            if fit:
                                rerouted += 1
                            else:
                                # no PowerPoint connector runs like this (and LibreOffice redraws a connector
                                # from its box corners): a plain line shape along the exact route, unglued
                                loose += len(re.findall(r"<a:(?:st|end)Cxn\b[^>]*/>", new_blk))
                                new_blk = re.sub(r"<p:cNvCxnSpPr\b(?:[^>]*/>|.*?</p:cNvCxnSpPr>)", "<p:cNvSpPr/>",
                                                 new_blk, count=1, flags=re.S)
                                new_blk = re.sub(r"^<p:cxnSp\b", "<p:sp", new_blk)
                                new_blk = re.sub(r"</p:cxnSp>$", "</p:sp>", new_blk)
                                new_blk = new_blk.replace("<p:nvCxnSpPr>", "<p:nvSpPr>", 1).replace(
                                    "</p:nvCxnSpPr>", "</p:nvSpPr>", 1)
                                drawn += 1
                                drawn_ids.setdefault(part, set()).add(cid)
                                edits.append((start, end, new_blk))
                                continue
            ends = oe or (_to_slide(cxf, 0.0, 0.0), _to_slide(cxf, cxf[2], cxf[3]))
            for which, (ex, ey) in (("stCxn", ends[0]), ("endCxn", ends[1])):
                cm = re.search(r'<a:%s id="(\d+)" idx="(\d+)"\s*/>' % which, new_blk)
                if not cm:
                    continue
                tid, idx = int(cm.group(1)), int(cm.group(2))
                tgt = blocks.get(tid)
                if not tgt or tgt[0] not in ("sp", "pic"):
                    continue
                tblk = s[tgt[1]:tgt[2]]
                txf = _xfrm_attrs(tblk)
                if not txf or txf[2] <= 0 or txf[3] <= 0:
                    continue
                if presets is None:
                    presets = lo_presets(soffice_cmd)
                try:
                    sites = _connection_sites(tblk, presets, txf[2], txf[3])
                except Exception:
                    sites = None
                if sites is None:
                    continue
                sites = sites + site_adds.get(tid, [])
                best = min(range(len(sites)), default=None,
                           key=lambda k: math.hypot(_to_slide(txf, *sites[k])[0] - ex, _to_slide(txf, *sites[k])[1] - ey))
                if best is not None:
                    bx, by = _to_slide(txf, *sites[best])
                    if math.hypot(bx - ex, by - ey) <= tol:
                        if best != idx:
                            new_blk = new_blk.replace(cm.group(0), '<a:%s id="%d" idx="%d"/>' % (which, tid, best), 1)
                            fixed += 1
                        continue
                if "<a:custGeom>" in tblk:          # an outline: give it a connection point right there
                    site_adds.setdefault(tid, []).append(_from_slide(txf, ex, ey))
                    new_blk = new_blk.replace(cm.group(0), '<a:%s id="%d" idx="%d"/>' % (which, tid, len(sites)), 1)
                    added += 1
                else:                                 # no such point on PowerPoint's shape: keep it in place
                    new_blk = new_blk.replace(cm.group(0), "", 1)
                    loose += 1
            if new_blk != blk:
                edits.append((start, end, new_blk))
        for tid, pts in site_adds.items():
            tag, start, end = blocks[tid]
            tblk = s[start:end]
            txf = _xfrm_attrs(tblk)
            mc = re.search(r"<a:custGeom>(.*?)</a:custGeom>", tblk, re.S)
            geo = mc.group(0)
            used = set(re.findall(r'<a:gd name="([^"]+)"', geo))
            gds, cxns = [], []
            for k, (px, py) in enumerate(pts):
                n = 1
                while "cxnX%d" % n in used:
                    n += 1
                used.update(("cxnX%d" % n, "cxnY%d" % n))
                gds.append('<a:gd name="cxnX%d" fmla="*/ w %d 100000"/><a:gd name="cxnY%d" fmla="*/ h %d 100000"/>'
                           % (n, round(px / txf[2] * 100000), n, round(py / txf[3] * 100000)))
                fx, fy = px / txf[2], py / txf[3]       # the side it leaves from
                side = min((fy, 16200000), (fx, 10800000), (1 - fy, 5400000), (1 - fx, 0))[1]
                cxns.append('<a:cxn ang="%d"><a:pos x="cxnX%d" y="cxnY%d"/></a:cxn>' % (side, n, n))
            if re.search(r"<a:gdLst\s*/>", geo):
                geo = re.sub(r"<a:gdLst\s*/>", "<a:gdLst>%s</a:gdLst>" % "".join(gds), geo, count=1)
            elif "</a:gdLst>" in geo:
                geo = geo.replace("</a:gdLst>", "".join(gds) + "</a:gdLst>", 1)
            else:
                geo = geo.replace("<a:custGeom>", "<a:custGeom><a:avLst/><a:gdLst>%s</a:gdLst>" % "".join(gds), 1) \
                    if "<a:avLst" not in geo else re.sub(r"(<a:avLst\s*/>|</a:avLst>)", lambda m: m.group(1) +
                                                         "<a:gdLst>%s</a:gdLst>" % "".join(gds), geo, count=1)
            if re.search(r"<a:cxnLst\s*/>", geo):
                geo = re.sub(r"<a:cxnLst\s*/>", "<a:cxnLst>%s</a:cxnLst>" % "".join(cxns), geo, count=1)
            elif "</a:cxnLst>" in geo:
                geo = geo.replace("</a:cxnLst>", "".join(cxns) + "</a:cxnLst>", 1)
            else:
                anchor = re.search(r"<a:rect\b|<a:pathLst\b", geo)
                if not anchor:
                    raise ValueError("outline without a path list")
                geo = geo[:anchor.start()] + ("<a:ahLst/>" if "<a:ahLst" not in geo else "") + \
                    "<a:cxnLst>%s</a:cxnLst>" % "".join(cxns) + geo[anchor.start():]
            edits.append((start, end, tblk[:mc.start()] + geo + tblk[mc.end():]))
        if edits:
            for start, end, txt in sorted(edits, reverse=True):
                s = s[:start] + txt + s[end:]
            pkg.set_text(part, s)
    if rerouted:
        rep.add("ok", "Connector", "%d connector(s) set to run along exactly the route Impress draws (LibreOffice writes "
                "another route or bends them elsewhere)" % rerouted)
    if drawn:
        rep.add("ok", "Connector", "%d connector(s) with a slanted or curved route that PowerPoint's connectors cannot "
                "follow are drawn as lines along Impress's exact route (no longer glued to their shapes)" % drawn)
    if turned:
        rep.add("ok", "Connector", "%d connector(s) turned the right way round (LibreOffice writes them from end to "
                "start, so PowerPoint would put their arrowheads on the wrong end)" % turned)
    if fixed or added:
        rep.add("ok", "Connector", "%d connector end(s) glued to the point of the shape they touch in Impress "
                "(LibreOffice names another point, so the line would jump there when the shape is moved)"
                % (fixed + added))
    if loose:
        rep.add("info", "Connector", "%d connector end(s) are kept exactly in place but no longer glued to their shape "
                "(PowerPoint has no matching connection point or connector for them): they do not follow the shape "
                "when it is moved in PowerPoint" % loose)


# Arrowheads: PowerPoint has three widths and three lengths, each a multiple of the line width (lines
# thinner than 2 pt count as 2 pt); its open arrow is half a step larger.  LibreOffice reads them the
# same way, but its export always writes medium/medium, whatever size Impress draws.
_ARROW_STEPS = (("sm", 2.0), ("med", 3.0), ("lg", 5.0))
_ARROW_MIN_LINE = 25400.0                           # 2 pt in EMU (LibreOffice: 0.70 mm)


def _svg_path_points(d: str):
    """All points of an SVG path (end and control points, absolute)."""
    toks = re.findall(r"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", d or "")
    nargs = {"M": 2, "L": 2, "T": 2, "H": 1, "V": 1, "C": 6, "S": 4, "Q": 4, "A": 7, "Z": 0}
    x = y = sx = sy = 0.0
    pts, cmd, i = [], None, 0
    while i < len(toks):
        t = toks[i]
        if t.isalpha():
            cmd, i = t, i + 1
            if cmd in "Zz":
                x, y = sx, sy
            continue
        if cmd is None or cmd in "Zz":
            raise ValueError("bad path")
        up, rel = cmd.upper(), cmd.islower()
        n = nargs[up]
        if i + n > len(toks):
            break
        a = [float(v) for v in toks[i:i + n]]
        i += n
        if up == "H":
            x = x + a[0] if rel else a[0]
            pts.append((x, y))
        elif up == "V":
            y = y + a[0] if rel else a[0]
            pts.append((x, y))
        else:
            if up == "A":
                a = a[5:7]
            seg = [(a[k] + (x if rel else 0.0), a[k + 1] + (y if rel else 0.0)) for k in range(0, len(a), 2)]
            pts.extend(seg)
            x, y = seg[-1]
            if up == "M":
                sx, sy = x, y
                cmd = "l" if rel else "L"
    return pts


def _marker_ratio(doc: OdpDoc, name: str):
    """Length / width of an Impress line-end marker (Impress scales its outline evenly to the marker
    width), or None."""
    for root in (doc.styles, doc.content):
        if root is None:
            continue
        for m in root.iter(q("draw", "marker")):
            if ga(m, "draw", "name") == name:
                pts = _svg_path_points(ga(m, "svg", "d", ""))
                if not pts:
                    return None
                xs, ys = [p[0] for p in pts], [p[1] for p in pts]
                wdt, hgt = max(xs) - min(xs), max(ys) - min(ys)
                return hgt / wdt if wdt > 0 and hgt > 0 else None
    return None


def _groups_plain(s: str, pos: int) -> bool:
    """True when no group around the shape at pos moves, scales, turns or mirrors its children, so a
    box written in slide coordinates is where the shape is drawn."""
    stack = []
    for m in re.finditer(r"<(/?)p:grpSp\b[^>]*>", s[:pos]):
        if m.group(1):
            if stack:
                stack.pop()
        else:
            stack.append(m.end())
    for g in stack:
        end = s.find("</p:grpSpPr>", g)
        seg = s[g:end] if end > 0 else ""
        xm = re.search(r"<a:xfrm\b([^>]*)>(.*?)</a:xfrm>", seg, re.S)
        if not xm:
            continue                                   # no transform of its own
        if re.search(r'\b(?:rot|flipH|flipV)="(?!0")', xm.group(1)):
            return False
        v = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:ext cx="(\d+)" cy="(\d+)"\s*/>\s*'
                      r'<a:chOff x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:chExt cx="(\d+)" cy="(\d+)"\s*/>', xm.group(2))
        if not v:
            return False
        n = [int(x) for x in v.groups()]
        if any(abs(n[i] - n[i + 4]) > 1 for i in range(4)):
            return False
    return True


def _svg_emu_segments(d: str):
    """[(op, [points in EMU])] of a path of LibreOffice's SVG export (1/100 mm), or None."""
    try:
        segs = [(op, [(x * 360.0, y * 360.0) for x, y in pts]) for op, pts in _svg_path_segments(d)]
    except (ValueError, KeyError, IndexError, TypeError):
        return None
    return segs if segs and segs[0][0] == "M" else None


def _drawn_arrow(item):
    """(xfrm, custGeom, [arrowhead boxes], (first, last) point of the line) for a line or connector
    exactly as Impress draws it (item: from odp_layout_boxes): the line stroked, each arrowhead a
    filled outline, all in one shape; None when a path cannot be read."""
    subs = []
    for kind, ds in (("line", item["stroke"]), ("head", item["heads"])):
        for d in ds:
            segs = _svg_emu_segments(d)
            if not segs:
                return None
            subs.append((kind, segs))
    allp = [pt for _k, segs in subs for _op, pts in segs for pt in pts]
    if not allp or not item["stroke"] or not item["heads"]:
        return None
    x0, y0 = min(pt[0] for pt in allp), min(pt[1] for pt in allp)
    w = max(1, int(round(max(pt[0] for pt in allp) - x0)))
    h = max(1, int(round(max(pt[1] for pt in allp) - y0)))

    def ptx(pt):
        return '<a:pt x="%d" y="%d"/>' % (round(pt[0] - x0), round(pt[1] - y0))
    paths, heads, line_pts = [], [], []
    for kind, segs in subs:
        body = []
        for op, pts in segs:
            if op == "M":
                body.append("<a:moveTo>%s</a:moveTo>" % ptx(pts[0]))
            elif op == "L":
                body.append("<a:lnTo>%s</a:lnTo>" % ptx(pts[0]))
            else:
                body.append("<a:cubicBezTo>%s</a:cubicBezTo>" % "".join(ptx(pt) for pt in pts))
        pts_ = [pt for _op, pts in segs for pt in pts]
        if kind == "head":
            body.append("<a:close/>")
            heads.append((min(pt[0] for pt in pts_), min(pt[1] for pt in pts_),
                          max(pt[0] for pt in pts_), max(pt[1] for pt in pts_)))
        else:
            line_pts.append((segs[0][1][0], segs[-1][1][-1]))
        paths.append('<a:path w="%d" h="%d" %s>%s</a:path>' % (w, h, 'fill="none"' if kind == "line" else 'stroke="0"',
                                                               "".join(body)))
    xfrm = '<a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (round(x0), round(y0), w, h)
    geo = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
           '<a:pathLst>%s</a:pathLst></a:custGeom>' % "".join(paths))
    return xfrm, geo, heads, (line_pts[0][0], line_pts[-1][1])


def _arrow_drawing_fits(item, drawn, ends, marked, tol=1800.0):
    """Whether Impress's drawing belongs to the line whose end points (slide EMU) are given: every
    end with an arrowhead lies inside one of the drawn heads, every other end is where the drawn line
    starts or stops (within 0.05 mm), one head per marked end, and line and heads share one colour."""
    if item.get("other") or len(item["heads"]) != len(marked) or not item["color"]:
        return False
    if any(c is None or max(abs(a - b) for a, b in zip(c, item["color"])) > 2 for c in item["head_colors"]):
        return False
    _xf, _geo, heads, (first, last) = drawn
    for side, pt in zip(("start", "end"), ends):
        if side in marked:
            if not any(bx0 - tol <= pt[0] <= bx1 + tol and by0 - tol <= pt[1] <= by1 + tol
                       for bx0, by0, bx1, by1 in heads):
                return False
        elif min(math.hypot(pt[0] - q[0], pt[1] - q[1]) for q in (first, last)) > tol:
            return False
    return True


def _as_drawn_arrow(blk: str, drawn):
    """The shape block of a line or connector rewritten as one shape drawn like Impress (see
    _drawn_arrow): same id, name, line settings and effects; the heads filled with the line colour;
    PowerPoint's own arrowheads taken off.  None when the line colour cannot be carried over."""
    xfrm, geo = drawn[0], drawn[1]
    lm = re.search(r"<a:ln\b[^>]*>.*?</a:ln>", blk, re.S)
    if not lm:
        return None
    fill = re.search(r"<a:solidFill>.*?</a:solidFill>", lm.group(0), re.S)
    if not fill:
        return None
    ln = re.sub(r"<a:(?:headEnd|tailEnd)\b[^>]*/>", "", lm.group(0))
    sp = re.search(r"<p:spPr\b[^>]*>(.*?)</p:spPr>", blk, re.S)
    if not sp or lm.start() < sp.start(1) or lm.end() > sp.end(1):
        return None
    inner = blk[sp.start(1):lm.start()]
    inner = re.sub(r"<a:xfrm\b[^>]*>.*?</a:xfrm>|<a:xfrm\b[^>]*/>", "", inner, flags=re.S)
    inner = re.sub(r"<a:prstGeom\b[^>]*/>|<a:prstGeom\b.*?</a:prstGeom>|<a:custGeom\b.*?</a:custGeom>", "", inner,
                   flags=re.S)
    inner = re.sub(r"<a:noFill/>|<a:grpFill/>|<a:solidFill>.*?</a:solidFill>|<a:gradFill\b.*?</a:gradFill>|"
                   r"<a:pattFill\b.*?</a:pattFill>|<a:blipFill\b.*?</a:blipFill>", "", inner, flags=re.S)
    if inner.strip():
        return None                                    # something else before the line: left as it is
    new = blk[:sp.start(1)] + xfrm + geo + fill.group(0) + ln + blk[lm.end():]
    if new.startswith("<p:cxnSp"):                     # a connector becomes a shape (no longer glued)
        new = re.sub(r"<p:cNvCxnSpPr\b(?:[^>]*/>|.*?</p:cNvCxnSpPr>)", "<p:cNvSpPr/>", new, count=1, flags=re.S)
        new = re.sub(r"^<p:cxnSp\b", "<p:sp", new)
        new = re.sub(r"</p:cxnSp>$", "</p:sp>", new)
        new = new.replace("<p:nvCxnSpPr>", "<p:nvSpPr>", 1).replace("</p:nvCxnSpPr>", "</p:nvSpPr>", 1)
    return new


def _pptx_line_ends(blk: str):
    """(start, end) in slide EMU of a line or connector shape block: the corners of a preset line or
    connector, or the first and last point of a drawn route; None otherwise."""
    xf = _xfrm_attrs(blk)
    if not xf:
        return None
    if re.search(r'<a:prstGeom prst="(?:line|straightConnector1|bentConnector\d|curvedConnector\d)"', blk):
        return _to_slide(xf, 0.0, 0.0), _to_slide(xf, xf[2], xf[3])
    pm = re.search(r'<a:path\b([^>]*)>(.*?)</a:path>', blk, re.S)
    if not pm or "<a:path " in blk[pm.end():] or "<a:arcTo" in pm.group(2):
        return None
    wm, hm = re.search(r'\bw="(\d+)"', pm.group(1)), re.search(r'\bh="(\d+)"', pm.group(1))
    if not wm or not hm:
        return None
    pw, ph = float(wm.group(1)), float(hm.group(1))
    pts = [(float(x), float(y)) for x, y in re.findall(r'<a:pt x="(-?\d+)" y="(-?\d+)"\s*/>', pm.group(2))]
    if len(pts) < 2 or pw <= 0 or ph <= 0:
        return None
    f = [(pt[0] * xf[2] / pw, pt[1] * xf[3] / ph) for pt in (pts[0], pts[-1])]
    return _to_slide(xf, *f[0]), _to_slide(xf, *f[1])


def _odp_angle(v):
    """An ODF angle (plain degrees, or with deg / rad / grad) in degrees, or None."""
    m = re.match(r"\s*(-?[\d.]+(?:[eE]-?\d+)?)\s*(deg|rad|grad)?\s*$", v or "")
    if not m:
        return None
    a = float(m.group(1))
    return a * 180.0 / math.pi if m.group(2) == "rad" else a * 0.9 if m.group(2) == "grad" else a


def _odp_arc_ends(el):
    """(marker-start point, marker-end point) in slide EMU of an unturned ODP arc (draw:circle or
    draw:ellipse of kind 'arc'), or None.  Impress puts the line end at the start angle and the line
    start at the end angle (the arc is drawn from the end angle back to the start angle)."""
    if ga(el, "draw", "kind") != "arc" or ga(el, "draw", "transform"):
        return None
    box = [length_emu(ga(el, "svg", a)) for a in ("x", "y", "width", "height")]
    a0, a1 = _odp_angle(ga(el, "draw", "start-angle", "0")), _odp_angle(ga(el, "draw", "end-angle", "0"))
    if None in box or a0 is None or a1 is None:
        return None
    x, y, w, h = box

    def at(deg):
        r = math.radians(deg)
        return x + w / 2.0 + w / 2.0 * math.cos(r), y + h / 2.0 - h / 2.0 * math.sin(r)
    return at(a1), at(a0)


def _odp_path_ends(el):
    """(first point, last point) in slide EMU of an unturned ODP curve or polyline (draw:path,
    draw:polyline) with one open stroke, from its own drawing data; None otherwise."""
    if ga(el, "draw", "transform"):
        return None
    box = [length_emu(ga(el, "svg", a)) for a in ("x", "y", "width", "height")]
    try:
        vb = [float(v) for v in (ga(el, "svg", "viewBox") or "").replace(",", " ").split()]
        if local(el.tag) == "polyline":
            nums = [float(v) for v in re.findall(r"[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?",
                                                  ga(el, "draw", "points", ""))]
            pts = [(nums[k], nums[k + 1]) for k in range(0, len(nums) - 1, 2)]
        elif local(el.tag) == "path":
            segs = _svg_path_segments(ga(el, "svg", "d", ""))
            if sum(1 for op, _p in segs if op == "M") != 1 or re.search(r"[Zz]", ga(el, "svg", "d", "")):
                return None
            pts = [pt for _op, ps in segs for pt in ps]
        else:
            return None
    except (ValueError, KeyError, IndexError, TypeError):
        return None
    if None in box or len(vb) != 4 or len(pts) < 2:
        return None
    x, y, w, h = box

    def at(pt):
        return (x + ((pt[0] - vb[0]) * w / vb[2] if vb[2] else 0.0),
                y + ((pt[1] - vb[1]) * h / vb[3] if vb[3] else 0.0))
    return at(pts[0]), at(pts[-1])


def odp_drawn_items(oslides, drawings):
    """{id(ODP element): how Impress draws it} for the lines, connectors, curves, polygons and ellipses
    of every slide (drawings: from odp_layout_boxes), matched in drawing order within each family -
    only where the slide has exactly as many of them as the drawing (notes pages left out)."""
    drawing_of = {}
    notes_tag = q("presentation", "notes")
    for sl in oslides or []:
        dr = (drawings or {}).get(sl["name"]) or {}
        for fam, kinds in _DRAWN_ELEMENTS.items():
            tags = {q("draw", k) for k in kinds}
            els = []

            def walk(node):
                for ch in node:
                    if ch.tag == notes_tag:
                        continue
                    if ch.tag in tags:
                        els.append(ch)
                    walk(ch)
            walk(sl["page"])
            items = dr.get(fam)
            if items is not None and len(items) == len(els):
                for el, it in zip(els, items):
                    drawing_of[id(el)] = it
    return drawing_of


def fix_arrowheads(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report, oslides=None, drawings=None):
    """Arrowheads in the size Impress draws them.  PowerPoint has nine sizes, in steps of the line
    width; the nearest one is written.  Where even the nearest one is off by more than 0.01 mm, a
    line or connector is drawn exactly as Impress draws it instead (drawings: from odp_layout_boxes) -
    the line and its arrowheads as one shape with the same id, name, colour, width and dashes - and
    CHECK 2 measures it by its line (pkg.exact_arrows).  What is still off is noted for CHECK 3
    (pkg.arrow_marks)."""
    changed, worst, marks = 0, 0.0, {}
    exact, exact_n, unglued, cxn_now = {}, 0, 0, {}
    parts = pkg.slide_parts()
    drawing_of = odp_drawn_items(oslides, drawings)    # id(ODP element) -> how Impress draws it
    for si, slide_pairs in enumerate(pairs_by_slide):
        if si >= len(parts):
            break
        for o, p in slide_pairs:
            el = o["el"]
            if p["tag"] not in ("sp", "cxnSp"):
                continue
            ends = []
            for side in ("start", "end"):
                nm = doc.shape_prop(el, "draw", "marker-" + side)
                if nm:
                    ends.append((side, nm, length_emu(doc.shape_prop(el, "draw", "marker-%s-width" % side))))
            if not ends:
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], p["tag"]) or \
                shape_span(s, p["id"], "sp" if p["tag"] == "cxnSp" else "cxnSp")   # redrawn connector
            if not span:
                continue
            blk = s[span[0]:span[1]]
            lm = re.search(r"<a:ln\b([^>]*?)(/?)>", blk)
            if not lm or lm.group(2):
                continue
            wm = re.search(r'\bw="(\d+)"', lm.group(1))
            lw = float(wm.group(1)) if wm else (length_emu(doc.shape_prop(el, "svg", "stroke-width")) or 0.0)
            base = max(lw, _ARROW_MIN_LINE)
            is_arc = local(el.tag) in ("circle", "ellipse") and ga(el, "draw", "kind") == "arc"
            odp_ends = None
            if local(el.tag) == "line" and not ga(el, "draw", "transform"):
                pts = [length_emu(ga(el, "svg", a_)) for a_ in ("x1", "y1", "x2", "y2")]
                odp_ends = ((pts[0], pts[1]), (pts[2], pts[3])) if None not in pts else None
            elif is_arc:
                odp_ends = _odp_arc_ends(el)
            elif local(el.tag) in ("path", "polyline"):
                odp_ends = _odp_path_ends(el)
            new_blk = blk
            far, spots = 0.0, []
            for side, nm, mw in ends:
                ratio = _marker_ratio(doc, nm)
                if not mw or mw <= 0 or not ratio:
                    continue
                tagname = "headEnd" if side == "start" else "tailEnd"     # arcs too (all versions)
                em = re.search(r"<a:%s\b[^>]*/>" % tagname, new_blk)
                if not em or re.search(r'\btype="none"', em.group(0)) or not re.search(r'\btype="', em.group(0)):
                    continue
                kind = re.search(r'\btype="(\w+)"', em.group(0)).group(1)
                bump = 0.5 if kind == "arrow" else 0.0
                want_w, want_l = mw, mw * ratio

                def nearest(want):
                    return min(_ARROW_STEPS, key=lambda st: abs((st[1] + bump) * base - want))
                sw, sl = nearest(want_w), nearest(want_l)
                tag = _set_attr(_set_attr(em.group(0), "w", sw[0]), "len", sl[0])
                if tag != em.group(0):
                    new_blk = new_blk.replace(em.group(0), tag, 1)
                    changed += 1
                off = max(abs((sw[1] + bump) * base - want_w), abs((sl[1] + bump) * base - want_l))
                if off > GEOM_TOLERANCE_EMU + 0.5:   # more than 0.01 mm off even at the nearest size
                    far = max(far, off)
                    tip = None
                    if local(el.tag) == "connector" and not ga(el, "draw", "transform"):
                        tp = [length_emu(ga(el, "svg", a)) for a in (("x1", "y1") if side == "start" else ("x2", "y2"))]
                        tip = tuple(tp) if None not in tp else None
                    else:
                        both = odp_ends or _pptx_line_ends(new_blk)
                        tip = both[0 if side == "start" else 1] if both else None
                    if tip:
                        cx, cy = tip
                        r = max(want_l, (sl[1] + bump) * base, want_w, (sw[1] + bump) * base) + lw + 18000
                        spots.append((cx - r, cy - r, 2 * r, 2 * r))
            if far:
                # no PowerPoint size fits: the line as Impress draws it, heads included
                item = drawing_of.get(id(el))
                xf = _xfrm_attrs(new_blk)
                done_exact = False
                if item and xf and _groups_plain(s, span[0]) and not re.search(r"<a:t>", new_blk):
                    try:
                        drawn = _drawn_arrow(item)
                        marked = {side for side, nm, mw in ends}
                        # where the line runs: the ODP's own end points, else the PPTX shape's
                        pe = odp_ends or _pptx_line_ends(new_blk)
                        if drawn and pe and _arrow_drawing_fits(item, drawn, pe, marked):
                            nb = _as_drawn_arrow(new_blk, drawn)
                            if nb:
                                unglued += len(re.findall(r"<a:(?:st|end)Cxn\b[^>]*/>", new_blk))
                                if nb.startswith("<p:sp") and new_blk.startswith("<p:cxnSp"):
                                    cxn_now.setdefault(p["part"], set()).add(p["id"])
                                exact[(p["part"], p["id"])] = (xf[0], xf[1], xf[2], xf[3])
                                new_blk = nb
                                exact_n += 1
                                done_exact = True
                    except (ValueError, TypeError, IndexError, KeyError, ZeroDivisionError):
                        done_exact = False
                if not done_exact:
                    worst = max(worst, far)
                    if spots:
                        marks.setdefault(si, []).extend(spots)
            if new_blk != blk:
                pkg.set_text(p["part"], s[:span[0]] + new_blk + s[span[1]:])
    pkg.arrow_marks = marks
    pkg.exact_arrows = exact
    if cxn_now:
        cd = getattr(pkg, "cxn_drawn", None)
        if cd is None:
            cd = pkg.cxn_drawn = {}
        for part_, ids_ in cxn_now.items():
            cd.setdefault(part_, set()).update(ids_)
    if changed:
        rep.add("ok", "Arrows", "%d arrowhead(s) set to the PowerPoint size nearest to Impress's (LibreOffice writes "
                "every arrowhead as 'medium')" % changed)
    if exact_n:
        rep.add("ok", "Arrows", "%d arrow(s) drawn exactly as Impress draws them, the line and its arrowhead(s) as one "
                "shape, because none of PowerPoint's nine arrowhead sizes matches; they stay shapes you can move, "
                "resize and recolour (fill and outline)%s" % (
                    exact_n, "; %d connector end(s) among them no longer stay attached when their shapes are moved"
                    % unglued if unglued else ""))
    if worst:
        rep.add("info", "Arrows", "PowerPoint offers only nine arrowhead sizes, in steps of the line width: some "
                "arrowheads are up to %.2f mm longer, shorter, wider or narrower than in Impress (the line itself "
                "is in place)" % (worst / 36000.0))


# --- pictures -----------------------------------------------------------------
def gif_frames(data: bytes) -> int:
    """Number of frames in a GIF (0 if not a GIF)."""
    if data[:6] not in (b"GIF87a", b"GIF89a") or len(data) < 13:
        return 0
    pos = 13
    if data[10] & 0x80:
        pos += 3 * (2 << (data[10] & 7))
    frames = 0
    n = len(data)
    while pos < n:
        b = data[pos]
        if b == 0x3B:                    # trailer
            break
        if b == 0x2C:                    # image descriptor
            frames += 1
            if pos + 10 > n:
                break
            flags = data[pos + 9]
            pos += 10
            if flags & 0x80:
                pos += 3 * (2 << (flags & 7))
            pos += 1                     # LZW minimum code size
        elif b == 0x21:                  # extension
            pos += 2
        else:
            break
        while pos < n and data[pos]:     # data sub-blocks
            pos += data[pos] + 1
        pos += 1
    return frames


def image_size(data: bytes):
    """(width, height) in pixels for PNG / GIF / JPEG / BMP, else None."""
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            return struct.unpack(">II", data[16:24])
        if data[:6] in (b"GIF87a", b"GIF89a"):
            return struct.unpack("<HH", data[6:10])
        if data[:2] == b"BM":
            w, h = struct.unpack("<ii", data[18:26])
            return abs(w), abs(h)
        if data[:2] == b"\xff\xd8":
            i = 2
            while i + 9 < len(data):
                if data[i] != 0xFF:
                    i += 1
                    continue
                marker = data[i + 1]
                if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                    h, w = struct.unpack(">HH", data[i + 5:i + 9])
                    return w, h
                if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                    i += 2
                    continue
                i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    except Exception:
        return None
    return None


def _sniff_ext(data: bytes) -> str | None:
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        return "png"
    if data[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if data[:2] == b"\xff\xd8":
        return "jpeg"
    if data[:2] == b"BM":
        return "bmp"
    if data[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if data[:4] == b"\x01\x00\x00\x00" and data[40:44] == b" EMF":
        return "emf"
    if data[:4] == b"\xd7\xcd\xc6\x9a":
        return "wmf"
    head = data[:2048].lstrip()
    if head.startswith(b"<?xml") or head.startswith(b"<svg") or b"<svg" in head:
        return "svg"
    return None


SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
SVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"


def odp_picture_bytes(doc: OdpDoc, rec):
    """Original bytes of an ODP picture (stored in the file, or linked from disk), or None."""
    href = rec.get("href", "") or ""
    inner = href[2:] if href.startswith("./") else href
    if not inner:
        return None
    if "://" not in inner and not inner.startswith("/") and not inner.startswith(".."):
        return doc.read(inner)
    try:                                   # linked picture: relative to the folder of the .odp
        if inner.lower().startswith("file:"):
            path = urllib.parse.unquote(urllib.parse.urlparse(inner).path)
        elif "://" in inner:
            return None
        else:
            rel = urllib.parse.unquote(inner)
            rel = rel[3:] if rel.startswith("../") else rel       # first ../ leaves the package
            path = rel if rel.startswith("/") else os.path.join(doc.dir, rel)
        with open(path, "rb") as fh:
            return fh.read()
    except OSError:
        return None


def fix_pictures(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report):
    """Put every picture back exactly as stored in the ODP: same bytes (so animated GIFs keep
    every frame and photos are not re-compressed) and SVGs as vector graphics."""
    restored, svg_added = 0, 0
    done_parts = set()
    for slide_pairs in pairs_by_slide:
        for o, p in slide_pairs:
            if o["kind"] != "image" or p["tag"] != "pic":
                continue
            data = odp_picture_bytes(doc, o)
            if not data:
                continue
            kind = _sniff_ext(data)
            part = p["part"]
            s = pkg.text(part)
            span = shape_span(s, p["id"], "pic")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            mb = re.search(r'<a:blip\b[^>]*\br:embed="([^"]+)"[^>]*?(/?)>', blk)
            if not mb:
                continue
            rels = {rid: (typ, pkg.resolve(part, t), mode) for rid, typ, t, mode in pkg.rels(part)}
            rel = rels.get(mb.group(1))
            if not rel or rel[2] == "External" or rel[1] not in pkg.parts:
                continue
            media = rel[1]
            cur = pkg.parts[media]
            if kind == "svg":
                if "svgBlip" in blk:
                    continue
                svg_part = pkg.unique_name("ppt/media/vector%d.svg")
                pkg.add(svg_part, data)
                pkg.ensure_default_ct("svg", "image/svg+xml")
                rid = pkg.add_rel(part, REL_IMAGE, "../media/" + os.path.basename(svg_part))
                ext = ('<a:ext uri="%s"><asvg:svgBlip xmlns:asvg="%s" r:embed="%s"/></a:ext>' %
                       (SVG_EXT_URI, SVG_NS, rid))
                if mb.group(2) == "/":           # <a:blip .../>
                    new_blip = mb.group(0)[:-2] + "><a:extLst>%s</a:extLst></a:blip>" % ext
                    blk = blk[:mb.start()] + new_blip + blk[mb.end():]
                else:
                    close = blk.find("</a:blip>", mb.end())
                    inner = blk[mb.end():close]
                    if "<a:extLst>" in inner:
                        inner = inner.replace("</a:extLst>", ext + "</a:extLst>", 1)
                    else:
                        inner = inner + "<a:extLst>%s</a:extLst>" % ext
                    blk = blk[:mb.end()] + inner + blk[close:]
                s = s[:span[0]] + blk + s[span[1]:]
                pkg.set_text(part, s)
                svg_added += 1
                continue
            if kind not in ("png", "gif", "jpeg", "bmp") or cur == data or media in done_parts:
                continue
            # only when LibreOffice merely re-encoded the same picture (same pixel size)
            if image_size(cur) is None or image_size(cur) != image_size(data):
                continue
            cur_ext = os.path.splitext(media)[1].lower().lstrip(".")
            if cur_ext in (kind, "jpg" if kind == "jpeg" else kind):
                pkg.parts[media] = data
            else:
                newp = pkg.unique_name("ppt/media/original%d." + ("jpeg" if kind == "jpeg" else kind))
                pkg.add(newp, data)
                pkg.ensure_default_ct("jpeg" if kind == "jpeg" else kind, IMAGE_CT[kind if kind != "jpeg" else "jpg"])
                rid = pkg.add_rel(part, REL_IMAGE, "../media/" + os.path.basename(newp))
                blk = blk[:mb.start()] + mb.group(0).replace('r:embed="%s"' % mb.group(1),
                                                            'r:embed="%s"' % rid) + blk[mb.end():]
                s = s[:span[0]] + blk + s[span[1]:]
                pkg.set_text(part, s)
            done_parts.add(media)
            restored += 1
    if restored:
        rep.add("ok", "Pictures", "%d picture(s) put back byte-for-byte as stored in the ODP (LibreOffice had "
                "re-encoded them)" % restored)
    if svg_added:
        rep.add("ok", "Pictures", "%d SVG graphic(s) kept as sharp vector graphics (LibreOffice had flattened "
                "them to pixels)" % svg_added)


def fix_linked_images(pkg: Package, doc: OdpDoc, rep: Report):
    fixed, broken, embedded = 0, [], {}
    for part in pkg.order:
        if not re.match(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$", part):
            continue
        for rid, typ, target, mode in pkg.rels(part):
            if mode != "External" or not typ or not typ.endswith(("/image", "/video", "/audio", "/media")):
                continue
            path = None
            if target.lower().startswith("file:"):
                path = urllib.parse.unquote(urllib.parse.urlparse(target).path)
            elif "://" not in target:
                path = os.path.normpath(os.path.join(doc.dir, urllib.parse.unquote(target)))
            if not path or not os.path.isfile(path):
                broken.append(target)
                continue
            ext = os.path.splitext(path)[1].lower().lstrip(".") or "png"
            ctype = IMAGE_CT.get(ext) if typ.endswith("/image") else MEDIA_CT.get(ext)
            if not ctype:
                broken.append(target)
                continue
            if path in embedded:
                media = embedded[path]
            else:
                with open(path, "rb") as fh:
                    data = fh.read()
                media = pkg.unique_name("ppt/media/linked%d." + ext)
                pkg.add(media, data)
                pkg.ensure_default_ct(ext, ctype)
                embedded[path] = media
            rn = pkg.rels_name(part)
            rs = pkg.text(rn)
            rel_target = os.path.relpath(media, os.path.dirname(part)).replace("\\", "/")
            rs = re.sub(r'(<Relationship\b[^>]*\bId="%s"[^>]*?)\s+TargetMode="External"' % re.escape(rid),
                        r"\1", rs)
            rs = re.sub(r'(<Relationship\b[^>]*\bId="%s"[^>]*\bTarget=")[^"]*(")' % re.escape(rid),
                        lambda m: m.group(1) + xml_escape(rel_target) + m.group(2), rs)
            pkg.set_text(rn, rs)
            s = pkg.text(part)
            if typ.endswith("/image"):
                s = s.replace('r:link="%s"' % rid, 'r:embed="%s"' % rid)
            pkg.set_text(part, s)
            fixed += 1
    if fixed:
        rep.add("ok", "Images", "%d picture(s)/clip(s) that the ODP only linked to are now stored inside the "
                "PPTX (they would have been missing on the presentation PC)" % fixed)
    for t in broken:
        rep.add("fail", "Images", "linked file not found, it will be missing in PowerPoint: %s - put the file "
                "next to the .odp (or insert it again in Impress) and reconvert" % urllib.parse.unquote(t))


MEDIA_CT = {"mp4": "video/mp4", "m4v": "video/mp4", "mov": "video/quicktime", "wmv": "video/x-ms-wmv",
            "avi": "video/x-msvideo", "mpg": "video/mpeg", "mpeg": "video/mpeg", "ogv": "video/ogg",
            "webm": "video/webm", "mkv": "video/x-matroska", "3gp": "video/3gpp",
            "mp3": "audio/mpeg", "wav": "audio/wav", "m4a": "audio/mp4", "wma": "audio/x-ms-wma",
            "ogg": "audio/ogg", "oga": "audio/ogg", "flac": "audio/flac", "aac": "audio/aac"}
REL_VIDEO = REL + "video"
REL_AUDIO = REL + "audio"
REL_MS_MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"


def make_png(w: int, h: int, pixel) -> bytes:
    """Tiny PNG writer (RGB); pixel(x, y) -> (r, g, b)."""
    import zlib
    raw = bytearray()
    for y in range(h):
        raw.append(0)
        for x in range(w):
            raw.extend(pixel(x, y))

    def chunk(t, d):
        c = struct.pack(">I", len(d)) + t + d
        return c + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) +
            chunk(b"IDAT", zlib.compress(bytes(raw), 9)) + chunk(b"IEND", b""))


def media_poster(data: bytes, ext: str, aspect: float, workdir: str, video: bool) -> bytes:
    """First frame of the video (if ffmpeg is installed), else a dark poster with a play symbol."""
    if video and shutil.which("ffmpeg"):
        src = os.path.join(workdir, "poster_src." + ext)
        out = os.path.join(workdir, "poster.png")
        try:
            with open(src, "wb") as fh:
                fh.write(data)
            r = run(["ffmpeg", "-loglevel", "error", "-y", "-i", src, "-frames:v", "1", out], timeout=60)
            if r.returncode == 0 and os.path.isfile(out):
                with open(out, "rb") as fh:
                    png = fh.read()
                if image_size(png):
                    return png
        except Exception:
            pass
    w = 480
    h = max(16, min(1920, int(round(w / aspect)))) if aspect > 0 else 270
    cx, cy, r = w / 2.0, h / 2.0, min(w, h) * 0.18

    def px(x, y):
        dx, dy = x - cx + r * 0.3, y - cy
        if 0 <= dx <= r * 1.3 and abs(dy) <= (r * 1.3 - dx) * 0.6:
            return (235, 235, 235)
        return (32, 32, 36)
    return make_png(w, h, px)


def fix_media(pkg: Package, doc: OdpDoc, oslides, pairs_by_slide, rep: Report, workdir: str):
    """Videos/sounds that LibreOffice's export dropped are put back as PowerPoint media."""
    added, missing = 0, []
    parts = pkg.slide_parts()
    for si, sl in enumerate(oslides):
        if si >= len(parts) or si >= len(pairs_by_slide):
            break
        paired = {id(o): p for o, p in pairs_by_slide[si]}
        for k, o in enumerate(sl["elems"]):
            if o["kind"] != "media" or id(o) in paired or o["depth"] != 0 or not o["geom"]:
                continue
            data = odp_picture_bytes(doc, o)
            plug = o["el"].find(q("draw", "plugin"))
            mime = (ga(plug, "draw", "mime-type", "") or "") if plug is not None else ""
            href = o.get("href", "") or ""
            ext = os.path.splitext(urllib.parse.unquote(href.split("?")[0]))[1].lower().lstrip(".")
            if not data or ext not in MEDIA_CT:
                missing.append("slide %d: '%s'" % (si + 1, o["name"] or os.path.basename(href) or "media"))
                continue
            video = mime.startswith("video") or MEDIA_CT[ext].startswith("video")
            part = parts[si]
            s = pkg.text(part)
            g = o["geom"]
            media = pkg.unique_name("ppt/media/media%d." + ext)
            pkg.add(media, data)
            pkg.ensure_default_ct(ext, MEDIA_CT[ext])
            poster = media_poster(data, ext, g[2] / g[3] if g[3] else 0, workdir, video)
            pname = pkg.unique_name("ppt/media/poster%d.png")
            pkg.add(pname, poster)
            pkg.ensure_default_ct("png", "image/png")
            target = "../media/" + os.path.basename(media)
            rid_link = pkg.add_rel(part, REL_VIDEO if video else REL_AUDIO, target)
            rid_media = pkg.add_rel(part, REL_MS_MEDIA, target)
            rid_img = pkg.add_rel(part, REL_IMAGE, "../media/" + os.path.basename(pname))
            nid = max([int(x) for x in re.findall(r'<p:cNvPr\s+id="(\d+)"', s)] + [1]) + 1
            name = xml_escape(o["name"] or os.path.basename(href), {'"': "&quot;"})
            rot = ' rot="%d"' % round(g[4] * 60000) if abs(g[4]) > 0.01 else ""
            pic = ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"><a:hlinkClick r:id="" action="ppaction://media"/>'
                   '</p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr><a:%s r:link="%s"/>'
                   '<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="'
                   'http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="%s"/></p:ext></p:extLst>'
                   '</p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch>'
                   '</p:blipFill><p:spPr><a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>'
                   '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' % (
                       nid, name, "videoFile" if video else "audioFile", rid_link, rid_media, rid_img, rot,
                       round(g[0]), round(g[1]), round(g[2]), round(g[3])))
            # keep the stacking order: right after the nearest earlier element that exists in the PPTX
            pos = None
            for prev in reversed(sl["elems"][:k]):
                p = paired.get(id(prev))
                if prev["depth"] == 0 and p is not None and p["depth"] == 0:
                    span = shape_span(s, p["id"], {"sp": "sp", "pic": "pic", "cxnSp": "cxnSp",
                                                   "graphicFrame": "graphicFrame", "grpSp": "grpSp"}[p["tag"]])
                    if span:
                        pos = span[1]
                        # inside an mc:AlternateContent (equations): go past the whole block
                        if s.rfind("<mc:AlternateContent", 0, span[0]) > s.rfind("</mc:AlternateContent>", 0, span[0]):
                            end = s.find("</mc:AlternateContent>", span[1])
                            pos = end + len("</mc:AlternateContent>") if end >= 0 else None
                        break
            if pos is None:
                m = re.search(r"</p:grpSpPr>|<p:grpSpPr\s*/>", s)
                if m:
                    pos = m.end()
                else:
                    m = re.search(r"<p:spTree\s*/>|<p:spTree>", s)
                    if not m:
                        missing.append("slide %d: '%s'" % (si + 1, o["name"] or "media"))
                        continue
                    head = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
                            '</p:nvGrpSpPr><p:grpSpPr/>')
                    tail = "</p:spTree>" if m.group(0).endswith("/>") else ""
                    s = s[:m.start()] + head + tail + s[m.end():]
                    pos = m.start() + len(head)
            s = s[:pos] + pic + s[pos:]
            pkg.set_text(part, s)
            added += 1
    if added:
        rep.add("ok", "Media", "%d video/sound clip(s) that LibreOffice's export left out are back in the PPTX, "
                "stored inside the file so they play on the presentation PC" % added)
    for m in missing:
        rep.add("fail", "Media", "%s - the video/sound file could not be found or has an unknown format; "
                "insert it again in Impress (Insert > Audio or Video) and reconvert" % m)


# --- charts ------------------------------------------------------------------
def _col(n: int) -> str:
    s = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _cache(ref_el):
    """(kind, n, {idx: value}) from c:strRef/c:numRef/c:strLit/c:numLit, or None."""
    for ref in ref_el:
        lt = local(ref.tag)
        if lt in ("strRef", "numRef"):
            cache = ref.find(q("c", "strCache" if lt == "strRef" else "numCache"))
            if cache is None:
                return ("str" if lt == "strRef" else "num", 0, {})
            n = cache.find(q("c", "ptCount"))
            cnt = int(n.get("val", "0")) if n is not None else 0
            pts = {}
            for pt in cache.findall(q("c", "pt")):
                v = pt.find(q("c", "v"))
                pts[int(pt.get("idx", "0"))] = v.text if v is not None else ""
            return ("str" if lt == "strRef" else "num", cnt, pts)
        if lt == "multiLvlStrRef":
            return ("multi", 0, {})
    return None


def build_xlsx(cells: dict) -> bytes:
    """cells: {(row, col): value(str|float)} -> minimal valid .xlsx bytes (Sheet1)."""
    rows = {}
    for (r, c), v in cells.items():
        rows.setdefault(r, {})[c] = v
    sd = []
    for r in sorted(rows):
        cs = []
        for c in sorted(rows[r]):
            v = rows[r][c]
            ref = "%s%d" % (_col(c), r + 1)
            if isinstance(v, float):
                cs.append('<c r="%s"><v>%s</v></c>' % (ref, repr(v)))
            else:
                cs.append('<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' %
                          (ref, xml_escape(str(v))))
        sd.append('<row r="%d">%s</row>' % (r + 1, "".join(cs)))
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
             'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
             '<sheetData>%s</sheetData></worksheet>' % "".join(sd))
    files = {
        "[Content_Types].xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
            'spreadsheetml.styles+xml"/></Types>',
        "_rels/.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'styles" Target="styles.xml"/></Relationships>',
        "xl/styles.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill '
            'patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
        "xl/worksheets/sheet1.xml": sheet,
    }
    bio = io.BytesIO()
    with zipfile.ZipFile(bio, "w", zipfile.ZIP_DEFLATED) as z:
        for n, t in files.items():
            z.writestr(n, t.encode("utf-8"))
    return bio.getvalue()


def chart_with_sheet(xml: str):
    """Return (new_chart_xml, xlsx_bytes) or (None, reason)."""
    if "<c:externalData" in xml:
        return None, "already has a data sheet"
    root = ET.fromstring(xml.encode("utf-8"))
    series = list(root.iter(q("c", "ser")))
    if not series:
        return None, "no data series"
    info = []
    for ser in series:
        d = {"tx": None, "x": None, "y": None, "z": None, "x_tag": None, "y_tag": None}
        for ch in ser:
            lt = local(ch.tag)
            if lt == "tx":
                c = _cache(ch)
                if c is not None and c[0] != "multi":
                    d["tx"] = c
            elif lt in ("cat", "xVal"):
                d["x"] = _cache(ch)
                d["x_tag"] = lt
            elif lt in ("val", "yVal"):
                d["y"] = _cache(ch)
                d["y_tag"] = lt
            elif lt == "bubbleSize":
                d["z"] = _cache(ch)
        for k in ("x", "y", "z"):
            if d[k] is not None and d[k][0] == "multi":
                return None, "multi-level categories are not supported"
        if d["y"] is None:
            return None, "a series without values"
        info.append(d)
    xs = [d["x"] for d in info if d["x"] is not None]
    shared = len(xs) == len(info) and all(x == xs[0] for x in xs)
    cells = {}
    ref = lambda c, r1, r2=None: "Sheet1!$%s$%d" % (_col(c), r1 + 1) + (
        ":$%s$%d" % (_col(c), r2 + 1) if r2 is not None else "")

    def put(col, cache, header=None):
        if header is not None:
            cells[(0, col)] = header
        kind, n, pts = cache
        n = max(n, (max(pts) + 1) if pts else 0)
        for i in range(n):
            v = pts.get(i)
            if v is None:
                continue
            if kind == "num":
                try:
                    cells[(i + 1, col)] = float(v)
                    continue
                except ValueError:
                    pass
            cells[(i + 1, col)] = v
        return max(n, 1)

    col = 1
    if shared:
        nx = put(0, xs[0])
    per_ser = []
    for d in info:
        f = {}
        if d["x"] is not None and not shared:
            n = put(col, d["x"], "X")
            f["x"] = ref(col, 1, n)
            col += 1
        elif d["x"] is not None:
            f["x"] = ref(0, 1, nx)
        header = None
        if d["tx"] is not None:
            header = d["tx"][2].get(0, "")
        n = put(col, d["y"], header if header is not None else "Series %d" % len(per_ser))
        f["tx"] = ref(col, 0)
        f["y"] = ref(col, 1, n)
        col += 1
        if d["z"] is not None:
            n = put(col, d["z"], "Size")
            f["z"] = ref(col, 1, n)
            col += 1
        per_ser.append(f)
    # Collect c:f in document order with their role, to rewrite them in place
    roles = []
    for ser, f in zip(series, per_ser):
        for ch in ser:
            lt = local(ch.tag)
            role = {"tx": "tx", "cat": "x", "xVal": "x", "val": "y", "yVal": "y", "bubbleSize": "z"}.get(lt)
            for fe in ch.iter(q("c", "f")):
                roles.append(f.get(role) if role else None)
    all_f = list(root.iter(q("c", "f")))
    if len(all_f) != len(roles) or any(r is None for r in roles):
        return None, "chart has formula references outside its data series"
    it = iter(roles)
    new = re.sub(r"<c:f>[^<]*</c:f>|<c:f/>", lambda m: "<c:f>%s</c:f>" % next(it), xml)
    # externalData goes right after c:chart, c:spPr, c:txPr (schema order)
    i = new.find("</c:chart>")
    if i < 0:
        return None, "unexpected chart structure"
    i += len("</c:chart>")
    while True:
        j = i
        while j < len(new) and new[j] in " \r\n\t":
            j += 1
        mm_ = re.match(r"<c:(spPr|txPr)\b[^>]*/>|<c:(spPr|txPr)\b.*?</c:\2>", new[j:], re.S)
        if mm_:
            i = j + mm_.end()
            continue
        break
    new = new[:i] + '<c:externalData r:id="__RID__"><c:autoUpdate val="0"/></c:externalData>' + new[i:]
    if 'xmlns:r="' not in new[:new.find(">", new.find("<c:chartSpace"))]:
        new = new.replace("<c:chartSpace ", '<c:chartSpace xmlns:r="%s" ' % NS["r"], 1)
    return new, build_xlsx(cells)


CHART_TYPES = ("areaChart", "area3DChart", "lineChart", "line3DChart", "stockChart", "radarChart",
               "scatterChart", "pieChart", "pie3DChart", "doughnutChart", "barChart", "bar3DChart",
               "ofPieChart", "surfaceChart", "surface3DChart", "bubbleChart")


def fix_empty_chart(xml: str):
    """A chart without data (an empty chart object in Impress) is written with no chart type at all,
    which the file format does not allow (PowerPoint offers to 'repair' the file). Give it an empty pie
    chart: no series, no axes - it draws exactly what Impress draws, nothing."""
    m = re.search(r"<c:plotArea>(.*?)</c:plotArea>", xml, re.S)
    if not m or any("<c:%s>" % t in m.group(1) or "<c:%s " % t in m.group(1) for t in CHART_TYPES):
        return None
    body = m.group(1)
    lay = re.match(r"\s*(<c:layout/>|<c:layout>.*?</c:layout>)", body, re.S)
    pos = m.start(1) + (lay.end() if lay else 0)
    return xml[:pos] + '<c:pieChart><c:varyColors val="0"/><c:firstSliceAng val="0"/></c:pieChart>' + xml[pos:]


def fix_chart_styles(pkg: Package, rep: Report):
    """LibreOffice 26.x writes chart style parts (ppt/charts/styleN.xml) that break the Office schema:
    colours inside the style references in the chart-style namespace instead of DrawingML's, and
    children inside <cs:dataPointMarkerLayout>, which must be empty. Both are rewritten the valid way;
    nothing visible changes."""
    n = 0
    for name in list(pkg.parts):
        if not re.match(r"ppt/charts/style\d+\.xml$", name):
            continue
        s = pkg.text(name)
        s2 = re.sub(r"<(/?)cs:(schemeClr|srgbClr|sysClr|prstClr|hslClr|scrgbClr)\b", r"<\1a:\2", s)
        s2 = re.sub(r"<cs:dataPointMarkerLayout\b([^>]*?)(?<!/)>.*?</cs:dataPointMarkerLayout>",
                    r"<cs:dataPointMarkerLayout\1/>", s2, flags=re.S)
        if s2 != s:
            if 'xmlns:a="' not in s2[:s2.find(">")]:
                s2 = re.sub(r"<cs:chartStyle\b", '<cs:chartStyle xmlns:a="%s"' % NS["a"], s2, count=1)
            pkg.set_text(name, s2)
            n += 1
    if n:
        rep.add("ok", "Charts", "style information of %d chart(s) rewritten in the form PowerPoint expects "
                "(LibreOffice's version breaks the file format rules; PowerPoint may offer to repair the file)" % n)


def fix_charts(pkg: Package, rep: Report):
    done, skipped, empty = 0, [], 0
    for part in list(pkg.order):
        if not re.match(r"ppt/charts/chart\d*\.xml$", part):
            continue
        fixed = fix_empty_chart(pkg.text(part))
        if fixed is not None:
            pkg.set_text(part, fixed)
            empty += 1
            continue
        try:
            new, xlsx = chart_with_sheet(pkg.text(part))
        except Exception as ex:          # never break the file because of a chart
            new, xlsx = None, "could not analyse (%s)" % ex
        if new is None:
            if xlsx not in ("already has a data sheet", "no data series"):
                skipped.append("%s: %s" % (os.path.basename(part), xlsx))
            continue
        emb = pkg.unique_name("ppt/embeddings/Microsoft_Excel_Worksheet%d.xlsx")
        pkg.add(emb, xlsx)
        pkg.ensure_default_ct("xlsx", CT_XLSX)
        rid = pkg.add_rel(part, REL_PACKAGE, "../embeddings/" + os.path.basename(emb))
        pkg.set_text(part, new.replace("__RID__", rid))
        done += 1
    if done:
        rep.add("ok", "Charts", "%d chart(s) now carry their data sheet, so 'Edit Data' works in "
                "PowerPoint" % done)
    if empty:
        rep.add("ok", "Charts", "%d chart(s) without any data were given a valid empty chart type (otherwise "
                "PowerPoint would report the file as damaged)" % empty)
    for s in skipped:
        rep.add("warn", "Charts", "%s - the chart is shown correctly but PowerPoint's 'Edit Data' "
                "will not open its numbers" % s)


def fix_table_grid(pkg: Package, pairs, rep: Report):
    """Impress stores 'optimal' rows/columns with size 0 and stretches them so the table fills its frame;
    the PPTX keeps the 0 (PowerPoint and LibreOffice then guess). Give such rows/columns the size Impress
    draws: what is left of the frame after the fixed rows/columns, shared equally."""
    n = 0
    for sl in pairs:
        for o, p in sl:
            if o["kind"] != "table" or p["tag"] != "graphicFrame" or not o["geom"]:
                continue
            xml = pkg.text(p["part"])
            span = shape_span(xml, p["id"], "graphicFrame")
            if not span:
                continue
            seg = xml[span[0]:span[1]]
            ext = re.search(r'<p:xfrm>.*?<a:ext cx="(\d+)" cy="(\d+)"', seg, re.S)
            if not ext:
                continue
            new = seg
            for tag, attr, total in (("gridCol", "w", int(ext.group(1))), ("tr", "h", int(ext.group(2)))):
                vals = [int(v) for v in re.findall(r'<a:%s %s="(\d+)"' % (tag, attr), new)]
                zeros = vals.count(0)
                left = total - sum(vals)
                if not zeros or left <= GEOM_TOLERANCE_EMU:
                    continue
                share = str(int(round(left / zeros)))
                new = re.sub(r'(<a:%s %s=")0(")' % (tag, attr), lambda m: m.group(1) + share + m.group(2), new)
            if new != seg:
                pkg.set_text(p["part"], xml[:span[0]] + new + xml[span[1]:])
                n += 1
    if n:
        rep.add("ok", "Tables", "%d table(s) had rows or columns of 'optimal' size stored as 0: they now have "
                "the size Impress draws, so the table fills its frame in PowerPoint too" % n)


def fix_geometry(pkg: Package, pairs_by_slide, rep: Report, drawn=None):
    """Move/resize top-level elements that drifted by more than the tolerance.  Polygons, polylines and
    curves whose drawing Impress's own is known for (drawn) are left to fix_drawn_outlines: Impress
    draws them one 0.01 mm step larger than their stored size."""
    drawn = drawn or {}
    moved = []
    for si, slide_pairs in enumerate(pairs_by_slide):
        for o, p in slide_pairs:
            og, pg = o["geom"], p["geom"]
            if not og or not pg or o["kind"] in ("group", "connector", "line", "3d") or p["depth"] or o["depth"]:
                continue
            lift = getattr(pkg, "lifted", {}).get((p["part"], p["id"]), 0)
            if lift:                          # deliberately started higher (see fix_text_layout)
                og = (og[0], og[1] - lift, og[2], og[3] + lift, og[4])
            if p["tag"] not in ("sp", "pic", "graphicFrame") or o["name"] != p["name"]:
                continue
            if local(o["el"].tag) in ("polygon", "polyline", "path") and id(o["el"]) in drawn:
                continue
            if abs(((og[4] - pg[4]) + 180) % 360 - 180) > 0.05:
                continue                          # rotation differs: report only, never guess
            d = max(abs(og[i] - pg[i]) for i in range(4))
            # where the box's corners land (an edge moves by the change of position plus size)
            d = max([d] + [max(abs(a[0] - b[0]), abs(a[1] - b[1]))
                           for a, b in zip(placed_corners(og), placed_corners(pg[:4] + (og[4],)))])
            if d <= GEOM_TOLERANCE_EMU + 0.5 or d > GEOM_FIX_MAX_EMU:
                continue
            if o["kind"] == "table":        # PowerPoint sizes table rows itself
                continue
            if o.get("autogrow") and not o.get("layout_ok"):
                continue                    # its real size in Impress is not known: leave LibreOffice's
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], p["tag"])
            if not span:
                continue
            blk = s[span[0]:span[1]]
            xtag = "p:xfrm" if p["tag"] == "graphicFrame" else "a:xfrm"
            m = re.search(r"<%s\b[^>]*>(.*?)</%s>" % (xtag, xtag), blk, re.S)
            if not m:
                continue
            inner = m.group(1)
            inner2 = re.sub(r'<a:off x="-?\d+" y="-?\d+"/>',
                            '<a:off x="%d" y="%d"/>' % (round(og[0]), round(og[1])), inner, count=1)
            inner2 = re.sub(r'<a:ext cx="\d+" cy="\d+"/>',
                            '<a:ext cx="%d" cy="%d"/>' % (round(og[2]), round(og[3])), inner2, count=1)
            if inner2 == inner:
                continue
            blk = blk[:m.start(1)] + inner2 + blk[m.end(1):]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            moved.append("slide %d %s (%s)" % (si + 1, elem_label(o, p), mm(d)))
    if moved:
        rep.add("ok", "Geometry", "put back where the ODP has them: " + "; ".join(moved))


def fix_drawn_outlines(pkg: Package, pairs_by_slide, rep: Report, drawn=None):
    """A polygon, polyline or curve whose PPTX drawing is more than 0.01 mm from what Impress draws:
    LibreOffice 6.4, for one, writes the drawing area one step larger than the points (path w="9001"
    for a line 9000 long), so the line comes out 0.02 mm short.  Where the PPTX points (in order) are
    Impress's drawn points under one plain scale and shift per axis (no turn, no flip), the box is set
    so that every point lands exactly where Impress draws it (left at most 0.005 mm off)."""
    drawn = drawn or {}
    tol = GEOM_TOLERANCE_EMU + 0.5
    done, worst = [], 0.0
    for si, slide_pairs in enumerate(pairs_by_slide):
        for o, p in slide_pairs:
            el = o["el"]
            if local(el.tag) not in ("polygon", "polyline", "path") or p["tag"] != "sp" or p["depth"] \
                    or o["depth"] or o.get("arrowheads") or p.get("cxn_drawn"):
                continue
            item = drawn.get(id(el))
            pg = p.get("geom")
            if not item or not item.get("paths") or not pg or abs(pg[4] % 360.0) > 1e-6 or any(p.get("flip", ())):
                continue
            pp = pptx_drawing_points(p)
            dd = drawing_apart(item["paths"], pp) if pp else None
            if dd is None or dd <= tol:
                continue
            s = pkg.text(p["part"])
            span = shape_span(s, p["id"], "sp")
            if not span:
                continue
            blk = s[span[0]:span[1]]
            paths = re.findall(r'<a:path\b([^>]*)>(.*?)</a:path>', blk, re.S)
            dims = {(re.search(r'\bw="(\d+)"', at).group(1) if re.search(r'\bw="(\d+)"', at) else None,
                     re.search(r'\bh="(\d+)"', at).group(1) if re.search(r'\bh="(\d+)"', at) else None)
                    for at, _b in paths}
            if len(dims) != 1 or None in list(dims)[0]:
                continue
            pw, ph = (float(v) for v in list(dims)[0])
            U = [(float(x), float(y)) for _at, body in paths
                 for x, y in re.findall(r'<a:pt x="(-?\d+)" y="(-?\d+)"/>', body)]

            def clean(pts):
                out = []
                for pt in pts:
                    if not out or max(abs(pt[0] - out[-1][0]), abs(pt[1] - out[-1][1])) > 1e-6:
                        out.append(pt)
                if len(out) > 2 and max(abs(out[0][0] - out[-1][0]), abs(out[0][1] - out[-1][1])) <= 1e-6:
                    out.pop()
                return out
            U = clean(U)
            best = None
            for dpath in item["paths"]:
                try:
                    D = clean([(x * 360.0, y * 360.0) for x, y in _svg_path_points(dpath)])
                except (ValueError, IndexError):
                    continue
                if len(D) == len(U) and len(U) >= 2:
                    best = D
                    break
            if best is None or pw <= 0 or ph <= 0:
                continue

            def fit(us, ds, cur):
                n = float(len(us))
                mu, md = sum(us) / n, sum(ds) / n
                var = sum((u - mu) ** 2 for u in us)
                b = sum((u - mu) * (d_ - md) for u, d_ in zip(us, ds)) / var if var > 1e-9 else cur
                return md - b * mu, b
            ax, bx = fit([u[0] for u in U], [d_[0] for d_ in best], pg[2] / pw)
            ay, by = fit([u[1] for u in U], [d_[1] for d_ in best], pg[3] / ph)
            if bx < 0 or by < 0:
                continue
            res = max(max(abs(ax + bx * u[0] - d_[0]), abs(ay + by * u[1] - d_[1])) for u, d_ in zip(U, best))
            nx, ny, nw, nh = round(ax), round(ay), round(bx * pw), round(by * ph)
            move = max(abs(nx - pg[0]), abs(ny - pg[1]), abs(nw - pg[2]), abs(nh - pg[3]))
            if res > 180 or move > 36000:
                continue
            xf = re.search(r'<a:off x="-?\d+" y="-?\d+"\s*/>\s*<a:ext cx="\d+" cy="\d+"\s*/>', blk)
            if not xf:
                continue
            blk = blk[:xf.start()] + '<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>' % (nx, ny, nw, nh) + blk[xf.end():]
            pkg.set_text(p["part"], s[:span[0]] + blk + s[span[1]:])
            p["geom"] = (float(nx), float(ny), float(nw), float(nh), pg[4])
            done.append("slide %d %s (%s)" % (si + 1, elem_label(o, p), mm(dd)))
            worst = max(worst, dd)
    if done:
        rep.add("ok", "Shapes", "%d polygon(s)/polyline(s)/curve(s) now drawn on exactly the points Impress draws "
                "(LibreOffice's export was off by up to %s): %s" % (len(done), mm(worst), "; ".join(done)))


# --------------------------------------------------------------------------- #
#  Animations and slide transitions
# --------------------------------------------------------------------------- #
# Impress stores an effect as an anim:par (or anim:iterate for "by word/letter") carrying
# presentation:node-type / preset-class / preset-id / preset-sub-type, holding the behaviours
# (anim:set, anim:animate, anim:transitionFilter ...).  PowerPoint stores the same as a p:cTn with
# nodeType / presetClass / presetID / presetSubtype holding p:set, p:anim, p:animEffect ...
# PowerPoint plays the behaviours; the preset numbers name the effect in its Animation Pane.
ANIM_CLASS = {"entrance": "entr", "exit": "exit", "emphasis": "emph", "motion-path": "path",
              "media-call": "mediacall", "ole-action": "verb"}
ANIM_CLASS_WORD = {"entr": "entrance", "exit": "exit", "emph": "emphasis", "path": "motion path",
                   "mediacall": "media", "verb": "object action", None: "custom"}
ANIM_NODE = {"on-click": "clickEffect", "with-previous": "withEffect", "after-previous": "afterEffect"}
ANIM_NODE_WORD = {"clickEffect": "on click", "withEffect": "with previous", "afterEffect": "after previous"}
# Preset numbers PowerPoint uses (LibreOffice's own table, oox/source/ppt/commontimenodecontext.cxx).
_ANIM_PRESETS = {
    "entr": "appear 1 fly-in 2 venetian-blinds 3 box 4 checkerboard 5 circle 6 fly-in-slow 7 diamond 8 "
            "dissolve-in 9 fade-in 10 flash-once 11 peek-in 12 plus 13 random-bars 14 spiral-in 15 split 16 "
            "stretchy 17 diagonal-squares 18 swivel 19 wedge 20 wheel 21 wipe 22 zoom 23 random 24 "
            "boomerang 25 bounce 26 colored-lettering 27 movie-credits 28 ease-in 29 float 30 turn-and-grow 31 "
            "breaks 34 pinwheel 35 rise-up 37 falling-in 38 thread 39 unfold 40 whip 41 ascend 42 "
            "center-revolve 43 fade-in-and-swivel 45 descend 47 sling 48 spin-in 49 compress 50 magnify 51 "
            "curve-up 52 fade-in-and-zoom 53 glide 54 expand 55 flip 56 fold 58",
    "emph": "fill-color 1 font 2 font-color 3 font-size 4 font-style 5 grow-and-shrink 6 line-color 7 spin 8 "
            "transparency 9 bold-flash 10 blast 14 bold-reveal 15 color-over-by-word 16 reveal-underline 18 "
            "color-blend 19 color-over-by-letter 20 complementary-color 21 complementary-color-2 22 "
            "contrasting-color 23 darken 24 desaturate 25 flash-bulb 26 flicker 27 grow-with-color 28 "
            "lighten 30 style-emphasis 31 teeter 32 vertical-highlight 33 wave 34 blink 35 shimmer 36",
    "exit": "disappear 1 fly-out 2 venetian-blinds 3 box 4 checkerboard 5 circle 6 crawl-out 7 diamond 8 "
            "dissolve 9 fade-out 10 flash-once 11 peek-out 12 plus 13 random-bars 14 spiral-out 15 split 16 "
            "collapse 17 diagonal-squares 18 swivel 19 wedge 20 wheel 21 wipe 22 zoom 23 random 24 "
            "boomerang 25 bounce 26 colored-lettering 27 movie-credits 28 ease-out 29 float 30 "
            "turn-and-grow 31 breaks 34 pinwheel 35 sink-down 37 swish 38 thread 39 unfold 40 whip 41 "
            "descend 42 center-revolve 43 fade-out-and-swivel 45 ascend 47 sling 48 fade-out-and-zoom 53 "
            "contract 55 spin-out 49 stretchy 50 magnify 51 curve-down 52 glide 54 flip 56 fold 58",
    "path": "4-point-star 16 5-point-star 5 6-point-star 11 8-point-star 17 circle 1 crescent-moon 6 diamond 3 "
            "equal-triangle 13 oval 12 heart 9 hexagon 4 octagon 10 parallelogram 14 pentagon 15 "
            "right-triangle 2 square 7 teardrop 18 trapezoid 8 arc-down 37 arc-left 51 arc-right 58 arc-up 44 "
            "bounce-left 41 bounce-right 54 curvy-left 48 curvy-right 61 decaying-wave 60 "
            "diagonal-down-right 49 diagonal-up-right 56 down 42 funnel 52 spring 53 stairs-down 62 "
            "turn-down 50 turn-down-right 36 turn-up 43 turn-up-right 57 up 64 wave 47 zigzag 38 bean 31 "
            "buzz-saw 25 curved-square 20 curved-x 21 curvy-star 23 figure-8-four 28 horizontal-figure-8 26 "
            "inverted-square 34 inverted-triangle 33 loop-de-loop 24 neutron 29 peanut 27 clover 32 "
            "pointy-star 19 swoosh 30 vertical-figure-8 22 left 35 right 63 spiral-left 55 spiral-right 46 "
            "sine-wave 40 s-curve-1 59 s-curve-2 39 heartbeat 45"}
_ANIM_PREFIX = {"entr": "ooo-entrance-", "emph": "ooo-emphasis-", "exit": "ooo-exit-", "path": "ooo-motionpath-"}
ANIM_PRESET_ID = {}
for _c, _s in _ANIM_PRESETS.items():
    _w = _s.split()
    for _i in range(0, len(_w), 2):
        ANIM_PRESET_ID[(_c, _ANIM_PREFIX[_c] + _w[_i])] = int(_w[_i + 1])
ANIM_SUBTYPE = {"from-top": 1, "from-right": 2, "from-top-right": 3, "from-bottom": 4, "horizontal": 5,
                "from-bottom-right": 6, "from-left": 8, "from-top-left": 9, "vertical": 10,
                "from-bottom-left": 12, "in": 16, "vertical-in": 21, "horizontal-in": 26, "out": 32,
                "out-from-screen-center": 36, "vertical-out": 37, "horizontal-out": 42, "in-slightly": 272,
                "out-slightly": 288, "in-from-screen-center": 528}
ODF_BEHAVIOUR = {"set": "set", "animate": "anim", "animateMotion": "motion", "animateColor": "color",
                 "transitionFilter": "filter", "audio": "audio", "command": "cmd"}
PPTX_BEHAVIOUR = {"set": "set", "anim": "anim", "animMotion": "motion", "animClr": "color", "animRot": "rot",
                  "animScale": "scale", "animEffect": "filter", "audio": "audio", "cmd": "cmd", "video": "video"}
BEHAVIOUR_WORD = {"set": "show/hide", "anim": "property change", "motion": "movement", "color": "colour change",
                  "rot": "rotation", "scale": "resize", "filter": "fade/wipe", "audio": "sound", "cmd": "command",
                  "video": "video", "translate": "movement", "skew": "skew", "physics": "physics movement",
                  "other": "other"}
XML_ID = "{http://www.w3.org/XML/1998/namespace}id"


def odf_time_ms(v):
    """ODF/SMIL time ('1.5s', '500ms', 'PT1.5S', '0:01.5') -> milliseconds, else None ('indefinite', events)."""
    if v is None:
        return None
    v = v.strip()
    m = re.match(r"^([+-]?\d+(?:\.\d*)?|[+-]?\.\d+)(h|min|s|ms)?$", v)
    if m:
        mult = {"h": 3600000.0, "min": 60000.0, "s": 1000.0, "ms": 1.0}.get(m.group(2) or "s")
        return int(round(float(m.group(1)) * mult))
    m = re.match(r"^P(?:\d+D)?T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?$", v, re.I)
    if m and any(m.groups()):
        h, mi, s = (float(g or 0) for g in m.groups())
        return int(round(((h * 60 + mi) * 60 + s) * 1000))
    m = re.match(r"^(?:(\d+):)?(\d+):(\d+(?:\.\d+)?)$", v)
    if m:
        return int(round(((float(m.group(1) or 0) * 60 + float(m.group(2))) * 60 + float(m.group(3))) * 1000))
    return None


def expected_preset(cls, preset_id, sub):
    """(presetID, presetSubtype) LibreOffice writes - and PowerPoint expects - for an Impress preset."""
    pid = None
    if preset_id:
        if preset_id.startswith("ppt_"):
            tail = preset_id.rsplit("_", 1)[-1]
            pid = int(tail) if tail.isdigit() else None
        else:
            pid = ANIM_PRESET_ID.get((cls, preset_id))
    if not sub:
        return pid, None
    if cls in ("entr", "exit") and pid != 21:
        special = {5: {"downward": 5, "across": 10}, 17: {"across": 10},
                   18: {"right-to-top": 3, "right-to-bottom": 6, "left-to-top": 9, "left-to-bottom": 12}}
        if sub in special.get(pid, {}):
            return pid, special[pid][sub]
        if sub in ANIM_SUBTYPE:
            return pid, ANIM_SUBTYPE[sub]
    return pid, int(sub) if sub.isdigit() else 0


def preset_word(preset_id):
    if not preset_id:
        return "custom effect"
    w = re.sub(r"^(ooo-(entrance|exit|emphasis|motionpath)-|ppt_)", "", preset_id)
    return "'%s'" % w.replace("-", " ").replace("_", " ").capitalize()


def _odf_leaves(node, offset, out):
    for c in node:
        t = local(c.tag)
        if not c.tag.startswith("{%s}" % NS["anim"]) and t != "animatePhysics":
            continue
        b = odf_time_ms(ga(c, "smil", "begin")) or 0
        if t in ("par", "seq", "iterate"):
            _odf_leaves(c, offset + b, out)
            continue
        if t == "animateTransform":
            st = ga(c, "svg", "type") or ""
            kind = {"rotate": "rot", "scale": "scale", "translate": "translate"}.get(st, "skew")
        elif t == "animatePhysics":
            kind = "physics"
        else:
            kind = ODF_BEHAVIOUR.get(t, "other")
        rc = ga(c, "smil", "repeatCount")
        out.append({"kind": kind, "begin": offset + b, "dur": odf_time_ms(ga(c, "smil", "dur")),
                    "target": ga(c, "smil", "targetElement"), "sub": ga(c, "anim", "sub-item"),
                    "attr": ga(c, "smil", "attributeName"), "el": c,
                    "accel": float(ga(c, "smil", "accelerate") or 0), "decel": float(ga(c, "smil", "decelerate") or 0),
                    "autorev": ga(c, "smil", "autoReverse") == "true",
                    "repeat": rc if rc in (None, "indefinite") else
                    (int(round(float(rc) * 1000)) if re.match(r"^\d+(\.\d+)?$", rc) else None)})


def _odf_effect(node, trigger):
    cls = ANIM_CLASS.get(ga(node, "presentation", "preset-class"))
    preset = ga(node, "presentation", "preset-id")
    sub = ga(node, "presentation", "preset-sub-type")
    leaves = []
    _odf_leaves(node, 0, leaves)
    target = ga(node, "smil", "targetElement") or next((x["target"] for x in leaves if x["target"]), None)
    sub_item = ga(node, "anim", "sub-item") or next((x["sub"] for x in leaves if x["sub"]), None)
    it = None
    if local(node.tag) == "iterate":
        it = {"by-word": "wd", "by-letter": "lt"}.get(ga(node, "anim", "iterate-type") or "", "el")
    ends = [x["begin"] + x["dur"] for x in leaves if x["dur"] is not None]
    rc = ga(node, "smil", "repeatCount")
    rd = ga(node, "smil", "repeatDur")
    pid, psub = expected_preset(cls, preset, sub)
    return {"trigger": trigger, "cls": cls, "preset": preset, "sub": sub, "pid": pid, "psub": psub,
            "node": ANIM_NODE.get(ga(node, "presentation", "node-type")), "target": target,
            "text_only": sub_item == "text", "delay": odf_time_ms(ga(node, "smil", "begin")) or 0,
            "dur": max(ends) if ends else None,
            "repeat": rc if rc in (None, "indefinite") else
            (int(round(float(rc) * 1000)) if re.match(r"^\d+(\.\d+)?$", rc) else None),
            "repeat_dur": rd, "end": ga(node, "smil", "end"),
            "rewind": ga(node, "smil", "fill") == "remove", "autorev": ga(node, "smil", "autoReverse") == "true",
            "accel": float(ga(node, "smil", "accelerate") or 0), "decel": float(ga(node, "smil", "decelerate") or 0),
            "iterate": it, "interval": odf_time_ms(ga(node, "anim", "iterate-interval")),
            "kinds": sorted(x["kind"] for x in leaves), "group": ga(node, "presentation", "group-id"),
            "leaves": leaves, "el": node}


def odp_timing(page):
    """Effects of one Impress page in play order, and the transition length (ms) if stored in the timing."""
    effects, trans_ms = [], None
    root = next((c for c in page if c.tag == q("anim", "par") and
                 ga(c, "presentation", "node-type") == "timing-root"), None)
    if root is None:
        return effects, trans_ms
    for k, seq in enumerate(root):
        nt = ga(seq, "presentation", "node-type")
        if seq.tag == q("anim", "par") and (ga(seq, "smil", "begin") or "").endswith(".begin"):
            tf = seq.find(q("anim", "transitionFilter"))       # Impress reads only the first child
            if k == 0 and tf is not None and odf_time_ms(ga(tf, "smil", "dur")) is not None:
                trans_ms = odf_time_ms(ga(tf, "smil", "dur"))
            continue
        if nt not in ("main-sequence", "interactive-sequence"):
            continue
        trigger = None
        if nt == "interactive-sequence":
            # Impress keeps the trigger ("<shape id>.click") on each click group; older files on the sequence
            for b in [ga(seq, "smil", "begin")] + [ga(c, "smil", "begin") for c in seq]:
                m = re.match(r"^(.+)\.click(?:[+-].*)?$", b or "")
                if m:
                    trigger = m.group(1)
                    break
            trigger = trigger or "?"
        for node in seq.iter():
            if node is not seq and local(node.tag) in ("par", "iterate") and \
                    ga(node, "presentation", "node-type") in ANIM_NODE:
                effects.append(_odf_effect(node, trigger))
    return effects, trans_ms


def _ppt_delay(ctn):
    st = ctn.find(q("p", "stCondLst")) if ctn is not None else None
    for c in (st if st is not None else []):
        d = c.get("delay")
        if d and d.lstrip("-").isdigit() and c.get("evt") is None:
            return int(d)
    return 0


def _ppt_leaves(ctn, offset, out):
    cl = ctn.find(q("p", "childTnLst")) if ctn is not None else None
    for b in (cl if cl is not None else []):
        t = local(b.tag)
        if t in ("par", "seq", "excl"):
            inner = b.find(q("p", "cTn"))
            _ppt_leaves(inner, offset + _ppt_delay(inner), out)
            continue
        if t not in PPTX_BEHAVIOUR:
            continue
        cb = b.find(q("p", "cMediaNode") if t in ("audio", "video") else q("p", "cBhvr"))
        ct = cb.find(q("p", "cTn")) if cb is not None else None
        d = ct.get("dur") if ct is not None else None
        sp = cb.find(q("p", "tgtEl") + "/" + q("p", "spTgt")) if cb is not None else None
        prg = sp.find(".//" + q("p", "pRg")) if sp is not None else None
        rc = ct.get("repeatCount") if ct is not None else None
        out.append({"kind": PPTX_BEHAVIOUR[t], "begin": offset + _ppt_delay(ct),
                    "dur": int(d) if d and d.isdigit() else None, "ctn": ct,
                    "accel": int(ct.get("accel", "0")) / 100000.0 if ct is not None else 0.0,
                    "decel": int(ct.get("decel", "0")) / 100000.0 if ct is not None else 0.0,
                    "autorev": ct is not None and ct.get("autoRev") in ("1", "true"),
                    "repeat": rc if rc in (None, "indefinite") else (int(rc) if rc.isdigit() else None),
                    "spid": sp.get("spid") if sp is not None else None,
                    "para": int(prg.get("st", "0")) if prg is not None else None,
                    "text_only": sp is not None and sp.find(q("p", "txEl")) is not None and prg is None,
                    "el": b})


def pptx_timing(root):
    """Effects of one PowerPoint slide (its XML root) in play order."""
    effects = []
    tm = root.find(q("p", "timing"))
    top = tm.find(q("p", "tnLst") + "/" + q("p", "par") + "/" + q("p", "cTn")) if tm is not None else None
    cl = top.find(q("p", "childTnLst")) if top is not None else None
    for seq in (cl if cl is not None else []):
        if seq.tag != q("p", "seq"):
            continue
        sc = seq.find(q("p", "cTn"))
        if sc is None or sc.get("nodeType") not in ("mainSeq", "interactiveSeq"):
            continue
        trigger = None
        if sc.get("nodeType") == "interactiveSeq":
            sp = sc.find(".//" + q("p", "stCondLst") + "/" + q("p", "cond") + "/" + q("p", "tgtEl") +
                         "/" + q("p", "spTgt"))
            trigger = sp.get("spid") if sp is not None else "?"
        for ct in sc.iter(q("p", "cTn")):
            if ct is sc or ct.get("nodeType") not in ANIM_NODE_WORD:
                continue
            leaves = []
            _ppt_leaves(ct, 0, leaves)
            tg = next((x for x in leaves if x["spid"]), None)
            itx = ct.find(q("p", "iterate"))
            ends = [x["begin"] + x["dur"] for x in leaves if x["dur"] is not None]
            rc = ct.get("repeatCount")
            pid, psub = ct.get("presetID"), ct.get("presetSubtype")
            effects.append({
                "trigger": trigger, "cls": ct.get("presetClass"),
                "pid": int(pid) if pid and pid.isdigit() else None,
                "psub": int(psub) if psub and psub.isdigit() else None,
                "node": ct.get("nodeType"), "spid": tg["spid"] if tg else None,
                "para": tg["para"] if tg else None, "text_only": bool(tg and tg["text_only"]),
                "delay": _ppt_delay(ct), "dur": max(ends) if ends else None,
                "repeat": rc if rc in (None, "indefinite") else (int(rc) if rc.isdigit() else None),
                "end": ct.find(q("p", "endCondLst")) is not None,
                "rewind": ct.get("fill") == "remove", "autorev": ct.get("autoRev") in ("1", "true"),
                "accel": int(ct.get("accel", "0")) / 100000.0, "decel": int(ct.get("decel", "0")) / 100000.0,
                "iterate": (itx.get("type", "el") if itx is not None else None),
                "kinds": sorted(x["kind"] for x in leaves), "grp": ct.get("grpId"), "leaves": leaves,
                "el": ct, "seq": seq})
    return effects


def odp_id_map(oslide):
    """Impress object/paragraph id -> (scan record, paragraph index or None)."""
    m = {}
    for e in oslide["elems"]:
        el = e["el"]
        for a in (ga(el, "draw", "id"), el.get(XML_ID)):
            if a:
                m[a] = (e, None)
        if e["kind"] in ("table", "image", "media", "chart", "math", "ole", "group", "3d"):
            continue
        for i, (p_el, _lvl) in enumerate(odf_paragraphs(el)):
            for a in (p_el.get(XML_ID), ga(p_el, "text", "id")):
                if a:
                    m[a] = (e, i)
    return m


def _fx_label(fx, names):
    """'entrance 'Fly in' (on click) on 'Title 1', paragraph 2'."""
    shape = names.get(fx.get("_key")) or "an object"
    para = " paragraph %d" % (fx["_para"] + 1) if fx.get("_para") is not None else ""
    return "%s %s (%s) on %s%s" % (ANIM_CLASS_WORD.get(fx["cls"], fx["cls"] or "custom"), preset_word(fx.get("preset")),
                                   ANIM_NODE_WORD.get(fx["node"], fx["node"] or "?"), shape, para)


def _sec(ms):
    return "%g s" % round((ms or 0) / 1000.0, 3)


def _repeat_word(r):
    if r is None:
        return "none"
    if r == "indefinite":
        return "until end of slide"
    return "%g times" % (r / 1000.0)


def compare_effects(o_fx, p_fx):
    """Differences (plain words) between one Impress effect and the PowerPoint effect paired with it."""
    d = []
    if o_fx["cls"] != p_fx["cls"]:
        d.append("type %s became %s" % (ANIM_CLASS_WORD.get(o_fx["cls"], o_fx["cls"]),
                                        ANIM_CLASS_WORD.get(p_fx["cls"], p_fx["cls"])))
    if o_fx["pid"] is not None and o_fx["pid"] != p_fx["pid"]:
        d.append("PowerPoint effect number %s instead of %s" % (p_fx["pid"], o_fx["pid"]))
    if o_fx["psub"] is not None and o_fx["psub"] != (p_fx["psub"] or 0):
        d.append("direction/variant %s instead of %s" % (p_fx["psub"], o_fx["psub"]))
    if o_fx["node"] != p_fx["node"]:
        d.append("starts %s instead of %s" % (ANIM_NODE_WORD.get(p_fx["node"], p_fx["node"]),
                                              ANIM_NODE_WORD.get(o_fx["node"], o_fx["node"])))
    if o_fx.get("_spid") != p_fx["spid"]:
        d.append("acts on a different object")
    elif o_fx.get("_para") != p_fx["para"]:
        d.append("acts on paragraph %s instead of %s" % (
            "(all)" if p_fx["para"] is None else p_fx["para"] + 1,
            "(all)" if o_fx.get("_para") is None else o_fx["_para"] + 1))
    if abs(o_fx["delay"] - p_fx["delay"]) > 1:
        d.append("delay %s instead of %s" % (_sec(p_fx["delay"]), _sec(o_fx["delay"])))
    if o_fx["dur"] is not None and (p_fx["dur"] is None or abs(o_fx["dur"] - p_fx["dur"]) > 1):
        d.append("duration %s instead of %s" % (_sec(p_fx["dur"]), _sec(o_fx["dur"])))
    if o_fx["repeat"] != p_fx["repeat"] and not (o_fx["repeat"] in (None, 1000) and p_fx["repeat"] in (None, 1000)):
        d.append("repeat %s instead of %s" % (_repeat_word(p_fx["repeat"]), _repeat_word(o_fx["repeat"])))
    if o_fx["rewind"] != p_fx["rewind"]:
        d.append("'rewind when done' %s" % ("lost" if o_fx["rewind"] else "added"))
    if o_fx["autorev"] != p_fx["autorev"]:
        d.append("'auto-reverse' %s" % ("lost" if o_fx["autorev"] else "added"))
    if abs(o_fx["accel"] - p_fx["accel"]) > 0.005 or abs(o_fx["decel"] - p_fx["decel"]) > 0.005:
        d.append("accelerate/decelerate %g/%g instead of %g/%g" % (p_fx["accel"], p_fx["decel"],
                                                                 o_fx["accel"], o_fx["decel"]))
    if (o_fx["iterate"] or "el") != (p_fx["iterate"] or "el") and (o_fx["iterate"] or p_fx["iterate"]):
        w = {"wd": "word by word", "lt": "letter by letter", "el": "all at once"}
        d.append("text animates %s instead of %s" % (w.get(p_fx["iterate"] or "el"), w.get(o_fx["iterate"] or "el")))
    lw = set()
    for a, b in _leaf_pairs(o_fx, p_fx):
        if abs(a["accel"] - b["accel"]) > 0.005 or abs(a["decel"] - b["decel"]) > 0.005:
            lw.add("acceleration")
        if a["autorev"] != b["autorev"]:
            lw.add("auto-reverse")
        if a["repeat"] != b["repeat"] and not (a["repeat"] in (None, 1000) and b["repeat"] in (None, 1000)):
            lw.add("repeat")
        if a["dur"] is not None and b["dur"] is not None and abs(a["dur"] - b["dur"]) > 1 and a["kind"] != "set":
            lw.add("timing")
    if lw:
        d.append("%s of single animation steps differ" % "/".join(sorted(lw)))
    ok, pk = list(o_fx["kinds"]), list(p_fx["kinds"])
    if ok != pk:
        lost = [k for k in ok if k not in pk or ok.count(k) > pk.count(k)]
        if lost:
            d.append("lost part of the effect (%s)" % ", ".join(sorted({BEHAVIOUR_WORD.get(k, k) for k in lost})))
        elif len(pk) != len(ok):
            d.append("has %d animation steps instead of %d" % (len(pk), len(ok)))
    return d


def _leaf_pairs(o_fx, p_fx):
    """Pair the animation steps of two matched effects, in order, by kind."""
    a, b = o_fx.get("leaves") or [], p_fx.get("leaves") or []
    sm = difflib.SequenceMatcher(None, [x["kind"] for x in a], [x["kind"] for x in b], autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            out += list(zip(a[i1:i2], b[j1:j2]))
    return out


def timing_pairs(oslide, pslide, pairs, proot):
    """Pair the Impress effects of a slide with PowerPoint's; returns (pairs, missing, extra, names)."""
    o_fx, _tr = odp_timing(oslide["page"])
    p_fx = pptx_timing(proot)
    idm = odp_id_map(oslide)
    to_p = {id(o): p for o, p in pairs}
    names = {}
    for o, p in pairs:
        names[str(p["id"])] = o["name"] or p["name"] or ("a %s" % o["kind"])
    for fx in o_fx:
        e, para = idm.get(fx["target"] or "", (None, None))
        p = to_p.get(id(e)) if e is not None else None
        fx["_spid"] = str(p["id"]) if p is not None else None
        fx["_key"] = fx["_spid"]
        fx["_para"] = para
        if fx["trigger"]:
            te, _ = idm.get(fx["trigger"], (None, None))
            tp = to_p.get(id(te)) if te is not None else None
            fx["_trig"] = str(tp["id"]) if tp is not None else "?" + fx["trigger"]
        else:
            fx["_trig"] = None
    for fx in p_fx:
        fx["_key"] = fx["spid"]
        fx["_para"] = fx["para"]
        fx["_trig"] = fx["trigger"]
    out, missing, extra = [], [], []
    for trig in sorted({f["_trig"] or "" for f in o_fx} | {f["_trig"] or "" for f in p_fx}):
        a = [f for f in o_fx if (f["_trig"] or "") == trig]
        b = [f for f in p_fx if (f["_trig"] or "") == trig]
        sa = [(f["cls"], f["_spid"], f["_para"]) for f in a]
        sb = [(f["cls"], f["spid"], f["para"]) for f in b]
        sm = difflib.SequenceMatcher(None, sa, sb, autojunk=False)
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op == "equal" or (op == "replace" and i2 - i1 == j2 - j1):
                out += list(zip(a[i1:i2], b[j1:j2]))
            else:
                missing += a[i1:i2]
                extra += b[j1:j2]
    return out, missing, extra, names, o_fx, p_fx


def odp_transition(doc, page, trans_ms):
    """Impress slide transition: dict(kind, ms, auto_ms) or None."""
    typ = doc.page_prop(page, "smil", "type")
    style = doc.page_prop(page, "presentation", "transition-style")
    kind = None
    if typ and typ != "none":
        kind = "%s/%s" % (typ, doc.page_prop(page, "smil", "subtype") or "")
    elif style and style != "none":
        kind = style
    auto = None
    if doc.page_prop(page, "presentation", "transition-type") == "automatic":
        auto = odf_time_ms(doc.page_prop(page, "presentation", "duration"))
    sound = doc.page_sound(page)
    if kind is None and auto is None and sound is None:
        return None
    ms = trans_ms
    if ms is None and kind is not None:          # older files: only a speed word (measured on 6.4-24.2)
        sp = doc.page_prop(page, "presentation", "transition-speed") or "medium"
        ms = {"fast": 1000, "slow": 3000}.get(sp, 2000)
    return {"kind": kind, "ms": ms, "auto_ms": auto, "sound": sound}


def pptx_transition(proot):
    """PowerPoint slide transition: dict(kind, ms, auto_ms) or None (the p14 choice wins, as in PowerPoint)."""
    tr = None
    for ac in proot.findall(q("mc", "AlternateContent")):
        ch = ac.find(q("mc", "Choice") + "/" + q("p", "transition"))
        if ch is not None:
            tr = ch
            break
    if tr is None:
        tr = proot.find(q("p", "transition"))
    if tr is None:
        return None
    kids = [local(c.tag) for c in tr if local(c.tag) not in ("sndAc", "extLst")]
    ms = None
    for k, v in tr.attrib.items():
        if k.endswith("}dur") and v.isdigit():
            ms = int(v)
    if ms is None:
        ms = {"fast": 500, "med": 750, "slow": 1000}.get(tr.get("spd", "fast"), 500)
    adv = tr.get("advTm")
    snd = tr.find(q("p", "sndAc") + "/" + q("p", "stSnd") + "/" + q("p", "snd"))
    return {"kind": kids[0] if kids else None, "ms": ms, "auto_ms": int(adv) if adv and adv.isdigit() else None,
            "click": tr.get("advClick", "1") not in ("0", "false"),
            "sound": snd.get(q("r", "embed")) if snd is not None else None}


def _ser_fragment(el) -> str:
    for pfx in ("p", "a", "r", "mc", "p14"):
        ET.register_namespace(pfx, NS[pfx])
    return ET.tostring(el, encoding="unicode")


def _set_attr_or_drop(el, name, value):
    if value is None:
        el.attrib.pop(name, None)
    else:
        el.set(name, value)


def _pct(v):
    return None if not v else str(int(round(v * 100000)))


def _repeat_attr(r):
    return None if r in (None, 1000) else ("indefinite" if r == "indefinite" else str(int(r)))


_CTN_ORDER = ("stCondLst", "endCondLst", "endSync", "iterate", "childTnLst", "subTnLst")


def _ctn_insert(ctn, child):
    """Insert a child into a p:cTn at its schema position."""
    rank = _CTN_ORDER.index(local(child.tag))
    for i, c in enumerate(list(ctn)):
        if local(c.tag) in _CTN_ORDER and _CTN_ORDER.index(local(c.tag)) > rank:
            ctn.insert(i, child)
            return
    ctn.append(child)


def _set_delay(ctn, ms):
    st = ctn.find(q("p", "stCondLst"))
    if st is None:
        st = ET.Element(q("p", "stCondLst"))
        _ctn_insert(ctn, st)
    for c in st.findall(q("p", "cond")):
        d = c.get("delay")
        if c.get("evt") is None and d and d.lstrip("-").isdigit():
            c.set("delay", str(int(ms)))
            return
    ET.SubElement(st, q("p", "cond"), {"delay": str(int(ms))})


def _trigger_cond(parent_tag, spid):
    cond = ET.Element(q("p", "cond"), {"evt": "onClick", "delay": "0"})
    tg = ET.SubElement(cond, q("p", "tgtEl"))
    ET.SubElement(tg, q("p", "spTgt"), {"spid": spid})
    lst = ET.Element(q("p", parent_tag))
    lst.append(cond)
    return lst


def _canon_interactive(seq, spid):
    """Rewrite a click-trigger sequence in the form PowerPoint itself writes: the sequence starts when the
    trigger is clicked, its first group runs at once, every further click on the trigger runs the next group."""
    changed = False
    for k, v in (("concurrent", "1"), ("nextAc", "seek")):
        if seq.get(k) != v:
            seq.set(k, v)
            changed = True
    ct = seq.find(q("p", "cTn"))
    for k, v in (("restart", "whenNotActive"), ("fill", "hold"), ("evtFilter", "cancelBubble")):
        if ct.get(k) != v:
            ct.set(k, v)
            changed = True
    old = ct.find(q("p", "stCondLst"))
    want = _trigger_cond("stCondLst", spid)
    if old is None or _ser_fragment(old) != _ser_fragment(want):
        if old is not None:
            ct.remove(old)
        _ctn_insert(ct, want)
        changed = True
    if ct.find(q("p", "endSync")) is None:
        es = ET.Element(q("p", "endSync"), {"evt": "end", "delay": "0"})
        ET.SubElement(es, q("p", "rtn"), {"val": "all"})
        _ctn_insert(ct, es)
        changed = True
    cl = ct.find(q("p", "childTnLst"))
    for k, par in enumerate(cl.findall(q("p", "par")) if cl is not None else []):
        pc = par.find(q("p", "cTn"))
        if pc is None:
            continue
        st = pc.find(q("p", "stCondLst"))
        conds = st.findall(q("p", "cond")) if st is not None else []
        want_delay = "0" if k == 0 else "indefinite"
        if len(conds) == 1 and conds[0].get("delay") == want_delay and conds[0].get("evt") is None and len(conds[0]) == 0:
            continue
        if st is not None:
            pc.remove(st)
        st = ET.Element(q("p", "stCondLst"))
        ET.SubElement(st, q("p", "cond"), {"delay": want_delay})
        _ctn_insert(pc, st)
        changed = True
    nxt = seq.find(q("p", "nextCondLst"))
    want = _trigger_cond("nextCondLst", spid)
    if seq.find(q("p", "prevCondLst")) is not None or nxt is None or _ser_fragment(nxt) != _ser_fragment(want):
        for tag in ("prevCondLst", "nextCondLst"):
            for e in seq.findall(q("p", tag)):
                seq.remove(e)
        seq.append(want)
        changed = True
    return changed


def _repair_effect(o, p):
    """Make one PowerPoint effect carry the Impress effect's settings; returns what was changed."""
    ct, done = p["el"], set()
    if o["cls"] and o["cls"] != p["cls"]:
        ct.set("presetClass", o["cls"])
        done.add("effect type")
    if o["pid"] is not None and o["pid"] != p["pid"]:
        ct.set("presetID", str(o["pid"]))
        done.add("effect name")
    if o["psub"] is not None and o["psub"] != (p["psub"] or 0):
        ct.set("presetSubtype", str(o["psub"]))
        done.add("direction")
    if o["node"] and o["node"] != p["node"]:
        ct.set("nodeType", o["node"])
        done.add("start")
    if abs(o["delay"] - p["delay"]) > 1:
        _set_delay(ct, o["delay"])
        done.add("delay")
    if o["repeat"] != p["repeat"] and not (o["repeat"] in (None, 1000) and p["repeat"] in (None, 1000)):
        _set_attr_or_drop(ct, "repeatCount", _repeat_attr(o["repeat"]))
        done.add("repeat")
    if o["rewind"] != p["rewind"]:
        ct.set("fill", "remove" if o["rewind"] else "hold")
        done.add("rewind")
    if o["autorev"] != p["autorev"]:
        _set_attr_or_drop(ct, "autoRev", "1" if o["autorev"] else None)
        done.add("auto-reverse")
    if abs(o["accel"] - p["accel"]) > 0.005 or abs(o["decel"] - p["decel"]) > 0.005:
        _set_attr_or_drop(ct, "accel", _pct(o["accel"]))
        _set_attr_or_drop(ct, "decel", _pct(o["decel"]))
        done.add("acceleration")
    if o["iterate"] and (p["iterate"] or "el") != o["iterate"]:
        itx = ct.find(q("p", "iterate"))
        if itx is None:
            itx = ET.Element(q("p", "iterate"))
            ET.SubElement(itx, q("p", "tmAbs"), {"val": str(o.get("interval") or 0)})
            _ctn_insert(ct, itx)
        itx.set("type", o["iterate"])
        done.add("text build")
    for a, b in _leaf_pairs(o, p):
        lc = b.get("ctn")
        if lc is None:
            continue
        if abs(a["accel"] - b["accel"]) > 0.005 or abs(a["decel"] - b["decel"]) > 0.005:
            _set_attr_or_drop(lc, "accel", _pct(a["accel"]))
            _set_attr_or_drop(lc, "decel", _pct(a["decel"]))
            done.add("acceleration")
        if a["autorev"] != b["autorev"]:
            _set_attr_or_drop(lc, "autoRev", "1" if a["autorev"] else None)
            done.add("auto-reverse")
        if a["repeat"] != b["repeat"] and not (a["repeat"] in (None, 1000) and b["repeat"] in (None, 1000)):
            _set_attr_or_drop(lc, "repeatCount", _repeat_attr(a["repeat"]))
            done.add("repeat")
        if a["dur"] is not None and b["dur"] is not None and abs(a["dur"] - b["dur"]) > 1 and a["kind"] != "set":
            lc.set("dur", str(int(a["dur"])))
            done.add("duration")
    return done


def _transition_span(xml):
    """(start, end) of the slide transition (plain or wrapped in mc:AlternateContent), or None."""
    base = xml.find("</p:cSld>")
    if base < 0:
        return None
    m = re.compile(r"<mc:AlternateContent\b(?:(?!</mc:AlternateContent>).)*?<p:transition\b.*?</mc:AlternateContent>",
                   re.S).search(xml, base)
    t = re.compile(r"<p:transition\b(?:[^>]*/>|.*?</p:transition>)", re.S).search(xml, base)
    if m and (not t or m.start() <= t.start()):
        return m.start(), m.end()
    return (t.start(), t.end()) if t else None


def _add_sound(tr, snd):
    """Give a p:transition its start sound (rid, name) if it has none."""
    if snd is None or tr.find(q("p", "sndAc")) is not None:
        return
    ac = ET.Element(q("p", "sndAc"))
    st = ET.SubElement(ac, q("p", "stSnd"))
    ET.SubElement(st, q("p", "snd"), {q("r", "embed"): snd[0], "name": snd[1]})
    ext = tr.find(q("p", "extLst"))
    if ext is not None:
        tr.insert(list(tr).index(ext), ac)
    else:
        tr.append(ac)


def _transition_xml(proot, ms, auto_ms, snd=None):
    """PowerPoint transition XML with this length (ms), auto-advance time and sound, keeping the effect."""
    choice = plain = None
    for ac in proot.findall(q("mc", "AlternateContent")):
        ch = ac.find(q("mc", "Choice") + "/" + q("p", "transition"))
        if ch is not None:
            choice = ch
            plain = ac.find(q("mc", "Fallback") + "/" + q("p", "transition"))
    if choice is None:
        plain = proot.find(q("p", "transition"))
    if plain is None and choice is None:
        return None
    spd = "fast" if ms <= 500 else ("med" if ms < 1000 else "slow")
    out = []
    for tr in (choice, plain):
        if tr is None:
            out.append(None)
            continue
        tr.set("spd", spd)
        _set_attr_or_drop(tr, "advTm", str(int(auto_ms)) if auto_ms is not None else None)
        tr.attrib.pop("{%s}dur" % NS["p14"], None)
        _add_sound(tr, snd)
        out.append(tr)
    choice, plain = out
    if ms in (500, 750, 1000):
        if choice is None:
            return _ser_fragment(plain)
    else:
        if choice is None:
            choice = ET.fromstring(_ser_fragment(plain))
        choice.set("{%s}dur" % NS["p14"], str(int(ms)))
    if plain is None:                      # a PowerPoint 2010+ effect only: keep a simple fade for 2007
        plain = ET.Element(q("p", "transition"), {"spd": spd})
        if auto_ms is not None:
            plain.set("advTm", str(int(auto_ms)))
        ET.SubElement(plain, q("p", "fade"))
        _add_sound(plain, snd)
    ch = _ser_fragment(choice)
    ch = re.sub(r'\sxmlns:p14="[^"]*"', "", ch)
    return ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice xmlns:p14="%s" Requires="p14">%s</mc:Choice>'
            '<mc:Fallback>%s</mc:Fallback></mc:AlternateContent>' % (NS["mc"], NS["p14"], ch, _ser_fragment(plain)))


def fix_animations(pkg: Package, doc: OdpDoc, oslides, pairs, rep: Report):
    """Give every PowerPoint effect and slide transition the settings it has in Impress."""
    if not oslides:
        return
    parts = pkg.slide_parts()
    stats = {}
    n_trig = n_trans = 0
    media = {}                                   # sound bytes -> part name in the PPTX

    def embed_sound(part, href):
        """Embed a sound Impress plays (stored in the ODP or linked) -> (rid, name), or None."""
        data = odp_picture_bytes(doc, {"href": href})
        if not data:
            return None
        name = urllib.parse.unquote(os.path.basename(href)) or "sound.wav"
        ext = os.path.splitext(name)[1].lower().lstrip(".") or "wav"
        if data not in media:
            media[data] = pkg.unique_name("ppt/media/sound%d." + ext)
            pkg.add(media[data], data)
            pkg.ensure_default_ct(ext, MEDIA_CT.get(ext, "audio/wav"))
        target = os.path.relpath(media[data], os.path.dirname(part)).replace("\\", "/")
        for rid, typ, tgt, mode in pkg.rels(part):
            if typ == REL_AUDIO and tgt == target:
                return rid, name
        return pkg.add_rel(part, REL_AUDIO, target), name
    for si, (oslide, part) in enumerate(zip(oslides, parts)):
        if si >= len(pairs):
            break
        xml = pkg.text(part)
        proot = ET.fromstring(xml)
        changed = False
        timing = proot.find(q("p", "timing"))
        if timing is not None:
            fx_pairs, _miss, _extra, _names, _ofx, p_fx = timing_pairs(oslide, None, pairs[si], proot)
            next_id = [max([int(c.get("id")) for c in timing.iter(q("p", "cTn")) if (c.get("id") or "").isdigit()]
                           or [0]) + 1]
            for o, p in fx_pairs:
                for w in _repair_effect(o, p):
                    stats[w] = stats.get(w, 0) + 1
                    changed = True
                lost = [x for x in o.get("leaves", []) if x["kind"] == "audio"]
                if lost and "audio" not in p["kinds"]:
                    for x in lost:
                        snd = embed_sound(part, ga(x["el"], "xlink", "href", "") or "")
                        cl = p["el"].find(q("p", "childTnLst"))
                        if snd is None or cl is None:
                            continue
                        au = ET.SubElement(cl, q("p", "audio"))
                        mn = ET.SubElement(au, q("p", "cMediaNode"), {"vol": "80000"})
                        ct = ET.SubElement(mn, q("p", "cTn"), {"id": str(next_id[0]), "fill": "hold"})
                        next_id[0] += 1
                        st = ET.SubElement(ct, q("p", "stCondLst"))
                        ET.SubElement(st, q("p", "cond"), {"delay": str(int(x["begin"]))})
                        tg = ET.SubElement(mn, q("p", "tgtEl"))
                        ET.SubElement(tg, q("p", "sndTgt"), {q("r", "embed"): snd[0], "name": snd[1]})
                        stats["sound"] = stats.get("sound", 0) + 1
                        changed = True
            for seq in {id(f["seq"]): f["seq"] for f in p_fx}.values():
                sc = seq.find(q("p", "cTn"))
                if sc.get("nodeType") == "mainSeq":
                    for k, v in (("concurrent", "1"), ("nextAc", "seek")):
                        if seq.get(k) is None:
                            seq.set(k, v)
                            changed = True
                elif sc.get("nodeType") == "interactiveSeq":
                    sp = sc.find(".//" + q("p", "stCondLst") + "/" + q("p", "cond") + "/" + q("p", "tgtEl") +
                                 "/" + q("p", "spTgt"))
                    if sp is not None and sp.get("spid") and _canon_interactive(seq, sp.get("spid")):
                        n_trig += 1
                        changed = True
        if timing is not None:
            # an effect whose only part LibreOffice could not export (physics) keeps an empty list:
            # not allowed by the file format, PowerPoint would offer to "repair" the file
            for parent in list(timing.iter()):
                for c in list(parent):
                    if local(c.tag) in ("childTnLst", "subTnLst") and len(c) == 0:
                        parent.remove(c)
                        changed = True
        new_xml = xml
        if changed:
            span = re.search(r"<p:timing\b.*?</p:timing>", new_xml, re.S)
            new_xml = new_xml[:span.start()] + _ser_fragment(timing) + new_xml[span.end():]
        ot = odp_transition(doc, oslide["page"], odp_timing(oslide["page"])[1])
        pt = pptx_transition(proot)
        lost_snd = bool(ot and pt and ot["sound"] and not pt["sound"])
        if ot and pt and ot["ms"] and (ot["ms"] != pt["ms"] or ot["auto_ms"] != pt["auto_ms"] or lost_snd):
            span = _transition_span(new_xml)
            snd = embed_sound(part, ot["sound"]) if lost_snd else None
            tx = _transition_xml(ET.fromstring(xml), ot["ms"], ot["auto_ms"], snd)
            if span and tx:
                new_xml = new_xml[:span[0]] + tx + new_xml[span[1]:]
                n_trans += 1
        if new_xml != xml:
            ET.fromstring(new_xml)
            pkg.set_text(part, new_xml)
    if stats:
        words = ", ".join("%s (%d)" % (k, v) for k, v in sorted(stats.items()))
        rep.add("ok", "Animations", "effect settings LibreOffice dropped or changed were restored: " + words)
    if n_trig:
        rep.add("ok", "Animations", "%d click-trigger sequence(s) rewritten the way PowerPoint stores them "
                "(the effect starts when its trigger object is clicked)" % n_trig)
    if n_trans:
        rep.add("ok", "Transitions", "%d slide transition(s) given their Impress length/auto-advance time "
                "back" % n_trans)


# --------------------------------------------------------------------------- #
#  Checks
# --------------------------------------------------------------------------- #
def _pptx_para_values(p_el):
    """(marL, marR, indent, spcBef_emu, spcAft_emu) of an a:p; None for percentage spacing."""
    ppr = p_el.find(q("a", "pPr"))
    vals = [0.0, 0.0, 0.0, 0.0, 0.0]
    if ppr is None:
        return vals
    for i, k in enumerate(("marL", "marR", "indent")):
        vals[i] = float(ppr.get(k, "0"))
    for i, k in ((3, "spcBef"), (4, "spcAft")):
        e = ppr.find(q("a", k))
        if e is not None:
            pts = e.find(q("a", "spcPts"))
            if pts is None:
                return None
            vals[i] = float(pts.get("val", "0")) * 127.0
    return vals


# --------------------------------------------------------------------------- #
#  Lists: bullet / number of each paragraph (CHECK 1)
# --------------------------------------------------------------------------- #
# Glyphs that look the same for a reader, so that LibreOffice's mapping of OpenSymbol bullets to the
# Symbol / Wingdings fonts PowerPoint has is not reported as a change.
_BULLET_LOOK = {}
for _cls, _chars in (("dot", "•∙·"), ("circle", "●⚫⬤"), ("ring", "○◦⚪"),
                     ("square", "■◼⬛"), ("small square", "▪◾"),
                     ("box", "□◻☐❏❑"), ("dash", "–−-—‒"),
                     ("arrow", "➢➤►▶→➔➜"), ("tick", "✔✓"),
                     ("diamond", "❖◆♦"), ("star", "★☆✶")):
    for _c in _chars:
        _BULLET_LOOK[_c] = _cls
# what the private-use characters of the classic symbol fonts show
_SYMBOL_FONT_CHARS = {
    "symbol": {0xB7: "•", 0x2D: "−", 0xAE: "→", 0xA8: "♦", 0xB0: "°"},
    "wingdings": {0x6C: "●", 0x6E: "■", 0xA7: "▪", 0xD8: "➢", 0x76: "❖",
                  0xFC: "✔", 0x71: "❑", 0xA8: "◻", 0x9F: "•", 0x77: "♦",
                  0xE0: "→", 0xE8: "➔", 0xAB: "★", 0x6F: "□", 0xA1: "○"},
}
_NUM_FORMATS = {"1": "arabic", "a": "alphaLc", "A": "alphaUc", "i": "romanLc", "I": "romanUc"}
_NUM_PUNCT = {("", "."): "Period", ("", ")"): "ParenR", ("(", ")"): "ParenBoth", ("", ""): "Plain"}


def _num_label(t):
    """'1.', 'a)', '(i)' ... for a PowerPoint numbering type such as 'arabicPeriod'."""
    for base, first in (("arabic", "1"), ("alphaLc", "a"), ("alphaUc", "A"), ("romanLc", "i"), ("romanUc", "I")):
        if (t or "").startswith(base):
            rest = t[len(base):]
            return {"Period": first + ".", "ParenR": first + ")", "ParenBoth": "(" + first + ")",
                    "Plain": first}.get(rest, t)
    return t or "?"


def _bullet_look(ch, font=None):
    """A comparable name for what a bullet character shows, or None if unknown."""
    if not ch:
        return None
    c = ch[0]
    o = ord(c)
    f = (font or "").lower()
    if 0xF000 <= o <= 0xF0FF or f in ("symbol", "wingdings"):
        table = _SYMBOL_FONT_CHARS.get("wingdings" if f.startswith("wingdings") else f, {})
        c = table.get(o & 0xFF, c if o < 0xF000 else None)
        if c is None:
            return None
    return _BULLET_LOOK.get(c, c)


def odp_para_bullet(doc: OdpDoc, shape_el, p_el, parent):
    """What Impress shows in front of one paragraph: None (nothing), a dict
    {'kind': 'char'|'num'|'image', 'char', 'num', 'size' (% or None), 'color' (hex or None)},
    or 'unknown'."""
    e, item, lists = parent.get(p_el), None, []
    while e is not None and e is not shape_el:
        if e.tag == q("text", "list-header") and item is None:
            return None
        if e.tag == q("text", "list-item") and item is None:
            item = e
        if e.tag == q("text", "list"):
            lists.append(e)
        e = parent.get(e)
    if item is None or not lists:
        return None
    level = len(lists)
    names = [ga(item, "text", "style-override")] + [ga(lst, "text", "style-name") for lst in lists]
    lstyle = None
    for name in names:
        if name:
            for root in (doc.content, doc.styles):
                if root is None:
                    continue
                for ls in root.iter(q("text", "list-style")):
                    if ga(ls, "style", "name") == name:
                        lstyle = ls
                        break
                if lstyle is not None:
                    break
        if lstyle is not None:
            break
    if lstyle is None:                       # placeholder text: the outline style's own list style
        name, seen = ga(shape_el, "presentation", "style-name"), set()
        while name and name not in seen and lstyle is None:
            seen.add(name)
            st = doc.st.get(("presentation", name))
            if st is None:
                break
            lstyle = st.find(".//" + q("text", "list-style"))
            name = ga(st, "style", "parent-style-name")
    if lstyle is None:
        return "unknown"
    lvl = None
    for c in lstyle:
        if ga(c, "text", "level") == str(level):
            lvl = c
            break
    if lvl is None:
        return "unknown"
    tp = lvl.find(q("style", "text-properties"))
    size = color = None
    if tp is not None:
        fs = ga(tp, "fo", "font-size") or ""
        if fs.endswith("%"):
            try:
                size = float(fs[:-1])
            except ValueError:
                size = None
        if ga(tp, "style", "use-window-font-color") != "true":
            color = (ga(tp, "fo", "color") or "").lstrip("#").upper() or None
    kind = local(lvl.tag)
    if kind == "list-level-style-bullet":
        ch = ga(lvl, "text", "bullet-char") or ""
        if not ch.strip():
            return None
        return {"kind": "char", "char": ch, "num": None, "size": size, "color": color,
                "font": _odp_font_family(doc, tp)}
    if kind == "list-level-style-number":
        fmt = ga(lvl, "style", "num-format")
        if not fmt:
            return None
        punct = _NUM_PUNCT.get((ga(lvl, "style", "num-prefix") or "", ga(lvl, "style", "num-suffix") or ""))
        base = _NUM_FORMATS.get(fmt)
        return {"kind": "num", "char": None, "num": (base + punct) if base and punct else "other",
                "size": size, "color": color}
    if kind == "list-level-style-image":
        return {"kind": "image", "char": None, "num": None, "size": None, "color": None}
    return "unknown"


def _odp_font_family(doc: OdpDoc, tp):
    """The font family a <style:text-properties> names (fo:font-family, or style:font-name looked up
    in the font declarations), or None."""
    if tp is None:
        return None
    fam = ga(tp, "fo", "font-family")
    if not fam:
        name = ga(tp, "style", "font-name")
        if not name:
            return None
        fam = name
        for root in (doc.content, doc.styles):
            if root is None:
                continue
            for ff in root.iter(q("style", "font-face")):
                if ga(ff, "style", "name") == name:
                    fam = ga(ff, "svg", "font-family") or name
                    break
    return fam.strip("'\" ") or None


# LibreOffice's PPTX export swaps Impress's own bullet font (OpenSymbol, called StarSymbol in old files)
# for look-alike characters of Wingdings / Symbol, whose shapes and sizes differ from what Impress draws.
OWN_BULLET_FONTS = ("opensymbol", "starsymbol")
MS_BULLET_FONTS = ("symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings")


def _opensymbol_embeddable(loc: FontLocator) -> bool:
    """True when fix_fonts will be able to embed OpenSymbol (installed here, licence allows it)."""
    try:
        if not loc.have_fc or not loc.installed("OpenSymbol"):
            return False
        slots, _problems = loc.files_for("OpenSymbol")
        ff = slots.get("regular")
        if ff is None or not ff.embeddable()[0] or len(ff.data) > 30 * 1024 * 1024:
            return False
        if ff.cff:
            import importlib.util
            return importlib.util.find_spec("fontTools") is not None
        return True
    except Exception:
        return False


def fix_bullet_fonts(pkg: Package, doc: OdpDoc, pairs_by_slide, rep: Report, embed: bool = True,
                     loc: FontLocator | None = None):
    """Give bullets back the character and font Impress draws them with (OpenSymbol), where LibreOffice
    replaced them by a Wingdings / Symbol stand-in.  The font is then embedded by fix_fonts, so
    PowerPoint draws the very same glyph; finish_bullet_fonts puts the stand-ins back if that did
    not happen (Windows has no OpenSymbol: its bullets would show as empty boxes).  Each stand-in is
    only changed back when every paragraph that uses it shows the same OpenSymbol character in
    Impress.  Master and layout list styles are included on purpose: that is where Impress's default
    bullets live."""
    if not embed or loc is None or not _opensymbol_embeddable(loc):
        return
    lists = PptxListStyles(pkg)
    seen, clash = {}, set()
    for pairs in pairs_by_slide:
        for o, p in pairs:
            if p["tag"] != "sp" or o["kind"] not in ("text", "shape") or p.get("math"):
                continue
            el = o["el"].find(q("draw", "text-box")) if o["kind"] == "text" else o["el"]
            tb = p["el"].find(q("p", "txBody"))
            if el is None or tb is None:
                continue
            oparas, pparas = odf_paragraphs(el), tb.findall(q("a", "p"))
            if len(oparas) != len(pparas):
                continue
            parent = {c: e for e in el.iter() for c in e}
            for (pe, _lv), pp in zip(oparas, pparas):
                if not norm_text(odf_para_text(pe)):
                    continue
                ob = odp_para_bullet(doc, o["el"], pe, parent)
                if not isinstance(ob, dict) or ob["kind"] != "char":
                    continue
                pb = lists.bullet(p["part"], p["el"], pp)
                if not pb or pb.get("kind") != "char" or not pb.get("char"):
                    continue
                key = ((pb.get("font") or "").lower(), pb["char"])
                if key[0] not in MS_BULLET_FONTS:
                    continue
                if (ob.get("font") or "").lower() not in OWN_BULLET_FONTS:
                    clash.add(key)            # the author chose this stand-in font: leave it
                    continue
                if seen.setdefault(key, ob["char"]) != ob["char"]:
                    clash.add(key)
    swap = {k: v for k, v in seen.items() if k not in clash}
    if not swap:
        return
    pat = re.compile(r'<a:buFont\b[^>]*?\btypeface="([^"]*)"[^>]*/>(\s*)<a:buChar char="([^"]*)"\s*/>')
    undo = {}                                # part -> original snippets, in document order

    def sub(m, name):
        ch = swap.get((m.group(1).lower(), html.unescape(m.group(3))))
        if ch is None:
            return m.group(0)
        undo.setdefault(name, []).append(m.group(0))
        return '<a:buFont typeface="OpenSymbol"/>%s<a:buChar char="%s"/>' % (
            m.group(2), xml_escape(ch, {'"': "&quot;"}))
    for name in list(pkg.order):
        if not (name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/"))
                and name.endswith(".xml")):
            continue
        xml = pkg.text(name)
        if "<a:buFont" not in xml or 'typeface="OpenSymbol"' in xml:
            continue                         # (OpenSymbol already there: undoing could not tell them apart)
        new = pat.sub(lambda m: sub(m, name), xml)
        if new != xml:
            pkg.set_text(name, new)
    if undo:
        pkg.bullet_undo = undo
        pkg.bullet_chars = " ".join(sorted(set(swap.values())))


_OWN_BULLET_RE = re.compile(r'<a:buFont typeface="OpenSymbol"/>\s*<a:buChar char="[^"]*"/>')


def finish_bullet_fonts(pkg: Package, rep: Report):
    """After fix_fonts: keep Impress's bullet symbols only if OpenSymbol really was embedded;
    otherwise put LibreOffice's Wingdings/Symbol stand-ins back."""
    undo = getattr(pkg, "bullet_undo", None)
    if not undo:
        return
    pkg.bullet_undo = None
    n = sum(len(v) for v in undo.values())
    pres = pkg.text("ppt/presentation.xml") if "ppt/presentation.xml" in pkg.parts else ""
    if re.search(r'<p:embeddedFont>\s*<p:font typeface="OpenSymbol"', pres):
        rep.add("ok", "Bullets", "%d bullet setting(s) use Impress's own bullet symbols again (%s from the "
                "OpenSymbol font, which is embedded) instead of the Wingdings/Symbol look-alikes LibreOffice "
                "puts in, so the bullets have exactly the shape and size Impress gives them"
                % (n, getattr(pkg, "bullet_chars", "")))
        return
    for name, originals in undo.items():
        if name not in pkg.parts:
            continue
        left = list(originals)
        xml = pkg.text(name)
        new = _OWN_BULLET_RE.sub(lambda m: left.pop(0) if left else m.group(0), xml)
        if new != xml:
            pkg.set_text(name, new)
    rep.add("info", "Bullets", "bullets keep LibreOffice's Wingdings/Symbol look-alikes: Impress's own bullet "
            "font (OpenSymbol) could not be embedded, and Windows does not have it", quiet=True)


_BU_KIND = {"buNone": None, "buChar": "char", "buAutoNum": "num", "buBlip": "image"}


def _bu_props(ppr):
    """Bullet properties set directly in one <a:pPr> / <a:lvlNpPr> element."""
    d = {}
    if ppr is None:
        return d
    for c in ppr:
        t = local(c.tag)
        if t in _BU_KIND:
            d["kind"] = _BU_KIND[t]
            d["char"] = c.get("char")
            d["num"] = c.get("type")
        elif t == "buSzPct":
            v = (c.get("val") or "").rstrip("%")
            try:
                d["size"] = float(v) / (1 if (c.get("val") or "").endswith("%") else 1000.0)
            except ValueError:
                pass
        elif t in ("buSzTx", "buSzPts"):
            d["size"] = None
        elif t == "buClr":
            s = c.find(q("a", "srgbClr"))
            d["color"] = s.get("val", "").upper() if s is not None else "other"
        elif t == "buClrTx":
            d["color"] = None
        elif t == "buFont":
            d["font"] = c.get("typeface")
        elif t == "buFontTx":
            d["font"] = None
    return d


class PptxListStyles:
    """PowerPoint's inheritance of paragraph bullets: paragraph, shape, layout placeholder, master
    placeholder, master text styles, presentation defaults."""

    def __init__(self, pkg: Package):
        self.pkg = pkg
        self.roots = {}
        try:
            pres = ET.fromstring(pkg.parts["ppt/presentation.xml"])
            self.default = pres.find(q("p", "defaultTextStyle"))
        except Exception:
            self.default = None

    def _root(self, part):
        if part not in self.roots:
            try:
                self.roots[part] = ET.fromstring(self.pkg.parts[part])
            except Exception:
                self.roots[part] = None
        return self.roots[part]

    @staticmethod
    def _lvl(lst, level):
        return lst.find(q("a", "lvl%dpPr" % (level + 1))) if lst is not None else None

    @staticmethod
    def _ph_shape(root, ph):
        if root is None:
            return None
        typ, idx = ph.get("type", "obj"), ph.get("idx")
        title = typ in ("title", "ctrTitle")
        best = None
        for sp in root.iter(q("p", "sp")):
            p2 = sp.find(".//" + q("p", "ph"))
            if p2 is None:
                continue
            t2 = p2.get("type", "obj")
            if idx is not None and p2.get("idx") == idx and not title:
                return sp
            if t2 == typ or (title and t2 in ("title", "ctrTitle")) or \
                    (not title and typ in ("obj", "body", "subTitle") and t2 in ("obj", "body")):
                best = best if best is not None else sp
        return best

    def chain(self, slide_part, sp_el, level):
        """The <a:lvlNpPr> elements that give a paragraph of this shape its bullet, nearest first."""
        out = []
        tb = sp_el.find(q("p", "txBody"))
        out.append(self._lvl(tb.find(q("a", "lstStyle")) if tb is not None else None, level))
        ph = sp_el.find(".//" + q("p", "nvPr") + "/" + q("p", "ph"))
        lay = self.pkg.related(slide_part, "/slideLayout")
        mas = self.pkg.related(lay[0], "/slideMaster") if lay else []
        mroot = self._root(mas[0]) if mas else None
        if ph is not None:
            for part in (lay[:1] + mas[:1]):
                s = self._ph_shape(self._root(part), ph)
                tb2 = s.find(q("p", "txBody")) if s is not None else None
                out.append(self._lvl(tb2.find(q("a", "lstStyle")) if tb2 is not None else None, level))
            typ = ph.get("type", "obj")
            which = "titleStyle" if typ in ("title", "ctrTitle") else \
                "otherStyle" if typ in ("dt", "ftr", "sldNum", "hdr") else "bodyStyle"
        else:
            which = "otherStyle"
        txs = mroot.find(q("p", "txStyles")) if mroot is not None else None
        out.append(self._lvl(txs.find(q("p", which)) if txs is not None else None, level))
        if ph is None:
            out.append(self._lvl(self.default, level))
        return out

    def bullet(self, slide_part, sp_el, p_el):
        ppr = p_el.find(q("a", "pPr"))
        level = int(ppr.get("lvl", "0")) if ppr is not None and (ppr.get("lvl") or "0").isdigit() else 0
        d = {}
        for src in [ppr] + self.chain(slide_part, sp_el, level):
            for k, v in _bu_props(src).items():
                d.setdefault(k, v)
        if d.get("kind") is None:
            return None
        return d


def compare_bullets(doc: OdpDoc, o, p, lists: PptxListStyles):
    """(ok, total, problems) for the bullets / numbers of one text element."""
    if p["tag"] != "sp" or o["kind"] not in ("text", "shape") or p.get("math"):
        return 0, 0, []
    el = o["el"].find(q("draw", "text-box")) if o["kind"] == "text" else o["el"]
    tb = p["el"].find(q("p", "txBody"))
    if el is None or tb is None:
        return 0, 0, []
    oparas = odf_paragraphs(el)
    pparas = tb.findall(q("a", "p"))
    if len(oparas) != len(pparas) or not oparas:
        return 0, 0, []
    parent = {c: e for e in el.iter() for c in e}
    ok = n = 0
    probs = []
    name = o["name"] or p["name"]
    for k, ((pe, _lv), pp) in enumerate(zip(oparas, pparas)):
        if not norm_text(odf_para_text(pe)):
            continue                          # Impress shows no bullet on an empty paragraph
        ob = odp_para_bullet(doc, o["el"], pe, parent)
        if ob == "unknown":
            continue
        pb = lists.bullet(p["part"], p["el"], pp)
        n += 1
        what = []
        if ob is None and pb is not None:
            what.append("has a %s that Impress does not show" % ("number" if pb["kind"] == "num" else "bullet"))
        elif ob is not None and pb is None:
            what.append("lost its %s" % ("number" if ob["kind"] == "num" else "bullet"))
        elif ob is not None:
            if ob["kind"] != pb["kind"]:
                what.append("%s became %s" % (ob["kind"], pb["kind"]))
            elif ob["kind"] == "num" and ob["num"] != "other" and ob["num"] != pb.get("num"):
                what.append("numbering '%s' became '%s'" % (_num_label(ob["num"]), _num_label(pb.get("num"))))
            elif ob["kind"] == "char":
                a, b = _bullet_look(ob["char"]), _bullet_look(pb.get("char"), pb.get("font"))
                if a and b and a != b:
                    what.append("bullet '%s' became '%s'" % (a, b))
            if ob["size"] is not None and pb.get("size") is not None and abs(ob["size"] - pb["size"]) > 1.0:
                what.append("bullet size %d%% became %d%%" % (round(ob["size"]), round(pb["size"])))
            if ob["color"] and pb.get("color") and pb["color"] != "other" and ob["color"] != pb["color"]:
                what.append("bullet colour #%s became #%s" % (ob["color"], pb["color"]))
        if what:
            probs.append("paragraph %d of '%s': %s" % (k + 1, name, ", ".join(what)))
        else:
            ok += 1
    return ok, n, probs


def compare_paragraphs(doc: OdpDoc, o, p, corr=None):
    """Mismatch descriptions for spacing/indents of a text element ([] if all equal, None if
    the element cannot be compared).  corr: {paragraph index: pt} deliberate gap changes that
    keep the baselines where Impress has them."""
    corr = corr or {}
    if p["tag"] != "sp" or o["kind"] not in ("text", "shape") or p.get("math") or o["placeholder"]:
        return None
    el = o["el"].find(q("draw", "text-box")) if o["kind"] == "text" else o["el"]
    tb = p["el"].find(q("p", "txBody"))
    if el is None or tb is None:
        return None
    oparas = odf_paragraphs(el)
    pparas = tb.findall(q("a", "p"))
    if len(oparas) != len(pparas) or not oparas:
        return None
    bad = []
    prev = None
    tol = 1800.0
    for k, ((pe, level), pp) in enumerate(zip(oparas, pparas)):
        ov = odf_para_props(doc, o["el"], pe, level)
        pv = _pptx_para_values(pp)
        if pv is None or None in ov.values():
            prev = None
            continue
        if level == 0:
            for name, a, b in (("left indent", ov["margin-left"], pv[0]),
                               ("right indent", ov["margin-right"], pv[1]),
                               ("first-line indent", ov["text-indent"], pv[2])):
                if abs(a - b) > tol:
                    bad.append("paragraph %d %s %s vs %s" % (k + 1, name, mm(a), mm(b)))
        if prev is not None:
            g_odp = max(prev[0], ov["margin-top"]) + corr.get(k, 0.0) * 12700.0
            g_ppt = prev[1] + pv[3]
            if abs(g_odp - g_ppt) > tol:
                bad.append("gap before paragraph %d %s vs %s" % (k + 1, mm(g_odp), mm(g_ppt)))
        prev = (ov["margin-bottom"], pv[4])
    return bad


PHYSICS_NOTE = ("LibreOffice's 'physics' animations have no PowerPoint equivalent - give the object another "
                "effect (for example a motion path) in Impress if it must move in PowerPoint")


def compare_slide_timing(doc, oslide, pslide, pairs, pkg, si):
    """Effect-by-effect and transition comparison of one slide -> (ok, total, tr_ok, tr_total, problems)."""
    probs = []
    proot = ET.fromstring(pkg.parts[pslide["part"]])
    fxp, miss, extra, names, ofx, _pfx = timing_pairs(oslide, pslide, pairs, proot)
    ok = 0
    for a, b in fxp:
        d = compare_effects(a, b)
        if d and "physics" in a["kinds"]:
            probs.append("slide %d: animation %s lost its movement - %s" % (si + 1, _fx_label(a, names), PHYSICS_NOTE))
        elif d:
            probs.append("slide %d: animation %s differs: %s" % (si + 1, _fx_label(a, names), "; ".join(d)))
        else:
            ok += 1
    for a in miss:
        why = " - " + PHYSICS_NOTE if (a["preset"] or "").startswith("libo-physics") else ""
        probs.append("slide %d: animation %s is missing in the PPTX%s" % (si + 1, _fx_label(a, names), why))
    for b in extra:
        probs.append("slide %d: the PPTX has an extra %s animation that Impress does not have" %
                     (si + 1, ANIM_CLASS_WORD.get(b["cls"], b["cls"] or "custom")))
    ot = odp_transition(doc, oslide["page"], odp_timing(oslide["page"])[1])
    pt = pptx_transition(proot)
    t_tot = t_ok = 0
    if ot:
        t_tot = 1
        if ot["kind"] and (pt is None or pt["kind"] is None):
            probs.append("slide %d: the slide transition (%s) has no PowerPoint equivalent and was left out" %
                         (si + 1, ot["kind"]))
        elif pt is None:
            probs.append("slide %d: automatic advance after %s is missing" % (si + 1, _sec(ot["auto_ms"])))
        else:
            d = []
            if ot["kind"] and ot["ms"] is not None and abs(ot["ms"] - pt["ms"]) > 1:
                d.append("lasts %s instead of %s" % (_sec(pt["ms"]), _sec(ot["ms"])))
            if ot["auto_ms"] != pt["auto_ms"]:
                d.append("advances %s instead of %s" % (
                    "after " + _sec(pt["auto_ms"]) if pt["auto_ms"] is not None else "on click",
                    "after " + _sec(ot["auto_ms"]) if ot["auto_ms"] is not None else "on click"))
            if ot["sound"] is not None and not pt["sound"]:
                d.append("its sound (%s) is missing" % urllib.parse.unquote(os.path.basename(ot["sound"])))
            if d:
                probs.append("slide %d: slide transition %s" % (si + 1, "; ".join(d)))
            else:
                t_ok = 1
    elif pt is not None and pt["kind"]:
        probs.append("slide %d: the PPTX has a slide transition that Impress does not have" % (si + 1))
    return ok, len(ofx), t_ok, t_tot, probs


def compare_links(doc: OdpDoc, pkg: Package, pairs_by_slide):
    """(found, expected, problems) for the hyperlinks on text: same target, in the same text block."""
    ok = n = 0
    probs = []
    cache = {}
    for si, pairs in enumerate(pairs_by_slide):
        for o, p in pairs:
            if p["tag"] not in ("sp", "graphicFrame") or o["kind"] in ("group", "image", "media", "chart", "math"):
                continue
            want = [_link_key(h) for h, _ in odp_text_links(doc, o["el"])]
            if not want:
                continue
            if p["part"] not in cache:
                cache[p["part"]] = pkg.text(p["part"])
            xml = cache[p["part"]]
            span = shape_span(xml, p["id"], p["tag"])
            have = [k for _, k in pptx_text_links(pkg, p["part"], xml[span[0]:span[1]])] if span else []
            left = list(have)
            hit = 0
            for k in want:
                if k in left:
                    left.remove(k)
                    hit += 1
            n += len(want)
            ok += hit
            if hit < len(want):
                probs.append("slide %d: %d of %d hyperlink(s) in '%s' are missing or point elsewhere" %
                             (si + 1, len(want) - hit, len(want), o["name"] or p["name"]))
    return ok, n, probs


def fix_slide_size(pkg: Package, doc: OdpDoc, rep: Report):
    """LibreOffice writes the slide size with a small rounding error (28 cm becomes 28.0017 cm), which
    makes PowerPoint's slide a little larger than Impress's: the exact size from the ODP is written."""
    ss = doc.slide_size()
    if not ss or None in ss:
        return
    s = pkg.text("ppt/presentation.xml")
    m = re.search(r"<p:sldSz\b[^>]*/>", s)
    if not m:
        return
    cx, cy = re.search(r'\scx="(\d+)"', m.group(0)), re.search(r'\scy="(\d+)"', m.group(0))
    if not cx or not cy:
        return
    w, h = int(round(ss[0])), int(round(ss[1]))
    if (int(cx.group(1)), int(cy.group(1))) == (w, h):
        return
    if abs(int(cx.group(1)) - w) > 36000 or abs(int(cy.group(1)) - h) > 36000:
        return                                    # more than rounding (1 mm): leave it to CHECK 1
    tag = _set_attr(_set_attr(m.group(0), "cx", str(w)), "cy", str(h))
    pkg.set_text("ppt/presentation.xml", s[:m.start()] + tag + s[m.end():])
    off = max(int(cx.group(1)) - w, int(cy.group(1)) - h, key=abs) / 36000.0
    rep.add("ok", "Slide size", "slide size set to exactly %.2f x %.2f cm as in Impress (LibreOffice writes it "
            "%.4f mm too %s)" % (w / 360000.0, h / 360000.0, abs(off), "large" if off > 0 else "small"), quiet=True)


def check_content(doc: OdpDoc, oslides, pkg: Package, pslides, pairs_by_slide, rep: Report, para_sizes=None):
    """para_sizes: {slide part: paragraph text sizes as Impress draws them} (odp_layout_boxes), to check
    the text size of 'shrink text on overflow' boxes."""
    problems, notes_w = [], []
    if len(oslides) != len(pslides):
        rep.add("fail", "CHECK 1", "slide count differs: ODP %d, PPTX %d" % (len(oslides), len(pslides)))
        return False
    ss = doc.slide_size()
    root = ET.fromstring(pkg.parts["ppt/presentation.xml"])
    sz = root.find(q("p", "sldSz"))
    if ss and sz is not None and None not in ss:
        if abs(ss[0] - float(sz.get("cx"))) > GEOM_TOLERANCE_EMU or abs(ss[1] - float(sz.get("cy"))) > GEOM_TOLERANCE_EMU:
            problems.append("slide size differs (ODP %s x %s, PPTX %s x %s)" %
                            (mm(ss[0]), mm(ss[1]), mm(float(sz.get("cx"))), mm(float(sz.get("cy")))))
    n_text = n_text_ok = n_cells = n_cells_ok = 0
    n_img = n_img_p = n_tab = n_chart = n_math = 0
    n_vals = n_vals_ok = 0
    n_fx = n_fx_p = n_tr = n_tr_ok = 0
    n_notes = n_notes_ok = 0
    n_pfmt = n_pfmt_ok = 0
    n_img_exact = n_gif = n_gif_ok = 0
    n_bu = n_bu_ok = 0
    n_af = n_af_ok = 0
    unchecked = []                   # comparisons that could not run (an unusual file): said, not hidden
    lists = PptxListStyles(pkg)
    reencoded = 0
    for si, (os_, ps, pairs) in enumerate(zip(oslides, pslides, pairs_by_slide)):
        paired_o = {id(o) for o, _ in pairs}
        for o in os_["elems"]:
            if id(o) not in paired_o and o["kind"] not in ("group",):
                if o["placeholder"]:
                    continue
                problems.append("slide %d: element '%s' (%s) has no counterpart in the PPTX" %
                                (si + 1, o["name"] or "unnamed", o["kind"]))
        for o, p in pairs:
            k = o["kind"]
            try:
                b_ok, b_n, b_probs = compare_bullets(doc, o, p, lists)
            except Exception as ex:
                b_ok = b_n = 0
                b_probs = []
                unchecked.append("the bullets of slide %d %s (%s)" % (si + 1, elem_label(o, p), first_line(ex)))
            got = None
            if p["tag"] == "sp" and para_sizes and para_sizes.get(p["part"]):
                try:
                    xml_ = pkg.text(p["part"])
                    span_ = shape_span(xml_, p["id"], "sp")
                    got = _autofit_rows(xml_[span_[0]:span_[1]], para_sizes[p["part"]]) if span_ else None
                except Exception as ex:
                    unchecked.append("the text size of slide %d %s (%s)" % (si + 1, elem_label(o, p), first_line(ex)))
                if got:
                    fs_, _red, rows_, weights_ = got
                    n_main = max(weights_.items(), key=lambda kv: (kv[1], kv[0]))[0]
                    off_ = max((abs(nom * fs_ - dr), nom * fs_, dr) for nom, dr, _c in rows_ if nom == n_main) \
                        if any(nom == n_main for nom, _d, _c in rows_) else None
                    if off_ is not None:
                        n_af += 1
                        if off_[0] > 0.05:
                            problems.append("slide %d: %s has 'Shrink text on overflow': PowerPoint will show its "
                                            "text at %.2f pt, Impress shows it at %.2f pt, so the text may take "
                                            "more or less room there - look at this box once in PowerPoint"
                                            % (si + 1, elem_label(o, p), off_[1], off_[2]))
                        else:
                            n_af_ok += 1
            n_bu += b_n
            n_bu_ok += b_ok
            problems += ["slide %d: %s" % (si + 1, x) for x in b_probs]
            pb = compare_paragraphs(doc, o, p, getattr(pkg, "gap_corr", {}).get((p["part"], p["id"])))
            if pb is not None:
                n_pfmt += 1
                if pb:
                    problems.append("slide %d: '%s' paragraph formatting differs: %s" %
                                    (si + 1, o["name"] or p["name"], "; ".join(pb[:3])))
                else:
                    n_pfmt_ok += 1
            if k in ("text", "shape", "line", "connector", "frame") and norm_text(o["text"]):
                n_text += 1
                if norm_text(o["text"]) == norm_text(p["text"]):
                    n_text_ok += 1
                else:
                    problems.append("slide %d: text of '%s' differs\n  ODP : %s\n  PPTX: %s" %
                                    (si + 1, o["name"] or p["name"], norm_text(o["text"])[:90],
                                     norm_text(p["text"])[:90]))
            elif k == "table":
                n_tab += 1
                tbl_p = p["el"].find(".//" + q("a", "tbl"))
                og = odp_table_grid(o["table"])
                pg = pptx_table_grid(tbl_p) if tbl_p is not None else {}
                ov, pvis = visible_cells(og), visible_cells(pg)
                filled = [pos for pos, t in ov.items() if t]
                n_cells += len(filled)
                n_cells_ok += sum(1 for pos in filled if pvis.get(pos) == ov[pos])
                diffs = [pos for pos in sorted(set(ov) | set(pvis)) if ov.get(pos, "") != pvis.get(pos, "")]
                hidden = [pos for pos, c in pg.items() if c["covered"] and c["text"]]
                if diffs:
                    r_, c_ = diffs[0]
                    problems.append("slide %d: table '%s' differs in %d cell(s); first at row %d, column %d:\n"
                                    "  ODP : %s\n  PPTX: %s" % (si + 1, o["name"] or p["name"], len(diffs),
                                                              r_ + 1, c_ + 1, ov.get((r_, c_), "")[:80],
                                                              pvis.get((r_, c_), "")[:80]))
                elif hidden:
                    problems.append("slide %d: table '%s' has text hidden under %d merged cell(s) in PowerPoint" %
                                    (si + 1, o["name"] or p["name"], len(hidden)))
                spans_o = {pos: (c["rs"], c["cs"]) for pos, c in og.items() if not c["covered"]}
                spans_p = {pos: (c["rs"], c["cs"]) for pos, c in pg.items() if not c["covered"]}
                if not diffs and spans_o != spans_p:
                    problems.append("slide %d: table '%s' merged-cell layout differs" % (si + 1, o["name"] or p["name"]))
            elif k == "image":
                n_img += 1
                if p["cls"] == "pic":
                    n_img_p += 1
                data = odp_picture_bytes(doc, o)
                href = o.get("href", "") or ""
                if data is None and href and not doc.read(href[2:] if href.startswith("./") else href):
                    problems.append("slide %d: picture '%s' is only linked to a file that does not exist (%s) - "
                                    "it is empty in Impress too; put the file back (or insert the picture "
                                    "again) and reconvert" % (si + 1, o["name"] or p["name"],
                                                              urllib.parse.unquote(href)))
                if data is not None and p["cls"] == "pic":
                    kind = _sniff_ext(data)
                    blip = p["el"].find(".//" + q("a", "blip"))
                    rels = {rid: pkg.resolve(p["part"], t) for rid, _, t, _ in pkg.rels(p["part"])}
                    media = rels.get(blip.get(q("r", "embed"))) if blip is not None else None
                    cur = pkg.parts.get(media) if media else None
                    if kind == "svg":
                        svgb = p["el"].find(".//{%s}svgBlip" % SVG_NS)
                        sv = pkg.parts.get(rels.get(svgb.get(q("r", "embed")))) if svgb is not None else None
                        if sv == data:
                            n_img_exact += 1
                        else:
                            reencoded += 1
                    elif cur == data:
                        n_img_exact += 1
                    else:
                        reencoded += 1
                    if kind == "gif":
                        fo_ = gif_frames(data)
                        if fo_ > 1:
                            n_gif += 1
                            if cur is not None and gif_frames(cur) == fo_:
                                n_gif_ok += 1
                            else:
                                problems.append("slide %d: animated GIF '%s' lost its animation (%d frames in ODP)" %
                                                (si + 1, o["name"] or p["name"], fo_))
            elif k == "math":
                n_math += 1
                if not p.get("math"):
                    problems.append("slide %d: equation '%s' was not exported as an editable equation" %
                                    (si + 1, o["name"] or p["name"]))
            elif k == "chart":
                n_chart += 1
                ov = odp_chart_values(doc, o.get("obj", ""))
                pv = None
                rid = p.get("chart_rid")
                if rid:
                    targets = {r: pkg.resolve(p["part"], t) for r, _, t, _ in pkg.rels(p["part"])}
                    cp = targets.get(rid)
                    if cp in pkg.parts:
                        croot = ET.fromstring(pkg.parts[cp])
                        pv = []
                        for nc in croot.iter(q("c", "numCache")):
                            for v in nc.iter(q("c", "v")):
                                try:
                                    pv.append(float(v.text))
                                except (TypeError, ValueError):
                                    pass
                if ov is not None and pv is not None:
                    ok = sorted(round(x, 9) for x in ov) == sorted(round(x, 9) for x in pv)
                    if not ok:  # local table can hold unused cells; plotted values must all exist
                        remaining = [round(x, 9) for x in ov]
                        ok = True
                        for x in pv:
                            if round(x, 9) in remaining:
                                remaining.remove(round(x, 9))
                            else:
                                ok = False
                                break
                    n_vals += len(pv)
                    if ok:
                        n_vals_ok += len(pv)
                    else:
                        problems.append("slide %d: chart '%s' values differ from the ODP" %
                                        (si + 1, o["name"] or p["name"]))
        if norm_text(os_["notes"]):
            n_notes += 1
            if norm_text(os_["notes"]) == norm_text(ps["notes"]):
                n_notes_ok += 1
            else:
                problems.append("slide %d: speaker notes differ" % (si + 1))
        a_ok, a_tot, t_ok, t_tot, a_probs = compare_slide_timing(doc, os_, ps, pairs, pkg, si)
        n_fx += a_tot
        n_fx_p += a_ok
        n_tr += t_tot
        n_tr_ok += t_ok
        problems += a_probs
        if os_["hidden"] != ps["hidden"]:
            problems.append("slide %d: hidden/visible state differs" % (si + 1))
    parts = ["%d/%d slides" % (len(pslides), len(oslides)),
             "%d/%d text blocks" % (n_text_ok, n_text)]
    if n_pfmt:
        parts.append("%d/%d paragraph spacing+indent sets" % (n_pfmt_ok, n_pfmt))
    if n_bu:
        parts.append("%d/%d bullet/number settings" % (n_bu_ok, n_bu))
    if n_img:
        parts.append("%d/%d pictures (%d byte-identical)" % (n_img_p, n_img, n_img_exact))
    if n_gif:
        parts.append("%d/%d animated GIFs with all frames" % (n_gif_ok, n_gif))
    if n_tab:
        parts.append("%d table(s), %d/%d cells" % (n_tab, n_cells_ok, n_cells))
    if n_chart:
        parts.append("%d chart(s), %d/%d data points" % (n_chart, n_vals_ok, n_vals))
    if n_math:
        parts.append("%d equation(s)" % n_math)
    if n_notes:
        parts.append("%d/%d speaker notes" % (n_notes_ok, n_notes))
    if n_fx:
        parts.append("%d/%d animation effects identical" % (n_fx_p, n_fx))
    if n_af:
        parts.append("%d/%d text sizes in 'Shrink text on overflow' boxes" % (n_af_ok, n_af))
    try:
        f_ok, f_n, f_probs = compare_footers(doc, oslides, pkg)
    except Exception as ex:
        f_ok = f_n = 0
        f_probs = []
        unchecked.append("the footer fields (%s)" % first_line(ex))
    if f_n:
        parts.append("%d/%d footer fields" % (f_ok, f_n))
        problems.extend(f_probs)
    try:
        l_ok, l_n, l_probs = compare_links(doc, pkg, pairs_by_slide)
    except Exception as ex:
        l_ok = l_n = 0
        l_probs = []
        unchecked.append("the hyperlinks (%s)" % first_line(ex))
    if l_n:
        parts.append("%d/%d hyperlinks" % (l_ok, l_n))
        problems.extend(l_probs)
    if n_tr:
        parts.append("%d/%d slide transitions" % (n_tr_ok, n_tr))
    if unchecked:
        notes_w.append("could not be compared, so they are not counted above - look at them in PowerPoint: "
                       + "; ".join(unchecked[:5]) + (" and %d more" % (len(unchecked) - 5) if len(unchecked) > 5 else ""))
    level = "ok" if not problems else "fail"
    if level == "ok" and unchecked:
        level = "warn"
    rep.add(level, "CHECK 1", "content  " + ", ".join(parts))
    for pr in problems:
        rep.add("fail", "CHECK 1", pr)
    for w in notes_w:
        rep.add("warn", "CHECK 1", w)
    if reencoded:
        rep.add("info", "CHECK 1", "%d picture(s) are not byte-identical to the ODP (LibreOffice changed "
                "their size or format; the picture is still present)" % reencoded)
    return not problems


def check_geometry(pairs_by_slide, rep: Report, lifted=None, exact_arrows=None, drawn=None):
    """Every element against the ODP: where the four corners of its own box land on the slide (so
    position, size, turn and mirror are measured together, whichever mix of turn and mirror each file
    uses for the same placement), for a line its two ends, and for a polygon, polyline or curve every
    point of its drawing (LibreOffice writes their turn into the points).  exact_arrows: {(part, id):
    (x, y, w, h)} of lines that are now drawn exactly as Impress draws them, heads included
    (fix_arrowheads): every point of such a drawing is measured against the points Impress draws (the
    box it had only where Impress's drawing cannot be read).  drawn: {id(ODP element): how Impress draws it}
    (odp_drawn_items): a polygon, polyline or curve is measured against the points Impress draws -
    its stored size can be one 0.01 mm step smaller than what Impress makes of it."""
    lifted = lifted or {}
    exact_arrows = exact_arrows or {}
    drawn = drawn or {}
    n = n_ok = 0
    worst = 0.0
    bad = []
    skipped = 0
    tol = GEOM_TOLERANCE_EMU + 0.5                 # + half an EMU: values are written as whole EMU
    for si, pairs in enumerate(pairs_by_slide):
        for o, p in pairs:
            if o["kind"] in ("group", "connector", "3d"):
                continue
            og, pg = o["geom"], p["geom"]
            if not og or not pg or p.get("turned_group"):
                skipped += 1
                continue
            exact = (p["part"], p["id"]) in exact_arrows
            if exact:
                pg = tuple(exact_arrows[(p["part"], p["id"])]) + (pg[4],)
            lift = lifted.get((p["part"], p["id"]), 0)
            if lift:      # borderless box intentionally started higher; its text stays in place
                og = (og[0], og[1] - lift, og[2], og[3] + lift, og[4])
            n += 1
            how = ""
            dr = abs(((og[4] - pg[4]) + 180) % 360 - 180)
            mh, mv, order = o.get("mirror") or (False, False, "local")
            fh, fv = p.get("flip", (False, False))
            if o["kind"] == "table":                 # rows size themselves
                d = max(abs(og[0] - pg[0]), abs(og[1] - pg[1]), abs(og[2] - pg[2]))
                d = d if dr <= 0.05 else max(d, tol + 1)
            elif o["kind"] == "math":                # LibreOffice sizes formulas itself
                d = max(abs(og[0] - pg[0]), abs(og[1] - pg[1]))
                d = d if dr <= 0.05 else max(d, tol + 1)
            elif exact:
                # drawn from Impress's own drawing: every point of it against the points Impress draws
                # (the box it had is only a stand-in: LibreOffice 6.4 gives a curve the box of its
                # control points, which reaches beyond the curve)
                item = drawn.get(id(o["el"]))
                pp = pptx_drawing_points(p)
                d = drawing_apart(item["paths"], pp) if item and item.get("paths") and pp else None
                if d is not None:
                    how = "its drawing is"
                else:
                    d = max(abs(og[i] - pg[i]) for i in range(4))
                dr = 0.0
            elif o["kind"] == "line":
                oc, pc = placed_corners(og), placed_corners(pg, fh, fv)
                ends_o, ends_p = (oc[0], oc[2]), (pc[0], pc[2])
                el = o["el"]
                ends = [length_emu(ga(el, "svg", k)) for k in ("x1", "y1", "x2", "y2")]
                if None not in ends:
                    ends_o = ((ends[0], ends[1]), (ends[2], ends[3]))

                def apart(e1, e2):
                    return max(max(abs(e1[k][0] - e2[k][0]), abs(e1[k][1] - e2[k][1])) for k in (0, 1))
                d = min(apart(ends_o, ends_p), apart(ends_o, ends_p[::-1]))   # a line has no direction
                dr = 0.0
                how = "an end of the line is"
            else:
                d = None
                pp = pptx_drawing_points(p) if local(o["el"].tag) in ("polygon", "polyline", "path") else None
                item = drawn.get(id(o["el"]))
                if pp and item and item.get("paths") and not o.get("arrowheads"):
                    d = drawing_apart(item["paths"], pp)
                    how = "its outline is drawn"
                if d is None and pp:
                    po = odp_drawing_points(o["el"])
                    if po:
                        d = points_apart(po, pp)
                        how = "its outline is drawn"
                if d is None:
                    oc = placed_corners(og, mh, mv, order)
                    pc = placed_corners(pg, fh, fv, "local")
                    d = max(max(abs(a[0] - b[0]), abs(a[1] - b[1])) for a, b in zip(oc, pc))
                    if d > tol:
                        # the same box, held the other way round?  (the corners as a set agree)
                        loose = max(min(max(abs(a[0] - b[0]), abs(a[1] - b[1])) for b in pc) for a in oc)
                        if loose <= tol:
                            how = "turned or mirrored differently (Impress: %s; PPTX: %s)" % (
                                _turn_words(og[4], mh, mv), _turn_words(pg[4], fh, fv))
                dr = 0.0                             # turn and mirror are part of the measure above
            worst = max(worst, d)
            if d <= tol and dr <= 0.05:
                n_ok += 1
            elif how.startswith("turned"):
                bad.append("slide %d %s: %s" % (si + 1, elem_label(o, p), how))
            elif how:
                bad.append("slide %d %s: %s up to %s away from where Impress has it" %
                           (si + 1, elem_label(o, p), how, mm(d)))
            else:
                bad.append("slide %d %s: off by %s%s" % (si + 1, elem_label(o, p), mm(d),
                                                       ", rotation off by %.2f deg" % dr if dr > 0.05 else ""))
    msg = "geometry %d/%d elements within %s of the ODP (largest deviation %s)" % (
        n_ok, n, mm(GEOM_TOLERANCE_EMU), mm(worst))
    rep.add("ok" if not bad else "fail", "CHECK 2", msg)
    for b in bad:
        rep.add("fail", "CHECK 2", b)
    if skipped:
        rep.add("info", "CHECK 2", "%d element(s) without comparable geometry (connectors, skewed shapes, "
                "objects in a turned or mirrored group) were checked visually only" % skipped, quiet=True)
    return not bad


def _turn_words(rot, mh, mv) -> str:
    w = "turned %.0f deg" % (rot % 360.0) if abs(((rot + 180) % 360) - 180) > 0.05 else "not turned"
    m = [x for x, on in (("left-right", mh), ("up-down", mv)) if on]
    return w + (", mirrored " + " and ".join(m) if m else "")


def _read_ppm(path):
    with open(path, "rb") as fh:
        data = fh.read()
    # P6 <w> <h> <max> <bytes>
    toks, pos, n = [], 0, len(data)
    while len(toks) < 4:
        while pos < n and data[pos:pos + 1].isspace():
            pos += 1
        if pos >= n:
            raise ValueError("truncated image file")
        if data[pos:pos + 1] == b"#":
            nl = data.find(b"\n", pos)
            if nl < 0:
                raise ValueError("truncated image file")
            pos = nl + 1
            continue
        start = pos
        while pos < n and not data[pos:pos + 1].isspace():
            pos += 1
        toks.append(data[start:pos])
    pos += 1
    if toks[0] != b"P6" or toks[3] != b"255":
        raise ValueError("unexpected image format")
    w, h = int(toks[1]), int(toks[2])
    px = data[pos:pos + w * h * 3]
    if len(px) != w * h * 3:
        raise ValueError("truncated image file")
    return w, h, px


def pdf_pages(pdf: str) -> int:
    """Number of pages of a PDF (pdfinfo, or a byte scan as fallback)."""
    if shutil.which("pdfinfo"):
        try:
            r = run(["pdfinfo", pdf], timeout=120)
            m = re.search(rb"^Pages:\s+(\d+)", r.stdout, re.M)
            if m:
                return int(m.group(1))
        except Exception:
            pass
    with open(pdf, "rb") as fh:
        return len(re.findall(rb"/Type\s*/Page(?![s\w])", fh.read()))


def render_pages(lo: LibreOffice, src: str, workdir: str, tag: str, pdf: str | None = None, dpi: int = VISUAL_DPI):
    """Rasterise every page; returns a list with a PPM path, or None for a page that failed."""
    out = os.path.join(workdir, "render_" + tag)
    os.makedirs(out, exist_ok=True)
    if not pdf:
        pdf = lo.convert(src, "pdf", out)
    n = pdf_pages(pdf)
    prefix = os.path.join(out, "p")

    def num(f):
        m = re.search(r"-(\d+)\.ppm$", f)
        return int(m.group(1)) if m else 0
    try:
        r = run(["pdftoppm", "-r", str(dpi), pdf, prefix], timeout=900)
        files = sorted(glob.glob(glob.escape(prefix) + "-*.ppm"), key=num)
        if r.returncode == 0 and len(files) == n:
            return files
    except Exception:
        pass
    # page by page, so one page that poppler cannot draw does not hide the others
    files = []
    for i in range(1, n + 1):
        pp = os.path.join(out, "single_%d" % i)
        try:
            run(["pdftoppm", "-r", str(dpi), "-f", str(i), "-l", str(i), "-singlefile", pdf, pp],
                timeout=300)
        except Exception:
            pass
        files.append(pp + ".ppm" if os.path.exists(pp + ".ppm") else None)
    return files


def _diff_pct(a, b, skip=()):
    """% of pixels that differ even when a shift of one pixel (about 0.5 mm) is allowed.
    skip: pixel rectangles (x0, y0, x1, y1) left out of the comparison."""
    wa, ha, da = a
    wb, hb, db = b
    if (wa, ha) != (wb, hb):
        return 100.0
    skip = [(max(0, x0), max(0, y0), min(wa, x1), min(ha, y1)) for x0, y0, x1, y1 in skip]
    skip = [r for r in skip if r[2] > r[0] and r[3] > r[1]]
    t = VISUAL_PIXEL_THRESHOLD
    try:
        import numpy as np  # optional speed-up
        x = np.frombuffer(da, dtype=np.uint8).reshape(ha, wa, 3).astype(np.int16)
        y = np.frombuffer(db, dtype=np.uint8).reshape(ha, wa, 3).astype(np.int16)

        def unmatched(p, r):
            rp = np.pad(r, ((1, 1), (1, 1), (0, 0)), mode="edge")
            ok = np.zeros((ha, wa), dtype=bool)
            for dy in (0, 1, 2):
                for dx in (0, 1, 2):
                    ok |= np.abs(p - rp[dy:dy + ha, dx:dx + wa]).max(axis=2) <= t
            return ~ok
        bad = unmatched(x, y) | unmatched(y, x)
        for x0, y0, x1, y1 in skip:
            bad[y0:y1, x0:x1] = False
        changed = int(bad.sum())
    except ImportError:
        g1 = bytearray(max(da[i:i + 3]) // 2 + min(da[i:i + 3]) // 2 for i in range(0, len(da), 3))
        g2 = bytearray(max(db[i:i + 3]) // 2 + min(db[i:i + 3]) // 2 for i in range(0, len(db), 3))
        for x0, y0, x1, y1 in skip:            # identical pixels never count as changed
            for yy in range(y0, y1):
                g1[yy * wa + x0:yy * wa + x1] = bytes(x1 - x0)
                g2[yy * wa + x0:yy * wa + x1] = bytes(x1 - x0)

        def unmatched(p, r):
            out = 0
            for yy in range(ha):
                row = yy * wa
                for xx in range(wa):
                    v = p[row + xx]
                    if abs(v - r[row + xx]) <= t:
                        continue
                    hit = False
                    for dy in (-1, 0, 1):
                        y2 = yy + dy
                        if 0 <= y2 < ha:
                            base = y2 * wa
                            for dx in (-1, 0, 1):
                                x2 = xx + dx
                                if 0 <= x2 < wa and abs(v - r[base + x2]) <= t:
                                    hit = True
                                    break
                        if hit:
                            break
                    if not hit:
                        out += 1
            return out
        changed = max(unmatched(g1, g2), unmatched(g2, g1))
    return 100.0 * changed / (wa * ha)


def _moved_tiles(ia, ib, skip=()):
    """Places where the two page images cannot be laid on top of each other: a pixel that has no
    pixel of nearly the same brightness (grey difference at most half of black-on-white) within one
    pixel in the other image, looked at both ways.  One pixel of play absorbs anti-aliasing and the
    0.01-0.02 mm rounding of LibreOffice's PPTX reader; anything drawn further away is caught.
    Returns [(x, y, dx, dy, n)] per VISUAL_FINE_TILE tile with at least VISUAL_FINE_MIN_PIXELS such
    pixels: (dx, dy) is the shift (pixels) that lines the tile up best, or None when no shift does
    (something drawn differently rather than moved).  skip: pixel rectangles (x0, y0, x1, y1) left
    out.  Needs numpy."""
    import numpy as np
    wa, ha, da = ia
    wb, hb, db = ib
    if (wa, ha) != (wb, hb):
        return [(0, 0, None, None, wa * ha)]
    x = np.frombuffer(da, dtype=np.uint8).reshape(ha, wa, 3).astype(np.int32)
    y = np.frombuffer(db, dtype=np.uint8).reshape(ha, wa, 3).astype(np.int32)
    a = x[..., 0] * 3 + x[..., 1] * 6 + x[..., 2]          # grey 0..2550
    b = y[..., 0] * 3 + y[..., 1] * 6 + y[..., 2]
    for x0, y0, x1, y1 in skip:                            # left out: the same in both pictures
        a[max(0, y0):max(0, y1), max(0, x0):max(0, x1)] = 0
        b[max(0, y0):max(0, y1), max(0, x0):max(0, x1)] = 0

    def unmatched(p, r):
        rp = np.pad(r, 1, mode="edge")
        ok = np.zeros(p.shape, dtype=bool)
        for sy in (0, 1, 2):
            for sx in (0, 1, 2):
                ok |= np.abs(p - rp[sy:sy + ha, sx:sx + wa]) <= 1275
        return ~ok
    bad = unmatched(a, b) | unmatched(b, a)
    T, M, K = VISUAL_FINE_TILE, 4, VISUAL_FINE_MIN_PIXELS
    if int(bad.sum()) < K:
        return []
    bp = np.pad(b, M, mode="edge")
    out = []

    def starts(n):                                         # tiles cover the page to its very edge
        st = list(range(0, n - T + 1, T))
        if n >= T and st[-1] + T < n:
            st.append(n - T)
        return st
    for y0 in starts(ha):
        for x0 in starts(wa):
            n = int(bad[y0:y0 + T, x0:x0 + T].sum())
            if n < K:
                continue
            pa = a[y0:y0 + T, x0:x0 + T]
            rs = {}
            for dy in range(-M, M + 1):
                for dx in range(-M, M + 1):
                    rs[(dx, dy)] = int(np.abs(pa - bp[y0 + M + dy:y0 + M + dy + T, x0 + M + dx:x0 + M + dx + T]).sum())
            r0, rmin = rs[(0, 0)], min(rs.values())
            if rmin >= 0.5 * r0:
                out.append((x0, y0, None, None, n))        # no shift explains it: drawn differently
                continue
            fits = [k for k, v in rs.items() if v <= rmin * 1.15 + 2550]
            dx, dy = min(fits, key=lambda k: k[0] * k[0] + k[1] * k[1])
            out.append((x0, y0, dx, dy, n))
    return out


def _page_objects(pptx: str):
    """[[(x0, y0, x1, y1, name)] as fractions of the slide] for each page LibreOffice exports (hidden
    slides are not exported), top-level objects in drawing order; [] when the file cannot be read."""
    try:
        pkg = Package(pptx)
        m = re.search(r'<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', pkg.text("ppt/presentation.xml"))
        cx, cy = float(m.group(1)), float(m.group(2))
        pages = []
        for part in pkg.slide_parts():
            s = pkg.text(part)
            if re.search(r'<p:sld\b[^>]*\bshow="(?:0|false)"', s):
                continue
            tree = re.search(r"<p:spTree>(.*)</p:spTree>", s, re.S)
            objs = []
            body = tree.group(1) if tree else ""
            depth, pos = 0, 0
            for t in re.finditer(r"<(/?)p:(sp|pic|graphicFrame|grpSp|cxnSp)\b[^>]*?(/?)>", body):
                if t.group(3):
                    continue
                if t.group(1):
                    depth -= 1
                    if depth == 0:
                        blk = body[pos:t.end()]
                        nm = re.search(r'<p:cNvPr\b[^>]*\bname="([^"]*)"', blk)
                        xf = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"\s*/>\s*<a:ext cx="(\d+)" cy="(\d+)"', blk)
                        if xf:
                            x, y, w, h = (float(v) for v in xf.groups())
                            label = unescape_xml(nm.group(1)) if nm else ""
                            if label:
                                label = "'%s'" % label
                            else:           # unnamed: what it is and its first words, so it can be found
                                words = " ".join(unescape_xml("".join(re.findall(r"<a:t>([^<]*)</a:t>", blk))).split())
                                label = {"pic": "picture", "graphicFrame": "table/chart", "cxnSp": "connector",
                                         "grpSp": "group"}.get(t.group(2), "text" if words else "shape")
                                if words:
                                    label += ' "%s"' % (words[:30] + ("..." if len(words) > 30 else ""))
                            objs.append((x / cx, y / cy, (x + w) / cx, (y + h) / cy, label))
                else:
                    if depth == 0:
                        pos = t.start()
                    depth += 1
            pages.append(objs)
        return pages
    except Exception:
        return []


def _objects_at(objs, points):
    """Names of the topmost objects under the given points (fractions of the slide), most hits first."""
    hits = {}
    for px, py in points:
        for x0, y0, x1, y1, name in reversed(objs):
            if x0 <= px <= x1 and y0 <= py <= y1:
                if name:
                    hits[name] = hits.get(name, 0) + 1
                break
    return [n for n, _ in sorted(hits.items(), key=lambda kv: -kv[1])]


def _page_diff(ia, ib, skip, explain):
    """(pct, kinds): % of differing pixels on one page, ignoring `skip` (pixel rectangles).
    When the page only differs inside `explain` areas ([(rect, kind)]), pct is what is left outside
    them and kinds names the kinds that made the difference; otherwise kinds is empty."""
    pct = _diff_pct(ia, ib, skip)
    if pct <= VISUAL_SLIDE_LIMIT_PCT or not explain:
        return pct, [], pct
    rest = _diff_pct(ia, ib, skip + [r for r, _ in explain])
    if rest > VISUAL_SLIDE_LIMIT_PCT:
        return pct, [], pct
    kinds = sorted({k for _, k in explain})
    if len(kinds) > 1:                       # which kinds actually differ: leave each one in on its own
        kinds = [k for k in kinds if _diff_pct(ia, ib, skip + [r for r, kk in explain if kk != k])
                 > rest + 0.005] or kinds
    return rest, kinds, pct


def check_visual(lo: LibreOffice, odp: str, pptx: str, workdir: str, rep: Report, odp_pdf=None,
                 skip_areas=None, explain_areas=None, alt_pptx=None):
    """skip_areas: {1-based page: [(x, y, w, h) as fractions of the slide]} not compared
    (video/sound frames: their preview picture is not part of the slide design).
    explain_areas: {page: [((x, y, w, h), kind)]} for SVG pictures kept as SVG and for equations:
    a slide whose only differences lie there is explained instead of flagged (LibreOffice draws an
    SVG's stand-in image and redraws equations with its own formula engine).
    alt_pptx: the delivered file without the table line-model adjustment, which some LibreOffice
    versions ignore when they reopen a PPTX: a page that differs is compared with it as well."""
    skip_areas = skip_areas or {}
    explain_areas = explain_areas or {}
    explained = {}
    if not shutil.which("pdftoppm"):
        rep.add("warn", "CHECK 3", "skipped: 'pdftoppm' not found (install poppler-utils)")
        return None
    try:
        if not odp_pdf:
            odp_pdf = lo.convert(odp, "pdf", os.path.join(workdir, "render_odp"))
        pptx_pdf = lo.convert(pptx, "pdf", os.path.join(workdir, "render_pptx"))
        a = render_pages(lo, odp, workdir, "odp", odp_pdf)
        b = render_pages(lo, pptx, workdir, "pptx", pptx_pdf)
    except Exception as ex:
        rep.add("warn", "CHECK 3", "skipped: could not render (%s)" % first_line(ex))
        return None
    fine = {}
    try:
        __import__("numpy")                # the fine comparison needs it
        fine["a"] = render_pages(lo, odp, workdir, "odp_fine", odp_pdf, VISUAL_FINE_DPI)
        fine["b"] = render_pages(lo, pptx, workdir, "pptx_fine", pptx_pdf, VISUAL_FINE_DPI)
        if len(fine["a"]) != len(a) or len(fine["b"]) != len(a):
            fine = {}
    except ImportError:
        rep.add("info", "CHECK 3", "the pixel overlay comparison needs python3-numpy ('sudo apt install "
                "python3-numpy'); only the 0.5 mm comparison was made")
        fine = {}
    except Exception:
        fine = {}
    if len(a) != len(b):
        rep.add("warn", "CHECK 3", "visual: ODP renders %d pages, PPTX %d - compared by content only" % (len(a), len(b)))
        return False
    alt = []

    def alt_page(i):
        if alt_pptx and not alt:
            try:
                alt.extend(render_pages(lo, alt_pptx, workdir, "pptx_tables"))
            except Exception:
                alt.append(None)
        return alt[i] if len(alt) == len(a) else None

    def alt_fine(i):
        if alt_pptx and "alt" not in fine:
            try:
                apdf = os.path.join(workdir, "render_pptx_tables",
                                    os.path.splitext(os.path.basename(alt_pptx))[0] + ".pdf")
                if not os.path.isfile(apdf):          # not drawn yet for the 0.5 mm comparison
                    apdf = lo.convert(alt_pptx, "pdf", os.path.join(workdir, "render_pptx_tables_fine"))
                fine["alt"] = render_pages(lo, alt_pptx, workdir, "pptx_tables_fine", apdf, VISUAL_FINE_DPI)
            except Exception:
                fine["alt"] = []
        al = fine.get("alt") or []
        return al[i] if len(al) == len(a) else None

    worst, flagged, per, unrendered, by_ref = 0.0, [], [], [], []
    moved, objects, fine_failed, fine_excl = [], [], [], {}
    for i, (fa, fb) in enumerate(zip(a, b)):
        try:
            if fa is None or fb is None:
                raise ValueError("page not rendered")
            ia, ib = _read_ppm(fa), _read_ppm(fb)

            def px_rects(areas):
                return [(int(x * ia[0]) - 2, int(y * ia[1]) - 2, int((x + w) * ia[0]) + 3,
                         int((y + h) * ia[1]) + 3) for x, y, w, h in areas]
            skip = px_rects(skip_areas.get(i + 1, ()))
            explain = [(px_rects([r])[0], k) for r, k in explain_areas.get(i + 1, ())]
            pct, kinds, raw_pct = _page_diff(ia, ib, skip, explain)
            if pct > VISUAL_SLIDE_LIMIT_PCT and alt_pptx:
                fc = alt_page(i)
                if fc is not None:
                    r2 = _page_diff(ia, _read_ppm(fc), skip, explain)
                    if r2[0] < pct:
                        pct, kinds, raw_pct = r2
                        if pct <= VISUAL_SLIDE_LIMIT_PCT:
                            by_ref.append(i + 1)
        except Exception:
            unrendered.append(i + 1)
            continue
        if fine:
            try:
                fa2, fb2 = fine["a"][i], fine["b"][i]
                if fa2 is None or fb2 is None:
                    raise ValueError("page not rendered")
                ja, jb = _read_ppm(fa2), _read_ppm(fb2)

                def fine_rects(areas):
                    return [(int(x * ja[0]) - 4, int(y * ja[1]) - 4, int((x + w) * ja[0]) + 5,
                             int((y + h) * ja[1]) + 5) for x, y, w, h in areas]
                fskip = fine_rects(list(skip_areas.get(i + 1, ())) + [r for r, _k in explain_areas.get(i + 1, ())])
                for _r, k_ in explain_areas.get(i + 1, ()):
                    fine_excl.setdefault(k_, set()).add(i + 1)
                tiles = _moved_tiles(ja, jb, fskip)
                if tiles and alt_pptx:
                    fc2 = alt_fine(i)
                    if fc2 is not None:
                        t2 = _moved_tiles(ja, _read_ppm(fc2), fskip)
                        if sum(t[4] for t in t2) < sum(t[4] for t in tiles):
                            tiles = t2
                            if not tiles and i + 1 not in by_ref:
                                by_ref.append(i + 1)
                if tiles:
                    px_mm = 25.4 / VISUAL_FINE_DPI
                    shifted = [t for t in tiles if t[2] is not None and (t[2] or t[3])]
                    far = max(shifted or tiles, key=lambda t: ((t[2] or 0) ** 2 + (t[3] or 0) ** 2, t[4]))
                    dist = ((far[2] ** 2 + far[3] ** 2) ** 0.5 * px_mm) if shifted else None
                    if not objects:
                        objects.append(_page_objects(pptx))
                    pg_objs = objects[0][i] if len(objects[0]) == len(a) else []
                    names = _objects_at(pg_objs, [((t[0] + VISUAL_FINE_TILE / 2.0) / ja[0],
                                                   (t[1] + VISUAL_FINE_TILE / 2.0) / ja[1]) for t in tiles])
                    moved.append((i + 1, dist,
                                  (far[0] + VISUAL_FINE_TILE / 2.0) * px_mm / 10.0,
                                  (far[1] + VISUAL_FINE_TILE / 2.0) * px_mm / 10.0, len(tiles), names))
            except Exception:
                fine_failed.append(i + 1)
        worst = max(worst, pct)
        for k in kinds:
            explained.setdefault(k, []).append(i + 1)
        per.append("%d: %.2f%%" % (i + 1, raw_pct) +
                   (" (%.2f%% outside %s)" % (pct, "/".join(kinds)) if kinds else "") +
                   (" (reader-adjusted copy)" if i + 1 in by_ref else ""))
        if pct > VISUAL_SLIDE_LIMIT_PCT:
            flagged.append((i + 1, pct))
    msg = "visual   %d/%d slides look the same when the PPTX is reopened in LibreOffice " \
          "(max %.2f %% of pixels moved by more than 0.5 mm)" % (len(a) - len(flagged) - len(unrendered),
                                                               len(a), worst)
    if unrendered:
        rep.add("info", "CHECK 3", "slide(s) %s could not be drawn by the PDF renderer, so they were compared "
                "by content only (CHECK 1 and 2)" % ", ".join(map(str, unrendered)))
    rep.add("ok" if not flagged else "warn", "CHECK 3", msg)
    if fine:
        rep.add("ok" if not moved else "warn", "CHECK 3",
                "overlay  %d/%d slides can be laid exactly on top of the Impress slide (compared at %d dpi: "
                "nothing is drawn more than one pixel, %.2f mm, away from where Impress draws it)"
                % (len(a) - len(moved) - len(unrendered) - len(fine_failed), len(a), VISUAL_FINE_DPI,
                   25.4 / VISUAL_FINE_DPI))
        if fine_excl:
            names_ = {"svg": "SVG pictures", "equation": "equations", "arrowhead": "arrowheads",
                      "bullet": "the up-and-down position of bullet symbols"}
            rep.add("info", "CHECK 3", "left out of the overlay, because PowerPoint draws them its own way: " + "; ".join(
                "%s on slide(s) %s" % (names_.get(k_, k_), ", ".join(map(str, sorted(v_))))
                for k_, v_ in sorted(fine_excl.items())))
        if "bullet" in fine_excl:
            rep.add("info", "CHECK 3", "bullet symbols: Impress centres a bullet symbol on its line, while PowerPoint "
                    "is reported to set it on the baseline of the text (and LibreOffice, reading the PPTX, centres it on "
                    "PowerPoint's taller line). A PPTX has no setting that moves a bullet up or down by itself, so small "
                    "bullets (such as Impress's 45 % dots) may sit a little lower in PowerPoint - please look at one "
                    "slide with bullets in PowerPoint. Their symbol, font, size and colour are checked in CHECK 1, and their "
                    "place across the slide in this overlay")
        if fine_failed:
            rep.add("info", "CHECK 3", "slide(s) %s could not be drawn finely enough for the pixel overlay, so "
                    "only the 0.5 mm comparison was made for them" % ", ".join(map(str, fine_failed)))
    if by_ref:
        rep.add("info", "CHECK 3", "slide(s) %s were compared through a copy adjusted to how this LibreOffice reads "
                "PPTX files (table line spacing made for PowerPoint, text highlight, link colour, straight lines, shapes "
                "flipped up-down); the delivered "
                "file itself is what PowerPoint reads" % ", ".join(map(str, by_ref)), quiet=True)
    if explained.get("svg"):
        rep.add("info", "CHECK 3", "slide(s) %s differ only inside SVG picture(s): the PPTX keeps the SVG itself, "
                "which PowerPoint 2019 and 365 draw sharply; this LibreOffice (like PowerPoint 2016 and older) "
                "draws the small stand-in image that Impress stored with it instead"
                % ", ".join(map(str, explained["svg"])))
    if explained.get("arrowhead"):
        rep.add("info", "CHECK 3", "slide(s) %s differ only at arrowheads whose size PowerPoint cannot match exactly "
                "(see 'Arrows' above)" % ", ".join(map(str, explained["arrowhead"])))
    if explained.get("equation"):
        rep.add("info", "CHECK 3", "slide(s) %s differ only inside equation(s): this LibreOffice shows a PowerPoint "
                "equation redrawn by its own formula engine or as the stand-in picture stored with it; PowerPoint "
                "draws it with its own engine (Cambria Math), so equations always look slightly different from "
                "Impress - check them once in PowerPoint" % ", ".join(map(str, explained["equation"])))
    for n, pct in flagged:
        rep.add("warn", "CHECK 3", "slide %d: %.2f %% of pixels differ by more than 0.5 mm - please look at "
                "this slide" % (n, pct))
    for n, dist, xc, yc, k, names in moved:
        if n in [f[0] for f in flagged]:
            continue
        what = (names[0] + (" and %d other object(s)" % (len(names) - 1) if len(names) > 1 else "")
                if names else "something")
        rep.add("warn", "CHECK 3", "slide %d: %s %s (%d small area(s), e.g. %.1f cm from the left and %.1f cm "
                "from the top) - please look at this slide"
                % (n, what, ("is drawn up to %.1f mm away from where Impress draws it" % dist) if dist else
                   "is drawn slightly differently from Impress", k, xc, yc))
    rep.add("info", "CHECK 3", "per rendered page: " + ", ".join(per), quiet=True)
    if moved:
        rep.add("info", "CHECK 3", "not superimposable (slide: largest shift, areas, objects): " + ", ".join(
            "%d: %s, %d, %s" % (n, "%.2f mm" % dist if dist else "differs", k, "/".join(names[:4]) or "?")
            for n, dist, _x, _y, k, names in moved), quiet=True)
    return not flagged and not moved


# --------------------------------------------------------------------------- #
#  One file
# --------------------------------------------------------------------------- #
def first_line(ex) -> str:
    """A one-line, never-empty description of an exception."""
    for line in str(ex).splitlines():
        if line.strip():
            return line.strip()[:200]
    return type(ex).__name__


def _trace_tail() -> str:
    import traceback
    lines = [l.rstrip() for l in traceback.format_exc().splitlines() if l.strip()]
    return " | ".join(lines[-4:])[:600]


def convert_one(src: str, dst: str, lo: LibreOffice, opts, loc: FontLocator) -> bool:
    rep = Report(src)
    print("\n%s  ->  %s" % (src, dst))
    work = tempfile.mkdtemp(prefix="odp2pptx_")
    ok, wrote = True, False

    def publish(path):
        """Copy a finished PPTX to its destination atomically."""
        nonlocal wrote
        shutil.copyfile(path, dst + ".part")
        os.replace(dst + ".part", dst)
        wrote = True

    def guarded(label, fn, *args):
        """Run one check; a failure inside a check is reported, never fatal."""
        try:
            return fn(*args)
        except Exception as ex:
            rep.add("warn", label, "this check could not run (%s)" % first_line(ex))
            rep.add("info", label, "details: " + _trace_tail(), quiet=True)
            return None

    try:
        odp_path = src
        if src.lower().endswith(".fodp"):
            odp_path = lo.convert(src, "odp", os.path.join(work, "odp"))
        out_dir = os.path.dirname(os.path.abspath(dst))
        os.makedirs(out_dir, exist_ok=True)
        if not os.access(out_dir, os.W_OK):
            raise RuntimeError("cannot write to the folder %s - choose another one with -o "
                               "(for example: -o ~/Desktop)" % out_dir)
        if os.path.getsize(odp_path) == 0:
            raise RuntimeError("this file is empty (0 bytes) - it was not saved completely, or the copy "
                               "to this folder failed. Copy it again or save it again in Impress, then retry.")
        try:
            with zipfile.ZipFile(odp_path) as zz:
                encrypted = b"encryption-data" in zz.read("META-INF/manifest.xml")
        except Exception:
            encrypted = False
        if encrypted:
            raise RuntimeError("this presentation is protected with a password, so it cannot be read without "
                               "Impress. Open it in Impress, choose File > Save As, untick 'Save with "
                               "password', save it, then retry.")
        lock = os.path.join(os.path.dirname(os.path.abspath(src)), ".~lock." + os.path.basename(src) + "#")
        if os.path.exists(lock):         # Impress has the file open: what is converted is the last save
            rep.add("warn", "Source", "this file seems to be open in Impress (the lock file %s is next to it): "
                    "changes not saved yet are not in the PPTX - save in Impress and convert again if needed "
                    "(a lock file left behind after a crash means nothing)" % os.path.basename(lock))
        try:
            doc = OdpDoc(odp_path)
        except (zipfile.BadZipFile, KeyError, ET.ParseError) as ex:
            raise RuntimeError("this is not a readable .odp presentation (%s). Open it in Impress and "
                               "save it again as .odp, then retry." % first_line(ex))
        doc.dir = os.path.dirname(os.path.abspath(src))      # linked pictures are relative to the source

        raw = lo.convert(odp_path, "pptx:Impress MS PowerPoint 2007 XML", os.path.join(work, "lo"))
        publish(raw)                      # safety net: a PPTX exists even if anything below fails
        rep.add("ok", "Export", "LibreOffice export done (%s)" % (lo.version or "LibreOffice"))
        newer_deck = False
        try:
            note = newer_deck_note(odp_path, lo.version)
            if note:
                newer_deck = True
                rep.add("info", "Version", note)
        except Exception:
            pass
        pkg = Package(raw)

        try:
            oslides = scan_odp(doc)
            rep.add("ok", "Scan", "%d slides, %d elements found in the ODP" %
                    (len(oslides), sum(len(s_["elems"]) for s_ in oslides)))
        except Exception as ex:
            oslides = []
            rep.add("warn", "Scan", "the ODP could not be analysed in full (%s); repairs that need it "
                    "were skipped" % first_line(ex))
            rep.add("info", "Scan", "details: " + _trace_tail(), quiet=True)

        def scan_and_pair():
            try:
                ps = scan_pptx(pkg)
                for sl_ in ps:
                    ids_ = getattr(pkg, "cxn_drawn", {}).get(sl_["part"], ())
                    for e_ in sl_["elems"]:
                        if e_["tag"] == "sp" and not e_["depth"] and e_["id"] in ids_:
                            e_["cxn_drawn"] = True
            except Exception as ex:
                rep.add("warn", "Scan", "the PPTX could not be analysed in full (%s)" % first_line(ex))
                rep.add("info", "Scan", "details: " + _trace_tail(), quiet=True)
                return [], []
            pr = []
            for o, p in zip(oslides, ps):
                try:
                    pr.append(pair_elements(o["elems"], p["elems"]))
                except Exception:
                    pr.append([])
            return ps, pr

        pslides, pairs = scan_and_pair()
        layout_custom, layout_routes, layout_bullets, para_lines, para_colors = {}, {}, {}, {}, {}
        layout_drawings, layout_formulas, para_sizes = {}, {}, {}
        if any(o["kind"] in ("text", "shape", "table", "line", "connector", "math") for sl in oslides
               for o in sl["elems"]):
            try:                           # sizes of auto-growing boxes as Impress shows them
                sz = doc.slide_size()
                layout_boxes, layout_custom, layout_routes, layout_bullets, layout_lines, layout_colors, \
                    layout_drawings, layout_formulas, layout_sizes = odp_layout_boxes(lo, odp_path, work,
                                                                                      sz[0] if sz else None)
                para_lines = {ps_["part"]: layout_lines.get(os_["name"]) or {}
                              for os_, ps_ in zip(oslides, pslides)}
                para_colors = {ps_["part"]: layout_colors.get(os_["name"]) or {}
                               for os_, ps_ in zip(oslides, pslides)}
                para_sizes = {ps_["part"]: layout_sizes.get(os_["name"]) or {}
                              for os_, ps_ in zip(oslides, pslides)}
                try:                       # the same boxes as LibreOffice saves them after laying them out
                    relaid = odp_relaid_geoms(lo, odp_path, work, oslides)
                except Exception:
                    relaid = {}
                apply_layout_boxes(doc, oslides, layout_boxes, rep, pairs, relaid)
            except Exception as ex:
                rep.add("info", "Text boxes", "the laid-out size of auto-growing text boxes could not be read "
                        "(%s); their stored size was used" % first_line(ex), quiet=True)
        has_math = any(o["kind"] == "math" for sl in oslides for o in sl["elems"])
        odp_pdf = None
        if (has_math or not opts.no_visual_check) and shutil.which("pdftoppm"):
            try:
                odp_pdf = lo.convert(odp_path, "pdf", os.path.join(work, "render_odp"))
            except Exception:
                odp_pdf = None

        def safe(label, fn, *args):
            """Run one repair; if it fails on an unusual file, undo just that repair and carry on.  The
            notes repairs leave for later steps and the checks (pkg.gap_corr, pkg.autofit ...) are put back
            too, so that nothing expects a change that was undone."""
            snap_parts, snap_order = dict(pkg.parts), list(pkg.order)
            snap_rep = len(rep.lines)
            snap_notes = {}
            for k_, v_ in vars(pkg).items():
                if k_ not in ("parts", "order"):
                    try:
                        snap_notes[k_] = copy.deepcopy(v_)
                    except Exception:
                        snap_notes[k_] = v_
            try:
                fn(*args)
                for name in pkg.order:
                    if name.endswith((".xml", ".rels")) and pkg.parts[name] is not snap_parts.get(name):
                        ET.fromstring(pkg.parts[name])
            except Exception as ex:          # never lose the whole conversion over one repair
                pkg.parts, pkg.order = snap_parts, snap_order
                for k_ in [k_ for k_ in vars(pkg) if k_ not in ("parts", "order") and k_ not in snap_notes]:
                    delattr(pkg, k_)
                for k_, v_ in snap_notes.items():
                    setattr(pkg, k_, v_)
                done_ = [i_ for i_ in range(snap_rep, len(rep.lines)) if rep.lines[i_][0] == "ok"]
                rep.lines = [ln_ for i_, ln_ in enumerate(rep.lines) if i_ not in done_]   # it was undone
                rep.add("warn", label, "this repair was skipped because of an unexpected structure (%s); "
                        "the rest of the conversion is unaffected%s" % (first_line(ex), "; what it reported as "
                        "done just above was undone" if done_ else ""))
                rep.add("info", label, "details: " + _trace_tail(), quiet=True)

        safe("Bullets", fix_bullet_fonts, pkg, doc, pairs, rep, not opts.no_font_embedding, loc)
        safe("Fonts", fix_fonts, pkg, doc, rep, not opts.no_font_embedding, loc)  # embeds OpenSymbol too
        safe("Bullets", finish_bullet_fonts, pkg, rep)
        safe("Names", fix_names, pkg, pairs, rep)
        safe("Slide size", fix_slide_size, pkg, doc, rep)
        safe("Footers", fix_footers, pkg, doc, oslides, rep)
        safe("Footers", fix_footer_props, pkg)    # so that the text-layout repair can place their text exactly
        safe("Tables", fix_table_merged_text, pkg, rep)
        safe("Tables", fix_table_anchor, pkg, rep)
        safe("Tables", fix_cell_padding, pkg, doc, pairs, rep)
        safe("Paragraphs", fix_paragraph_props, pkg, doc, pairs, rep)
        safe("Text", fix_letter_spacing, pkg, doc, rep)
        safe("Autofit", fix_autofit, pkg, pairs, para_sizes, rep)
        safe("Text", fix_text_layout, pkg, loc, rep, False, para_lines)
        safe("Equations", fix_math, pkg, doc, oslides, pairs, rep, odp_pdf, work, layout_formulas)
        safe("Text boxes", fix_autogrow, pkg, doc, pairs, rep)
        safe("Text wrap", fix_text_wrap, pkg, pairs, rep)
        safe("Links", fix_hyperlink_color, pkg, rep, doc, pairs)
        safe("Text", fix_auto_text_color, pkg, para_colors, rep, newer_deck)
        safe("Autofit", note_autofit, pkg, rep)
        safe("Charts", fix_charts, pkg, rep)
        safe("Charts", fix_chart_styles, pkg, rep)
        safe("Pictures", fix_pictures, pkg, doc, pairs, rep)
        safe("Pictures", fix_tile_fills, pkg, doc, pairs, rep)
        safe("Colours", fix_theme_colors, pkg, doc, pairs, rep)
        safe("Shapes", fix_mirrored_shapes, pkg, pairs, rep)
        safe("Shapes", fix_shape_geometry, pkg, pairs, rep)
        safe("Shapes", fix_undrawn_shapes, pkg, doc, oslides, pairs, layout_custom, rep)
        safe("Shapes", fix_preset_outlines, pkg, pairs, rep, lo.cmd)
        safe("Shapes", fix_shape_text_area, pkg, pairs, rep, lo.cmd)
        safe("Images", fix_linked_images, pkg, doc, rep)
        safe("Media", fix_media, pkg, doc, oslides, pairs, rep, work)
        safe("Animations", fix_animations, pkg, doc, oslides, pairs, rep)
        safe("Tables", fix_table_grid, pkg, pairs, rep)
        drawn_items = odp_drawn_items(oslides, layout_drawings)
        safe("Geometry", fix_geometry, pkg, pairs, rep, drawn_items)
        safe("Shapes", fix_drawn_outlines, pkg, pairs, rep, drawn_items)
        safe("Connector", fix_connectors, pkg, pairs, rep, lo.cmd, oslides, layout_routes)
        safe("Arrows", fix_arrowheads, pkg, doc, pairs, rep, oslides, layout_drawings)      # after the connectors are turned
        # Visual reference: everything except the table line model, which LibreOffice ignores
        check_parts, check_order = dict(pkg.parts), list(pkg.order)
        safe("Tables", fix_text_layout, pkg, loc, rep, True, para_lines)
        safe("Package", fix_content_types, pkg, rep)
        table_comp = getattr(pkg, "_layout_stats", {}).get("tables", 0) > 0

        tmp_out = os.path.join(work, "final.pptx")
        pkg.save(tmp_out)
        try:                               # the written file must open as a valid package
            Package(tmp_out)
            for name in pkg.order:
                if name.endswith((".xml", ".rels")):
                    ET.fromstring(pkg.parts[name])
            publish(tmp_out)
        except Exception as ex:
            rep.add("warn", "Repairs", "the repaired file failed a final integrity test (%s); LibreOffice's "
                    "plain export was kept instead" % first_line(ex))
            tmp_out = raw

        # ---- the three checks, on the file as written -------------------
        gap_corr, lifted = getattr(pkg, "gap_corr", {}), getattr(pkg, "lifted", {})
        arrow_marks, cxn_drawn = getattr(pkg, "arrow_marks", {}), getattr(pkg, "cxn_drawn", {})
        exact_arrows = getattr(pkg, "exact_arrows", {})
        pkg = Package(tmp_out)
        pkg.gap_corr, pkg.lifted, pkg.cxn_drawn = gap_corr, lifted, cxn_drawn
        pslides, pairs = scan_and_pair()
        c1 = guarded("CHECK 1", check_content, doc, oslides, pkg, pslides, pairs, rep, para_sizes)
        c2 = guarded("CHECK 2", check_geometry, pairs, rep, lifted, exact_arrows,
                     odp_drawn_items(oslides, layout_drawings))
        if not opts.no_visual_check:
            visual_src, alt_src = tmp_out, None
            if tmp_out != raw:
                # a copy that LibreOffice reads the way PowerPoint reads the delivered file: without the
                # table line-model adjustment (some versions ignore it) and with reader workarounds
                ref = Package(tmp_out)
                ref.parts, ref.order = dict(check_parts), check_order
                if reader_workaround_parts(ref.parts) or table_comp:
                    alt_src = os.path.join(work, "visual_reference.pptx")
                    ref.save(alt_src)
            skip = {}
            size = doc.slide_size() if oslides else None
            if size and size[0] and size[1]:
                pmap = pdf_page_map(oslides)
                for si_, sl_ in enumerate(oslides):
                    for o_ in sl_["elems"]:
                        if o_["kind"] == "media" and o_["geom"] and si_ in pmap:
                            g_ = o_["geom"]
                            skip.setdefault(pmap[si_], []).append(
                                (g_[0] / size[0], g_[1] / size[1], g_[2] / size[0], g_[3] / size[1]))
            if skip:
                rep.add("info", "CHECK 3", "video/sound frames were left out of the picture comparison "
                        "(PowerPoint shows the clip's first frame there)", quiet=True)
            # boxes whose text is shrunk to fit: LibreOffice re-shrinks them with its own rules when it
            # reopens a PPTX, PowerPoint uses the stored scale - their area says nothing about the file
            n_fit = 0
            if size and size[0] and size[1]:
                for si_, sp_ in enumerate(pairs):
                    for o_, p_ in sp_:
                        if si_ not in pmap or not o_["geom"] or p_["tag"] != "sp":
                            continue
                        sp_xml = pkg.text(p_["part"])
                        span_ = shape_span(sp_xml, p_["id"], "sp")
                        if span_ and re.search(r'<a:normAutofit\b[^>]*fontScale="(?!100000")',
                                               sp_xml[span_[0]:span_[1]]):
                            g_ = o_["geom"]
                            skip.setdefault(pmap[si_], []).append(
                                (g_[0] / size[0], g_[1] / size[1], g_[2] / size[0], g_[3] / size[1]))
                            n_fit += 1
            if n_fit:
                rep.add("info", "CHECK 3", "%d box(es) with 'Shrink text on overflow' active were left out of the "
                        "picture comparison (LibreOffice re-shrinks them on reopening; CHECK 1 still compared "
                        "their text and spacing)" % n_fit, quiet=True)
            explain = {}
            if size and size[0] and size[1]:
                for si_, sp_ in enumerate(pairs):
                    for o_, p_ in sp_:
                        if si_ not in pmap or not o_["geom"]:
                            continue
                        g_ = o_["geom"]
                        if (o_["kind"] == "image" and p_["cls"] == "pic"
                                and p_["el"].find(".//{%s}svgBlip" % SVG_NS) is not None):
                            kind_ = "svg"
                        elif o_["kind"] == "math" and p_["el"].find(".//{%s}oMath" % NS["m"]) is not None:
                            kind_ = "equation"
                        else:
                            continue
                        if kind_ == "equation" and p_.get("geom"):   # LibreOffice sizes formulas itself
                            pg_ = p_["geom"]
                            g_ = (min(g_[0], pg_[0]), min(g_[1], pg_[1]),
                                  max(g_[0] + g_[2], pg_[0] + pg_[2]) - min(g_[0], pg_[0]),
                                  max(g_[1] + g_[3], pg_[1] + pg_[3]) - min(g_[1], pg_[1]))
                        explain.setdefault(pmap[si_], []).append(
                            ((g_[0] / size[0], g_[1] / size[1], g_[2] / size[0], g_[3] / size[1]), kind_))
                for si_, boxes_ in arrow_marks.items():   # arrowheads PowerPoint cannot size exactly
                    if si_ in pmap:
                        for x_, y_, w_, h_ in boxes_:
                            explain.setdefault(pmap[si_], []).append(
                                ((x_ / size[0], y_ / size[1], w_ / size[0], h_ / size[1]), "arrowhead"))
                # bullet symbols: Impress centres them on their line, LibreOffice's PPTX reader on PowerPoint's
                # taller line, PowerPoint itself sets them on the baseline; no PPTX setting moves a bullet up
                # or down by itself.  Only up-and-down play is allowed: a bullet out of place sideways (wrong
                # indent) is still caught.  The overlay adds 4-5 pixels (0.7 mm) around every area itself.
                pad_ = 0.68 * 36000
                for si_, sl_ in enumerate(oslides):
                    if si_ not in pmap:
                        continue
                    for (x0_, y0_, x1_, y1_), fs_ in layout_bullets.get(sl_["name"], ()):
                        cx_ = (x0_ + x1_) / 2.0
                        x0_, x1_ = min(cx_, x0_ + pad_), max(cx_, x1_ - pad_)
                        dy_ = max(0.0, 0.15 * fs_ + 0.2 * 36000 - pad_)
                        y0_, y1_ = y0_ - dy_, y1_ + dy_
                        explain.setdefault(pmap[si_], []).append(
                            ((x0_ / size[0], y0_ / size[1], (x1_ - x0_) / size[0], (y1_ - y0_) / size[1]), "bullet"))
            guarded("CHECK 3", check_visual, lo, odp_path, visual_src, work, rep, odp_pdf, skip, explain, alt_src)
        ok = c1 is not False and c2 is not False
    except Exception as ex:
        rep.add("fail", "Error", first_line(ex))
        rep.add("info", "Error", "details: " + _trace_tail(), quiet=True)
        ok = False
    except KeyboardInterrupt:
        if wrote:
            rep.add("fail", "Stopped", "the conversion was stopped (Ctrl-C) before it finished, so the PPTX next "
                                       "to this report is unfinished (repairs and checks missing) - convert the "
                                       "file again before using it")
        else:
            rep.add("fail", "Stopped", "the conversion was stopped (Ctrl-C) before a PPTX was written")
        raise
    finally:
        report_path = os.path.splitext(dst)[0] + "_conversion_report.txt"
        tmp_report = report_path + ".part"
        try:                         # written whole or not at all (a full disk leaves no half report)
            with open(tmp_report, "w", encoding="utf-8") as fh:
                fh.write(rep.text())
            os.replace(tmp_report, report_path)
        except OSError as ex:
            print("   the report could not be written next to the PPTX (%s)" % first_line(ex))
            try:
                os.remove(tmp_report)
            except OSError:
                pass
            report_path = None
        if opts.keep_temp:
            print("   (working folder kept: %s)" % work)
        else:
            shutil.rmtree(work, ignore_errors=True)
    if not wrote:
        verdict = "FAILED - no PPTX written"
    elif rep.count("fail"):
        verdict = "WRITTEN, BUT %d PROBLEM(S) FOUND - see the report" % rep.count("fail")
    elif rep.count("warn"):
        verdict = "DONE - %d warning(s) worth a look" % rep.count("warn")
    else:
        verdict = "DONE - all checks passed"
    print("   => %s%s" % (verdict, "\n      report: %s" % report_path if report_path else ""))
    return wrote and ok and rep.count("fail") == 0


# --------------------------------------------------------------------------- #
#  Paths & user interaction
# --------------------------------------------------------------------------- #
def clean_path(s: str) -> str:
    s = s.strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in "'\"":
        s = s[1:-1]
    if s.startswith("file://"):
        s = urllib.parse.unquote(urllib.parse.urlparse(s).path)
    if not os.path.exists(os.path.expanduser(s)) and "\\ " in s:
        s = s.replace("\\ ", " ")
    return os.path.abspath(os.path.expanduser(s))


def find_odps(folder: str, recursive: bool):
    out = []
    if recursive:
        for d, _, files in os.walk(folder):
            out += [os.path.join(d, f) for f in files if f.lower().endswith((".odp", ".fodp"))
                    and not f.startswith(".~lock")]
    else:
        out = [os.path.join(folder, f) for f in os.listdir(folder)
               if f.lower().endswith((".odp", ".fodp")) and not f.startswith(".~lock")]
    return sorted(out, key=str.lower)


def ask(prompt: str) -> str:
    try:
        return input(prompt)
    except EOFError:
        return ""


def choose_files(path: str, recursive: bool, interactive: bool):
    if os.path.isfile(path):
        if not path.lower().endswith((".odp", ".fodp")):
            print("  %s is not an .odp file - skipped." % path)
            return []
        return [path]
    if os.path.isdir(path):
        files = find_odps(path, recursive)
        if not files and not recursive and interactive:
            if ask("  No .odp files directly in this folder. Search sub-folders too? [y/N] ").strip().lower() == "y":
                files = find_odps(path, True)
        if not files:
            print("  No .odp files found in %s" % path)
            return []
        if interactive and len(files) > 1:
            print("  Found %d presentations:" % len(files))
            for i, f in enumerate(files, 1):
                print("   [%d] %s" % (i, os.path.relpath(f, path)))
            ans = ask("  Press Enter to convert all, or type the numbers to convert (e.g. 1 3): ").strip()
            if ans:
                picked = []
                for tok in re.split(r"[\s,]+", ans):
                    if "-" in tok:
                        a, _, b = tok.partition("-")
                        if a.isdigit() and b.isdigit():
                            picked += list(range(int(a), int(b) + 1))
                    elif tok.isdigit():
                        picked.append(int(tok))
                files = [files[i - 1] for i in sorted(set(picked)) if 1 <= i <= len(files)]
        return files
    print("  Path not found: %s" % path)
    return []


def output_path(src: str, outdir: str | None, yes: bool, interactive: bool, taken: set) -> str:
    base = os.path.splitext(os.path.basename(src))[0] + ".pptx"
    dst = os.path.join(outdir or os.path.dirname(src), base)
    if dst in taken:                      # e.g. talk.odp and talk.fodp in one batch
        stem, k = os.path.splitext(dst)[0], 2
        while "%s_%d.pptx" % (stem, k) in taken or os.path.exists("%s_%d.pptx" % (stem, k)):
            k += 1
        dst = "%s_%d.pptx" % (stem, k)
    elif os.path.exists(dst) and not yes:
        overwrite = interactive and \
            ask("  %s already exists. Overwrite? [y/N] " % dst).strip().lower() == "y"
        if not overwrite:
            stem = os.path.splitext(dst)[0]
            i = 1
            while os.path.exists("%s_converted%s.pptx" % (stem, "" if i == 1 else "_%d" % i)):
                i += 1
            dst = "%s_converted%s.pptx" % (stem, "" if i == 1 else "_%d" % i)
    taken.add(dst)
    return dst


def main(argv=None):
    ap = argparse.ArgumentParser(description="Convert LibreOffice Impress (.odp) files to PowerPoint (.pptx) "
                                             "without layout drift, and verify the result.")
    ap.add_argument("paths", nargs="*", help=".odp file(s) or folder(s); asked interactively if omitted")
    ap.add_argument("-o", "--outdir", help="folder for the .pptx files (default: next to each .odp)")
    ap.add_argument("-y", "--yes", action="store_true", help="overwrite existing .pptx files")
    ap.add_argument("-r", "--recursive", action="store_true", help="also search sub-folders")
    ap.add_argument("--no-visual-check", action="store_true", help="skip the rendered comparison (CHECK 3)")
    ap.add_argument("--no-font-embedding", action="store_true", help="do not embed fonts in the PPTX")
    ap.add_argument("--keep-temp", action="store_true", help="keep the temporary working folder")
    ap.add_argument("--version", action="version", version="%(prog)s " + __version__)
    opts = ap.parse_intermixed_args(argv)     # options may come before, between or after the paths

    print("conversion_ppt.py %s - ODP to PPTX without alignment drift" % __version__)
    cmd = find_soffice()
    if not cmd:
        print("LibreOffice was not found. Install it (e.g. 'sudo apt install libreoffice-impress') and retry.")
        return 2
    interactive = sys.stdin.isatty() and not opts.paths
    if opts.outdir:
        opts.outdir = clean_path(opts.outdir)
    work = tempfile.mkdtemp(prefix="odp2pptx_lo_")
    lo = LibreOffice(cmd, work)
    loc = FontLocator()
    if not loc.have_fc:
        print("note: fontconfig (fc-list) not found - fonts cannot be located for embedding.")
    total = good = 0
    taken = set()
    interrupted = False
    try:
        queue = list(opts.paths)
        while True:
            if not queue:
                if not interactive:
                    if total == 0 and not opts.paths:
                        ap.print_help()
                        return 2
                    break
                print()
                ans = ask("Path of an .odp file or a folder (Enter to quit): ").strip()
                if not ans or ans.lower() in ("q", "quit", "exit"):
                    break
                queue = [ans]
            path = clean_path(queue.pop(0))
            files = choose_files(path, opts.recursive, interactive)
            for f in files:
                dst = output_path(f, opts.outdir, opts.yes, interactive, taken)
                total += 1
                if convert_one(f, dst, lo, opts, loc):
                    good += 1
    except KeyboardInterrupt:
        print("\nInterrupted - the presentation being converted was not finished (its report says so); "
              "convert it again before using it.")
        interrupted = True
    finally:
        shutil.rmtree(work, ignore_errors=True)
    if total:
        print("\n%d of %d presentation(s) converted with all content and geometry checks passed." % (good, total))
    if interrupted:
        return 130                   # the usual exit code of a program stopped with Ctrl-C
    return 0 if total and good == total else 1


if __name__ == "__main__":
    sys.exit(main())

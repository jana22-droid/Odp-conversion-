#!/usr/bin/env python3
"""PowerPoint check deck: text whose baselines, as Impress lays them out, are marked with thin red
lines.  Convert it with conversion_ppt.py and open the PPTX in PowerPoint: where the letters sit on
the red lines, PowerPoint draws the text exactly where Impress does; a screenshot shows any offset.

Usage (run with the python of the LibreOffice version to check, e.g. py73 for LibreOffice 7.3):
    make_powerpoint_check_deck.py OUT.odp
Honours env SOFFICE and UNO_PORT like the other generators."""
import os
import re
import subprocess
import sys
import tempfile
import time

import uno
from com.sun.star.awt import Point, Size
from com.sun.star.beans import PropertyValue

OUT = os.path.abspath(sys.argv[1])
FONT = "DejaVu Serif"
RED = 0xE00000


def pv(n, v):
    p = PropertyValue()
    p.Name, p.Value = n, v
    return p


prof = tempfile.mkdtemp()
port = int(os.environ.get("UNO_PORT", "2317"))
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), "-env:UserInstallation=file://" + prof,
                         "--headless", "--invisible", "--norestore",
                         "--accept=socket,host=127.0.0.1,port=%d;urp;" % port],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
ctx = None
for _ in range(120):
    try:
        ctx = res.resolve("uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port)
        break
    except Exception:
        time.sleep(0.5)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
doc.DrawPages.getByIndex(0).Width = 28000
doc.DrawPages.getByIndex(0).Height = 15750


def runs(text_obj, parts, size):
    """parts: [(text, escapement %)]; escapement 0 = normal, <0 subscript, >0 superscript.
    Each piece is typed at the end with the cursor's character attributes set first."""
    cur = text_obj.createTextCursor()
    cur.gotoEnd(False)
    for t, esc in parts:
        cur.CharFontName = FONT
        cur.CharHeight = size
        cur.CharEscapement = esc
        cur.CharEscapementHeight = 58 if esc else 100
        text_obj.insertString(cur, t, False)
        cur.gotoEnd(False)


def para(text_obj, parts, size, level=0, first=False):
    if not first:
        text_obj.insertControlCharacter(text_obj.getEnd(), 0, False)    # paragraph break
    cur = text_obj.createTextCursor()
    cur.gotoEnd(False)
    if level is not None:
        try:
            cur.NumberingLevel = level
        except Exception:
            pass
    runs(text_obj, parts, size)
    return cur


def title(page, txt):
    t = page.getByIndex(0)
    t.setString(txt)
    cur = t.Text.createTextCursor()
    cur.gotoStart(False)
    cur.gotoEnd(True)
    cur.CharFontName = FONT
    cur.CharHeight = 24


# ---- slide 1: bullet list with subscripts / superscripts in an outline placeholder -------------
pg = doc.DrawPages.getByIndex(0)
pg.Layout = 1                                         # title + content (outline placeholder)
pg.Name = "check1"
title(pg, "PowerPoint check 1 - letters and bullets should sit on the red lines")
body = pg.getByIndex(1)
body.Name = "check_bullets"
T = body.Text
T.setString("")
items = [
    ([("ΔE", 0), ("ST", -33), (" falls from 0.42 to 0.35 eV", 0)], 0),
    ([("k", 0), ("ISC", -33), (" rises to 2.1×10", 0), ("9", 33), (" s", 0), ("-1", 33)], 1),
    ([("Fluorescence quenched (Φ", 0), ("F", -33), (" < 0.01) in degassed toluene at 298 K", 0)], 1),
    ([("T", 0), ("1", -33), (" population confirmed by transient absorption", 0)], 0),
    ([("A plain line without subscripts or superscripts", 0)], 0),
    ([("H", 0), ("2", -33), ("O and CO", 0), ("2", -33), (" in one line, then 10", 0), ("-3", 33), (" M", 0)], 0),
]
for k, (parts, lvl) in enumerate(items):
    para(T, parts, 20, lvl, first=(k == 0))

# ---- slide 2: plain text boxes, three line spacings ----------------------------------------------
pg2 = doc.DrawPages.insertNewByIndex(0)
pg2 = doc.DrawPages.getByIndex(1)
pg2.Layout = 19                                       # title only
pg2.Name = "check2"
title(pg2, "PowerPoint check 2 - plain text, line spacing 100 %, 115 %, 90 %")
for i, sp in enumerate((100, 115, 90)):
    s = doc.createInstance("com.sun.star.drawing.TextShape")
    pg2.add(s)
    s.Position = Point(1000 + i * 9000, 3800)
    s.Size = Size(8500, 10000)
    s.TextAutoGrowHeight = False
    s.Name = "check_spacing_%d" % sp
    for k in range(5):
        para(s.Text, [("Line %d of a paragraph at %d %% spacing, long enough to wrap" % (k + 1, sp), 0)] if k == 2
             else [("Line %d at %d %%" % (k + 1, sp), 0)], 18, None, first=(k == 0))
    cur = s.Text.createTextCursor()
    cur.gotoStart(False)
    cur.gotoEnd(True)
    ls = uno.createUnoStruct("com.sun.star.style.LineSpacing")
    ls.Mode, ls.Height = 0, sp
    cur.ParaLineSpacing = ls
    cur.ParaBottomMargin = 200

# ---- slide 3: table with subscripts ---------------------------------------------------------------
pg3 = doc.DrawPages.insertNewByIndex(1)
pg3 = doc.DrawPages.getByIndex(2)
pg3.Layout = 19
pg3.Name = "check3"
title(pg3, "PowerPoint check 3 - table text should sit on the red lines")
tbl = doc.createInstance("com.sun.star.drawing.TableShape")
pg3.add(tbl)
tbl.Position = Point(1500, 3800)
tbl.Size = Size(24000, 6000)
tbl.Name = "check_table"
model = tbl.Model
model.Rows.insertByIndex(0, 3)
model.Columns.insertByIndex(0, 2)
for c in range(3):
    model.Columns.getByIndex(c).Width = 8000
for r in range(4):
    model.Rows.getByIndex(r).Height = 1500
rows = [[[("Compound", 0)], [("ΔE", 0), ("ST", -33), (" (eV)", 0)], [("k", 0), ("ISC", -33), (" (s", 0), ("-1", 33), (")", 0)]],
        [[("PyPy-H", 0)], [("0.42", 0)], [("1.2×10", 0), ("7", 33)]],
        [[("PyPy-Br", 0)], [("0.38", 0)], [("4.5×10", 0), ("8", 33)]],
        [[("H", 0), ("2", -33), ("O", 0)], [("0.35", 0)], [("2.1×10", 0), ("9", 33)]]]
for r, row in enumerate(rows):
    for c, parts in enumerate(row):
        cell = model.getCellByPosition(c, r)
        cell.setString("")
        runs(cell.Text if hasattr(cell, "Text") else cell, parts, 18)

# ---- measure where Impress puts every baseline (SVG export) and draw the red lines ---------------
svg = os.path.join(prof, "check.svg")
doc.storeToURL(uno.systemPathToFileUrl(svg), (pv("FilterName", "impress_svg_Export"),))
with open(svg, encoding="utf-8") as fh:
    s = fh.read()
starts = {}                       # slide name -> where its drawing starts (master pages are skipped)
for m in re.finditer(r'<g\b[^>]*\bclass="Page"[^>]*>', s):
    nm = re.search(r'ooo:name="([^"]*)"', m.group(0))
    if nm:
        starts[nm.group(1)] = m.start()


def add_line(page, x0, x1, y):
    ln = doc.createInstance("com.sun.star.drawing.LineShape")
    page.add(ln)
    ln.Position = Point(int(x0), int(y))
    ln.Size = Size(int(x1 - x0), 0)
    ln.LineColor = RED
    ln.LineWidth = 10                                  # 0.1 mm
    ln.Name = "baseline"


n_lines = 0
bounds = sorted(starts.values()) + [len(s)]
for k in range(doc.DrawPages.Count):
    page = doc.DrawPages.getByIndex(k)
    if page.Name not in starts:
        print("no drawing found for slide", page.Name)
        continue
    a = starts[page.Name]
    seg = s[a:bounds[bounds.index(a) + 1]]
    for g in re.finditer(r'<rect class="BoundingBox"[^>]*\sx="(-?\d+)"\s+y="(-?\d+)"\s+width="(\d+)"\s+height="(\d+)"', seg):
        bx, bw = int(g.group(1)), int(g.group(3))
        nxt = re.search(r'<rect class="BoundingBox"', seg[g.end():])
        block = seg[g.end():g.end() + nxt.start()] if nxt else seg[g.end():]
        ys = set()
        for chunk in re.split(r'<tspan\b[^>]*\bclass="(?:TextParagraph|ListItem)"', block)[1:]:
            ps = re.match(r'[^>]*font-size="(\d+)px"', chunk)
            psize = int(ps.group(1)) if ps else 0
            pos = [(int(tp.group(1)), int(tp.group(3)) if tp.group(3) else psize) for tp in
                   re.finditer(r'<tspan class="TextPosition"(?: x="-?\d+")? y="(-?\d+)"><tspan( font-size="(\d+)px")?'
                               r'(?![^>]*BulletPlaceholder)', chunk)]
            if pos:
                top = max(sz for _, sz in pos)
                ys.update(y for y, sz in pos if sz >= 0.9 * top)      # raised / lowered text is smaller
        for y in sorted(ys):
            add_line(page, bx, bx + bw, y)
            n_lines += 1
        for b in re.finditer(r'<g transform="translate\((-?\d+),(-?\d+)\)"[^>]*>\s*<use transform="scale\((\d+),\d+\)"', block):
            x, y, sc = int(b.group(1)), int(b.group(2)), int(b.group(3))
            add_line(page, x - sc * 0.2, x + sc * 0.8, y)                 # under the bullet
            n_lines += 1

doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
try:
    proc.wait(timeout=60)
except subprocess.TimeoutExpired:
    proc.kill()
print("written", OUT, "with", n_lines, "baseline marks")

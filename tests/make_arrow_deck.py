#!/usr/bin/env python3
"""Arrows as a chemist draws them in Impress: reaction arrows with reagents written above them, a
dashed arrow, equilibrium arrows, a hairline arrow with big heads, a coloured and a half-transparent
arrow, curved ('curly') arrows drawn with the curve tool, a polyline arrow, an arc with an arrowhead,
an arrow inside a group, and arrows whose heads PowerPoint can match exactly.
Honours env SOFFICE and UNO_PORT.  Usage: make_arrow_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
from com.sun.star.drawing import PolyPolygonBezierCoords, LineDash
from com.sun.star.drawing.PolygonFlags import NORMAL, CONTROL
from com.sun.star.drawing.LineStyle import DASH
from com.sun.star.drawing.DashStyle import RECT
from com.sun.star.drawing.CircleKind import ARC
OUT = os.path.abspath(sys.argv[1])


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = int(os.environ.get("UNO_PORT", "2331"))
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), "-env:UserInstallation=file://" + prof, "--headless",
                         "--invisible", "--norestore", "--accept=socket,host=127.0.0.1,port=%d;urp;" % port],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(120):
    try:
        ctx = res.resolve("uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port); break
    except Exception:
        time.sleep(0.5)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pages = doc.DrawPages
pages.insertNewByIndex(0)
pg1, pg2 = pages.getByIndex(0), pages.getByIndex(1)
pg1.Layout = 20; pg2.Layout = 20
NAVY = 0x1F3864

# the arrowhead outlines of LibreOffice's own list
table = doc.createInstance("com.sun.star.drawing.MarkerTable")
for nm, pts in {"Arrow": [(10, 0), (0, 30), (20, 30)],
                "Line Arrow": [(561, 0), (1122, 2100), (1080, 2243), (561, 380), (42, 2243), (0, 2100)]}.items():
    pp = PolyPolygonBezierCoords()
    pp.Coordinates = (tuple(Point(x, y) for x, y in pts),)
    pp.Flags = (tuple(NORMAL for _ in pts),)
    if table.hasByName(nm):
        table.replaceByName(nm, pp)
    else:
        table.insertByName(nm, pp)


def line(pg, name, x, y, w, h, lw=35, end="Arrow", ew=300, start=None, sw=300, color=NAVY):
    ln = doc.createInstance("com.sun.star.drawing.LineShape"); pg.add(ln)
    ln.Position = Point(x, y); ln.Size = Size(w, h)
    ln.LineColor = color; ln.LineWidth = lw
    if end:
        ln.LineEndName = end; ln.LineEndWidth = ew
    if start:
        ln.LineStartName = start; ln.LineStartWidth = sw
    ln.Name = name
    return ln


def text(pg, name, x, y, w, h, s, size=14):
    t = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(t)
    t.Position = Point(x, y); t.Size = Size(w, h)
    t.TextAutoGrowHeight = False
    t.setString(s)
    cur = t.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
    cur.CharFontName = "DejaVu Sans"; cur.CharHeight = size; cur.CharColor = 0
    t.Name = name
    return t


def curve(pg, name, pts, flags, lw=35, ew=300, kind="OpenBezierShape", start=None):
    c = doc.createInstance("com.sun.star.drawing." + kind); pg.add(c)
    pp = PolyPolygonBezierCoords()
    pp.Coordinates = (tuple(Point(x, y) for x, y in pts),)
    pp.Flags = (tuple(flags),)
    c.PolyPolygonBezier = pp
    c.LineColor = NAVY; c.LineWidth = lw
    c.LineEndName = "Arrow"; c.LineEndWidth = ew
    if start:
        c.LineStartName = start; c.LineStartWidth = ew
    c.Name = name
    return c


# ---- slide 1: a reaction scheme ----
text(pg1, "reactant", 800, 1500, 4200, 1200, "CH3COOH")
line(pg1, "arrow_reaction", 5200, 2100, 5000, 0, lw=35, ew=350)
text(pg1, "reagent", 5400, 1000, 4600, 900, "EtOH, H2SO4", size=11)
text(pg1, "product", 10400, 1500, 5200, 1200, "CH3COOEt")
line(pg1, "arrow_dashed", 16000, 2100, 5000, 0, lw=50, ew=400).LineStyle = DASH
d = LineDash(); d.Style = RECT; d.Dots = 0; d.DotLen = 0; d.Dashes = 1; d.DashLen = 300; d.Distance = 200
pg1.getByIndex(pg1.Count - 1).LineDash = d
line(pg1, "equilibrium_forward", 5200, 4200, 5000, 0, lw=35, end="Line Arrow", ew=350)
line(pg1, "equilibrium_back", 5200, 4700, 5000, 0, lw=35, end=None, start="Line Arrow", sw=350)
line(pg1, "arrow_hairline", 16000, 4400, 5000, 0, lw=0, ew=500, start="Arrow", sw=200)
line(pg1, "arrow_red", 800, 6500, 4500, 2500, lw=70, ew=450, color=0xC00000)
line(pg1, "arrow_transparent", 6500, 6500, 4500, 0, lw=100, ew=600).LineTransparence = 40
# a curly arrow (curve tool) and a polyline arrow
curve(pg1, "curly_arrow", [(12000, 9000), (12500, 6200), (16500, 6200), (17000, 8600)],
      [NORMAL, CONTROL, CONTROL, NORMAL], lw=35, ew=350)
curve(pg1, "curly_two_heads", [(18000, 9200), (19000, 6800), (22500, 6800), (23500, 9200)],
      [NORMAL, CONTROL, CONTROL, NORMAL], lw=50, ew=300, start="Arrow")
pl = doc.createInstance("com.sun.star.drawing.PolyLineShape"); pg1.add(pl)
pl.PolyPolygon = ((Point(800, 10500), Point(3800, 10500), Point(3800, 13000), Point(7000, 13000)),)
pl.LineColor = NAVY; pl.LineWidth = 35; pl.LineEndName = "Arrow"; pl.LineEndWidth = 350; pl.Name = "polyline_arrow"
arc = doc.createInstance("com.sun.star.drawing.EllipseShape"); pg1.add(arc)
arc.Position = Point(9000, 10200); arc.Size = Size(4000, 4000)
arc.CircleKind = ARC; arc.CircleStartAngle = 0; arc.CircleEndAngle = 27000
arc.LineColor = NAVY; arc.LineWidth = 35; arc.LineEndName = "Arrow"; arc.LineEndWidth = 350; arc.Name = "arc_arrow"
# an arrow grouped with its label
g_line = line(pg1, "grouped_arrow", 15500, 12500, 5000, 0, lw=35, ew=450)
g_text = text(pg1, "grouped_label", 15500, 11300, 5000, 900, "heat", size=11)
coll = ctx.ServiceManager.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", ctx)
coll.add(g_line); coll.add(g_text)
grp = pg1.group(coll); grp.Name = "arrow_group"

# ---- slide 2: heads PowerPoint can match (width 3 x line width), and a long vertical arrow ----
line(pg2, "arrow_pp_medium", 1500, 2000, 6000, 0, lw=106, ew=318)
line(pg2, "arrow_pp_large", 1500, 4500, 6000, 0, lw=106, ew=530)
line(pg2, "arrow_vertical", 12000, 1500, 0, 8000, lw=35, ew=400)
line(pg2, "arrow_slanted_up", 14000, 9500, 7000, -6000, lw=50, ew=250)
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
try:
    proc.wait(timeout=30)
except Exception:
    proc.kill()
print("written", OUT)

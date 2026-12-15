#!/usr/bin/env python3
"""Connectors glued to shapes of several kinds, and lines with arrowheads of many sizes.
Slide 1: standard (elbow), straight and curved connectors between rectangles, ellipses, a triangle,
a diamond, a rounded rectangle, a star and a hexagon, glued to different glue points.
Slide 2: lines with 'Arrow', 'Line Arrow', 'Arrow concave', 'Circle' and 'Square 45' ends at several
arrowhead widths and line widths.  Honours env SOFFICE and UNO_PORT.
Usage: make_connector_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = int(os.environ.get("UNO_PORT", "2321"))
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


def shape(pg, kind, name, x, y, w, h, text=""):
    s = doc.createInstance("com.sun.star.drawing.CustomShape"); pg.add(s)
    s.Position = Point(x, y); s.Size = Size(w, h)
    geo = [g for g in s.CustomShapeGeometry if g.Name != "Type"] + [pv("Type", kind)]
    s.CustomShapeGeometry = tuple(geo)
    s.FillColor = 0xDDE6F0; s.LineColor = 0x1F3864; s.Name = name
    if text:
        s.setString(text)
        cur = s.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
        cur.CharFontName = "DejaVu Sans"; cur.CharHeight = 12; cur.CharColor = 0
    return s


def connect(pg, name, a, ga, b, gb, kind):
    from com.sun.star.drawing.ConnectorType import STANDARD, LINE, CURVE, LINES
    c = doc.createInstance("com.sun.star.drawing.ConnectorShape"); pg.add(c)
    c.StartShape = a; c.StartGluePointIndex = ga
    c.EndShape = b; c.EndGluePointIndex = gb
    c.EdgeKind = {"standard": STANDARD, "line": LINE, "curve": CURVE, "lines": LINES}[kind]
    c.LineColor = 0x1F3864; c.LineWidth = 35; c.Name = name
    c.LineEndName = "Arrow"; c.LineEndWidth = 300
    return c


# ---- slide 1: connectors (glue points 0 top, 1 right, 2 bottom, 3 left) ----
r1 = shape(pg1, "rectangle", "box_a", 1000, 1500, 5000, 2000, "Reactant")
e1 = shape(pg1, "ellipse", "oval_b", 9000, 1000, 5000, 3000, "Intermediate")
t1 = shape(pg1, "isosceles-triangle", "triangle_c", 17000, 1000, 4000, 3500)
d1 = shape(pg1, "flowchart-decision", "diamond_d", 1000, 7000, 5000, 3500)
q1 = shape(pg1, "round-rectangle", "rounded_e", 9000, 8000, 5000, 2000, "Product")
s1 = shape(pg1, "star5", "star_f", 17000, 7000, 4000, 4000)
h1 = shape(pg1, "hexagon", "hexagon_g", 22500, 11500, 4000, 3000)
connect(pg1, "c_rect_ellipse", r1, 1, e1, 3, "standard")
connect(pg1, "c_ellipse_triangle", e1, 1, t1, 3, "line")
connect(pg1, "c_rect_diamond", r1, 2, d1, 0, "standard")
connect(pg1, "c_ellipse_rounded", e1, 2, q1, 0, "curve")
connect(pg1, "c_diamond_rounded", d1, 1, q1, 3, "lines")
connect(pg1, "c_rounded_star", q1, 1, s1, 3, "standard")
connect(pg1, "c_star_hexagon", s1, 2, h1, 3, "standard")
connect(pg1, "c_triangle_star", t1, 2, s1, 0, "line")

# ---- slide 2: arrowheads (markers named as in LibreOffice's own list, outlines like it) ----
import math
from com.sun.star.drawing import PolyPolygonBezierCoords
from com.sun.star.drawing.PolygonFlags import NORMAL
MARKERS = {"Arrow": [(10, 0), (0, 30), (20, 30)],
           "Line Arrow": [(561, 0), (1122, 2100), (1080, 2243), (561, 380), (42, 2243), (0, 2100)],
           "Arrow concave": [(564, 0), (1131, 1580), (1013, 1491), (564, 1350), (114, 1495), (0, 1580)],
           "Circle": [(int(565 + 565 * math.sin(k * math.pi / 16)), int(565 - 565 * math.cos(k * math.pi / 16)))
                      for k in range(32)],
           "Square 45": [(0, 564), (564, 1131), (1131, 564), (564, 0)]}
table = doc.createInstance("com.sun.star.drawing.MarkerTable")
for nm, pts in MARKERS.items():
    pp = PolyPolygonBezierCoords()
    pp.Coordinates = (tuple(Point(x, y) for x, y in pts),)
    pp.Flags = (tuple(NORMAL for _ in pts),)
    if table.hasByName(nm):
        table.replaceByName(nm, pp)
    else:
        table.insertByName(nm, pp)
ENDS = [("Arrow", 200), ("Arrow", 300), ("Arrow", 450), ("Line Arrow", 300), ("Arrow concave", 350),
        ("Circle", 250), ("Square 45", 300)]
WIDTHS = [0, 35, 100, 200]
for row, (end, ew) in enumerate(ENDS):
    for col, lw in enumerate(WIDTHS):
        ln = doc.createInstance("com.sun.star.drawing.LineShape"); pg2.add(ln)
        ln.Position = Point(1500 + col * 6500, 1200 + row * 2500); ln.Size = Size(5000, 0)
        ln.LineColor = 0x1F3864; ln.LineWidth = lw
        ln.LineEndName = end; ln.LineEndWidth = ew
        if row % 2:
            ln.LineStartName = end; ln.LineStartWidth = ew
        ln.Name = "arrow_%s_%d_w%d" % (end.replace(" ", ""), ew, lw)
# a slanted one and a polyline
ln = doc.createInstance("com.sun.star.drawing.LineShape"); pg2.add(ln)
ln.Position = Point(1500, 18500); ln.Size = Size(6000, -1200)
ln.LineColor = 0x1F3864; ln.LineWidth = 50; ln.LineEndName = "Arrow"; ln.LineEndWidth = 400
ln.Name = "arrow_slanted"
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

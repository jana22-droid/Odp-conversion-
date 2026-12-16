#!/usr/bin/env python3
"""Rotated and flipped objects of every kind, made the way Impress's own commands make them
(rotation property; Flip Vertically / Flip Horizontally through the dispatcher), and auto-growing
text boxes anchored top / middle / bottom.  Honours env SOFFICE and UNO_PORT.
Slide 1: rotated 90 deg; slide 2: rotated 270 deg; slide 3: flipped up-down; slide 4: flipped
left-right; slide 5: rotated 90 deg and flipped up-down; slide 6: rotated 180 deg; slide 7: text boxes.
Usage: make_transform_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
from com.sun.star.drawing.PolygonFlags import NORMAL, CONTROL

OUT = os.path.abspath(sys.argv[1])
HERE = os.path.dirname(os.path.abspath(__file__))


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = int(os.environ.get("UNO_PORT", "2361"))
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
smgr = ctx.ServiceManager
desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
disp = smgr.createInstanceWithContext("com.sun.star.frame.DispatchHelper", ctx)
ctrl = doc.CurrentController
frame = ctrl.Frame
pages = doc.DrawPages
while pages.Count < 7:
    pages.insertNewByIndex(pages.Count - 1)


def text(s, t, size=14, font="DejaVu Sans"):
    s.setString(t)
    cur = s.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
    cur.CharFontName = font; cur.CharHeight = size; cur.CharColor = 0


def make(pg, kind, x, y, w, h, name):
    """One object of the given kind with its box at (x, y, w, h) 1/100 mm."""
    if kind == "rect":
        s = doc.createInstance("com.sun.star.drawing.RectangleShape"); pg.add(s)
        s.Position = Point(x, y); s.Size = Size(w, h); text(s, "Rect")
    elif kind == "ellipse":
        s = doc.createInstance("com.sun.star.drawing.EllipseShape"); pg.add(s)
        s.Position = Point(x, y); s.Size = Size(w, h)
    elif kind in ("arrow", "brace", "triangle"):
        s = doc.createInstance("com.sun.star.drawing.CustomShape"); pg.add(s)
        s.Position = Point(x, y); s.Size = Size(w, h)
        geo = [g for g in s.CustomShapeGeometry if g.Name != "Type"]
        s.CustomShapeGeometry = tuple(geo + [pv("Type", {"arrow": "right-arrow", "brace": "left-brace",
                                                         "triangle": "right-triangle"}[kind])])
        if kind == "arrow":
            text(s, "A to B", 12)
    elif kind == "textbox":
        s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
        s.Position = Point(x, y); s.Size = Size(w, h)
        s.TextAutoGrowHeight = True
        text(s, "Text box that is rotated", 14)
    elif kind in ("polygon", "polyline", "bezier"):
        cls = {"polygon": "PolyPolygonShape", "polyline": "PolyLineShape", "bezier": "OpenBezierShape"}[kind]
        s = doc.createInstance("com.sun.star.drawing." + cls); pg.add(s)
        if kind == "bezier":
            pts = ((Point(x, y + h), Point(x + w // 3, y - h // 3), Point(x + 2 * w // 3, y + h + h // 3),
                    Point(x + w, y)),)
            flags = ((NORMAL, CONTROL, CONTROL, NORMAL),)
            st = uno.createUnoStruct("com.sun.star.drawing.PolyPolygonBezierCoords")
            st.Coordinates = pts; st.Flags = flags
            s.PolyPolygonBezier = st
        else:
            pts = ((Point(x, y + h), Point(x + w // 2, y), Point(x + w, y + h // 2), Point(x + w // 3, y + h)),)
            s.PolyPolygon = pts
    elif kind == "picture":
        s = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); pg.add(s)
        gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
        s.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(HERE, "assets", "grid.png"))),))
        s.Position = Point(x, y); s.Size = Size(w, h)
    s.Name = name
    if hasattr(s, "LineColor"):
        try:
            s.LineColor = 0x1F3864
            if kind not in ("polyline", "bezier", "picture"):
                s.FillColor = 0xDDE6F0
        except Exception:
            pass
    return s


KINDS = ["rect", "ellipse", "arrow", "brace", "triangle", "textbox", "polygon", "polyline", "bezier", "picture"]
SLIDES = [("rot90", 9000, None), ("rot270", 27000, None), ("flipV", 0, "FlipVertical"),
          ("flipH", 0, "FlipHorizontal"), ("rot90flipV", 9000, "FlipVertical"), ("rot180", 18000, None)]
for si, (tag, angle, flip) in enumerate(SLIDES):
    pg = pages.getByIndex(si)
    ctrl.setCurrentPage(pg)
    for k, kind in enumerate(KINDS):
        col, row = k % 5, k // 5
        w, h = (2000, 2000) if kind == "brace" else (4400, 2400)
        if kind == "brace":
            w, h = 1200, 3600
        s = make(pg, kind, 1200 + col * 5400, 2000 + row * 6400, w, h, "%s_%s" % (kind, tag))
        if angle:
            s.RotateAngle = angle
        if flip:
            ctrl.select(s)
            disp.executeDispatch(frame, ".uno:" + flip, "", 0, ())

# slide 7: auto-growing text boxes, anchored top, middle and bottom, and one that grows sideways
pg = pages.getByIndex(6)
from com.sun.star.drawing.TextVerticalAdjust import TOP, CENTER, BOTTOM
for k, (adj, nm) in enumerate(((TOP, "top"), (CENTER, "middle"), (BOTTOM, "bottom"))):
    s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
    s.Position = Point(1200 + k * 8600, 2000); s.Size = Size(7800, 1000)
    s.TextAutoGrowHeight = True; s.TextVerticalAdjust = adj
    text(s, "Auto-growing box anchored %s, with enough words to wrap onto a second and a third line" % nm, 18)
    s.Name = "grow_" + nm
s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
s.Position = Point(1200, 9000); s.Size = Size(3000, 1000)
s.TextAutoGrowHeight = True; s.TextAutoGrowWidth = True; s.TextWordWrap = False
text(s, "Grows sideways", 18); s.Name = "grow_wide"
# axis labels: auto-growing text boxes turned a quarter turn either way
for k, (ang, nm) in enumerate(((9000, "label_rot90"), (27000, "label_rot270"))):
    s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
    s.Position = Point(9000 + k * 5000, 9000); s.Size = Size(5000, 800)
    s.TextAutoGrowHeight = True
    text(s, "Absorbance (a.u.) at 450 nm, %s" % nm, 16)
    s.RotateAngle = ang; s.Name = nm
# a custom shape with text (Impress grows these unless told otherwise)
s = doc.createInstance("com.sun.star.drawing.CustomShape"); pg.add(s)
s.Position = Point(19000, 9000); s.Size = Size(6000, 1000)
geo = [g for g in s.CustomShapeGeometry if g.Name != "Type"]
s.CustomShapeGeometry = tuple(geo + [pv("Type", "rectangle")])
text(s, "A rectangle whose text needs three lines of room in Impress", 16)
s.FillColor = 0xDDE6F0; s.Name = "shape_text"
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

# As files from other programs or older sessions are: boxes stored with an outdated height, and
# some without any auto-grow setting (Impress then grows them all the same).
import re, zipfile, shutil
tmp = OUT + ".tmp"
with zipfile.ZipFile(OUT) as zin, zipfile.ZipFile(tmp, "w") as zout:
    for it in zin.infolist():
        data = zin.read(it.filename)
        if it.filename == "content.xml":
            c = data.decode("utf-8")

            def restyle(c, name, drop_grow):
                m = re.search(r'<draw:[\w-]+ [^>]*draw:name="%s"[^>]*>' % name, c)
                tag = m.group(0)
                sn = re.search(r'draw:style-name="([^"]+)"', tag).group(1)
                st = re.search(r'<style:style style:name="%s".*?</style:style>' % sn, c, re.S).group(0)
                new_sn = sn + "_" + name
                st2 = st.replace('style:name="%s"' % sn, 'style:name="%s"' % new_sn, 1)
                if drop_grow:
                    st2 = re.sub(r'\s*draw:auto-grow-height="[^"]*"', "", st2)
                c = c.replace(st, st + st2, 1)
                tag2 = tag.replace('draw:style-name="%s"' % sn, 'draw:style-name="%s"' % new_sn)
                tag2 = re.sub(r'svg:height="[^"]*"', 'svg:height="0.6cm"', tag2)
                return c.replace(tag, tag2, 1)
            c = restyle(c, "grow_top", True)          # no auto-grow setting, outdated height
            c = restyle(c, "grow_middle", False)      # auto-grow set, outdated height
            c = restyle(c, "shape_text", True)
            c = restyle(c, "label_rot90", False)
            c = restyle(c, "label_rot270", True)
            data = c.encode("utf-8")
        zout.writestr(it, data)
shutil.move(tmp, OUT)
print("written", OUT)

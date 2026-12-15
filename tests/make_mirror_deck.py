#!/usr/bin/env python3
"""Mirrored custom shapes with text (arrows, triangles, callouts, chevron, document): each type
plain, mirrored left-right and mirrored up-down.  Honours env SOFFICE and UNO_PORT.
Usage: make_mirror_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])
TYPES = ["right-arrow", "isosceles-triangle", "pentagon-right", "round-rectangular-callout",
         "right-triangle", "chevron", "up-arrow-callout", "flowchart-document"]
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
for si in range(2):
    if si:
        pages.insertNewByIndex(0)
    pg = pages.getByIndex(si); pg.Layout = 20
    for k, t in enumerate(TYPES[si * 4:si * 4 + 4]):
        for m, (mx, my) in enumerate(((False, False), (True, False), (False, True))):
            s = doc.createInstance("com.sun.star.drawing.CustomShape"); pg.add(s)
            s.Position = Point(800 + m * 9000, 600 + k * 3800); s.Size = Size(7600, 3200)
            geo = list(s.CustomShapeGeometry)
            geo = [g for g in geo if g.Name not in ("Type", "MirroredX", "MirroredY")]
            geo += [pv("Type", t), pv("MirroredX", mx), pv("MirroredY", my)]
            s.CustomShapeGeometry = tuple(geo)
            s.FillColor = 0xDDE6F0; s.LineColor = 0x1F3864
            s.Name = "%s_%s" % (t, ("plain", "mirrorX", "mirrorY")[m])
            s.setString("Text in %s %s" % (t, ("", "X", "Y")[m]))
            cur = s.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
            cur.CharFontName = "DejaVu Sans"; cur.CharHeight = 12; cur.CharColor = 0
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

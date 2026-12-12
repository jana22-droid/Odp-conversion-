#!/usr/bin/env python3
"""40-slide deck resembling a real talk. Usage: make_big_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1]); ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
prof = tempfile.mkdtemp(); port = 2341
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--invisible", "--norestore",
                         f"--accept=socket,host=127.0.0.1,port={port};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext(); res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
pages = doc.DrawPages
fonts = ["Liberation Sans", "DejaVu Sans", "Carlito", "Fira Sans"]
for i in range(40):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    pg = pages.getByIndex(i); pg.Layout = 1
    pg.getByIndex(0).setString("Slide %d: excited-state dynamics" % (i + 1))
    pg.getByIndex(1).setString("Point one about S1/T1 gaps\nPoint two: SOC matrix elements\nPoint three with a longer sentence that wraps onto a second line in the placeholder")
    s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
    s.Position = Point(15000, 9000); s.Size = Size(11000, 3000); s.TextAutoGrowHeight = True
    s.setString("Caption for figure %d, set in %s with two lines of text." % (i + 1, fonts[i % 4]))
    c = s.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharFontName = fonts[i % 4]; c.CharHeight = 16
    g = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); pg.add(g)
    g.Position = Point(2000, 9500); g.Size = Size(8000, 5000)
    g.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(ASSETS, "grid.png"))),))
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT)

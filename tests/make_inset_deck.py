#!/usr/bin/env python3
"""Text boxes with zero padding at large sizes, various anchors, bordered and borderless."""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
prof = tempfile.mkdtemp(); port = 2361
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--invisible", "--norestore",
                         f"--accept=socket,host=127.0.0.1,port={port};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pg = doc.DrawPages.getByIndex(0); pg.Layout = 20
specs = [("TOP", 1000, 1000, "Liberation Serif", 40, False), ("TOP2", 1000, 5000, "DejaVu Serif", 36, False),
         ("CENTER", 14000, 1000, "Liberation Sans", 40, False), ("BOTTOM", 14000, 5000, "DejaVu Sans", 32, False),
         ("BORDERED", 1000, 10000, "Liberation Sans", 40, True), ("TWO LINES of a longer title text", 14000, 10000, "Abyssinica SIL", 30, False)]
VA = {"TOP": "TOP", "TOP2": "TOP", "CENTER": "CENTER", "BOTTOM": "BOTTOM"}
for txt, x, y, font, size, border in specs:
    t = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(t)
    t.Position = Point(x, y); t.Size = Size(12000, 3500); t.TextAutoGrowHeight = False
    t.setString(txt); t.Name = "box_" + txt.split()[0].lower()
    c = t.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharFontName = font; c.CharHeight = size
    t.TextUpperDistance = 0; t.TextLowerDistance = 0; t.TextLeftDistance = 0; t.TextRightDistance = 0
    t.TextVerticalAdjust = uno.Enum("com.sun.star.drawing.TextVerticalAdjust", VA.get(txt.split()[0], "TOP"))
    if border:
        t.LineStyle = uno.Enum("com.sun.star.drawing.LineStyle", "SOLID"); t.LineColor = 0x333333
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT)

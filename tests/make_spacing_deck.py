#!/usr/bin/env python3
"""Deck for calibrating line pitch: one text box per font, 6 lines (paragraphs) each.
Usage: make_spacing_deck.py OUT.odp [spacing_percent] [para_before_cm] [para_after_cm]"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])
SP = int(sys.argv[2]) if len(sys.argv) > 2 else 100
BEF = float(sys.argv[3]) if len(sys.argv) > 3 else 0.0
AFT = float(sys.argv[4]) if len(sys.argv) > 4 else 0.0
FONTS = ["Liberation Sans", "DejaVu Sans", "Fira Sans", "Carlito", "Liberation Serif", "Inter"]

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
prof = tempfile.mkdtemp(); port = 2311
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
for i, f in enumerate(FONTS):
    s = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
    s.Position = Point(500 + i * 4500, 500); s.Size = Size(4300, 12000); s.TextAutoGrowHeight = False
    s.Name = "f%d" % i
    s.setString("\n".join("%s L%d" % (f.split()[0][:7], k) for k in range(6)))
    cur = s.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
    cur.CharFontName = f; cur.CharHeight = 20
    ls = uno.createUnoStruct("com.sun.star.style.LineSpacing"); ls.Mode = 0; ls.Height = SP
    cur.ParaLineSpacing = ls
    cur.ParaTopMargin = int(BEF * 1000); cur.ParaBottomMargin = int(AFT * 1000)
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT)

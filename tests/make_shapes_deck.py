#!/usr/bin/env python3
"""One custom shape per slide (wide, with text) to survey LibreOffice's PPTX export of shapes.
Usage: make_shapes_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])
TYPES = ["rectangle", "round-rectangle", "ellipse", "circle", "isosceles-triangle", "right-triangle", "diamond",
         "parallelogram", "trapezoid", "pentagon", "hexagon", "octagon", "cross", "can", "cube", "frame",
         "ring", "block-arc", "smiley", "sun", "moon", "heart", "lightning", "star4", "star5", "star8",
         "right-arrow", "left-arrow", "up-arrow", "down-arrow", "left-right-arrow", "up-down-arrow",
         "chevron", "pentagon-right", "circular-arrow", "flowchart-process", "flowchart-decision",
         "flowchart-terminator", "flowchart-alternate-process", "flowchart-document", "flowchart-data",
         "rectangular-callout", "round-rectangular-callout", "round-callout", "cloud-callout",
         "line-callout-1", "brace-pair", "bracket-pair", "left-brace", "quad-bevel", "paper", "forbidden",
         "puzzle", "octagon-bevel", "vertical-scroll", "horizontal-scroll", "mso-spt100", "col-60da8460",
         "rectangle-wide", "round-rectangle-square"]
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
prof = tempfile.mkdtemp(); port = 2361
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--invisible", "--norestore",
                         f"--accept=socket,host=127.0.0.1,port={port};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext(); res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pages = doc.DrawPages
names = []
for i, t in enumerate(TYPES):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    pg = pages.getByIndex(i); pg.Layout = 20
    s = doc.createInstance("com.sun.star.drawing.CustomShape"); pg.add(s)
    real = t
    w, h = 16000, 5000
    if t == "rectangle-wide":
        real, w, h = "round-rectangle", 22000, 2500
    if t == "round-rectangle-square":
        real, w, h = "round-rectangle", 8000, 8000
    s.Position = Point(3000, 3000); s.Size = Size(w, h); s.Name = "shape_" + t
    s.CustomShapeGeometry = (pv("Type", real),)
    s.TextAutoGrowHeight = False
    s.FillColor = 0x729FCF
    s.setString("X")
    names.append(t)
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT, len(names))

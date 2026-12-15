#!/usr/bin/env python3
"""Equations as a chemist writes them in Impress (Insert > Object > Formula): Arrhenius, Gibbs, a rate
law, Nernst, a sum, a square root, an integral, an operator with a hat, and a formula whose frame was
enlarged.  Each frame keeps the size Impress gives the formula, as when it is inserted by hand.  Slide 2
puts formulas next to text and on a dark background.  Honours env SOFFICE and UNO_PORT.
Usage: make_equation_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = int(os.environ.get("UNO_PORT", "2351"))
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


def formula(pg, name, x, y, f, size=None, grow=1.0):
    """A formula frame at (x, y) with the size Impress lays the formula out at (times grow)."""
    s = doc.createInstance("com.sun.star.drawing.OLE2Shape"); pg.add(s)
    s.CLSID = "078B7ABA-54FC-457F-8551-6147e776a997"
    s.Position = Point(x, y); s.Name = name
    m = s.Model
    m.Formula = f
    if size:
        m.BaseFontHeight = size
    m.Formula = f                              # laid out again at the new size
    va = s.VisibleArea                         # the formula's own size (1/100 mm)
    w, h = va.Width, va.Height
    if not (0 < w < 26000 and 0 < h < 14000):
        w, h = 6000, 1500
    s.Size = Size(int(w * grow), int(h * grow))
    s.Position = Point(x, y)
    return s


def text(pg, name, x, y, w, h, s, size=18, color=0):
    t = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(t)
    t.Position = Point(x, y); t.Size = Size(w, h)
    t.TextAutoGrowHeight = False
    t.setString(s)
    cur = t.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
    cur.CharFontName = "DejaVu Sans"; cur.CharHeight = size; cur.CharColor = color
    t.Name = name
    return t


formula(pg1, "arrhenius", 1500, 1200, "k = A e^{-E_a / RT}", size=18)
formula(pg1, "gibbs", 14500, 1200, "%DELTA G = %DELTA H - T %DELTA S", size=18)
formula(pg1, "rate_law", 1500, 4000, "{d[A]} over {dt} = -k [A]^2", size=18)
formula(pg1, "nernst", 14500, 4000, "E = E^0 - {RT} over {nF} ln Q", size=18)
formula(pg1, "sum", 1500, 7500, "N = sum from{i=1} to{n} n_i", size=18)
formula(pg1, "de_broglie", 14500, 7500, "%lambda = h over sqrt{2 m E}", size=18)
formula(pg1, "integral", 1500, 11500, "int from 0 to infinity e^{-x^2} dx = {sqrt{%pi}} over 2", size=18)
formula(pg1, "schroedinger", 14500, 11500, "hat H %psi = E %psi", size=24)

text(pg2, "label", 1500, 1500, 12000, 1500, "The rate constant follows")
formula(pg2, "arrhenius_big", 1500, 3200, "k = A e^{-E_a / RT}", size=18, grow=1.6)
bg = doc.createInstance("com.sun.star.drawing.RectangleShape"); pg2.add(bg)
bg.Position = Point(14000, 9000); bg.Size = Size(12000, 5500); bg.FillColor = 0xDDE6F0; bg.LineStyle = 0
bg.Name = "panel"
formula(pg2, "on_panel", 15000, 10500, "K_{eq} = {[C][D]} over {[A][B]}", size=20)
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

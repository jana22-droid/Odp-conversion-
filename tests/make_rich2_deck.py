#!/usr/bin/env python3
"""Second rich deck: header/footer fields, numbered and bulleted lists in placeholders,
default-design table, arrows, rotated text box, no-wrap custom shape, overflowing autofit box.
Usage: make_rich2_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = 2359
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--invisible", "--norestore",
                         f"--accept=socket,host=127.0.0.1,port={port};urp;"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pages = doc.DrawPages


def page(i):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    return pages.getByIndex(i)


def footer(pg):
    pg.IsFooterVisible = True; pg.FooterText = "K. J. Sai - Student Seminar"
    pg.IsPageNumberVisible = True
    pg.IsDateTimeVisible = True; pg.IsDateTimeFixed = True; pg.DateTimeText = "12 December 2026"


# slide 1: title + content with numbered list (outline placeholder)
p0 = page(0); p0.Layout = 1; footer(p0)
p0.getByIndex(0).setString("Outline of the talk")
body = p0.getByIndex(1)
items = ["Introduction to ESIPT", "Computational methods", "Spin-orbit coupling results", "Conclusions"]
body.setString("\n".join(items))
rules = body.NumberingRules
props = list(rules.getByIndex(0)); d = {p.Name: p for p in props}
d["NumberingType"].Value = 4
if "Suffix" in d:
    d["Suffix"].Value = "."
uno.invoke(rules, "replaceByIndex", (0, uno.Any("[]com.sun.star.beans.PropertyValue", tuple(props))))
body.NumberingRules = rules
en = body.Text.createEnumeration()
while en.hasMoreElements():
    en.nextElement().NumberingIsNumber = True

# slide 2: default-design table + arrows + rotated text box
p1 = page(1); p1.Layout = 19; footer(p1)
p1.getByIndex(0).setString("Data and schemes")
tbl = doc.createInstance("com.sun.star.drawing.TableShape"); p1.add(tbl)
tbl.Position = Point(1500, 4000); tbl.Size = Size(14000, 6000); tbl.Name = "plain_table"
m = tbl.Model; m.Rows.insertByIndex(0, 3); m.Columns.insertByIndex(0, 2)
for c_ in range(3):
    m.Columns.getByIndex(c_).Width = 4500
for r in range(4):
    for c in range(3):
        m.getCellByPosition(c, r).setString(["State", "E (eV)", "f"][c] if r == 0 else
                                            ["S%d" % r, "%.2f" % (2.8 + r * 0.31), "%.3f" % (0.1 * r)][c])
ln = doc.createInstance("com.sun.star.drawing.LineShape"); p1.add(ln)
ln.Position = Point(17000, 5000); ln.Size = Size(5000, 2000); ln.Name = "arrow"
ln.LineEndName = "Arrow"; ln.LineEndWidth = 400; ln.LineWidth = 60; ln.LineColor = 0x203864
tb = doc.createInstance("com.sun.star.drawing.TextShape"); p1.add(tb)
tb.Position = Point(23500, 4000); tb.Size = Size(5000, 1200); tb.TextAutoGrowHeight = False
tb.setString("Rotated label"); tb.RotateAngle = 9000; tb.Name = "rotated_label"
c = tb.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharHeight = 20

# slide 3: no-wrap custom shape, overflowing shrink-on-overflow text box, bulleted 2-level list
p2 = page(2); p2.Layout = 20; footer(p2)
cs = doc.createInstance("com.sun.star.drawing.CustomShape"); p2.add(cs)
cs.Position = Point(1000, 1000); cs.Size = Size(5000, 2000); cs.Name = "nowrap_shape"
cs.CustomShapeGeometry = (pv("Type", "round-rectangle"),)
cs.setString("No-wrap shape text that is longer than the shape")
cs.TextAutoGrowHeight = False
cs.TextWordWrap = False
cs.Position = Point(4000, 1000); cs.Size = Size(5000, 2000)
ov = doc.createInstance("com.sun.star.drawing.TextShape"); p2.add(ov)
ov.Position = Point(1000, 4500); ov.Size = Size(9000, 3000); ov.TextAutoGrowHeight = False; ov.Name = "shrink_box"
ov.TextFitToSize = uno.Enum("com.sun.star.drawing.TextFitToSizeType", "AUTOFIT")
ov.setString("This box has much more text than fits. " * 6)
bl = doc.createInstance("com.sun.star.drawing.TextShape"); p2.add(bl)
bl.Position = Point(12000, 1000); bl.Size = Size(14000, 9000); bl.TextAutoGrowHeight = False; bl.Name = "bullets"
lines = [("Main point one", 0), ("detail a", 1), ("detail b with a longer sentence that wraps onto a second line", 1),
         ("Main point two", 0), ("detail c", 1)]
bl.setString("\n".join(t for t, _ in lines))
cu = bl.Text.createTextCursor(); cu.gotoStart(False); cu.gotoEnd(True); cu.CharHeight = 20; cu.CharFontName = "DejaVu Sans"
rules = bl.NumberingRules
for lvl in range(2):
    props = list(rules.getByIndex(lvl)); d = {p.Name: p for p in props}
    d["NumberingType"].Value = 6
    d["BulletChar"].Value = "▪" if lvl == 0 else "–"
    if "BulletFontName" in d:
        d["BulletFontName"].Value = "OpenSymbol"
    d["LeftMargin"].Value = 800 + 900 * lvl
    d["FirstLineOffset"].Value = -800
    uno.invoke(rules, "replaceByIndex", (lvl, uno.Any("[]com.sun.star.beans.PropertyValue", tuple(props))))
bl.NumberingRules = rules
en = bl.Text.createEnumeration(); i = 0
while en.hasMoreElements():
    para = en.nextElement(); para.NumberingIsNumber = True; para.NumberingLevel = lines[i][1]; i += 1

doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT)

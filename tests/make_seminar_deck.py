#!/usr/bin/env python3
"""Seminar-like deck: bullets at 3 levels, numbered list, big table with merges, GIF, JPEG.
Usage: make_seminar_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno, zipfile, re, shutil
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = 2351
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
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)


def page(i):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    return pages.getByIndex(i)


def set_bullets(shape, chars=("●", "–", "»"), numbered=False):
    rules = shape.NumberingRules
    for lvl in range(min(3, rules.Count)):
        props = list(rules.getByIndex(lvl))
        d = {p.Name: p for p in props}
        def put(n, v):
            if n in d:
                d[n].Value = v
            else:
                props.append(pv(n, v))
        if numbered:
            put("NumberingType", 4)          # ARABIC
            put("Suffix", ".")
        else:
            put("NumberingType", 6)          # CHAR_SPECIAL
            put("BulletChar", chars[lvl])
            put("BulletFontName", "OpenSymbol")
        put("LeftMargin", 900 + lvl * 1200)
        put("FirstLineOffset", -900)
        uno.invoke(rules, "replaceByIndex", (lvl, uno.Any("[]com.sun.star.beans.PropertyValue", tuple(props))))
    shape.NumberingRules = rules


# slide 1: title + bulleted outline with 3 levels and paragraph spacing
p0 = page(0); p0.Layout = 1
p0.getByIndex(0).setString("Excited-state proton transfer in pyrrolyl-pyridines")
body = p0.getByIndex(1)
lines = [("Motivation: ESIPT gives large Stokes shifts", 0), ("Fast (fs) proton transfer in S1", 1),
         ("Competes with ISC to T1", 1), ("Heavy atoms change k_ISC", 2),
         ("Methods: TD-DFT / CAM-B3LYP / def2-TZVP", 0), ("SOC matrix elements with PySOC", 1),
         ("Results and outlook", 0)]
body.setString("\n".join(t for t, _ in lines))
set_bullets(body)
en = body.Text.createEnumeration(); i = 0
while en.hasMoreElements():
    para = en.nextElement()
    para.NumberingIsNumber = True
    para.NumberingLevel = lines[i][1]
    i += 1

# slide 2: text box with numbered list + text box with bullets + animated GIF + JPEG
p1 = page(1); p1.Layout = 20
t = doc.createInstance("com.sun.star.drawing.TextShape"); p1.add(t)
t.Position = Point(1000, 1000); t.Size = Size(12000, 5000); t.TextAutoGrowHeight = False
t.setString("Optimise S0 geometry\nVertical excitation\nScan the N-H coordinate\nCompute SOC at each point")
c = t.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharFontName = "Liberation Sans"; c.CharHeight = 20
c.ParaBottomMargin = 200
set_bullets(t, numbered=True)
en = t.Text.createEnumeration()
while en.hasMoreElements():
    en.nextElement().NumberingIsNumber = True
g = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); p1.add(g)
g.Position = Point(15000, 1000); g.Size = Size(9000, 6000); g.Name = "anim_gif"
g.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(ASSETS, "anim.gif"))),))
j = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); p1.add(j)
j.Position = Point(15000, 8000); j.Size = Size(9000, 5900); j.Name = "photo_jpg"
j.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(ASSETS, "photo.jpg"))),))
b = doc.createInstance("com.sun.star.drawing.TextShape"); p1.add(b)
b.Position = Point(1000, 7500); b.Size = Size(12000, 5000); b.TextAutoGrowHeight = False
b.setString("Bulleted text box\nsecond bullet with more words to wrap around the box edge\nthird")
c = b.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharFontName = "DejaVu Sans"; c.CharHeight = 18
c.ParaTopMargin = 250
set_bullets(b)
en = b.Text.createEnumeration()
while en.hasMoreElements():
    en.nextElement().NumberingIsNumber = True

# slide 3: big 12 x 9 table with merged header cells, a vertical merge and empty cells
p2 = page(2); p2.Layout = 20
tbl = doc.createInstance("com.sun.star.drawing.TableShape"); p2.add(tbl)
tbl.Position = Point(800, 800); tbl.Size = Size(26000, 13000); tbl.Name = "big_table"
m = tbl.Model; m.Rows.insertByIndex(0, 11); m.Columns.insertByIndex(0, 8)
for r in range(m.Rows.Count):
    for col in range(m.Columns.Count):
        if (r, col) in ((5, 4), (7, 2)):
            continue                                   # deliberately empty cells
        txt = "Cmpd" if (r, col) == (0, 0) else ("Header %d" % col if r == 0 else "%.2f" % (r * 0.37 + col * 1.1))
        if r == 1 and col == 0:
            txt = "ΔE_ST (eV)"
        m.getCellByPosition(col, r).setString(txt)
for col in range(m.Columns.Count):
    m.Columns.getByIndex(col).Width = 2850
for r in range(m.Rows.Count):
    m.Rows.getByIndex(r).Height = 1000
for cell in ((col, r) for r in range(m.Rows.Count) for col in range(m.Columns.Count)):
    cc = m.getCellByPosition(*cell)
    cur = cc.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True); cur.CharHeight = 12
m.createCursorByRange(m.getCellRangeByPosition(1, 0, 2, 0)).merge()      # header spans 2 columns
m.createCursorByRange(m.getCellRangeByPosition(0, 3, 0, 4)).merge()      # vertical merge
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)

# Put hidden text inside a covered (merged-away) cell, as Impress keeps when cells are merged
tmp = OUT + ".tmp"
zin = zipfile.ZipFile(OUT)
c = zin.read("content.xml").decode("utf-8")
first = c.find("<table:covered-table-cell")
end = c.find(">", first)
tag = c[first:end + 1]
if tag.endswith("/>"):
    c = c[:first] + tag[:-2] + "><text:p>hidden under merge</text:p></table:covered-table-cell>" + c[end + 1:]
zout = zipfile.ZipFile(tmp, "w")
for it in zin.infolist():
    data = zin.read(it.filename)
    if it.filename == "content.xml":
        data = c.encode("utf-8")
    zout.writestr(it, data, compress_type=zipfile.ZIP_STORED if it.filename == "mimetype" else zipfile.ZIP_DEFLATED)
zout.close(); zin.close(); shutil.move(tmp, OUT)
print("written", OUT)

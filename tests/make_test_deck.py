#!/usr/bin/env python3
"""Build a torture-test ODP deck through LibreOffice UNO.

Usage: python3 make_test_deck.py OUT.odp
Starts its own headless soffice with a private profile.
"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")

def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p

prof = tempfile.mkdtemp(prefix="lo_prof_")
port = 2302
proc = subprocess.Popen([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--invisible",
                         "--norestore", f"--accept=socket,host=127.0.0.1,port={port};urp;"],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for _ in range(60):
    try:
        ctx = resolver.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception:
        time.sleep(0.5)
smgr = ctx.ServiceManager
desktop = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desktop.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pages = doc.DrawPages

def page(i):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    return pages.getByIndex(i)

def add(pg, kind, x, y, w, h, name=None):
    s = doc.createInstance("com.sun.star.drawing." + kind)
    pg.add(s)
    s.Position = Point(x, y); s.Size = Size(w, h)   # 1/100 mm
    if name: s.Name = name
    return s

def custom(pg, ctype, x, y, w, h, name):
    s = add(pg, "CustomShape", x, y, w, h, name)
    s.CustomShapeGeometry = (pv("Type", ctype),)
    return s

def textbox(pg, x, y, w, h, text, font, size, name, **kw):
    s = add(pg, "TextShape", x, y, w, h, name)
    s.TextAutoGrowHeight = kw.get("autogrow", False)
    s.setString(text)
    cur = s.Text.createTextCursor(); cur.gotoStart(False); cur.gotoEnd(True)
    cur.CharFontName = font; cur.CharHeight = size
    if "align" in kw: cur.ParaAdjust = kw["align"]
    if "linesp" in kw:
        ls = uno.createUnoStruct("com.sun.star.style.LineSpacing"); ls.Mode = 0; ls.Height = kw["linesp"]
        cur.ParaLineSpacing = ls
    if "color" in kw: cur.CharColor = kw["color"]
    if "bold" in kw: cur.CharWeight = 150.0
    if "valign" in kw: s.TextVerticalAdjust = uno.Enum("com.sun.star.drawing.TextVerticalAdjust", kw["valign"])
    return s

CENTER = uno.Enum("com.sun.star.style.ParagraphAdjust", "CENTER")
RIGHT = uno.Enum("com.sun.star.style.ParagraphAdjust", "RIGHT")
BLOCK = uno.Enum("com.sun.star.style.ParagraphAdjust", "BLOCK")

# ---------- slide 1: layout placeholders (title + bulleted content) ----------
p0 = page(0)
p0.Layout = 1  # title, content
title = p0.getByIndex(0); title.setString("Light–matter interaction & ISC rates")
body = p0.getByIndex(1)
body.setString("Spin–orbit coupling drives S1→T1 crossing\nEl-Sayed rule: ππ* ↔ nπ* is fast\nHeavy-atom effect (Br, I) boosts k_ISC\nFirst-order SOC from TD-DFT\nSecond line for a long bullet that has to wrap around the box at least once to test reflow")
# indent the 3rd and 4th paragraph
enum = body.Text.createEnumeration(); i = 0
while enum.hasMoreElements():
    para = enum.nextElement()
    if i in (2, 3): para.NumberingLevel = 1
    i += 1
p0.getByIndex(1)  # noop
nt = p0.NotesPage
for j in range(nt.Count):
    sh = nt.getByIndex(j)
    if sh.ShapeType.endswith("NotesShape"): sh.setString("Speaker note slide 1: mention El-Sayed rule.")

# ---------- slide 2: fonts, alignment, line spacing, shapes ----------
p1 = page(1); p1.Layout = 20  # blank
textbox(p1, 1000, 800, 12000, 3000, "DejaVu Sans 20pt centred, 115% line spacing, which should wrap onto a second and third line.", "DejaVu Sans", 20, "tb_dejavu", align=CENTER, linesp=115)
textbox(p1, 14000, 800, 12000, 3000, "Fira Sans 20pt right aligned text box that also wraps to more lines.", "Fira Sans", 20, "tb_fira", align=RIGHT)
textbox(p1, 1000, 4200, 12000, 2500, "Liberation Serif 18pt justified paragraph used to check metric twins with Times New Roman on Windows machines.", "Liberation Serif", 18, "tb_libserif", align=BLOCK)
textbox(p1, 14000, 4200, 12000, 2500, "Carlito 18pt (Calibri twin), bottom anchored", "Carlito", 18, "tb_carlito", valign="BOTTOM")
r = custom(p1, "rectangle", 1000, 7400, 6000, 3000, "rect_text"); r.setString("Rect centred"); r.FillColor = 0x4472C4
e = custom(p1, "ellipse", 8000, 7400, 5000, 3000, "ellipse")
rr = custom(p1, "round-rectangle", 15000, 7500, 5000, 2500, "rect_rot30"); rr.RotateAngle = 3000; rr.setString("30°")
ln = add(p1, "LineShape", 1000, 11500, 12000, 2000, "line_diag"); ln.LineWidth = 80
cn = add(p1, "LineShape", 21500, 7500, 4000, 0, "arrow"); cn.LineEndName = "Arrow"; cn.LineWidth = 50
g1 = add(p1, "RectangleShape", 15000, 11200, 3000, 2000, "g_a"); g2 = add(p1, "EllipseShape", 19000, 11500, 3000, 2000, "g_b")
grp = smgr.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", ctx); grp.add(g1); grp.add(g2)
p1.group(grp)
# connector between ellipse and rect
c = add(p1, "ConnectorShape", 0, 0, 100, 100, "connector")
c.StartShape = r; c.StartGluePointIndex = 1; c.EndShape = e; c.EndGluePointIndex = 3

# ---------- slide 3: images + table ----------
p2 = page(2); p2.Layout = 20
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
def img(pg, path, x, y, w, h, name):
    s = add(pg, "GraphicObjectShape", x, y, w, h, name)
    s.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(path)),))
    return s
i1 = img(p2, os.path.join(ASSETS, "grid.png"), 1000, 1000, 10000, 6250, "img_grid")
cr = uno.createUnoStruct("com.sun.star.text.GraphicCrop"); cr.Left = 500; cr.Top = 300; cr.Right = 500; cr.Bottom = 300
i1.GraphicCrop = cr
img(p2, os.path.join(ASSETS, "triangle.png"), 12000, 1000, 4000, 4000, "img_tri")
img(p2, os.path.join(ASSETS, "mol.svg"), 17000, 1000, 8000, 4800, "img_svg")
tbl = add(p2, "TableShape", 1000, 8500, 20000, 4000, "table1")
model = tbl.Model
model.Rows.insertByIndex(0, 2); model.Columns.insertByIndex(0, 3)
for rI in range(model.Rows.Count):
    for cI in range(model.Columns.Count):
        model.getCellByPosition(cI, rI).setString(f"r{rI}c{cI} {rI*cI*1.5:.2f}")
for cI in range(model.Columns.Count):
    model.Columns.getByIndex(cI).Width = 5000

# ---------- slide 4: math + chart OLE ----------
p3 = page(3); p3.Layout = 20
def ole(pg, clsid, x, y, w, h, name):
    s = doc.createInstance("com.sun.star.drawing.OLE2Shape"); pg.add(s); s.CLSID = clsid
    s.Position = Point(x, y); s.Size = Size(w, h); s.Name = name
    return s
m = ole(p3, "078B7ABA-54FC-457F-8551-6147e776a997", 1000, 1000, 8000, 2500, "math1")
m.Model.Formula = "k_{ISC} = {2 %pi} over hbar lline langle S_1 lline hat H_{SO} rline T_1 rangle rline ^2 rho_{FC}"
ch = ole(p3, "12dcae26-281f-416f-a234-c3086127382e", 1000, 5000, 14000, 8000, "chart1")
try:
    cm = ch.Model
    cm.createInternalDataProvider(False)
    tmpl = cm.ChartTypeManager.createInstance("com.sun.star.chart2.template.Column")
    dp = cm.getDataProvider()
    ds = dp.createDataSource((pv("CellRangeRepresentation", "all"), pv("DataRowSource", uno.Enum("com.sun.star.chart.ChartDataRowSource","COLUMNS")), pv("FirstCellAsLabel", True), pv("HasCategories", True)))
    tmpl.changeDiagramData(cm.getFirstDiagram(), ds, ()) if cm.getFirstDiagram() else None
    cd = cm.Data
    cd.setData(((1.0, 2.0), (3.0, 1.5), (2.2, 4.1)))
    cd.setRowDescriptions(("S1", "T1", "T2")); cd.setColumnDescriptions(("k_ISC", "k_rISC"))
except Exception as ex:
    print("chart data skipped:", ex)
textbox(p3, 16000, 5000, 10000, 2000, "Chart and formula above/left", "Liberation Sans", 18, "tb_caption")

# ---------- slide 5: dark background, glow, autofit, autogrow ----------
p4 = page(4); p4.Layout = 20
bg = doc.createInstance("com.sun.star.drawing.Background")
bg.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "SOLID"); bg.FillColor = 0x000000
p4.Background = bg
gl = custom(p4, "rectangle", 2000, 2000, 8000, 4000, "glow_rect")
gl.FillColor = 0x00FFFF; gl.GlowEffectColor = 0x00FFFF; gl.GlowEffectRadius = 300
print("glow radius readback", gl.GlowEffectRadius)
gl.setString("Neon")
af = textbox(p4, 12000, 1500, 9000, 3000, "AUTOFIT: " + "Shrink on overflow text that is far too long for the box so the font must be scaled down. " * 3,
             "Liberation Sans", 28, "tb_autofit", color=0xFFFFFF)
af.TextFitToSize = uno.Enum("com.sun.star.drawing.TextFitToSizeType", "AUTOFIT")
textbox(p4, 12000, 6000, 9000, 1000, "Autogrow height box that grows to fit three lines of white text here.", "Noto Sans" , 20, "tb_autogrow", autogrow=True, color=0xFFFFFF)
textbox(p4, 2000, 8000, 20000, 1500, "Bold Inter title text", "Inter", 32, "tb_inter", color=0xFFFF00, bold=True)

args = (pv("FilterName", "impress8"),)
doc.storeToURL(uno.systemPathToFileUrl(OUT), args)
doc.close(True)
try:
    desktop.terminate()
except Exception:
    pass
proc.wait(timeout=30)
print("written", OUT)

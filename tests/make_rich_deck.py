#!/usr/bin/env python3
"""Rich deck: chemistry text formatting, picture effects, fills, background, styled table,
master-page logo/footer, embedded video.  Usage: make_rich_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno, zipfile, shutil
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
from com.sun.star.text import GraphicCrop

OUT = os.path.abspath(sys.argv[1])
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = 2357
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


def graphic(name):
    return gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(A, name))),))


def page(i):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    return pages.getByIndex(i)


def picture(pg, name, x, y, w, h, label):
    g = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); pg.add(g)
    g.Position = Point(x, y); g.Size = Size(w, h); g.Name = label; g.Graphic = graphic(name)
    return g


# master page: logo + footer text (appears on every slide)
master = doc.MasterPages.getByIndex(0)
logo = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); master.add(logo)
logo.Position = Point(23500, 300); logo.Size = Size(4000, 1600); logo.Graphic = graphic("logo.png"); logo.Name = "master_logo"
ft = doc.createInstance("com.sun.star.drawing.TextShape"); master.add(ft)
ft.Position = Point(800, 14800); ft.Size = Size(14000, 700); ft.TextAutoGrowHeight = False
ft.setString("School of Chemistry, IISER Thiruvananthapuram")
c = ft.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharHeight = 10; c.CharColor = 0x555555

# slide 1: chemistry text formatting
p0 = page(0); p0.Layout = 20
t = doc.createInstance("com.sun.star.drawing.TextShape"); p0.add(t)
t.Position = Point(1000, 1000); t.Size = Size(24000, 12000); t.TextAutoGrowHeight = False
txt = t.Text
cur = txt.createTextCursor()


def run(s, **props):
    cur.gotoEnd(False)
    start = cur.getEnd()
    txt.insertString(cur, s, False)
    r = txt.createTextCursorByRange(start); r.goRight(len(s), True)
    r.CharFontName = props.pop("font", "Liberation Sans"); r.CharHeight = props.pop("size", 20)
    base = dict(CharEscapement=0, CharEscapementHeight=100, CharWeight=100.0,
                CharPosture=uno.Enum("com.sun.star.awt.FontSlant", "NONE"), CharUnderline=0, CharStrikeout=0,
                CharColor=0x000000, CharBackColor=-1, CharBackTransparent=True, CharKerning=0)
    if "CharBackColor" in props:
        base["CharBackTransparent"] = False
    base.update(props)
    props = base
    for k, v in props.items():
        setattr(r, k, v)


run("Water: H"); run("2", CharEscapement=-33, CharEscapementHeight=58); run("O, sulfate SO")
run("4", CharEscapement=-33, CharEscapementHeight=58); run("2−", CharEscapement=33, CharEscapementHeight=58)
run(", ")
run("1", CharEscapement=33, CharEscapementHeight=58); run("H NMR at 500 MHz\n")
run("S₁ → T₁ intersystem crossing, ΔE", font="DejaVu Serif"); run("ST", font="DejaVu Serif", CharEscapement=-33, CharEscapementHeight=58)
run(" = 0.12 eV, λ = 350 nm\n", font="DejaVu Serif")
run("bold ", CharWeight=150.0); run("italic ", CharPosture=uno.Enum("com.sun.star.awt.FontSlant", "ITALIC"))
run("underlined ", CharUnderline=1); run("struck ", CharStrikeout=1); run("red ", CharColor=0xC00000)
run("highlighted", CharBackColor=0xFFFF00); run(" spaced out\n", CharKerning=200)
run("Link: ")
url = doc.createInstance("com.sun.star.text.TextField.URL"); url.URL = "https://www.iisertvm.ac.in"; url.Representation = "IISER TVM website"
cur.gotoEnd(False); txt.insertTextContent(cur, url, False)
run("\nCentered closing line with 28 pt", size=28)
en = txt.createEnumeration(); paras = []
while en.hasMoreElements():
    paras.append(en.nextElement())
paras[-1].ParaAdjust = 3   # CENTER
paras[1].ParaBottomMargin = 300

ag = doc.createInstance("com.sun.star.drawing.TextShape"); p0.add(ag)
ag.Position = Point(1000, 11000); ag.TextAutoGrowWidth = True; ag.TextAutoGrowHeight = True; ag.TextWordWrap = False
ag.setString("Click-typed text box that grows in width")
ca = ag.Text.createTextCursor(); ca.gotoStart(False); ca.gotoEnd(True); ca.CharHeight = 24; ca.CharFontName = "Liberation Sans"
ag.Position = Point(1000, 11000)

# slide 2: picture effects
p1 = page(1); p1.Layout = 20
g = picture(p1, "big.jpg", 500, 500, 8000, 5333, "big_photo")
g = picture(p1, "photo.jpg", 9000, 500, 6000, 4000, "cropped")
cr = GraphicCrop(); cr.Top = 300; cr.Bottom = 200; cr.Left = 500; cr.Right = 400; g.GraphicCrop = cr
g = picture(p1, "photo.jpg", 16000, 500, 5000, 3300, "greyscale"); g.GraphicColorMode = uno.Enum("com.sun.star.drawing.ColorMode", "GREYS")
g = picture(p1, "photo.jpg", 22000, 500, 5000, 3300, "bright_contrast"); g.AdjustLuminance = 20; g.AdjustContrast = 30
g = picture(p1, "alpha.png", 500, 7000, 6000, 4500, "alpha_png")
g = picture(p1, "photo.jpg", 8000, 7000, 5000, 3300, "transparent"); g.Transparency = 40
g = picture(p1, "triangle.png", 14000, 7000, 4000, 4000, "rotated"); g.RotateAngle = 3000
g = picture(p1, "photo.jpg", 19500, 7000, 5000, 3300, "shadow_border")
g.Shadow = True; g.ShadowXDistance = 200; g.ShadowYDistance = 200; g.ShadowColor = 0x404040
g.LineStyle = uno.Enum("com.sun.star.drawing.LineStyle", "SOLID"); g.LineWidth = 80; g.LineColor = 0x003399
g = picture(p1, "tri.bmp", 19500, 11000, 3000, 3000, "bmp")

# slide 3: bitmap fill, gradient fill, picture background
p2 = page(2); p2.Layout = 20
bg = doc.createInstance("com.sun.star.drawing.Background")
bg.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "BITMAP")
btab = doc.createInstance("com.sun.star.drawing.BitmapTable")
btab.insertByName("bgpicture", graphic("big.jpg").queryInterface(uno.getTypeByName("com.sun.star.awt.XBitmap")) or graphic("big.jpg"))
bg.FillBitmapName = "bgpicture"
bg.FillBitmapMode = uno.Enum("com.sun.star.drawing.BitmapMode", "STRETCH")
p2.Background = bg
r = doc.createInstance("com.sun.star.drawing.RectangleShape"); p2.add(r)
r.Position = Point(2000, 2000); r.Size = Size(9000, 6000); r.Name = "bitmap_fill"
r.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "BITMAP"); r.FillBitmap = graphic("photo.jpg")
r.FillBitmapMode = uno.Enum("com.sun.star.drawing.BitmapMode", "STRETCH")
e = doc.createInstance("com.sun.star.drawing.EllipseShape"); p2.add(e)
e.Position = Point(14000, 2000); e.Size = Size(9000, 6000); e.Name = "gradient_fill"
e.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "GRADIENT")
gr = e.FillGradient; gr.StartColor = 0x1F4E79; gr.EndColor = 0xDDEBF7; gr.Angle = 900; e.FillGradient = gr
e.setString("Gradient ellipse with text")
rt = doc.createInstance("com.sun.star.drawing.RectangleShape"); p2.add(rt)
rt.Position = Point(2000, 9500); rt.Size = Size(9000, 3000); rt.Name = "rect_text"
rt.setString("Rectangle with a longer text that wraps inside")
cs = doc.createInstance("com.sun.star.drawing.CustomShape"); p2.add(cs)
cs.Position = Point(14000, 9500); cs.Size = Size(9000, 4000); cs.Name = "custom_ellipse"
cs.CustomShapeGeometry = (pv("Type", "ellipse"),)
cs.setString("Custom ellipse with text")

# slide 4: styled table
p3 = page(3); p3.Layout = 20
tbl = doc.createInstance("com.sun.star.drawing.TableShape"); p3.add(tbl)
tbl.Position = Point(1500, 1500); tbl.Size = Size(24000, 8000); tbl.Name = "styled_table"
m = tbl.Model; m.Rows.insertByIndex(0, 4); m.Columns.insertByIndex(0, 3)
from com.sun.star.table import BorderLine2
data = [["Compound", "ΔE_ST (eV)", "k_ISC (s⁻¹)", "Φ_F"],
        ["PyPy-H", "0.42", "1.2×10⁷", "0.31"], ["PyPy-Br", "0.38", "4.5×10⁸", "0.04"],
        ["PyPy-I", "0.35", "2.1×10⁹", "<0.01"], ["Ref. [12]", "0.40", "—", "0.28"]]
for cc in range(4):
    m.Columns.getByIndex(cc).Width = 6000
for rr in range(5):
    m.Rows.getByIndex(rr).Height = 1500
    for cc in range(4):
        cell = m.getCellByPosition(cc, rr); cell.setString(data[rr][cc])
        cu = cell.createTextCursor(); cu.gotoStart(False); cu.gotoEnd(True); cu.CharHeight = 16
        if rr == 0:
            cu.CharWeight = 150.0; cu.CharColor = 0xFFFFFF
            cell.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "SOLID"); cell.FillColor = 0x1F3864
        else:
            cell.FillStyle = uno.Enum("com.sun.star.drawing.FillStyle", "SOLID")
            cell.FillColor = 0xD9E2F3 if rr % 2 else 0xFFFFFF
        if cc > 0:
            en = cell.Text.createEnumeration()
            while en.hasMoreElements():
                en.nextElement().ParaAdjust = 1   # RIGHT
        cell.TextVerticalAdjust = uno.Enum("com.sun.star.drawing.TextVerticalAdjust", "CENTER")
        bl = BorderLine2(); bl.OuterLineWidth = 30; bl.LineWidth = 30; bl.Color = 0x1F3864
        cell.TopBorder = bl; cell.BottomBorder = bl; cell.LeftBorder = bl; cell.RightBorder = bl

# slide 5: embedded video
p4 = page(4); p4.Layout = 20
v = doc.createInstance("com.sun.star.drawing.MediaShape"); p4.add(v)
v.Position = Point(4000, 2000); v.Size = Size(16000, 12000); v.Name = "video"
v.MediaURL = uno.systemPathToFileUrl(os.path.join(A, "clip.mp4"))

doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)

# embed the video inside the ODP (Impress "Insert > Video" embeds; UNO links it)
zin = zipfile.ZipFile(OUT)
c = zin.read("content.xml").decode("utf-8")
link = uno.systemPathToFileUrl(os.path.join(A, "clip.mp4")) if False else None
import re
m_ = re.search(r'xlink:href="([^"]*clip\.mp4)"', c)
embedded = m_ is not None
if embedded:
    c = c.replace(m_.group(1), "Media/clip.mp4")
man = zin.read("META-INF/manifest.xml").decode("utf-8")
if embedded:
    man = man.replace("</manifest:manifest>", ' <manifest:file-entry manifest:full-path="Media/clip.mp4" manifest:media-type="video/mp4"/>\n</manifest:manifest>')
tmp = OUT + ".tmp"
zout = zipfile.ZipFile(tmp, "w")
for it in zin.infolist():
    data = zin.read(it.filename)
    if it.filename == "content.xml":
        data = c.encode("utf-8")
    if it.filename == "META-INF/manifest.xml":
        data = man.encode("utf-8")
    zout.writestr(it, data, compress_type=zipfile.ZIP_STORED if it.filename == "mimetype" else zipfile.ZIP_DEFLATED)
if embedded:
    zout.write(os.path.join(A, "clip.mp4"), "Media/clip.mp4", compress_type=zipfile.ZIP_STORED)
zout.close(); zin.close(); shutil.move(tmp, OUT)
print("written", OUT, "video embedded" if embedded else "video NOT found")

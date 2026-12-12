#!/usr/bin/env python3
"""Second torture deck (edge cases). Usage: make_test_deck2.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])
ASSETS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp(); port = 2321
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


def add(pg, kind, x, y, w, h, name):
    s = doc.createInstance("com.sun.star.drawing." + kind); pg.add(s)
    s.Position = Point(x, y); s.Size = Size(w, h); s.Name = name
    return s


def tb(pg, x, y, w, h, text, font, size, name, autogrow=False, **kw):
    s = add(pg, "TextShape", x, y, w, h, name)
    s.TextAutoGrowHeight = autogrow
    s.setString(text)
    c = s.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True)
    c.CharFontName = font; c.CharHeight = size
    if "top" in kw: c.ParaTopMargin = kw["top"]
    if "bottom" in kw: c.ParaBottomMargin = kw["bottom"]
    if "valign" in kw: s.TextVerticalAdjust = uno.Enum("com.sun.star.drawing.TextVerticalAdjust", kw["valign"])
    if "rot" in kw: s.RotateAngle = kw["rot"]
    return s


# slide 1: title + content layout, content left empty (empty placeholder must not count as lost)
p0 = page(0); p0.Layout = 1
p0.getByIndex(0).setString("Edge cases deck")
# slide number field + hyperlink in a text box
p1 = page(1); p1.Layout = 20
t = tb(p1, 1000, 1000, 12000, 2000, "Slide number: ", "Liberation Sans", 20, "tb_field")
fld = doc.createInstance("com.sun.star.text.TextField.PageNumber")
t.Text.insertTextContent(t.Text.getEnd(), fld, False)
t2 = tb(p1, 1000, 3500, 12000, 1500, "Link: ", "Liberation Sans", 18, "tb_link")
url = doc.createInstance("com.sun.star.text.TextField.URL"); url.URL = "https://www.iisertvm.ac.in"; url.Representation = "IISER TVM"
t2.Text.insertTextContent(t2.Text.getEnd(), url, False)
# paragraphs with both space above and below, bottom anchored
tb(p1, 14000, 1000, 12000, 6000, "Para one with spacing\nPara two with spacing\nPara three with spacing",
   "DejaVu Sans", 18, "tb_gaps", top=400, bottom=300, valign="BOTTOM")
# rotated text frame
tb(p1, 2000, 7000, 9000, 1500, "Rotated 15 degree text box", "Liberation Sans", 18, "tb_rot", rot=1500)
# fonts missing locally: one non-Windows (Ubuntu), one Windows (Verdana)
tb(p1, 14000, 8000, 12000, 1500, "Ubuntu font text that is not installed", "Ubuntu", 18, "tb_ubuntu")
tb(p1, 14000, 10000, 12000, 1500, "Verdana is a Windows font not installed here", "Verdana", 18, "tb_verdana")
# group with a text shape inside
a = add(p1, "RectangleShape", 1000, 11000, 4000, 2000, "grp_rect"); a.setString("In group")
b = tb(p1, 5500, 11000, 6000, 2000, "Text inside group", "Fira Sans", 18, "grp_text")
coll = smgr.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", ctx); coll.add(a); coll.add(b)
p1.group(coll)
p1.Effect = uno.Enum("com.sun.star.presentation.FadeEffect", "FADE_FROM_LEFT")

# slide 3: hidden, with table having merged cells and a picture (to be turned into a link)
p2 = page(2); p2.Layout = 20; p2.Visible = False
tbl = add(p2, "TableShape", 1000, 1000, 15000, 4000, "tbl_merge")
m = tbl.Model; m.Rows.insertByIndex(0, 2); m.Columns.insertByIndex(0, 2)
for r in range(m.Rows.Count):
    for c in range(m.Columns.Count):
        m.getCellByPosition(c, r).setString("R%dC%d" % (r, c))
for c in range(m.Columns.Count):
    m.Columns.getByIndex(c).Width = 5000
cur = m.createCursorByRange(m.getCellRangeByPosition(0, 0, 1, 0)); cur.merge()
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
g = add(p2, "GraphicObjectShape", 17000, 1000, 8000, 5000, "img_linked")
g.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(ASSETS, "grid.png"))),))

# slide 4: visible again, notes on several slides
p3 = page(3); p3.Layout = 20
tb(p3, 1000, 1000, 20000, 3000, "Last slide, after a hidden one. " * 3, "Carlito", 24, "tb_last", autogrow=True)
for i, pg in enumerate((p1, p3)):
    nt = pg.NotesPage
    for j in range(nt.Count):
        sh = nt.getByIndex(j)
        if sh.ShapeType.endswith("NotesShape"):
            sh.setString("Notes for slide %d — remember to mention ΔE_ST." % (2 if i == 0 else 4))

doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=30)

# make img_linked a LINKED picture (outside the package), like Insert > Image with "Link" ticked
import zipfile, re, shutil
tmp = OUT + ".tmp"
zin = zipfile.ZipFile(OUT)
c = zin.read("content.xml").decode("utf-8")
m = re.search(r'(<draw:frame [^>]*draw:name="img_linked"[^>]*>\s*<draw:image [^>]*xlink:href=")([^"]+)(")', c)
inner = m.group(2)
rel = os.path.relpath(os.path.join(ASSETS, "grid.png"), os.path.dirname(OUT))
c = c[:m.start(2)] + "../" + rel + c[m.end(2):]
zout = zipfile.ZipFile(tmp, "w")
for it in zin.infolist():
    if it.filename == inner:
        continue
    data = zin.read(it.filename)
    if it.filename == "content.xml":
        data = c.encode("utf-8")
    if it.filename == "META-INF/manifest.xml":
        data = re.sub(rb'<manifest:file-entry [^>]*manifest:full-path="%s"[^>]*/>' % re.escape(inner.encode()), b"", data)
    zout.writestr(it, data, compress_type=zipfile.ZIP_STORED if it.filename == "mimetype" else zipfile.ZIP_DEFLATED)
zout.close(); zin.close()
shutil.move(tmp, OUT)
print("written", OUT, "(linked picture ->", rel, ")")

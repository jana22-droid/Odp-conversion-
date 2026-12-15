#!/usr/bin/env python3
"""Text in 'automatic' colour: a slide with a dark background (title, body, text box), a slide
whose master has a dark background, and a slide of filled rectangles and table cells from black
to white with automatic text.  Impress paints automatic text white on dark fills; PowerPoint has
no automatic colour.  Honours env SOFFICE and UNO_PORT.
Usage: make_colour_deck.py OUT.odp"""
import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
OUT = os.path.abspath(sys.argv[1])
FILLS = [0x000000, 0x1F3864, 0xC00000, 0x404040, 0x4472C4, 0x729FCF, 0x999999, 0xDDE6F0, 0xFFFFFF]
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
prof = tempfile.mkdtemp(); port = int(os.environ.get("UNO_PORT", "2394"))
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
SOLID = uno.Enum("com.sun.star.drawing.FillStyle", "SOLID")
pages = doc.DrawPages


def fill_placeholders(pg, title, body):
    for i in range(pg.Count):
        sh = pg.getByIndex(i)
        if "Title" in sh.ShapeType:
            sh.String = title
        elif "Outliner" in sh.ShapeType or "Subtitle" in sh.ShapeType:
            sh.String = body


def text_box(pg, text, name):
    tb = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(tb)
    tb.Position = Point(2000, 15000); tb.Size = Size(12000, 1500); tb.String = text
    tb.Name = name


# slide 1: a dark background of its own
pg = pages.getByIndex(0); pg.Layout = 1          # title + content
bg = doc.createInstance("com.sun.star.drawing.Background")
bg.FillStyle = SOLID; bg.FillColor = 0x1F3864
pg.Background = bg
fill_placeholders(pg, "Dark slide title", "Body text on a dark slide")
text_box(pg, "Plain text box on dark", "tb_dark_slide")

# slide 2: the master has a dark background (a second master, so slide 3 stays light)
pages.insertNewByIndex(0)
pg2 = pages.getByIndex(1)
mp = doc.MasterPages.insertNewByIndex(doc.MasterPages.Count)
bg2 = doc.createInstance("com.sun.star.drawing.Background"); bg2.FillStyle = SOLID; bg2.FillColor = 0x202020
mp.Background = bg2
pg2.MasterPage = mp
pg2.Layout = 1
fill_placeholders(pg2, "Title on dark master", "Body on dark master")
text_box(pg2, "Text box on dark master", "tb_dark_master")

# slide 3: fills from black to white, as rectangles and as table cells, all with automatic text
pages.insertNewByIndex(1)
pg3 = pages.getByIndex(2); pg3.MasterPage = doc.MasterPages.getByIndex(0); pg3.Layout = 20
tbl = doc.createInstance("com.sun.star.drawing.TableShape"); pg3.add(tbl)
tbl.Position = Point(800, 1500); tbl.Size = Size(2600 * len(FILLS), 1500)
tbl.Name = "fills_table"
m = tbl.Model
m.Columns.insertByIndex(0, len(FILLS) - 1)
for c, col in enumerate(FILLS):
    m.Columns.getByIndex(c).Width = 2600
    cell = m.getCellByPosition(c, 0); cell.setString("cell %06X" % col)
    cell.FillStyle = SOLID; cell.FillColor = col
for c, col in enumerate(FILLS):
    s = doc.createInstance("com.sun.star.drawing.RectangleShape"); pg3.add(s)
    s.Position = Point(800 + c * 2600, 6000); s.Size = Size(2400, 2400)
    s.FillStyle = SOLID; s.FillColor = col; s.String = "%06X" % col
    s.Name = "rect_%06X" % col
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True); proc.terminate()

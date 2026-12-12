#!/usr/bin/env python3
"""Pictures in every form a lab talk uses: TIFF, EMF, WMF, cropped SVG and PNG, pictures inside a
group (with a caption and an arrow), and pictures used as the fill of shapes (stretched and tiled).
Run with the LibreOffice Python that should author it (SOFFICE env names the soffice binary):
    make_picture_deck.py OUT.odp"""
import os
import subprocess
import sys
import tempfile
import time
import uno
from com.sun.star.awt import Point, Size
from com.sun.star.beans import PropertyValue

OUT = os.path.abspath(sys.argv[1])
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
SOFFICE = os.environ.get("SOFFICE", "soffice")
PORT = int(os.environ.get("UNO_PORT", "2371"))


def pv(n, v):
    p = PropertyValue()
    p.Name = n
    p.Value = v
    return p


prof = tempfile.mkdtemp()
proc = subprocess.Popen([SOFFICE, "-env:UserInstallation=file://" + prof, "--headless", "--invisible", "--norestore",
                         "--accept=socket,host=127.0.0.1,port=%d;urp;" % PORT],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
try:
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    ctx = None
    for _ in range(120):
        try:
            ctx = res.resolve("uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % PORT)
            break
        except Exception:
            time.sleep(0.5)
    if ctx is None:
        raise SystemExit("LibreOffice did not start")
    smgr = ctx.ServiceManager
    desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
    gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
    pages = doc.DrawPages

    def page(i, title):
        while pages.Count <= i:
            pages.insertNewByIndex(pages.Count - 1)
        pg = pages.getByIndex(i)
        pg.Layout = 19                      # title only
        for k in range(pg.Count):
            sh = pg.getByIndex(k)
            if sh.ShapeType.endswith("TitleTextShape"):
                sh.Text.setString(title)
        return pg

    def graphic(fn):
        return gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(A, fn))),))

    def picture(pg, fn, x, y, w, h, name, crop=None):
        g = doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
        pg.add(g)
        g.Position = Point(x, y)
        g.Size = Size(w, h)
        g.Name = name
        g.Graphic = graphic(fn)
        if crop:
            c = g.GraphicCrop
            c.Left, c.Top, c.Right, c.Bottom = crop
            g.GraphicCrop = c
        return g

    def label(pg, x, y, w, h, text, name):
        t = doc.createInstance("com.sun.star.drawing.TextShape")
        pg.add(t)
        t.Position = Point(x, y)
        t.Size = Size(w, h)
        t.Name = name
        t.TextAutoGrowHeight = False
        t.Text.setString(text)
        return t

    pg = page(0, "Microscope image (TIFF)")
    picture(pg, "photo.tif", 3000, 4000, 12000, 7875, "tiff_photo")
    label(pg, 16000, 5000, 10000, 2000, "TIFF picture, LZW compressed", "tiff_caption")

    pg = page(1, "Metafiles (EMF and WMF)")
    picture(pg, "mol.emf", 2000, 4000, 11000, 6300, "emf_mol")
    picture(pg, "mol.wmf", 15000, 4000, 11000, 6300, "wmf_mol")

    pg = page(2, "Cropped pictures")
    picture(pg, "mol.svg", 2000, 4000, 10000, 6000, "svg_cropped", crop=(500, 300, 400, 200))
    picture(pg, "grid.png", 15000, 4000, 9000, 6000, "png_cropped", crop=(1000, 500, 0, 800))

    pg = page(3, "Grouped figure")
    a = picture(pg, "photo.jpg", 2000, 4000, 9000, 6000, "grp_photo")
    b = picture(pg, "triangle.png", 13000, 4500, 5000, 5000, "grp_tri")
    c = label(pg, 2000, 10300, 16000, 1200, "Figure 3: sample and reference", "grp_caption")
    arrow = doc.createInstance("com.sun.star.drawing.LineShape")
    pg.add(arrow)
    arrow.Position = Point(11200, 7000)
    arrow.Size = Size(1600, 0)
    arrow.Name = "grp_arrow"
    shapes = smgr.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", ctx)
    for s in (a, b, c, arrow):
        shapes.add(s)
    grp = pg.group(shapes)
    grp.Name = "figure_group"

    pg = page(4, "Pictures as shape fills")
    from com.sun.star.drawing.FillStyle import BITMAP
    from com.sun.star.drawing.BitmapMode import STRETCH, REPEAT
    for k, (mode, fn, name) in enumerate(((STRETCH, "photo.jpg", "fill_stretched"),
                                          (REPEAT, "grid.png", "fill_tiled"))):
        r = doc.createInstance("com.sun.star.drawing.EllipseShape" if k else "com.sun.star.drawing.RectangleShape")
        pg.add(r)
        r.Position = Point(2000 + k * 13000, 4000)
        r.Size = Size(11000, 7000)
        r.Name = name
        r.FillStyle = BITMAP
        r.FillBitmap = graphic(fn)
        r.FillBitmapMode = mode

    n = pages.Count
    doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
    doc.close(True)
    print("%s: %d slides" % (OUT, n))
finally:
    try:
        desk.terminate()
    except Exception:
        pass
    proc.kill()

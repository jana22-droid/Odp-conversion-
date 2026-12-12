#!/usr/bin/env python3
"""A deck shaped like a real 61-slide student seminar: Abyssinica SIL titles, DejaVu Serif text,
19 tables (header rows, merged cells, sub/superscripts), 45 pictures (PNG, JPEG, animated GIF,
BMP, SVG; cropped, rotated, bordered), bullets on three levels, numbered lists, chemical formulas,
2 equations, a chart, an embedded video, footer/date/slide number, speaker notes, a hyperlink,
slide transitions and build animations (pictures fade in, bullets appear one by one).
Run with the LibreOffice Python that should author it (SOFFICE env names the soffice binary):
    make_student_seminar_deck.py OUT.odp"""
import os, re, shutil, subprocess, sys, tempfile, time, zipfile
import uno
from com.sun.star.awt import Point, Size
from com.sun.star.beans import PropertyValue

OUT = os.path.abspath(sys.argv[1])
A = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
SOFFICE = os.environ.get("SOFFICE", "soffice")
PORT = int(os.environ.get("UNO_PORT", "2361"))
TITLE_FONT, BODY_FONT = "Abyssinica SIL", "DejaVu Serif"


def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p


prof = tempfile.mkdtemp()


def start_office():
    pr = subprocess.Popen([SOFFICE, "-env:UserInstallation=file://" + prof, "--headless", "--invisible",
                           "--norestore", "--accept=socket,host=127.0.0.1,port=%d;urp;" % PORT],
                          stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for _ in range(120):
        try:
            cx = res.resolve("uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % PORT)
            return pr, cx
        except Exception:
            time.sleep(0.5)
    raise SystemExit("LibreOffice did not start")


proc, ctx = start_office()
smgr = ctx.ServiceManager
desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
pages = doc.DrawPages
N_SLIDES = 61


def page(i, layout):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    pg = pages.getByIndex(i)
    pg.Layout = layout
    return pg


def style_all(shape, font, size=None, bold=False):
    c = shape.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True)
    c.CharFontName = font
    if size:
        c.CharHeight = size
    if bold:
        c.CharWeight = 150.0


def rich(text_obj, parts, font=BODY_FONT, size=20):
    """parts: list of (text, kind) with kind None / 'sub' / 'sup'; '\n' starts a paragraph."""
    cur = text_obj.createTextCursor()
    for s, kind in parts:
        cur.gotoEnd(False)
        start = cur.getEnd()
        text_obj.insertString(cur, s, False)
        r = text_obj.createTextCursorByRange(start); r.goRight(len(s), True)
        r.CharFontName = font; r.CharHeight = size
        r.CharEscapement = {"sub": -33, "sup": 33}.get(kind, 0)
        r.CharEscapementHeight = 58 if kind else 100


def formula(f):
    """'H_2O, SO_4^{2-}' -> parts for rich(): _x is a subscript, ^{..}/^x a superscript."""
    out = []
    for m in re.finditer(r"_\{([^}]*)\}|_(\w)|\^\{([^}]*)\}|\^(\S)|([^_^]+)", f):
        if m.group(1) or m.group(2):
            out.append((m.group(1) or m.group(2), "sub"))
        elif m.group(3) or m.group(4):
            out.append((m.group(3) or m.group(4), "sup"))
        else:
            out.append((m.group(5), None))
    return out


def set_bullets(shape, numbered=False):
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
            put("NumberingType", 4); put("Suffix", ".")
        else:
            put("NumberingType", 6); put("BulletChar", ("●", "–", "»")[lvl]); put("BulletFontName", "OpenSymbol")
        put("LeftMargin", 800 + lvl * 1000); put("FirstLineOffset", -800)
        uno.invoke(rules, "replaceByIndex", (lvl, uno.Any("[]com.sun.star.beans.PropertyValue", tuple(props))))
    shape.NumberingRules = rules


def levels(shape, lv):
    en = shape.Text.createEnumeration(); i = 0
    while en.hasMoreElements():
        p = en.nextElement()
        p.NumberingIsNumber = True
        if i < len(lv):
            p.NumberingLevel = lv[i]
        i += 1


def textbox(pg, x, y, w, h, name, grow=False):
    t = doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(t)
    t.Position = Point(x, y); t.Size = Size(w, h); t.Name = name
    t.TextAutoGrowHeight = grow
    return t


PICS = ["photo.jpg", "grid.png", "anim.gif", "tri.bmp", "mol.svg", "alpha.png", "big.jpg", "triangle.png", "logo.png"]
pic_n = [0]


def picture(pg, x, y, w, h, crop=False, rotate=False, border=False):
    fn = PICS[pic_n[0] % len(PICS)]
    pic_n[0] += 1
    g = doc.createInstance("com.sun.star.drawing.GraphicObjectShape"); pg.add(g)
    g.Position = Point(x, y); g.Size = Size(w, h); g.Name = "pic%02d_%s" % (pic_n[0], fn.split(".")[0])
    g.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(A, fn))),))
    if crop and not fn.endswith(".svg"):
        cr = g.GraphicCrop; cr.Top = 200; cr.Bottom = 200; cr.Left = 300; cr.Right = 300; g.GraphicCrop = cr
    if border:
        g.LineStyle = uno.Enum("com.sun.star.drawing.LineStyle", "SOLID"); g.LineWidth = 50; g.LineColor = 0x1F3864
    if rotate:
        g.RotateAngle = 500
    return g


def title(pg, text):
    t = pg.getByIndex(0)
    t.setString(text)
    style_all(t, TITLE_FONT, 32, bold=True)


def notes(pg, text):
    for k in range(pg.NotesPage.Count):
        sh = pg.NotesPage.getByIndex(k)
        if sh.ShapeType.endswith("NotesShape"):
            sh.setString(text)


TABLE_DATA = [("Compound", "ΔE_{ST} (eV)", "k_{ISC} (s^{-1})", "Φ_F", "τ (ns)", "λ_{max} (nm)"),
              ("PyPy-H", "0.42", "1.2×10^7", "0.31", "4.1", "352"),
              ("PyPy-Br", "0.38", "4.5×10^8", "0.04", "0.9", "356"),
              ("PyPy-I", "0.35", "2.1×10^9", "<0.01", "0.2", "361"),
              ("H_2O complex", "0.40", "—", "0.28", "3.6", "349"),
              ("SO_4^{2-} salt", "0.44", "8.0×10^6", "0.35", "4.4", "347"),
              ("Ref. [12]", "0.40", "—", "0.28", "—", "350"),
              ("Ref. [15]", "0.37", "3.3×10^8", "0.09", "1.2", "358")]


def table(pg, idx, x, y):
    rows = 4 + idx % 5
    cols = 3 + idx % 4
    tb = doc.createInstance("com.sun.star.drawing.TableShape"); pg.add(tb)
    tb.Position = Point(x, y); tb.Name = "table%02d" % (idx + 1)
    m = tb.Model
    m.Rows.insertByIndex(0, rows - 1); m.Columns.insertByIndex(0, cols - 1)
    widths = [5200] + [max(2400, (24000 - 5200) // (cols - 1))] * (cols - 1)
    for ci in range(cols):
        m.Columns.getByIndex(ci).Width = widths[ci]
    for ri in range(rows):
        m.Rows.getByIndex(ri).Height = 1000 if ri else 1200
        for ci in range(cols):
            cell = m.getCellByPosition(ci, ri)
            data = TABLE_DATA[ri % len(TABLE_DATA)]
            rich(cell.Text, formula(data[ci % len(data)]), BODY_FONT if ri else TITLE_FONT, 16 if ri else 18)
            if ri == 0:
                cell.FillColor = 0x1F3864
                c = cell.createTextCursor(); c.gotoStart(False); c.gotoEnd(True)
                c.CharColor = 0xFFFFFF; c.CharWeight = 150.0
            elif ri % 2 == 0:
                cell.FillColor = 0xDCE6F2
            if idx % 3 == 0:
                cell.TextVerticalAdjust = uno.Enum("com.sun.star.drawing.TextVerticalAdjust", "CENTER")
            if ci > 0:
                en = cell.Text.createEnumeration()
                while en.hasMoreElements():
                    en.nextElement().ParaAdjust = 3 if idx % 2 else 1     # centre / right
    if idx % 4 == 1 and cols >= 3:      # header spanning two columns
        m.createCursorByRange(m.getCellRangeByPosition(1, 0, 2, 0)).merge()
    if idx % 4 == 2 and rows >= 4:      # a vertical merge in the first column
        m.createCursorByRange(m.getCellRangeByPosition(0, 2, 0, 3)).merge()
    return tb


def chart(pg):
    s = doc.createInstance("com.sun.star.drawing.OLE2Shape"); pg.add(s)
    s.CLSID = "12dcae26-281f-416f-a234-c3086127382e"
    s.Position = Point(2000, 3500); s.Size = Size(16000, 10000); s.Name = "chart_rates"
    try:
        cd = s.Model.Data
        cd.setData(((1.2, 0.3), (4.5, 1.1), (21.0, 3.9), (0.8, 0.2)))
        cd.setRowDescriptions(("H", "Br", "I", "Ref")); cd.setColumnDescriptions(("k_ISC", "k_rISC"))
    except Exception as ex:
        print("chart data skipped:", ex)


def equation(pg, f, y):
    s = doc.createInstance("com.sun.star.drawing.OLE2Shape"); pg.add(s)
    s.CLSID = "078B7ABA-54FC-457F-8551-6147e776a997"
    s.Position = Point(2000, y); s.Size = Size(14000, 3000); s.Name = "eq_%d" % y
    s.Model.Formula = f


# ---- slides ---------------------------------------------------------------------------------
plans = {}                         # slide index -> list of (kind, shape name, paragraphs)
pg = page(0, 0)
title(pg, "Excited-State Proton Transfer and Intersystem Crossing in Pyrrolyl-Pyridines")
sub = pg.getByIndex(1); sub.setString("Student Seminar\nSchool of Chemistry")
style_all(sub, BODY_FONT, 24)
notes(pg, "Welcome; introduce the topic in one sentence.")

pg = page(1, 1)
title(pg, "Outline")
body = pg.getByIndex(1)
lines = [("Motivation", 0), ("Large Stokes shifts from ESIPT", 1), ("Competing ISC to T₁", 1),
         ("Methods", 0), ("TD-DFT, CAM-B3LYP/def2-TZVP", 1), ("Spin–orbit coupling with PySOC", 2),
         ("Results", 0), ("Conclusions and outlook", 0)]
body.setString("\n".join(t for t, _ in lines)); style_all(body, BODY_FONT, 22)
levels(body, [lv for _, lv in lines])
body.Name = "outline_body"
plans[1] = [("paras", "outline_body", len(lines))]

n_tables = 0
for i in range(2, N_SLIDES - 1):
    kind = i % 6
    if i == 20:
        pg = page(i, 19); title(pg, "Rate constants"); chart(pg); continue
    if i in (31, 44):
        pg = page(i, 19); title(pg, "Fermi's golden rule" if i == 31 else "Marcus-type rate")
        equation(pg, "k_{ISC} = {2 %pi} over hbar lline langle S_1 lline hat H_{SO} rline T_1 rangle rline ^2 rho_{FC}"
                 if i == 31 else "k = A exp left( - {( %DELTA G + %lambda )^2} over {4 %lambda k_B T} right)", 3500)
        t = textbox(pg, 2000, 8000, 22000, 2000, "eq_note_%d" % i, grow=True)
        rich(t.Text, formula("where ρ_{FC} is the Franck–Condon weighted density of states") if i == 31 else
             formula("with reorganisation energy λ and driving force ΔG^0"))
        continue
    if i == 50:
        pg = page(i, 19); title(pg, "Femtosecond transient absorption (movie)")
        v = doc.createInstance("com.sun.star.presentation.MediaShape"); pg.add(v)
        v.Position = Point(4000, 3500); v.Size = Size(16000, 10000); v.Name = "video_ta"
        v.MediaURL = uno.systemPathToFileUrl(os.path.join(A, "clip.mp4"))
        continue
    if kind in (0, 3) and n_tables < 19:                                  # table slides
        pg = page(i, 19); title(pg, "Photophysical data %d" % (n_tables + 1))
        table(pg, n_tables, 1500, 3500)
        n_tables += 1
        if n_tables in (5, 12):                                          # second table on the slide
            table(pg, n_tables, 1500, 10500); n_tables += 1
        notes(pg, "Point to the trend in k_ISC from H to I (heavy-atom effect).")
        continue
    if kind in (1, 4):                                                    # bullets + picture
        pg = page(i, 1); title(pg, "Result %d: heavy-atom effect" % i)
        body = pg.getByIndex(1)
        body.Position = Point(1500, 3500); body.Size = Size(13500, 10500)
        body.setString("")
        rich(body.Text, formula("ΔE_{ST} falls from 0.42 to 0.35 eV\nk_{ISC} rises to 2.1×10^9 s^{-1}\n"
                                "Fluorescence quenched (Φ_F < 0.01)\nT_1 population confirmed by TA"), BODY_FONT, 20)
        levels(body, [0, 1, 1, 0])
        body.Name = "bul_%d" % i
        g = picture(pg, 16000, 3500, 10000, 7000, crop=(i % 4 == 1), border=(i % 8 == 1))
        plans[i] = [("paras", body.Name, 4), ("shape", g.Name, 0)]
        if i % 10 == 1:
            g2 = picture(pg, 16000, 11000, 5000, 3500)
            plans[i].append(("shape", g2.Name, 0))
        continue
    if kind == 2:                                                         # two pictures + caption
        pg = page(i, 19); title(pg, "Structures and spectra %d" % i)
        g1 = picture(pg, 1500, 3500, 11000, 7500, rotate=(i == 14))
        g2 = picture(pg, 14000, 3500, 11000, 7500)
        cap = textbox(pg, 1500, 11500, 23500, 1500, "cap_%d" % i, grow=True)
        rich(cap.Text, formula("Figure %d: absorption of PyPy-Br in CH_3CN at 298 K; inset: ^1H NMR (500 MHz, CDCl_3)" % i),
             TITLE_FONT, 16)
        plans[i] = [("shape", g1.Name, 0), ("shape", g2.Name, 0)]
        continue
    pg = page(i, 19); title(pg, "Method steps %d" % i)                   # numbered list text box
    t = textbox(pg, 1500, 3500, 14000, 9000, "steps_%d" % i)
    t.setString("Optimise the S0 geometry\nVertical excitation to S1 and T1\nScan the N–H coordinate\n"
                "Compute SOC at each point\nFit the rates")
    style_all(t, BODY_FONT, 20)
    set_bullets(t, numbered=True); levels(t, [0, 0, 0, 0, 0])
    g = picture(pg, 17000, 3500, 8000, 8000)
    plans[i] = [("shape", g.Name, 0)]

pg = page(N_SLIDES - 1, 19); title(pg, "References and acknowledgements")
t = textbox(pg, 1500, 3500, 24000, 9000, "refs")
rich(t.Text, formula("[12] J. Phys. Chem. A 2019, 123, 4567\n[15] Chem. Sci. 2021, 12, 890\nGroup page: "), BODY_FONT, 18)
url = doc.createInstance("com.sun.star.text.TextField.URL")
url.URL = "https://www.iisertvm.ac.in"; url.Representation = "School of Chemistry"
cur = t.Text.createTextCursor(); cur.gotoEnd(False); t.Text.insertTextContent(cur, url, False)

# footer, date and slide number on every slide; transitions
for i in range(pages.Count):
    p = pages.getByIndex(i)
    for prop, val in (("IsFooterVisible", True), ("FooterText", "Student Seminar - School of Chemistry"),
                      ("IsPageNumberVisible", True), ("IsDateTimeVisible", True), ("IsDateTimeFixed", True),
                      ("DateTimeText", "12 December 2026")):
        try:
            setattr(p, prop, val)
        except Exception:
            pass
    try:
        k = "com.sun.star.animations.Transition"
        p.TransitionType = uno.getConstantByName(k + ("Type.FADE" if i % 2 else "Type.PUSHWIPE"))
        p.TransitionSubtype = uno.getConstantByName(k + ("SubType.CROSSFADE" if i % 2 else "SubType.FROMRIGHT"))
        p.Speed = uno.Enum("com.sun.star.presentation.AnimationSpeed", "MEDIUM")
    except Exception:
        pass

tmp1 = os.path.join(prof, "stage1.odp")
doc.storeToURL(uno.systemPathToFileUrl(tmp1), (pv("FilterName", "impress8"),))
doc.close(True)

# ---- build animations: pictures fade in, bullet paragraphs appear one by one ----------------
zin = zipfile.ZipFile(tmp1)
c = zin.read("content.xml").decode("utf-8")
cnt = [0]


def new_id():
    cnt[0] += 1
    return "semid%d" % cnt[0]


def shape_id(name):
    global c
    m = re.search(r'<(draw:[\w-]+)\b[^>]*?\bdraw:name="%s"[^>]*>' % re.escape(name), c)
    ex = re.search(r'\bxml:id="([^"]+)"', m.group(0))
    if ex:
        return ex.group(1)
    ident = new_id()
    c = c[:m.start()] + m.group(0).replace(" draw:name=", ' xml:id="%s" draw:id="%s" draw:name=' % (ident, ident), 1) + c[m.end():]
    return ident


def para_ids(name, count):
    global c
    m = re.search(r'<(draw:[\w-]+)\b[^>]*?\bdraw:name="%s"[^>]*>' % re.escape(name), c)
    end = c.find("</%s>" % m.group(1), m.end())
    seg, out = c[m.end():end], []

    def sub(mp):
        if len(out) >= count:
            return mp.group(0)
        ident = new_id(); out.append(ident)
        return '<text:p xml:id="%s"' % ident
    c = c[:m.end()] + re.sub(r"<text:p(?=[\s>/])", sub, seg) + c[end:]
    return out


def effect(target, preset):
    vis = '<anim:set smil:begin="0s" smil:dur="0.001s" smil:fill="hold" smil:targetElement="%s" ' \
          'smil:attributeName="visibility" smil:to="visible"/>' % target
    extra = '<anim:transitionFilter smil:dur="0.6s" smil:targetElement="%s" smil:type="fade" ' \
            'smil:subtype="crossfade"/>' % target if preset == "ooo-entrance-fade-in" else ""
    return ('<anim:par smil:begin="indefinite" smil:fill="hold"><anim:par smil:begin="0s" smil:fill="hold">'
            '<anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="on-click" '
            'presentation:preset-class="entrance" presentation:preset-id="%s">%s%s</anim:par></anim:par></anim:par>'
            % (preset, vis, extra))


n_fx = 0
spans = list(re.finditer(r"<draw:page\b.*?</draw:page>", c, re.S))
assert len(spans) == N_SLIDES, len(spans)
for si in sorted(plans, reverse=True):
    fx = []
    for kind, name, npar in plans[si]:
        if kind == "paras":
            for pid in para_ids(name, npar):
                fx.append(effect(pid, "ooo-entrance-appear"))
            shape_id(name)
        else:
            fx.append(effect(shape_id(name), "ooo-entrance-fade-in"))
    n_fx += len(fx)
    seq = '<anim:seq presentation:node-type="main-sequence">%s</anim:seq>' % "".join(fx)
    spans = list(re.finditer(r"<draw:page\b.*?</draw:page>", c, re.S))
    sp = spans[si]
    seg = sp.group(0)
    root = re.search(r'<anim:par\b[^>]*presentation:node-type="timing-root"[^>]*>', seg)
    notes_at = seg.find("<presentation:notes")
    pos = notes_at if notes_at >= 0 else seg.rfind("</draw:page>")
    if root:
        end = seg.rfind("</anim:par>", root.end(), pos)
        seg = seg[:end] + seq + seg[end:]
    else:
        seg = seg[:pos] + '<anim:par presentation:node-type="timing-root">' + seq + "</anim:par>" + seg[pos:]
    c = c[:sp.start()] + seg + c[sp.end():]

# embed the video (UNO only links it)
man = zin.read("META-INF/manifest.xml").decode("utf-8")
mv = re.search(r'xlink:href="([^"]*clip\.mp4)"', c)
if mv:
    c = c.replace(mv.group(1), "Media/clip.mp4")
    man = man.replace("</manifest:manifest>", ' <manifest:file-entry manifest:full-path="Media/clip.mp4" '
                      'manifest:media-type="video/mp4"/>\n</manifest:manifest>')
tmp2 = os.path.join(prof, "stage2.odp")
with zipfile.ZipFile(tmp2, "w") as zout:
    for it in zin.infolist():
        data = zin.read(it.filename)
        if it.filename == "content.xml":
            data = c.encode("utf-8")
        elif it.filename == "META-INF/manifest.xml":
            data = man.encode("utf-8")
        zout.writestr(it, data, compress_type=zipfile.ZIP_STORED if it.filename == "mimetype" else zipfile.ZIP_DEFLATED)
    if mv:
        zout.write(os.path.join(A, "clip.mp4"), "Media/clip.mp4", compress_type=zipfile.ZIP_STORED)
zin.close()

# ---- let this LibreOffice open and save it, so the file is what this version writes ---------
try:
    doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(tmp2), "_blank", 0, (pv("Hidden", True),))
except Exception:                   # the bridge can die after a close on old versions: restart once
    try:
        proc.kill()
    except Exception:
        pass
    proc, ctx = start_office()
    desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
    doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(tmp2), "_blank", 0, (pv("Hidden", True),))
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=60)
shutil.rmtree(prof, ignore_errors=True)
z = zipfile.ZipFile(OUT)
saved = z.read("content.xml").decode("utf-8")
print("%s: %d slides, %d tables, %d pictures, %d effects injected / %d kept, video %s" % (
    OUT, saved.count("<draw:page "), saved.count("<table:table "), saved.count("<draw:image ") - saved.count('draw:mime-type="image/png"/>'),
    n_fx, len(re.findall(r'presentation:preset-class="entrance"', saved)),
    "embedded" if any(n.startswith("Media/") for n in z.namelist()) else "missing"))

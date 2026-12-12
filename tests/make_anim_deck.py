#!/usr/bin/env python3
"""Animation + transition torture deck.

* every effect preset the running Impress offers (entrance, emphasis, exit, motion path, each
  direction/sub-type), taken from that LibreOffice's own effects.xml - 12 effects per slide;
* every trigger type: on click, with previous, after previous, a sequence that starts on its own,
  and an interactive sequence started by clicking a "button" shape;
* delays, durations, repeat (count and until end of slide), rewind when done, accelerate/decelerate;
* text builds: by paragraph (with level 2 paragraphs), all at once, by word and by letter;
* effects on a picture, an animated GIF, a group, a table and a line; several effects on one shape;
* a different slide transition on every slide (all of Impress' transition presets in turn),
  three speeds plus custom durations, advance on click / automatically after a time.

The animation XML is written in the form Impress itself stores (the preset's own nodes with the
target filled in) and the file is then opened and saved once more by the same LibreOffice, so the
result is exactly what that version writes.

Usage: make_anim_deck.py OUT.odp
Env:   SOFFICE (LibreOffice binary, default soffice), PORT (default 2361),
       LO_SIMPRESS_CFG (folder holding effects.xml/transitions.xml; found from SOFFICE if unset).
Needs a Python that can 'import uno'."""
import os, re, shutil, subprocess, sys, tempfile, time, zipfile
import xml.etree.ElementTree as ET
import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size

OUT = os.path.abspath(sys.argv[1])
HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(HERE, "assets")
BEEP = uno.systemPathToFileUrl(os.path.join(ASSETS, "beep.wav"))
SOFFICE = os.environ.get("SOFFICE", "soffice")
PORT = int(os.environ.get("PORT", "2361"))
PER_SLIDE = 12


def pv(n, v):
    p = PropertyValue()
    p.Name = n
    p.Value = v
    return p


def simpress_cfg():
    if os.environ.get("LO_SIMPRESS_CFG"):
        return os.environ["LO_SIMPRESS_CFG"]
    exe = os.path.realpath(shutil.which(SOFFICE) or SOFFICE)
    for base in (os.path.dirname(exe), os.path.dirname(os.path.dirname(exe))):
        for sub in ("../share/config/soffice.cfg/simpress", "share/config/soffice.cfg/simpress",
                    "../Resources/config/soffice.cfg/simpress"):
            d = os.path.normpath(os.path.join(base, sub))
            if os.path.isfile(os.path.join(d, "effects.xml")):
                return d
    for d in ("/usr/lib/libreoffice/share/config/soffice.cfg/simpress",
              "/opt/libreoffice/share/config/soffice.cfg/simpress"):
        if os.path.isfile(os.path.join(d, "effects.xml")):
            return d
    sys.exit("effects.xml of this LibreOffice not found; set LO_SIMPRESS_CFG")


CFG = simpress_cfg()

# ---- presets -----------------------------------------------------------------------------
# effects.xml / transitions.xml use the old OpenOffice namespaces; content.xml uses ODF's.
PREFIX = {}
for old, pre in (("urn:oasis:names:tc:openoffice:xmlns:animation:1.0", "anim"),
                 ("urn:oasis:names:tc:openoffice:xmlns:presentation:1.0", "presentation"),
                 ("http://www.w3.org/2001/SMIL20", "smil"), ("http://www.w3.org/2000/svg", "svg"),
                 ("urn:oasis:names:tc:openoffice:xmlns:drawing:1.0", "draw"),
                 ("http://www.w3.org/1999/xlink", "xlink"),
                 ("urn:oasis:names:tc:opendocument:xmlns:animation:1.0", "anim"),
                 ("urn:oasis:names:tc:opendocument:xmlns:presentation:1.0", "presentation"),
                 ("urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0", "smil"),
                 ("urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0", "svg"),
                 ("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", "draw"),
                 ("urn:oasis:names:tc:openoffice:xmlns:office:1.0", "office")):
    PREFIX[old] = pre
LEAVES = {"set", "animate", "animateColor", "animateTransform", "animateMotion", "transitionFilter",
          "animatePhysics"}


def qn(tag):
    ns, _, loc = tag[1:].partition("}")
    return "%s:%s" % (PREFIX.get(ns, "x"), loc), loc


def esc(v):
    return v.replace("&", "&amp;").replace("<", "&lt;").replace('"', "&quot;")


def load_presets():
    root = ET.parse(os.path.join(CFG, "effects.xml")).getroot()
    out = []
    for el in root.iter():
        attrs = {qn(k)[0]: v for k, v in el.attrib.items()}
        if "presentation:preset-id" in attrs and attrs.get("presentation:preset-class") != "media-call" \
                and len(el):            # "random" is an empty placeholder: Impress picks a real effect
            out.append(el)
    return out


def load_transitions():
    root = ET.parse(os.path.join(CFG, "transitions.xml")).getroot()
    out = []
    for par in root:
        tf = [c for c in par if qn(c.tag)[1] == "transitionFilter"]
        if not tf:
            continue
        a = {qn(k)[0]: v for k, v in tf[0].attrib.items()}
        pid = {qn(k)[0]: v for k, v in par.attrib.items()}.get("presentation:preset-id", "")
        out.append((pid, a.get("smil:type"), a.get("smil:subtype"), a.get("smil:direction") == "reverse",
                    a.get("smil:fadeColor")))
    return out


def effect_duration(el):
    """End time (s) of an effect node's children."""
    end = 0.0
    for c in el.iter():
        a = {qn(k)[0]: v for k, v in c.attrib.items()}
        b = float(re.sub(r"s$", "", a.get("smil:begin", "0") or "0") or 0) if \
            re.match(r"^[\d.]+s?$", a.get("smil:begin", "0") or "0") else 0.0
        d = a.get("smil:dur")
        if d and re.match(r"^[\d.]+s?$", d):
            end = max(end, b + float(d.rstrip("s")))
    return end


def ser(el, target, over=None, scale=1.0, top=True, sub_item=None):
    """Serialise a preset node for one target. over: attribute overrides for the effect node."""
    name, loc = qn(el.tag)
    attrs = {qn(k)[0]: v for k, v in el.attrib.items()}
    if top and over:
        attrs.update({k: v for k, v in over.items() if v is not None})
        for k in [k for k, v in over.items() if v is None]:
            attrs.pop(k, None)
    if not top and scale != 1.0:
        for k in ("smil:dur", "smil:begin"):
            v = attrs.get(k)
            if v and re.match(r"^[\d.]+s?$", v):
                attrs[k] = "%gs" % round(float(v.rstrip("s")) * scale, 4)
    if loc in LEAVES or (loc == "iterate" and top):
        attrs["smil:targetElement"] = target
        if sub_item:
            attrs["anim:sub-item"] = sub_item
    if loc == "iterate" and top:
        kids_target = None
    else:
        kids_target = target
    a = "".join(' %s="%s"' % (k, esc(v)) for k, v in attrs.items())
    kids = "".join(ser(c, kids_target if loc != "iterate" else None, None, scale, False, sub_item)
                   if not (loc == "iterate" and top) else ser_plain(c, scale) for c in el)
    return "<%s%s>%s</%s>" % (name, a, kids, name) if kids else "<%s%s/>" % (name, a)


def ser_plain(el, scale):
    """Children of an iterate node: no target (the iterate node carries it)."""
    name, loc = qn(el.tag)
    attrs = {qn(k)[0]: v for k, v in el.attrib.items()}
    if scale != 1.0:
        for k in ("smil:dur", "smil:begin"):
            v = attrs.get(k)
            if v and re.match(r"^[\d.]+s?$", v):
                attrs[k] = "%gs" % round(float(v.rstrip("s")) * scale, 4)
    a = "".join(' %s="%s"' % (k, esc(v)) for k, v in attrs.items())
    kids = "".join(ser_plain(c, scale) for c in el)
    return "<%s%s>%s</%s>" % (name, a, kids, name) if kids else "<%s%s/>" % (name, a)


class Fx:
    """One effect to place: preset node, target id, and timing options."""

    def __init__(self, preset, target, node="on-click", delay=0.0, dur=None, repeat=None, rewind=False,
                 accel=None, decel=None, group=None, sub_item=None, sound=None):
        self.preset, self.target, self.node = preset, target, node
        self.delay, self.dur, self.repeat, self.rewind = delay, dur, repeat, rewind
        self.accel, self.decel, self.group, self.sub_item = accel, decel, group, sub_item
        self.sound = sound

    def length(self):
        d = self.dur if self.dur is not None else effect_duration(self.preset)
        rep = 1.0 if self.repeat in (None, "indefinite") else float(self.repeat)
        return self.delay + d * rep

    raw = None                      # ready-made XML (iterate nodes built by hand)

    def xml(self):
        if self.raw:
            return self.raw
        base = effect_duration(self.preset)
        scale = (self.dur / base) if (self.dur and base) else 1.0
        over = {"presentation:node-type": self.node, "smil:begin": "%gs" % self.delay}
        if self.repeat is not None:
            over["smil:repeatCount"] = str(self.repeat)
        if self.rewind:
            over["smil:fill"] = "remove"
        if self.accel is not None:
            over["smil:accelerate"] = str(self.accel)
        if self.decel is not None:
            over["smil:decelerate"] = str(self.decel)
        if self.group is not None:
            over["presentation:group-id"] = str(self.group)
        x = ser(self.preset, self.target, over, scale, True, self.sub_item)
        if self.sound:                  # "Sound" in the effect options: an audio node inside the effect
            end = x.rfind("</")
            x = x[:end] + '<anim:audio smil:begin="0s" xlink:href="%s"/>' % esc(self.sound) + x[end:]
        return x


def sequence(effects, root_attrs='presentation:node-type="main-sequence"', click="indefinite"):
    """Main or interactive sequence: click groups -> with/after groups -> effects.
    click: begin of a click group - "indefinite" (next click) in the main sequence, "<id>.click" in an
    interactive sequence (Impress keeps the trigger on every click group, not on the sequence)."""
    groups = []                     # [[(begin, [fx...]), ...], ...]
    for fx in effects:
        if fx.node == "on-click" or not groups:
            groups.append([[0.0, [fx]]])
        elif fx.node == "with-previous":
            groups[-1][-1][1].append(fx)
        else:                       # after-previous: new timed group after the previous one ends
            b, prev = groups[-1][-1]
            groups[-1].append([b + max(f.length() for f in prev), [fx]])
    out = []
    for g in groups:
        # a click group waits for a click, unless its first effect starts on its own (only possible
        # for the first group of a sequence: "with previous"/"after previous" as the first effect)
        begin = click if g[0][1][0].node == "on-click" else "0s"
        out.append('<anim:par smil:begin="%s" smil:fill="hold">%s</anim:par>' % (
            begin, "".join('<anim:par smil:begin="%gs" smil:fill="hold">%s</anim:par>' % (
                b, "".join(f.xml() for f in fx)) for b, fx in g)))
    return "<anim:seq %s>%s</anim:seq>" % (root_attrs, "".join(out))


# ---- build the slides with UNO ------------------------------------------------------------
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
            return pr, cx.ServiceManager, cx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", cx), cx
        except Exception:
            time.sleep(0.5)
    pr.kill()
    sys.exit("could not connect to LibreOffice")


proc, smgr, desk, ctx = start_office()
doc = desk.loadComponentFromURL("private:factory/simpress", "_blank", 0, (pv("Hidden", True),))
pages = doc.DrawPages
gp = smgr.createInstanceWithContext("com.sun.star.graphic.GraphicProvider", ctx)
W, H = 28000, 15750
for i in range(doc.MasterPages.Count):
    m = doc.MasterPages.getByIndex(i)
    m.Width, m.Height = W, H
    m.BorderLeft = m.BorderRight = m.BorderTop = m.BorderBottom = 0


def page(i, layout=20):
    while pages.Count <= i:
        pages.insertNewByIndex(pages.Count - 1)
    pg = pages.getByIndex(i)
    pg.Width, pg.Height = W, H
    pg.Layout = layout
    return pg


def shape(pg, kind, name, x, y, w, h, text="", color=0x4472C4):
    s = doc.createInstance("com.sun.star.drawing." + kind)
    pg.add(s)
    s.Position, s.Size = Point(x, y), Size(w, h)
    s.Name = name
    if kind not in ("LineShape", "GraphicObjectShape", "TableShape", "GroupShape"):
        try:
            s.FillColor = color
            s.LineColor = 0x1F3864
        except Exception:
            pass
    if text:
        s.setString(text)
        try:
            s.CharHeight = 12
            s.CharFontName = "DejaVu Sans"
            s.CharColor = 0xFFFFFF if kind != "TextShape" else 0x000000
        except Exception:
            pass
    return s


def picture(pg, name, fn, x, y, w, h):
    s = doc.createInstance("com.sun.star.drawing.GraphicObjectShape")
    pg.add(s)
    s.Graphic = gp.queryGraphic((pv("URL", uno.systemPathToFileUrl(os.path.join(ASSETS, fn))),))
    s.Position, s.Size = Point(x, y), Size(w, h)
    s.Name = name
    return s


presets = load_presets()
transitions = load_transitions()
targets = {}                    # shape name -> list of effect plans (filled below)
plans = []                      # per slide: list of (kind, payload)

# slide 1: title slide
p = page(0, 0)
p.getByIndex(0).setString("Animation and transition test deck")
p.getByIndex(0).Name = "title"
p.getByIndex(1).setString("Every Impress effect preset, trigger and text build")
p.getByIndex(1).Name = "subtitle"
plans.append([("main", [("subtitle", "ooo-entrance-fade-in", None, {})])])

# gallery slides: 12 shapes each, one preset per shape
cols, rows = 4, 3
gw, gh = 6000, 3600
k = 0
slide_no = 1
while k < len(presets):
    p = page(slide_no)
    main = []
    for j in range(PER_SLIDE):
        if k >= len(presets):
            break
        el = presets[k]
        a = {qn(x)[0]: v for x, v in el.attrib.items()}
        label = a["presentation:preset-id"].replace("ooo-", "").replace("libo-", "")
        if a.get("presentation:preset-sub-type"):
            label += " / " + a["presentation:preset-sub-type"]
        r, c = divmod(j, cols)
        nm = "fx%03d" % k
        kind = "EllipseShape" if j % 3 == 1 else "RectangleShape"
        shape(p, kind, nm, 800 + c * (gw + 700), 1200 + r * (gh + 700), gw, gh, label,
              [0x4472C4, 0xC0504D, 0x9BBB59, 0x8064A2][c])
        main.append((nm, k, None, {}))
        k += 1
    plans.append([("main", main)])
    slide_no += 1


def preset_named(pid, sub=None):
    for i, el in enumerate(presets):
        a = {qn(x)[0]: v for x, v in el.attrib.items()}
        if a["presentation:preset-id"] == pid and (sub is None or a.get("presentation:preset-sub-type") == sub):
            return i
    return None


# timing slide: every trigger type and timing option
p = page(slide_no)
names = ["auto_start", "click1", "with_prev", "after_prev", "delay_1500", "dur_3s", "repeat_3",
         "repeat_until_end", "rewind", "accel_decel", "fast_0_3s", "multi"]
for j, nm in enumerate(names):
    r, c = divmod(j, cols)
    shape(p, "RectangleShape", nm, 800 + c * (gw + 700), 1200 + r * (gh + 700), gw, gh, nm.replace("_", " "))
fade, fly, spin = preset_named("ooo-entrance-fade-in"), preset_named("ooo-entrance-fly-in", "from-left"), \
    preset_named("ooo-emphasis-spin")
wipe, out_ = preset_named("ooo-entrance-wipe", "from-left"), preset_named("ooo-exit-fade-out")
plans.append([("main", [
    ("auto_start", fade, None, {"node": "after-previous"}),
    ("click1", fly, None, {}),
    ("with_prev", fade, None, {"node": "with-previous"}),
    ("after_prev", wipe, None, {"node": "after-previous"}),
    ("delay_1500", fade, None, {"delay": 1.5}),
    ("dur_3s", fly, None, {"dur": 3.0}),
    ("repeat_3", spin, None, {"repeat": 3, "node": "after-previous"}),
    ("repeat_until_end", spin, None, {"repeat": "indefinite"}),
    ("rewind", preset_named("ooo-emphasis-grow-and-shrink"), None, {"rewind": True}),
    ("accel_decel", fly, None, {"accel": 0.5, "decel": 0.5}),
    ("fast_0_3s", wipe, None, {"dur": 0.3, "node": "with-previous", "delay": 0.25}),
    ("multi", fade, None, {"sound": BEEP}),
    ("multi", spin, None, {"node": "after-previous"}),
    ("multi", out_, None, {"node": "after-previous", "delay": 0.5}),
])])
slide_no += 1

# text builds
p = page(slide_no, 1)                         # title + outline placeholder
p.getByIndex(0).setString("Text builds")
p.getByIndex(0).Name = "tb_title"
body = p.getByIndex(1)
body.Name = "tb_outline"
lines = [("Synthesis of the ligand", 0), ("Schlenk line, dry THF", 1), ("Complexation with Cu(I)", 0),
         ("Characterisation: 1H NMR, UV-vis", 0), ("Single crystals from CH2Cl2", 1)]
body.setString("\n".join(t for t, _ in lines))
en = body.Text.createEnumeration()
i = 0
while en.hasMoreElements():
    para = en.nextElement()
    para.NumberingLevel = lines[i][1]
    i += 1
shape(p, "TextShape", "tb_words", 15000, 4000, 11000, 1400, "Appears word by word, flying in")
shape(p, "TextShape", "tb_letters", 15000, 6200, 11000, 1400, "Typewriter: letter by letter")
tb3 = shape(p, "TextShape", "tb_paras_after", 15000, 8600, 11000, 3600,
            "First point\nSecond point\nThird point")
plans.append([("textgroup", ("tb_outline", fly, [k_ for k_, (_, lvl) in enumerate(lines) if lvl == 0],
                             len(lines), "on-click")),
              ("iterate", ("tb_words", preset_named("ooo-entrance-fly-in", "from-bottom"), "by-word", "0.05s")),
              ("iterate", ("tb_letters", preset_named("ooo-entrance-appear"), "by-letter", "0.1s")),
              ("textgroup", ("tb_paras_after", fade, [0, 1, 2], 3, "after-previous"))])
slide_no += 1

# objects: picture, GIF, group, table, line, and an interactive trigger
p = page(slide_no)
picture(p, "pic_png", "triangle.png", 800, 1200, 5000, 4000)
picture(p, "pic_gif", "anim.gif", 6600, 1200, 4000, 4000)
g1 = shape(p, "RectangleShape", "grp_a", 11500, 1200, 3000, 2000, "A")
g2 = shape(p, "EllipseShape", "grp_b", 14800, 2400, 3000, 2000, "B")
col = smgr.createInstanceWithContext("com.sun.star.drawing.ShapeCollection", ctx)
col.add(g1)
col.add(g2)
grp = p.group(col)
grp.Name = "group1"
tbl = doc.createInstance("com.sun.star.drawing.TableShape")
p.add(tbl)
tbl.Position, tbl.Size = Point(19000, 1200), Size(8000, 3000)
tbl.Name = "table1"
model = tbl.Model
model.Rows.insertByIndex(0, 1)
model.Columns.insertByIndex(0, 1)
for cc in range(model.Columns.Count):          # a new column has no width of its own: give both one
    model.Columns.getByIndex(cc).Width = 4300
for rr in range(model.Rows.Count):
    for cc in range(model.Columns.Count):
        model.getCellByPosition(cc, rr).setString("r%dc%d" % (rr + 1, cc + 1))
ln = doc.createInstance("com.sun.star.drawing.LineShape")
p.add(ln)
ln.Position, ln.Size = Point(800, 7000), Size(9000, 0)
ln.LineWidth = 80
ln.Name = "line1"
shape(p, "RectangleShape", "button", 800, 11000, 5000, 2000, "Show answer", 0x2E7D32)
shape(p, "TextShape", "answer", 7000, 11000, 12000, 2000, "Answer: the Stokes shift is 6200 cm-1")
plans.append([("main", [("pic_png", fade, None, {}),
                        ("pic_gif", preset_named("ooo-entrance-zoom"), None, {"node": "with-previous"}),
                        ("group1", spin, None, {"node": "after-previous"}),
                        ("table1", wipe, None, {}),
                        ("line1", preset_named("ooo-entrance-wipe", "from-left"), None, {"node": "after-previous"}),
                        ("pic_png", preset_named("ooo-motionpath-right"), None, {}),
                        ("pic_gif", out_, None, {"node": "with-previous"})]),
              ("interactive", ("button", [("answer", preset_named("ooo-entrance-fly-in", "from-bottom"), None, {}),
                                          ("answer", preset_named("ooo-emphasis-font-color"), None,
                                           {"node": "after-previous"}),
                                          ("answer", spin, None, {})]))])
slide_no += 1

# transitions: a different preset on every slide, varying speed and advance mode
speeds = ["fast", "medium", "slow"]
for i in range(pages.Count):
    pg = pages.getByIndex(i)
    pid, ttype, tsub, rev, fadecolor = transitions[i % len(transitions)]
    try:
        pg.TransitionType = uno.getConstantByName("com.sun.star.animations.TransitionType." + ttype.upper())
        pg.TransitionSubtype = uno.getConstantByName("com.sun.star.animations.TransitionSubType." + tsub.upper())
        pg.TransitionDirection = not rev
        if fadecolor:
            pg.TransitionFadeColor = int(fadecolor.lstrip("#"), 16)
    except Exception as ex:
        print("transition %s not set: %s" % (pid, ex))
    try:
        pg.Speed = uno.Enum("com.sun.star.presentation.AnimationSpeed", speeds[i % 3].upper())
    except Exception:
        pass
    if i % 4 == 3:
        try:
            pg.TransitionDuration = 1.75               # custom duration (LibreOffice 6+)
        except Exception:
            pass
    if i % 5 == 4:
        pg.Change = 1                                  # advance automatically after ...
        pg.Duration = 4                                # ... 4 seconds
    if i % 7 == 6:
        pg.Sound = BEEP                                # transition sound
    pg.Name = "slide%02d" % (i + 1)

tmp1 = os.path.join(prof, "stage1.odp")
doc.storeToURL(uno.systemPathToFileUrl(tmp1), (pv("FilterName", "impress8"),))
try:
    doc.close(True)
except Exception:                   # LibreOffice 6.4 can crash closing a slide show with sounds: restart it
    proc.kill()
    proc.wait()
    proc, smgr, desk, ctx = start_office()

# ---- inject the animations into content.xml -----------------------------------------------
zin = zipfile.ZipFile(tmp1)
c = zin.read("content.xml").decode("utf-8")
counter = [0]


def new_id():
    counter[0] += 1
    return "fxid%d" % counter[0]


ids = {}


def shape_id(name):
    """Give the shape (by draw:name) an id usable as an animation target."""
    global c
    if name in ids:
        return ids[name]
    m = re.search(r'<(draw:[\w-]+|table:table)\b[^>]*?\bdraw:name="%s"[^>]*>' % re.escape(name), c)
    if not m:
        raise SystemExit("shape %s not found" % name)
    ex = re.search(r'\bxml:id="([^"]+)"', m.group(0))
    if ex:
        ids[name] = ex.group(1)
        return ids[name]
    ident = new_id()
    tag = m.group(0)
    new = tag.replace(" draw:name=", ' xml:id="%s" draw:id="%s" draw:name=' % (ident, ident), 1)
    c = c[:m.start()] + new + c[m.end():]
    ids[name] = ident
    return ident


def para_ids(name, count):
    """Give the first `count` paragraphs of a text shape xml:ids (paragraph animation targets)."""
    global c
    m = re.search(r'<draw:[\w-]+\b[^>]*?\bdraw:name="%s"[^>]*>' % re.escape(name), c)
    tag = m.group(0).split()[0][1:]
    end = c.find("</%s>" % tag, m.end())
    seg = c[m.end():end]
    out = []

    def sub(mp):
        if len(out) >= count:
            return mp.group(0)
        ident = new_id()
        out.append(ident)
        return '<text:p xml:id="%s"' % ident
    seg2 = re.sub(r"<text:p(?=[\s>/])", sub, seg)
    c = c[:m.end()] + seg2 + c[end:]
    return out


page_spans = list(re.finditer(r"<draw:page\b.*?</draw:page>", c, re.S))
assert len(page_spans) == len(plans), (len(page_spans), len(plans))
inserts = []
injected = 0
for si in range(len(plans) - 1, -1, -1):
    main_fx, extra = [], []
    for kind, payload in plans[si]:
        if kind == "main":
            for nm, pidx, _, opt in payload:
                el = presets[pidx] if isinstance(pidx, int) else presets[preset_named(pidx)]
                main_fx.append(Fx(el, shape_id(nm), **opt))
        elif kind == "textgroup":
            nm, pidx, top_paras, npar, node = payload
            pids = para_ids(nm, npar)
            shape_id(nm)
            for n_, pi in enumerate(top_paras):
                main_fx.append(Fx(presets[pidx], pids[pi], node=node, group=si + 1))
        elif kind == "iterate":
            nm, pidx, itype, interval = payload
            fx = Fx(presets[pidx], shape_id(nm))
            body_xml = fx.xml()
            # wrap the effect's behaviour nodes in an iterate node (Impress' "animate text by word/letter")
            mpar = re.match(r"(<anim:par\b[^>]*>)(.*)(</anim:par>)$", body_xml, re.S)
            inner = re.sub(r'\s+smil:targetElement="[^"]*"', "", mpar.group(2))
            eff = mpar.group(1).replace("<anim:par", "<anim:iterate", 1)
            eff = eff[:-1] + ' smil:targetElement="%s" anim:iterate-type="%s" anim:iterate-interval="%s">' % (
                shape_id(nm), itype, interval)
            fx.raw = eff + inner + "</anim:iterate>"
            main_fx.append(fx)
        elif kind == "interactive":
            trig, lst = payload
            seqfx = [Fx(presets[pidx], shape_id(nm), **opt) for nm, pidx, _, opt in lst]
            extra.append(sequence(seqfx, 'presentation:node-type="interactive-sequence"',
                                  "%s.click" % shape_id(trig)))
            injected += len(seqfx)
    injected += len(main_fx)
    timing = sequence(main_fx) + "".join(extra)
    inserts.append((si, timing))

page_spans = list(re.finditer(r"<draw:page\b.*?</draw:page>", c, re.S))
for si, timing in sorted(inserts, reverse=True):
    pgx = page_spans[si]
    seg = pgx.group(0)
    root = re.search(r'<anim:par\b[^>]*presentation:node-type="timing-root"[^>]*>', seg)
    notes = seg.find("<presentation:notes")
    pos = notes if notes >= 0 else seg.rfind("</draw:page>")
    if root:
        # after the slide transition, which Impress only recognises as the timing root's first child
        end = seg.rfind("</anim:par>", root.end(), pos)
        seg = seg[:end] + timing + seg[end:]
    else:
        seg = seg[:pos] + '<anim:par presentation:node-type="timing-root">' + timing + "</anim:par>" + seg[pos:]
    c = c[:pgx.start()] + seg + c[pgx.end():]

tmp2 = os.path.join(prof, "stage2.odp")
with zipfile.ZipFile(tmp2, "w") as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "content.xml":
            data = c.encode("utf-8")
        zout.writestr(item, data, compress_type=zipfile.ZIP_STORED if item.filename == "mimetype"
                      else zipfile.ZIP_DEFLATED)

# ---- let LibreOffice open and save it, so the file is exactly what this version writes ------
doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(tmp2), "_blank", 0, (pv("Hidden", True),))
doc.storeToURL(uno.systemPathToFileUrl(OUT), (pv("FilterName", "impress8"),))
doc.close(True)
try:
    desk.terminate()
except Exception:
    pass
proc.wait(timeout=60)
shutil.rmtree(prof, ignore_errors=True)

saved = zipfile.ZipFile(OUT).read("content.xml").decode("utf-8")
kept = len(re.findall(r'presentation:preset-class="(?!media-call)', saved))
print("%s: %d slides, %d effects written, %d effects after LibreOffice re-saved it" % (
    OUT, len(plans), injected, kept))

"""Negative test for CHECK 2: damage a converted transform deck on purpose and make sure each fault
is reported.

Usage:  python3 tests/geom_negative.py tests/decks/transform_lo24.odp OUT/transform_lo24.pptx
(OUT: a folder where conversion_ppt.py wrote the converted deck, with the same LibreOffice: env
CONVERSION_PPT_SOFFICE picks it, as for the converter.)  CHECK 2 gets the same help as in the
converter: Impress's drawing and the laid-out size of auto-growing boxes, read with LibreOffice.
Exit code 0 when the untouched file passes and every planted fault (a lost flip, an extra half turn,
a polygon point 0.05 mm off, a picture's lost mirror, a text box moved 0.02 mm) is caught."""
import os
import re
import shutil
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import conversion_ppt as C  # noqa: E402


class Context:
    """What the converter knows besides the two files: Impress's drawing (SVG export) and the size
    Impress lays auto-growing boxes out at."""

    def __init__(self, odp, pptx, work):
        self.odp = odp
        self.doc = C.OdpDoc(odp)
        self.oslides = C.scan_odp(self.doc)
        cmd = C.find_soffice()
        if not cmd:
            sys.exit("LibreOffice not found")
        lo = C.LibreOffice(cmd, work)
        sz = self.doc.slide_size()
        got = C.odp_layout_boxes(lo, odp, work, sz[0] if sz else None)
        boxes, drawings = got[0], got[6]
        relaid = C.odp_relaid_geoms(lo, odp, work, self.oslides)
        pairs = self.pairs(C.Package(pptx))
        quiet(C.apply_layout_boxes, self.doc, self.oslides, boxes, C.Report(odp), pairs, relaid)
        self.drawn = C.odp_drawn_items(self.oslides, drawings)

    def pairs(self, pkg):
        out = []
        for si, part in enumerate(pkg.slide_parts()):
            by_name = {p["name"]: p for p in C.scan_pptx_slide(pkg, part)[1]}
            out.append([(o, by_name[o["name"]]) for o in self.oslides[si]["elems"] if o["name"] in by_name])
        return out


def quiet(fn, *args):
    devnull = open(os.devnull, "w")
    old, sys.stdout = sys.stdout, devnull
    try:
        return fn(*args)
    finally:
        sys.stdout = old
        devnull.close()


def check(ctx, pptx, edit):
    """CHECK 2's failure lines for pptx after edit(slide xml) -> slide xml."""
    with tempfile.TemporaryDirectory() as work:
        out = os.path.join(work, "damaged.pptx")
        with zipfile.ZipFile(pptx) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for it in zin.infolist():
                data = zin.read(it.filename)
                if re.match(r"ppt/slides/slide\d+\.xml$", it.filename):
                    data = edit(data.decode("utf-8")).encode("utf-8")
                zout.writestr(it, data)
        rep = C.Report(ctx.odp)
        quiet(C.check_geometry, ctx.pairs(C.Package(out)), rep, None, None, ctx.drawn)
    return [m for lv, _t, m in rep.lines if lv == "fail"]


def in_shape(name, pat, repl):
    """Change the first match of pat inside the shape called name."""
    def edit(s):
        i = s.find('name="%s"' % name)
        if i < 0:
            return s
        j = s.find("</p:sp>", i)
        if j < 0:
            j = s.find("</p:pic>", i)
        return s[:i] + re.sub(pat, repl, s[i:j], count=1) + s[j:]
    return edit


def main():
    odp, pptx = sys.argv[1], sys.argv[2]
    work = tempfile.mkdtemp(prefix="geom_negative_")
    ctx = Context(odp, pptx, work)
    ok = True
    base = check(ctx, pptx, lambda s: s)
    print("%-45s %s" % ("untouched file", "passes" if not base else "FAILS: %s" % base))
    ok &= not base
    faults = [
        ("arrow_rot90flipV", "up-down mirror dropped", in_shape("arrow_rot90flipV", r' flipV="1"', "")),
        ("rect_rot90", "turned half a turn more", in_shape("rect_rot90", r'rot="16200000"', 'rot="5400000"')),
        ("polygon_rot90", "one point 0.05 mm off",
         in_shape("polygon_rot90", r'<a:pt x="1200" y="0"/>', '<a:pt x="1205" y="0"/>')),
        ("picture_flipV", "left-right mirror dropped", in_shape("picture_flipV", r' flipH="1"', "")),
        ("textbox_rot90", "moved 0.02 mm",
         in_shape("textbox_rot90", r'<a:off x="(\d+)"', lambda m: '<a:off x="%d"' % (int(m.group(1)) + 720))),
    ]
    for name, what, edit in faults:
        fails = check(ctx, pptx, edit)
        caught = any("'%s'" % name in m for m in fails)
        print("%-45s %s" % ("%s: %s" % (name, what), "caught" if caught else "NOT CAUGHT %s" % fails))
        ok &= caught
    shutil.rmtree(work, ignore_errors=True)
    print("PASS" if ok else "FAIL")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())

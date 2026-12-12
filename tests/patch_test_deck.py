#!/usr/bin/env python3
"""Add things UNO could not set: neon glow, entrance animations, a draw:id on targets.
Usage: patch_test_deck.py IN.odp OUT.odp"""
import sys, zipfile, re

src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src)
c = zin.read("content.xml").decode("utf-8")

# 1) neon glow on the glow_rect style (+ a soft shadow-free cyan glow)
assert 'glow-radius' in c, "glow missing"

# 2) give targets ids
IDS = {}
def add_id(name, ident):
    global c
    m = re.search(r'<draw:[\w-]+ [^>]*draw:name="%s"[^>]*>' % name, c)
    ex = re.search(r'xml:id="([^"]+)"', m.group(0))
    if ex:
        IDS[ident] = ex.group(1); return
    c, n = re.subn(r'(<draw:[\w-]+ )(draw:name="%s")' % name, r'\1xml:id="%s" draw:id="%s" \2' % (ident, ident), c, count=1)
    assert n == 1, name
    IDS[ident] = ident
for nm, ident in [("rect_text", "anim1"), ("ellipse", "anim2"), ("glow_rect", "anim3")]:
    add_id(nm, ident)

def fade(ident):
    return ('<anim:par smil:begin="next"><anim:par smil:begin="0s"><anim:par smil:begin="0s" smil:fill="hold" '
            'presentation:node-type="on-click" presentation:preset-class="entrance" presentation:preset-id="ooo-entrance-fade-in">'
            '<anim:set smil:begin="0s" smil:dur="0.001s" smil:fill="hold" smil:targetElement="%s" smil:attributeName="visibility" smil:to="visible"/>'
            '<anim:transitionFilter smil:dur="0.5s" smil:targetElement="%s" smil:type="fade" smil:subtype="crossfade"/>'
            '</anim:par></anim:par></anim:par>' % (ident, ident))

def timing(*ids):
    return ('<anim:par presentation:node-type="timing-root"><anim:seq presentation:node-type="main-sequence">'
            + "".join(fade(IDS[i]) for i in ids) + '</anim:seq></anim:par>')

pages = list(re.finditer(r'<draw:page [^>]*>', c))
ends = [m.start() for m in re.finditer(r'</draw:page>', c)]
# insert from the back so offsets stay valid: slide 5 then slide 2
for idx, ids in [(4, ["anim3"]), (1, ["anim1", "anim2"])]:
    pos = ends[idx]
    # animation must come after presentation:notes? ODF puts anim:par after shapes, before presentation:notes
    notes = c.rfind('<presentation:notes', pages[idx].end(), pos)
    ins = notes if notes != -1 else pos
    c = c[:ins] + timing(*ids) + c[ins:]

zout = zipfile.ZipFile(dst, "w")
for item in zin.infolist():
    data = zin.read(item.filename)
    if item.filename == "content.xml":
        data = c.encode("utf-8")
    if item.filename == "mimetype":
        zout.writestr(item, data, compress_type=zipfile.ZIP_STORED)
    else:
        zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED)
zout.close()
print("patched ->", dst)

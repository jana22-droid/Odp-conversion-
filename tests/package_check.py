#!/usr/bin/env python3
"""package_check.py FILE.pptx|FOLDER ... : package rules PowerPoint enforces before it opens a file.

Checks (standard library only):
  * the zip opens, has no duplicate entries and every entry decompresses;
  * every XML part and relationship file is well-formed;
  * every part has a content type ([Content_Types].xml Default by extension or Override), and every
    Override names a part that exists;
  * every internal relationship points to an existing part, relationship ids are unique, and every
    r:id / r:embed / r:link / r:pict used in a part is defined in that part's relationships;
  * slide ids in presentation.xml are unique and >= 256, shape ids are unique on each slide.
Exit code = number of files with problems.
"""
import os
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

CT_NS = "{http://schemas.openxmlformats.org/package/2006/content-types}"
REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def rels_of(name):
    d, b = posixpath.split(name)
    return posixpath.join(d, "_rels", b + ".rels")


def source_of(rels_name):
    d, b = posixpath.split(rels_name)
    return posixpath.join(posixpath.dirname(d), b[:-len(".rels")])


def check(path):
    probs = []
    try:
        z = zipfile.ZipFile(path)
    except Exception as ex:
        return ["cannot open as zip: %s" % ex]
    names = [i.filename for i in z.infolist()]
    dup = sorted({n for n in names if names.count(n) > 1})
    if dup:
        probs.append("duplicate zip entries: %s" % ", ".join(dup[:5]))
    bad = z.testzip()
    if bad:
        probs.append("corrupt zip entry: %s" % bad)
    parts = {n: z.read(n) for n in names if not n.endswith("/")}
    if "[Content_Types].xml" not in parts:
        return probs + ["no [Content_Types].xml"]
    trees = {}
    for n, data in parts.items():
        if n.endswith(".xml") or n.endswith(".rels"):
            try:
                trees[n] = ET.fromstring(data)
            except ET.ParseError as ex:
                probs.append("%s is not well-formed XML (%s)" % (n, ex))
    ct = trees.get("[Content_Types].xml")
    if ct is None:
        return probs
    defaults = {d.get("Extension", "").lower() for d in ct.findall(CT_NS + "Default")}
    overrides = {o.get("PartName", "").lstrip("/") for o in ct.findall(CT_NS + "Override")}
    for o in sorted(overrides):
        if o not in parts:
            probs.append("content type declared for missing part /%s" % o)
    for n in parts:
        if n == "[Content_Types].xml":
            continue
        ext = n.rsplit(".", 1)[-1].lower() if "." in posixpath.basename(n) else ""
        if n not in overrides and ext not in defaults:
            probs.append("part /%s has no content type" % n)
    for rn in [n for n in parts if n.endswith(".rels")]:
        root = trees.get(rn)
        if root is None:
            continue
        src = source_of(rn) if rn != "_rels/.rels" else ""
        ids = {}
        for r in root.findall(REL_NS + "Relationship"):
            rid, tgt, mode = r.get("Id"), r.get("Target", ""), r.get("TargetMode")
            if rid in ids:
                probs.append("%s: relationship id %s used twice" % (rn, rid))
            ids[rid] = tgt
            if mode == "External":
                continue
            full = tgt.lstrip("/") if tgt.startswith("/") else \
                posixpath.normpath(posixpath.join(posixpath.dirname(src), tgt))
            if full.split("#")[0] not in parts:
                probs.append("%s: %s points to missing part %s" % (rn, rid, full))
        if src and src in parts and (src.endswith(".xml")):
            text = parts[src].decode("utf-8", "replace")
            used = set(re.findall(r'\br:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"', text))
            for u in sorted(used - set(ids)):
                probs.append("%s uses relationship %s that is not defined" % (src, u))
    pres = trees.get("ppt/presentation.xml")
    if pres is not None:
        sids = [int(e.get("id", "0")) for e in pres.iter() if e.tag.endswith("}sldId")]
        if len(sids) != len(set(sids)) or any(i < 256 for i in sids):
            probs.append("presentation.xml: slide ids not unique or below 256")
    for n, root in trees.items():
        if re.match(r"ppt/slides/slide\d+\.xml$", n):
            parent = {c: e for e in root.iter() for c in e}

            def in_fallback(e):
                while e is not None:
                    if e.tag.endswith("}Fallback"):
                        return True      # only one branch of mc:AlternateContent is ever read
                    e = parent.get(e)
                return False
            cids = [e.get("id") for e in root.iter() if e.tag.endswith("}cNvPr") and not in_fallback(e)]
            d = sorted({i for i in cids if cids.count(i) > 1})
            if d:
                probs.append("%s: shape id(s) %s used twice" % (n, ", ".join(d[:5])))
    return probs


def main(args):
    files = []
    for a in args:
        if os.path.isdir(a):
            for root, _d, fs in os.walk(a):
                files += [os.path.join(root, f) for f in sorted(fs) if f.lower().endswith(".pptx")]
        else:
            files.append(a)
    nbad = 0
    for f in files:
        probs = check(f)
        print("%s: %s" % (f, "OK" if not probs else "%d problem(s)" % len(probs)))
        for p in probs[:30]:
            print("   " + p)
        nbad += bool(probs)
    print("%d file(s), %d with problems" % (len(files), nbad))
    return nbad


if __name__ == "__main__":
    sys.exit(min(main(sys.argv[1:]), 125))

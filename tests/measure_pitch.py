#!/usr/bin/env python3
"""Render a file with LibreOffice and print, per text box (column), the line pitch and first-line top.
Usage: measure_pitch.py FILE.odp|pptx"""
import os, re, subprocess, sys, tempfile
src = sys.argv[1]
out = tempfile.mkdtemp()
prof = tempfile.mkdtemp()
subprocess.run([os.environ.get("SOFFICE", "soffice"), f"-env:UserInstallation=file://{prof}", "--headless", "--convert-to", "pdf",
                "--outdir", out, src], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=200)
pdf = os.path.join(out, os.path.splitext(os.path.basename(src))[0] + ".pdf")
subprocess.run(["pdftotext", "-bbox", "-f", "1", "-l", "1", pdf, pdf + ".html"], check=True)
html = open(pdf + ".html", encoding="utf-8").read()
words = re.findall(r'<word xMin="([\d.]+)" yMin="([\d.]+)" xMax="([\d.]+)" yMax="([\d.]+)">([^<]*)</word>', html)
cols = {}
for x0, y0, x1, y1, w in words:
    if re.match(r"L\d", w):
        col = int(float(x0) // (4500 / 2540 * 72 / 1.0 * 1))  # crude bucket
        cols.setdefault(col, []).append((float(y0), float(y1), w))
for col in sorted(cols):
    ys = sorted(cols[col])
    tops = [y[0] for y in ys]
    pitch = [(tops[i + 1] - tops[i]) for i in range(len(tops) - 1)]
    print("col %2d first-top %.2fpt  pitch avg %.3fpt  (%s)" % (col, tops[0], sum(pitch) / len(pitch),
                                                             " ".join("%.2f" % p for p in pitch[:3])))

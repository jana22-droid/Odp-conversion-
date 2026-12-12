#!/bin/sh
# cmp.sh SOFFICE ODP PPTX OUTPNG PAGES...
S=$1; O=$2; X=$3; PNG=$4; shift 4
D=$(mktemp -d); cp "$O" $D/a.odp; cp "$X" $D/b.pptx; P=$(mktemp -d)
cd $D && timeout 300 $S -env:UserInstallation=file://$P --headless --convert-to pdf a.odp b.pptx >/dev/null 2>&1
for p in "$@"; do pdftoppm -r 50 -png -f $p -l $p a.pdf oa; pdftoppm -r 50 -png -f $p -l $p b.pdf ob; done
python3 - "$PNG" "$@" <<'PY'
import sys, glob
from PIL import Image, ImageChops
rows=[]
for p in sys.argv[2:]:
    fa=sorted(glob.glob('oa-*%s.png'%p))[-1]; fb=sorted(glob.glob('ob-*%s.png'%p))[-1]
    a=Image.open(fa).convert('RGB'); b=Image.open(fb).convert('RGB'); w,h=a.size
    d=ImageChops.difference(a,b).convert('L').point(lambda v:255 if v>48 else 0)
    r=Image.new('RGB',(w*3,h),'white'); r.paste(a,(0,0)); r.paste(b,(w,0)); r.paste(d.convert('RGB'),(2*w,0)); rows.append(r)
s=Image.new('RGB',(rows[0].size[0],sum(r.size[1] for r in rows))); y=0
for r in rows: s.paste(r,(0,y)); y+=r.size[1]
s.save(sys.argv[1])
PY

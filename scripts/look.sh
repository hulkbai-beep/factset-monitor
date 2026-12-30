#!/bin/bash
# look.sh <exported pdf> <new folder> [resolution] [last page]
# Page pictures p-NN.png and sheets mN.png with three pages each, to see how Google draws the document. The Sheet's PDF has about 350 pages, nearly all of them raw rows: give it a last page.
pdf=$(readlink -f "$1"); d=$2; r=${3:-80}; last=${4:-9999}; [ -f "$pdf" ] && [ -n "$d" ] || { echo "usage: look.sh <pdf> <new folder> [resolution] [last page]"; exit 1; }
mkdir -p "$d" && cd "$d" || exit 1
cp "$pdf" g.pdf; pdfinfo g.pdf 2>/dev/null | grep Pages; pdftoppm -r "$r" -l "$last" -png g.pdf p 2>/dev/null      # poppler complains about "badly formatted numbers" in Google's PDFs: harmless
python3 - <<'P'
from PIL import Image
import glob
f=sorted(glob.glob('p-*.png'))
for k in range(0,len(f),3):
    im=[Image.open(x) for x in f[k:k+3]]; w=sum(i.width for i in im)+20*(len(im)-1); h=max(i.height for i in im); o=Image.new('RGB',(w,h),(120,120,120)); x=0
    for i in im: o.paste(i,(x,0)); x+=i.width+20
    o.save(f'm{k//3+1}.png')
print(len(f),'pages,',(len(f)+2)//3,'sheets')
P

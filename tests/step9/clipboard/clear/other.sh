# GTK at the clipboard, beside ClearClip, as other.ps1 does it on Windows. In a folder with ClearClip, the pictures and gtkclip.py, partner.py
# from tests/step9/linux/clipboard/linux; needs a display. Writes other.txt.
cd "$(dirname "$0")"; rm -f other.txt taken.txt
for f in soft.png rgba-laced.png palette4.png cross.gif soft32.ico disc4.ico turns.cur rgb24.bmp; do
  ./ClearClip put $f 3 & sleep 1
  rm -f g.png; timeout 5 python3 gtkclip.py pic g.png > g.txt; timeout 5 python3 partner.py ask image/bmp -o p.bmp > /dev/null
  python3 - $f "$(cat g.txt)" >> other.txt <<'P'
import sys
from PIL import Image
f=sys.argv[1]; g=Image.open('g.png'); r=g.convert('RGBA'); d=list(r.getdata()); w=list(Image.open('p.bmp').convert('RGB').getdata())
bad=0
if f[-3:] in ('png','gif','bmp'): bad=sum(a[3]!=b[3] or (a[3] and a!=b) for a,b in zip(d,Image.open(f).convert('RGBA').getdata()))
white=sum(any(abs(a[k]-(b[k]*b[3]+255*(255-b[3]))/255)>1.6 for k in range(3)) for a,b in zip(w,d))
print(f"{f}: {sys.argv[2]} {g.mode}, clear {sum(a[3]==0 for a in d)}, half clear {sum(0<a[3]<255 for a in d)}, other than the file {bad}, plain one not on white {white}")
P
  wait
done
timeout 9 python3 gtkclip.py setpic soft.png 3 & sleep 1.2; ./ClearClip take soft.png; echo "from GTK: $(cat taken.txt)" >> other.txt; wait
cat other.txt

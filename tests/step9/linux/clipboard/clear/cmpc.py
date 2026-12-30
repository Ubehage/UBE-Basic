# cmpc.py gtk|ube : what came against soft.png, every dot
import sys
from PIL import Image
s=Image.open("soft.png").convert("RGBA")
def worst(a,b): return max(max(abs(x-y) for x,y in zip(p,q)) for p,q in zip(a.getdata(),b.getdata()))
if sys.argv[1]=="gtk":
    g=Image.open("got.png"); print("gtk got",g.mode,g.size,"same as the file:",g.convert("RGBA").tobytes()==s.tobytes())
else:
    for n,c in (("onred.bmp",(255,0,0)),("onblue.bmp",(0,0,255))):
        g=Image.open(n).convert("RGB").crop((0,0)+s.size); w=Image.alpha_composite(Image.new("RGBA",s.size,c+(255,)),s).convert("RGB")
        print(n,g.size,"greatest difference from the file on that colour:",worst(g,w))

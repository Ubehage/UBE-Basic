# shot.py out.png [x y w h] : a picture of the display $DISPLAY (XGetImage)
import ctypes as C, sys, zlib, struct
x=C.CDLL("libX11.so.6"); P=C.c_void_p
x.XOpenDisplay.restype=P; x.XOpenDisplay.argtypes=[C.c_char_p]
x.XDefaultRootWindow.restype=C.c_ulong; x.XDefaultRootWindow.argtypes=[P]
class Im(C.Structure):
    _fields_=[("w",C.c_int),("h",C.c_int),("off",C.c_int),("fmt",C.c_int),("data",P),("bo",C.c_int),("bu",C.c_int),("bb",C.c_int),("pad",C.c_int),("depth",C.c_int),("bpl",C.c_int),("bpp",C.c_int)]
x.XGetImage.restype=C.POINTER(Im); x.XGetImage.argtypes=[P,C.c_ulong,C.c_int,C.c_int,C.c_uint,C.c_uint,C.c_ulong,C.c_int]
d=x.XOpenDisplay(None)
a=[int(v) for v in sys.argv[2:]] or [0,0,1200,800]
if a[0]<0: a[2]+=a[0]; a[0]=0
if a[1]<0: a[3]+=a[1]; a[1]=0
a[2]=min(a[2],1200-a[0]); a[3]=min(a[3],800-a[1])
i=x.XGetImage(d,x.XDefaultRootWindow(d),*a,0xffffffff,2).contents
b=C.string_at(i.data,i.bpl*i.h); rows=[]
for y in range(i.h):
    r=b[y*i.bpl:y*i.bpl+i.w*4]; o=bytearray(i.w*3); o[0::3]=r[2::4]; o[1::3]=r[1::4]; o[2::3]=r[0::4]; rows.append(b"\0"+bytes(o))
# the pointer (XFixes)
try:
    f=C.CDLL("libXfixes.so.3")
    class Cu(C.Structure): _fields_=[("x",C.c_short),("y",C.c_short),("w",C.c_ushort),("h",C.c_ushort),("xh",C.c_ushort),("yh",C.c_ushort),("s",C.c_ulong),("p",C.POINTER(C.c_ulong))]
    f.XFixesGetCursorImage.restype=C.POINTER(Cu); f.XFixesGetCursorImage.argtypes=[P]; e1=C.c_int(); e2=C.c_int(); f.XFixesQueryExtension.argtypes=[P,C.c_void_p,C.c_void_p]; f.XFixesQueryExtension(d,C.byref(e1),C.byref(e2))
    c=f.XFixesGetCursorImage(d).contents
    for j in range(c.w*c.h):
        v=c.p[j]; X=c.x-c.xh+j%c.w-a[0]; Y=c.y-c.yh+j//c.w-a[1]; al=(v>>24)&255
        if al>127 and 0<=X<i.w and 0<=Y<i.h:
            r=bytearray(rows[Y]); r[1+X*3:4+X*3]=bytes([(v>>16)&255,(v>>8)&255,v&255]); rows[Y]=bytes(r)
except Exception as x1: print("no pointer",x1)
def ch(t,s): return struct.pack(">I",len(s))+t+s+struct.pack(">I",zlib.crc32(t+s))
open(sys.argv[1],"wb").write(b"\x89PNG\r\n\x1a\n"+ch(b"IHDR",struct.pack(">IIBBBBB",i.w,i.h,8,2,0,0,0))+ch(b"IDAT",zlib.compress(b"".join(rows)))+ch(b"IEND",b""))

# shot.py out.png [x y w h] : a picture of the display (DISPLAY)
import ctypes as C, sys, zlib, struct
X=C.CDLL('libX11.so.6'); X.XOpenDisplay.restype=C.c_void_p; X.XDefaultRootWindow.restype=C.c_ulong
X.XGetImage.restype=C.c_void_p
d=X.XOpenDisplay(None); r=X.XDefaultRootWindow(C.c_void_p(d))
a=[int(v) for v in sys.argv[2:6]] or [0,0,1200,800]
im=X.XGetImage(C.c_void_p(d),C.c_ulong(r),a[0],a[1],a[2],a[3],C.c_ulong(0xffffffff),2)
class I(C.Structure): _fields_=[('w',C.c_int),('h',C.c_int),('xo',C.c_int),('f',C.c_int),('data',C.c_void_p),('bo',C.c_int),('bu',C.c_int),('bbo',C.c_int),('pad',C.c_int),('depth',C.c_int),('bpl',C.c_int)]
i=C.cast(im,C.POINTER(I)).contents
b=C.string_at(i.data,i.bpl*i.h); rows=[]
for y in range(i.h):
    l=b[y*i.bpl:y*i.bpl+i.w*4]; o=bytearray(i.w*3); o[0::3]=l[2::4]; o[1::3]=l[1::4]; o[2::3]=l[0::4]; rows.append(b'\0'+bytes(o))
def ch(t,x): return struct.pack('>I',len(x))+t+x+struct.pack('>I',zlib.crc32(t+x))
open(sys.argv[1],'wb').write(b'\x89PNG\r\n\x1a\n'+ch(b'IHDR',struct.pack('>IIBBBBB',i.w,i.h,8,2,0,0,0))+ch(b'IDAT',zlib.compress(b''.join(rows)))+ch(b'IEND',b''))

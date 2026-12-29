# xside.py clip SECONDS : takes the clipboard.  glass SECONDS : is a compositing manager.  theme SECONDS NAME... : is the desktop's settings manager and shows one theme name per second.
import ctypes as C, sys, time, struct
x = C.CDLL("libX11.so.6"); L = C.c_ulong; P = C.c_void_p; I = C.c_int
def f(n, r, *a): g = getattr(x, n); g.restype = r; g.argtypes = a; return g
d = f("XOpenDisplay", P, C.c_char_p)(None); root = f("XDefaultRootWindow", L, P)(d)
w = f("XCreateSimpleWindow", L, P, L, I, I, C.c_uint, C.c_uint, C.c_uint, L, L)(d, root, 0, 0, 1, 1, 0, 0, 0)
A = lambda s: f("XInternAtom", L, P, C.c_char_p, I)(d, s.encode(), 0)
own = f("XSetSelectionOwner", I, P, L, L, L); sync = f("XSync", I, P, I); chg = f("XChangeProperty", I, P, L, L, L, I, I, C.c_char_p, I)
send = f("XSendEvent", I, P, L, I, C.c_long, P)
if sys.argv[1] == "clip":
    own(d, A("CLIPBOARD"), w, 0); sync(d, 0); time.sleep(float(sys.argv[2])); sys.exit()
if sys.argv[1] == "glass":
    own(d, A("_NET_WM_CM_S0"), w, 0); sync(d, 0); time.sleep(float(sys.argv[2])); sys.exit()
serial = 0
def show(theme, blink):
    global serial; serial += 1
    out = struct.pack("<BxxxII", 0, serial, 4)
    pad = lambda b: b + b"\0" * (-len(b) % 4)
    def text(n, v): return struct.pack("<BxH", 1, len(n)) + pad(n) + struct.pack("<II", serial, len(v)) + pad(v)
    def num(n, v): return struct.pack("<BxH", 0, len(n)) + pad(n) + struct.pack("<Ii", serial, v)
    out += num(b"Net/CursorBlinkTime", blink) + text(b"Net/ThemeName", theme.encode()) + struct.pack("<BxH", 2, 5) + pad(b"Color") + struct.pack("<I4H", serial, 1, 2, 3, 4) + text(b"Gtk/FontName", b"Sans 10")
    chg(d, w, A("_XSETTINGS_SETTINGS"), A("_XSETTINGS_SETTINGS"), 8, 0, out, len(out)); sync(d, 0)
show(sys.argv[3], 500); own(d, A("_XSETTINGS_S0"), w, 0)
e = (L * 24)(); e[0] = 33; e[4] = root; e[5] = A("MANAGER"); e[6] = 32; e[7] = 0; e[8] = A("_XSETTINGS_S0"); e[9] = w
send(d, root, 0, 0x20000, e); sync(d, 0); time.sleep(1)
for i, t in enumerate(sys.argv[4:]): show(t, 500 + i); time.sleep(1)
time.sleep(float(sys.argv[2]))

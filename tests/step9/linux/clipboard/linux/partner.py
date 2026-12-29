# partner.py : the other program of the clipboard tests, plain Xlib.
#   own KIND [seconds]        is the owner: silent (never answers), refuse, old (knows only STRING), text:TEXT, incr:BYTES, die:PIECES, stall:PIECES
#   ask TARGET... [-o FILE]   prints type, size and check sum of each target (TARGETS: the list), -o: writes the last one
#   askdie TARGET             asks for something large and ends after the first piece
#   multi TARGET...           asks for all at once (MULTIPLE)
import ctypes as C, sys, time, hashlib, os
x = C.CDLL("libX11.so.6"); L = C.c_ulong; P = C.c_void_p; I = C.c_int
def f(n, r, *a): g = getattr(x, n); g.restype = r; g.argtypes = a; return g
Open = f("XOpenDisplay", P, C.c_char_p); Root = f("XDefaultRootWindow", L, P)
Make = f("XCreateSimpleWindow", L, P, L, I, I, C.c_uint, C.c_uint, C.c_uint, L, L); Sel = f("XSelectInput", I, P, L, C.c_long)
Atom = f("XInternAtom", L, P, C.c_char_p, I); Name = f("XGetAtomName", C.c_char_p, P, L)
SetOwn = f("XSetSelectionOwner", I, P, L, L, L); GetOwn = f("XGetSelectionOwner", L, P, L); Conv = f("XConvertSelection", I, P, L, L, L, L, L)
Chg = f("XChangeProperty", I, P, L, L, L, I, I, P, I); Del = f("XDeleteProperty", I, P, L, L)
Get = f("XGetWindowProperty", I, P, L, L, C.c_long, C.c_long, I, L, C.POINTER(L), C.POINTER(I), C.POINTER(L), C.POINTER(L), C.POINTER(P))
Free = f("XFree", I, P); Pend = f("XPending", I, P); Next = f("XNextEvent", I, P, P); Send = f("XSendEvent", I, P, L, I, C.c_long, P); Sync = f("XSync", I, P, I)
H = C.CFUNCTYPE(I, P, P); quiet = H(lambda a, b: 0); f("XSetErrorHandler", P, H)(quiet)
d = Open(None); w = Make(d, Root(d), 0, 0, 1, 1, 0, 0, 0); Sel(d, w, 0x400000)
A = lambda s: Atom(d, s.encode(), 0); N = lambda a: Name(d, a).decode() if a else "0"
CLIP = A("CLIPBOARD"); INCR = A("INCR")
def event(limit):
    end = time.time() + limit
    while not Pend(d):
        if time.time() > end: return None
        time.sleep(0.0005)
    e = (L * 24)(); Next(d, e); return e
def prop(win, p, delete=1):
    t, fm, n, a, q = L(), I(), L(), L(), P()
    Get(d, win, p, 0, 0x1fffffff, delete, 0, t, fm, n, a, q)
    b = C.string_at(q, n.value * (8 if fm.value == 32 else fm.value // 8)) if q.value else b""
    if q.value: Free(q)
    return t.value, fm.value, b
def longs(b): return [int.from_bytes(b[i:i+8], "little") for i in range(0, len(b), 8)]
def put(win, p, t, fm, b): Chg(d, win, p, t, fm, 0, b, len(b) // (8 if fm == 32 else 1))
def take(p, one=False):                       # what stands in our property, INCR too
    t, fm, b = prop(w, p)
    if t != INCR: return t, b
    out = []; Sync(d, 0)
    while 1:
        e = event(6)
        if e is None: return t, None
        if e[0] & 255 == 28 and e[5] == p and e[7] & 0xffffffff == 0:
            t, fm, b = prop(w, p)
            if t == 0: continue
            if one: os._exit(0)
            if not b: return t, b"".join(out)
            out.append(b)
def ask(target, one=False):
    p = A("PARTNER"); Conv(d, CLIP, A(target), p, w, 0)
    while 1:
        e = event(6)
        if e is None: return "no answer", None
        if e[0] & 255 == 31: break
    if not e[7]: return "refused", None
    t, b = take(p, one); return N(t), b
def tell(target, t, b):
    if b is None: print(target, t); return
    if target == "TARGETS": print("TARGETS", " ".join(N(a) for a in longs(b))); return
    print(target, t, len(b), hashlib.md5(b).hexdigest()[:8], repr(b[:40]) if len(b) < 200 else "")
a = sys.argv[1:]
if a[0] == "ask":
    out = None
    if "-o" in a: out = a[a.index("-o") + 1]; a = a[:a.index("-o")]
    for t in a[1:]:
        s = time.time(); k, b = ask(t); tell(t, k, b)
        if b and len(b) > 1000000: print("  %.2f s" % (time.time() - s))
    if out and b: open(out, "wb").write(b)
elif a[0] == "askdie": ask(a[1], True)
elif a[0] == "multi":
    ps = [A("PART%d" % i) for i in range(len(a) - 1)]; m = A("PAIRS")
    put(w, m, A("ATOM_PAIR"), 32, b"".join(A(t).to_bytes(8, "little") + p.to_bytes(8, "little") for t, p in zip(a[1:], ps)))
    Conv(d, CLIP, A("MULTIPLE"), m, w, 0)
    while 1:
        e = event(6)
        if e is None: print("no answer"); sys.exit()
        if e[0] & 255 == 31: break
    v = longs(prop(w, m)[2])
    for i, t in enumerate(a[1:]):
        if v[i*2+1] == 0: print(t, "refused")
        else: k, b = take(ps[i]); tell(t, N(k), b)
else:
    kind, _, arg = a[1].partition(":"); end = time.time() + float(a[2] if len(a) > 2 else 5)
    SetOwn(d, CLIP, w, 0); Sync(d, 0); going = {}
    U = A("UTF8_STRING"); big = int(arg) if kind == "incr" else 50000000; data = (b"0123456789abcde\n" * (big // 16 + 1))[:big] if kind in ("incr", "die", "stall") else arg.encode()
    while time.time() < end:
        e = event(0.2)
        if e is None: continue
        t = e[0] & 255
        if t == 29: print("lost"); break
        if t == 28 and e[7] & 0xffffffff == 1 and (e[4], e[5]) in going:
            k = going[(e[4], e[5])]
            if kind == "die" and k[1] >= int(arg): os._exit(0)
            if kind == "stall" and k[1] >= int(arg): continue
            b = data[k[0]:k[0]+200000]; k[0] += len(b); k[1] += 1; put(e[4], e[5], U, 8, b)
            if not b: del going[(e[4], e[5])]
        if t == 30 and kind != "silent":
            r = (L * 24)(); r[0] = 31; r[4] = e[5]; r[5] = e[6]; r[6] = e[7]; r[8] = e[9]; n = N(e[7]); ok = kind != "refuse"
            if n == "TARGETS" and ok and kind != "old": put(e[5], e[8], 4, 32, b"".join(z.to_bytes(8, "little") for z in (A("TARGETS"), U)))
            elif n == "STRING" and kind == "old": put(e[5], e[8], A("STRING"), 8, b"old \xe6\xf8\xe5")
            elif n == "UTF8_STRING" and kind == "text": put(e[5], e[8], U, 8, data)
            elif n == "UTF8_STRING" and kind in ("incr", "die", "stall"):
                Sel(d, e[5], 0x400000); going[(e[5], e[8])] = [0, 0]; put(e[5], e[8], INCR, 32, len(data).to_bytes(8, "little"))
            else: ok = False
            r[7] = e[8] if ok else 0; Send(d, e[5], 0, 0, r); Sync(d, 0)

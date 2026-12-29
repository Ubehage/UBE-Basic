/* Structs passed by value, for ByValue.bas (compiler/DESIGN.md "Declares in programs").
   Windows: clang -shared -nostdlib -Wl,/noentry -o shapes.dll shapes.c
   Linux:   cc -shared -fPIC -o libshapes.so shapes.c */
#ifdef _WIN32
#define API __declspec(dllexport)
int _fltused = 1;
#else
#define API
#endif
typedef long long ll;
struct b1 { unsigned char a; };
struct s2 { short a; unsigned char b; };
struct s3 { short a, b, c; };
struct i1 { int a; };
struct i2 { int a, b; };
struct i3 { int a, b, c; };
struct i4 { int a, b, c, d; };
struct f1 { float a; };
struct f2 { float a, b; };
struct f3 { float a, b, c; };
struct f4 { float a, b, c, d; };
struct fi { float a; int b; };
struct ffi { float a, b; int c; };
struct iff { int a; float b, c; };
struct d1 { double a; };
struct d2 { double a, b; };
struct di { double a; int b; };
struct id { int a; double b; };
struct d3 { double a, b, c; };
struct tx { const char *s; char f[6]; };
struct fd { char f[3]; double d; };
struct nest { struct i1 i; struct f1 f; struct d1 d; };
struct arr { short v[5]; };
struct big { ll v[20]; };
API double tb1(int k, struct b1 s, int e) { return k + s.a * 10 + e * 1000; }
API double ts2(int k, struct s2 s, int e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double ts3(int k, struct s3 s, int e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double ti1(int k, struct i1 s, int e) { return k + s.a * 10 + e * 1000; }
API double ti2(int k, struct i2 s, int e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double ti3(int k, struct i3 s, int e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double ti4(int k, struct i4 s, int e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + s.d * 10000 + e * 100000; }
API double tf1(int k, struct f1 s, double e) { return k + s.a * 10 + e * 1000; }
API double tf2(int k, struct f2 s, double e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double tf3(int k, struct f3 s, double e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double tf4(int k, struct f4 s, double e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + s.d * 10000 + e * 100000; }
API double tfi(int k, struct fi s, int e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double tffi(int k, struct ffi s, int e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double tiff(int k, struct iff s, int e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double td1(int k, struct d1 s, double e) { return k + s.a * 10 + e * 1000; }
API double td2(int k, struct d2 s, double e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double tdi(int k, struct di s, int e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double tid(int k, struct id s, int e) { return k + s.a * 10 + s.b * 100 + e * 1000; }
API double td3(int k, struct d3 s, double e) { return k + s.a * 10 + s.b * 100 + s.c * 1000 + e * 10000; }
API double ttx(int k, struct tx s, int e) { return k + (s.s[0] - '0') * 10 + (s.f[0] - '0') * 100 + (s.f[5] - '0') * 1000 + e * 10000; }
API double tfd(int k, struct fd s, int e) { return k + (s.f[0] - '0') * 10 + (s.f[2] - '0') * 100 + s.d * 1000 + e * 10000; }
API double tnest(int k, struct nest s, int e) { return k + s.i.a * 10 + s.f.a * 100 + s.d.a * 1000 + e * 10000; }
API double tarr(int k, struct arr s, int e) { return k + s.v[0] * 10 + s.v[3] * 100 + s.v[4] * 1000 + e * 10000; }
API double tbig(int k, struct big s, int e) { s.v[1] = 0; return k + s.v[0] * 10 + s.v[19] * 100 + e * 1000; }
/* registers run out: the struct goes to memory whole, what follows still gets the last register */
API double full(ll a, ll b, ll c, ll d, ll e, struct i4 s, ll f, ll g) { return a + b + c + d + e + s.a * 10 + s.b * 100 + s.c * 1000 + s.d * 10000 + f * 100000 + g * 1000000; }
API double fullf(double a, double b, double c, double d, double e, double f, double g, struct d2 s, double h, double i) { return a + b + c + d + e + f + g + s.a * 100 + s.b * 1000 + h * 10000 + i * 100000; }
API double mixed(ll a, ll b, ll c, ll d, ll e, ll f, struct id s, double g, struct f2 t, ll h) { return a + b + c + d + e + f + s.a * 100 + s.b * 1000 + g * 10000 + t.a * 100000 + t.b * 1000000 + h * 10000000; }

// A program that knows nothing of UBE uses UbeParts.so through its COM functions, on eight threads at once.
//     gcc -pthread -o Loader Loader.c && ./Loader 300
#include <dlfcn.h>
#include <pthread.h>
#include <stdint.h>
#include <stdio.h>
#include <stdlib.h>
#include <string.h>

typedef struct { uint32_t a; uint16_t b, c; uint8_t d[8]; } Guid;
typedef struct { uint16_t type, r1, r2, r3; union { int32_t number; uint16_t *text; void *object; int64_t all[2]; }; } Variant;
typedef struct { Variant *args; int32_t *named; uint32_t count, namedCount; } Params;
typedef struct { uint16_t code, r; uint16_t *source, *text, *help; uint32_t topic; void *r2, *later; int32_t scode; } Trouble;
typedef struct Object { void **table; } Object;

static const Guid FACTORY = {1, 0, 0, {0xC0, 0, 0, 0, 0, 0, 0, 0x46}},
    DISPATCH = {0x20400, 0, 0, {0xC0, 0, 0, 0, 0, 0, 0, 0x46}}, NONE;
static int (*getClass)(const Guid *, const Guid *, void *), (*classId)(const uint16_t *, Guid *), (*canUnload)(void);
static int bad, rounds = 300;

static void wide(uint16_t *to, const char *s) { while ((*to++ = (unsigned char)*s++)); }
static void narrow(char *to, const uint16_t *s) { if (s) while (*s) *to++ = (char)*s++; *to = 0; }
// a text of COM: 8 bytes in front of it, with its length in bytes in the last four
static uint16_t *newText(const char *s) { size_t n = strlen(s); char *p = malloc(n * 2 + 18); *(uint32_t *)(p + 4) = n * 2; wide((uint16_t *)(p + 8), s); return (uint16_t *)(p + 8); }
static void freeText(uint16_t *t) { if (t) free((char *)t - 8); }
static void wrong(const char *what, const char *got) { __sync_fetch_and_add(&bad, 1); printf("WRONG %s: %s\n", what, got); }
static void release(Object *o) { ((uint32_t (*)(Object *))o->table[2])(o); }

static Object *make(const char *name) {
    uint16_t w[64]; Guid id; Object *f = 0, *o = 0;
    wide(w, name);
    if (classId(w, &id)) { wrong(name, "no class"); return 0; }
    if (getClass(&id, &FACTORY, &f)) { wrong(name, "no factory"); return 0; }
    if (((int (*)(Object *, void *, const Guid *, void *))f->table[3])(f, 0, &DISPATCH, &o)) wrong(name, "no object");
    release(f);
    return o;
}

// Kind 1: call, 2: get, 4: let. The text of an error comes in Said.
static int call(Object *o, const char *name, int kind, Variant *arg, Variant *result, char *said) {
    uint16_t w[64], *names = w; int32_t id, put = -3; Trouble t; int hr;
    Params p = {arg, kind == 4 ? &put : 0, arg != 0, kind == 4};
    wide(w, name); memset(&t, 0, sizeof t); if (result) memset(result, 0, sizeof *result);
    hr = ((int (*)(Object *, const Guid *, uint16_t **, uint32_t, uint32_t, int32_t *))o->table[5])(o, &NONE, &names, 1, 0, &id);
    if (hr) return hr;
    hr = ((int (*)(Object *, int32_t, const Guid *, uint32_t, uint16_t, Params *, Variant *, Trouble *, uint32_t *))o->table[6])(o, id, &NONE, 0, kind, &p, result, &t, 0);
    if (said) narrow(said, t.text);
    freeText(t.source); freeText(t.text); freeText(t.help);
    return hr;
}

static void *work(void *me) {
    for (int k = 0; k < rounds; k++) {
        char s[64], got[256]; Variant a, r; Object *g = make("UbeParts.Gauge");
        if (!g) break;
        sprintf(s, "n%ld-%d", (long)me, k);
        memset(&a, 0, sizeof a); a.type = 8; a.text = newText(s);
        if (call(g, "Label", 4, &a, 0, 0)) wrong("let Label", "failed");
        freeText(a.text);
        if (call(g, "label", 2, 0, &r, 0) || r.type != 8) wrong("get Label", "failed");
        else { narrow(got, r.text); if (strcmp(got, s)) wrong("Label", got); freeText(r.text); }
        a.type = 3; a.number = k;
        call(g, "Value", 4, &a, 0, 0);
        if (call(g, "Twin", 1, 0, &r, 0) || r.type != 9) wrong("Twin", "failed");
        else { Object *t = r.object; if (call(t, "Value", 2, 0, &r, 0) || r.number != 2 * k) wrong("Twin.Value", "failed"); release(t); }
        a.number = 5;
        if (call(g, "Fail", 1, &a, 0, got) == 0 || strcmp(got, "Failed with 5")) wrong("Fail", got);
        if (call(g, "Nowhere", 1, 0, 0, 0) != (int)0x80020006) wrong("Nowhere", "it is there");
        release(g);
    }
    return 0;
}

static long memory(void) { long a, b; FILE *f = fopen("/proc/self/statm", "r"); if (fscanf(f, "%ld %ld", &a, &b) != 2) b = 0; fclose(f); return b * 4; }

int main(int count, char **arg) {
    void *h = dlopen("./UbeParts.so", RTLD_NOW); pthread_t t[8]; long first = 0;
    if (!h) { puts(dlerror()); return 1; }
    getClass = dlsym(h, "DllGetClassObject"); classId = dlsym(h, "UbeClassId"); canUnload = dlsym(h, "DllCanUnloadNow");
    if (count > 1) rounds = atoi(arg[1]);
    for (int turn = 1; turn <= 10; turn++) {
        for (long i = 0; i < 8; i++) pthread_create(&t[i], 0, work, (void *)i);
        for (int i = 0; i < 8; i++) pthread_join(t[i], 0);
        if (canUnload()) wrong("DllCanUnloadNow", "objects are left");
        if (turn == 2) first = memory();
        if (turn % 2 == 0) printf("turn %d: %ld KB\n", turn, memory());
    }
    if (memory() - first > 1000) wrong("memory", "it grows");
    printf("Loader: %d wrong\n", bad);
    return bad != 0;
}

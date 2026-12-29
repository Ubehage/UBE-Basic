/* Plays "the clock was set" for a program: gcc -shared -fPIC clock.c -o clock.so; LD_PRELOAD=./clock.so ./Live 5
   A timer that a set clock would cancel rings after a second, and reading it answers ECANCELED as the kernel does. */
#define _GNU_SOURCE
#include <dlfcn.h>
#include <errno.h>
#include <sys/timerfd.h>
#include <sys/types.h>
static int watched = -1, times = 0;
int timerfd_settime(int fd, int flags, const struct itimerspec *n, struct itimerspec *o) {
    int (*real)(int, int, const struct itimerspec *, struct itimerspec *) = dlsym(RTLD_NEXT, "timerfd_settime");
    struct itimerspec soon = {{0, 0}, {1, 0}};
    if (flags != 3 || times == 2) return real(fd, flags, n, o);
    watched = fd; times++;
    return real(fd, 0, &soon, o);
}
ssize_t read(int fd, void *b, size_t n) {
    ssize_t (*real)(int, void *, size_t) = dlsym(RTLD_NEXT, "read");
    ssize_t r = real(fd, b, n);
    if (fd == watched && r == 8) { errno = ECANCELED; return -1; }
    return r;
}

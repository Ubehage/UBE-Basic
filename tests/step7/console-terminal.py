#!/usr/bin/python3
# Runs ConsoleTerm and ConsoleKeysEnd (given as arguments) on a terminal of their own and types what they wait for.
import os, pty, sys, time, select, termios, signal

def lines_and_echo(fd):
    a = termios.tcgetattr(fd)
    return bool(a[3] & termios.ICANON) and bool(a[3] & termios.ECHO) and bool(a[0] & termios.ICRNL)

# As a shell does it: a process in between waits for the program (without one, Ctrl+Z would do nothing), and tells through a pipe
# the program's number, then each change of its state.
def start(path, env):
    r, w = os.pipe()
    leader, fd = pty.fork()
    if leader == 0:
        signal.signal(signal.SIGTTOU, signal.SIG_IGN)
        pid = os.fork()
        if pid == 0:
            os.setpgid(0, 0); os.tcsetpgrp(0, os.getpid()); signal.signal(signal.SIGTTOU, signal.SIG_DFL)
            os.environ.pop('COLORTERM', None)
            os.environ.update(env)
            os.execv(path, [path])
        os.write(w, b'%d\n' % pid)
        while True:
            st = os.waitpid(pid, os.WUNTRACED)[1]
            os.write(w, b'%d\n' % st)
            if not os.WIFSTOPPED(st): time.sleep(1); os._exit(0)
    os.close(w)
    states = os.fdopen(r)
    return int(states.readline()), fd, states

def until(fd, mark, seconds=10):
    got = b''
    end = time.time() + seconds
    while time.time() < end:
        r, _, _ = select.select([fd], [], [], 0.1)
        if r:
            try: d = os.read(fd, 4096)
            except OSError: return got
            if not d: return got
            got += d
            if mark and mark in got: return got
    return got + b' TIMEOUT'

wrong = 0
def check(what, got, wanted):
    global wrong
    ok = got == wanted
    wrong += not ok
    print(('ok    ' if ok else 'WRONG ') + what + ('' if ok else ': %r, not %r' % (got, wanted)))

KEYS = [('a', b'a', '97'), ('Up', b'\x1b[A', '0 72'), ('Up of the number pad', b'\x1bOA', '0 72'), ('e acute', 'é'.encode(), '233'),
    ('Enter', b'\r', '13'), ('F1', b'\x1bOP', '0 59'), ('F5', b'\x1b[15~', '0 63'), ('F12', b'\x1b[24~', '0 134'), ('Shift+F1', b'\x1b[1;2P', '0 84'),
    ('Ctrl+Left', b'\x1b[1;5D', '0 115'), ('Alt+Home', b'\x1b[1;3H', '0 151'), ('Shift+Tab', b'\x1b[Z', '0 15'), ('Delete', b'\x1b[3~', '0 83'),
    ('Ctrl+PgUp', b'\x1b[5;5~', '0 132'), ('Alt+x', b'\x1bx', '0 45'), ('Backspace', b'\x7f', '8'), ('Ctrl+V', b'\x16', '22'),
    ('Linux console F2', b'\x1b[[B', '0 60'), ('a face', '😀'.encode(), '55357 56832'), ('unknown sequence, then z', b'\x1b[200~z', '122')]

for env in ({}, {'COLORTERM': 'truecolor'}):
    pid, fd, states = start(sys.argv[1], env)
    until(fd, b'<line>\r\n'); os.write(fd, 'Wörld\n'.encode())
    check('line, no key', until(fd, b'<keys>\r\n').decode(), 'Wörld\r\nline Wörld\r\nnone []\r\n<keys>\r\n')
    time.sleep(0.3)
    check('keys at once', lines_and_echo(fd), False)
    for _, b, _ in KEYS: os.write(fd, b); time.sleep(0.02)
    os.write(fd, b'\x1b'); time.sleep(0.2); os.write(fd, b'q')
    got = until(fd, b'<ahead>\r\n').decode()
    check('keys', got, '|' + '|'.join(k[2] for k in KEYS) + '|27|113\r\n<ahead>\r\n')
    os.write(fd, b'xy')
    check('typed ahead, not shown', until(fd, b'<stop>\r\n').decode(), '|120|121|\r\n<stop>\r\n')
    time.sleep(0.2); os.write(fd, b'\x1a'); time.sleep(0.4)
    check('Ctrl+Z stops it', os.WIFSTOPPED(int(states.readline())), True)
    check('the terminal while stopped', lines_and_echo(fd), True)
    os.kill(pid, signal.SIGCONT); time.sleep(0.3)
    check('keys again', lines_and_echo(fd), False)
    os.write(fd, b'k')
    out = until(fd, b'<line2>\r\n').decode()
    check('after the stop', out.replace('^Z', ''), 'after the stop 107\r\n<line2>\r\n')
    time.sleep(0.2)
    check('lines for ReadLine', lines_and_echo(fd), True)
    os.write(fd, b'two\r')
    check('second line', until(fd, b'<eof>\r\n').decode(), 'two\r\nline two\r\n<eof>\r\n')
    os.write(fd, b'\x04')
    full = bool(env)
    check('end and colors', until(fd, b'd\r\n').decode(), 'end True\r\n\x1b[93;44ma' + ('\x1b[38;2;250;128;0;44mb' if full else '\x1b[33;44mb') +
        '\x1b[0m\x1b[104mc\x1b[0md\r\n')
    check('exit code', int(states.readline()), 0)
    os.close(fd)

for how, sig, status in (('end', 0, 0), ('error', 0, 1 << 8), ('wait', signal.SIGINT, 2), ('wait', signal.SIGTERM, 15), ('wait', signal.SIGHUP, 1),
        ('wait', signal.SIGQUIT, 3), ('close', signal.SIGKILL, 9)):
    pid, fd = pty.fork()
    if pid == 0:
        # a second process keeps the terminal alive after the first has ended
        if os.fork() == 0:
            signal.signal(signal.SIGHUP, signal.SIG_IGN); signal.signal(signal.SIGINT, signal.SIG_IGN); signal.signal(signal.SIGQUIT, signal.SIG_IGN)
            time.sleep(3); os._exit(0)
        os.execv(sys.argv[2], [sys.argv[2], how])
    until(fd, b'<ready>\r\n'); time.sleep(0.2)
    before = lines_and_echo(fd) if how in ('wait', 'close') else None
    if sig: os.kill(pid, sig)
    time.sleep(0.2)
    st = os.waitpid(pid, 0)[1] & ~128
    name = how + (' ' + signal.Signals(sig).name if sig else '')
    if before is not None: check(name + ': terminal before', before, how == 'close')
    try: check(name + ': terminal after', lines_and_echo(fd), True)
    except termios.error as e: print('no terminal after', name, e)
    check(name + ': status', st, status)
    os.close(fd)
print('wrong:', wrong)

#!/usr/bin/python3
# Plays a touch screen, a pen tablet and a touchpad through /dev/uinput, for TouchIn.bas. Run as root, in a virtual machine only:
#   python3 touch.py WIDTH HEIGHT       (the screen's size)
# It reads lines from /tmp/touch.pipe:
#   T which what x1 y1 x2 y2     fingers on the screen: which 1, 2 or 3 for both; what 0 down, 1 moves, 2 up
#   P what x y pressure          the pen: what 0 down, 1 moves, 2 up, 3 comes near, 4 goes away; pressure 0 to 1000
#   D what x1 y1 x2 y2           two fingers on the touchpad (0 to 1000 each way)
#   Q                            the end
import fcntl, os, struct, sys, time

EV_KEY, EV_ABS = 1, 3
SLOT, MTX, MTY, TRACK, PRESSURE = 0x2f, 0x35, 0x36, 0x39, 0x18
TOUCH, PEN, FINGER, DOUBLE, STYLUS, LEFT = 0x14a, 0x140, 0x145, 0x14d, 0x14b, 0x110


class Device:
    def __init__(self, name, product, keys, axes, prop):
        self.fd = os.open("/dev/uinput", os.O_WRONLY | os.O_NONBLOCK)
        fcntl.ioctl(self.fd, 0x40045564, EV_KEY)                      # UI_SET_EVBIT
        fcntl.ioctl(self.fd, 0x40045564, EV_ABS)
        for k in keys:
            fcntl.ioctl(self.fd, 0x40045565, k)                       # UI_SET_KEYBIT
        fcntl.ioctl(self.fd, 0x4004556e, prop)                        # UI_SET_PROPBIT
        for code, high, per_mm in axes:
            fcntl.ioctl(self.fd, 0x40045567, code)                    # UI_SET_ABSBIT
            fcntl.ioctl(self.fd, 0x401c5504, struct.pack("=HH6i", code, 0, 0, 0, high, 0, 0, per_mm))      # UI_ABS_SETUP
        fcntl.ioctl(self.fd, 0x405c5503, struct.pack("=4H80sI", 3, 0x1234, product, 1, name.encode(), 0))  # UI_DEV_SETUP
        fcntl.ioctl(self.fd, 0x5501)                                  # UI_DEV_CREATE

    def send(self, *events):
        for kind, code, value in events + ((0, 0, 0),):
            os.write(self.fd, struct.pack("=qqHHi", 0, 0, kind, code, value))


w, h = int(sys.argv[1]), int(sys.argv[2])
screen = Device("UBE test touch screen", 1, [TOUCH], [(0, w - 1, 0), (1, h - 1, 0), (SLOT, 1, 0), (MTX, w - 1, 0), (MTY, h - 1, 0), (TRACK, 65535, 0)], 1)
pen = Device("UBE test pen", 2, [TOUCH, PEN, STYLUS], [(0, w - 1, 10), (1, h - 1, 10), (PRESSURE, 1000, 0)], 0)
pad = Device("UBE test touchpad", 3, [TOUCH, FINGER, DOUBLE, LEFT],
             [(0, 1000, 10), (1, 1000, 10), (SLOT, 1, 0), (MTX, 1000, 10), (MTY, 1000, 10), (TRACK, 65535, 0)], 0)
turn = 0
down = [False, False]


def fingers(device, which, what, places):
    global turn
    out = []
    for i in (0, 1):
        if which & (i + 1):
            out.append((EV_ABS, SLOT, i))
            if what == 0:
                turn += 1
                out.append((EV_ABS, TRACK, turn))
            if what < 2:
                out += [(EV_ABS, MTX, places[i][0]), (EV_ABS, MTY, places[i][1])]
            else:
                out.append((EV_ABS, TRACK, -1))
            down[i] = what < 2
    out.append((EV_KEY, TOUCH, int(down[0] or down[1])))
    if device is pad:
        out += [(EV_KEY, FINGER, int(down[0] != down[1])), (EV_KEY, DOUBLE, int(down[0] and down[1]))]
    if what < 2 and which & 1:
        out += [(EV_ABS, 0, places[0][0]), (EV_ABS, 1, places[0][1])]
    device.send(*out)


path = "/tmp/touch.pipe"
if os.path.exists(path):
    os.unlink(path)
os.mkfifo(path)
os.chmod(path, 0o666)
time.sleep(1.5)
print("ready", flush=True)
hold = os.open(path, os.O_RDWR)                                       # (so it never ends when a writer closes it)
for line in os.fdopen(hold, "r"):
    p = line.split()
    if not p:
        continue
    n = [int(x) for x in p[1:]]
    if p[0] == "T":
        fingers(screen, n[0], n[1], ((n[2], n[3]), (n[4], n[5])))
    elif p[0] == "D":
        fingers(pad, 3, n[0], ((n[1], n[2]), (n[3], n[4])))
    elif p[0] == "P":
        out = [(EV_ABS, 0, n[1]), (EV_ABS, 1, n[2]), (EV_ABS, PRESSURE, n[3])]
        if n[0] in (0, 2):
            out.append((EV_KEY, TOUCH, int(n[0] == 0)))
        if n[0] in (3, 4):
            out.append((EV_KEY, PEN, int(n[0] == 3)))
        pen.send(*out)
    elif p[0] == "Q":
        break
os.unlink(path)

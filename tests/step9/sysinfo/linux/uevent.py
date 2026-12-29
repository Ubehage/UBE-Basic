# uevent.py kernel|udev KEY=VALUE... : tells everyone in this network namespace of a device, as the kernel or udev does (needs its root).
# uevent.py alone PID KEY=VALUE... : the same to one program only, which must not believe it.
import socket, sys, struct
s = socket.socket(16, socket.SOCK_RAW, 15); s.bind((0, 0))
v = [a for a in sys.argv[2:] if "=" in a]; t = b"".join(a.encode() + b"\0" for a in v)
if sys.argv[1] == "udev":
    s.sendto(b"libudev\0" + struct.pack(">I", 0xfeedcafe) + struct.pack("<IIIIIII", 40, 40, len(t), 0, 0, 0, 0)[:28] + t, (0, 2))
elif sys.argv[1] == "kernel": s.sendto(v[0].split("=")[1].encode() + b"@/devices/test\0" + t, (0, 1))
else: s.sendto(v[0].split("=")[1].encode() + b"@/devices/test\0" + t, (int(sys.argv[2]), 0))

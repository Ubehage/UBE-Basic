# logind.py : a stand-in for logind and a screen saver on the private bus of session.sh; plays the scenes one after the other and says what it did.
import dbus, dbus.service, os, sys, time, select
from dbus.mainloop.glib import DBusGMainLoop
from gi.repository import GLib
DBusGMainLoop(set_as_default=True)
bus = dbus.SessionBus(); name = dbus.service.BusName("org.freedesktop.login1", bus)
saver = dbus.service.BusName("org.cinnamon.ScreenSaver", bus)
M = "org.freedesktop.login1.Manager"; S = "org.freedesktop.login1.Session"; PR = "org.freedesktop.DBus.Properties"; SP = "/org/freedesktop/login1/session/_37"
t0 = time.time()
def say(s): print("%s    . %s" % (time.strftime("%T"), s), flush=True)
held = {}
class Manager(dbus.service.Object):
    @dbus.service.method(M, in_signature="ssss", out_signature="h")
    def Inhibit(self, what, who, why, mode):
        r, w = os.pipe(); held[what] = r; say("Inhibit %s by %s: %s (%s)" % (what, who, why, mode))
        f = dbus.types.UnixFd(w); os.close(w); return f
    @dbus.service.method(M, in_signature="s", out_signature="o")
    def GetSession(self, id):
        say("GetSession " + id)
        if id != "auto": raise dbus.exceptions.DBusException("no", name="org.freedesktop.login1.NoSuchSession")
        return SP
    @dbus.service.signal(M, signature="b")
    def PrepareForSleep(self, b): pass
    @dbus.service.signal(M, signature="b")
    def PrepareForShutdown(self, b): pass
class Session(dbus.service.Object):
    @dbus.service.method(PR, in_signature="s", out_signature="a{sv}")
    def GetAll(self, i): return dbus.Dictionary({"Id": "7", "User": dbus.Struct((dbus.UInt32(1000), dbus.ObjectPath("/x")), signature="uo"), "VTNr": dbus.UInt32(7), "Remote": False,
        "TimestampMonotonic": dbus.UInt64(5), "List": dbus.Array([dbus.Struct(("a", 1), signature="si")], signature="(si)"), "Active": True, "LockedHint": False, "Name": "ub\u00e9"}, signature="sv")
    @dbus.service.signal(PR, signature="sa{sv}as")
    def PropertiesChanged(self, i, p, o): pass
    @dbus.service.signal(S)
    def Lock(self): pass
    @dbus.service.signal(S)
    def Unlock(self): pass
class Saver(dbus.service.Object):
    @dbus.service.signal("org.cinnamon.ScreenSaver", signature="b")
    def ActiveChanged(self, b): pass
m = Manager(bus, "/org/freedesktop/login1"); s = Session(bus, SP); v = Saver(bus, "/org/cinnamon/ScreenSaver")
class Portal(dbus.service.Object):
    @dbus.service.signal("org.freedesktop.portal.Settings", signature="ssv")
    def SettingChanged(self, a, b, c): pass
q = Portal(bus, "/org/freedesktop/portal/desktop")
def let_go(what):
    r = held.get(what)
    if r is None: return say(what + " was not held")
    ok = select.select([r], [], [], 0)[0]; say("%s is %s" % (what, "free" if ok else "held"))
def props(**k): s.PropertiesChanged(S, dbus.Dictionary(k, signature="sv"), dbus.Array([], signature="s"))
scenes = [(1.5, lambda: let_go("sleep")), (0, lambda: (say("sleep"), m.PrepareForSleep(True))), (.3, lambda: let_go("sleep")), (.2, lambda: (say("awake"), m.PrepareForSleep(False))),
 (.3, lambda: let_go("sleep")), (.2, lambda: (say("Lock"), s.Lock())), (.2, lambda: (say("LockedHint"), props(LockedHint=True))), (.2, lambda: (say("saver on"), v.ActiveChanged(True))),
 (.2, lambda: (say("saver off"), v.ActiveChanged(False))), (.2, lambda: (say("LockedHint off"), props(LockedHint=False))), (.2, lambda: (say("saver on"), v.ActiveChanged(True))), (.2, lambda: (say("Unlock"), s.Unlock())),
 (.2, lambda: (say("another user"), props(Active=False, IdleHint=False))), (.2, lambda: (say("back, remote"), props(Remote=True, Active=True))),
 (.2, lambda: (say("dark"), q.SettingChanged("org.freedesktop.appearance", "color-scheme", dbus.UInt32(1)))), (.3, lambda: (say("another setting"), q.SettingChanged("org.x", "color-scheme", dbus.UInt32(1)))),
 (.3, lambda: (say("shutdown"), m.PrepareForShutdown(True))), (.4, lambda: let_go("shutdown")), (.1, lambda: (say("not after all"), m.PrepareForShutdown(False))), (.3, lambda: let_go("shutdown")),
 (.1, lambda: os._exit(0))]
def play():
    w, f = scenes.pop(0); f()
    if scenes: GLib.timeout_add(int(scenes[0][0] * 1000), play)
    return False
GLib.timeout_add(1500, play); GLib.MainLoop().run()

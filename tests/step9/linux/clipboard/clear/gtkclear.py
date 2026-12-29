# gtkdnd.py X Y [die] : a GTK window: the left half can be dragged (text, addresses of files, a picture), the right half takes all of that.
# die: it ends in the middle: "die-drag" 0.3 s after its drag began, "die-drop" when something is dropped on it;
# freeze-get: it does nothing for 9 s when its data is asked for
import gi, sys, os
gi.require_version("Gtk", "3.0"); from gi.repository import Gtk, Gdk, GdkPixbuf, GLib
die = sys.argv[3] if len(sys.argv) > 3 else ""
def say(*a): print(*a, flush=True)
w = Gtk.Window(title="GTK"); b = Gtk.Box(homogeneous=True); w.add(b); w.set_default_size(300, 200); w.move(int(sys.argv[1]), int(sys.argv[2]))
s = Gtk.EventBox(); s.add(Gtk.Label(label="drag")); t = Gtk.EventBox(); t.add(Gtk.Label(label="drop")); b.add(s); b.add(t)
A = Gdk.DragAction
s.drag_source_set(Gdk.ModifierType.BUTTON1_MASK, [], A.COPY | A.MOVE)
l = Gtk.TargetList.new([]); l.add_text_targets(1); l.add_uri_targets(2); l.add_image_targets(3, True); s.drag_source_set_target_list(l)
def get(wd, c, d, info, time):
    if die == "freeze-get": import time as t0; t0.sleep(9)
    if info == 1: d.set_text("gtk text \u20ac\nsecond", -1)
    elif info == 2: d.set_uris(["file:///tmp/clip/rgb24.bmp", "file:///tmp/a%20b%E2%82%AC.txt"])
    else: d.set_pixbuf(GdkPixbuf.Pixbuf.new_from_file("/tmp/clip/soft.png"))
def began(wd, c):
    say("gtk begin")
    if die == "die-drag": GLib.timeout_add(700, lambda: os._exit(0))
s.connect("drag-data-get", get); s.connect("drag-begin", began)
s.connect("drag-end", lambda wd, c: say("gtk end", c.get_selected_action().value_names)); s.connect("drag-data-delete", lambda wd, c: say("gtk delete"))
t.drag_dest_set(Gtk.DestDefaults.MOTION | Gtk.DestDefaults.HIGHLIGHT, [], A.COPY | A.MOVE | A.LINK)
l2 = Gtk.TargetList.new([]); l2.add_text_targets(1); l2.add_uri_targets(2); l2.add_image_targets(3, False); l2.add(Gdk.Atom.intern("text/rtf", False), 0, 4); t.drag_dest_set_target_list(l2)
left = [0]
def drop(wd, c, x, y, time):
    if die == "die-drop": os._exit(0)
    n = [a.name() for a in c.list_targets()]; say("gtk drop", c.get_selected_action().value_names, " ".join(n))
    want = [k for k in ("UTF8_STRING", "text/uri-list", "image/png", "text/rtf") if k in n]; left[0] = len(want)
    for k in want: wd.drag_get_data(c, Gdk.Atom.intern(k, False), time)
    if not want: Gtk.drag_finish(c, False, False, time)
    return True
def got(wd, c, x, y, d, info, time):
    n = d.get_target().name(); r = d.get_data()
    if n == "UTF8_STRING": q = d.get_text(); say(" text", len(q or ""), repr((q or "")[:40]))
    elif n == "text/uri-list": say(" uris", d.get_uris())
    elif n == "image/png": p = d.get_pixbuf(); say(" pic", p and (p.get_width(), p.get_height(), p.get_has_alpha())); p and p.savev("got.png", "png", [], [])
    else: say(" ", n, len(r))
    left[0] -= 1
    if left[0] == 0: Gtk.drag_finish(c, True, c.get_selected_action() == A.MOVE, time)
t.connect("drag-drop", drop); t.connect("drag-data-received", got)
w.connect("destroy", Gtk.main_quit); w.show_all(); GLib.timeout_add(25000, Gtk.main_quit); Gtk.main()

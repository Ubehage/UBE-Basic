# gtkclip.py : a GTK program at the clipboard: get | pic FILE.png | settext TEXT | setpic FILE | files FILE... | big N ; the last number: seconds it stays
import gi, sys, hashlib
gi.require_version("Gtk", "3.0"); from gi.repository import Gtk, Gdk, GdkPixbuf, GLib
c = Gtk.Clipboard.get(Gdk.SELECTION_CLIPBOARD); a = sys.argv[1:]
def stay(): GLib.timeout_add(int(float(a[-1]) * 1000), Gtk.main_quit); Gtk.main()
if a[0] == "get":
    t = c.wait_for_text(); print(repr(t) if t is None or len(t) < 200 else (len(t), hashlib.md5(t.encode()).hexdigest()[:8]))
elif a[0] == "pic":
    p = c.wait_for_image(); print(p and (p.get_width(), p.get_height(), p.get_has_alpha()))
    if p: p.savev(a[1], "png", [], [])
elif a[0] == "uris": print(c.wait_for_uris())
elif a[0] == "settext": c.set_text(a[1].encode().decode("unicode_escape"), -1); stay()
elif a[0] == "big": c.set_text("0123456789abcde\n" * (int(a[1]) // 16), -1); stay()
elif a[0] == "setpic": c.set_image(GdkPixbuf.Pixbuf.new_from_file(a[1])); stay()

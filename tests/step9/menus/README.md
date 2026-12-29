# Menus with a real mouse and real keys (step 9.5)

`vb6-lang/measure/m149-menus` compiled by UBE; `expected.txt` is UBE's output, `results.txt` there VB6's. It takes the focus, the mouse and
the keys: run it in the virtual machine "UBE Build W11" only. To get a file and not the console, take `Report.bas` without its `UBE` branch.

What differs from VB6 on purpose:

- Shortcut can be read and set while the program runs (VB6: error 393). WindowList and Name set late are error 451 (VB6 382).
- `Caption = "-"` makes a line, and another text takes it away again. VB6 keeps the line, or refuses with error 395.
- Every item of a menu can be hidden (VB6: error 387 for the last one).
- ScaleHeight is right at once when the last title goes or the first one comes, also on a form that is not shown yet.
- PopupMenu works in the Click of an item of a popup menu (VB6 ignores it).
- KeyUp of the Enter that chose an item of a popup menu comes.
- The frame of a fixed window has the width that Windows gives it today.

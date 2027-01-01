# A menu that changes while it is open

`Open.vbp` opens menus with real keys and the real mouse and changes them while they are open, from a Timer: texts, items that come and go (Load, Unload, Visible), Enabled,
Checked, in the menu itself, in an open submenu, in the menu above one, in the menu bar and in a popup menu; then it says what is open, whether it grew, and what Enter or a
click chooses. 51 cases. Then the same again, each change made by a thread of its own (UBE only). It writes `open.txt` beside the program.

It takes the focus, the keys and the mouse: run it in the virtual machines only, and leave its title uncovered. `Open.exe timer` does only the first half, `Open.exe threads`
only the second; each takes two to three minutes. VB6 compiles the same source and does the first half.

After `::` stands what Windows says is in the open menus: `*` the chosen item, `v` checked, `~` disabled.

`vb6.txt` is what VB6 writes (Windows 11, 2027-01-01), `expected-windows.txt` and `expected-linux.txt` what UBE writes. In the last case of the second half the thread may
still be at work when the program looks. What Windows does and no program can change: when a menu with an open submenu needs another size, all menus close. UBE does
the same on Linux. Where Linux differs, on purpose:

- A menu whose text gets shorter becomes narrower (Windows: it stays wide).
- An item that had the choice is hidden and shown again: Enter chooses nothing (Windows: the first item, which is not lit).
- The item of an open submenu is hidden: the submenu closes at once (Windows: it stays until Esc, with nothing that works in it).
- Right from the last title goes to the first one: the window manager has the system menu.

Tests of MsgBox, InputBox, AppActivate, SendKeys and the error box on Linux. Compile each for Linux, put all in one folder of the VM with
`xt` (temp/lx/core/xt.bas), and set DISPLAY to an X server with a window manager that has no other windows (they were made for Xephyr 1200x800 + metacity).

- `python3 sheet.py out.png 1100 c1.txt`: boxes of M1.bas one after another, keys pressed, answers printed, all pictures on one sheet (c1 styles, c2 long texts, c3 InputBox, c4 languages, c5 at Xft.dpi 192). Line 4 of c1 (counted from 0) must stay open: Esc does nothing there.
- `two.sh` (F2.ube): a form and boxes of two threads at once; threads and open files go back to 4 and 5. `stress.sh` (S1.bas): 6 threads, 150 boxes, three times.
- `err.sh` (F2, M1): timers under a box, the error box with stderr as file, pipe, terminal and in a thread, no display.
- `keys.sh` (F2, K1.bas): SendKeys into the form's own TextBox, into xed and zenity, Caps Lock, faults; AppActivate.
- `more.sh`: Ctrl+C (Mc = M1 with a test procedure in Boxes.BoxCopy), the X, the hints, InputBox's place, unattended (Una.ube), Shell + AppActivate.
- W1.bas: faults that must send nothing. On Windows it was only compiled, not run.

# The mouse rests, and what is below it changes

`Resting.vbp` shows, hides, moves, enables and restacks controls and forms while the mouse does not move, and writes to `resting.txt` which mouse events came. Windows itself sends one
WM_MOUSEMOVE (with WM_SETCURSOR before it) after such changes, whichever window changed; on Linux the library does that (`XEvents.RestingMouse`).

    ubec tests/step9/resting/Resting.vbp Resting.exe
    ubec tests/step9/resting/Resting.vbp Resting -target linux

Run it on a desktop, do not touch the mouse or the keys for about 45 seconds, and compare `resting.txt` with `expected.txt` (`diff --strip-trailing-cr`): it is the same on Windows 11 and on Linux Mint.

`FMenu` opens menus and the list of a combo box by keys while the mouse rests where they come up: a menu chooses nothing until the mouse moves, the list takes the line below the mouse.

VB6 makes the project too (its text has no MouseEnter and MouseLeave). Its events are the same but for a second MouseMove at the same place that sometimes comes: after the
first MouseDown on a button, and when a form is shown or painted.

`VisualStyles=0` stands in the project because Windows sends the message also when a text box with visual styles is enabled or disabled; a classic one, a button or a picture box gets none.

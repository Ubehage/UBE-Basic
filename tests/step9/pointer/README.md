# The mouse pointer changes at once

`MousePointer` and `MouseIcon` of a form or control are seen at once, also while the mouse rests. While a mouse button is held down, the pointer
is that of the control that has the mouse, wherever the mouse goes.

| Project | What it does |
|-----|-----|
| `Pointer.vbp` | The mouse rests over a PictureBox, a Label, the form and a button while the program changes pointers |
| `Held.vbp` | All 16 standard pointers, then changes while a button is held down and the mouse is elsewhere |
| `order/ClickOrder.vbp` | The order and number of MouseDown, Click and MouseUp for seven kinds of controls when Click runs DoEvents, shows a box or a modal form, disables or hides the control or unloads the form. See below |
| `linux/PointerL.vbp` | The first one for Linux: asks the X server (needs libXfixes) which pointer is shown |
| `linux/Clicks.vbp` | Linux: two clicks are a double click by the time between them, also when the program is busy. Writes `clicks.txt` (`linux/clicks-expected.txt`) |
| `linux/Colour.vbp` | Linux: coloured cursors with soft edges, of 48 x 48 dots. It reads the pointer that is shown back from the X server, compares it with the file and draws both |

Each program moves the mouse itself, writes `pointer.txt` beside itself and ends. Compare that with `expected.txt`, `held-expected.txt` or
`linux/expected.txt`. The first two were measured with VB6: its programs write the same lines. (VB6 also accepts the projects.)
"At once" is before the program handles any message, "later" is a moment after.

`Colour` writes `colour.txt`: every line must end with "other than in the file 0". Its window shows the pointer above (on a ground of squares) and the file's
picture below; they must look alike.

`ClickOrder` appends to `clickorder.txt`: `order/expected.txt` on both systems, `order/vb6.txt` is VB6's output (VB6 compiles the same project). Names of controls on the
command line (`ClickOrder Command1 Check1`) test only those; all take about four minutes. A last line with clicks that nothing saw is harmless: they came before the window was
ready and were made again. MouseUp follows Click in every case but Unload, whatever messages ran meanwhile. UBE-Basic differs from VB6 on purpose in two things: VB6 raises a check
box's Click a second time when Click disables or hides it, and refuses to unload the form in the Click of a combo box (error 365).

On Linux the line "PictureBox pointer 5 below Screen's" may say "changed later": the hourglass is animated there.
Run them in a virtual machine: they move the mouse and press its button.

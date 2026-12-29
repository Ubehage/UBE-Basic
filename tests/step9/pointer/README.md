# The mouse pointer changes at once

`MousePointer` and `MouseIcon` of a form or control are seen at once, also while the mouse rests. While a mouse button is held down, the pointer
is that of the control that has the mouse, wherever the mouse goes.

| Project | What it does |
|-----|-----|
| `Pointer.vbp` | The mouse rests over a PictureBox, a Label, the form and a button while the program changes pointers |
| `Held.vbp` | All 16 standard pointers, then changes while a button is held down and the mouse is elsewhere |
| `linux/PointerL.vbp` | The first one for Linux: asks the X server (needs libXfixes) which pointer is shown |

Each program moves the mouse itself, writes `pointer.txt` beside itself and ends. Compare that with `expected.txt`, `held-expected.txt` or
`linux/expected.txt`. The first two were measured with VB6: its programs write the same lines. (VB6 also accepts the projects.)
"At once" is before the program handles any message, "later" is a moment after.

On Linux the line "PictureBox pointer 5 below Screen's" may say "changed later": the hourglass is animated there.
Run them in a virtual machine: they move the mouse and press its button.

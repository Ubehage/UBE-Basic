# Drag and drop inside the program (step 9.5)

`vb6-lang/measure/m151-drag` compiled by UBE; `expected.txt` is UBE's output, `results.txt` there VB6's. It takes the focus and the mouse: run it in
the virtual machine "UBE Build W11" only. To get a file and not the console, take `Report.bas` without its `UBE` branch.

What differs from VB6 on purpose:

- `Drag` in the MouseDown of a button does not press it: no Click (VB6 raises one at once).
- DragOver comes only when the mouse really moved, or the thing under it changed.
- Without a DragIcon, an outline of the control goes with the mouse, over everything on the screen. VB6 means to do the same, but on today's Windows
  its outline is left in pieces.
- `Drag` begun while only the right or the middle button is held ends when that button goes up.
- After `Drag 0` or `Drag 2` in a DragOver the button that is still held gives no MouseUp to what is under it.
- `Drag` of a Shape found by name is error 438 (VB6 does nothing).

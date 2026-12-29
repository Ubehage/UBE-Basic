# MDI (step 9.5)

`MdiUse.vbp` takes the focus: run it in the virtual machine "UBE Build W11" only. `expected.txt` is UBE's output, `vb6.txt` that of the same
program compiled by VB6. `Report.bas` is the common one without its `UBE` branch, so that UBE writes a file too. It loads `rgb24.bmp` from its folder.

`m150-expected.txt` is UBE's output of `vb6-lang/measure/m150-mdi`; `results.txt` there is VB6's.

`errors/run.sh` shows no window and runs anywhere: two MDI forms, a button on an MDI form, a child without an MDI form.

What differs from VB6 on purpose:

- `MDIForm.Caption` is the caption as it was set (VB6: "Frame - [Doc]" while a child is maximized).
- A child may be the owner of a modal form (VB6: error 371).
- `Show` of a child that is visible brings it to the front and makes it the active one (VB6 only moves the focus).
- The menu bar changes at once with the active child: the MDI form's Resize comes before the focus events (VB6: after).
- When the program gets the focus back it goes to the active child (VB6: to a button of the toolbar).
- `New` of the MDI form gives a second MDI window (VB6: error 91).
- ScrollBars and StartUpPosition set late are error 451 (VB6 382); NegotiateToolbars can be read.
- A child's Visible is its own setting while the MDI form is hidden; its WindowState is so while it is hidden itself.
- Align of an added PictureBox is 1 at once (VB6: 0 until it is used).
- The frame of a fixed child has the width that Windows gives it today.

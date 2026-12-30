# Controls with the names of a form's members

A TextBox may be called `Font`, `Caption` or `Left`, and a control in a UserControl `BackColor`. The name is still the form's member (the
UserControl's), for the form and for other modules; `Me!Caption`, `Me("Caption")`, `Controls("Caption")` and `For Each` give the control, and its
events come (`Caption_Change`).

    ubec ControlNames.vbp

VB6 compiles the same project. The program writes `ControlNames.txt`: `expected.txt` is what VB6's program wrote, and UBE's writes the same on
both systems. The window stays open: nine boxes at the left, two at the right, a yellowish UserControl with a box and the text "changed".

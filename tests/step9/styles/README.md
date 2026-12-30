# Today's look

The same form with every control, once with `VisualStyles=1` (`Styles.ube`) and once without (`Classic.ube`). Windows; run it in a virtual machine and look at it.

    ubec Styles.ube Styles.exe
    Styles.exe 10

The argument is how many seconds the form stays. What to look for in `Styles`:

- Buttons, check boxes, option buttons, combo boxes, lists and scroll bars are Windows' present ones; so are the graphical buttons and the boxes in the lists.
- Blue texts are blue, and yellow grounds yellow, also for check boxes, option buttons and frames.
- No sunken edges: picture boxes and the label with an edge have a thin line.

`Classic` looks as a VB6 program does.

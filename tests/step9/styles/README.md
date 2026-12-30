# Today's look

The same form with every control, once as a project is without a setting (`Styles.ube`) and once with `VisualStyles=0` (`Classic.ube`). Run it in a virtual machine and look at it.

    ubec Styles.ube Styles.exe
    Styles.exe 10
    Styles.exe 10 dark

The argument is how many seconds the form stays; `dark` gives every window the dark look with `SetWindowTheme`. On Linux it is the same (`-target linux`). What to look for in `Styles`:

- Windows: buttons, check boxes, option buttons, combo boxes, lists and scroll bars are Windows' present ones; so are the graphical buttons and the boxes in the lists.
  Linux: they look much the same, drawn by the library.
- Blue texts are blue, and yellow grounds yellow, also for check boxes, option buttons and frames.
- No sunken edges: picture boxes and the label with an edge have a thin line.
- Dark: no white corners round the buttons, the arrows of the Data control are white; on Linux the title bar is dark too.

`Classic` looks as a VB6 program does.

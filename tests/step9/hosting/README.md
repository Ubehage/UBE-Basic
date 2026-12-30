# ActiveX controls on UBE's forms

The programs here hold the controls of `../ocx` (`UbeKnobs`) and controls that come with Windows. They send keys and move the mouse, so they belong
on a test machine: leave its mouse and keyboard alone.

    ubec ../ocx/UbeKnobs.vbp UbeKnobs.ocx
    ubec Hosting.vbp Hosting.exe

and the same for `Mouse.vbp`, `Foreign.vbp` and `Old.vbp`. `UbeKnobs.ocx` lies beside the program, or is registered
(`regsvr32 /n /i:user UbeKnobs.ocx`). On Linux: `-target linux`, with `UbeKnobs.so` in this folder and beside the program. Each program writes
what it found to a text file with its name.

| Program | What it does | Expected |
|---|---|---|
| `Hosting` | properties from the `.frm` and `.frx`, members, events, control arrays, Controls.Add, ObjectEvent, WithEvents, sizes, Hide and Show, fonts and pictures, ambient properties, Tab, letters, Enter and Esc, a control on a UserControl (`Wrap.ctl`), unloading | 55 good, 0 wrong, on both systems |
| `Mouse` | clicks in a control, typing after them, a control in a frame that is disabled, hidden and shown again | 11 good, 0 wrong, on both systems |
| `Foreign` | Windows only: the web browser control and Media Player on a form, and a browser made with Controls.Add | 14 good, 0 wrong |
| `Old` | a control of a 32-bit library, and one of a library that is nowhere. The compiler warns about both; loading the form gives error 339 | 2 good, 0 wrong, on both systems |

Look at the screen as well: every Knob must be painted, with its bar, its text box and its button, and stay so when the form changes its color.

The GUID in the `Object=` lines for `UbeKnobs` is not the library's own: the file of that name beside the project is taken.

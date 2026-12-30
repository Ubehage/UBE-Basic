# Controls drawn by GTK (`compiler/DESIGN.md`, "Controls drawn by GTK")

Three projects with `GtkControls=1`. Each needs GTK 4 at run time (on Windows its DLLs beside the program), and the keyboard and the mouse of the screen it is on: **run them
in a virtual machine only**, and start them so that their window comes to the front; else they write that the form is not the active window, and send no keys.
Each writes a text file in the folder it is started in, the same on both systems. With an argument they stay open for a picture, which has to be looked at.

| Project | Tests | Writes | Pictures |
|---|---|---|---|
| `Basics.vbp` | The form, label, text box, buttons, check and option boxes, frame, timer: places, keys, Tab, Enter and Esc, Validate, the focus, control arrays, `Controls.Add`, errors, unloading, a modal form | `basics.txt` = `expected.txt` | `show`; `mix`: with a form of UBE's own controls beside it |
| `Lists.vbp` | List and combo boxes: items, sorting, several selected, check boxes, keys, 20000 items | `lists.txt` = `expected-lists.txt`; `liststime.txt`: how long the 20000 took | `show`, `open`, `open2` (an open list) |
| `Bars.vbp` | Scroll bars, and the mouse on all of them: MouseDown, MouseUp, Click and DblClick, a dragged scroll bar | `bars.txt` = `expected-bars.txt` | `show` |

`Basics missing`, in a folder without GTK's DLLs, writes the error 53 that names the file that is not there: `gtk-4-1.dll`, or the first one that this needs in vain.

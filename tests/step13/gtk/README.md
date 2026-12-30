# Controls drawn by GTK (`compiler/DESIGN.md`, "Controls drawn by GTK")

Nine projects with `GtkControls=1`. Each needs GTK 4 at run time (on Windows its DLLs beside the program), and the keyboard and the mouse of the screen it is on: **run them
in a virtual machine only**, and start them so that their window comes to the front; else they write that the form is not the active window, and send no keys.
Each writes a text file in the folder it is started in, the same on both systems. With an argument they stay open for a picture, which has to be looked at.

| Project | Tests | Writes | Pictures |
|---|---|---|---|
| `Basics.vbp` | The form, label, text box, buttons, check and option boxes, frame, timer: places, keys, Tab, Enter and Esc, Validate, the focus, control arrays, `Controls.Add`, errors, unloading, a modal form | `basics.txt` = `expected.txt` | `show`; `mix`: with a form of UBE's own controls beside it |
| `Lists.vbp` | List and combo boxes: items, sorting, several selected, check boxes, `Columns`, keys, 20000 items | `lists.txt` = `expected-lists.txt`; `liststime.txt`: how long the 20000 took | `show`, `open`, `open2` (an open list) |
| `Bars.vbp` | Scroll bars, and the mouse on all of them: MouseDown, MouseUp, Click and DblClick, a dragged scroll bar | `bars.txt` = `expected-bars.txt` | `show` |
| `Draws.vbp` | Picture box, image and drawing: places and scales, `Line`, `Circle`, `PSet`, `Point`, `Print`, `PaintPicture`, `AutoRedraw`, `Paint`, `Align`, `AutoSize`, `Stretch`, sizes in other scale modes, errors | `draws.txt` = `expected-draws.txt`; `drawstime.txt`: how long 20000 lines and 100 pictures took | `show` |
| `Menus.vbp` | Menus by keys, shortcuts, control arrays, a menu bar that comes and goes, `PopupMenu`, errors | `menus.txt` = `expected-menus.txt` | `show`, `open`, `sub` (a menu in a menu), `popup` |
| `Typing.vbp` | Keys on a form without a control for them, `Screen.ActiveForm` and `ActiveControl` also with a form of the other set, characters that KeyPress changes, `Screen.MousePointer` | `typing.txt` = `expected-typing.txt` | `show`; `wait` writes the keys that are typed by hand, for dead keys |
| `Files.vbp` | Drive, folder and file lists, shape and line | `files.txt` = `expected-files.txt` | `show` |
| `Bound.vbp` | Data binding, and dragging with `DragMode` 1 and with `Drag` | `bound.txt` = `expected-bound.txt` | `show` |
| `Faces.vbp` | Pictures on buttons (`Picture`, `DownPicture`, `DisabledPicture`, `MaskColor`), and `MousePointer` 99 with an icon and with a `.cur` file, which it makes from `picture.ico` | `faces.txt` = `expected-faces.txt` | `show`; `down`: a button is held down (the green disk) |

`Basics missing`, in a folder without GTK's DLLs, writes the error 53 that names the file that is not there: `gtk-4-1.dll`, or the first one that this needs in vain.
On Linux `sh nogtk.sh ./Basics missing` runs it where GTK 4 is hidden from this one program (`libgtk-4.so.1`); nothing is changed outside it.

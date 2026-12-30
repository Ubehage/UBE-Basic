# The OLE container

`BoxForm.frm` has six OLE containers; one was drawn with an object in it (`BoxForm.frx`, as VB6 stores it), and one is bound to a field.
On Windows the test needs Paint, and a small server written for it: `server/UbeBox.cs`, a colored box with a text, two verbs, a menu of its own and
text formats, active in place. The test sends keys and moves the mouse, so it belongs on a test machine.

    ubec OleTest.vbp OleTest.exe
    csc -target:library server/UbeBox.cs
    server\on.bat

`on.bat` registers the server for this user, from the folder where `UbeBox.dll` and the script lie together; `off.bat` takes it away again.
`Picture.bmp` lies beside the program. On Linux: `-target linux`; nothing else is needed. The program writes what it found to `OleTest.txt`.

| Run | What it does | Expected |
|---|---|---|
| `OleTest` on Windows | objects from the `.frx`, a class and a file; Resize and autosize; verbs; Updated 0 to 3; formats, DataText, Copy and Paste; SaveToFile, ReadFromFile, OLE 1's format; a link; in place: menus together, keys, ObjectMove, focus; click, double click, AutoActivate, Enter, the menu of verbs; a file dropped on it; an object in a field of a database | 74 good, 0 wrong. Without a database engine (see `../data/README.md`): 68 good |
| `OleTest dialogs` | the Insert Object and Paste Special dialogs: press Escape in the first, Enter in the next two | 3 good, 0 wrong |
| `OleTest` on Linux | the settings are kept, and every operation gives error 429 | 18 good, 0 wrong |

Look at the screen as well: the picture cut off, zoomed and stretched, the text of the box, and the server's yellow window with its Box menu between File
and View.

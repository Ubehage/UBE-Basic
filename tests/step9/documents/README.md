# User documents

`FirstDoc.dob` is larger than its window, `SecondDoc.dob` has a menu and a UserControl (`Gauge.ctl`), `ThirdDoc.dob` draws and has no scroll bars,
`KnobDoc.dob` holds an ActiveX control of `../ocx` and a picture (`KnobDoc.dox`). `Hands` and `Knobs` send keys and move the mouse, so they belong on
a test machine: leave its mouse and keyboard alone, and let no other window be in front.

    ubec Docs.vbp Docs.exe
    ubec Hands.vbp Hands.exe
    ubec ../ocx/UbeKnobs.vbp UbeKnobs.ocx
    ubec Knobs.vbp Knobs.exe
    ubec DocsDll.vbp Papers.dll
    ubec DocsExe.vbp Papers.exe
    ubec InPapers.bas InPapers.exe
    ubec OnlyDocs.vbp OnlyDocs.dll
    ubec UseDocs.bas UseDocs.exe

On Linux: `-target linux`, with `UbeKnobs.so` and `Papers.so`. `Papers.exe` is for Windows only: on Linux an ActiveX EXE is made as an ordinary program (the compiler says so), and this one has no `Sub Main`, which is an error then.
The components lie beside the programs. Each program writes what it found to a text file
with its name, and its documents leave their `.vbd` files there.

| Program | What it does | Expected |
|---|---|---|
| `Docs` | the events in order, the viewport and the window's size, NavigateTo, GoBack and GoForward, a document that was loaded before, what is saved, two files of one document, `New` | 49 good, 0 wrong, on both systems |
| `Hands` | the scroll bars, the wheel and ContinuousScroll; typing and Tab; buttons, Alt+Left, Alt+Right; menus, their shortcuts and PopupMenu; a modal document; a file that is another program's | 27 good, 0 wrong, on both systems |
| `Knobs` | an ActiveX control on a document, also scrolled; a number and a font that are saved | 7 good, 0 wrong, on both systems |
| `Knobs print` | Windows with a printer: PrintForm of the scrolled document | the whole document is on the page |
| `InPapers` | documents inside an ActiveX DLL (`Papers.dll`), an ActiveX EXE (`Papers.exe`, after `/regserver`) or a `Papers.so` | 5 good, 0 wrong in `Papers.txt` |
| `UseDocs` | an ActiveX DLL with nothing but a document (`OnlyDocs.dll`, `OnlyDocs.so`); its window is there for 3 seconds | `UseDocs.txt`: the texts, then error 438 twice, `done` |

Look at the screen as well: the menus and the buttons above the document, the scroll bars, and the message box about the file.

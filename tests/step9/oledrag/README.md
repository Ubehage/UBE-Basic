# OLE drag and drop (step 9.5)

`OleTwo.vbp`: a program that drags to a second one, while a third copy of it moves the mouse. The second one is the program itself, then `U:\VOle2.exe`
or `U:\BOle2.exe` when they are there: the same project made by VB6 and by UBE. So text, RTF, pictures, metafiles, files, bytes and promised data go
between UBE and UBE, UBE and VB6 and VB6 and UBE. `expected.txt` is UBE's output, `vb6.txt` that of VB6's program.

`m153-expected.txt`: `vb6-lang/measure/m153-ole-drag` made by UBE, with repeated events folded; VB6's output is in that folder.

A picture that something shows through (`soft.png` from `../clipboard/clear`, on `U:\`) keeps its opacity on the way to UBE; VB6 gets it on white.

`promised/`: `Promised.ube` promises a picture and gives it only when asked (`Promised.exe picture`). `net.ps1` starts it, is the target (a .NET window),
moves the mouse and compares every dot with the file: `powershell -ExecutionPolicy Bypass -File net.ps1 soft.png dib` (or `png`: what it asks for first;
also with a picture without clear parts). PNG must be in the list from the start, the source is asked once, 0 dots differ.

All take the focus and the mouse: run them in the virtual machine "UBE Build W11" only.

What differs from VB6 on purpose:

- A press on selected text (or another automatic source) begins to drag only when the mouse moves; a click is a click, with MouseDown, MouseUp and
  Click, and puts the cursor there. VB6 drags at once, so the click is lost.
- A TextBox drags its selection only while that is seen (it has the focus, or HideSelection is False), and never with a PasswordChar.
- Text keeps every letter: it is offered and taken as Unicode as well, and inside the program a NUL stays too.
- Bytes given as text are the text in the user's code page (VB6 makes nonsense of them).
- A FileListBox drags its files, a DirListBox its folder (vbCFFiles), a ListBox with several items chosen all of them, a line each. VB6 drags nothing
  there.
- `Files.Add` alone is enough; VB6 wants `SetData , vbCFFiles` first.
- A bitmap can always be read as vbCFBitmap and as vbCFDIB. There are no palettes (vbCFPalette).
- An index of `Files` that is out of range is error 9 (VB6 -2147352565). `SetData` of text or a number as vbCFFiles is 461 (VB6 5). `Files.Add` and
  `Files.Clear` in the target's events are 425.
- `OLEDrag` in a button's MouseDown does not press it: no Click. After a drag ended by Esc or another mouse button, the button that is still held gives
  no MouseUp to what is under it.
- `OLEDrag` while no button is held: the next button that goes down and up drops it. In VB6 only Esc ends it.
- Text moved to another place in its own TextBox gives one Change, and Undo takes it back in one step (VB6: two).
- The effect that OLEDragOver gives is kept to what the source allows.

# UBE's IDE

An IDE as simple to use as VB6's, for Windows and Linux (owner). What it looks like was approved on 2026-12-29: VB6's layout, menus and keys with
today's look and a dark theme to choose; tabs, side by side if wanted; a question about restarting when code is changed while the program is
stopped; mistakes underlined and listed, VB6's message box as an option ("Auto Syntax Check"); code, running and debugging before the designer.

## One program

`IdeWindows.ube` and `IdeLinux.ube` are ordinary UBE projects of the same modules; only the compiler's `Host` module differs. The compiler and the
debugger's engine are modules inside the IDE: no dll, nothing to install but LLVM. It needs `std-lib/` beside it or one folder up, as the compiler.

- **Checking** happens inside the IDE on a thread of its own: `Driver.Analyse` reads the project with the texts of the editors in place of the files,
  and stops before LLVM. It gives the errors and the `Compilation`, which knows what every name means. The windows (completion, parameter
  help, object and event lists) ask the last one that could be made (`CodeModel`).
- **Compiling** happens in a process of its own: the IDE starts itself with `-ube` before a compiler's command line (`Driver.RunCommand`), with
  `-texts` for what is not saved (also the bytes of a `.frx`) and `-log` for the messages. A failure in there cannot take the user's work with it.
- **Starting** (F5, and Ctrl+F5 for VB6 users' fingers) always compiles the whole project first, shows any errors before anything runs, and then
  starts the program. Owner, 2026-12-29: "VB6 has a feature to "start with a full compile". That is the only option in the UBE IDE." So there
  is no "Compile On Demand", no "Background Compile", and nothing is compiled ahead of F5. Meanwhile the status line says that it is
  compiling, the IDE can be used as always, and the user can cancel.
- **The controls of a project** that the designer shows live run in one more process; see "Live controls".
- **Running** is the debugger's engine (`debugger/Debugger.cls`), asked by a Timer.

## Texts

`TextBuffer` holds a file as lines, each with its own line end, and the file's encoding. What was not changed is written back byte for byte:
VB6's ANSI files, UTF-8 with and without a mark, CRLF and LF, a missing last line end. A letter that the ANSI code page does not have makes the file UTF-8,
which UBE reads (VB6 does not).
The head of a file (VERSION, the controls of a form, the Attribute lines that follow) is not shown, as in VB6; line numbers count from the first
line that is seen. The compiler and the debugger count in the file; `FileLine` and `LineAt` go from one to the other.

The `Attribute` lines of members (`Attribute Value.VB_Description = ...`) are not shown either, as in VB6. They hang on the last line of the statement that they
follow (`TextBuffer.Notes`) and go with it: when lines are moved, cut, copied, pasted inside the IDE, undone and saved. When a member gets another name, its lines get it
too. Such lines in a text that comes from elsewhere are hidden the moment they are pasted. `HidesNotes` switches all this on; it is off for a text that is no module.

All changes go through `TextBuffer.Change` (a range of text replaced by another), which is also what undo and redo repeat.

**Every line has a number** (`LineId`), which it keeps for as long as the text is open: when it is edited, when lines come or go above it, when it is cut and pasted elsewhere, and
when Undo takes it away or brings it back (each step remembers the numbers of its lines). A line that a change cuts in two goes on where its text is; a block that is replaced by one
of as many lines (a comment, an indent) keeps its lines one by one; what is pasted a second time is new. `LineOf` says where a number is now. Marks (bookmarks, breakpoints) belong to
the number, also while the line is away.

**Three texts** of a module are told apart: the one in the editor; the one on the disk, as the IDE read or wrote it last (`DiskFile`, "Files that other programs change"); and the one
that the running program has (`Hold` when the compiler begins, `KeepHeld` when its work is used: what was typed meanwhile is a change that the program does not have).

## The editor

`CodeBox.ctl` draws a `TextBuffer` in a fixed-width font: colours, line numbers, marks, underlines, the list after a dot, parameter help and value
tips (all drawn by itself, so the keyboard stays where it is). `CodeText` splits a line into pieces for the colours and tidies a line when the
cursor leaves it: keywords and known names get their case, operators their blanks. Tidying never touches texts, comments and the indentation,
and keeps blanks that align `As` and comments.

### The code overview

At the right of the text stands the whole module in small, two pixels for a line. `Overview.cls` makes the picture in memory and has the sums for the
mouse, without a window, so `tests/step11/ide/Core` can look at every pixel; `CodeMap.ctl` is its window in `CodeBox`, and `CodeBox.DrawMap` tells it at
the end of each `Draw` what the editor shows.

- **Places.** A long text goes through it in step: at the first line both are at the top, at the last line both are at the end (`FirstFor`), and
  `Pulled` is the way back, so that the mark stays under the mouse. Its width is a seventh of the editor, at most 110 units; below 48 there is none.
- **Speed.** What was drawn of a line is kept in a slot (colour and strength of each pixel) that goes with the line, until `TextBuffer.Changed` says
  that the line is another one. A key costs the drawing of one line, scrolling that of the lines that come in. Then the picture is put together and
  compared with the one that is shown, and only the rows that differ go to the screen, through `[@LivePicture]`.
- **Marks.** The part that the editor shows; the cursor's line, the selection (so also what Find has found), lines with mistakes, breakpoints,
  bookmarks, the running statement and the call that is shown. Each has a colour of the theme. The band of a mistake is faint, so that the code can be seen
  through many of them; the square at its right end is not.
- The Immediate window and Compare have none. View, Code Overview and the same box in Options switch it (setting `Overview`).

### The capitals of names

A name has the capitals of its declaration, as in VB6: `Spelling.bas`, `NameBook`, `CodeModel`.

- *When a line is left*, its names take the capitals of what they mean there: a variable of the procedure, one of the module, a public one, a member after a dot
  (`CodeModel.MemberSpelled`), a control, an event procedure (`form_click` becomes `Form_Click`, `txtname_keypress` `txtName_KeyPress`: the object's name, then the event as
  its class declares it), the parameters of a procedure that is an event's.
- *When a declaration gets other capitals*, every use of it gets them too, in the whole project, also in files that are not open. The same for the name of a control or module
  that gets other capitals in the Properties window. One Undo, in any of the modules, takes back the typing and all of this (`TextBuffer.LinkLast`), but in a module that was changed
  since then. Undo in the designer takes back the name of the control only: the code keeps the capitals, and they are a step of its own there.
- *What belongs together* is found by scope: a local variable in its procedure only, a private name in its module, a public one everywhere but where another of that name is
  nearer. VB6 has one list of names for a whole project and gives a local `total` the capitals of any other `Total`; here two things of one name may be written differently.
- A dotted name whose object is not clear from the text is asked of the compiler's tables (`DefinitionOf`). What stays unclear is left as it is.
- Other capitals are no change of the program: in break mode nothing is compiled for them (`TextBuffer.IsOther`), except inside a string.
- *Speed* (a module of 10,000 lines, in the virtual machine): leaving a line where no declaration changed under 1 ms; giving a public name with 910 uses other
  capitals about 0.1 s, a private one with 1820 uses 0.3 s.

**Input methods.** `CodeBox` shows the text that is being composed in its line, underlined, and moves the rest of the line; a selection goes when the composing begins, as in a text box.
What comes of it arrives as keys, so lists and undo work as with typed text. `KeyAscii` holds no letter above 32767 (Korean, some Chinese) and no emoji: those are taken from
`WindowMessage` (WM_CHAR).

## Definitions, and the library

Shift+F2 (VB6's "Definition", also in the editor's menu) goes to where the name at the cursor is declared, and Ctrl+Shift+F2 back ("Last Position").
Owner, 2026-12-29: "One is that the code editor supports "Go to definition" on names in the code. Just like VB6 does. It also shows the UBECore core that
way. Users can view everything easily. If the user changes the code in the library, then the IDE should copy the procedure into the local project
and leave the original intact. The std-lib is only editable as its own project."

- `CodeModel.DefinitionOf` asks the compiler's own functions (`FindVar`, `FindProc`, `FindSlot`, `FindUdt` ...) from the module that the text is in, so the IDE and the
  compiler agree. Where a parameter has the name of a function, what `Compilation.PartNames` decided for that place counts. Variables of the procedure
  and of the module are looked for in the text, which may be newer than the last check.
- A name of std-lib opens its file in a tab marked "(library)": it can be searched, copied from and followed further. A name without a source (a word of
  the language, a type library's) is answered in the status line.
- A project that names a library of its own (`Library=`, or `-library` in its options) is checked with that library, and its names, tabs and mistakes are
  those of that library too: `CodeModel` reads the names again when the folder changes, and `ModuleDoc.FromLibrary` is the folder that a tab belongs to.
  A folder that is missing, too old or incomplete gives the compiler's message, which has no line, in a box and in the list of errors.
- `ModuleDoc.IsLibrary`: a file below std-lib (or below the project's own library) while the open project is not std-lib's own. It is never written.

## Changing the library

Owner, 2026-12-29, who uses a changed procedure: "I will say only in the project's own code. If the user wants to globally change something for one project, then
they can make a copy of the library." And: "The IDE could give a warning/message that there is a new version, and offer an easy way to compare them." What the compiler does with
such copies is in `compiler/DESIGN.md`, "Changed copies of library procedures in a project"; `OwnCopies.bas` is what the windows need of it, without a window.

- The first change in a library file calls `MainWindow.MayChangeLibrary`, the one place for it. `CopyBox` offers two ways:
  - *Copy the procedure at the cursor into the project* (`OwnCopies.TakeCopy`): it goes into the project's file for that library file, with the same name beside the
    project file (another name if that one is taken), and the line `LibraryCopy=`. The box says which helpers are copied with it. Where a procedure cannot be copied (a form's,
    `Class_Initialize`, the declarations), it says why, and only the second way is left.
  - *A copy of the whole library for this project* (`OwnLibrary`): the folder is copied beside the project, never over an existing one, and `Library=` is written. If the project has such a
    library already, its own project is opened instead.
- A copy file is a `ModuleDoc` with `CopyOf`. It stands under "Library Copies" in the project tree, its tab says "(copy)", and it is saved with the project without asking for a name. Its name is
  the library's, so it cannot be changed.
- The library's own projects (`UBECore.ube`, `WinLib.ube`, `LinLib.ube`) are no programs: `Driver.Analyse` reads such a project as the library that it is and checks all of it (`Driver.LibraryOf`,
  `Compilation.CheckLibrary`). A program that only uses a library is not told of errors inside it.
- `Attribute Name.UBE_CopyOf` is hidden like the other lines of members. `TextBuffer.KeepsCopyMarks`: pasted into any other text, or under another name, a procedure is an ordinary one, and
  the line is left out.
- `CodeModel` sees a copy file as a part of the library's module, as the compiler does: it lists that module's names, and "Definition" of a changed name goes to the copy.
- When a project is opened, `LookForNewer` compares the fingerprints and offers `CompareBox` if the library's version has changed. The menu Project has it at any time ("Compare with the
  Library"). It shows both side by side, the differing lines coloured. "Keep My Copy" writes the new fingerprint, "Use the Library's Again" takes the copy out of the file. Both can be undone in the editor.

## The designer

The owner agreed on 2026-12-29: VB6's layout, menus and keys with today's look; edges that are level show a line, and every change can be undone. A form has two
tabs, `FMain (Form)` and `FMain (Code)`; Shift+F7 and F7 go from one to the other, and they can stand side by side.

### What is the truth

The head of the form's file (`TextBuffer.Head`) is the truth, and nothing else is: the designer reads it into a tree, changes the tree and writes the head from it.
The compiler, the checker, the recovery and the debugger go on working with the text of the file, saved or not.

- `FormItem` is a form, a control or a menu: its class, its name, its lines and what is on it. **A line stays the text it was** until its value changes. So a form
  that was opened and not changed is saved byte for byte, a changed one differs in the changed lines only, and a line that the IDE does not know is kept.
- `FormTree` reads and writes the whole head. New lines go where VB6 puts them: in the order of the alphabet (of a library's control: first what every control has, then its
  own), the name filled up to 16 letters, `=`, three blanks, the value, two blanks and the name of the value as a remark. A value that is the default has no line, except those
  that VB6 always writes. Controls stand from front to back: those with a window, then `Label`, `Image`, `Shape` and `Line`, then the menus.
- `ControlBook` says what the classes have: properties with kind, default and the names of their values, taken from what VB6's own files and windows show.
- `FormBin` holds the pieces of the `.frx` (`.ctx`, `.pgx`, `.dox`). A new piece gets a place behind the last one and nothing is taken away while the form is open, so a head that Undo brings back
  finds its pictures. Saving puts the pieces together anew in the order of the head, as VB6 does. F5 and the recovery get the same from the unsaved text.
  - **A piece that is lost** (the file is missing, or was cut: `EndOf` says where a piece ends) has no bytes. `ModuleDoc.DesignFault` names each one for the user when the form is shown, and says
    that saving makes the loss final. It is told with the name that the form has then, and a file that is there by then is not called missing. What is saved does not name it any more (`Designer.DropLost`): the form and the file beside it always fit (the owner's rule). A form that was never drawn, or
    has no change, keeps its names and its file.
  - As long as it is not saved, the compiler and the recovery get the lost names as they are, and the other pieces in a file of another name (`KeptName`), so that no new piece stands where a lost
    one is looked for. After a save the file of the old name has other pieces: then a lost name is written as one that no file has (`FormBin.Replaced`).
  - **Parts come into a form in two ways only: it is opened from the disk, or the user sets them.** Nothing is taken from a file that comes back into a form with changes: no check can tell the
    right file from an older one or another form's (tried twice, given up). A recovered form keeps as lost what was lost (`PiecesFor` with `IsKept`, `LoadFrom`).
  - Each file that lacks something is watched under the name in the form's lines, also a foreign one (`"Old.frx":0000` after the form was renamed or copied; `FormBin.Watch`, `IsBack`).
    When it is there again or is another one, that is a change by another program: a form without changes is opened again; for one with changes the user loads it from the disk and gives them
    up, or keeps them, and the question says what the next save then writes over or drops (`OutsideSays`: it names that file and says what each button does). Before a save there is Cancel too, which writes nothing; `Save` itself refuses
    what was not asked. A foreign file is never written. What this IDE has written itself is never such a file, for no form (`IdeFiles.NoteOwn`).
- `Designer` is a form that is being changed: the tree, the selection, the changes for Undo (the heads before them), and all commands (align, size, copy, rename ...). It has no window, so
  the tests use it as the windows do.

`tests/step11/designer/Heads.ube` reads all forms below a folder and writes them again, from the tree and from the bare values; VB6's own templates come out byte for byte.

### What is seen

`FormBox.ctl` shows it: the form with a frame, its menu bar, and on it **real controls of the standard library** in a `PictureBox` that is not enabled. What stands on a box that is not
enabled looks as always, but the mouse goes to what is behind the box: to `FormBox`. No control gets a key, a press or the focus, no event procedure of the project runs, and what is
seen is what the program will show, on both systems, without a line of drawing code of its own. Handles, the outline while dragging and the lines for level edges are small windows
in front of the box.

- The tree's units are used as they are: the box has the form's `ScaleMode`, a `PictureBox` in it its own.
- After a change `FormBox` compares each item with what it showed last (its lines, its box, its place in front or behind) and makes only those controls anew that differ. Undo
  needs nothing of its own.
- What can only be set in the designer (`MultiLine`, `ScrollBars`, the `Style` of lists, `Sorted`, `IntegralHeight`) comes from a control of `FormBox` that has it already and is loaded once more.
- A `Timer` is shown as its picture, as in VB6; controls that are not `Visible` are shown. Controls that are not known (the project's own, a library's that cannot be loaded) are a box with the name.

- A control of a library (`Object=` in the project) is in the toolbox: `HostBook` asks the compiler's `ComTypes` what the library has. It is a box with its name on the form, and Properties shows what every
  control has and the lines that the form's file has for it. A new one brings its `Object =` line into the form.

### The Properties window

`PropPane.ctl` shows the rows that `Designer` gives for what is selected, with the editor that each kind needs: a list, the colours, `FontBox`, a picture's file, several lines, the lines of a list. What is typed in a
text such as `Caption` is seen on the form at once and is one change for Undo. The same pane shows the few properties of a module or project as plain rows. Its drop-down lists are part of the pane, not
windows of their own.

The palette has VB6's 48 colours and below them 16 boxes for the user's own. A right click on one of these opens `ColorBox` ("Define Color"), as in VB6; its numbers for hue, saturation and luminance
are those of Windows (`Hues.bas`). The own colours count for all projects (settings, `Colors`).

A change makes the head longer or shorter. The messages of a check that began before it still find their lines (`ModuleDoc.LineMeant`).

### The tab order

VB6 has no view for it. "Tab Order" in the menu Format shows the `TabIndex` of each control as a number on it; clicks give the numbers 0, 1, 2 ... one after the other, each one change for Undo.
The control clicked goes to that place and the others make room, as when `TabIndex` is typed. A click on one that has its new number already begins again at 0. Esc, Enter or a tool ends it.

### The menu editor

`MenuBox.frm` is VB6's dialog, and `MenuPlan` its lines without a window: which item stands where and how deep, what may move, and what VB6 refuses, with VB6's messages. The dialog changes the plan
only; OK gives the whole plan to `Designer.PutMenus`, which is one change for Undo. An item that stays keeps its lines, so what the dialog does not show is not lost.

More than VB6 has: a shortcut can be pressed as well as chosen from the list, a new item gets a name that is made from its caption and the menu it is in (`mnuFileOpen`), Alt and the arrow keys
move an item, and deleting an item that has a submenu keeps the submenu.

On the form a menu opens with a click as in the running program, and a click on an item goes to its `Click` procedure. The title, the menu bar and the menus have the system's colours, not the IDE's:
they are part of the form.

### UserControls, property pages and user documents

They have the same designer as a form, with another class at the top of the tree. `ControlBook` has their properties, and a new one starts as VB6's template does. What differs:

- They have no frame and no title. `Width` and `Height` are lines of the file and follow the size that is drawn.
- The toolbox (`HostBook.OwnTools`) offers the project's own UserControls, each with its `ToolboxBitmap`; not the one that is being drawn, nor one that has it inside.
  `OLE` stands on forms only, as in VB6.
- `PropertyPages` is a list of names in the file, kept in the `.ctx`. `PagesBox.frm` ("Connect Property Pages") shows VB6's standard pages and the project's own in one list
  with check marks; the arrows, or Alt and the arrow keys, change the order.

`MinWidth` and `MinHeight` of a user document are not in Properties: VB6 refuses them in a file. They are set in code.

### Live controls

A UserControl of the project, or an ActiveX control that it uses (`Object=`), runs in the designer as in VB6: it draws itself, knows its own properties, has `Ambient.UserMode = False`, and
`(Custom)` opens its property pages. Owner, 2026-12-29: "UBE should run usercontrols live on the form too. You may decide the best way to implement it. [...] it must be
outweighed on whether it creates any significant decrease in performance."

**They run in a process of their own**, one for each project. A control is code that is being written: it may stop with an error, overwrite memory or never come back, and the IDE holds
the user's work. The price was measured before it was chosen (below).

- **Making it.** `LiveDesk` compiles the project with `-live` (compiler/DESIGN.md "Live controls") into the folder `live` of the user's settings, when a designer shows such a control and
  the code has changed since the last time; what is not saved counts. An unchanged project uses the program that is there. A project with mistakes is tried
  without its forms, then with only its libraries; the status line says what is wrong. Forms do not count as a change.
- **The form is there at once.** It shows the last picture of each control, or a box with its name, and the live pictures follow. The IDE never waits for the other process, except where
  the user has asked for something only the control can answer: a value typed in Properties, and property pages.
- **What they say to each other.** `LiveLink` sends `PropertyBag`s through a pipe, many in one message, and takes pictures from memory that both processes see. Only controls that are in view send
  pictures by themselves. A size that a newer one has overtaken is skipped.
- **Values.** The control writes itself with its own `WriteProperties`, and those lines go into the form's file; undo puts the old lines back and the control is made again from them. A value
  that the control refuses gives its message, and nothing changes. `CodeModel.SheetOf` tells Properties which properties there are, their kinds and lists, from the code.
- **Property pages** open in the process of the control, in the colours of the IDE (`Theme.PageColors`). A page that the project wrote itself keeps its own.
- **When a control fails.** An error that nobody handled, a fault, or ten seconds without an answer end the process. The shared memory says whose turn it was: that control is shown as a box until its code or
  its properties change, a second failure in the same class takes the class, and all others are started again. The status line names the control and the error. After four ends without anyone to blame no control
  is shown live until the code changes.

Limits: a control behind which the form should be seen shows the form's colour there, not the dots of the grid. Lines of a kind that only the control knows as an object, other than fonts and pictures, stay in the file as they
are, but the live control is not told of them. The values of a control's own properties are blank while it is not alive, unless the file has them. A property that belongs to a page opens all pages.

What the process of its own costs, measured in the two virtual machines with a small control that draws a bar and a text (2026-12-30; milliseconds; "in" is the same in the IDE's process):

| 100 controls | Windows: own process | in | Linux: own process | in |
|-----|-----|-----|-----|-----|
| placed on the form | 423 | 185 | 109 | 56 |
| all moved, 20 steps | 1434 | 1574 | 2232 | 2119 |
| one sized, 20 steps | 292 | 142 | 121 | 75 |
| all sized, 20 steps, each one waited for | 3403 | 1893 | 1829 | 1259 |

With 20 controls all sized once take 25 ms on Windows, in the process 9. The process starts in 50 to 220 ms and has 5 to 13 MB. While the mouse moves or sizes controls, nothing is asked of the other process: the designer moves the pictures it has, or shows more or less of them, and
the sizes are sent when the button is let go. The new pictures of 100 controls are there about 170 ms later on Windows, 90 on Linux, and the IDE does not wait for them.

### Procedure Attributes and DataFormat

`NotesBox.frm` (Tools, Procedure Attributes) has VB6's fields: description, help context, and under Advanced the ID, the page and category in Properties, hiding and data binding. `ProcNotes` reads
and writes them as the member's hidden `Attribute` lines (see "Texts"), so undo takes them back.

`DataFormat` in Properties opens std-lib's own page for it (`FormatCase.ctl` is a control that has nothing but this page), and `Designer.SetFormat` writes the block of lines that VB6 writes. A general format has no lines.

### What it does as VB6

Selecting (click, Shift or Ctrl and click, a frame drawn around them, Tab), the last one chosen being the one the others follow; moving and sizing by the mouse on a grid of 120 twips (Tools, Options: Align to Grid,
the grid's size, whether it is seen), Ctrl+arrow keys to move and Shift+arrow keys to size by a step of the grid; drawing with a tool of the toolbox, a double click on the tool for one in the middle, Ctrl and click
to keep the tool; drawing into a `Frame` or a `PictureBox`; pasting into the box that is selected; the question about a control array when a copy has the same name; `TabIndex` without gaps;
Lock Controls; F4 for the properties; a double click for the procedure of the default event. Renaming a control does not change the code (VB6), and its procedures become ordinary ones.

## The project file

`ProjectDoc` keeps the lines of a project as they are, as the designer does with a form's: one that did not change is written back as it was, and one that the IDE does not know stays. A new
line goes where VB6 has it. Project Properties (`ProjectBox.frm`) has VB6's pages General and Make, with Version Information; an emptied value takes its line away.

**Look and Manifest** (`ManifestBox.frm`, a button of Project Properties) is a dialog for the lines of the manifest (`compiler/DESIGN.md` "The manifest"): the look, the rights and the
scaling on the page General, the rare ones on Advanced. `ManifestPlan` holds the lines without a window. The first choice of each list is what a program has without the line, and has no
line; only a choice that the user changed is written, and the one that the project had gives its line back as it was. The dialog says when choices have no effect: a manifest in the `.res`
file, a file of one's own, a DLL. Its choices are written together with the rest of Project Properties.

What only UBE knows (`Console=`, `Library=` ...) stands among the other lines in a `.ube`. In a `.vbp` it goes into the section `[UBE]` at the end of the file, because VB6 refuses such
lines elsewhere. Save As moves the lines when it changes the kind of file.

## The windows

`MainWindow.frm` places everything itself: `ToolStrip`, two `TabRow`s with a `CodeBox` each (the second one appears with View, Split), and
`ListPane`s for the project, the properties, errors, locals, watches and the call stack. The Immediate window is a `CodeBox` too. Colours come
from `Theme`.

Without a project there is nothing to edit, so nothing is shown that looks as if it could be: each half has a `Bare` (an empty area in the colour of the
bars) in the place of its editor and its tabs while it has no view, and when both are empty they are one area. `HasView` and `DocNow` say what there is;
`CanDo` asks them, so the menus, the toolbar and the keys follow. With a project but without a view `DocNow` is the module chosen in the Project window,
as in VB6.

The IDE starts with the dialog New Project, as VB6 does: after the question about the texts of an IDE that is gone, and not when a file was named or
restored. "Don't show this dialog in the future" and Options, When UBE Starts are VB6's one setting (Prompt for Project or Create Default Project).

A closed project must be let go of by hand: a project and its modules, and a form's item and the items on it, hold each other, and the counting of
references never ends such a ring. `Session.LetGo` and `FormTree.LetGo` cut them.

Behind the window:

- `Session` holds the open projects (`ProjectDoc`) with their modules (`ModuleDoc`, whose text is a `TextBuffer`), and the group. A project or module
  remembers the bytes it was read from; when nothing was changed the same bytes are written.
- A program whose manifest wants an administrator runs with the rights of the IDE when it is started from there, as in VB6 (`DebugPort.PortStart`).
- `RunDesk` stands between the window and the debugger's engine (`debugger/Debugger.cls`): design, compiling, running and break mode, and what each
  command does in them. The window's timer lets it look at the compiler's process and at the engine; nothing waits.
- `MakeJob` starts the IDE's own program a second time as the compiler (`-ube ...`) and reads what it says from a file; there can be several at once. `Checker` checks on a thread.
- `Assist` helps while writing: the list after a dot, the parameters of a call, the ends of blocks, the object and event lists. It asks `CodeModel` and
  `NameBook`, which read the last good check.

### The Errors pane

Every compilation (F5, Make, the changes in break mode) adds its messages at the end, each with its time; one without errors adds a row that says so. What was there stays, so the same
error once more is a new row (owner, 2026-12-31). `MistakeBook` has the rows.

- *New* are the rows of the newest compilation: bold, their icon in colour. All others are in the colour for lesser text, their icon too, so it does not hang on the colour alone.
- *The check behind the editor* runs after every pause in the typing. It adds no row for what the newest compilation has said already (the same words at the same place). An error that it no longer finds is
  not new any more. What only the check has found stands below everything, with the time it was first seen, and goes when it is corrected: half-written lines would fill the list otherwise.
- The number in the pane's tab counts the errors that are true now.
- *Places go with the text*, as breakpoints do: a double click or Enter on an old row goes to where that line is now. When a compiler or a check begins, `TextBuffer.Places` notes
  which line of the file is which line (by number, "Texts"); a message is turned into that number as it comes, and the number is looked up when it is shown. Of a line that is gone
  the one at its place counts (`LineNear`).
- *Clear* is in the pane's menu. Closing or opening a project clears it too. 1000 rows are kept (`MistakeBook.Limit`); the oldest go first.

### The mouse pointer

The gaps between the panes are the main window itself, and its pointer is an arrow with two heads while the mouse is over one. A control whose MousePointer is 0 shows the pointer of
the form around it, as in VB6, and the form hears nothing any more once the mouse is on a control. So **every control on the main window has a pointer of its own**: vbArrow where there
is no better one, never vbDefault; text fields inside the panes vbIbeam. An hourglass is `Screen.MousePointer`, which counts for all of them. A gap counts only between the
panes that it separates (`GapAt`), and a pull ends when the mouse moves without its button (`Form_MouseMove`).

### Looks

The IDE is built with the manifest that UBE gives every program: Windows, and on Linux the library (`lin-lib/Styles.bas`), gives its controls the look of today. `Looks.bas` does the rest, and every dialog calls `Dress` before it is filled:

- **Font.** All panes and dialogs have the font that Windows uses for messages (`UiFace`, `UiPoints`; on Linux DejaVu Sans). The dialogs are laid out for 9
  points; when the user has made the text of Windows larger, `Dress` makes every place and size of the dialog larger by as much.
- **Spacing.** 180 twips around and between groups, 90 between buttons; the buttons of a dialog stand in one row at the bottom, the last one at the right.
- **Dark theme.** Windows has dark controls (themes `DarkMode_Explorer` and `DarkMode_CFD`), menus and title bars from version 1809, but gives them only to the
  windows that ask; `Dress` asks and sets the colours of `Theme`. The menu bar has no dark drawing: the IDE draws it, in the two messages (145 and 146) that Windows
  sends for it. An older Windows shows the
  dark colours with light title bars and menus.
- **Message boxes** are the system's own (`MsgBox`) and the same in both themes; so is the box of a run-time error (`ErrorBox`, that has buttons of its own). The owner,
  2026-12-30: "If the system doesn't have a dark MessageBox of its own, then that is the system's fault and default."
- **The form that is designed** has the look that its program will have, not that of the IDE: with `VisualStyles=0` in its project the designer takes the theme
  away from each of its controls (`MakeClassic`).

## Nothing is lost

- A file is saved to a new file beside it first, which is read back and then takes its place. A form and the file with its pictures are both written beside first (`SavePair`); when one
  cannot take its place, the other is put back. When a save fails, also a Save As, the text, its path and its project are as before (`ModuleDoc.Save`, `ProjectDoc.SaveAs`).
  Save As does not take the file of another open module or project.
- **Recovery.** Every four seconds the texts that are not saved go into a folder of this IDE among the user's settings (`Session.KeepTexts`). Each round writes files with new names
  (`<round>-<n>.txt`), then the list takes the place of the one before in one step, then the files of the round before go. So at every moment there is a list with all its files;
  a round that cannot be written removes what it wrote, is told in the status line, and is tried again. When the IDE starts and finds the list of one that is gone, it asks whether to
  open the texts; what can be read is opened also when a project's file is gone or does not have the module any more, and the texts are kept by this IDE before the old folder goes.
  The last folder that was restored or refused stays as `discarded`. Saving everything or a normal end removes the folder, the list first.
- `tests/step11/ide/Safety.ube` ends a process at every one of these steps and looks at what is found afterwards.
- When the IDE is ended by force, the program that runs, the live controls and a compile (with LLVM's tools) end with it. What they left on the disk is
  removed when the IDE starts the next time (`IdeFiles.SweepLeftovers`, `DebugPort.PortSweep`): only folders and files whose name has the number of
  a process that no longer runs, never the texts that were not saved.
- The programs for debugging (`<Name>.debug.*`) have no such number and lie in the projects' folders, where `App.Path` is right. So the IDE notes each one it makes, with its size and
  time (`IdeFiles.NoteMade`, a file `made-<process>-<n>.txt` in its own folder). The next start deletes those whose IDE is gone, and only when size and time are still
  as noted: a file that somebody else has written since then stays.
- Lines with a yes or no (Unattended, ThreadPerObject, RequireLicenseKey) are read as the compiler reads them (`ManifestPlan.IsYes`) and are written only when the user changes them.
- Every event of the windows has a guard: an error in the IDE itself goes to `Oops`, which keeps the texts, says once what happened, and goes on.

### Files that other programs change

The IDE knows what it has read or written last of each file (`DiskFile`): a form's file, the one with its pictures, the project's file, the group's. It looks for other ones when its
window comes to the front (`IsInFront`; time and length first, the bytes only when those are others), and, by the bytes, before F5, a step, Make and every save.

- A module or project that is not changed here is read again, without a question. Only the lines that differ change, so breakpoints, bookmarks and the cursor stay with their lines;
  Undo brings the module from before back. A project file read again keeps the open texts; a module that it does not have any more, but that is not saved, stays in the project.
- **A module is one state**: text with its line ends and encoding, head, designer with its own steps, and the bytes of the file beside it, which are held as they were read or saved (`mBin`).
  Undo and Redo over a file read again exchange all of it at once (`TextBuffer.TakeAgain` and `WholeAsked`, `ModuleDoc.FileState`), in the code and, when the form has no step of its own left,
  in the form. Save writes a file beside the form that is not the one that belongs to the head.
- **A file that is not whole** (`IsBroken`) is never taken: empty, or its text ends in the head, or the head or its name is gone that the one here has, or a form names a piece that the file
  beside it does not have with all its bytes. Each kind of piece tells its length in its own way (`FormBin.EndOf`); one of an unknown kind is compared with the pieces from before: what is
  there is the beginning of a longer one (`IsStump`). A piece that was not whole before either does not count, or the form could never be read again. Opening a form whose file is missing or
  not whole says so in a box, with the properties that lack something. Somebody is writing it just now, so it is looked at for half a second; then the user is told. What is here stays and counts as not saved; when
  the file is whole again and nothing was changed here, it is read without a question. The same for a project file without its `Type=`, or one that ends within a line of the one here.
  (A file cut in its code cannot be told from one that was shortened: it is read, and Undo brings the whole one back.)
- One that is changed here too asks: load it from the disk and give up the changes, or keep them. Kept ones are not saved, and the next save writes them.
- A file that is gone: its text stays and counts as not saved.
- A file that cannot be read now may have been changed: `Save` does not write over it, and says so (`DiskFile.IsUnread`). One that the user may not write is refused on both systems; on Linux
  `rename` alone would replace it (`IdeFiles.MustBeWritable`).
- `Save` itself refuses to write over a change that nobody was asked about, and to write a form, class or control that has lost its head.
- While a program is stopped, a text that was read again is a change of code like any other.

The compiler gets the text of every open module (`Session.TextsFor`, `Checker.PutTextsOf`), so that it works on what the editor shows; when they cannot be written, it does not start.
Names of files are compared with `FileKey`: capitals make a difference on Linux, on Windows not.

**Two IDEs with the same project** see each other's saves in this way. Their programs for debugging have different names (`<Name>.debug`, `<Name>.debug2`), and the programs that show
live controls are named after the process that made them; any complete one that fits is used by both, and each deletes its own.

## The stopped program and the focus

A program that is stopped takes no messages. The IDE must therefore never wait for one of its windows. When it stops, the program allows the debugger to
come to the front (`SysDebugYield`), and `AppActivate` joins the input of another program only when that one answers.

### A long call stack

The Call Stack pane has what the debugger's `stack` gives (`../compiler/DESIGN.md`, "The debugger"): of more than 1,000 calls the newest 1,000, the row "(84318 more calls)",
and the newest call of each other procedure. The rows are looked up by the number of the call, not by their place in the list (`RunDesk.FrameOf`); the row of those that are left
out does nothing. What asks which procedures run (`RunningIn`) is right with it, as each of them is there. After a stop the list begins with the newest call again.

### Questions to the stopped program

Every value that a window shows comes from one place, `Debugger.Ask`, with a limit (`compiler/DESIGN.md` "The conversation").

| What | What it may do | How long |
|---|---|---|
| The tip at the mouse | nothing of the program runs: no Sub, Function or Property with code, no default member, no object of `As New`. Such an expression has no tip. It goes when the mouse leaves the word | |
| Locals | the same: an object is shown closed | |
| Watches | run code, as in VB6. While a value is worked out its row shows `...`, and the IDE goes on | 3 seconds |
| Quick Watch, an object that is opened | run code; the IDE waits | 1 second |
| The Immediate window | everything | no limit: after 0.3 seconds the program counts as running |

What takes longer is broken off and its row says so; the program stands where it stood. When it cannot be broken off (it waits in the system, for example for a message box), the
program counts as running until the value comes, and the status line says that; End ends it.

## Changing code in break mode (stages 1 to 5 are built)

Code can be changed while the program is stopped, and it goes on with the changed code, as in VB6. The patch is made by the compiler and taken by the library and the
debugger's engine (`compiler/DESIGN.md` "Changing code in break mode"); what the IDE does is in "In the IDE" below. The rest is the plan, which rests on trials.

**In short.** On F5 or F8 after a change, the compiler makes a small library (a *patch*) with only the changed and new procedures. The stopped
program loads it and leads every call of an old procedure to the new one. A procedure that is running goes on in its new version, with its variables.
What cannot be taken over safely asks, as VB6: "This action will reset your project, proceed anyway?". A normal build has nothing of all this.

### In the IDE

F5 compiles with `-edit` into the folder `edit-<process>-<n>` beside the other work folders; it goes when the program has ended, and `SweepLeftovers` removes one that was left.

- **What the program has.** `TextBuffer.Hold` takes a picture of the text when the compiler begins, and `KeepHeld` says that the program has it. `IsOther`: the text is another now. `Moves`:
  how the lines moved, for `-moved`. `LineShown` and `LineThere` turn a line of the program into one of the editor and back, by the numbers of the lines: the running line, the call
  stack and new breakpoints use them. All modules of a project that is started are opened for that.
- **Make** works on the texts as they were when it was chosen; typing meanwhile does not disturb it. Typing while F5 or a patch is compiled cancels that.
- **Typing** needs no question, also while the program runs: the change waits until it is stopped and goes on.
- **Going on** (F5, F8, Shift+F8, step out, Run To Cursor, Set Next Statement): when a text is another, `RunDesk.Waits` starts the compiler with `-patch` as F5 does, in the background,
  and carries out the command when the patch is in. Ctrl+Break cancels, the program stays stopped. Mistakes are listed and the program stays stopped.
- **The Immediate window** makes the patch only for a line that names a procedure of the project; when it cannot be made, the line runs the code as it was, and says so.
- **One judge** (`compiler/ChangeJudge.bas`) says whether the program can take the declarations. The compiler writes down those that the program has (`declares.txt`), the check behind
  the editor compares them with those that it has just read. So constants, `#If`, DefInt and names of other modules count as they do in a compilation, and typing never waits for it.
  Certain are: a variable or a Type with another type, a new or missing WithEvents variable, other events or Implements, a new PerThread variable, and in a procedure on a call stack
  another type of a local, a parameter or the result.
  The question comes when the line (or the whole Type) was left and nobody has typed for half a second; going on asks at once. OK ends the program and keeps the change;
  Cancel puts these statements back as the program has them (`TextBuffer.PutLinesBack`), one step for Undo, and leaves all other changes.
- *Go On without the Changes* (`TextBuffer.PutKeptBack`) touches only the lines that differ: all others keep their breakpoints and bookmarks, also when Undo brings the changes back.
- **All else** is found by the compiler when the program goes on. `ChangeBox` says why, and has Restart, Go On without the Changes (every module gets the text that the program has,
  as one step for Undo), and Cancel.
- The design of a form, properties and the attributes of procedures ask at once: they cannot change while the program is on. Modules are added in design mode.

### What was tried

| Trial | System | Seen |
|---|---|---|
| A changed procedure as a DLL, the old one's entry overwritten with a jump | Windows 11 | the new code runs, the module's variable is kept; clang and link 170 ms |
| The same as a `.so`, the jump written after `mprotect` | Mint | the same; clang and link 200 to 260 ms (on the Windows host) |
| The same, written through `/proc/self/mem` (memory never writable and executable) | Mint | works |
| An entry made for it: LLVM's `patchable-function` = `prologue-short-redirect` and a 16-byte prefix; the switch is 2 bytes | Mint: run; Windows: only the code looked at | works; costs a 2-byte `nop` and 16 bytes in each procedure |
| A procedure stopped in the second round of a `For` goes on in a new version that has one more statement and one more local before the current line | Windows 11 | total, String, Collection and the loop go on, the new local works, the caller gets the result |
| Addresses of all that exists from the linker's map (`/map`, `-Map`) | both | no measurable time; private variables are in it; on Linux the program was compared: byte for byte the same |

In the trials the texts were changed by a script and there was no debugger. Not tried: a running procedure on Linux, handlers, With, For Each and
GoSub in one, classes and forms, several threads, a system with SELinux.

### What VB6 does

Microsoft gives no list, and VB6's IDE was not run for this. What is said of VB6 here comes from two other projects that measured it, and is
marked (1) or (2); "not known" means that neither says it.

1. LinBASIC Studio, release notes of 1.10.0: 43 changes tried in VB6's IDE.
2. HexIDE, pull request 1367 and issue 1360.

- The question comes when the line is left. OK keeps the change and resets; Cancel puts the line back and stays in break mode (1, 2).
- A second declaration of a name gives "This edit requires a Reset", with only OK (2).
- While the program runs (not stopped) the editor takes no typing (2). UBE's editor may; the change waits for the next stop.

### Which changes are taken

| Change | VB6 | UBE |
|---|---|---|
| Statements in a procedure, not running or running | taken (1) | taken |
| A new local, also in a running procedure | asks when a declaration changes in a running procedure (1) | taken; it starts at zero |
| A local removed from a running procedure | asks (1) | taken; the old value is released when the procedure ends |
| A local of a running procedure gets another type | asks (1) | asks |
| Declarations of a procedure that does not run | taken (1) | taken |
| A new Private procedure | taken (1: only Public ones ask) | taken |
| A new Public procedure, variable or constant | asks (1) | taken |
| Name or parameters of a procedure | asks (1) | taken for one that is not running, else asks |
| A procedure removed | not known | taken when nothing uses it any more; while it runs it goes on to its end in the old code |
| A new Private module variable | taken (2) | taken; it starts at zero |
| A module variable gets another type | asks (2) | asks |
| A module variable removed | not known | taken: what is left is not used |
| A Private constant | not known | taken: every procedure whose code changes with it is made anew |
| A Type or an Enum | asks (1) | a Type asks: variables of the old shape exist. An Enum is taken |
| A new Static local | Microsoft names adding one as an example that asks (for VBA) | in a module taken, in a class as a new field |
| A Static local gets another type | not known | asks |
| A new Private variable in a class or form (objects exist) | not known for classes | taken; it starts at zero in every object. So is a Public one, and one that is gone |
| Declare | not known | taken: a Declare is code of its module |
| A new Public member of a class, or one that is gone | asks (1) | taken; asks when another class implements the class |
| Implements, Event, a new WithEvents variable, or one that is gone | asks (1) | asks |
| A new handler for an event, Class_Initialize or Class_Terminate; one that is gone | not known | taken: the objects that exist call it from then on. A few events that a program must be started for ask (`compiler/DESIGN.md`) |
| Option Base, Compare, Explicit; `#Const` | not known | taken when only code changes by it, else asks |
| Project properties, references, a new module, a form's design | the designer is locked | asks; the designer stays locked |

The table is what the user sees. The compiler decides, not a list in the IDE: it compares what it would make with what runs. **A change is taken only when
the compiler can say that it is safe; everything else asks.** So a forgotten case costs a restart, never a wrong program.

### How the change gets into the program

**1. The compiler makes the patch.** `ubec -edit folder` keeps the linker's map and the LLVM texts. For a patch it gets the changed texts from the IDE, saved or not, reads and checks the program as always, makes the
text of the project's modules and compares. What is different, and what is new, goes into one file: each changed procedure with its constants and
tables. Everything that exists (procedures, variables, classes, std-lib) is written as a number: its address in the map plus where the program was
loaded. The patch therefore needs no import, does not depend on lying near the program, and works alike on both systems. Then `clang -c` and the linker, as now.

- What the program does not have yet (the first use of a function of std-lib) comes along in the patch. A module of std-lib with variables of its own
  must not be there twice: the parts that exist are used by address, only the missing procedures are added.
- Two equal procedures can have one address (the linker folds them). A debug build must not fold the project's own, or a jump would change both.
- `memset` and `memcpy`, which LLVM calls by itself, are the program's (seen in the trial).
- The private variables of a module may not be optimized away in a debug build, also in std-lib. The size and time this costs are to be measured in stage 1.

**2. The program loads it.** The engine sends a new command, `patch` and the file. The program's own `DebugTalk` does the rest, on the thread that stopped:
`LoadLibrary` or `dlopen`, then the entries, then the tables. So the debugger never writes into another process: on Linux **no ptrace** is needed
(many systems allow it only for a parent, some not at all). Patches stay loaded until the program ends; their files lie in the program's temporary folder and are removed with it.

**3. Old entries lead to the new code.** The jump is at the entry of the old procedure, so everything that has its address comes to the new one: calls,
tables of classes and events, AddressOf, late binding. The long jump goes into the 16 bytes before the entry, then 2 aligned bytes at the entry switch in
one write: a thread that is just calling sees the old or the new, never a half. A second change jumps from the first entry to the newest version.

**Writable and executable (W^X).** The patch itself is an ordinary library: its code is never writable. Only the jump writes into code:
- Windows: `VirtualProtect` for the moment, back, `FlushInstructionCache`. A program with "Arbitrary Code Guard" would refuse; UBE does not set it.
- Linux: `/proc/self/mem` first, `mprotect` if that is refused. Both worked on Mint. SELinux may refuse the second (`execmod`) and hardened kernels the first.
- Refused by both: the IDE says so once and asks to restart.
- macOS later does not allow it for signed code. There a debug build would call through a table of addresses, which is data; the rest of the plan stays.

**4. A running procedure goes on.** For a procedure that is on a call stack the patch has a second form. It takes the frame of the old one, uses the old
variables where they are (their addresses are in the frame since the debugger was made), and starts at a given statement, as Set Next Statement does. The old
procedure calls it and leaves through its own exit. Freeing sets a variable to nothing, so nothing is freed twice, and what the new version does not know is freed by the old.

- The one that stopped goes on so at once. One further up is in the middle of a call: it finishes that statement in the old code and changes over at the next.
  The bytes of its lines in the map make it ask, so there is no new test in the code.
- The frame must also have the hidden variables: the limit, step and "started" mark of a For (the trial needed all three), For Each, With, the active handler and
  the statement of the error, the returns of GoSub. A handler is found again by the name of its label. If one of them has no counterpart in the new version
  (the loop around the current line is gone or new) the code goes on, and its Next gives error 92, as a GoTo into a loop does. With and SyncLock around the line changed: asks.
- An error in the new version goes the way the old one's would: to its handler, else to the caller.
- The call stack shows one line for it. Each further change while it runs adds a frame of machine stack; the stack's own check guards that.

### The current line, breakpoints and watches

- The editor already moves breakpoints with the lines. It does the same with the current line and those of the call stack, and gives the compiler both numbers.
  Is the current line changed, its new text runs; is it deleted, the next statement is the current one; is there none, End Sub. (VB6: not known.)
- Set Next Statement after a change makes the patch first, then moves. So does a line in the Immediate window: it sees the changed code.
- A procedure's table of statements belongs to its version, so an old one that still runs shows its lines through a list "old line, new line". Lines that a module
  did not have need room in the map: each patch takes new bytes for the procedures that it changes, and the others keep theirs.
- Watches are texts and are worked out again. One whose variable is gone says so, as it does now outside its procedure.

### Forms and classes

The code of a form is the code of a class: its procedures are changed like others, for all objects at once. New variables cannot lie in an object that exists.
In a debug build an object therefore has one more hidden field, the address of its added variables (0 until there are any); the patch reaches them through it, and
the object's end frees them. This costs 8 bytes for each object of a debug build.

Handlers: std-lib leaves out the code for events that nobody handles (`[@Handled]`), and a class's table of handlers is constant. For a new handler the entry is written
like a jump. For an event that std-lib left out there is no caller: the build of F5 therefore contains them, except a few that change what a program does.

### Threads and parts

- A change is only taken while the program is stopped. The other threads wait at their next statement; one inside a long call (reading a file) comes back
  into its old version, whose next statement asks. No thread has to be halted from outside, and none is moved while in the middle of a statement.
- Each thread's frames are looked through, not only the one that stopped: the question about running procedures is about all of them.
- New PerThread variables: asks. Their block is laid out when a thread starts. One may be taken out.
- A DLL or control in the project group has its own map and `DebugTalk`: it gets its own patch. One that was built before and is not in the group cannot be changed.

### The components of the group

VB6 runs the DLLs and controls of a group inside itself, so F5 always runs their present code, and one can step from the program into them. UBE does the same with files
(`RunDesk`, `RunPart`):

- F5 looks which components of the group the program uses: those that a `Reference=` or `Object=` line names, by the name of their file or, as VB6 writes it for a group,
  by their project (`*\AParts.vbp`), and those whose name stands in a text as for `CreateObject("Parts.Thing")`. The same for each component. Then it compiles them,
  each after those that it uses itself, and the program last.
- They are made for debugging, as `Parts.debug.dll` in the folder of their own project, where `App.Path` is as in VB6. The user's own `Parts.dll` is not touched. The compiler
  finds them through the option `-parts`, the running program through `UBE_PARTS` (`compiler/DESIGN.md`).
- A component that has not changed since the last run serves again. What it was made of is compared: the project's lines, the texts, the ages of other files, and the
  components that it uses. One that was changed while it ran is made anew. They are deleted when the IDE ends.
- Breakpoints, the call stack and changed code go by a module's file, not only by its name: every project may have a `Module1`.
- Changed code: a patch for each project that has changes. The compilers for them run at the same time (`RunDesk.BeginOthers`); the program takes the patches one after another. A component that the program has not loaded yet has no address. The compiler first makes the patch
  for any address, only to learn whether the programs that use the component could go on with it, and then the whole component anew.
- An ActiveX EXE of the group has to be made before, as it always had to: it is a program of its own.
- The check while the user writes needs no made file either: on its own thread it first describes the components of the group whose texts have changed, as type libraries in
  the IDE's folder (`Driver.DescribeComponent`), and reads those. So a new member of a DLL is known in the program's project a moment later, and its controls stand in the toolbox.
  The designer shows such a control alive only when the component was made with Make; else it has the frame with its name.
- What the parts print has one order: each has its own pipe, so a print has its time with it (`Debugger.HearAll`).

### While typing

- Leaving a line with a mistake: the line is marked and the message shown as now; the program stays stopped. F5 and F8 with mistakes list them and do not go on.
- The question comes when the line is left, as in VB6. The check that already runs behind the editor knows declarations, so most cases are clear then.
  What only the making of the patch finds asks at F5, with "Restart" and "Cancel"; Cancel leaves the program stopped with the change in the text.
- Cancel at the line puts back what stood there before the line was entered. Undo brings a change back too; if the text is what runs, there is nothing to patch.
- A restart runs the new build from its beginning, as today.

### What it costs when it is not used

- A normal build: nothing. No attribute, no table, no byte.
- A debug build: about 18 bytes and one more way out in each procedure, 8 bytes in each object, the map file and the fingerprints. No further test at a statement.
- `-edit` (the build of F5) against `-debug`, measured 2026-12-30 on Windows: a console program that needs no COM 886272 to 956416 bytes (+8 %; 24576 of them, 2.6 %, let
  a change use COM later), a console program with Declares +5 %, programs with forms +4.6 and +4.7 %. The time was the same within the noise of the PC
  (3.0 to 4.4 s against 3.8 to 4.5 s for the smallest one). The folder kept while the program runs is about 16 MB; it goes when the program ends.
- A change, from the start of the compiler to the finished patch (2026-12-31; the PC was busy with other work, so these are upper limits). Before: every module of std-lib was
  made and compared for each patch, and the projects of a group came one after another.

  | | Before | Now |
  |---|---|---|
  | A small program with a form, on the PC itself | 5.3 s | 1.6 to 2.0 s |
  | A DLL and a control of a group, both changed, Windows 11 in a virtual machine | 4.7 + 6.8 s | 3.1 s |
  | The same, Linux Mint in a virtual machine | 9.9 + 13.3 s | 5.7 s |

  What is left is reading the program and std-lib, their declarations (twice for a component), clang and the linker.
- A large project (201 modules, 58,000 lines, one module with 20,000; 2027-01-01, the PC busy): the whole compile with `-edit` took 37 s and now 20 s, a change of one line with the start of the
  program about 36 s and now about 15 s. What would be next: the code of each procedure is still made again and its LLVM text compared (`PatchMaker`). Comparing the procedures in the
  compiler's own tree, and making code only for those that differ and those that use a changed declaration, would leave reading the texts and the declarations.

### Stages

Each is finished, tested on both systems and committed before the next. The tests of 1 to 3 are scripts for `DebugScript` (a new line `patch`).

| | What | Tested by |
|---|---|---|
| 1 | Map, fingerprints, the patch, the switch at the entry; procedures of modules that are not running | the changed code runs from every kind of call (direct, AddressOf, late); variables kept; the same change many times; size and time of debug builds before and after |
| 2 | New procedures, module variables, constants, Statics; missing parts of std-lib; lines, breakpoints and watches | breakpoints in changed and moved lines; a first use of a std-lib function |
| 3 | Running procedures: locals, For, For Each, With, handlers, GoSub, recursion; the current line | for each kind a program changed in the middle; nothing lost or freed twice (counts of objects and strings) |
| 4 | The IDE: comparing, the question, Cancel, mistakes, Immediate window | IDE tests and pictures on both systems |
| 5 | Classes and forms: added variables, handlers; threads; DLLs and controls of the group | the same tests in objects; changes with eight threads calling the changed procedure |
| 6 | (not made) The patch made ahead while the user reads or types, so that F5 finds it ready | time from F5 to the next statement |

After stage 3 it is known whether the hard part holds: it does, on both systems (`tests/step10/debugger/running.txt`, `running-lanes.txt`). For stage 4 the editor
must keep, from one patch to the next, how the lines of each file moved, and give it with `-moved` (`compiler/DESIGN.md`); without it a running procedure asks.

**Where the work stands (2026-12-30).** Stages 1 to 5 are done and seen on both systems. Stage 6 is not made: a patch takes 2 to 3 s on Windows now (in the slower virtual machine with Linux up to 6 s for two projects), so it would save that much at most, and would cost a compilation of a second or more on several processors after every pause in the typing. What they take: in classes and forms new and removed variables
(objects that exist get the new ones with their first value), Public and Private members and handlers of events; changes while several threads run; and
the DLL and control projects of the group, each with the changes of its own (above, "The components of the group"). What still asks for a restart, because
objects, programs or threads that exist would be wrong: another type of a variable, a WithEvents variable that is new or gone, other events of a class,
another Implements or other members of a class that is implemented, the design of a form, a new module, a changed Type, PerThread variables, and what other
programs see of a component. Known limits:

- A caller, or another thread, that stands at the end of a Then part may miss lines newly added there.
- A loop with no counterpart in the new text goes on, and its Next gives error 92.
- A line in the Immediate window makes the patch only when it names a procedure of the project; otherwise it runs the code as it was.
- On Windows a form first shown after going on from break mode can open behind the IDE.
- The designer shows a control of the group alive only after its project was made; F5 does not need that.
- An ActiveX EXE of the group is not run with it: it must be made before, as in VB6 where it runs in a program of its own.

### Recommendation

Build it, in this order. The parts most in doubt have been tried, both systems use the same way, a normal build pays nothing, and the restart stays wherever
a change cannot be proved safe.

**Decided by the owner (2026-12-30): both as recommended**

1. *When to ask.* VB6 asks for every change of something Public, also for a new Public Sub, because of how it was built. UBE can take those that harm nothing: a new Public Sub,
   variable or constant, an Enum's value, a changed parameter list of a procedure that is not running (its callers are made anew). Recommended: ask only when data or running calls would
   break. Example: adding `Public Sub Trace(s As String)` while stopped just works. The other way is to ask exactly where VB6 does.
2. *A changed declaration in a running procedure.* VB6 asks for each. Recommended: take new and removed locals, ask only for a changed type.

## Compared with VB6's IDE

Audit of 2026-12-31, on the build of round 30, in "UBE Build W11" and "UBE Build Mint"; the context menus by mouse and Ctrl+F2 only on Mint. Nothing of what is missing has been built yet. *Seen*: tried and looked at in this audit or in the picture scripts of `tests/step11`. *Source*: known from the code, not tried in this audit.
VB6's side is taken from its menus, its key lists and Microsoft's documentation of the same editor in VBA; VB6 itself was not opened for it.
Rows that say *missing* are to be built in the order of the list below the tables, which is a proposal.

### Menus

| VB6 | UBE | Notes |
|-----|-----|-----|
| File: New, Open, Add, Remove, Save, Save As of project and module, four recent projects, Exit | seen | Close Project (Close Project Group) is ours: it asks as Open does, and leaves the work area empty |
| Make | seen | also "Make for the Other System" |
| Make Project Group | missing | |
| Print, Print Setup | missing | |
| New Project | different, seen | five kinds in a list. No Data Project, IIS, DHTML, Addin and no wizards: they need Microsoft's own parts |
| Open Project: Existing, Recent | different, seen | the system's dialog; the recent ones are in the menu |
| Save Selection, Save Change Script | left out | data tools |
| Edit: Undo to Outdent, Insert File | seen | Insert File: source |
| List Properties/Methods, Quick Info, Parameter Info, Complete Word | seen | Quick Info and Complete Word: source. Complete Word and Ctrl+J in one list |
| List Constants (Ctrl+Shift+J) and the list after `=` | missing | |
| Bookmarks | seen | in the menu itself, not in a submenu |
| Paste Link, Remove, Table, Refresh | left out | DDE links are set in Properties; the others are data tools |
| View: Code, Object, Definition, Last Position, Immediate, Locals, Watch, Call Stack, Project, Properties, Toolbox | seen | Call Stack is a pane, not a dialog |
| Object Browser (F2) | missing | |
| Form Layout Window | missing | |
| Property Pages (Shift+F4) | missing | the pages open from `(Custom)` in Properties |
| Color Palette | missing | the colours are in Properties |
| Toolbars | different | one toolbar with the commands of Standard, and the main ones of Debug and Edit |
| Data View, Table, Zoom, Show Panes, Visual Component Manager | left out | data tools and Microsoft's repository |
| Project: Add Form to Add User Document, Add File, Remove, Properties | seen | |
| "Add Form" with templates and a tab Existing | missing | UBE adds an empty one at once |
| References | missing | a `Reference=` line must be typed into the file |
| Components (Ctrl+T) | missing | an `Object=` line must be typed into the file |
| Data Report, Data Environment, WebClass, DHTML Page, More ActiveX Designers | left out | Microsoft's own designers |
| Format | menu seen, commands in `tests/step11/designer` | "Tab Order" is UBE's |
| Debug, Run | seen | Quick Watch is a question, not VB6's dialog. Add Watch has a check box for "all procedures" where VB6 has lists of procedures and modules |
| Start With Full Compile | left out | the IDE always compiles everything (owner) |
| Tools: Add Procedure, Procedure Attributes, Menu Editor, Options | seen | Add Procedure has no Event and no "All Local variables as Statics" |
| Publish, SourceSafe | left out | Microsoft's own services |
| Add-Ins, Add-In Manager | missing | a question for the owner |
| (not in VB6) View: Code Overview | seen | on at first |
| Window: Split, Close, Next | seen | Split is side by side, not above and below; no list of the open windows |
| Tile, Cascade, Arrange Icons | left out | the modules are tabs |
| Help: Contents, Index, Search | missing | the help is not opened from the IDE |
| About | seen | without a version number |

### Keys and context menus

| VB6 | UBE | Notes |
|-----|-----|-----|
| F1 on a word, F2, Ctrl+P, Ctrl+T, Ctrl+Shift+J | missing | nothing happens |
| F6 to the other half | missing | |
| Ctrl+F2 to the list of objects | missing | |
| Shift+F10 | different | in the code the menu comes at the mouse, not at the cursor; on a form and in the Project window none comes |
| Context menus of code, form, Project window, Watches | seen | also Errors and the tabs. Watches: source |
| Context menus of Toolbox, Properties, Immediate, Locals, toolbar | missing | |
| Ctrl+Y, Tab and Shift+Tab on a block, Ctrl+Z | seen | |
| Ctrl+Up and Down, Insert, drag of text | source | |

### Editor, windows, dialogs

| VB6 | UBE | Notes |
|-----|-----|-----|
| the list after a dot | seen, one fault | after `Me.` in a form the library's inner procedures are offered too (`AddArray`, `ArrowsMove`) |
| Find and Replace | seen | the last texts are not kept in a list |
| Procedure View, Full Module View | missing | always the full module |
| zoom (Ctrl and the wheel) | missing | not in VB6; every editor of today has it |
| Options, Editor and Editor Format | different, seen | one page. Missing: Auto Indent, Drag-and-Drop, Full Module View, Procedure Separator, the colours, Margin Indicator Bar |
| Options, General | seen | missing: Show ToolTips, Collapse Proj. Hides Windows |
| Options, Docking and Advanced | left out | the panes have fixed places, there is one window |
| Options, Environment | different, seen | missing: Show Templates For, Templates Directory |
| start dialog | seen | New only; missing: its tabs Existing and Recent |
| Project Properties, General and Make | seen | |
| Project Properties, Compile, Component, Debugging | missing | the compiler reads some of their lines |
| Project window | seen | without the buttons View Code, View Object, Toggle Folders |
| Properties | seen | with the description below |
| Toolbox | seen | without tabs of the user's own |
| Menu Editor, group projects | seen | |
| command line | a project: seen | missing: /run, /runexit, /make, /out, /outdir, /cmd, /d. `ubec` does what /make, /outdir and /d do |

### The order of building

1. The fault after `Me.`; List Constants and the list after `=`.
2. Components and References.
3. Object Browser.
4. Help: the menu, and F1 on a word.
5. Keys and context menus; zoom.
6. Options: the rest of Editor, Editor Format with the colours, General; Procedure View.
7. Quick Watch, Add Watch, Add Procedure, About and the list in Find as in VB6.
8. New Project and "Add Form" with templates; the start dialog.
9. Print.
10. Project Properties: Compile, Component, Debugging.
11. Toolbox tabs, the buttons of the Project window, the list of windows, Split above and below.
12. Make Project Group, the command line, Form Layout, Property Pages, Color Palette.

The fault after `Me.` comes from `ClassMembers` in `CodeModel.cls`: it asks whether the form is a library module, not whether the module of the member's own procedure is one.
A `Friend` procedure whose `ProcModule` is a library module should be left out. This is read in the source; the correction is not made or tested.

### Questions for the owner

- **Add-Ins:** VB6's add-ins are 32-bit COM programs and cannot load. Recommended: wait, and design our own later.
- **Moving and docking the panes:** recommended: keep the fixed places.
- **VB6's four toolbars:** recommended: keep the one.
- **The page Compile:** which optimising choices UBE-Basic offers must be decided first.
- **Beyond VB6:** folding of code, a list of all uses of a name, renaming everywhere. Not planned without the owner's word.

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

All changes go through `TextBuffer.Change` (a range of text replaced by another), which is also what undo and redo repeat. Marks (bookmarks,
breakpoints) belong to the line and move with it.

**Never lose work.** Saving writes a new file beside the old one, reads it back, and only then puts it in its place. Every few seconds the texts that are not saved go to
the recovery folder (`IdeFiles.StateFolder`), with a list of what they belong to; a proper end removes them. If a start finds
the list of an IDE that is gone, it offers the texts.

## The editor

`CodeBox.ctl` draws a `TextBuffer` in a fixed-width font: colours, line numbers, marks, underlines, the list after a dot, parameter help and value
tips (all drawn by itself, so the keyboard stays where it is). `CodeText` splits a line into pieces for the colours and tidies a line when the
cursor leaves it: keywords and known names get their case, operators their blanks. Tidying never touches texts, comments and the indentation,
and keeps blanks that align `As` and comments.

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

A change makes the head longer or shorter. `ModuleDoc.HeadMoved` tells by how much, and the lines of the errors move with it until the next check.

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

Behind the window:

- `Session` holds the open projects (`ProjectDoc`) with their modules (`ModuleDoc`, whose text is a `TextBuffer`), and the group. A project or module
  remembers the bytes it was read from; when nothing was changed the same bytes are written.
- A program whose manifest wants an administrator runs with the rights of the IDE when it is started from there, as in VB6 (`DebugPort.PortStart`).
- `RunDesk` stands between the window and the debugger's engine (`debugger/Debugger.cls`): design, compiling, running and break mode, and what each
  command does in them. The window's timer lets it look at the compiler's process and at the engine; nothing waits.
- `MakeJob` starts the IDE's own program a second time as the compiler (`-ube ...`) and reads what it says from a file; there can be several at once. `Checker` checks on a thread.
- `Assist` helps while writing: the list after a dot, the parameters of a call, the ends of blocks, the object and event lists. It asks `CodeModel` and
  `NameBook`, which read the last good check.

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

- A file is saved to a new file beside it first, which then takes its place.
- Every four seconds the texts that are not saved are written to a folder of the user's settings. When the IDE starts and finds some there, it asks
  whether to open them. Saving or a normal end removes them.
- When the IDE is ended by force, the program that runs, the live controls and a compile (with LLVM's tools) end with it. What they left on the disk is
  removed when the IDE starts the next time (`IdeFiles.SweepLeftovers`, `DebugPort.PortSweep`): only folders and files whose name has the number of
  a process that no longer runs, never the texts that were not saved.
- Lines with a yes or no (Unattended, ThreadPerObject) are read as the compiler reads them (`ManifestPlan.IsYes`) and are written only when the user changes them.
- Every event of the windows has a guard: an error in the IDE itself goes to `Oops`, which keeps the texts, says once what happened, and goes on.

## The stopped program and the focus

A program that is stopped takes no messages. The IDE must therefore never wait for one of its windows. When it stops, the program allows the debugger to
come to the front (`SysDebugYield`), and `AppActivate` joins the input of another program only when that one answers.

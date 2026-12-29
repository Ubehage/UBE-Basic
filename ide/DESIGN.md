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
  `-texts` for what is not saved and `-log` for the messages. A failure in there cannot take the user's work with it.
- **Starting** (F5, and Ctrl+F5 for VB6 users' fingers) always compiles the whole project first, shows any errors before anything runs, and then
  starts the program. Owner, 2026-12-29: "VB6 has a feature to "start with a full compile". That is the only option in the UBE IDE." So there
  is no "Compile On Demand", no "Background Compile", and nothing is compiled ahead of F5. Meanwhile the status line says that it is
  compiling, the IDE can be used as always, and the user can cancel.
- **Running** is the debugger's engine (`debugger/Debugger.cls`), asked by a Timer.

## Texts

`TextBuffer` holds a file as lines, each with its own line end, and the file's encoding. What was not changed is written back byte for byte:
VB6's ANSI files, UTF-8 with and without a mark, CRLF and LF, a missing last line end. A letter that the ANSI code page does not have makes the file UTF-8,
which UBE reads (VB6 does not).
The head of a file (VERSION, the controls of a form, the Attribute lines that follow) is not shown, as in VB6; line numbers count from the first
line that is seen. The compiler and the debugger count in the file; `HeadLines` is the difference.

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
- `ModuleDoc.IsLibrary`: a file below std-lib (or below the project's own library) while the open project is not std-lib's own. It is never written. The first letter typed in it calls
  `MainWindow.MayChangeLibrary`, the one place for it, which says why nothing changes.

**Later, not built yet:**

- *Copying a changed procedure into the project.* `MayChangeLibrary` is where it will begin. Private helpers of the library's module, memory access that is
  refused outside std-lib, and methods of classes need a design in the compiler first. Who uses the copy: "I will say only in the project's own code. If the user
  wants to globally change something for one project, then they can make a copy of the library." (owner, 2026-12-29)
- *Making and choosing a copy of the library for one project:* a
  setting for `Library=` in the project's properties, and in the menu Project a command that copies std-lib into a folder of the user's choice, never over an existing one, and
  writes the line. The copy can then be edited in its tabs, as it is the user's own. Until then the line is written by hand, and it stays as it is when a
  project is saved, as every line that the IDE does not know.

## The windows

`MainWindow.frm` places everything itself: `ToolStrip`, two `TabRow`s with a `CodeBox` each (the second one appears with View, Split), and
`ListPane`s for the project, the properties, errors, locals, watches and the call stack. The Immediate window is a `CodeBox` too. Colours come
from `Theme`.

Behind the window:

- `Session` holds the open projects (`ProjectDoc`) with their modules (`ModuleDoc`, whose text is a `TextBuffer`), and the group. A project or module
  remembers the bytes it was read from; when nothing was changed the same bytes are written.
- `RunDesk` stands between the window and the debugger's engine (`debugger/Debugger.cls`): design, compiling, running and break mode, and what each
  command does in them. The window's timer lets it look at the compiler's process and at the engine; nothing waits.
- `Making` starts the IDE's own program a second time as the compiler (`-ube ...`) and reads what it says from a file. `Checker` checks on a thread.
- `Assist` helps while writing: the list after a dot, the parameters of a call, the ends of blocks, the object and event lists. It asks `CodeModel` and
  `NameBook`, which read the last good check.

## Nothing is lost

- A file is saved to a new file beside it first, which then takes its place.
- Every four seconds the texts that are not saved are written to a folder of the user's settings. When the IDE starts and finds some there, it asks
  whether to open them. Saving or a normal end removes them.
- Every event of the windows has a guard: an error in the IDE itself goes to `Oops`, which keeps the texts, says once what happened, and goes on.

## The stopped program and the focus

A program that is stopped takes no messages. The IDE must therefore never wait for one of its windows. When it stops, the program allows the debugger to
come to the front (`SysDebugYield`), and `AppActivate` joins the input of another program only when that one answers.

# Tests of the IDE

`Core.ube` is a console program that tests what the IDE is built on, without a window:

    ubec tests/step11/ide/Core.ube Core.com
    Core.com .

It prints `WRONG` for each fault and ends with `N good, 0 wrong`. It checks undo and redo with 400 random changes, the speed with 20,000 lines, the
tidying of lines, the code overview (400 random steps: kept up to date line by line it has the same pixels as one that is drawn at once; the places of the mouse; the time for a key and a page), the checking of single lines, the lines of a project file (where a new one goes, the section `[UBE]`, Version Information, Save As), and for every project and source file below the folder that opening and saving gives the same bytes. The
sources go through the tidying and the line check too; what it would change or object to is printed (mistakes on purpose in the tests).

`Definitions.ube` is a console program that asks for the definitions of names in `demo/` and in std-lib (run it from the repository's root):

    bash tests/step10/library/make-copies.sh
    ubec tests/step11/ide/Definitions.ube Definitions.com

The first line makes the copies of the library for the part about projects with `Library=`; without them that part is left out, and the program says so.

`OwnLibrary.ube` checks the standard library's own projects as the IDE does, for both systems: no false errors, and a real one is found at its line.
Run it in the root (about a minute); it ends with `10 good, 0 wrong`.

`Copies.ube` is a console program that tests the project's own copies of the library's procedures (ide/OwnCopies.bas) without a window: copying with the helpers, a second copy
into the same file, what cannot be copied, what is dropped when a copy is pasted elsewhere or renamed, a newer library, taking a copy out. It leaves a project in the folder that it is given:

    ubec tests/step11/ide/Copies.ube Copies.com
    Copies.com std-lib <empty folder>

It ends with `51 good, 0 wrong`, and `Used.ube` in the folder prints `<my>ef`.

`Manifests.ube` is a console program that tests the dialog Look and Manifest without its window: which lines a choice writes, changes and takes away, and what the dialog says.
It ends with `91 good, 0 wrong`.

`Safety.ube` (Linux: `SafetyLinux.ube`) is a console program that tests, without a window, that the IDE loses nothing; run it in the root:

    ubec tests/step11/ide/Safety.ube Safety.com
    Safety.com <folder for its files>

It checks the numbers of the lines with 300 rounds of random changes (cut, paste, undo, the program's text put back, another text on the disk), files that another program changes, empties,
cuts off or deletes, Undo and Redo over a file that was read again with Save after each (byte for byte, for a module, class, UserControl and a form with pictures),
files that may not be written or cannot be read, saves that fail, and the recovery: a process of its own is ended at every step at which a file is written, renamed or deleted, and each time one whole round of the texts must be found.
It opens and closes a project with a large module 24 times: the memory must not grow. It ends with `... good, 0 wrong` (Linux has some more, for two files whose names differ in capitals).

`Judge.ube` is a console program that tests which changed declarations a stopped program can take (`compiler/ChangeJudge.bas`), and how long the comparison takes with
5,000 variables and 19,000 lines:

    ubec tests/step11/ide/Judge.ube Judge.com
    Judge.com

Each of its cases reads the whole library, so it takes several minutes.

`desk/Desk.ube` (Linux: `DeskLinux.ube`) is a console program that runs the IDE's own RunDesk, without a window, with a small program that stands at a `Stop`. In each round it
changes the program's text at random (statements, procedures, variables, constants, a procedure cut and put in elsewhere, Undo, declarations that need a restart, which are taken back)
and goes on. Then the breakpoint must have gone with its line, the program must stand where the editor shows it, and it must print what a program prints that is made afresh of the same
text. It is its own compiler, so on Windows its name must end in `.exe`:

    ubec tests/step11/ide/desk/Desk.ube Desk.exe
    Desk.exe <folder for its files> [rounds] [seed]

Both end with `... good, 0 wrong`.

`Drive.ube` makes a small program that works the IDE with the mouse and keys, for the tests in the virtual machines. It reads lines such as `click 100 200`,
`type Dim a As Long`, `key C-S-F8`, `move X Y`, `drag X1 Y1 X2 Y2`, `wheel X Y -3`, `wait 500`. A wait of a fixed length is only for what is over at once.
For a compile the scripts remember the status line (`look X Y W H`) before the key that starts it, and then wait until it has changed and stood still for
five seconds (`rests 5000`), as it counts the seconds; `changes` waits only until it changes, `until Text` for a title. A wait in vain prints `STOPPED` and ends the
script after five minutes. `only UBE|Make` ends the script before its next key or letter when the window in front has none of these texts in its title, so that nothing is
typed into another program. The status line must therefore be where the script expects it: the window at the place that is given below
(`manifest.txt` is one script for both systems and still waits a fixed time). `demo/` is the project that the tests open.

## The windows

`linux.txt` (Linux Mint, 1280 x 800, the dark theme) and `windows.txt` (Windows 11, 1024 x 768, the light theme) work the IDE with `demo/Demo.ube` open and
its window where it stands the first time. (For another try on Linux, put `Place=750 0 16800 11400 0` below `[Window]` in
`~/.config/vb-program-settings/UBE.ini`: the window's left edge is then at 50, as the script expects.) Each part after a line `== name` is one script for `Drive.ube`; after it a picture of the screen is taken, which must be
looked at:

| Picture | What it must show |
|-----|-----|
| `stop` | the program's form over the IDE, `[run]` in the caption, a red line 7 |
| `tip` | the IDE in front, `[break]`, line 7 marked, `a = 10` at the mouse, `a` and `b` in Locals |
| `immediate` | `30` and `Pressed` in the Immediate window; Quick Watch says that `a` is 7 |
| `error` | "Run-time error '11': Division by zero" with End and Debug; `a` in Watches |
| `restart` | after Debug in the error box, End on the Run menu: design mode |
| `list` | `[design]`; the heading of `helper` in VB6's writing with its `End Sub`; the members of a Label |
| `params` | `Label1.Caption = "[]{}@"`; the parameters of MsgBox with the first one bold |
| `noend` | Errors (1): a Sub without End Sub |
| `split` | the code and the form side by side, no errors |
| `make` | (Windows) "Made ...Demo in ... s.": a program for Linux |
| `moved`, `left` | (Linux) the window at another place; then no window. Started again, the IDE stands where it was |
| `leave` | "Save changes to the following files?" with FMain |

`change-linux.txt` and `change-windows.txt` change the code of `change/Change.ube` while it is stopped:

| Picture | What it must show |
|-----|-----|
| `start` | `[break]` at line 13, `s` is `"<1>"` |
| `edited` | a line 13 more and `">!"` in Part; the yellow line is Debug.Print, 14 now, with its red point |
| `next` | after "Compiling the changes" the program stops in the second round, `s` is `"<1><2>!+"` |
| `immediate` | `? Part(9), s` gives `<9>!` |
| `inplace` | the running line itself changed: `list 2 <1><2>!+x` in the Immediate window, line 15 is the next |
| `leave`, `back` | "This change needs a restart: the declaration of s has changed."; after Cancel line 8 is as it was |
| `refused` | "The program cannot go on with the changed code: the declaration of mList has changed." with three buttons |
| `without`, `again` | the third round, line 4 as the program has it; after one Undo `1 To 4` is back |
| `cancelled` | "Compiling the changes was cancelled: the program is still stopped." |
| `form` | "This change needs a restart: the design of a form cannot change while the program runs." |
| `local`, `step` | a new local `t` in the procedure that runs; F8 goes to Next and Locals shows `t` |
| `mistake` | Errors (1): unknown name zz, still `[break]` |
| `ended` | `[design]`; no folder `edit-...` is left among the IDE's folders |

`pointers-windows.txt` and `pointers-linux.txt` (with `demo/Demo.ube`) move the mouse from each gap to each pane and say which pointer is shown: every line must begin with `good`. On Linux
the pointer cannot be asked for. There the IDE is made with a copy of the library (`-library`) whose `XEvents.Pointer` also writes `Handle` to the file `/tmp/core/pointer.txt`.
The Windows script needs the IDE maximized at 1024 x 768 with `Seen=1111`, `Dock=268`, `Properties=330` and `Low=167` below `UBE\Window`; the Linux one `Seen=1111` and `Place=750 0 16800 11400 0`.

`errors-linux.txt` and `errors-windows.txt` (with a copy of `demo/Demo.ube` that has a copy of the folder `names` beside it) fill the Errors pane. The IDE must be the window in front before the first key:

| Picture | What it must show |
|-----|-----|
| `live` | one bold row that the check has found: zz |
| `once`, `twice` | one row for each F5, only the last one bold, with another time |
| `moved` | the line's number is 3 more in both rows |
| `other` | two bold rows, zz and yy (the compiler tells of one mistake in each procedure); the rows above are pale |
| `fixed` | all rows are pale, the tab says Errors without a number |
| `runs`, `ended` | the last row, bold: "Demo: no errors"; no row is chosen |
| `old` | the cursor is at the line of the first row |
| `before`, `enter` | the cursor at the end of the text; after Enter at the line of the first row again |
| `menu`, `cleared` | the menu with Clear; then "No errors" |
| `many`, `more` | twelve bold rows, then twelve pale ones and twelve new bold ones, the first of them is seen |
| `question` | "Save changes to the following files?", the old project still behind it |
| `opened` | the project Names; the pane says "No errors", the tab Errors without a number |

`empty.txt` works the IDE on either system, started without a file name, with keys only. Before it, an IDE must have opened `demo/Demo.ube` once (it is the first of the recent projects):

| Picture | What it must show |
|-----|-----|
| `start` | the dialog New Project over an empty work area, with the check box "Don't show this dialog in the future" |
| `empty`, `menu` | no editor and no tabs; in the File menu only New, Open, the recent projects and Exit are not dimmed |
| `keys` | the same after twelve shortcut keys that need a project |
| `new` | a new project with Form1 |
| `again` | the empty area after Close Project, then the project Demo |
| `ask`, `kept` | "Save changes to the following files?"; after Cancel everything is as it was |
| `gone` | empty again |

`overview-linux.txt` and `overview-windows.txt` (with `compiler/CodeGen.cls` as the only module of a project) use the code overview:

| Picture | What it must show |
|-----|-----|
| `open` | the beginning of the text in the overview, the part that is seen marked at its top |
| `click` | the text from the place that was clicked |
| `pull`, `wheel` | the mark under the mouse, text and overview further on; then nine lines on |
| `marks` | the selected lines |
| `split` | both editors with an overview of their own |
| `off` | no overview: the text goes to the scroll bar |

`marks.txt` does the same on either system with `clean/Clean.ube`, which has no mistakes:

| Picture | What it must show |
|-----|-----|
| `marks` | in the overview a red square for the breakpoint, a blue one for the bookmark and the line of the cursor |
| `find` | the line that was found |
| `stop` | the yellow line of the statement that runs next |
| `menu` | Close Project, New and Open are dimmed while the program is stopped |

`names-linux.txt` and `names-windows.txt` (with `names/Names.ube`) type names in small letters and give declarations other capitals:

| Picture | What it must show |
|-----|-----|
| `handler` | `Form_Click`, `cmdGo_Click`, `txtName_KeyPress(KeyAscii As Integer)`, and in the lines `Ticker_Tick`, `Me.txtName.Text`, `Module1.Greeting`, `Total` |
| `retype` | `TICKER` and `total` everywhere in the file |
| `undone` | the uses are `Total` again, and the last word typed is gone |
| `break`, `tip` | the Run menu says Continue; so does the tip of its button: "Continue (F5)" |
| `spread` | `GREETING` in both lines; the step was made without compiling (no new row in the Errors pane) |

An IDE ended by force leaves `<Name>.debug.*` in the folders of its projects. The next start must delete them, but no file `*.debug.*` of somebody else.

`kin-linux.txt` and `kin-windows.txt` run the group `kin/Kin.vbg` (a program, a DLL and a control, each with a `Module1`), none of which has been made:

| Picture | What it must show |
|-----|-----|
| `run` | the program's form with the yellow control, `Total: 0`; no errors, the control's tool in the toolbox |
| `stop` | `[break]` at line 4 of the DLL's Module1; the call stack Module1.Taxed, Till.Take, FShop.Add_Click |
| `two` | the DLL and the control changed in one break: the form shows `Sum Total: 130`; `till 130 ...part` stands before `total 130 ...kin` |
| `ask` | "The program cannot go on with the changed code: the Public members of Till have changed, and other programs see it." |
| `without` | the program runs with 260, the module Till has no `extra` |
| `restart` | the program begun again: `Sum Total: 0`; Till has `extra` |

`copies/script.txt` works the IDE on either system with `copies/Used.ube` open, whose copy of `Left` says that it was made of another version:

| Picture | What it must show |
|-----|-----|
| `newer` | "The library has a new version of procedures that Used has its own copy of": `Left` |
| `compare` | both side by side, the changed line of the project's coloured |
| `kept` | the library has the one that the copy was made of; "Keep My Copy" is gray |
| `library` | the library's `Mid` in a tab "Strings (library)" |
| `ask` | "Change the Standard Library": copy `Mid` into the project (with `MAXLL` and `Piece`), or copy the whole library |
| `copied`, `changed` | `Mid` in the tab "Strings (copy)", then with a line more |
| `run` | a box with `<my><mid>` |
| `own` | the second way of the question, chosen |
| `compare2` | the menu Project with "Compare with the Library..." |

`manifest.txt` works the dialog Look and Manifest on either system, with `../designer/orders/Orders.ube` open:

| Picture | What it must show |
|-----|-----|
| `props` | Project Properties with the button "Look and Manifest (UBE)..." |
| `plain`, `picked` | the page General: the first choice of each list, then classic, administrator and "adapts to each screen", each with its explanation |
| `rare` | the page Advanced, "Paths longer than 260 characters" checked, no text cut |
| `codebad` | "The code page is UTF-8, Legacy or the name of a language" |
| `own`, `noname` | a file of one's own: the rest is gray, the field and "..." are not; OK asks for the file's name |
| `none` | "Without a manifest the program has the classic look..." |
| `back`, `again` | the choices of `picked` as they were, also after OK |
| `saved` | the program runs with the classic look, although it wants an administrator; the project has a changed mark |
| `after`, `rare2` | the other theme, the same choices; `UTF-8` |
| `frames` | the designer with classic controls |

`license.txt` works Project Properties on either system, with a copy of `../../step9/licensed/UbeLic.vbp` open, a project of ActiveX controls:

| Picture | What it must show |
|-----|-----|
| `props` | "Require License Key" checked |
| `other` | the type ActiveX DLL: it is gray and still checked |
| `off`, `again` | not checked, also after OK; the project has a changed mark |
| `dark`, `darkother` | the same in the other theme |
| `saved` | checked again and saved: `RequireLicenseKey=-1` in the file |
| `savedoff` | not checked, saved: `RequireLicenseKey=0`; the first theme again |

When the IDE is ended by force, a program that it debugs ends too (`taskkill /f`, `kill -9`). Ended by SIGTERM while it asks for the texts that were not saved,
it ends without a box, and asks again at the next start.

`group/Both.vbg` has a program with a thread that never rests: F5, then Ctrl+Break stops it, and the Call Stack shows both threads.

# Tests of the IDE

`Core.ube` is a console program that tests what the IDE is built on, without a window:

    ubec tests/step11/ide/Core.ube Core.com
    Core.com .

It prints `WRONG` for each fault and ends with `N good, 0 wrong`. It checks undo and redo with 400 random changes, the speed with 20,000 lines, the
tidying of lines, the checking of single lines, the lines of a project file (where a new one goes, the section `[UBE]`, Version Information, Save As), and for every project and source file below the folder that opening and saving gives the same bytes. The
sources go through the tidying and the line check too; what it would change or object to is printed (mistakes on purpose in the tests).

`Definitions.ube` is a console program that asks for the definitions of names in `demo/` and in std-lib (run it from the repository's root):

    bash tests/step10/library/make-copies.sh
    ubec tests/step11/ide/Definitions.ube Definitions.com

The first line makes the copies of the library for the part about projects with `Library=`; without them that part is left out, and the program says so.

`Drive.ube` makes a small program that works the IDE with the mouse and keys, for the tests in the virtual machines. It reads lines such as `click 100 200`,
`type Dim a As Long`, `key C-S-F8`, `move X Y`, `drag X1 Y1 X2 Y2`, `wheel X Y -3`, `wait 500`. `demo/` is the project that the tests open.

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
| `restart` | "This change needs a restart. Restart now?" |
| `list` | `[design]`; the heading of `helper` in VB6's writing with its `End Sub`; the members of a Label |
| `params` | `Label1.Caption = "[]{}@"`; the parameters of MsgBox with the first one bold |
| `noend` | Errors (1): a Sub without End Sub |
| `split` | the code and the form side by side, no errors |
| `make` | (Windows) "Made ...Demo in ... s.": a program for Linux |
| `moved`, `left` | (Linux) the window at another place; then no window. Started again, the IDE stands where it was |
| `leave` | "Save changes to the following files?" with FMain |

`group/Both.vbg` has a program with a thread that never rests: F5, then Ctrl+Break stops it, and the Call Stack shows both threads.

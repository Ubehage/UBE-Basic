# Forms on Linux (step 9.6)

## The test programs of Windows on Linux

The programs that compare UBE with VB6 (`vb6-lang/measure/m135` to `m153`, `tests/step9/forms`, `tests/step9/mdi`) also run on Linux. They ask Windows itself
many things through Declares; `port.pl` writes a copy of each program in which those go to `LinApi.bas`, and that asks std-lib's Linux side.

1. `bash tests/step9/linux/build.sh [compiler] [folder] [library]` builds them (on Windows) into `linux-tests.tgz`.
2. Unpack that on a Linux with a desktop (the virtual machine "UBE Build Mint") and start `bash run.sh`. It takes about ten minutes, moves the mouse and presses keys.
3. It tells how many lines differ from `windows/Name.txt`, what the same programs give on Windows; the lines are in `Name/differences.txt`. Look at the pictures
   (`shot*.bmp` in each folder) too.

What differs, and why:

| Programs | Difference |
|-----|-----|
| all | the letters: stand-in fonts have other widths and heights than Windows' own when those are not installed |
| `M135Life`, `M150Mdi`, `MdiUse` | sizes of the window manager's frames; the order in which windows are painted again |
| `M141Fonts`, `M146Lists` | what `LinApi.bas` does not tell (LOGFONT, types of numbers); the order of `æøå` follows the user's language |
| `M147Seen` | paths with `/`; one drive; a key that the keyboard's layout does not have; `[up]`, which the test itself writes |
| `M149Menus`, `M150Mdi`, `M152Bars`, `MdiUse` | the texts of the system menu are in English; the system menu of a form belongs to the window manager |
| `M151Drag`, `M153OleDrag` | no extra MouseMove after a drop; the number of repeated DragOver and GiveFeedback; a text dropped on the desktop is taken there |

## Each part against Windows' own

The controls, the drawing and the menus are std-lib files that can also be compiled for Windows. There the same messages or calls go to Windows' own control
and to UBE's, and the answers and all pixels are compared. Each folder has a README. They show windows or a hidden desktop: run them in the virtual machine
"UBE Build W11". Paths such as `temp/lx/edit` in the scripts are the work folder they were written in.

| Folder | What |
|-----|-----|
| `buttons` | buttons, scroll bars, edges of windows, tool tips, glyphs |
| `edit` | the text box |
| `gdi` | drawing, regions, metafiles, icons |
| `lists` | the list box and the combo box |
| `menus` | menus, MDI windows, captions |
| `random` | `W2.bas`: random calls that make, move, show, hide and destroy windows, on both systems; `norm.sh` takes out what depends on the desktop |

## On Linux only

| Folder | What |
|-----|-----|
| `clipboard` | the clipboard and OLE drag and drop with other programs (GTK, a partner that misbehaves) |
| `dialogs` | MsgBox, InputBox, SendKeys, AppActivate, the error box |
| `activate` | AppActivate with the program's own captions right after Show (`Activate`, part of `run.sh`; `expected.txt` is VB6's output, UBE on Windows gives the same) |
| `back` | the keyboard after a window was minimised and came back: start `Back`, type `a`, click its button in the taskbar twice, type `b`; the last line must be `state 0, active form FBack, text /ab` when the second box had the focus, `ab/` for the first (until 2027-01-01 the `b` never arrived) |
| `threadend` | SIGTERM and SIGHUP, with one thread, with a worker's forms and with a worker that uses Main's: `bash run.sh ./ThreadEnd` after `ubec threadend/ThreadEnd.vbp ThreadEnd -target linux`. `run.sh` says how each case must end; the last line must be `wrong 0` |
| `menuend` | an open menu, MsgBox or InputBox when a signal ends the program, its form is unloaded or another program is used; on Windows `MenuEnd end ask` (`input`, `box`) ends the session for the program: "the program is gone", and no "went on" (`MenuEnd`, part of `run.sh`; its `results.txt` must be `expected.txt`) |
| `printer` | printing through CUPS |
| `text` | fonts, metrics, layout of text |

`xt.bas` is the program that moves the mouse and presses keys for the scripts.

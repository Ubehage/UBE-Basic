# Forms (step 9.2)

All of these show windows and take the focus: run them in the virtual machine "UBE Build W11", never on a desktop in use.

- **FormUse.vbp**: collections, instances, `WithEvents` on controls, modal and owned forms, text boxes, labels, buttons, validation, the end of
  the program. VB6 and UBE compile the same source; it writes `results.txt` next to itself. `vb6.txt` is VB6's output, `expected.txt` UBE's.
  They differ on purpose in these lines: `FMain.Text1` alone does load a form in UBE; `FMain.Enabled` is the form's own setting while a
  modal form is up; VB6 makes a text box anew when `Alignment` changes and fires stray Change events; a label's
  `Width = 700` stays (VB6 720); the decimal point.
- **Looks.vbp**: one form with the styles of the three controls. Compared by eye with VB6's (screenshots of both, enlarged). A label
  with `AutoSize` has the size of its text from the start; VB6 leaves that to its designer.
- **names/run.sh**: what names mean inside a form, compile errors included; runs anywhere. The same cases as `vb6-lang/measure/m134-form-names`.
- `vb6-lang/measure/m135-form-life` compiled by UBE is the test of events, keys, mouse and focus; its README lists what differs.

`toolbar/ToolBar.ube` shows four windows: the two tool windows with ShowInTaskbar (BorderStyle 4 and 5) and the plain one have a button in the taskbar,
the tool window without it has none (look at the screen; Cinnamon groups them and shows 3 at the icon).

`libnames/LibNames.ube` has names of its own like those that VB6's libraries give without a prefix (Default, Color, Checked, Gray ...), as variables,
constants, procedures, parameters, controls, members and labels, and uses the library's in `Other.bas`. It writes `results.txt`: `libnames/expected.txt`.

`graycheck/GrayCheck.ube` reads the pixels of flat and 3D check boxes from the screen: the frame and the mark are there with each value and after a new
caption, Enabled, the focus, Visible, Refresh and the space bar (Windows' own button shows no box for a flat grayed one). It writes `results.txt`:
`graycheck/expected.txt`, the same on both systems. It must end by itself. `show` on the command line leaves the window open.

`activeform/ActiveUse.vbp` moves the focus between two forms, an MDI form and its children in every way there is (Show, AppActivate, SetFocus, ZOrder,
Hide, Unload, on Windows also SetForegroundWindow, SetActiveWindow and SetFocus of user32), and writes to `ActiveUse.txt` what Screen.ActiveForm and
Screen.ActiveControl say in the next statement and after DoEvents, and which events came. `vb6.txt` is VB6's output, and UBE's on Windows is the same;
`expected-linux.txt` is without the steps with user32. Start it from a console that is in front: Windows gives the focus to no other program.

`gaps/Gaps.vbp` holds what VB6's type library has and is easily forgotten: Palette and PaletteMode (also as lines of a .frm and a .ctl), ContainerHwnd, `[_Default]`,
members that only refuse, VB.Global, names of arguments, the numbers and texts of late errors, `As New` variables passed before their first use, Cls before `AutoRedraw = False`, and `VBA.Width`. VB6 compiles the same source.
`gaps/Paper.vbp` has the Palette lines of a .dob and a .pag (VB6 cannot compile a program with a document). They write `Gaps.txt` and `Paper.txt` and end by themselves; all
lines are `ok`, in VB6 too, and the last one counts none wrong. `gaps/GapsThread.ube` is `Gaps` with a second thread that does all of it with
Main's form, while Main handles its events; with the word `wait` on the command line Main only waits. Both write `Gaps.txt` as `Gaps` does.

`order/Order.vbp` writes the order of `Controls` (loaded, after ZOrder, Load, Controls.Add, a new Container and Unload), and what `Move` and `Width` do to a ComboBox and a
DriveListBox, whose height is their font's: `Move` with a height is error 383 and moves nothing, and the height stays the same at every width. It writes `order.txt`:
`order/expected.txt` on both systems, `order/vb6.txt` is VB6's output. With `show` on the command line the window stays for four seconds. VB6 differs only late bound: with omitted or named arguments it gives error 448, and another text with `CallByName`.
A ComboBox of style 1 is left out: VB6 refuses a height in `Move` there too, although it takes one by `Height`; UBE-Basic takes both. Nor are widths compared below VB6's smallest (390 and 270 twips).

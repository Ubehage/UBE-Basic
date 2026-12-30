# UserControls (`vb6-lang/23-components.md`)

| Folder | Tests |
|---|---|
| `clear/` | BackStyle 0: what shows through a control with a mask, a windowless one, one that answers HitTest and one with AutoRedraw; how they lie over each other and over other controls while they move and the form's color changes; which control the mouse hits |
| `web/` | AsyncRead from a web server: each type of value, a redirect, a broken and a missing answer, many at once, cancelling, unloading while a transfer runs |
| `nested/` | UserControls that stand on one another, directly, on a Frame, moved there at run time or inside a composite one: in which order they end, and that all of their own still works in UserControl_Terminate |

What VB6 does, and the programs that measured it: `vb6-lang/measure/m80-components`, `m81-propbag`, `m82-ctlpersist`, `m83-asyncread`,
`m158-control-types`, `m159-ambient`, `m160-control-parts`, `m173-nested-controls`. UBE compiles the same projects; with `-d UBE=0` they write `results.txt` as VB6 does.

**`clear/Clear.ube`** moves the mouse: run it in a virtual machine only. Its output is `clear/expected.txt` on both systems. The pictures have to be
looked at: at first the red disc with a hole lies over the blue ring, and lines, text and the gray box show through everything that is not
drawn; after about 5 seconds the disc and the second ring have moved without leaving anything behind; then the form is light blue and
the box green, and everything over them is still there.

**`web/Web.ube`** needs the server in its folder: `server.py` (Linux) and `server.ps1` (Windows). The program starts it itself, on port 8123. No line may begin
with FAIL. How often the code 11 (a part has come) shows, and in which order several at once finish, differs from run to run. VB6's codes 1 and 2
(looking for the server, connecting) come from the system, so there Windows and Linux differ.

**`nested/Nested.ube`** closes itself after a second and writes `results.txt` in its folder: the same as `nested/expected.txt` on both systems. VB6's differs in one
number only: ScaleWidth is 0 in UserControl_Terminate.

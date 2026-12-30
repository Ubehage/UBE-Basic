# ActiveX controls without a window

`UbeBare.vbp` has controls with Windowless: `Disc` (a mask with a hole), `Ring` (HitBehavior 2), `Halves` (HitTest), `Pad` (focus, keys, drawing
outside Paint) and `Nest` (a Ring, a label, a shape and a timer on another such control); and `Glass`, which has BackStyle 0 and a window. The programs send keys and move the mouse, so they belong on a test
machine: leave its mouse and keyboard alone.

    ubec UbeBare.vbp UbeBare.ocx
    ubec Bare.vbp Bare.exe
    ubec Glassy.vbp Glassy.exe

On Linux: `-target linux`, `UbeBare.so`; the compiler needs one of the two libraries in this folder. For the last two, on Windows:

    regsvr32 /n /i:user UbeBare.ocx
    csc -platform:x64 -r:System.Windows.Forms.dll -r:System.Drawing.dll BareAx.cs

| Program | What it does | Expected |
|---|---|---|
| `Bare` | UBE's own form: which control a click is for, focus, Tab, letters, the mouse kept, drawing, tips, moving, colors, hiding, sizes. It writes `Bare.txt` | 39 good, 0 wrong, on both systems |
| `Glassy` | `Glass` on UBE's form: hWnd in Paint, clicks on it and beside it, a constituent with a window made later, moving, hiding. `Glassy.txt` | 14 good, 0 wrong, on both systems |
| `mshta BarePage.hta` | a page, which can do without the windows as well; `BarePage.hta.txt`. It must be in front | 9 good, 0 wrong |
| `BareAx.exe` | .NET's AxHost, which cannot: the controls have windows; `Glass` shows the form where nothing is drawn | 11 good, 0 wrong |

Look at the screen as well. `Bare`: the lines of the form, the label and the red line of the gray box show through everything that is not drawn; the first white
box gets a red frame with the focus and a row of blue marks, which goes with the next text; two tips; then the disc and the second ring have moved without
leaving anything behind.

`Glassy`: the disc, the label, the red bar and the added text box, and nothing else of the control, over the form's lines and the gray box; the same after it moved and
after it was hidden and shown. The lines that stay in its place when the form's BackColor changes are the form's own.

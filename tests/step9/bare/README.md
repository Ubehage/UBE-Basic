# ActiveX controls without a window

`UbeBare.vbp` has controls with Windowless or BackStyle 0: `Disc` (a mask with a hole), `Ring` (HitBehavior 2), `Halves` (HitTest), `Pad` (focus, keys, drawing
outside Paint) and `Nest` (a Ring, a label, a shape and a timer on another such control). The programs send keys and move the mouse, so they belong on a test
machine: leave its mouse and keyboard alone.

    ubec UbeBare.vbp UbeBare.ocx
    ubec Bare.vbp Bare.exe

On Linux: `-target linux`, `UbeBare.so`; the compiler needs one of the two libraries in this folder. For the two others, on Windows:

    regsvr32 /n /i:user UbeBare.ocx
    csc -platform:x64 -r:System.Windows.Forms.dll -r:System.Drawing.dll BareAx.cs

| Program | What it does | Expected |
|---|---|---|
| `Bare` | UBE's own form: which control a click is for, focus, Tab, letters, the mouse kept, drawing, tips, moving, colors, hiding, sizes. It writes `Bare.txt` | 39 good, 0 wrong, on both systems |
| `mshta BarePage.hta` | a page, which can do without the windows as well; `BarePage.hta.txt`. It must be in front | 9 good, 0 wrong |
| `BareAx.exe` | .NET's AxHost, which cannot: the controls have windows | 4 good, 0 wrong |

Look at the screen as well. `Bare`: the lines of the form, the label and the red line of the gray box show through everything that is not drawn; the first white
box gets a red frame with the focus and a row of blue marks, which goes with the next text; two tips; then the disc and the second ring have moved without
leaving anything behind.

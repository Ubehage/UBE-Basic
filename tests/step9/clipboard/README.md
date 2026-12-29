# The Clipboard (step 9.5)

`ClipUse.bas` checks what `vb6-lang/measure/m154-clipboard` does not: that a new text also replaces the forms Windows made from the old one, named
arguments, letters outside ANSI, and the wait while another thread holds the clipboard open. It writes `results.txt` beside the program; `expected.txt`
is what it should hold. `m154-expected.txt`: the measuring program made by UBE.

Both write to the clipboard: run them in the virtual machine "UBE Build W11" only, with the pictures named in m154's README beside the program.

What differs from VB6 on purpose:

- Writing over another program's content empties the clipboard first. VB6 leaves the other formats there, so old text can stand beside a new picture.
- Text is Unicode.
- While another program holds the clipboard open, UBE waits up to a second before error 521; VB6 fails at once. (m154 holds it open in the same thread,
  which Windows lets pass: there is no error in UBE's output.)
- An icon goes there as a bitmap (VB6: error 460). A bitmap as vbCFPalette is error 461 (VB6 does nothing, without an error).

## Pictures that something shows through: `clear/`

`ClearClip.ube` puts pictures on the clipboard and compares what comes back dot by dot, drawn on red and on blue. Build it for both systems, put it
in one folder with the pictures of `clear/`, `rgb24.bmp`, `rgb.png`, `rgb.jpg` and `icons.ico` from `vb6-lang/measure/m138-pictures`, and
`rgba-laced.png`, `rgba16.png`, `rgb-see.png`, `grey-alpha.png` and `palette4.png` from `tests/step7/icons`. In the virtual machines only:

- `ClearClip own soft.png rgba-laced.png rgba16.png rgb-see.png grey-alpha.png palette4.png rgb.png cross.gif rgb24.bmp rgb.jpg icons.ico disc4.ico
  soft32.ico turns.cur` writes `results.txt`; `expected.txt` is the same on Windows and Linux.
- `other.ps1` (Windows: .NET and WPF) and `other.sh` (Linux: GTK; with `gtkclip.py` and `partner.py` from `tests/step9/linux/clipboard/linux`) take
  each picture as another program does, compare it with the file, and give one back: `other-windows.txt`, `other-linux.txt`.
- `ClearClip show 10 soft.png rgba-laced.png cross.gif soft32.ico disc4.ico turns.cur palette4.png icons.ico rgb24.bmp` draws each file and, to its
  right, what came back, on stripes of colors. To be looked at: both are the same, except `turns.cur`.

Two differences are right. The colors of `soft32.ico` are other by 1: an icon is blended by the system, a bitmap by its colors times alpha.
`turns.cur` has dots that turn round what is behind them. No picture file can say that; they become what they are on white.

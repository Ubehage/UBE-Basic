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

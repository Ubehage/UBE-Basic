# The printer (step 9.5)

All of it prints: run it in the virtual machine "UBE Build W11" only, never on another PC. The printers are described in
`vb6-lang/measure/m155-printer/README.md`; the pictures of `vb6-lang/measure/m138-pictures` stand beside the programs.

| Test | What it shows |
|-----|-----|
| `m155-expected.txt`, `m155-no-printer-expected.txt` | what the measuring program m155 made by UBE writes, with the printer "UBE test" and without any |
| `PrintHidden.vbp` | `hidden.pdf` and `shown.pdf` must look the same: `PrintForm` of a form that is not shown, and of the same form shown |
| `TwoPrinters.bas` | two printers with a document each at the same time; needs a second printer "UBE second" with the port `C:\ubetest\second.pdf` |
| `PrintThreads.bas` | a document belongs to one thread: a page printed while Main computes, twelve documents of two pages by six threads at once without a lock (each page has rows of one letter in one color), one that is thrown away, one of Main's. `PrintThreads.txt`: `printers True, page 1`, `after the thread page 0`, `documents 12, mixed 0`, `documents 14, mixed 0`, `done`. On Linux (`../linux/printer`) also with `DISPLAY` taken away |

`TwoPrinters`: `two-printers-expected.txt`. The default printer in it may be either: Windows makes the one used last the default.
The pages (PDF) were looked at beside VB6's on 2026-12-28.

What differs from VB6 on purpose:

- Each item of `Printers` is a whole printer: it can be changed and printed on by itself, also while others have a document open. In VB6 they can
  only be read (error 383, for `Print` 438). `Printer Is p` is True after `Set Printer = p`.
- `Set Printer = Nothing` goes back to the default printer, which `Printer` then follows. VB6 without printers: error 91.
- `NewPage` puts the place at the upper left corner of the paper also when the scale is turned round. VB6 sets CurrentX and CurrentY to 0.
- With `FontTransparent = True` the paper's drawing shows through the letters. VB6 paints white behind them.
- A font size is the nearest the printer has. VB6 is off by one dot at some sizes (10 becomes 10.08).
- PaperBin, Duplex and Zoom give what the driver has set. VB6 gives 0 when the driver does not support a choice.
- A `Width` or `Height` the printer cannot do leaves the paper as it is. VB6 goes back to the default paper.
- Copies and Page are Long.

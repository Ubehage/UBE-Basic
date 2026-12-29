# Resource files (step 7)

How UBE reads resources is in `vb6-lang/24-app-and-globals.md`, "Resources".

| Files | What they check |
|---|---|
| `ResUse.vbp`, `ResUse.res` | everything `LoadResString`, `LoadResData` and `LoadResPicture` give; writes `results.txt` and shows the pictures for five seconds. `make-res.pl` made the `.res` |
| `ResLlvm.ube`, `Llvm.res` | a file written by LLVM's `llvm-rc` from `Llvm.rc`: names, languages, an icon |
| `ResNone.ube` | a program without resources: error 326 |
| `ResOwn.ube` | what the compiler adds itself: the program's icon and version |
| `ResThreads.ube` | eight threads reading at once |
| `errors/` | damaged, doubled and missing files; `expected.txt` holds the compiler's messages, `make-bad.pl` made the files |

`expected.txt` is UBE's `results.txt`, `vb6.txt` VB6's, both for a user with Danish as language (on Linux: `LC_ALL=da_DK.UTF-8`).
`expected-console.txt` is the output of the console programs. ResUse opens a window: run it in a virtual machine.

What differs from VB6 on purpose:

- A program whose form has no icon of its own has no icon 1: `LoadResPicture(1, vbResIcon)` is error 326. VB6 puts in its standard icon.
- Bitmap 109 of the file (16 bits per dot with color masks) loads; VB6 gives error 481.
- Icons and cursors with 32 bits per dot keep their transparency, so 202, 204 and 302 have other dots.

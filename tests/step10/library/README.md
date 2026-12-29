# Tests of `Library=` and `-library`

`bash tests/step10/library/make-copies.sh` makes changed copies of `std-lib` in `temp/library`. In the good ones `Space` gives dots instead
of blanks; `Partition`, which the library makes with `Space`, must then show dots too.

| Project or command | What must happen |
|---|---|
| `Normal.ube` | the normal library: `Space: [   ]`, `Partition: [   0:   9]` |
| `Copy.ube` | the copy, by a path from the project file: `Space: [...]`, `Partition: [...0:...9]` |
| `CopyVb.vbp` | the same in a `.vbp`, written with `\` and one at the end |
| `Blank.ube` | the same with a blank and an æ in the path; the file itself is in the ANSI code page |
| `Normal.ube` with `-library temp/library/changed` | the copy |
| `Copy.ube` with `-library std-lib` | the option goes before the line: the normal library |
| `LibUse.bas` (not a project) with `-library` | the copy; without `Option Console` it has no console window of its own |
| `Copy.ube` with `-debug`, `-whole`, `-target linux` | the copy |
| `Gone.ube` | an error that names the folder and the line; exit code 2 |
| `Torn.ube` | an error that names the module file that is missing; exit code 2 |
| `Old.ube` | an error that names the procedure that the compiler needs, and the folder; exit code 2 |
| `Broken.ube` | an ordinary error with the file and line in the copy; exit code 1 |

# Tests of changed copies of library procedures (`LibraryCopy=`)

What it is: `compiler/DESIGN.md`, "Changed copies of library procedures in a project". The programs print the same on Windows and Linux.

| Project | What it checks |
|---|---|
| `Texts.ube` | `Left` changed, with a new helper that calls the program: `Left$`, `VBA.Left`, `Strings.Left` with named arguments, a Variant, Null; `Environ$` and `Replace` keep the library's. The helper `LocalDay` alone changed: `Format$` and `Format` of the program use it. `Collection.Add` changed: early, late, in a Variant, `CallByName`, on another thread; the program's own class with a member `Add` stays |
| `Kinds.ube` | a new Type, Enum and variable in a copy; `InStr` with 2, 3 and 4 arguments; the operator `Like` (`StrLike`); an error raised in a copy |
| `Looks.ube` | a form: `TextBox.Text` changed (early, late, `As Control`, `With`, default member, `CallByName`), `Form.Move`, and the helper `PutSize` of all controls: the picture shows the form "moved by the copy" and its text boxes 300 twips further to the right than they were told |

The answers are in `Texts.out`, `Kinds.out` and `Looks.out`. `Looks` writes its own into `Looks.txt` in its folder.

    bash tests/step10/copies/check.sh ubec.com folder

compiles the projects in `errors/` (what is refused, at the copy's own file and line; a copy older than the library; a file of one system) and asks `tool/CopyTool.ube`
what the IDE asks of `compiler/LibraryCopies.bas`: what a procedure needs, the copy file's text, the comparison, keeping a copy. The answers are the `.txt` files there.

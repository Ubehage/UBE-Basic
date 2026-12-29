# Errors found by writing the documentation

Each program holds the cases of one or more reported errors; `expected/` is what UBE must print. Where VB6 can run the same source, the
values are VB6's (`vb6-lang/measure/m156-syntax-cases` holds what VB6 accepts and refuses).

| Program | What it checks |
|---|---|
| `Syntax` | `EndIf`, `= >` and `> <`, `&17`, `Rem` after a statement, comments continued with `_`, `n^2` |
| `Constants` | functions allowed in constants |
| `Jumps` | jumps into For, For Each and With blocks, also with `Resume` |
| `AsmNames` | names in `Asm` blocks |
| `TypeInVariant`, `TypeLeak` | Types in Variants: members, copies, nothing left in memory. TypeLeak needs up to 90 seconds |
| `RuntimeMemory` | the memory procedures of `msvbvm60` (`VarPtr` forms, `GetMem4`, `PutMem8` ...), without that file |
| `LateThreads` | `CallNew` on a method of an `Object` or Variant, and its errors |
| `LateOptional` | late calls that leave out an Optional ByRef argument |
| `FilterEmpty` | `Filter` of an empty array |
| `StopFlag` | a thread sees a module variable that another one changes in a loop |
| `LongName` | very long names |
| `AnyArrays` | `a() As Any` in a Declare; Windows only |

`errors/` holds what must be refused or warned about, with the messages in `errors.txt`.

How to run, from the repository's root:

1. `bash tests/reported/build.sh <compiler> <folder>` (add `-target linux` for Linux) builds everything and checks `errors/`.
2. Run each program with its output in `<folder>/<program>.out`.
3. `bash tests/reported/build.sh check <folder>` compares the outputs with `expected/`.

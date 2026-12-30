# Variables with the names of functions

A program may have variables, constants or members of an Enum with the names of functions, as in VB6. The program's is the nearest. The function is
meant where only it can be (`Left(s, 2)` beside a Long `Left`) and with its module's name: `Strings.Left(s, 2)`, `VBA.Left(s, 2)`.

    ubec AddedNames.bas AddedNames.com            (on Linux: -target linux, AddedNames)
    ubec FunctionNames.bas FunctionNames.com

- `AddedNames`: functions that UBE added (`AscA`, `CLngLng`, `LastError`, `AtomicAdd` ...). Expected on both systems: `AddedNames.expected`.
- `FunctionNames`: VB6's own (`Left`, `Mid` beside the Mid statement, `Format`, `Time`, `Error`, `IIf` ...). Expected on both: `23 good, 0 wrong`.

The 32 names that VB6 refuses stay refused: `tests/step7/NameErr.bas`. Names of the program's own procedures: `tests/step7/ownnames`.

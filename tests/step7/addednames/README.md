# Variables with the names of functions that UBE added

`AscA`, `ChrA`, `CLng128`, `CLngLng`, `CLngPtr`, `LastError`, `AtomicAdd`, `AtomicExchange` and `AtomicCompareExchange` are not VB6's, so a program for
VB6 may have variables, constants or members of an Enum of those names. The program's is the nearest. The function is meant where only it can be
(`AscA("A")` beside a Long `AscA`, `AtomicAdd n, 3`) and with its module's name: `Information.LastError()`, `VBA.AscA("C")`.

    ube AddedNames.bas AddedNames.com            (on Linux: -target linux, AddedNames)

Expected on both systems: `AddedNames.expected`. The names of VB6's own functions stay refused: `tests/step7/NameErr.bas`.

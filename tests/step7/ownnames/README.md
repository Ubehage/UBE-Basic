# Variables with the names of the program's own procedures

A variable, constant or parameter may have the name of any procedure of the program, as in VB6. The nearest definition is meant: the local, then what
the module itself has, then what other modules have. The program's variables and functions also
come before std-lib's modules (`Feeds.Total` with a variable Feeds). Where only the procedure can be meant (`F(2)`, `S 5`, `Call S(1)`, `AddressOf F` beside a Long of
that name) it is the procedure; VB6 refuses those. In a Function or Property Get its own name is its result, so no local may have it.

    ube OwnNames.ube OwnNames.com            (on Linux: -target linux, OwnNames)

Expected on both systems: `30 good, 0 wrong`. What stays refused: `tests/step7/NameErr.bas`; the same names in the debugger:
`tests/step10/debugger/params.txt`; in the IDE (Shift+F2): `tests/step11/ide/Definitions.ube`.

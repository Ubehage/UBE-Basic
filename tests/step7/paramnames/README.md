# Parameters with the name of a function

`ParamNames` uses parameters that have the name of a function of VB6, of the library, of the program or of a class: in Subs, Functions,
Properties, events and Declares, ByRef and ByVal, and as named arguments. Where only the function can be meant it is the function
(`Left(a, 3)` with `Left As Single`), else the nearest definition, the parameter.

    ube ParamNames.ube ParamNames.com            (on Linux: -target linux, ParamNames)

Expected on both systems: `22 good, 0 wrong`. The same rule in the Immediate window: `tests/step10/debugger/params.txt`. What variables,
constants and Enum members may still not be called: `tests/step7/NameErr.bas`.

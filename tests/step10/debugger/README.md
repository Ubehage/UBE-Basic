# Tests of the debugger

`debugger/DebugScript.ube` is a console program that drives the debugger's engine (`debugger/Debugger.cls`) from a script. Each `.txt`
here is a script, the `.out` beside it is what must be printed. The programs are built with `-debug`, the driver is not:

    ubec debugger/DebugScript.ube DebugScript.com
    ubec tests/step10/debugger/Steps.ube Steps.com -debug
    DebugScript.com steps.txt prog=Steps.com

`$prog` in a script is the value given on the command line. The output is the same on Windows and Linux.

| Script | Program | What it checks |
|---|---|---|
| `steps.txt` | Steps | breakpoints, step into, over and out, run to cursor, the call stack, the variables of each procedure on it |
| `immediate.txt` | Steps | expressions, assignments and calls of the Immediate window, a breakpoint inside a called procedure |
| `errors.txt` | Errors | break on an error, correct and go on, Set Next Statement, Stop, Debug.Assert |
| `traps.txt` | Errors | Break on All Errors, Break in Class Module, Break on Unhandled Errors |
| `watches.txt` | Steps | watch expressions, break when true, break when changed |
| `threads.txt` | Threads | several threads: a step stays on its thread, the others wait, Break in a loop |
| `parts.txt` | Parts, `part/DebugPart` | a DLL made with `-debug`: one call stack over both, steps into and out of it, events; a form with a Timer |
| `idle.txt` | Idle | Break while the program waits for an event |
| `names.txt` | Names | several statements on one line, `New`, `TypeOf`, `As New` variables, `.Name` and `!Name` in With blocks, Declares |
| `params.txt` | Params | parameters that have the name of a function: which of the two is meant |
| `copies.txt` | Copies | changed copies of library procedures (`LibraryCopy=`): steps into them at their own lines, and the functions and members of the Immediate window |
| `globals.txt` | Globals, `box/DebugBox` | `Load`, `Unload`, `Forms`, `App`, `Screen`, `Clipboard`, a new element of a control array; steps into a control made with `-debug` |
| `far.txt` | FarUse, `far/DebugFar` | an ActiveX EXE that the program starts: steps into it and back, a breakpoint in it (Windows only) |

When `DebugScript` is ended by force, at a break or not, the program that it started must end too.

The parts are built first, with `-debug`, and lie beside the program when it runs: `part/DebugPart.ube` to `part/DebugPart.dll` (on Linux
`part/DebugPart.so`), `box/DebugBox.vbp` to `DebugBox.ocx` in this folder (`DebugBox.so`), `far/DebugFar.vbp` to `far/DebugFar.exe`.

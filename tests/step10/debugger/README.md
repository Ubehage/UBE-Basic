# Tests of the debugger

`debugger/DebugScript.ube` is a console program that drives the debugger's engine (`debugger/Debugger.cls`) from a script. Each `.txt`
here is a script, the `.out` beside it is what must be printed. The programs are built with `-debug`, the driver is not:

    ube debugger/DebugScript.ube DebugScript.com
    ube tests/step10/debugger/Steps.ube Steps.com -debug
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

`part/DebugPart.ube` is built first (`-debug`, to `part/DebugPart.dll`, on Linux `part/DebugPart.so`), and the DLL lies beside the program when it runs.

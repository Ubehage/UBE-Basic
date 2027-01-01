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
| `held.txt` | Held | while one thread is stopped (a breakpoint, a Stop, an error, a stop inside a procedure called from the Immediate window) no other one runs on |
| `heldform.txt` | HeldForm, `FBusy.frm` | the Immediate window works with a form of another thread that is held (it shows a window) |
| `heldcall.txt` | HeldCall, `FHeldCall.frm` | one thread is stopped, a second waits for the form, whose thread computes and is held: that does only what the Immediate window asks for; then a stop inside the event of the waiting call |
| `heldend.txt` | HeldCall | End from each of these: a call waits, the Immediate window has used the form, inside the event of a call, an event held up in the Immediate window |
| `heldlong.txt` | HeldCall | after a stop of 25 seconds with a waiting call that call is done, and the thread of the form gets its messages. The fault it is for (each round of the wait posted a message, until the queue was full) shows with `sleep 240000` |
| `heldlock.txt` | HeldLock | what the Immediate window calls is in a loop, or wants a lock that a held thread has: the program counts as running after a moment, Break stops it, End ends it |
| `asked.txt` | Asked, `Sleeper.cls` | a tip runs no code; values that are in a loop, that wait for a lock or in the system are broken off after their time, and the program stands where it stood |
| `calls.txt` | Calls | what the Immediate window, a value or a watch calls stops, fails, has no end, is left by a step out, or ends the program: the next call runs through, and End ends it from anywhere |
| `turns.txt` | Turns, `FTurns.frm` | the event of a control changes the control again, without end: "Out of stack space" stops at the statement that raised the event (it shows no window) |
| `carried.txt` | Carried | a thread uses the form of Main's thread: the event that it causes stands above it on the call stack; steps, questions and a breakpoint in it, also from the Immediate window |
| `apart.txt` | Apart, `part/DebugApart` | a DLL in a program with two threads: each has its own module variables, seen and set as the stopped thread has them |
| `parts.txt` | Parts, `part/DebugPart` | a DLL made with `-debug`: one call stack over both, steps into and out of it, events; a form with a Timer |
| `idle.txt` | Idle | Break while the program waits for an event |
| `names.txt` | Names | several statements on one line, `New`, `TypeOf`, `As New` variables, `.Name` and `!Name` in With blocks, Declares |
| `params.txt` | Params | parameters that have the name of a function: which of the two is meant |
| `deep.txt` | Deep | a call stack of 5,000 calls: which are shown, which are left out, the locals of each of them, steps out of the newest and breakpoints in the oldest |
| `copies.txt` | Copies | changed copies of library procedures (`LibraryCopy=`): steps into them at their own lines, and the functions and members of the Immediate window |
| `globals.txt` | Globals, `box/DebugBox` | `Load`, `Unload`, `Forms`, `App`, `Screen`, `Clipboard`, a new element of a control array; steps into a control made with `-debug` |
| `far.txt` | FarUse, `far/DebugFar` | an ActiveX EXE that the program starts: steps into it and back, a breakpoint in it (Windows only) |

`changes.txt` (program Changes) changes code while the program is stopped. It needs the compiler and LLVM on the system it runs on, and is run in a folder of
its own with copies of `Changes.ube`, `Changes.bas` and `ChangeMe.cls` (`std-lib` is the full path of the library, `folder` that of the copies):

    ubec folder/Changes.ube Changes.com -library std-lib -edit e
    DebugScript.com changes.txt prog=Changes.com make=ubec lib=std-lib

The changed lines are in the script: calls from the program, from the C library by the procedure's address and by name reach the new code, variables keep their
values, and what cannot be taken over is refused with its reason. `added.txt`, run in the same way, adds lines, procedures, variables, constants, a Type, a
Declare, and uses functions of the library that the program did not have; breakpoints, watches and the Immediate window work in all of them.

`running.txt` (program Running, with `Counted.cls`) changes procedures while they run: variables, the current line, For, For Each, With, handlers, GoSub, recursion,
callers, an error in the new version; objects are counted, so none is lost or released twice. `running-lanes.txt` (Lanes, with `Worker.cls`) changes a procedure that
four threads are in the middle of. `running-twofold.txt` (Twofold) does it in a program whose code the compiler makes twice, because it needs COM; the only line that needs it goes and
comes back. `needs.txt` (Needs, Windows only) makes changes that need what the running program was made without.

`blocks.txt` (Blocks) changes the PerThread variables of a program with two threads: a new one, another type and other bounds are refused; one that is gone leaves the others where they are.

`deep-change.txt` (Deep) changes procedures that are only at the bottom of a call stack of 5,000 calls.

`objects.txt` (program Objects, with `Vessel.cls`, `Bell.cls`, `Coin.cls`) changes classes while objects of them exist: variables of every kind come and go,
Static ones, `Class_Initialize` and `Class_Terminate`, handlers, Public members called directly and by name; coins are counted, so nothing is lost. `objects-crowd.txt` (Crowd, `Target.cls`):
eight threads use a new variable of the same objects. `objects-form.txt` (Forms, `FShape.frm`) does it with a form that is shown. All are run like `changes.txt`; `DebugScript` writes the file for `-moved` from the script's `change`, `insert` and `remove` lines.

`halves.txt` (Halves, with `part/DebugPart.ube`) changes a program and its DLL, also from inside each other. Both are made with `-edit`, the DLL first, in the folder of the copies:

    ubec folder/part/DebugPart.ube part/DebugPart.dll -library std-lib -edit ep
    ubec folder/Halves.ube Halves.com -library std-lib -edit e

(and the DLL is copied beside the program; on Linux it is `part/DebugPart.so`). `apartedit.txt` does the same with Apart and `part/DebugApart.ube`, while two threads use the DLL.

When `DebugScript` is ended by force, at a break or not, the program that it started must end too.

The parts are built first, with `-debug`, and lie beside the program when it runs: `part/DebugPart.ube` to `part/DebugPart.dll` (on Linux
`part/DebugPart.so`), `box/DebugBox.vbp` to `DebugBox.ocx` in this folder (`DebugBox.so`), `far/DebugFar.vbp` to `far/DebugFar.exe`.

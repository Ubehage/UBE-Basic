# Forms on several threads

Every thread has the forms that it loads: their events come to it, and every other thread can use them (`compiler/DESIGN.md` "Forms and threads").

    ubec FormThreads.vbp FormThreads.exe

Run it on a test machine with at least three processors. It takes about ten seconds, needs no hand, and writes `FormThreads.txt`: a line per part, then
`good 96, wrong 0`. A wrong check says what it got. Build it with `-debug` too, and run it several times: what goes wrong between threads does not do so each time.

| Part | What it checks |
|---|---|
| 1 | a form of Main used by another thread: controls, lists, menus, fonts, control arrays, drawing, late binding, errors, `Screen`; on which thread events and own procedures run |
| 2 | six threads that make, use and close ten forms each |
| 3 | a form lives on the thread that loads it: a worker's form while Main computes or waits, and with `DoEvents` in Main |
| 4 | locks and a Mutex held by who uses a form, modal forms of threads, a wait with a limit, drawing during a wait, no timer in it, six threads at one TextBox |
| 5 | a form that a thread opens after Main has ended |

- `FormThreads repeat`: everything that could wait in a circle, 200 times; it must end by itself with `rounds done, wrong 0`.
- `FormThreads hold` with `Cover` (`Cover.vbp`) beside it: Main waits six seconds, a window of another program goes over the form, and a thread minimizes, restores and widens
  it. Look at it: the red and blue diagonals stay whole, in the wider form too.

## An error that ends a thread with a form

    ubec Failed.vbp Failed.exe

`Failed CASE`, a console program. `WRONG` in what it writes, or exit code 9, is a fault.

| Case | What happens | Exit code |
|---|---|---|
| `statement`, `main` | `CallNew` as a statement: the message comes at once, though the form is open; with a form of Main too | 1 |
| `letgo`, `race` | the Thread object goes while the form is open, or at the moment of the error: the message comes then | 1 |
| `held` | somebody has the Thread object: no message; `Wait` raises error 1234 once the form is closed | 0 |

## Breaking it

    ubec Breaks.vbp Breaks.exe

`Breaks` writes `Breaks.txt`, ending with `good 31, wrong 0`: `Err`, `Erl`, `Resume` and `On Error` after an error of a carried call; ByRef arguments, arrays, types, optional and named
arguments; `For Each` over `Controls` and `Forms` while others load and unload; 20 threads at one form; a control of a UserControl; what a carried call costs. A form may be closed by another thread between two statements:
error 364 is right there.

`Breaks NAME` ends in the middle of something. Give each run a time limit; the exit code must be:

| Name | What happens | Exit code |
|---|---|---|
| `end`, `endloop`, `event` | `End` on a worker, while calls are carried, in an event that a worker caused | 0 |
| `mainends`, `own`, `close`, `modalend` | Main ends first; a worker has the form itself; the form is closed under the worker; the form of a worker's `Show vbModal` ends | 0 |
| `unload` | the event of a carried call unloads the form | 0 |
| `error`, `alone` | an error that nobody handles, in an event of a carried call and of Main's own: the same message | 1 |

## Locks, and forms of other threads

    ubec holds/Holds.vbp Holds.exe

`Holds CASE [ROUNDS]` appends to `Holds.txt` and ends with `good N, wrong 0`; `HANGS` and exit code 3 after a minute. The case names what happens; the comment above its procedure in `MHolds.bas` says what must not go wrong.

| Case | Rounds | What it checks |
|---|---|---|
| `twoin`, `middle`, `between`, `box`, `mutex` | 20, 200, 50, -, 20 | while a thread waits with a lock, nobody gets the lock but what it waits for: a stranger's call to its form, two threads with the same lock, a thread in the middle that works for the holder, `MsgBox` in the lock, a `Mutex` that one event takes and another gives back |
| `circle`, `circle3`, `circles`, `waitcircle`, `dialogcircle` | 200, 200, 200, 50, 20 | threads with a lock each that use each other's forms at the same moment: two, three, two pairs at once, over `Wait`, over `Show vbModal`. They go on |
| `waiter`, `progress`, `events` | 50, 5, 20 | `Wait`, a modal form and `DoEvents` in a lock let in what they are for |
| `activate`, `enter`, `focus`, `timer` | 4 | `Show vbModal` of another thread's form goes on when the event that closed it is over, whatever event it was; the lock of the caller is lent to it |
| `print`, `printend` | - | the event of such a form prints in the document of the caller; Main ends in the middle of a document (a printer is needed) |
| `paint`, `order` | 3, 30 | `Paint` comes after the lock; calls that were held back come in each thread's own order |
| `gone` | 40 | eight threads with a form each end at the same moment |
| `busy` | - | the thread of a form computes for 14 seconds, and then does what another one asked for after one second |

    ubec over/Over.vbp Over.exe

`Over CASE`: the system ends the program (SIGTERM, or as Windows at the end of a session) while four threads have a form each and one of them is in something: `none`, `box`, `input`, `main`, `boxes`, `slow`, `unloadbox`, `modal`, `menu`,
`drag`, `lock`, `call`, on Windows also `dialog`, `close` and `kill` (every window gets WM_CLOSE, from another program and from `taskkill /PID`) and `refuse` (`taskkill` too, and form 3 says no the first time: all goes on as before), and `print` with a printer. `Over.txt` must have the end of `Form_Unload` of all four forms and `good 6, wrong 0` as its last line.

    ubec over/Alone.vbp Alone.exe

Windows: one thread and one form, which `taskkill /PID` asks to end. The form says no once, and its timer goes on; then yes. `Alone.txt` ends with `unloaded, good 3, wrong 0`.

    ubec clips/Clips.vbp Clips.exe

Eight threads use the `Clipboard` at once. `Clips.txt` ends with `good 1600, wrong 0`. Run it on a test machine: it writes to the clipboard.

    ubec clips/Shares.vbp Shares.exe

The same with pictures, fonts, the lists of `Screen` and `Printers` and the log of `App`. `Shares.txt` ends with `good 960, wrong 0`.

`tests/waits.sh` and `tests/waytest.sh` look at the library itself: where it waits, and where it starts code of the program.

## A control whose form closes

    ubec Inner.vbp Inner.exe

Five threads use a UserControl in five ways while Main closes its form again and again. A use gives a value, or error 364 when the form was closed in between, and never something else; no
UserControl is used after its Terminate, and all of them end. `Inner.txt` must say `wrong 0`. To see the fault that it is for, put a pause between reading the address of the UserControl and
counting it (`Runtime.ObjInsideCounted`): with the lock there nothing changes.

## Objects of other components

    ubec many/UbeMany.vbp UbeMany.ocx
    ubec Abroad.vbp Abroad.exe

Windows only. `UbeMany.ocx` must lie in this folder and beside the program. A worker gives a control its own objects, and takes the control's: eight arguments, in Variants, in arrays, by
reference, as results, with a class; every object must run on the thread that it belongs to. And it holds a lock while an object of the form's
thread raises an event that wants the lock: the call comes in on behalf of the worker, so the lock is lent to it. With `main` Main has the form, else a worker has it.
`Abroad.txt` must say `good 11, wrong 0`. Then `regsvr32 /s /n /i:user UbeMany.ocx`, and `Abroad registered` and `Abroad main registered` must say `good 13, wrong 0`. Give each run a time limit.

## MDI

    ubec Lanes.vbp Lanes.exe

A worker shows an MDI form; six threads make a child each and draw in it, while the worker opens and closes five more. `Lanes.txt` must say `good 17, wrong 0`. `Lanes main`: Main loads the frame and is in
`DoEvents`; else the worker has it. The children always belong to the thread of their frame. With `stay` the window stays eight seconds: six children in two columns, each with a fan of its own color and `N at 40`.

## Threads that call without a pause

    ubec Fair.vbp Fair.exe

Four threads read a property of a form without a pause, two seconds for each part: Main in `DoEvents`, Main in `Wait(1)`, and a modal form with a timer that draws. Then 300 forms, each opened and
closed by a thread of its own while Main is in `DoEvents`. `Fair.txt` must say `wrong 0`; a watch ends the program when it hangs.

## Each thread its own forms

    ubec Homes.vbp Homes.exe

A project with `ThreadPerObject` (run it on Windows; on Linux it proves little): each thread has its own module variables, so also its own `FHomes`. Six threads with a form each, with and without one of Main; modal forms on two threads; sixty threads one
after the other, which must leave no handle of GDI; workers that use Main's form; two threads that use each other's at the same moment; and a form whose thread has ended (error 364). On Linux it is an
ordinary program (the compiler says so). `Homes.txt` must say `wrong 0` in every line.

## The same in an ActiveX EXE

    ubec FormThreadsExe.vbp FormThreadsExe.exe
    ubec RestExe.vbp RestExe.exe

Windows only: `FormThreads` and `Rest` with a class that other programs can use, so the program ends in the loop of a server. They write the same files with the same results.

## When Main has no window any more

    ubec Rest.vbp Rest.exe

Main uses `Screen`, `Forms`, `Printer`, `Clipboard`, `App`, forms that it closes, a `Load` that fails, controls of a closed form, modal forms, and boxes and a menu during which a timer or a thread closes the
form. After each it computes without `DoEvents`, and a worker must show and close a form meanwhile. Then a worker reads and computes instead of Main, and seven threads do both at once. About 20 seconds;
nothing may touch the keyboard, as a thread closes the boxes with Esc. `Rest.txt` must have no `HANGS` and end with `wrong 0`. Build it with `-debug` too.

## The system ends the program

    ubec Ends.vbp Ends.exe

Main and two workers have a form each, and the system asks the program to end: SIGTERM on Linux, WM_QUERYENDSESSION and WM_ENDSESSION on Windows. Each form is asked on its own thread; `Ends.txt` has a line for each.

| Run | What must happen |
|---|---|
| `Ends` | all three forms are asked, then the program ends (on Linux by the signal) |
| `Ends stays` | one form refuses: the program goes on, and ends by itself a moment later |
| `Ends busy` (Linux) | one thread computes without `DoEvents`: the other two are asked, and after two seconds the program ends |

## Two threads show the same records

    ubec Shown.vbp Shown.exe

Windows only, needs ADO. The forms of two threads are bound to one recordset; a third thread moves and changes it, also while nobody uses the forms: then they must show the new record by themselves. Faults in this depend on the moment, so run it a hundred times. `Shown.txt` must say `wrong 0`; `Shown main`: Main has one of the forms.

## Waiting

`tests/waits.sh` looks through the library for calls that wait in the system. Each may stand only where `tests/waits.txt` says, as a thread that waits must serve the calls to its forms (`Carry.WaitWhile`).

## Programs made from the help only

`box/` has 23 programs (P01 to P23) whose author knew the help and not the library, seven very small ones (M1 to M7) and four about the rules of ownership (O1 to O4). See its `README.md`.

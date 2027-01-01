# Programs made from the help

The author of P01 to P23 and M1 to M7 had read the help on threads, and nothing of the library. O1 to O4 prove the rules about who owns a form. Each folder is a project; `Tk.bas` is the kit that all use: checks,
a log, a time limit, a real mouse and real keys. So run them on a test machine, leave its mouse and keyboard alone, and let no other window be in front.

    ubec P01/P01.ube P01.exe                                       (and so on; on Linux -target linux)
    powershell -ExecutionPolicy Bypass -File run.ps1 3 60 P01,P02      three runs of each, 60 seconds at most
    perl run.pl 3 60 0 P01 P02                                       the same on Linux

A last number for `run.ps1`, the third one for `run.pl`, starts `Load` with so many busy threads beside them. What goes wrong between threads does not do so each time: run them often, also with a load of 6.

A run is good when the log says `RESULT PASS` and the program has ended by itself with code 0. Exceptions are named below; the programs M only write down what they see, in lines with `::`.

| Program | What it does |
|---|---|
| P01 | two workers add 300 items each to a ListBox while the user clicks and types: nothing is lost, each worker's items are in order |
| P02 | Start and Cancel with the mouse; Alt+F4 while a worker runs |
| P03 | eight workers with a form of their own each, three rounds: each form's events come to the thread that loaded it |
| P04 | modal forms of two threads: each `Show vbModal` comes back when its own form is closed or hidden, in any order |
| P05 | the user closes a form that four workers use through its name: only error 364 may come, and the form is loaded again |
| P06 | three timers beside three computing threads; a worker stops and starts a timer. It counts ticks against `Timer`: when a virtual machine corrects its clock meanwhile, the counts are wrong, and a busy processor gives fewer |
| P07 | errors: on the worker, in `Wait`, in a form's own procedure, handled inside an event |
| P07b | an error that nobody handles, in an event that a worker caused: a message box, exit code 1, no `RESULT` |
| P08 | workers load and unload elements of one control array; errors 340 and 360 reach the worker |
| P09 | a worker changes menus while the user opens them and chooses |
| P10 | four workers open and close MDI children |
| P11 | workers set properties of a UserControl; its events come to the form's thread |
| P12 | four workers draw in a PictureBox each and, with a lock, on the form; pictures are saved and loaded |
| P13 | `Clipboard`, `Screen`, `App`, `Printer` from four threads |
| P14 | locks held while an event wants the same lock; the form's thread waits in every way for workers that use the form |
| P15 | 1500 short threads that use a form, and 900 without a Thread object; no handles are left |
| P16 | `DoEvents` in Main, in events and in workers while the user types |
| P17 | a worker unloads forms of others: UnloadMode, Cancel, a form whose event is running |
| P18 | what calls cost |
| P19 | objects of an ActiveX EXE with `ThreadPerObject` (`Srv`), used by four threads; forms on two of its threads. Windows; `Srv.exe` lies beside it |
| P20 | a worker has the first form while Main computes; after that Main loads it and has it |
| P21 | message and input boxes of four threads at once |
| P22 | a class raises an event on a worker: its handler in a form runs on the worker, as the class is no form |
| P23 | six threads do anything with four forms for 15 seconds while the user clicks. All 40 presses come, each of them is a Click, and a Click is missing only when another form became the active one after the press (the release may still come) (as in `M6`) |
| O1 | who loads a form has its events; its own procedures run where they are called; unloading by another thread; the next reader has it; a race of many to load it; two threads use each other's forms |
| O2 | modal forms in all orders, a lock that the waiting caller holds, two callers for forms of one thread |
| O3 | one thread, three modal forms that end in another order than they were shown: `Show` works afterwards, the first form is enabled |
| O4 | `RaiseEvent` in a UserControl and a form from a worker: handlers on the form's thread, ByRef back |
| M1 | a timer changes the open menu: the ticks go on (about 40). On Linux the open menu keeps its old text (`bug-reports.md`) |
| M3 | where `RaiseEvent` of a UserControl runs its handler: on the form's thread |
| M4 | `FOne.Hide` while the later modal form of another thread is open: Main is back at once |
| M5 | Alt+F and Enter while a worker changes the menu: five choices of `One` each time |
| M6 | 30 clicks while another form is shown, hidden and unloaded by a worker |
| M7 | objects of `Srv` in module variables, as arguments, and a Dictionary of Main on another thread; forms on two threads of the server without an error. Windows |

Linux, Cinnamon: a click that is aimed at a window before the window manager has put it into its frame goes to the title, and one that it holds may reach the window that is under the mouse by then. Windows of X without any form lose clicks in the same way (8 of 15 runs, 20 clicks of 30 ms each). `Tk.Click` waits for both.

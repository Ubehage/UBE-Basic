# Libraries where each thread has its own variables

An ActiveX DLL or control whose project file does not say `ThreadingModel=0` (`compiler/DESIGN.md` "Module variables of a thread's own"): each thread of the program that uses it has its own module variables and its
own forms, and `Sub Main` runs on each. Run everything on a test machine.

| Project | What |
|---|---|
| `UbeCells.vbp` | it starts threads itself (`Works`) |
| `UbeQuiet.vbp` | `ThreadingModel=1`, the same classes without threads of its own |
| `UbeShare.vbp` | the same with `ThreadingModel=0`: all threads share one copy |
| `UbeDials.vbp` | a control (`.ocx`) |

    ubec UbeCells.vbp UbeCells.dll        (.so with -target linux; also UbeQuiet, UbeShare)
    ubec Host.bas Host.exe
    csc -platform:x64 Load.cs
    ubec UbeDials.vbp UbeDials.ocx        (in this folder, then:)
    ubec Twin.vbp Twin.exe

| Program | What it checks | Expected |
|---|---|---|
| `Host` | a program built with UBE-Basic with threads: own copies, Main and a form on each, what a thread's end frees, an object of another thread, a thread of the library, 2 times 200 threads without lost handles | `45 good, 0 wrong` in `Host.txt`, both systems |
| `Load.exe` | another maker's program without the registry: threads with an apartment and without, a thread that leaves COM and comes back, ten times loaded and unloaded | `0 wrong`, exit code 0 |
| `Load.exe registered` | through COM, after `regsvr32 /s /n /i:user` for UbeCells and UbeQuiet: also threads that get an object of COM's own thread | `70 good, 0 wrong` |
| `Twin.exe` | forms on six threads at once with two dials each, then 120 threads; look at the six windows | `0 wrong` in both lines of `Twin.txt` |

`Thread.Wait` returns when the result is there; the thread leaves the library just after that, so the tests wait for its word. The debugger's part is `tests/step10/debugger/apart.txt` and `apartedit.txt`.

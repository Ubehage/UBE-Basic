# One object of an ActiveX EXE for all threads

COM lets an object of another program be used only on the thread that got it (or, for threads without windows, by all of those). These programs use one
everywhere: through a variable that the threads share, as an argument of `CallNew`, in a Collection, early and late bound, with its events and errors. In this folder:

    ubec UbeShare.vbp UbeShare.exe       (the Reference= line wants it here)
    ubec Across.ube Across.exe
    ubec AcrossForms.ube AcrossForms.exe
    ubec UbeHear.vbp UbeHear.exe
    ubec Hear.ube Hear.exe

Run them on a test machine with `UbeShare.exe` and `UbeHear.exe` beside them; nothing is registered. Each writes a line per check, then how many were good and wrong (0 wrong).

| Program | What it does |
|---|---|
| `Across.exe` | no forms: an object that Main got on a second thread, one of a thread that has ended on Main and on a third, six threads at once, and the time of a call |
| `AcrossForms.exe` | the same with a form: objects of the form's thread, of a second form's thread and of one without a form. It closes by itself |
| `Hear.exe [ROUNDS]` | the object calls back while it is called: events in a form, a UserControl and classes, callbacks, a call into the object from the event, a modal form and a box in the event; on threads with a form and on Main, two threads at once; objects that a thread with a form stores in every kind of variable, used by Main while that thread computes and after its end. `HANGS` and exit code 3 when nothing goes on for 15 seconds. `Hear speed`: what a call costs; `Hear given`: only the stored objects |

No `UbeShare.exe` or `UbeHear.exe` may run afterwards.

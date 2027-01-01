# One object of an ActiveX EXE for all threads

COM lets an object of another program be used only on the thread that got it (or, for threads without windows, by all of those). These programs use one
everywhere: through a variable that the threads share, as an argument of `CallNew`, in a Collection, early and late bound, with its events and errors. In this folder:

    ubec UbeShare.vbp UbeShare.exe       (the Reference= line wants it here)
    ubec Across.ube Across.exe
    ubec AcrossForms.ube AcrossForms.exe

Run them on a test machine with `UbeShare.exe` beside them; nothing is registered. Each writes a line per check, then how many were good and wrong (0 wrong).

| Program | What it does |
|---|---|
| `Across.exe` | no forms: an object that Main got on a second thread, one of a thread that has ended on Main and on a third, six threads at once, and the time of a call |
| `AcrossForms.exe` | the same with a form: objects of the form's thread, of a second form's thread and of one without a form. It closes by itself |

No `UbeShare.exe` may run afterwards.

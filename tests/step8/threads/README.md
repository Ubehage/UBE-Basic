# An ActiveX EXE with objects on several threads

Three projects with the same classes: `UbeLanes.vbp` (ThreadPerObject=-1), `UbePool.vbp` (MaxNumberOfThreads=3) and `UbeOne.vbp` (one thread).
`Threads.ube` uses all three. In this folder:

    ubec UbeLanes.vbp UbeLanes.exe       (the Reference= lines want the three here)
    ubec UbePool.vbp UbePool.exe
    ubec UbeOne.vbp UbeOne.exe
    ubec Threads.ube Threads.exe

The three servers must also compile with `-debug` and give the same result: each thread has its own `Static n` (`Shared.Counted`).

Run `Threads.exe` on a test machine with at least three processors, with the three servers beside it; nothing is registered. It writes a line per check
and then how many were wrong (0). No server may run afterwards. `Threads.exe plates` does only the part with forms: a form on
each of several threads, 122 modal ones at once, the handles that they leave, and a server that lives while a form is open though nobody uses its objects any more.
`Threads.exe churn` gives the last object of a server back and wants a new one at once, 200 times for each kind, and lets six threads do that at the same time with
pauses between: no call may fail, and no server may stay behind (12 checks).

`plain/` has the same three kinds as the smallest servers there can be (one class, one variable of a module, nothing else): `TinyEach.vbp`, `TinyTwo.vbp`
and `TinyOne.vbp`, and the client `Plain.bas`. Built in that folder in this order and run beside each other: `6 good, 0 wrong`.

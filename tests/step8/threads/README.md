# An ActiveX EXE with objects on several threads

Three projects with the same classes: `UbeLanes.vbp` (ThreadPerObject=-1), `UbePool.vbp` (MaxNumberOfThreads=3) and `UbeOne.vbp` (one thread).
`Threads.ube` uses all three. In this folder:

    ubec UbeLanes.vbp UbeLanes.exe       (the Reference= lines want the three here)
    ubec UbePool.vbp UbePool.exe
    ubec UbeOne.vbp UbeOne.exe
    ubec Threads.ube Threads.exe

Run `Threads.exe` on a test machine with at least three processors, with the three servers beside it; nothing is registered. It writes a line per check
and then how many were wrong (0). No server may run afterwards.

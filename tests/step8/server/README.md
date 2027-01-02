# ActiveX EXE

`UbeFar.vbp` holds the classes of `../component` in a program of its own, and `Life.cls`, `Alone.cls` (SingleUse) and `Kept.bas` for how long
such a program lives. Everything that runs it belongs on a test machine: registering writes to the registry.

    ubec UbeFar.vbp UbeFar.exe       (the Reference= lines want it in this folder)
    ubec FarUse.ube FarUse.exe
    ubec Life.ube LifeUse.exe
    ubec First.ube FirstUse.exe
    ubec FarForms.ube FarForms.exe
    csc -platform:x64 -d:FAR -r:System.Windows.Forms.dll -out:UseFar.exe ../component/Use.cs

`UbeFar.exe` must lie beside the programs when they run. The first three do not need it registered.

| Program | What it does | Expected |
|---|---|---|
| `FarUse.exe` | the checks of `../component/ClientMain.bas`, across processes | 100 checks, 0 wrong |
| `LifeUse.exe` | when the server starts and ends, SingleUse, many objects | 19 checks, 0 wrong |
| `FirstUse.exe` | once `UbeFar.exe` is registered: six threads make their first object at the same moment, in forty runs of the program | 40 checks, 0 wrong |
| `FarForms.exe` | the server's forms and box beside the program's own form; look at the screen, and close the box | 7 checks, 0 wrong |
| `UbeFar.exe /regserverperuser` | registers it for the user (`/regserver`: for all, as administrator) | exit code 0 |
| `../component/Use.vbs UbeFar`, `Use.js UbeFar`, `Use.ps1 UbeFar` | scripts, once it is registered | 26, 8 and 10 checks, 0 wrong |
| `UseFar.exe` | .NET, once it is registered | 14 checks, 0 wrong |
| `UbeFar.exe /unregserverperuser` | takes it out of the registry | exit code 0, nothing left |

No `UbeFar.exe` may run afterwards. (When a client crashes, Windows lets go of its objects only after some minutes; then the server ends too.)

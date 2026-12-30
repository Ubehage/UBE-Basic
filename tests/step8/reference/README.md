# References to type libraries

| Project | Checks | Compared with |
|---|---|---|
| `Uses` | Scripting and VBScript RegExp: members, properties, constants, casts, New, For Each, errors | VB6 (`Uses.vbp`) |
| `Data` | ADO recordsets without a database | VB6 (`Data.vbp`) |
| `Events` | `WithEvents` on ADO objects: order, ByRef arguments, letting go | VB6 (`Events.vbp`) |
| `Server` | every kind of argument, events, `Implements`, callbacks, errors both ways | `Server.txt` |

Build with `ubec X.ube X.exe`. The VB6 programs write `X.txt`, the UBE ones write to the console.

`Uses` differs from VB6 on purpose in three places: numbers and dates as text, and the text of an error the object does not explain.

`Server` needs the .NET component in `UbeServer.cs`. Do this on a test machine, never on a PC in use, because it writes to the registry of the
user. `UbeServer.tlb` was made by it.

    csc -platform:x64 -target:library -out:UbeServer.dll UbeServer.cs
    csc -platform:x64 -out:Export.exe UbeServer.cs
    Export.exe C:\folder\where\it\will\be
    reg import register.reg
    Server.exe

`Server.txt` was written on a Danish Windows ("10,5" and one message come from .NET). `Server.exe 1` ends inside a handler; `Server.exe 2` ends
with "Run-time error 5000: from a handler".

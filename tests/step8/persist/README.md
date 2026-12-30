# Classes with Persistable = 1 in a PropertyBag

`PersistMain.bas` stores objects of `Person.cls`, `Source.cls` (also a data source) and `Empty_.cls` (none of the events) in a PropertyBag, takes them out
again, and does the same through `Contents`. The classes are the program's own (`Own.vbp`), of an ActiveX DLL (`UbeKept.vbp`) or of an ActiveX EXE
(`UbeKeep.vbp`). Run it on a test machine; the component lies beside the program and is not registered.

    ubec Own.vbp Own.exe
    ubec UbeKept.vbp UbeKept.dll       (the Reference= lines want it in this folder)
    ubec UseDll.ube UseDll.exe
    ubec UbeKeep.vbp UbeKeep.exe
    ubec UseFar.ube UseFar.exe

On Linux the first three, with `-target linux` (`UbeKept.so`).

| Program | Expected |
|---|---|
| `Own.exe` on both systems | 26 checks, 0 wrong |
| `UseFar.exe`; `UseDll` on Linux | 28 checks, 0 wrong |
| `UseDll.exe` on Windows, which also asks IPersistStreamInit::IsDirty | 32 checks, 0 wrong |

No `UbeKeep.exe` may run afterwards.

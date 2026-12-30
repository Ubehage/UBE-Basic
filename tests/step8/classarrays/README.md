# Arrays of a component's classes

`UbeRows.vbp` makes a DLL (`.so`), `UbeRowsFar.vbp` the same as an ActiveX EXE (Windows). `ClientMain.bas` passes arrays of their classes in every way:
results, ByRef and fixed arrays, two dimensions, properties, Types, events, a class of the client's own that implements one of theirs, late bound.

    ubec UbeRows.vbp UbeRows.dll    ubec Client.ube Client.exe
    ubec UbeRowsFar.vbp UbeRowsFar.exe    ubec FarClient.ube FarClient.exe

On Linux: `-target linux`, `UbeRows.so` and `Client`. Copy a client to a folder with its component and run it on a test machine.

Expected of both: `part 1 done` to `part 6 done`, then `19 checks, 0 wrong`. Run `FarClient.exe` ten times or more: what Windows' marshaller did wrong
with such arrays (see `WIRE_LIB` in `std-lib/win-lib/SysProxy.bas`) showed only now and then.

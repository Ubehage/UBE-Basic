# CompatibleEXE32

`v1` to `v4` are four generations of one component, each compatible with the one before (CompatibleMode 2): v2 and v3 have more members and events, in another
order, v4 changes one. `UbeKeep.vbp` makes the DLL (`.so`), `UbeKept.vbp` the ActiveX EXE (Windows). Make them in this order, each in its own folder:

    cd v1    ubec UbeKeep.vbp UbeKeep.dll    ubec UbeKept.vbp UbeKept.exe    (the same in v2, v3, v4)
    ubec Client.ube Client.exe
    ubec FarClient.ube FarClient.exe

On Linux: `-target linux`, `UbeKeep.so` and `Client`. Copy a client, which knows v1 alone, to a folder with each generation in turn and run it there.

| Component beside the client | Expected |
|---|---|
| v1, v2, v3 | `Item v1` (v2, v3), then 13 checks, 0 wrong |
| v4 | `New Item: error 430`, `New Crate: error 430`; the class Plain still works |

Making v4 gives two warnings: Item, because Twice has other parameters, and Crate, because it hands over objects of Item.

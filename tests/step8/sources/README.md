# Data sources and data consumers that other programs use

`UbeGive` is a library with a data source class (`Store.cls`), a control that is a data source (`Tap.ctl`) and a class whose properties can show fields
(`Card.cls`). `Take` binds text boxes to them, gives the source to ADO, and shows records in classes through a BindingCollection. `Far` does it with
a source in another process. The windows must be in sight. Each program writes what it found to a text file with its name.

    ubec UbeGive.vbp UbeGive.ocx       (Take.vbp wants it in this folder, and beside the program)
    ubec Take.vbp Take.exe
    ubec UbeAway.vbp UbeAway.exe       (Far.ube wants it in this folder, and beside the program)
    ubec Far.ube Far.exe
    ubec raw/Raw.ube Raw.exe
    ubec bind/Bind.vbp Bind.exe
    ubec plain/Plain.ube Plain.exe
    ubec plain/Boxes.ube Boxes.exe
    ubec plain/Twice.ube Twice.exe

On Linux the first two and those of `plain`, with `-target linux` (`UbeGive.so`).

| Program | Expected |
|---|---|
| `Take` on Windows | 33 good, 0 wrong |
| `Take` on Linux, which has no ADO | 27 good, 0 wrong |
| `Far` | 4 good, 0 wrong; no `UbeAway.exe` runs afterwards |
| `Raw`, Windows only | calls the interfaces DataSource and IPropertyNotifySink of its own classes and writes what they answer |
| `Bind`, Windows only | a BindingCollection with an ADO Recordset; writes what the properties get and what the record holds |
| `Plain`, `Boxes` | 7 and 10 good, 0 wrong: programs that have nothing else of COM (`Boxes` has a form with a text box, that stays hidden) |
| `Twice` | 11 good, 0 wrong: statements that the compiler completes, in a program whose code is made twice (its form is not shown) |
| `Keys`, `Bound`, `Added`, `Unknown` | 4, 4, 6 and 6 good, 0 wrong: the same with the Licenses collection, a form whose text box shows records, and Controls.Add of a control of another library, which asks for things of the form; in `Unknown` its name is put together at run time |

`Raw` and `Bind` are programs that were also run with VB6 (its BindingCollection is in MSBIND.DLL, 32-bit); their texts were compared line by line.
The differences are those that `compiler/DESIGN.md` names under "Data binding".

# The Data control and data binding

`DataTest` makes a small database (`people.mdb`) itself, goes through it with a Data control and looks at what the controls show. `Binds` binds
controls to the program's own classes and UserControls, without a database. The windows must be in sight: leave the test machine alone.

    ubec DataTest.vbp DataTest.exe
    ubec Binds.vbp Binds.exe
    ubec UbeMeters.vbp UbeMeters.ocx
    ubec FarBinds.vbp FarBinds.exe
    ubec standin/DaoFake.vbp DaoFake.dll
    ubec standin/Early.vbp Early.exe

On Linux: `-target linux`, with `UbeMeters.so`. The control library lies beside `FarBinds.vbp` and beside the program. Each program writes what it found
to a text file with its name.

| Program | What it does | Expected |
|---|---|---|
| `DataTest` | opening, moving by code and by the buttons, adding, changing and deleting records, Validate, Reposition and Error in order, BOFAction and EOFAction, two Data controls on one recordset, pictures in a field, DataFormat with money, dates, numbers and yes/no, closing | Windows with a database engine: 85 good, 0 wrong. Without one, and on Linux: 16 good, 0 wrong (every open gives error 429) |
| `DataTest stay` | the same, and the form stays open to look at | the four buttons, on aligned and very small Data controls too |
| `Binds` | DataSource classes and UserControls, DataMember, a bound class, DataBindings of a UserControl, control arrays | 44 good, 0 wrong on Windows (with ADO), 31 good on Linux |
| `FarBinds` | a bindable property of an ActiveX control | 6 good, 0 wrong, on both systems |
| `Early` | Windows only: `Data1.Recordset` in a variable `As DAO.Recordset`: every member reaches the recordset. `DaoFake.dll` stands in for DAO: `regsvr32 /n /i:user DaoFake.dll` first, and `/u` afterwards | 39 good, 0 wrong |

## A database engine

A database engine is optional: only the Data control asks for one, to open databases of Access. All else, also binding to classes, controls and ADO
recordsets, works without. An engine of UBE's own is a plan for later.

The Data control asks for `DAO.DBEngine.120`, which Microsoft's Access Database Engine brings (64-bit). Tested with version 2016 (16.0.5044.1000).
Its quiet install stopped at a message about VCRUNTIME140.dll from its helper `installucrt.exe`; after OK it finished, and the engine works.

- `engine-hide.bat` hides the engine from this user, to test without one; `engine-show.bat` takes that away again.
- Without the engine, `dao-on.bat` lets the test use the 32-bit engine that is part of Windows (DAO 3.6 with Jet 4): it registers that for this
  user under the other name, in a process of its own. `dao-off.bat` takes it away again.

`Early.vbp` and `DaoFake.vbp` are compiled with the type library of DAO 3.6 (`dao360.dll`), also a part of Windows.

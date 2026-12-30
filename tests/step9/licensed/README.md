# Controls that need a license

`UbeLic.vbp` has RequireLicenseKey. The first build writes the key into `UbeLic.vbl` beside the library; that file is not kept in the repository.

    ubec UbeLic.vbp UbeLic.ocx
    ubec Lic.vbp Lic.exe
    ubec Late.vbp Late.exe

On Linux: `-target linux`, `UbeLic.so`. Run them in another folder, with the library and without the `.vbl`.

| Run | Expected |
|---|---|
| `Lic` | the key is in the program: `the form: stamp`, `Controls.Add: stamp`, `Licenses.Add: 733` |
| `Lic`, compiled where there is no `.vbl` | the compiler warns that there is no license; error 747 when it runs, but not with the `.vbl` beside the library |
| `Late UbeLic.Stamp` | CreateObject 429, Controls.Add 747, Licenses.Add 734; the class without a license is taken with any key; No.Such 711; `(0)` is the first element, `(Count)` error 9 |
| `Late UbeLic.Stamp key` | with a wrong key 747, with the right one `made`, also in capitals; 732 for the second Add |
| `Late UbeLic.Stamp` with `UbeLic.vbl` beside the library, or (Windows) the key in the registry | all is made; Licenses.Add gives the key's 32 letters |

VB6 gives the same numbers; it was measured with a program of VB6 and a control of .NET that has a license (LicenseProvider).

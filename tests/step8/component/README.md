# ActiveX DLL, and the same as a .so

`UbeParts.vbp` is a component; the others use it. Everything that runs it belongs on a test machine: registering writes to the registry.

    ubec UbeParts.vbp UbeParts.dll       (the Reference= line of Client.ube wants it in this folder)
    ubec Client.ube Client.exe
    csc -platform:x64 -r:System.Windows.Forms.dll -out:Use.exe Use.cs
    csc -platform:x64 -out:Loader.exe Loader.cs

On Linux: the same two builds with `-target linux` (`UbeParts.so`), and `gcc -pthread -o Loader Loader.c`.

| Program | What it does | Expected |
|---|---|---|
| `Client.exe` | values, calls, errors, events, interfaces both ways, Collections, Types, forms; the DLL beside it, not registered | 100 checks, 0 wrong |
| `Use.vbs`, `Use.js`, `Use.ps1` | scripts, after `regsvr32 /n /i:user UbeParts.dll` | 27, 8 and 10 checks, 0 wrong |
| `Use.exe` | .NET: events, errors, another apartment, the type library's texts | 14 checks, 0 wrong |
| `Loader.exe 20` | loads and unloads the DLL 20 times, then eight threads at once; does not need it registered | 0 wrong, grows less than 100 KB |
| `Loader` (Linux) | a C program: the component on eight threads, ten times | 0 wrong, less than 1 MB more |
| `host/Host.ube` | forms and boxes of the program and of the component open together; it moves the real mouse, so look at the screen too | 18 checks, 0 wrong |

`more` holds a second component that uses this one (`UbeMore.vbp`), a program that uses both (`Both.ube`: 10 checks, 0 wrong) and a script
(`More.vbs`: `script Gauge Disc 12 12`). `UbeMore.dll` must lie in `more` when `Both.ube` is built.

Also seen: `regsvr32` and `regsvr32 /u` as administrator; nothing is left in the registry.

<p align="center">
  <img src="media/logo.png" alt="UBE: Ube's Basic Experiment. Visual Basic, but out of the Kindergarten." width="800">
</p>

<h1 align="center">UBE (work in progress)</h1>

> [!WARNING]
> **UBE is under development and is not a finished product.** Much of it works already, but expect bugs and missing
> parts, and things may still change from one version to the next. Keep a copy of your projects before you
> open them in UBE. [What works and what does not yet](#status)

**UBE** (Ube's Basic Experiment) is a 64-bit development suite for the language of Visual Basic 6. Its compiler,
**UBE-Basic**, turns VB6 code into small, fast, native programs for Windows and Linux. The compiler is written in its own
language and builds itself.

```vb
Option Explicit
Option Console

Function CountPrimes(ByVal First As Long, ByVal Last As Long) As Long
    Dim n As Long, d As Long, found As Long
    For n = First To Last
        For d = 2 To Sqr(n)
            If n Mod d = 0 Then Exit For
        Next
        If d > Sqr(n) And n > 1 Then found = found + 1
    Next
    CountPrimes = found
End Function

Sub Main()
    Dim a As Thread, b As Thread
    Set a = CallNew CountPrimes(1, 1000000)            ' runs on a thread of its own
    Set b = CallNew CountPrimes(1000001, 2000000)
    a.Wait
    b.Wait
    Console.Show
    Console.WriteLine a.Result + b.Result & " primes below two million"
End Sub
```

```
ubec Primes.bas Primes.exe
ubec Primes.bas Primes -target linux
```

The result is a single file of about 110 KB on Windows and 115 KB on Linux. There is nothing to install with it.

A project gets UBE's icon until it has one of its own. A single `.bas` file can name one with `#Set ICON="app.ico"`; a `.png`, `.bmp`, `.cur` or
`.icns` file works too.

`#Set` gives a single `.bas` file everything else that a project file can say, too:

```vb
#Set VERSION = "2.5.7"
#Set COMPANY = "Green Garden"
#Set COPYRIGHT = "(c) 2026 Green Garden"
#Set CONSOLE = Yes
#Set EXENAME = "Shop.exe"
```

## Vision

Visual Basic 6 made programming approachable: readable code, a form, a button, and a working program within minutes. But
it stayed 32-bit, on one thread, on Windows.

UBE-Basic asks how far that language can go when those limits are gone. It keeps what made VB6 pleasant to use, and adds
what a modern program needs.

## Goals

- **The entire language and its functionality,** forms and controls included. Code written for VB6 should compile.
- **Native 64-bit programs** for Windows and Linux, and later macOS, from the same source.
- **No runtime to distribute.** A program needs only the libraries of the operating system. It runs from any folder,
  without an installation.
- **Threads** as part of the language.
- **An IDE and a source-level debugger,** so that writing a program feels as it did in VB6.
- **Anyone can build it.** With VB6 and LLVM you can go from the source code to the finished compiler, without scripts.

UBE-Basic does not promise to behave exactly like VB6's runtime. The focus is on compatible syntax, computing power and
logical behavior. Where VB6 is inaccurate or inconsistent, UBE-Basic does what makes sense.

## Status

*January 2027.* The compiler and most of the library work, and the compiler builds itself on every release. UBE is still
under development: expect changes, and don't rely on it for important work yet.

| Part | Status |
|---|---|
| The language: types, arrays, classes, events, error handling, files, conditional compilation | Works |
| VB6's functions for text, numbers, dates, money, files and settings | Works |
| Threads (`CallNew`, `SyncLock`, `PerThread`); every thread can load and use forms and controls | Works |
| Inline assembly (`Asm`) | Works |
| Forms, menus, MDI, the standard controls, drawing, printing, clipboard, drag and drop | Works |
| UserControls inside a program | Works |
| COM on Windows: `CreateObject`, references to type libraries, events | Works |
| ActiveX DLLs, on Linux as `.so` libraries | Works |
| ActiveX EXEs (Windows) | Works |
| Making ActiveX controls (OCX) | Works |
| Using ActiveX controls on forms: 64-bit ones on Windows, UBE's own on both systems | Works |
| Property pages, with a dialog for running programs (`ShowPropertyPages`) | Works |
| User documents (ActiveX documents), each in a window of the program: `UserDocument1.Show` | Works |
| Data binding: `DataSource`, `DataField`, `DataFormat`, classes and controls as data sources | Works |
| The Data control, on Windows for databases of Access. Only it needs a database engine, [Microsoft's Access Database Engine](tests/step9/data/README.md) (64-bit), which is optional: without one, and on Linux, opening a database gives error 429 | Works |
| A database engine of UBE's own, for all systems | Planned |
| The OLE container (Windows) | Works |
| The source-level debugger (`debugger/`): breakpoints, stepping, call stack, variables, watches, expressions, threads, also in DLLs, controls and ActiveX EXEs | Works, in the IDE and driven by scripts |
| IDE (`ide/`): projects, code editor, form designer, checking while you write, running and debugging, on Windows and Linux | Works ([more](#the-ide)) |
| macOS | Not yet |

Some things only exist on one system. Linux has no COM, so a program there can use components made with UBE-Basic, but not
Windows' own.

## Using UBE-Basic

You need [LLVM](https://llvm.org) (clang and lld); UBE-Basic is developed with version 23. On Windows, install it in
`C:\Program Files\LLVM` or have its `bin` folder in `PATH`. On Linux, `clang` and `ld.lld` must be in `PATH`.

The latest compiler and IDE are in the `builds` folder, and work from there:

| File | For |
|---|---|
| `ubec.com` | Windows, in a terminal |
| `ubec.exe` | Windows, the same compiler without a console window, for programs that start it |
| `ubec` | Linux |
| `UBE-IDE.exe` | The IDE for Windows |
| `ube-ide` | The IDE for Linux |

```
ubec <project.ube | project.vbp | module.bas> [output] [options]
```

For example, `ubec Shop.ube Shop.exe -debug`. The options:

| Option | Meaning |
|---|---|
| `-target windows` or `-target linux` | The system to make the program for, whichever system you are on |
| `-d A=1:B=2` | Constants for conditional compilation |
| `-library folder` | Another standard library for this program: a copy of the `std-lib` folder with your changes. `Library=folder` in the project file does the same |
| `-set Name=Value` | A setting of the project for this build only, for example `-set VisualStyles=0`. Can be repeated |
| `-debug` | A debug build: `Debug.Print` and `Debug.Assert` take effect, and the debugger can follow the program |
| `-keep` | Keep the intermediate files |
| `-bare` | A program that runs without an operating system, such as a boot loader or a UEFI program ([more](#programs-without-an-operating-system)) |
| `-address number` | With `-bare`: the address in memory where the program will be loaded, for example `0x100000` |

UBE-Basic reads VB6's `.vbp` projects. Its own `.ube` projects have the same format. The compiler needs the `std-lib` folder beside
it or one folder up, so take that along if you move the compiler.

A program always starts in `Sub Main` or `Function Main() As Long`. To start with a form, let `Sub Main` show it.

The programs run on 64-bit Windows, and on 64-bit Linux (x86-64) with glibc 2.34 or newer. Linux programs with windows use X11,
fontconfig and FreeType.

The full documentation and language reference is in [`help`](help/index.html); open `index.html` in a browser.

## The IDE

UBE's own IDE follows VB6's layout, menus and keys, on Windows and on Linux, with a light and a dark theme.
You can write, run and debug programs in it, and draw their forms.

**What works**

- Projects and project groups, `.ube` and `.vbp`. A file that you did not change is saved byte for byte as it was.
- The code editor: colours, the list of members after a dot, the parameters of a call, bookmarks, find and replace, tabs, and two editors side by side.
- The code overview: the whole file in small beside the text, with marks for mistakes, breakpoints, bookmarks and the place where you are.
- Checking while you write. Mistakes are underlined and listed; VB6's message box at each mistake is an option.
- "Definition" (Shift+F2) for every name, also into the source of the standard library.
- The form designer: the toolbox with VB6's controls, drawing, moving and sizing on a grid, control arrays, the Format menu, and undo for every change.
  The form looks as it will when the program runs. MDI forms too.
- The same designer for UserControls, property pages and user documents.
- The menu editor, where a shortcut key can also be pressed. The menus open on the form as they do in the program.
- The Properties window, with lists, colors, fonts and pictures. Forms are saved as VB6 writes them, and VB6 opens them.
- Running with F5, and making a program for either system.
- Debugging: breakpoints, stepping, Set Next Statement, watches, the Locals, Immediate and Call Stack windows, and values at the mouse.
- Changing code while the program is stopped, and letting it go on with the changes. When a change needs a restart, the IDE says so and asks.
- Text that was not saved comes back after a crash.

**What is not there yet**

- Changing a form of the standard library from inside a project. (Its other procedures can be copied into the project and changed there.)

The IDE is in `builds`, for both systems. To make it yourself:

```
builds\ubec.com ide\IdeWindows.ube builds\UBE-IDE.exe
builds\ubec.com ide\IdeLinux.ube builds/ube-ide -target linux
```

Like the compiler, it needs LLVM and the `std-lib` folder beside it or one folder up. Its design is in [`ide/DESIGN.md`](ide/DESIGN.md).

## Programs without an operating system

The option `-bare`, or `Bare=Yes` in the project file, makes a program that needs no system: for boot loaders, small kernels and
firmware tools. `Main` is the first code in the file and nothing runs before it.

```vb
Public Sub Main()                                   ' ubec Hello.bas hello.bin -bare -address 0x100000
    Dim text As LongPtr, i As Long
    text = StrPtr("Hello from Main")
    Do While MemInteger(text + 2 * i) <> 0          ' to the memory of the PC's text screen
        MemInteger(&HB8000 + 2 * i) = &H1F00 + MemInteger(text + 2 * i)
        i = i + 1
    Loop
End Sub
```

- An output that ends in `.efi` is a 64-bit UEFI program, and `Main` can take UEFI's two arguments. Any other is a raw file: only code
  and data, to be loaded at `-address` (or `Address=` in the project; 1 MB when not given) and called in 64-bit mode.
- Numbers, control flow, procedures, Types, arrays with bounds, constants, `Asm`, pointers and memory at an address work. What needs memory
  management or a system (`String` and `Variant` variables, `ReDim`, classes, forms, `On Error`, most library functions) is a compile error
  at its line.
- An error while the program runs stops the processor with the error's number in `eax`, or ends the UEFI program with a status.

Working examples, with the 16-bit start for an old PC, are in [`tests/step12/bare`](tests/step12/bare).

## Building UBE

VB6 is needed only for the first step. Run the commands in the root folder of the project.

1. Open `bootstrap\UBE.vbp` in VB6 and make it. This gives `builds\ubec-seed.exe`, a first compiler.
2. The seed compiles UBE-Basic:

   ```
   builds\ubec-seed.exe bootstrap\UBE64.ube builds\ubec.com
   ```

3. From then on UBE-Basic compiles itself, for each form it comes in:

   ```
   builds\ubec.com bootstrap\UBE64NoConsole.ube builds\ubec.exe
   builds\ubec.com bootstrap\UBELinux.ube builds\ubec -target linux
   ```

| Folder | Contents |
|---|---|
| `bootstrap` | The projects that build the compiler |
| `compiler` | The compiler; `DESIGN.md` explains how it works |
| `debugger` | The debugger's engine, and a console program that drives it from a script |
| `ide` | The IDE, written in UBE-Basic; `DESIGN.md` explains it |
| `host` | The small parts of the compiler that differ between systems |
| `std-lib` | The standard library, written in UBE-Basic |
| `tests` | The tests |
| `help` | The documentation |

## Who makes it

UBE is a personal project by [Ubehage](https://github.com/Ubehage), who decides its direction and design. Most of the code, tests
and documentation is written by AI agents under that direction. Behavior is measured against the real VB6 and tested on both
systems.

If you like the project, you can [sponsor it](https://github.com/sponsors/Ubehage).

UBE is free software under the [MIT License](LICENSE).

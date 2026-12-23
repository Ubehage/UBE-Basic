<p align="center">
  <img src="media/logo.png" alt="UBE: Ube's Basic Experiment. Visual Basic, but out of the Kindergarten." width="900">
</p>

<h3 align="center">The language of Visual Basic 6, compiled to small, fast, native 64-bit programs.</h3>

<p align="center">No runtime DLL. No installer. Windows and Linux. Built with LLVM, and built by itself.</p>

---

```vb
Option Explicit
Option Console

Function Main() As Long
  Dim Answer As String

  Console.Show
  Console.WriteLine "Hello world!"
  Console.WriteText "Type a number: "
  Answer = Console.ReadLine()
  Console.WriteLine "You typed " & Answer & ". It is the exit code."
  Main = Val(Answer)
End Function
```

```
ube Hello.bas Hello.exe
```

That is a complete program. `Hello.exe` is a native 64-bit Windows program of about 45 KB, and it runs on its
own. A program starts in `Sub Main()` or in `Function Main() As Long`, whose value becomes the exit code.

## What UBE does today

- **It compiles itself.** UBE is written in the language it compiles. VB6 builds it once; from then on UBE
  rebuilds its own source into a 64-bit compiler, which rebuilds itself into exactly the same program.
- **Numbers of every kind:** whole numbers in 64 bits, decimals, `Currency` and dates, with VB6's math,
  conversion and date functions.
- **Text:** Strings and VB6's string functions, and `Format`.
- **Data:** arrays, fixed and resizable, your own `Type`s, and `Variant`s that hold any kind of value.
- **Classes and objects:** your own classes with properties and methods, and `As Object`. Memory is cleaned
  up for you, even when objects refer to each other.
- **Program flow:** `If`, `Select Case`, every kind of loop, and `On Error`.
- **Real programs:** several modules in one project, files, and calls into Windows DLLs.
- **A console** for text, input, keys and colors (QBasic's 16, or any RGB color).
- **Linux:** UBE runs on Linux and makes Linux programs, and UBE on Windows can make them too.
- **Inline assembly:** x86-64 instructions between `Asm` and `End Asm`, using the program's variables by name.

Over 3,000 test cases guard all of this, along with a test that feeds the compiler thousands of damaged
files. UBE never crashes on them.

## Roadmap

- [x] A compiler that builds itself
- [x] The core of VB6's language and library
- [x] Linux
- [ ] The rest of VB6's syntax, and UBE's additions: threads (`CallNew`, `SyncLock`), types that contain
      themselves and extensible native types
- [ ] An IDE, as simple to use as VB6's
- [ ] macOS

UBE is young. It is ready to try, but not yet ready to build your next project on.

## Using UBE

```
ube Program.bas Program.exe
ube Program.UBE Program.exe
```

A program of several modules is a project file, `.UBE`, in the form of VB6's `.vbp` (a `.vbp` works too).
Its `Module=<name>; <file>` lines name the modules. Add `-target linux` to make a program for Linux.

Conditional compilation works as in VB6 (`#If`, `#ElseIf`, `#Else`, `#End If`, `#Const`). Its constants come from
`#Const` in a module, `CondComp="A = 1 : B = 2"` in the project file, and `-d A=1:B=2` on the command line, which goes
over the project's. `UBE` is True, `Win64` and `Win32` tell a program for Windows, and `Linux` one for Linux, after
`-target`, so one module can serve both systems.

Every program is compiled together with UBE's standard library, the `std-lib` folder, and only what the
program uses ends up in it. `-whole-library` puts all of the library in, every procedure read and checked:
the tests use it to find a fault in a part no program calls yet. `-string-constant-limit <characters>` and
`-windows-strings-limit <bytes>` are for the tests too: they lower the most characters a String constant may have
(2147483642) and the most bytes of strings a Windows program may have (2 GB), so those refusals can be tested with
little memory. UBE looks for `std-lib` in its own folder
and one folder up. To use UBE somewhere else, copy `std-lib` next to it.

**Two forms on Windows.** UBE comes as `ube.com` and `ube.exe`, the same compiler from the same source.
`ube.com` is for a terminal: typing `ube` in cmd or PowerShell runs it (Windows tries `.com` before `.exe`), and
its messages appear there. `ube.exe` opens no window at all: it is for a program that starts the compiler, such
as an IDE, and reads its messages through pipes. Both give the same messages and exit codes. Typed
in cmd or PowerShell without capturing its output, `ube.exe` is not waited for and its messages are lost: use
`ube.com` there. Git Bash runs
`ube.exe` when you type `ube` (it adds only `.exe`); type `ube.com` there for the console form.

**Ready-built.** The `builds` folder holds the latest compiler, built from the source in the repository:
`ube.com` and `ube.exe` for Windows and `ube-linux` for Linux (rename it to `ube` there if you like). They
find `std-lib` one folder up, so they work right where they are. Building UBE yourself, below, needs only VB6
and LLVM.

## Building UBE

You need VB6 and [LLVM](https://llvm.org) (clang and lld, installed in `C:\Program Files\LLVM`).

1. **The seed.** Open `bootstrap\UBE.vbp` in VB6 and make it. That gives `bootstrap\ube.exe`, a 32-bit
   compiler built from UBE's source by VB6.
2. **UBE.** The seed compiles the same source again into the native 64-bit compiler, in its two forms:

   ```
   bootstrap\ube.exe bootstrap\UBE64.ube ube.com
   bootstrap\ube.exe bootstrap\UBE64NoConsole.ube ube.exe
   ```

These two are UBE, and the compiler to use. They are faster than the seed, which you only need again to
start over from VB6. To check the build, this does step 2 and two more rounds of UBE compiling itself, and confirms
that all three compilers are the same program, for both forms:

```
powershell -NoProfile -File tests\self-build.ps1 -Compiler bootstrap\ube.exe
```

**On Linux.** UBE on Windows makes the Linux compiler:

```
ube bootstrap\UBELinux.ube ube -target linux
```

Copy that `ube` and the repository to Linux, with `std-lib` beside it or one folder up. It needs LLVM's `clang`
and `ld.lld` in a folder PATH names (on Debian, Ubuntu or Mint: `sudo apt install clang lld` puts them in
`/usr/bin`). It and the programs it makes need glibc 2.34 or later (Debian 12, Ubuntu 22.04, RHEL 9, Mint 21 and
newer): they call `dlopen`, `dlsym` and the thread functions in `libc.so.6`, where glibc has them since 2.34. On Linux
the compiler keeps its memory within what the machine has free in memory and swap, so a program that needs more gets
a message instead of the system ending the compiler; LLVM's tools run without that bound. That bound does not hold in a
container with a memory limit of its own (the free memory it reads is the host's), nor under the kernel option
ignore_rlimit_data (which makes it a warning). There it builds itself the same way and makes Linux programs:

```
./ube bootstrap/UBELinux.ube ube2
./ube Program.bas Program
```

### What is where

| Folder | Contents |
|---|---|
| `bootstrap` | The projects: `UBE.vbp` (the seed, built by VB6), `UBE64.ube` (UBE on Windows, `ube.com`), `UBE64NoConsole.ube` (the same without a console, `ube.exe`), `UBELinux.ube` (UBE on Linux). All list the same compiler modules; `.ube` is UBE's own project file, which VB6 does not open. |
| `builds` | The latest compiler, ready-built: `ube.com` and `ube.exe` (Windows) and `ube-linux` (Linux). |
| `compiler` | The compiler itself, the same on every system. |
| `host` | The small part that talks to each system: command line, console, files, running LLVM. |
| `std-lib` | The standard library, written in UBE. `win-lib` and `lin-lib` hold what is tied to one system. |
| `tests` | The test cases and their scripts, and the self-build check. |
| `tools` | Generators of the compiler's data. Not needed to build UBE. |
| `media` | The logo and the icon. |

## FAQ

**Is UBE an attempt to create Visual Basic 7?**<br>
No. UBE is an experiment: *what if a language designed for beginners kept growing until it could do virtually
anything?* If you are looking for a true successor to VB6, twinBASIC carries that legacy forward.

**Will UBE compile existing VB6 projects?**<br>
Valid VB6 code is meant to compile. UBE keeps VB6's syntax but deliberately rethinks some of what happens
underneath, so certain VB6 quirks behave differently. Two examples: whole-number arithmetic is done in 64
bits, so a large result does not overflow halfway; and a run-time error never stops the program or shows a
message. The failing statement is skipped, and `Err` and `WasError` tell what happened. *If your code depends
on exact VB6 behavior, twinBASIC is likely the better choice.*

**Is UBE for beginners or experienced programmers?**<br>
Both. A beginner can write a simple program without first learning about memory management or how compilers
work. An experienced developer can reach for those things when needed. The complexity is there if you want
it, never forced on you.

**Is UBE meant to replace Visual Basic, twinBASIC or other languages?**<br>
It isn't meant to replace anything. UBE is a personal project with no company, no deadlines and nothing to
sell. It exists because I wanted to find out how far the friendliness of Basic can be taken, and because
building it is fun. If UBE turns out to be useful to you too, that makes me very happy.

## How UBE is being built

UBE is created by Ube, who defines the vision, product direction and final decisions. AI coding agents help
turn that direction into compiler code, tests and documentation. Their work is checked against automated
tests and Ube's requirements; project ownership and design authority remain with Ube.

---

<p align="center">
  <a href="change-log.txt">Changes</a> |
  <a href="LICENSE">License</a> |
  <a href="CONTRIBUTORS.md">Credits</a> |
  <a href="https://github.com/sponsors/Ubehage">GitHub Sponsors</a> |
  <a href="https://www.paypal.me/Ubehage">PayPal</a> |
  <a href="https://discord.gg/XZjSw6wxhR">Discord</a>
</p>

<p align="center"><sub>UBE is free and open source. Donations help it move faster, and the Discord is the
place for ideas, bug reports and news.</sub></p>

# Out of stack space, long chains and memory faults

How it works is in `compiler/DESIGN.md`, "Out of stack space, and faults".

| Program | What it checks |
|---|---|
| `Overflow` | endless recursion of every kind, caught at different depths and again and again |
| `Threads28` | error 28 on several threads at once, on threads of the system, and one that nobody handles |
| `Near` | the library's work in a handler where little stack is left |
| `Leak28` | no memory is lost by many caught errors 28 |
| `LongChain`, `Order`, `RecChain` | freeing long chains of objects and of Types in Variants; Class_Terminate runs in the usual order |
| `Wild`, `WildThread` (Windows), `WildThreadL` (Linux) | a wild memory access: one message and exit code 1 |
| `RawOver`, `Fibers` | Windows only: code without a check uses up the stack; code on a stack of its own |
| `Deep.vbp`, `WildBox`, `BoxLin` | to look at: the message boxes in a form program, on Windows and on Linux |

From the repository's root: `bash tests/step3/stack/build.sh <compiler> <folder> [-target linux]` builds them; run each with its output and errors in
`<folder>/<program>.out`; `bash tests/step3/stack/build.sh check <folder>` compares. Run them in a virtual machine: they end with errors on purpose.

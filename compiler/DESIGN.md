# How the UBE compiler is built

The language rules are in `../vb6-lang/`. This file is about the compiler program and the code it makes.

## Why the order matters

The previous attempt (2026-12) failed because its error handling was built wrongly and it was never made
multithreaded, and four days of repairs could not change that afterwards (owner, 2026-12-26). So both are
the foundation here, built and tested first, before any other feature:

1. **Errors.** Every UBE procedure returns a status (`vb6-lang/00-foundations.md` "Error transport in
   UBE"). The caller checks it after every call. On an error it either jumps to its own handler or frees
   everything it owns and passes the status up. No SEH, no signals, no setjmp, no unwinding library.
2. **Threads.** Every UBE procedure gets the thread block as a hidden first argument
   (`00-foundations.md` "Per-thread and process-wide state"). Err lives there. No run-time state is in a
   global variable.

Tests of every feature run on several threads at once, as soon as `CallNew` exists (step 1).

## The code the compiler makes

- **Procedure:** `i32 @name(ptr %tb, <parameters>, ptr %result)`. The return value is the status:
  0 = no error, 1 = an error is pending in the thread block, 2 = End is in progress. A Function writes its
  value through `%result`, so the status is always the return value.
- **After every call:** `if status <> 0`: with an active `On Error GoTo`, go to the procedure's
  dispatch; with `On Error Resume Next`, go to the next statement; otherwise go to the procedure's
  cleanup block, which frees the statement's temporaries and every local that owns memory, then returns
  the status.
- **Resume:** a procedure with `On Error` keeps the number of its current statement in a local; `Resume`
  and `Resume Next` jump through a switch on it. A procedure with a handler and more than 200 statements is compiled without LLVM's
  optimizer (`optnone`): 400 statements took it 50 seconds, now less than one, and the code gets no larger.
- **Owned memory** (strings now; arrays, objects later): every local is set to null at entry and freed in
  the one exit block that every path goes through, normal or error. Temporaries of a statement are
  freed at the end of the statement and on its error edge.
- **Stack probes:** a frame larger than a page is touched page by page from the top before it is used,
  so that it cannot step over the guard page below a stack (a big UDT or fixed array local would
  otherwise crash, found 2026-12-26 with an 800 KB local). On Windows LLVM calls `__chkstk`, which the
  program has no C runtime to give it: the compiler writes one (a few instructions of `module asm`) next
  to `UbeEntry`; it touches the pages and changes no register but the flags. On Linux the functions
  probe inline (`"probe-stack"="inline-asm"`).

## Out of stack space, and faults

The rules are in `../vb6-lang/00-foundations.md` "Run-time faults" and "Stack size".

- **The check** (`CodeGen.StackCheck`): a procedure of the program that calls anything besides Runtime and MathCore, and every
  Class_Terminate, first compares the stack pointer with `TB_LIMIT` in the thread block: one `cmp` with memory and a jump that is not
  taken. Below it `Runtime.StackOut` raises error 28 and the procedure leaves through its "fail" block, which frees the ByVal Strings,
  objects and Variants it was given; for the caller the call has failed. So nothing has to be unwound and no guard page is touched.
  Every endless recursion passes such a procedure: one without the check calls nothing that leads back to it. A check that LLVM
  inlines into a procedure with one of its own disappears (the load is `!invariant.load`: the limit does not change while a procedure
  runs; `$terminate`, which does change it, never has Class_Terminate inlined).
- **Why not a fault handler:** a fault in the middle of a procedure cannot be made into an orderly return, as the registers hold
  Strings and objects that nobody would free, and the library could be in the middle of a change under a lock.
- **What is kept:** the limit is 384 KB above the end of the stack (`STACK_KEPT`), of a small stack half. std-lib does not check: it
  and the system have that room, also in the handler of the innermost procedure. Storage of Types and `String * n` in a frame is 64 KB at
  most (`AllocUdt`: the rest is on the heap), and a procedure with more than 4 KB is not inlined.
- **RaiseEvent** checks that there is room for a handler (`Runtime.StackRoom`), so the error is one of the statement, which can be handled.
- **Class_Terminate with little stack left:** while an error 28 is on its way objects are released near the limit. If less than 64 KB
  are left, `$terminate` uses the lower limit `TB_LOWEST` (192 KB above the end) while Class_Terminate runs.
- **Objects that hold objects:** `$destroy` begins with the same check, for 64 KB; with less left `Runtime.ObjLater` puts what is to be freed
  in a list of the thread, and its first call frees all of that one after the other. What an object lets go comes before what
  waited already, so Class_Terminate runs in the same order. Arrays of Variants, objects and Types wait there too, and a
  Type in a Variant. Copying one of these gives error 28 at the limit. (An object that is held twice within the part that waits may end a little earlier than without the list.)
- **The ends of the stack** (`SysStack`): Windows tells them, also for threads UBE did not start and for fibers. Linux: `pthread_getattr_np`,
  and for the first thread the limit of the system, which is raised from the usual 8 MB to 16 MB as every other thread has
  (`setrlimit`; programs that it starts inherit that).
- **Faults** that nothing checks (a wild pointer): `SetUnhandledExceptionFilter`, on Linux handlers of SIGSEGV, SIGBUS, SIGFPE and SIGILL on a
  stack of their own (`sigaltstack`, one for each thread of the program). The handler only writes the text into memory kept for it and
  lets the thread go on in `Runtime.FaultEnd`, on a good stack: "Fatal error at address X (access to address Y)" as for an unhandled error,
  then the process ends with exit code 1. When the stack is used up by code without a check (the system's) the text is error 28's.
- Tested in `tests/step3/stack/`.

## Objects

The rules are in `../vb6-lang/00-foundations.md` "Objects and classes" and `02-mechanisms.md`. How the
code does it:

- **A class type** is `TY_CLASS + module index` of its class module. A type name the parser does not
  know is kept as text on the node and resolved by `Compilation.ResolveTypes` after all modules are
  read. Only class modules are looked at, the program's before std-lib's: a standard module named
  Thread does not hide std-lib's class (`tests/step3/modthread`).
- A program class named like a std-lib class (Thread) hides it; `VBA.Thread` still means std-lib's (see "Names of libraries").
- **Calls:** a call on a variable of a class that nothing `Implements` goes straight to the method; else through the vtable
  (`CodeGen.FindMember`). What nobody calls is not made (see "Only what is used").
- **Predeclared objects** (`VB_PredeclaredId = True`; App and Console): a Public `As New` variable with the class's name and the
  symbol `<class>.$self` (`Compilation.AddPredeclared`). A module, class or procedure of the program with that name wins.
- **The object** (8-byte fields): +0 the pointer to the vtable of the class's own interface, +8 the
  reference count (changed with atomic instructions), +16 and +24 the links of the live list, +32 flags
  (1: Class_Terminate has run). Then one vtable pointer for each `Implements`, in order, then the
  fields, 8 bytes each (a user-defined type, `String * n` or Variant its own size).
- **A vtable** is a constant: `[-2]` the class info, `[-1]` how far this vtable's pointer is from the
  start of the object, then seven slots for COM (`VT_FIRST`, see "COM"), then one slot per member of the interface. A variable of class type K holds a
  pointer to the K-vtable pointer inside the object (the start, if the object's class is K). A call
  through it reads the slot and the distance, and passes the object's start as `%me`:
  `i32 @"Class.Member"(ptr %tb, ptr %me, parameters..., [ptr %result])`.
- **The slots of a class** are its Public members in declaration order: Sub, Function, Property
  Get/Let/Set, and Get with Let or Set for each Public variable (written by the compiler). Every call
  through a variable goes through the slot, because the object may be of a class that implements K.
  Friend members are called directly, after checking the object's class (error 97).
- **A class that extends another** (std-lib only): see "Inheritance".
- **The class info** holds +0 the name, +8 the size (-1 for `Object`), +16 the destroy and +24 the terminate function, +32 the
  number of implemented interfaces, +40 and +48 the default member's hidden procedures (see "Variants", "ByRef Variants"), +56
  the table of late binding, and from +64 the implemented interfaces, each with its class info and distance. `Runtime.ObjCast`
  searches it for Set between types and TypeOf.
- **Functions written for each class:** `$new` (allocate, set the vtables, count 1, put it on the live
  list if it has Class_Terminate, run Class_Initialize; on an error the object is freed without
  Terminate and the error goes on), `$terminate` (save Err, run Class_Terminate, report an unhandled
  error or End as an event procedure does, put Err back), `$destroy` (terminate once, release the
  fields, free; the object holds a count while Class_Terminate runs, and when Class_Terminate kept
  `Me` somewhere the object lives on, terminated, until its last release).
- **Owning values:** Strings and objects follow one rule. A value is borrowed (from a variable) or
  owned (a temporary). Storing takes ownership: a temporary is moved, a borrowed String is copied, a
  borrowed object gets AddRef. Every temporary slot knows its kind and is freed by it, at the end of
  its statement and on the statement's error path. Locals are freed in declaration order at both exits.
- **Borrowed values kept while more is worked out** (`CodeGen.Stabilize`): a String or object read
  from a variable carries no count. When it must stay valid while a later part of the same statement
  runs (the left operand of a binary operator, the object a member is called on), and that later part
  could change the variable, the value is copied or AddRef'd first. A local can change only when its
  name is passed somewhere in the later part (`s & Change(s)`, `t.Show Kill(t)`); a module variable, a
  field or a ByRef parameter can change whenever the later part may run program code (a call, a
  property, a default member, New).
- **A ByRef object argument that is not a plain variable** (`ShowArea New Square`) is passed as a copy
  in a temporary, holding the pointer of the parameter's class (the cast pointer).
- **AddRef, Release and identity** are small functions written into every module that uses them
  (`linkonce_odr`, so clang can inline them); Release calls the class's `$destroy` when the count
  reaches 0. Release never fails: an error in Class_Terminate ends the program as in an event
  procedure.
- **The object a member is called on** is checked for Nothing (error 91). A borrowed value that the
  call could release (a module variable, a field, a ByRef parameter, or a local whose name is used
  anywhere in the arguments) gets an AddRef for the length of the statement, so the object cannot end while its own
  member runs. Me and ordinary locals need none.
- **As New:** a local is made when it is read and still Nothing. A module variable or a field can be
  seen by other threads, so the new object is put in with a compare-exchange; when two threads make
  one at once, both use the winner's and the other is released. The Get of a Public `As New` variable
  of a class does the same, so `h.Child.V = 5` and `Me.Child` make the object on first use.
- **Err around Class_Terminate:** `$terminate` moves Err (48 bytes of the thread block) to its own
  stack, so Class_Terminate starts with no error, and puts it back afterwards (`Runtime.ErrSave`,
  `Runtime.TerminateEnd`).
- **End** frees nothing on its way out (the fail path of each procedure returns at once for status 2),
  so no Class_Terminate runs after End, as in VB6.
- **The end of the program:** after Main and the threads, `entry.ll` takes the newest object from the
  live list again and again and runs its `$terminate` (holding a count meanwhile, so a Class_Terminate
  that lets go of the program's last reference to its own object does not free it under itself),
  until the list is empty. The list holds only
  objects of classes that have Class_Terminate, and is guarded by one lock. std-lib's objects (Thread)
  are on a list of their own and are ended only when no object of the program is left: a program's
  Class_Terminate may still use a Thread it holds, though the Thread is newer (its Terminate gives
  back the record the Thread reads, and reports an error nobody took). `tests/step3/threadend`. After End or an unhandled
  error, none runs.
- **Default members:** an object used where a plain value is needed (an operand, a condition, a
  conversion, a String) is read through its default member's Get slot; `object = value` without Set
  calls its Let. The object is held by a temporary for the call. A class without one gives a compile
  error there.
- **Default members with arguments:** `c(1)` and `c!name` mean `c.Item(1)` and `c.Item("name")` when `c` gives an
  object: a variable, a With, an element, or a call that takes no arguments. The parser makes an ND_INDEX of both
  (`!`: Flags 1); right before a statement is made, `AddDefaults` puts the ND_MEMBER of the class's default member
  into its expressions, as the types of all names are known then. A default member that gives another object is
  followed on, up to ten deep. `object.Member = value`, where the member only gives an object, stores into
  that object's default member. The key of `!` is the name as written.
  `tests/step7/DefMembers`; against VB6 in m122 (VB6 refuses a chain of default members of its own classes, and
  arguments after a Public variable of an object; UBE takes both).
- **Err** is `std-lib/ErrObject.cls`: it keeps nothing itself; each member reads or changes the error in
  the calling thread's block (Number, Description, Source, LastDllError, HelpFile, HelpContext at +0
  to +40). `Information.Err` returns one object for the whole program, made on first use. Raise's
  optional arguments use "" and &H80000000 for "not given" until Variants let a missing argument be
  told apart; then Raise takes Variants as in VB6.
- **Tested** (`tests/step2`, Windows and the Mint VM): every feature above; 8 threads taking and
  dropping counts on one object 200,000 times each (it ends exactly when the last count goes); 10
  million rounds of objects with Strings, casts, errors and As New in flat memory.
- **Later (with Variants):** the COM side. Slots 0..6 (IUnknown, IDispatch) will come in front of the
  member slots, with wrappers that find the thread block through TLS. Programs do not change.

## Arrays

- **Types:** "array of T" is the type id `-T - 1` (`Compilation.ArrayOf`, `ElemType`, `IsArrayType`), so
  no test for a number type or a class takes it by mistake. Arrays of arrays do not exist (VB6 has them
  only through Variants).
- **Variable:** an 8-byte slot holding the address of a descriptor, null when it has none. The
  descriptor (std-lib `Runtime`, "arrays"): +0 dimensions, +8 flags (1 fixed size, 2 embedded), +16 locks,
  +24 element size, +32 element kind (0 plain, 1 String, 2 object, 3 a UDT holding something to free),
  +40 the elements' UDT type info (kind 3), +48 the data; then
  per dimension, first first, the count and the lower bound (16 bytes each). The data is column-major (the
  first index changes fastest, as VB6) and starts zeroed. Element sizes: Byte 1, Boolean and Integer 2,
  Long 4, the rest 8. Loads and stores through a pointer that may point into an array (elements, ByRef
  parameters) state the element's natural alignment, not 8.
- **Fixed-size arrays** (`Dim a(5)`) are made at their first use, with the bounds known at compile time
  (constant whole numbers with the upper bound not below the lower, else a compile error at the declaration, as VB6's "Range has no values"). A local's by a plain store; a module
  variable's or a field's by a compare-exchange, so two threads that come first at once end up with the
  same array (the loser's is freed with the statement's temporaries). A fixed array cannot be ReDim'd or
  assigned to (compile errors), and through a ByRef parameter the runtime refuses it (error 10).
- **Bounds:** a missing lower bound is the declaring module's `Option Base` (a ReDim: the module of the
  ReDim). Bounds are LongLong and LBound/UBound give a LongLong (`vb6-lang/00-foundations.md` "Sizes
  and positions are LongLong"). More elements or bytes than a LongLong can count is error 7, as a failed
  allocation. `ReDim a(0 To -1)` gives an array with no elements (UBound -1), which VB6 refuses: it lets
  code say "empty" without a special case (`01-language.md` "ReDim, Preserve"). An upper bound below
  that is error 9.
- **Elements:** the indices are worked out first, then the array is read (so an index that calls code
  cannot free the array under us); no array, another number of indices or an index outside the bounds is
  error 9 (a wrong number for a fixed array is a compile error). A store works out the value and makes
  it ready (converted, a String owned) before it takes the element's address, because a conversion can
  run program code (a default member) that changes the array (found by review, 2026-12-26). An
  element read is borrowed like a variable's value (the "Objects" rules for borrowed values apply).
  `F()(1)` and `Split(s)(0)` index the array a call gives.
- **Locks:** an element passed ByRef locks its array until the call is over, as in VB6: `f g(a(1))` may change `a` in f. The lock
  is a temporary of kind SK_LOCK; `ReleaseLocks` gives back those of a call's arguments right after it (calls of procedures, Declares, late
  calls, RaiseEvent). They become SK_UNLOCKED: only the statement's error block still looks at them, as an error in the call jumps there with the
  lock held. The other locks (the target of AtomicAdd and its kin, a With) last until the statement or the block ends. Tested: `tests/step6/ArrLocks`.
  Meanwhile ReDim, Erase and assignment of that array give error 10, so the callee's pointer stays good.
- **ReDim** frees the old array first; one that fails leaves the variable with no array (as VB6).
  `Preserve` may change only the upper bound of the last dimension (else error 9, and the array stays
  as it was); cut-off elements are freed. ReDim of a name declared nowhere declares a local dynamic
  array (as VB6), of Variants when it has no `As`.
  **Erase** frees a dynamic array and clears a fixed one (String and object slots one by one, each cleared
  before its value goes, so a Class_Terminate that stores into a cleared element keeps its object). `a = b` copies deeply (Strings copied, objects
  counted); a Function's array result is moved, not copied.
- **Parameters:** `a() As T` is always ByRef (as VB6); the callee may ReDim a dynamic array. An array a
  call gives is passed in a temporary. A Function may give `As T()`. CallNew gives the new thread its own
  deep copy.
- **As New arrays** (`Dim a(3) As New C`, `ReDim x(n) As New C`): an element that is Nothing is made when
  it is read (with a compare-exchange for arrays other threads may see). The array is locked while the
  object is made, so a Class_Initialize that ReDims or Erases it gets error 10 instead of a dangling
  element (found by review, 2026-12-26).
- **Tested** (`tests/step3/Arrays`, Windows and the Mint VM, the same output): every form above, error
  9 and 10 cases, the release order of objects, 4 threads making one module array at once;
  `tests/step3/ArrLeak` stays flat over 10 times the rounds (5980 KB / 5988 KB on Windows, 1252 kB on
  both lengths on Linux).
- **Later:** For Each over an array (VB6 needs a Variant loop variable), arrays in Variants. To check on VB6 (review, 2026-12-26): `F(1)` for a Function without parameters
  that gives an array (UBE: "too many arguments"; `F()(1)` works); a use of a name before the ReDim
  that declares it (UBE: unknown name; VB6 may treat the whole procedure as its scope).

## User-defined types

The rules are in `vb6-lang/00-foundations.md` "User-defined types" and `01-language.md` "Type". How
the compiler does them:

- **Type ids:** `TY_UDT` (2^24) + the UDT's index in `Compilation`; classes stay `TY_CLASS` + module
  index, and every class test is `TY_CLASS <= Ty < TY_UDT` (`IsClassType`). An array of a UDT is
  `-Ty - 1` as any array. A name in `As` is looked up as a class and as a Type; both, or a Type where a
  class is needed (`New`, `Implements`, `TypeOf`), is a compile error.
- **Layout:** members in order at their natural alignment (at most 8), the size rounded up to the
  largest alignment: the C layout (VB6 packs at 4; 64-bit values want 8). Strings, objects and dynamic
  arrays are 8-byte pointers; a fixed array member and a nested UDT are inline. Worked out in
  `ResolveTypes` (`LayoutUdt`); a Type that contains itself and one over 2 GB are errors. Class fields
  now have real offsets: a UDT field takes its size and alignment, other fields 8 bytes as before.
- **Storage:** a UDT variable is its storage (a local `alloca [n x i8]` zeroed at entry, a module
  `global` zeroinitializer, inline in an object, an array element), never a pointer to it. A UDT value
  in an expression is an address: a variable's (borrowed) or a temporary's (kind `SK_UDT` + index: a
  Function's result or a copy, freed and zeroed with the statement).
- **Type info:** a constant per UDT, `udt.Module.Type` (linkonce_odr in a comdat, so every module that
  needs it writes it and the linker keeps one): its size, the number of entries, and per member that
  holds something to free or copy one entry (offset, kind 1 String / 2 object / 3 nested UDT / 4 dynamic
  array, the count of a fixed array, the stride, the nested info). std-lib's `Runtime` reads it:
  `UdtFree` frees and zeroes; `UdtAssign` makes the deep copy in scratch memory first (a failure changes
  nothing), swaps it in and frees the old contents; `UdtMove` takes a temporary's contents. Both give
  error 10 when the target holds an array that is locked (an element of it passed ByRef). A Type of
  plain values has no entries: assignment is a memory copy.
- **Members:** `a.b.c`, `arr(i).x` and `F().x` are address arithmetic on the storage (`MemberAddr`,
  `PlaceAddr`). A store works out and makes ready the value first, then the member's address, as for
  elements. A member of a value a call gives can be read but not assigned to (compile error). An
  element of a fixed array member is reached inline with its constant bounds (error 9 outside them);
  used as a whole array (`LBound`, `Erase`, passed as `a() As T`) it gets an embedded descriptor in a
  temporary (`ArrEmbed`, flags 1 and 2: the data belongs to the UDT, freeing frees only the
  descriptor). `ReDim a(i).Items(n)` and `Erase a(i).Items` parse as VB6 (a group in parentheses
  followed by a dot is indices).
- **Arrays of UDTs** have element kind 3 when the Type holds something to free: `ArrCopy`, `ReDim
  Preserve`, `Erase` and freeing go through the type info per element; `Erase` of a fixed one resets every
  element (error 10 first when one holds a locked array).
- **Parameters and results:** a UDT parameter is ByRef only and cannot be Optional (compile errors, as
  VB6). Storage is passed itself (the arrays of its chain locked until the statement ends); a value a
  call gives is passed in its temporary; anything else as a copy. A Function may give a UDT: the
  caller's zeroed temporary receives it (moved at the callee's exit). A Declare cannot give a UDT, nor
  take one that holds Strings, objects or dynamic arrays. Public
  UDT variables of classes are refused (as VB6 for private types).
- **CallNew** gives the new thread a copy of a UDT argument (see "Threads").
- **Tested** (`tests/step3/Udts`, Windows and the Mint VM, the same output): layout and offsets
  through VarPtr, every kind of member, nested Types, fixed and dynamic array members, arrays of Types
  (fixed, dynamic, ReDim Preserve, copies, Erase), deep copies and self-assignment, Function results
  and their members, ByRef Types and members, AtomicAdd on a member, objects in Types (released at the
  right moment), class fields, module variables of other modules, error 9 and 10 cases, three threads,
  800 KB locals in three nested calls. `tests/step3/UdtLeak` stays flat over 10 times the rounds (5376 /
  5372 KB on Windows, 1260 / 1260 kB on Linux).
- **Review** (2026-12-26), fixed: `Erase a(i).Fix` now keeps `a` locked while the elements go (a
  Class_Terminate that ReDim'd `a` wrote into freed memory); what a Type holds is worked out once, as answers grown
  until they stop changing (a Type with `Kids() As Node` made the compiler recurse forever); a module
  UDT variable used from another module is declared with its own alignment. Known differences, kept:
  an element of a fixed array member passed ByRef does not lock that member (its data is inline, so
  the callee's pointer stays good; `Erase` of it just clears it, no error 10); a Public procedure of a
  class may take or give a UDT, which VB6 refuses (a rule of COM type libraries, to be checked when
  the COM side comes; Public UDT variables of classes stay refused). Compile errors: `UdtDupErrors`, `UdtUnknown`,
  `UdtDeclErrors` and `UdtErrors` (`.bas` with the expected `.txt`; one file per phase, because a phase
  with errors stops the next).
- **Len, LenB, LSet** (step 3.4, see "Strings"): `Len` of a Type is VB6's packed size (members
  without gaps, a String, object or dynamic array counted as 4; `UdtLen`, worked out with the layout),
  `LenB` its size in memory. `LSet a = b` between Types copies the bytes the smaller one has.
- **Later:** UDTs in Variants, Public UDTs across COM.

## Strings

The rules are in `vb6-lang/10-strings.md` and, for text to numbers, `11-numbers.md`. How they are
built:

- **std-lib `Strings`** (`std-lib/Strings.bas`): Len, LenB, Left, Right, Mid, LTrim, RTrim, Trim,
  Space, String, StrReverse, Chr, ChrW, Asc, AscW, InStr, InStrRev, Replace, Split, Join, UCase, LCase.
  The `$` forms are the same functions (a String result; the plain forms become the Variant ones when
  Variants come). String parameters are ByRef, so a call copies nothing; results are built with
  `StrAlloc`/`MemCopy`/`StrTake`. Lengths and positions are LongLong. Comparison is binary.
- **Forms the compiler works out itself** (`StringsForm`, only for std-lib's own procedures): `Len` and
  `LenB` of a String read its length inline, of a number give its size, of a Type its `Len`/`LenB`
  (above), without evaluating it; an array or object is a compile error. `InStr(a, b)` calls
  `Runtime.StrInStr2`. `String(n, c)` calls `StrRepeatFirst` for a String `c` and `StrRepeatCode` for a
  character code (Unicode, as `Chr`). These forms also serve a `Call` statement (`Call InStr(a, b)`).
  The **Mid statement** `Mid(v, start[, length]) = text` calls
  `StrMidAssign`, which writes over the variable's own buffer (the target is a String variable, element
  or member). **LSet/RSet** on a String call `StrPadSet` (in place, the length kept); LSet between
  Types is a `memmove` of the smaller size, refused for Types that hold Strings, objects or dynamic
  arrays (`UdtHolds`).
- **Case tables:** UCase and LCase map one unit to one unit by two 64 K-unit tables, made by the first
  thread that needs them and published with `AtomicCompareExchange` (a thread that loses the race frees
  its copy). They are written as runs (`R T, start, count, step, delta`) from a measurement of Windows
  10.0.26300 (`vb6-lang/measure/m34-casetables`); the surrogate pairs Windows maps (Deseret) are done
  apart. `tests/step3/CaseTable` checks every unit and code point against the measurement.
- **Text to integers:** a String where a Byte, Integer, Long or LongLong is needed (an assignment, an
  argument, `CLng("12")`) goes through `Runtime.StrToInteger` (16, 32 or 64 bits): OLE's grammar with
  en-US data on every PC (blanks, signs before or after, parentheses, `$`, `,` between the digits before
  the point, E/D exponents, `&H`/`&O`/`&`digits as the bit pattern of the size), half to even on the
  decimal digits, error 13 for bad text and 6 for too large. The text ends at its first Chr(0), as OLE
  reads it (`CLng("12" & Chr(0) & "x")` is 12). std-lib `Conversion` has CBool, CByte,
  CInt, CLng, CLngLng, CLngPtr and CStr as functions whose parameter is the target type.
- **Tested** (`tests/step3/StrTest`, Windows and the Mint VM, the same output): 231 checks of every
  function above, their error numbers, the Mid statement on variables, elements and members, LSet/RSet,
  text to integers (blanks, signs, parentheses, thousands, rounding, exponents, hex and octal of every
  size, limits), CStr, and eight threads making the case tables at once. `tests/step3/CaseTable` gives
  the measured 2026 mappings on both systems. `tests/step3/StrLeak` stays flat over 10 times the rounds,
  error paths included (5700 / 5716 KB on Windows, 1572 / 1580 kB on Linux). Compile errors:
  `tests/step3/StrErrors`.
- **To measure in VB6:** `Len` of a typed expression that is not a variable (`Len(5)`, `Len(i + 1)`);
  UBE gives the size of its type, as for a variable.
- **Later:** full-width digits in number text.

## Bytes, StrConv and code pages

- **The byte functions** (`Strings.bas`) are their siblings with bytes for characters; an odd byte length is an ordinary String length.
  `ChrA` and `AscA` read `lin-lib`'s table of page 1252 on Linux and Windows' own on Windows.
- **StrConv** (`Strings.StrConv`, work in `TextForms.bas`): case from `CaseTables`, width and kana from short tables checked against
  `LCMapStringEx` for every character and every pair of a kana with a mark. The compiler calls `StrConvUser` when LocaleID is missing
  (`SearchTwin`), so a Linux program without a LocaleID does not hold the East Asian pages.
- **Code pages** (`SysPages.bas` on each side): Windows converts itself; Linux has tables of the 14 ANSI pages in `CodePages.bas`,
  generated from Windows by `tools/codepage-table/` with Windows' best fits. 3.3 million conversions compared, none different.
- **Tested:** `tests/step7/Bytes` (also in VB6: `m126-bytes`), the same output on Windows and Linux.

## Financial functions

`Financial.bas`: VB6's checks, errors and step limits with better arithmetic (`vb6-lang/11-numbers.md` "Financial functions"). Powers of
1 + Rate are kept as two Doubles; IPmt and PPmt are worked out from the growth itself; Rate and IRR go on with Newton steps after
VB6's test is met. **Tested:** `tests/step7/FinUse`, 4342 results (also in VB6: `m127-financial`), 400 random cases against exact
arithmetic; the same bits on Windows and Linux.

## Declares in programs

- **Loading:** a program's Declare is not linked; its library is loaded at the first call and kept
  (`Runtime.DeclAddress`: LoadLibraryW and GetProcAddress, dlopen and dlsym). Each Declare has one
  cache slot, `@"decl.Module.Name"` (linkonce_odr, so a module's copies in several object files are
  one). The address is published with a compare-exchange, so threads making the first call at once
  all get the same one. After each call `Runtime.DeclDone` keeps the system's last error for
  `Err.LastDllError`.
- **Errors** are VB6's and the same on both systems: no library 53 (also when its folder is missing:
  Windows answers "module not found" then too), a library that exists but cannot be loaded 48, no
  entry 453, an Alias `"#n"` that is not an ordinal 1..65535 452. Linux has no ordinals, so a good one
  gives 453. On Linux a name without a folder and extension is tried as `name`, `name.so` and
  `libname.so`.
- **The call** (`GenDeclCall`): every argument is worked out first, in the order written (`GetDeclArg`); then what looks different on
  the other side is converted (`HandOver`), the function is called, `DeclDone` keeps its error, a String result is taken over, and
  `DeclBack` puts everything back in the order of the parameters. What was converted hangs in one list in a temporary slot
  (`SK_DECL`), so it is freed also when something in between fails.
- **ByVal Strings** (`Declares.DeclText`): the bytes, a zero byte after them and their length in the 4 bytes before, as a BSTR.
  **ByRef Strings, Types with Strings, `String * n` or dynamic arrays, and whole arrays** (`DeclPlace`): a copy in the other side's
  form, made after a constant the compiler writes (`NarrowDesc`; its layout is at the head of `Declares.bas`). Strings in it are BSTRs
  on Windows, arrays SAFEARRAYs, so a callee may replace them; on Linux a second copy of the pointers tells what was replaced, and
  arrays are a compile error. Other Types are passed themselves.
- **Declare Unicode** (`PF_UNICODE`; `mWide` while the call is made): the same ways, with UTF-16. A String is copied, not lent: the callee
  may write into it. `String * n` members lie as they do here, so only Strings and arrays need converting (kind 6 in `Declares.bas`).
- **Unchanged text is not written back**: the bytes are compared with what the variable gives.
- **Types by value** (`ByVal u` at the call, `HandOverType`): Windows takes 1, 2, 4 or 8 bytes in a register and the address of a copy
  for any other size; System V takes up to 16 bytes in registers, 8 at a time, floating-point ones for pieces of only Singles and
  Doubles, and anything larger, or that no longer fits in the registers, in memory.
- **ParamArray** makes a C varargs call: whole numbers as 64 bits, Single, Double, Date, Currency and Decimal as Double, a String as
  its bytes, a Type by value. A Variant there is a compile error that names CLng, CDbl and CStr.
- **CallNew** (`WriteDeclThunk`): the thread converts the arguments itself; nothing goes back.
- **`Lib "msvbvm60"`** (`GenVbRuntime`): the procedures for memory of VB6's runtime library (`GetMem4`, `PutMem8`, `VarPtr` ...) are made
  in place, on both systems; those for Strings, objects and Variants are `Declares.DeclMemory`. Any other name gives error 453.
- **`a() As Any`**: a whole array of any type, converted as `a() As T` is.
- A Public Declare in a class is refused, as VB6.
- std-lib's own Declares stay linked directly (system libraries only), so a program needs no library
  to be found before `Main` runs.
- **Tested** (`tests/step3/Declares.bas`): values, ByRef numbers and Types, an Alias, LastDllError, the
  four errors, and eight threads making the first call at once. `tests/step7/DeclText`: Strings, Types, arrays, varargs, threads; memory
  flat over 120,000 rounds, failed calls included. `tests/step7/byvalue`: 28 shapes of Types by value against functions a C compiler
  made. The same output on Windows and Linux.

## Threads: CallNew's value and the Thread object

The rules are in `vb6-lang/03-threads.md`. How they are built:

- **The block:** each argument is worked out into a Variant that owns it (`OwnedBox`, of the parameter's type), and these
  Variants move into the block `Runtime.ThreadArgs` makes: +0 the thread record, +8 how many Variants, +16 the target's
  address (a method's from the vtable, a Declare's; both found on the calling thread, so error 91, 53 or 453 comes at
  the CallNew), from +32 the object of a method and the arguments. A ByRef parameter gets the address of the value in its Variant.
  So copying, moving and freeing are those of Variants, for every type: objects are counted, `ThreadExit` frees what is
  left in one loop, before a Wait returns, and `ThreadStart` does so when the thread cannot start.
- **The entry function** (`WriteThunk`, one per CallNew) calls the target with these addresses and the place of the result.
- **The result** is a Variant in the thread record. `ThreadStart` gives it its type (and the memory of a Type), the target
  writes its value. `Thread.Result` copies it once the thread has ended; an error in the thread empties it.
- **The thread record:** `Runtime.ThreadStart` makes a 64-byte record and a std-lib `Thread` object that
  points at it, and puts the record's address in the first 8 bytes of CallNew's block. The thread
  writes its id there first (`ThreadEnter`) and, when it ends (`ThreadExit`), the error that ended it
  (Number, Source, Description). A state word counts the two owners: +1 when the thread has ended, +2
  when the Thread object is released; whoever makes it 3 frees the record. If that moment comes with an
  error no Wait has taken, the error is reported and ends the program (03 "Errors in threads"); so the
  statement form, whose Thread object goes at once, behaves as before.
  A thread with forms ends only when they are closed, and nobody is to wait that long for the message: `ThreadExit` writes the error into the record before that, then sets `TR_FAILED` and looks at `TR_GONE`;
  who releases the Thread object sets `TR_GONE` and looks at `TR_FAILED`. So one of them sees both, and reports at once. While somebody holds the object nothing is shown: the error is for his `Wait`, which comes back when the forms are closed.
- **Waiting** is `SysWaitWhile` on the state word, woken by `SysWakeAll`: WaitOnAddress and
  WakeByAddressAll on Windows, a futex on Linux, with a deadline from a clock that only goes forward.
  `Wait(-1)` (or no argument) has no limit; less than -1 is error 5.
- **CallNew as a value** (`Set t = CallNew Work(5)`) gives that object; as a statement it is released
  at the end of the statement.
- **A method of an `Object` or a Variant** (`GenCallNewLate`): std-lib's `LateStart` makes the block (+16 the call's site record, +24
  the names of the arguments; then the object, the arguments and how many of them have names) and `LateRun` makes the call on the
  new thread, through `LateCall`.
- **Shared variables** (`SharedAccess`): in a program with CallNew every load and store of a module variable or a field of the object is
  a monotonic atomic one, the same instruction for the processor, but LLVM may not keep the value in a register while a loop
  runs. Elements and members are so only in the test of a Do loop.
- **Targets:** what `Call` takes. `MemberTarget` finds a member for calls and for CallNew. An `As Any` of a Declare takes
  the argument's type.
- **std-lib's classes:** a class with `Attribute VB_Creatable = False` cannot be made with New by a
  program (`Thread cannot be made with New`), as VB6's PublicNotCreatable for other projects, and
  std-lib's Friend members are std-lib's own (VB6: Friend is for the project). std-lib may use the
  atomic functions on `MemLong(address)` and `MemLongLong(address)`.
- **Tested** (`tests/step3/Threads`, `ThreadLost`, `ThreadLeak`, `ThreadErrors`, `ThreadFriend`,
  Windows and the Mint VM, the same output): Wait with and without a time, Running, ID, an error
  raised by the first Wait and only the first, sixteen threads, a Function target, an error nobody
  waits for, 100 runs each without a difference, and memory flat over 100 000 threads. `tests/step6/ThreadVars`: results
  and arguments of every type, ParamArray and Optional, methods and Declares as targets, when objects end, memory flat over
  3000 rounds of about 70 threads; `ThreadVarErr`: what is refused. Checked on Linux Mint too.

## SyncLock, Mutex and PerThread

The rules are in `vb6-lang/03-threads.md`. How they are built:

- **The lock of an object:** the Long at +36 of an object's header is the number of its lock record, 0 until it is locked the first
  time. The records (64 bytes, one cache line, in std-lib's `ObjectLocks`) are in pieces that double in size and never move; a freed
  one is used again. A record has the gate word, the owner and the count. `Mutex` uses the record of its own object, so
  `SyncLock` on a Mutex and `Enter` are the same lock. A program without SyncLock and Mutex does not look at +36 when an object goes.
- **The block:** `GenSyncLock` keeps the object in a slot of its own (kind Sync): the object and the lock are given back by whatever
  leaves the block, as With's. `ParkSyncs` gives the locks back when an error goes to a handler outside the block, `RelockSyncs`
  takes them again at a `Resume` into it.
- **PerThread:** `Compilation.PlaceThreadVars` gives every such variable a place after the thread's own block (`TB_OWN`, equal to
  Runtime's `TB_SIZE`), and `ModuleVarRef` its address there. `@ube.threadvars` frees them when a thread ends.
- **Tested** in `tests/step7/locks` (`Locks`, `More`), on Linux Mint too.

## Asm

One block is one LLVM inline assembly statement in Intel's form (`GenAsm`). Every variable is a memory operand (`*m`), so LLVM writes
its address; an address that is only known at run time takes one of the registers the block leaves free. The registers the block
names go into the list of what it changes: LLVM saves those that must be kept, also without `Uses`.
`SaveAll` lists all registers that the system keeps (rbx, rsi, rdi, r12 to r15, xmm6 to xmm15), since the code that a block calls may change them
without the block naming them. No register is then left for an address that is only known at run time: these addresses wait in the frame, and one
register that the block does not name gets the address anew in front of each instruction that needs it (`AsmThroughFrame`; a `mov`, so the flags
stay). A block that names so many registers that too few are left goes the same way; the error comes only when it names all of rbx, rsi, rdi and
r8 to r15. rsp and rbp must be the same after a call as before it.
`# line` marks between the
instructions give the assembler's messages the user's file and line. A procedure with Asm is not inlined and has no red zone.
Tested in `tests/step7/asm`, on Linux Mint too.

## Debug builds and undeclared variables

- `-debug` sets `Compilation.DebugBuild`. Without it the parser still reads Debug.Print and Debug.Assert: of Print only the
  arguments are worked out, of Assert nothing. Tested in `tests/step7/debugging`.
- A name that is found nowhere is declared by `DefaultsIn` before the statement that uses it is made (when the module has no Option
  Explicit), with a warning. Def statements are a table of 26 types in `SourceModule`. Tested in `tests/step7/language`.

## The command line

`Command$` is std-lib's `Interaction.Command` (00-foundations.md "Command$"). On Windows it is
GetCommandLineW cut as VB6 cuts it. On Linux, `main` passes argc and argv to `Runtime.ProgramStart`,
and the text is made again from argv: the arguments joined with single spaces, one that is empty or
holds a space, tab or `"` quoted the Windows way, so splitting it gives the same pieces on both systems.
Tested with quotes, tabs, backslashes, an empty argument and non-ASCII text (`tests/step3/CmdLine.bas`).
`tests/step7/commandline`: `Starter` starts `Shown` with 33 command lines (blanks and tabs before and after, quotes, a quoted path, nothing at all); VB6's Shown writes the same
(`expected.txt`). Trailing blanks stay, those after the program's name go, a tab is no blank. On Linux `linux.sh` and `expected-linux.txt`.

## Enums and constant expressions

An Enum is a table of names (Compilation's Enum list); its members are module constants of type Long
with the flag DF_ENUM, each knowing its Enum (C) and the member before it (D). A member without a value
is the one before + 1, counted back to the last member that has one, so a long Enum needs no deep
recursion. `CheckEnums` works out every member when the declarations are collected: a value must be a
constant number that, rounded, is in the Long range (as VB6, m92). `As Name` of an Enum is a Long. A Public Enum of a class is a
name of the program, as VB6.

Names: a member is found as any constant (own module, the program, std-lib), or as `Enum.Member` and
`Module.Enum.Member`. A local, a field or Me hides an Enum's name. When an Enum and a class or Type
share a name, the nearer one is meant (own module, then the program, then std-lib); at one level that is
an error. An Enum may not have the name of a module of the same level (`Name.Member` would mean either);
a program's Enum hides a std-lib module of its name. `As Module.Name` names a Type or an Enum of that
module, for two of one name.

Constant expressions (`Compilation.ConstValue`) work on whole numbers as decimal text
(`DecimalText.bas`), since the VB6 seed has no LongLong: `+ - * \ Mod`, `And Or Xor Not Eqv Imp` on 64-bit
two's complement, and the comparisons on numbers and on Strings (binary). Numbers with a fraction:
see "Numbers with a fraction". `ConstCall` works out Len, LenB, Abs, Int, Fix, Sgn and the conversions of a constant (VB6 has them
in array bounds, Enums and default values only, m156; here in every constant). `CheckDeclarations` works out every constant and
default value before code is made, so one that is never used is checked too, as VB6. Tested in `tests/step4/enums/`
(the constants against the same expressions worked out at run time) and the error files of `tests/step4/`.

## With

The lexer marks a dot that follows a space, a line's start or an operator as a leading dot (suffix
"lead"); only a dot right after a name, `)` or `]` goes on a member chain. So `Console.WriteLine .Name`
passes `.Name`. The parser keeps the open With blocks; a leading dot becomes an ND_WITHREF whose C names
the innermost With.

`GenWith` works out the With's value once and keeps it in slots of the procedure:
- an object: an owned reference (a temporary's is moved in, a borrowed one gets AddRef);
- a Type variable, member or element: its address, and an element's array stays locked (ReDim inside
  gives error 10, as VB6);
- a Type that is a value (a Function's result): moved into storage of the With's own.

End With lets all of it go. A jump out (GoTo, Exit For, Exit Do, an error) leaves it held until the
procedure ends, as VB6 measured; the With line first lets go what an earlier run of it still holds, so a
With left by GoTo and run again leaks nothing. A With whose value failed (On Error Resume Next) is not
set: its `.Name` gives error 91. The slots are zeroed at the procedure's entry, so a jump into a With that never ran gives error 91
too, and into one that ran goes on with what it holds. The same holds for the slots of For and For Each: a loop has a slot that
says it runs, and Next of one that does not is error 92. Tested in
`tests/step4/with/` (also memory over a million With blocks on both systems) and the With error files.

## Static

A `Static` local, or every local of a `Static Sub`, `Function` or `Property`, is declared when the
names are collected (CollectStatics) as a hidden variable, so a Static local exists once however the
procedure is entered:
- in a standard module, a module variable of its own, internal to the module, named
  `Module.Proc.static.Name` (`.get`, `.let` or `.set` after the name of a Property, so a Property Get
  and its Let each keep their own);
- in a class, a hidden Private field of the object, so each object has its own (VB6 measured the
  same).

The hidden names cannot be written in a program, so a Static local never clashes with a module
variable or field of the same name; inside its procedure the local hides them, as a Dim would. The
Static line itself makes no code: the value is kept, and a Static `As New` is made on first use and
then kept (one object for all calls, or one per object in a class). Static at module level, and
`Static Const`, are errors. Module variables are shared by all threads, and so are the Static locals
of standard modules; a program that uses them from several threads needs a Mutex as for any module
variable.

Assigning to a Property of a standard module, `Level = 4`, `Store.Level = 4`, `Set Held = o` or
`Cell(3) = 20`, calls its Property Let or Set, as VB6. Before this only a class's own properties could
be assigned that way. A Property Let or Set is reached only by assigning: reading a name looks only at
Subs, Functions and Property Gets, so a module's Get and Let together are not two names. The same
Property in two modules is ambiguous by its plain name and must be given with its module name. Tested
in `tests/step4/static/`, `tests/step4/propamb/` and the Static error files.

## GoSub

Each GoSub statement of a procedure has a number. GoSub puts that number on the call's list of return
points (`Runtime.GoSubPush`, a 16-byte point on the heap in front of the list, as VB6: no depth limit
but memory, error 7 when it runs out) and jumps to the label. Return takes the newest number off the
list (`Runtime.GoSubPop`, error 3 "Return without GoSub" when it is empty) and goes to the procedure's
one `gosub.return` block, a switch to the end of that GoSub statement. The list is a slot of the
procedure freed on every way out (Exit, the end, an error that leaves the procedure), so points left
behind cost nothing. The label must be in the same procedure. An error inside a subroutine goes to the procedure's handler as any other
statement, and Resume Next goes on inside the subroutine. Tested in `tests/step4/gosub/` (also memory
over a million calls that leave points behind) and the GoSub error files.

`On n GoTo a, b, c` converts n to an Integer as any conversion does (VB6's check takes a 16-bit value:
error 6 when it does not fit, error 13 for text that is no number; a number with a fraction will be
rounded half to even when step 5 brings them), gives error 5 below 0 or above 255, and then switches
to the label of that number; 0 or a number past the last label goes on with the next statement. `On n
GoSub` is one GoSub whichever label it takes: its Return comes back after the statement. Tested in
`tests/step4/ongoto/` and the OnGoTo error files.

## Named arguments

The parser makes `Name:=value` an ND_NAMEDARG inside its ND_ARG; an argument by position after a
named one is an error. `MatchArgs` gives every parameter its argument (by position, then by name, with
unknown names, a name given twice and too many arguments refused) and the order to work them out in:
the arguments as written, left to right (owner, 2026-12-10), then the defaults, then the value of a
Property Let or Set, which cannot be named. GenCall and CallNew use it, so procedures of the program,
methods, properties, Declares, std-lib procedures and CallNew all take names. Anywhere else (an array
index, a built-in form) a named argument reaches Eval, which refuses it.

Which built-in calls take names was measured in VB6 (`vb6-lang/measure/m86-namedargs`): the library
functions take VB's documented names (`Mid(String:=s, Start:=2)`, `Replace(..., Replace:=...)`,
`VarPtr(Ptr:=x)`), while VB6's built-in forms refuse them (Len, LenB, InStr, LBound, UBound, Abs, Int,
StrComp, the C... conversions, the Mid statement). std-lib says so itself, with UBE attribute lines
right after a procedure's first line: `Attribute Mid.UBE_ArgNames = "String Start Length"` names the
parameters for calls (VB's names may be keywords, which a parameter cannot be), and `Attribute
Len.UBE_NamedArgs = False` refuses names. The compiler itself refuses them only for its own forms
(LBound, UBound, the Mid statement, the atomics). String with names keeps its inline form, worked out in
the order written. The arguments of a procedure with a ParamArray cannot be named (as VB6). Tested in
`tests/step4/named/` and the Named error files.

## Like

`text Like pattern` makes both sides Strings (a number is its text) and calls `Runtime.StrLike`. It
reads the whole pattern into tokens first, so a bad pattern (a missing `]`, a range whose start is above
its end) gives error 93 on every run, as 10-strings.md chose (VB6 only finds it when its matcher gets
there). Every token matches one UTF-16 unit, except `*`; `[]` makes no token, so it matches nothing.
Matching goes back over the last `*` only, so its time is at most the text's length times the
pattern's (VB6's matcher can take exponential time). The special characters are also read in their
full-width forms. Under `Option Compare Text` the matcher works on the lowercased texts ("Text without case").
Tested in `tests/step4/like/` (with the cases measured in VB6) and LikeGen.

## Numbers with a fraction

Single and Double are IEEE binary32 and binary64, worked out with SSE2 (`float` and `double` in the IR).
The rules are in `vb6-lang/00-foundations.md`, `01-language.md` and `11-numbers.md`.

- **Constants without a Double.** The compiler never uses a Double of its own: the VB6 seed's x87 would
  give other bits than the UBE builds. A constant is the text of its Double's 16 hex digits, and
  `SoftFloat.bas` works with those in whole numbers. A Single is kept as the Double of its value, which
  is also how LLVM reads a `float` constant. The parser gives an `ND_NUM` of a fraction its TypeId and its
  bits; `Compilation.ConstValue` gives the bits as its Value.
- **Result types:** `FractionResult` (Single only for a Single with a Single, Byte, Integer or Boolean) and
  `CompareType` (Single with Double compares as Singles).
- **Errors** (`FloatArith`): the operands and the result are tested, no processor flags. A number divided by
  zero is error 11; numbers that give an infinity or a NaN are error 6. An infinity that came from outside
  (a Declare) goes on as one.
- **To a whole number** (`ConvertFloat`): half to even by adding and taking away 2^52, because LLVM's
  `roundeven` is a library call on processors without SSE4.1, and UBE has no C runtime. Then the range check
  (a NaN fails it: error 6).
- **For loops** count in the counter's own type. When the step would take any counter, whole or not, past
  its type the loop ends and the counter keeps its value (`ForAddStep`).
- **Select Case** compares as `=` and `<` do in an expression, not as VB6 (`vb6-lang/01-language.md`).
- **Constant expressions** have the types that `CodeGen` gives the same expression at run time
  (`ConstValue`): the type of a whole number decides between Single and Double.
- **Declares** pass Single and Double as C does, also a Double given to `ByVal As Any`. AddressOf takes
  procedures with Single and Double parameters and results.
- **`_fltused`:** every Windows object with floating-point code asks the linker for this name, which the C
  runtime has; the program's entry module defines it.
- **`#If` lines** know numbers with a fraction, `/` and `^`.
- **As text** (`Runtime.StrFromDouble`): the value times a power of ten, both cut to 62 bits, gives the 15 (7)
  digits and shows whether the rest is certainly below or above a half; only when it is not (fewer than 1
  number in 300; exact halves need no more) the exact numbers are compared (`HalfOrMore`). The table
  of powers is made at first use. Constants and `#If` use `SfToText`, which works from all the digits.
  `Str` is worked out by the compiler (`GenStr`), because it depends on the number's type.
- **From text** (`Runtime.NumScan` and what follows it): one reader for all number types. `StrToInteger`
  rounds on the decimal digits; `DigitsToDouble` takes the first 18 digits times a power of ten, both cut to
  62 bits, and compares exactly (`DecimalCompare`) only when the rest is too close to a half. `Val` has its
  own reading rules (`StrVal`) and the same rounding. `Compilation.TextOperand` says which type a String
  operand becomes; constants and `#If` use `SfFromText` and `SfWholeFromText`, a second implementation.
- **Literals** are the nearest Double (`SfFromDecimal`), not VB6's 80-bit route.
- **Tested:** `tests/step5/TextRead.bas` (m96; 9 lines of its 1071 differ) and `tests/step5/TextNums.bas` the same way (m95; 5 lines of its 1579 differ). `tests/step5/Fract.bas` is compiled by VB6 and by UBE and prints the bits of every result;
  VB6's output is `vb6-lang/measure/m91-fractions/results.txt`. Five lines of its 331 differ, all known
  (see that folder's README). `tests/step5/fractuse/` checks class members, threads, Declares, callbacks,
  error numbers, the limits of LongLong and loops to a type's end; `FractErr` and `FractGen` the compile
  errors.

## Currency

A Currency is a LongLong of ten-thousandths (`TY_CURRENCY`, `i64`). Its rules are in `vb6-lang/11-numbers.md` and
`01-language.md`. Every result is the exact one, rounded once.

- **Constants** are the decimal text of the units (`1.5@` is "15000"); the `Cy` functions of `SoftFloat.bas`
  work with them, for `Compilation.ConstValue` and the `#If` lines (`CK_CURRENCY`).
- **Result types:** `Compilation.FractionResult`, `CompareType` and `TextOperand` (a String with a Currency
  becomes a Currency for `+`, `-` and comparing).
- **`+`, `-`, times a whole number:** a 64-bit operation with an overflow test, written in place.
- **Currency * Currency** (`Runtime.CurMul`): the 126-bit product in parts of 31 bits, divided by 10000.
- **To Double and Single** (`CurToDouble`, `CurToSingle`), **Currency / Currency** (`CurDiv`) and **with a
  Double** (`CurMulDouble`, `CurOverDouble`, `DoubleOverCur`): a whole number of at least 55 bits whose last bit
  says that something was dropped, turned into a Double once (`FloatOf`). Making the Currency a Double first
  would round twice: `0.3@ / 0.1@` would not be 3.
- **From a Double** (`CurFromDouble`): D * 10000 is f * 625 * 2^n, and f * 625 fits 63 bits, so it is exact.
- **Comparing** (`NumCompare`): with a whole number exactly, in 128 bits, so any LongLong can be compared; with a
  Single or Double after rounding that to a Currency (as VB6: `0.1@ = 0.1`), and beyond the Currencies by its
  sign (`CurCompare`).
- **For loops** count in units; Step 0 counts as positive, as for every other type.
- **The smallest Currency** can be written (`-922337203685477.5808@`): the parser allows its digits after a minus.
- **Declares** pass a Currency as its 64 bits, also to `ByVal As Any`.
- **Tested:** `tests/step5/Money.bas` is compiled by VB6 and by UBE (m99, whose README explains the 116 of 2124 lines
  that differ); its random results were also checked with exact arithmetic. `MoneyUse` checks what VB6 does
  not have, limits, `#If`, Declares and threads, `MoneyConst` 199 constants against the same at run time,
  `MoneyErr` and `MoneyGen` the compile errors.

## Math functions

- **Abs, Sgn, Int, Fix, Round and Sqr** are worked out by the compiler (`CodeGen.GenNumberFn`), because the
  type of the result follows the argument's. The library (`Math.bas`, `Conversion.bas`) declares them only for
  their names and parameters; there each calls itself, which is the compiler's own code.
- **Int, Fix and Round without decimals** of a Single or Double (`FloatWhole`, `FloatHalfEven`) add and take away
  2^52: LLVM's `floor`, `trunc` and `roundeven` are library calls on processors without SSE4.1. Abs and Sqr
  are one instruction each.
- **Round with decimals** (`Runtime.RoundFloat`) rounds the digits that CStr shows (`DoubleDigits`) and reads the
  result back as text is read, so it is the nearest value; `CurRound` does Currency in whole numbers.
- **Exp, Log, `^`, Sin, Cos, Tan and Atn** (`std-lib/MathCore.bas`) use no floating-point arithmetic for the
  result, only whole numbers, so every system gives the same bits. Each works in up to three steps:
  1. in 62 bits, with a known largest error. When both ends of what is then possible round to the same Double,
     that is the nearest one; this settles about 19 of 20 results;
  2. in 124 bits (pairs of 62), which settles practically all others;
  3. Exp, Log and `^` only: in big numbers of 270 bits, then 540 and so on until one Double is left. So they are
     always the nearest. Sin, Cos, Tan and Atn stop at step 2: the result is the nearest Double unless the true
     value is closer than about 2^-50 of a last bit to halfway, which no test has met.
- **How:** tables cut the argument down to a small rest, for which a short series is enough. `ln x` = tables for
  `M * P * Q` = 1 + z (z below 2^-11.9, exact); `e^x` = 2^k * e^(i/64) * e^(j/4096) * e^w; sin and cos of
  i/64 + w; atn of i/64 and a quotient. The tables are made at first use from big numbers (less than a
  millisecond), by any thread, and never change after that. Angles are reduced with 310 bits of 2/pi, so
  those up to 2^63 are exact too.
- **`^`** (`Power`): the rules and the exact cases first. A power that is a whole number of up to 62 bits times
  a power of two is worked out exactly, after taking whole square roots for exponents such as 0.25: only
  such powers can lie exactly halfway, and step 3 would never end for them. `x ^ 2` is `x * x`.
  Two cases are made in place: `x ^ 2` with the 2 written so is a multiplication, and 2, 4, 8, 16, 64 or 256 `^` a whole number is
  `MathCore.TwoTo`, which writes the exponent. So a program that only squares or shifts does not carry `Power` and its tables.
  30 million: `x ^ 2` 150 to 45 ms, `2 ^ n` 540 to 110 ms.
- **`^` in constants and `#If` lines** (`SoftFloat.SfPower`) is a second implementation, in the compiler's own
  numbers of 15-bit limbs. Both give the nearest Double, so the same bits.
- **For MathCore the compiler has** `MulHigh`, `MulLow`, `ShiftLeft`, `ShiftRight` and `BitLength`
  (`CodeGen.EvalBits`), and leaves out the overflow tests of `+ - *` in that module.
- **Tested:** `tests/step5/NumFns.bas`, `Powers.bas` and `Circle.bas` are compiled by VB6 and by UBE (m100, m101 and
  m102, whose READMEs explain the lines that differ). All 6967 numbers of the last two were also checked with exact
  arithmetic, none was wrong. `tests/step5/powers/` holds over 4300 results known to the bit, among them powers exactly
  halfway or very near it, and over 800 constants. `NumUse` checks what VB6 does not have and Round with decimals,
  `MathThreads` eight threads that need the tables at the same moment, `NumErr`, `PowErr` and `PowGen` the
  compile errors. The steps were compared with each other over 20 million random numbers.

## Rnd, Randomize, Hex and Oct

- **Rnd and Randomize** are VB6's generator, so its sequences are VB6's. The seed is in the thread block
  (`TB_SEED`): each thread has its own sequence. For `Randomize` without a number the compiler calls
  `Runtime.RndSeedTimer`, which uses the local time of day (`SysTimeOfDay` of the system's own library).
- **Hex and Oct** are worked out by the compiler (`GenHex`), because the width follows the argument's type;
  `Runtime.StrFromBits` makes the digits.
- **Tested:** `tests/step5/Rnds.bas` (m103) and `HexOct.bas` (m104) are compiled by VB6 and by UBE: every line is the
  same. `HexUse` checks what VB6 does not have, and the sequences of threads.

## Variants

- **Storage:** 24 bytes, laid out as the Windows x64 VARIANT: the type word at +0, the value at +8. A variable,
  field, member or element holds them itself (`IsInline`), 8 bytes aligned. In an expression the value is the
  storage's address. The Variant owns what it holds: its own copy of a String, a counted object, its own array.
- **The rules are in std-lib** (`Variants.bas`): copy, free, `Let`, `Set`, and the value as each type. The compiler
  only makes the calls: `HoldVariant` puts any value into a temporary, `LetVariant` does the same for `=` (an object
  gives the value of its default member), `FromVariant` reads one as a typed value.
- **Assignment** makes the new value first, moves it in (`VarMove`) and frees the old one last, so `v = v` and a
  `Class_Terminate` that reads the variable are safe.
- **Default members:** the class info holds the procedure that gives the default value (+40, or null). A member is
  the default when the class file says `VB_UserMemId = 0`.
- **Parameters:** a ByVal Variant is the caller's temporary; the callee owns what it holds and frees it. A missing
  Optional Variant is the Error value &H80020004. A result is made in the caller's zeroed temporary.
- **Set** needs an object: error 424 for a Variant that holds none, everywhere (VB6 gives 13 for a class's Public
  variable, 424 for the rest). A `Property Let` with a Variant parameter gets the object itself, a Public Variant
  variable the object's default value (both as VB6).
- **TypeOf v Is Class** is False when v holds no object, error 91 for Nothing (as VB6).
- **CInt, CLng, CStr ...** accept an Error value (`CInt(CVErr(5))` is 5); an assignment gives error 13 (as VB6).
- **A String never set** gives error 13 as a Boolean, as "" does. (VB6: 5 and 13.)
- **Operators** are in std-lib's `VariantOps.bas`; the compiler gives the addresses of both operands and of a
  temporary for the result (`VariantBinary`), a typed operand put into a temporary Variant. Whole numbers are
  calculated in 64 bits and stored in the operands' type or the next wider one that holds the result; past the
  LongLongs a Double. An object as an operand is its default value (`ObjectOperator`).
- **Comparisons** are told which operand is typed (`TypedMark`), which decides between number and text
  (`vb6-lang/01-language.md`). Their value is a Boolean or Null. In a condition the comparisons joined by And and Or
  only test (`MarkTests`, `VarTest`): Null counts as False there anyway, and no Variant is made.
- **Select Case** compares as the operators do, so Null matches nothing (VB6: error 94 when the test value is typed).
- **For** with a Variant counter counts in the common type of start, end and step (`VarForStart`, `VarForNext`). The
  counter becomes wider when it must; beyond the LongLongs, the Currencies or the Doubles the loop ends.
- **Freeing:** a temporary with a number is not given to `VarFree`; the test is made in place.
- **Speed** (30 million rounds, VB6's native code = 1): whole numbers 0.36, Doubles 1.06, Variant For 0.37, text 0.61.
- **Tested:** `tests/step6/VarStore.bas` (m105) is compiled by VB6 and by UBE: every line is the same but the two
  differences named above. `VarUse` checks what VB6 does not have, when objects go, and that memory stays flat over
  200,000 rounds; `VarErrors` the compile errors; `ErrKeep` that the library's own error handling keeps the
  program's Err. For the operators `VarOps` (m106: every operator over every pair of 27 values) and `VarFlow` (m107) are
  compiled by VB6 too; they differ only where UBE does so on purpose (the READMEs of m106 and m107), and `VarCalc` checks
  LongLongs, Err and memory. Checked on Linux Mint too: the same output, and the Linux compiler reaches its fixed point.

## Arrays in Variants

- **Storage:** the type word is 8192 + the word of the elements, +8 holds the array's descriptor (0: no bounds yet), +16
  the elements' type info (of a class or a Type). A Type is the word 36, with its own copy at +8 and its type info at
  +16. The type info of a Type also holds its name, for `TypeName`.
- **The rules are in std-lib's `VariantArrays.bas`.** `v(i)` calls `VarElem`, which gives the address of the element: the
  Variant itself, or a view of a typed element that borrows it. `v(1)(2)` works out all indices from left to right,
  then looks the elements up (`VariantHolder`).
- **Storing** (`VarElemLet`, `VarElemSet`): the value is worked out first and converted to the type of the elements.
- **`F(1)`**, where F takes no arguments and gives an array or a Variant, is an element of the result (`IndexesResult`);
  so is `obj.Items(1)`. Storing into one would change only a copy, and is refused.
- **`Array(...)`** is made by the compiler (`GenArrayFn`): each value goes straight into its element.
- **Locks:** `VarMove`, `VarRedim` and `ArrErase` give error 10 while the array is locked, as for array variables.
- **Byte arrays and text:** `b = s`, `s = b`, `CStr(b)`, and the same through a Variant (`BytesFromStr`, `StrFromBytes`).
- **VarType, IsArray and their kin** take their argument ByRef and look at the caller's Variant (`VarSeen`), without a
  copy; of an array or a Type that an expression gives they get only the type.
- **Speed** (3 million elements, ms, VB6 / UBE): `n = v(k)` 78 / 80, `v(k) = k` 55 / 45, For Each 55 / 55 (Strings, 1
  million: 31 / 70), a million `Array(k, 2, 3)` 391 / 115.
- **An object in the Variant:** `v(1)` is then its default member (see "Late binding").
- **Tested:** `VarArr.bas` (m109) is compiled by VB6 and by UBE and differs only on purpose (the README of m109).
  `ArrUse` checks what VB6 does not have: Types in Variants, typed loop variables, every way out of a loop, when objects
  go, and that memory stays flat over 400,000 rounds. Checked on Linux Mint too.

## ByRef Variants

- **A reference** is what a ByRef Variant parameter gets for a variable of another type: 24 bytes in the caller's frame
  with the word 16384 + the variable's type word, the variable's address at +8 (an array variable's slot, a Type's
  storage) and at +16 the type info of its class, Type or elements. A Variant variable is given itself. The rules are in
  std-lib's `VariantRefs.bas`; the caller's part is `CodeGen.RefArg`.
- **Where references are:** only in a ByRef Variant parameter and in the array of a `ParamArray`. The compiler knows
  these names (`MayRef`): it reads them through `ViewOf` (one test of a bit; then `VarView`) and stores with `VarRefMove`
  and `VarRefSet`. No other code meets one: `VarCopy` of a reference copies the value, `VarFree` leaves it alone. Passing
  the parameter on passes the reference on, so there is never a reference to a reference.
- **`ParamArray`** (`CodeGen.ParamValues`): an array of Variants made for the call. A variable is a reference (16384 + 12
  for a Variant), anything else its value, moved in; a left-out argument is Missing.
- **Loop variables** may be elements and members (m111); their address is worked out again at every Next (`LoopVariable`).
- **For** with such a counter stores in the variable's type and ends as a typed For does (`VarRefForStart`,
  `VarRefForNext`).
- **`object = value` at run time** (`VarDefaultLet`): a class whose default member can be assigned to has a hidden
  procedure `$defaultlet` (`Parser.AddDefaultLet`), whose address is in the class info at +48. `v(1) = x`, where the
  element is an object, uses it too.
- **The value of a Property Let or Set** is always a copy, converted (`ArgValue`, as VB6), also for a ByRef parameter.
- **Events** may have Variant parameters; each handler gets its own copy of a ByVal one.
- **Tested:** `VarRef.bas` (m110) is compiled by VB6 and by UBE and differs only on purpose (the README of m110).
  `RefUse` checks default members through references, interfaces, events, threads and errors in the middle of a call, and
  that memory stays flat over 800,000 rounds. Checked on Linux Mint too.

## Types in Variants

`v.A` where v is a Variant is known only when the program runs: v may hold an object or a Type. The compiler calls `Records.LateVar`
with the address of the Variant; an object goes on to `LateCall`, a Type is dealt with in `Records.bas`.

- **The field names** of a Type are in a table, `udtn.<module>.<type>`: its address is in the type info at +24 (null for std-lib's
  Types; the info of its members starts at +32). `GenerateLate` writes the tables, and only the names that the program uses.
- **The memory** of a Type in a Variant has a header of 16 bytes with a count of its users (`Runtime.RecAlloc`, `RecShare`, `RecFree`).
- **In place:** `v.Inner.B = 5` and `v.List(2).S = x` change the Type that v holds. `CodeGen.LateInner` asks `LateVarRef` for a
  reference to each part on the way (a ByRef Variant), and only the last step reads or stores. When the arguments can call code,
  what v holds is kept until the statement ends (`VarHold`: a share of the Type, a lock on an array).
- **With v** keeps the Type or the object that v holds when the With starts (`GenWith`), so `v = 5` inside does no harm.
- **`LK_SAFE`** (`SafeVariant`): nothing can change v during the call, so the object need not be counted; a call through a Variant is as
  fast as one through an `Object`.
- **Tested:** `tests/reported/TypeInVariant` and `TypeLeak` (memory flat over 5000 rounds of half a megabyte).

## Library functions with Variants

- **The rule** (VB6's, m112): `Left(v, 2)` with a Variant gives a Variant, Null for Null; `Left$(v, 2)` gives a String,
  error 94 for Null. With a typed argument both give a typed result, as before. Which arguments count is in
  `CodeGen.VariantParams`.
- **Functions of text** (Left, Right, Mid, the Trims, UCase, LCase, Len, LenB, InStr): there is no second version of them.
  `TextForm` tests for Null and calls the ordinary function; the String in the Variant is given itself, anything else as
  its text (`VarText`), so `Mid(v, i, 1)` never copies the whole text. Whether an argument is a Variant is told before
  code is made (`GivesVariant`), because the call decides the result's type.
- **Functions of numbers** (Abs, Int, Fix, Round, Sgn) and Str, Hex, Oct and String: `VariantFn`, with std-lib's
  `VariantFns.bas`. An object counts as its default value everywhere (`VarPlain`).
- **ByRef Strings of std-lib** are ByRef only to save a copy. So any value may be given to one (`Left$(n, 1)`); the String
  a Variant holds is lent (`VarTextSlot`) unless an argument worked out later might change it (`ChangedLater`).
- **A missing argument handed on** counts as left out for the Length of Mid and the Number of Rnd and Randomize (as VB6).
- **The Mid statement, LSet and RSet** on a Variant make it a String first (m113). When it refers to a variable of another
  type than String: error 13.
- **IIf, Choose, Switch, Partition** are plain std-lib functions with ByRef Variants and ParamArrays.
- **IIf between two numbers** (Boolean, whole numbers up to 64 bits, Single, Double) needs no call (`CodeGen.GenIIf`). All three arguments are
  worked out, a variable last, as the function would see it. The result is a Variant as ever, but the chosen number is remembered beside it
  (`mChosen`): where a number or Boolean is wanted, `FromVariant` takes that, and `TakeChosen` does the same for And, Or, Xor, Eqv, Imp,
  comparisons of whole numbers and sums with a Double, where the result is the same value of the same type. Other sums stay with
  Variants, because they grow to a larger type instead of overflowing. LLVM then drops the Variant. 30 million IIf in a sum: 1150 to
  1270 ms before, 370 to 460 ms now. Tested: `tests/step6/IIfUse.bas`.
- **Join** takes a `String()` itself; any other array goes through `JoinAny`.
- **Speed** (3 million calls, ms, VB6 / UBE, start included): Mid 260 / 490, Len 145 / 155, IsNull 110 / 97, IIf 260 / 148,
  Abs 125 / 158, InStr 262 / 480, UCase 795 / 710, Str 620 / 860. The slower ones spend it on new Strings and in the search.
- **Tested:** `VarFns.bas` (m112: 26 values through 66 calls) and `MidVar.bas` (m113) are compiled by VB6 and by UBE and
  differ only on purpose (their READMEs). `FnUse` checks arguments that change, references handed on, missing arguments and
  LongLongs, and that memory stays flat over 100,000 rounds. Checked on Linux Mint too.

## For Each

`GenForEach` works out the array once. A variable, or a Variant that holds an array, is read in place and locked for the
loop; an array that is a value is kept in a slot of the procedure. As the array cannot change, the address of the next
element and the number left are kept in two slots. The loop variable is a Variant (`VarEachLet`) or a variable of the
elements' own type (`StoreEach`); after the last element it is Empty, or what a new variable of its type is.

Every way out lets the array go: the end, `Exit For`, `Exit Do` and `GoTo` (`LeavePath`), `Resume label`
(`GenResumeLabels`) and the end of the procedure. In a procedure with `GoSub`, `Resume label` does not: the loop may still
be running, further up. There the array stays locked until the loop runs again or the procedure ends.

For Each over a Collection (`GenEachItem`) holds an enumerator (`CollectionEnum`), which holds the Collection and its place
in it: the item that comes next. So setting the variable to another Collection in the loop changes nothing for the loop (VB6
then stops). For another object, an `Object` or a Variant that holds one, `Late.EachOver` asks the member with
`VB_UserMemId = -4` for its enumerator (`StartItems`). Of a Variant the loop finds out at its start whether it goes over an
array or an object. A typed object whose class has no such member is refused when compiled.

## Collection

`std-lib/Collection.cls` is thin; `Collections.bas` does the work, on a record. An item is a node: its Variant, its links to the
item before and after it, and the sort key of its key. The addresses of the nodes are also in blocks of 512, with the number
of items before each block, so `c(i)`, `Remove` and `Add` with Before or After cost nearly the same at any place and size; a
shift that is not yet written out makes a queue (`Add`, `Remove 1`) cheap. Keys are in a hash table by their text sort key
(`TextOrder.TextKey`), which is equal exactly when `StrComp(a, b, vbTextCompare)` is 0; the order of the
first key's locale stays. Nodes come from chunks of their own, so a For Each runs through memory in order.
Reading writes nothing, so threads may read one Collection together (the list of running loops has a lock).
A Collection that has ended points at an empty record all of them share, not at freed memory: at the end of a program objects may still ask one.

`tests/step7/Coll` against VB6 (m120): VB6's values and errors, with these differences: `Count` is a LongLong, `Set v = c(1)` of
an item that is no object is error 424 (VB6 13), and the loop above. `CollMix` checks random changes against a plain list,
and eight threads reading. Speed (VB6 / UBE, ms): 200,000 `Add` with a key 3431 / 150, `c(key)` 1172 / 135, `c(i)` in the middle,
5,000 times, 1212 / 1, a queue of 2 million 400 / 407, For Each over 6 million 86 / 56. A program with a Collection is about
150 KB.

## Text without case

`Option Compare Text`, the Compare arguments and Collection keys use two sets of rules, as VB6 (`10-strings.md`).

- **Order** (`=`, `<`, Select Case, StrComp, keys): `TextOrder.bas`, on tables made from Windows' own sort keys. A sort key
  has the letters, then the accents (from the end in French), then kana size, then hyphens and
  apostrophes with their places. `TextCompareIn` compares letter by letter without making keys. `TextData.bas` has the default
  order and what 43 other orders change in it; the Chinese, Japanese and Korean ones are asked of
  Windows, and on Linux are in `lin-lib/TextAsia.bas` (about 200 KB, only in programs that compare without case).
- **The tables** come from `tools/collation-table/` (on this PC, not in Git: `/tools/` is ignored), which finds each language's
  joined letters by trying every pair and triple. `tests/step7/TextKeys` compares StrComp with Windows' keys in all
  72 orders: 0 of 21.6 million random texts wrong. What stays different: private-use characters and archaic Korean letters
  with signs, and on Linux the alternate orders of Chinese and its neighbours (by strokes, radicals, sounds), which are the usual one.
- **Search** (InStr, InStrRev, Replace, Split, Filter, Like): `Searches.bas`, on the lowercased texts with VB6's ligature tables.
  InStr, InStrRev and Like see the letters inside a ligature, Replace and Split only whole ones (measured in m118).
- **Size:** the compiler calls the binary twins (`InStrBinary` ...) when no Compare can be other than 0, so the tables come only
  into programs that use them: 38 KB with a binary search, 69 KB with a text search, 107 KB with a text comparison.
- **Speed** (VB6 / UBE, seconds for a million): StrComp of different texts 0.10 / 0.06, equal ones 0.27 / 0.17, InStr 0.43 / 0.19,
  Replace 1.0 / 0.4; binary InStr 0.05 / 0.08.

`TextFind` and `TextVars` are compiled by VB6 too (m118, m119). Two results differ on purpose: `Filter` of an empty array
gives an empty array (VB6: error 9), and a Boolean compares as True or False in English, whatever the locale.

## Decimal

- **Storage:** 16 bytes, aligned to 8, an `i128` in LLVM: a value like Currency, not an address. The bytes are those
  a Variant holds (scale at +2, sign at +3, upper 32 bits at +4, lower 64 at +8) with a type word of 0; going into a
  Variant only sets the 14. `As Decimal` is allowed wherever another number type is, also for a Const.
- **Arithmetic** is in std-lib's `Decimals.bas`, in pieces of 31 bits, so that no step can overflow. The exact result
  is made first and rounded once, half to even (`Fit`). Numbers that fit 63 bits take short ways; dividing by a
  constant power of ten multiplies by its reciprocal.
- **Constants** are text "N|S", N / 10^S; the `Dc` functions of `SoftFloat.bas` calculate them, since the VB6 seed must
  give the same results as the compiler built from it.
- **Mixed types:** Decimal with any number or text gives a Decimal for `+ - * /`. `^` is a Double; `\`, `Mod` and the
  logical operators work in LongLong. Dividing by zero is always error 11. A comparison with a Double is made in
  Doubles, with a Single in Singles, with anything else exactly.
- **Declare:** a Decimal goes ByRef only; ByVal and as a result it is a compile error.
- **Speed** (3 million rounds, VB6 = 1): small sums 1.1, large sums 3, products 0.75 to 1.3, quotients 1.9 to 2.6.
- **Tested:** `VarDec.bas` (m108) is compiled by VB6 and by UBE and differs only on purpose (the README of m108). 6,000
  random pairs were checked with exact arithmetic (`+ - * /`, comparison, to Double): none wrong. `DecUse` checks
  `As Decimal` itself. Checked on Linux Mint too.

## Long128

- **Storage:** an `i128` in LLVM. A variable, a member of a Type and a field of a class are at a multiple of 16, as C's `__int128`;
  but in a Variant the value is at +8, so every load and store says `align 8`.
- **In the compiler:** `+ -`, the logical operators, comparisons and the way from and to the smaller whole numbers are written in place.
  LLVM would call a library for products, quotients and floating point, which UBE programs do not have: those are std-lib's
  `Long128s.bas`. In that module `+ - *` are not tested for overflow, and `ShiftLeft` and `ShiftRight` take a Long128.
- **Quotients** use the processor's 128 by 64 bit division (Asm): one or two of them, or one with the divisor's upper 64 bits and a
  correction by one.
- **Constants** are decimal text as all others (`BitsOp` works on 128 bits when a value needs them).
- **Tested** in `tests/step7/long128`: 4,000 random sums that another program worked out, typed and in Variants, and all
  conversions, loops, files, arrays, threads and classes. Checked on Linux Mint too.

## Late binding

A member of an `Object`, or of an object in a Variant, is found by its name when the program runs. The rules are VB6's (m131,
m132), in std-lib's `Late.bas`.

- **`Object`** is a class of std-lib without members (`Object.cls`), so every rule for class types holds for it. A variable of it
  holds the start of the object (`HeldObject`: `@ube.ident`); from it to a class goes through `ObjCast`. `IUnknown` is the same
  type.
- **The table of a class** (class info +56, layout at the top of `Late.bas`) has a record for each member that some place in the
  program calls by name, sorted by the hash of the name. Every module's CodeGen notes the names it uses (`LateNames`); after all
  modules `GenerateLate` writes `late.ll` with the tables, so nobody pays for members that are never called so. `CallByName`
  puts in all members. Default members and enumerators are always there. When no name is used at all, `entry.ll` holds empty
  tables.
- **An adapter** for each such Sub, Function, Get, Let, Set or Public variable (`LateAdapter`) takes a list of addresses of
  Variants (0: left out), gives the member the types it wants, and puts the result into a Variant. ByVal values are
  converted as by an assignment, ByRef ones must have just the type (error 13, as VB6). A default of an Optional is worked out in
  the adapter.
- **A place that calls** (`GenLate`) has a record of its own: name, hash, and the member found last. `LateCall` compares the class
  of that member with the object's and searches only when they differ. It is one address, so threads need no lock.
- **Arguments:** a variable goes as a reference (see "ByRef Variants"), anything else as a temporary, which the adapter may
  empty. `PlaceArgs` puts named and left-out ones in the parameters' order and makes the array of a ParamArray.
- **`o.P(1)` where P takes no arguments** goes on to the result: an object's default member, or an array's element.
  `o.P = x` without a Let goes to the default member of the object that P gives.
- **`v(1)`** (`VarElem`) looks at what the Variant holds. Whole numbers are passed as LongLongs with a byte for the type
  of each; other indices as a list of Variants (`VarElemAny`). What a default member gives is kept in a temporary. A store into an
  array inside such a temporary would be lost, so it is error 451 (`mInCopy`).
- **ByRef between two object types** (`ObjectPair`, `CastSlot`): any two, as in VB6 (m173). The callee gets a slot of its own with the object as
  the parameter's type (error 13 if it is not one), and `ObjBack` puts back what it left there: error 13 if that does not fit the variable, which
  then keeps its object. After an error in the call nothing is put back. Tested: `tests/step6/byref`, the same lines as VB6 but `f((o))`, which
  passes the object (VB6 asks for its default member: error 438).
- **Differs from VB6 on purpose:** a ByRef parameter takes a Variant that holds a value of its type (VB6: error 13); a missing
  argument beside named ones is error 449 (450); `o.F(1)` takes an element of an array that F gives (451); `v(2) = x` reaches the
  item's default member (438); For Each over something without items is 13, 91 or 438 (always 92); CallByName keeps the
  text and source of the error, and VbLet without a value is 449 (446).
- **A member used in a way it does not have** (a Get of a method, a call of a property, a Set without one): 438 for the library's classes, 450 for
  the program's, as in VB6 (vb6-lang's m184). `LF_LIBRARY` in the table says whose it is. A required argument
  left out is 450 and 449.
- **Names that VB6's library lets be unknown** (vb6-lang's m186): `Form`, `MDIForm`, `Control`, `VBControlExtender`, `AmbientProperties`, `Collection`,
  `ErrObject`, `StdFont` and `StdPicture` (CodeGen.IsOpen): a member that they do not have is looked for when the program runs, else error 438. So are the hidden
  `AddItem`, `RemoveItem` and `Clear` of every control (IsForAll). `o.[_Default]` is the default member (Compilation.FindSlotFor), `VB.Global.X` is `VB.X`.
- **Read-only properties of forms, controls, App, Screen and Printer** (vb6-lang's m185): 383, or 382 for one that only the design sets; one that gives an
  object passes a Let on to that object (`o.Controls(1) = 5` sets the default property of a control; `x.Parent = 1` is 438). Read: 393 or 394 for what only the form file knows (`Timer.Left`, `ClientHeight`); 385 without its
  index, or with one for a property that has none (`LF_OWN`; `Late.NeedIndex` has the two texts of VB6).
  A std-lib class says which with `Attribute VB_Ext_KEY = "Fixed", "Name Name ..."` (382, 393) and `"Unread"` (383, 394); the first also marks it and
  what extends it as such a class. `CodeGen.AddRefusals` puts one record per error and name (`Refusal`, without an adapter) where the use would be, only for the
  names that the program calls late. Differs from VB6 on purpose: `LinkMode` of a form and `Shortcut` of a menu can be set.
  The record of such a use holds the property's name, for VB6's message ("'hWnd' property is read-only"); CallByName gives the general text, as VB6.
- **Errors of single members** (m186): two more notes, of a class or, as `Attribute Count.VB_Ext_KEY = ...`, of one member. `"Index"`: the error of an index too many
  (`CodeGen.TooMany`; in the flags of the use, times `LF_TOOMANY`): 450 for Forms, Printers, control arrays and pictures, 344 for `Controls(1, 2)`, 1 where it
  counts for nothing (the properties of a font, read). Without the note it is 385 for a property of VB6's own objects, unless that gives an object, which gets the
  index; and 344 instead of 385 where the property is used as the default one (`Text1(1)`, `o(1)`). `"Let"`: the error of a Let of just this property (380
  `Forms.Count = 1`, 450 `Err.LastDllError = 1`). A Sub of those objects has no value: `v = F.Hide` is 438 (`LF_NOTHING`). An object that is no picture is 481 for a property
  that takes one (`LateObjectOr`), an unknown name of Ambient 445. All of it stands in the tables of late members, so a program without late calls holds nothing of it.
  `Screen.ActiveControl` is Nothing while the form is minimized. A program with late calls grew by 2 KB for all this.
  Left as they are, because VB6 has no rule there or the answer is worse:
  - `Printers`: VB6 lets every use of its Item but `Printers(n)` fail in another way than those of `Forms` (450, 383); here they are as for `Forms` (438).
  - CallByName with VbLet, an index and a property of a UserControl of the program without a Let: 451, as for every other class of the program (VB6 450 for this one).
    The same with more arguments than a control array or Licenses take: 450 (438).
  - `F.Controls.Item` alone on a line 438 (450, but 438 with arguments and for Forms), `Set F.Controls.Item = x` 438 (13), `col.Count 1, 2` 451 (450), `Set Text1(1) = x`
    385 (344): VB6 answers these differently from object to object.
  - `col.Add x, 2` with a number as the key: 13, as VB6 gives it early bound (late 457, which means something else).
  - `hPal` of a picture is 0 and takes any number (VB6: automation error for a picture without a palette, which all are here).
  - `Shortcut` of a menu can be read and set, on purpose; so can `LinkMode` of a form.
  - Texts: 343 and 387 by CallByName and `Err.Number = 1` have the text of the error, not "Application-defined or object-defined error".
- **A Let of an object by name** gives the member the object when its Let takes one (`LF_OBJECT`: `Image1.Picture = p`, a Variant of a class of the
  program), and else the value of its default member (`LetsObject`, `InvokeValue`). Another program's object gets the object, as from VB6.
- **Not yet:** `CallNew` of a member found by name.
- **Tested** in `tests/step8`: `LateCalls` and vb6-lang's m132 are compiled by VB6 and by UBE and differ only as named above.
  `LateUse` checks objects that come and go, errors in the middle of the arguments, With, For Each, interfaces, objects in arrays in
  Variants and threads that share a place that calls; `errors/` the compile errors.

## Type libraries

`TypeLibrary.cls` reads the file format ("MSFT") itself, so that a program with references builds on any system. The file:

- **Header:** +8 place of the GUID, +0x10 language, +0x14 flags (low 4 bits: the system, 1 = 32 bits, 3 = 64; 0x100: one more number after
  the types' offsets), +0x18 version, +0x1C flags, +0x20 how many types, +0x24 help string, +0x2C help context, +0x38 name, +0x3C help
  file. From 0x54 the types' offsets, then 15 segments {offset, length, -1, 15}.
- **A type** (100 bytes): +0 kind (low 4 bits), +4 its members, +0x18 functions and variables, +0x2C GUID, +0x30 flags, +0x34 name, +0x38
  version, +0x4C interfaces and table size, +0x50 size, +0x54 base or first interface.
- **A function:** a size word, result, flags, place in the table (lowest bit is a mark), a word of bits (kind 0-2, invoke 3-6, calling
  convention 8-11, 0x1000 defaults follow, 0x2000 the entry is a number), parameters, how many optional; then what it has besides, the
  defaults, and the parameters of 12 bytes at the record's end. After all records: the numbers, names and places of the members.
- **Values:** a negative constant holds it (type in bits 26-30), else it is a place in the data segment. A type word below 0 is a simple
  type, else a place in the table of descriptions. A reference with low bits set is to another library (by GUID or by index).
- In a 32-bit library the places in the tables are half of what they are in 64 bits.

`TypeLibWriter.cls` writes such files, byte for byte as Windows' CreateTypeLib2 does (`tests/step8/typelib/write.sh`). What it had to find out:

- **Header:** +0x14 is 0x40 + system, +0x10 more with a help file; +0x30 how many names, +0x34 their letters together, +0x4C the reference
  to IDispatch or -1, +0x50 how many imported types. Order in the file: types, GUID hash, GUIDs, references, imports, files, name hash,
  names, texts, descriptions, arrays, values, then the parts. An empty segment has place -1. Padding is "W" up to 4 bytes; a text takes at
  least 8.
- **Name** (12 bytes + text): owner type, next in the chain, length, marks, hash. Owner: the first type that has it as type, constant,
  field or function; -1 for the library and parameters. Marks: 0x20 usable without its type, 0x08 a type, 0x10 only one meaning (never for
  a function, cleared by a second use). Hash: start 0x0DEADBEE; h = h * 37 + letter in 32 bits; the rest of h / 65599, low 16 bits; 128
  chains by the low 7 bits, newest first. Letters folded: upper case, no accents, W = V, Y = U, "/" = 0. Names are the same when only case
  differs.
- **GUID** (24 bytes): the GUID, owner (a type's place, import + 1, file + 2, -2 the library), next. 32 chains: xor of its eight words, low 5 bits.
- **Import:** number, 1 (by GUID), kind in the top byte; file; GUID. **File:** GUID, language, version, length * 4 + system, name.
- **Type:** +0 = kind, 0x10 dual, 0x20, largest alignment allowed << 6 (4; our records 8), alignment << 11, number << 16. +0x54 and +0x58: a
  dual interface IDispatch and 0x00070002, an interface on IUnknown 0x00030001, a dispatch interface -1 and 0, an alias its description and
  size. +0x4C high: (inherited + own functions) * 8.
- **Description:** the high word is a short form: the VT, 0x4000 pointer to, 0x2000 array of, both for *SA; 0x7FFF with a user type in it (an
  Enum counts as Long), 0x7FFE for all else. INT 0x8003, UINT 0x8013, void 0x8000. Each different one once; arrays not shared.
- **Function:** beside its place the size of a 32-bit FUNCDESC: 52 + 16 a parameter + 8 each pointer or SAFEARRAY + 12 + 8 a dimension each
  fixed array + 24 each default. Bits: 0x4000 has a [retval]; the high word links the functions of one property in a ring. ParamArray:
  optional count -1. A variable: 36 + the same, a constant 52.
- **Values:** in the word itself: Byte, Integer, Boolean, Nothing, Long 0 to 0x3FFFFFF; negative Longs and all else in the data segment, once.
- Names with letters outside code page 1252 become uXXXX (Windows refuses them); such letters in texts become "?".

Checked with `tests/step8/typelib`: what Windows says of 553 registered libraries and what the reader says are the same 482,933 lines.

## References

`Reference=` lines of a project (`ComTypes.cls`). The compiler writes UBE source for what the program names, and compiles it like
std-lib. `-keep` writes that source to `<output>.references.txt`; `-whole` makes it for everything in the libraries.

- **Finding the library:** the registry by its GUID (same major version, the wanted or the newest minor one, the 64-bit file before the
  32-bit one), the path of the line, the same file name beside the project. One that is not found is a warning.
- **Modules** have names no program can write, `^Lib^Type`; messages show `Lib.Type`. They are the last level of every lookup, after
  std-lib, in the order of the lines (`Compilation.Levels`); `Lib.Name` is only that library's.
- **What is written:** enums and constants; records without texts; Declares for modules of functions; classes for interfaces and
  coclasses, with the members whose names occur in the program. A name twice in a library: the first one counts, the later Enum gets a
  module of its own.
- **A class** has no table: `$ci` with size -2 holds the interface's and the class's GUID. A variable of it holds the COM pointer. A member
  is a UBE procedure that calls the object's table with `ComCall`, or by number (`ComById`) for an interface that has no table. `ComArg` and
  its kin turn texts, Variants and arrays; numbers, records and objects go as they are. `ComFail` raises what the object says went wrong.
- **From one class to another:** same interface, same pointer; else `ObjAsk` (QueryInterface, error 13).
- **Types:** unsigned numbers become the signed ones of the same size, pointers to pointers LongPtr, stdole's interfaces Object. A member
  with something else (a union, a record with texts in it) is left out.
- **Application objects** (flags 1 and 8 of a coclass): a `PerThread ... As New` variable with the class's name, and its members once more in
  a standard module.
- **Events:** the class gets `Event` lines from the default source interface, when that is called by number. A WithEvents variable has the
  table `$ev` {how many, the interface's GUID, {number, record for Late}...}. `SysCom.ComSinkSet` makes a sink with it, a small COM object
  that knows the handlers' object without holding it, and connects it (old one out first, as VB6). The sink's Invoke turns the arguments as
  `ComInvoke` does and calls the handler through a late-binding adapter. An error no handler handles ends the program.
- **Implements:** `WriteFace` writes two modules: `^Lib^IFoo!`, an ordinary class with the members, which the class is checked against as
  always, and `^Lib^IFoo!@` with one function per place in COM's table, which turns the arguments and calls the member. `$ci` of the
  first has size -3 and the finished table. `ComQuery` gives a small object with that table (`FaceNew`), which holds the real one; asked for
  IUnknown it gives the real one, so the identity is right. `ObjCast` finds the program's object behind it (`SysComInner`). Calls by number
  go through the registered library (DispInvoke).
- **Linux:** everything compiles; New gives error 429.
- **Not yet:** events of an interface that is called through its table; For Each over an object without IDispatch; `Lib.Module.Function`.
- **Tested:** `tests/step8/reference` (its README). All 415 libraries registered on the owner's PC compile with `-whole`.

## COM

Objects of other programs (Windows), called by name, and the program's objects as other programs see them. All of it is in
win-lib's `SysCom.bas`; lin-lib has a module with the same procedures that gives VB6's errors. The rules are VB6's (m133).

- **Telling them apart:** every vtable starts with the seven members of IUnknown and IDispatch, as COM wants. An object whose
  vtable has another Release than UBE's is a foreign one (`ObjForeign`). `@ube.ident`, `@ube.addref` and `@ube.release` test
  it, and so do the few places in std-lib that look into an object: `ObjCast` (a foreign object is only an `Object`), `Late`,
  `VarDefault`, `VarTypeText`, SyncLock (error 13).
- **What a program pays:** `ComLevel` 0, when nothing in it can meet a foreign object: the slots are null, the tests are not there (nor what only they lead
  to: `CodeGen.GenIf`), and `SysCom` is left out. 1, when a Declare has `As Any`: the tests. 2: also every member of its classes and of Collection is in the
  tables of late binding, because other programs may ask for any.
- **How the compiler knows:** from the program's own code before anything is made (`Compilation.LookForCom`: CreateObject, GetObject, ObjPtr, a Declare with
  objects or Variants, type libraries), and from the library by what of it goes into the program (`CodeGen.NeedCom`): a procedure that asks an object for an
  interface (`ComCall` with slot 0, outside `SysCom`), or that has the mark `If [@Others](0) Then Exit Function` (always False). The mark is in `SysComQuery`
  and in all of `OleAut` that gets objects of other programs. When such a procedure turns up at a lower level, `Driver.Compile` makes the program again with
  level 2 (`TakeCom`). So a new class of the library needs no list; a new procedure that gets foreign objects in another way needs the mark.
  Making the code changes the nodes of the program (`CodeGen.WriteDefault`, `LoadOfElement` and others put statements right), so `SourceModule` notes
  each change from `KeepNodes` on, and `PutBack` undoes them before the second time. Tested by `tests/step8/sources/plain/Twice.ube`.
  `[@Handled]("@FACES", "")`: the program knows interfaces of a type library, or is a component.
- **Calling out** (`SysComCall`): IDispatch from the object, GetIDsOfNames with the names as they are written (JScript tells `name` from
  `Name`), Invoke with the kind of use VB6 gives. The result is asked for only when it is used. A Let the object does not
  have, with arguments, goes to the default member of what it gives.
- **Values:** a Variant and a VARIANT have the same layout and words. `Outward` and `Homeward` turn a String into a BSTR and back,
  and an array into a SAFEARRAY and back (a copy). Types VB has no name for become the next wider one: SByte Integer, UShort Long,
  UInteger LongLong, ULong LongLong or Decimal. A Type or Long128 is error 458.
- **ByRef arguments:** a number variable is given itself; a String, Variant or array goes through a copy beside the argument, and the
  variable is changed only when the callee changed that (`ArgOut`, `ArgBack`).
- **Errors:** what the callee tells in EXCEPINFO, with its text, source and help; its number is kept unless it is one of VB's. Else VB's number for the
  HRESULT (`NumberOf`), or the HRESULT itself with Windows' text.
- **Being called** (`ComIds`, `ComInvoke`): a member's number is its place in the class's table + 1; 0 is the default member, -4 the
  enumerator. The arguments become what a place that calls gives `Late` (`LateServe`), ByRef ones with a place beside them. An
  error goes back as EXCEPINFO with &H800A0000 + its number. These functions are `AddressOf` thunks, so any thread may call them.
- **For Each** both ways: a `CollectionEnum` holds the IEnumVARIANT of a foreign object; a Collection's enumerator gives COM an
  IEnumVARIANT of its own (`NewEnum`). A class whose enumerator hands on another object's (`Set NewEnum = d.[_NewEnum]`) works too.
- **CreateObject and GetObject:** first the program's own classes (`Project.Class`, on both systems: `@ube.classes`), then COM.
- **Threads:** the first thread is a single-threaded apartment, as VB6's and as windows need; so is each thread that `CallNew` started once it has a form (or a document of `Printer`) and uses COM, whichever comes first (`SysCross.HomeApart`). All others share the free one.
  Why: a thread of the free apartment sleeps in a call to another program without taking messages. The events and calls that come meanwhile arrive on a thread of COM's, which carries them to the form's thread, and that one sleeps: nobody goes on. In an apartment of its own they come to the thread itself, while it waits.
  While such a thread, or the first one, waits for another program, it serves the calls of other threads to its forms too (`SysWaits.FilterPending`): a class that was connected before the form came still gets its events on a thread of COM's, and what it does with the form is carried.
  **What is stored where others can get at it is free** (owner, 2027-01-02: what is Public must work on every thread, and last as long as the program or until it is let go). An object that such a thread gets is its own as long as only variables of its procedures hold it; those calls take the short way.
  When it is stored in a module-level or Static variable, a field, an element of an array, a member of a Type, a ByRef parameter, a Collection, or is the result of the thread, the object of the free apartment takes its place (`CodeGen.OthersReach`, `Runtime.ObjFree`, `SysCross.KeepFree`): others use it while the thread computes
  and after its end. The thread itself then reaches it through `NearOf`, three to four times as long per call. Only programs whose threads can have forms have this code, and only where the value can be of another program (Variant, Object, a class of a type library).
  A `Scripting.Dictionary` gets the free one too, since it keeps what it is given (`SysCom.ArgKept`). Other components in a DLL or OCX get the thread's own: they may call it, and COM would refuse the free one there.
  Not so: `WithEvents` variables, whose events must come to the thread that Set them, and the objects of the first thread: others wait for it while it computes, as in VB6, and it lasts as long as the program.
  Nor what another program writes into a ByRef argument, and the variable of a For Each loop: when that is a shared variable, the object in it belongs to the thread until it is stored with Set.
  (To make every object free where it comes from was tried first, branch `parked-keepfree`: each conversion gave a pointer of the thread's own again, and every call of the thread took the long way.)
  COM is made ready at the first CreateObject or GetObject, or before Main when the program declares something of a library that may need
  it (`ComAtStart`). COM lets an object of another program be used only in the apartment that got it; the programmer need not know
  (see "Objects of other programs on every thread"). At the end of
  the program the first thread leaves COM, so that a server that was started for it ends too.
- **Objects of other programs on every thread** (Windows, `win-lib/SysCross.bas`). Only a call that COM refuses costs something: programs with one thread have nothing of this, and a call on the right thread does not look.
  - COM answers RPC_E_WRONG_THREAD before anything is sent. Then `NearOf` asks each apartment of the program, through its `IContextCallback`, to marshal the object, and the call is made again with what arrives (`SysCom.Near`, for members of a type library `ComNear`,
    which `ComTypes.WriteBody` writes behind the call). That goes for the object and for objects among the arguments, also for `Is`, `TypeOf`, `TypeName`, `Set` to a typed variable and `WithEvents`. What was made is let go after the call: making it costs little beside a call to
    another program (measured: about the same time with and without), and a list of them would keep objects alive.
  - The free apartment is asked first and answers at once. A thread with windows, and the first thread, answer only while they wait or take messages. So that the first thread does so without a form, it is a home too once it waits (`Carry.ComDoor`, `CallDoor`).
  - Arguments of `CallNew` are marshalled by the thread that starts the new one (`GiveArgs`, `TakeArgs`), so it may compute or end at once.
  - What makes proxies for an ActiveX EXE without the registry (`SysProxy`) must be registered once in each apartment, and COM finds it only for threads that called CoInitializeEx: those of the free apartment do so in such a program (`TB_COM` + 4), and undo it before they get windows.
  - Tested in `tests/step8/across`.
- **Differs from VB6 on purpose:** a script's `catch` gets the error of the program's object (in VB6 it goes past the script); the texts of
  errors given to others are English.
- **TypeName** of an object of another UBE program: `ComQuery` answers a question of UBE's own (IID_UBENAME) with the class's name. Others get a
  description of a class only from a component (next).
- **Tested** in `tests/step8`: `ComCalls` is compiled by VB6 and by UBE (m133). `ComUse` checks objects that come and go on both sides,
  arrays of all types, VBScript and JScript as callers (`ScriptHost.bas` runs the engines), Declares with objects, WMI, threads; with `mem`
  it repeats that 3000 times.

## Components

An ActiveX DLL (Type=OleDll): `Name.dll` on Windows, `Name.so` on Linux, with the same functions, the same tables and the same type library. Nearly all of what others need is UBE source that the compiler writes itself; the code generator has
only small additions.

- **Twice:** `Driver.ReadProgram` reads the program; `ComServer.Describe` makes a type library of its exposed classes, with their events,
  Enums and Types, and writes modules in UBE; then `ReadProgram` runs again with these and with what `ComTypes` makes of that library, as of a
  foreign one. (`-keep` writes all of it to `<output>.references.txt`.)
- **Names:** `^=^Foo` is the program's own Foo, `^+^Foo` what the library calls Foo. Users of the DLL see `^+^Foo`; its interface is
  implemented by `^=^Foo` itself through the thunks that Implements of a foreign interface has (`^+^Foo!@`). So a call from outside becomes an
  ordinary call of the class.
- **GUIDs** follow from names (MD5, version 3): they are the same at every build, on every PC. That of an interface comes from its members and
  their types, and from those of the component's classes and Types that they hand over: it changes whenever a caller would have to be compiled again.
- **An older component** (`CompatibleEXE32=` with `CompatibleMode=` 1 or 2; `OldLibrary.cls`): `Driver.KeepOlder` describes the component twice, and the
  second time with what the older file's type library says. The GUIDs of the library, its classes, Enums and Types stay in both modes, and so
  does that of an interface with the same members, in whatever order the source has them. One with more members begins with the older members, at their
  places and with their numbers, and gets a new GUID. In mode 2 it also answers to the older ones: the library names them as aliases (`Foo___v0`, as
  VB6), `SysServe` gets them in its table (`KeepFormer`), and the version goes up (1.0, 1.1). A member that is gone or has other parameters breaks the interface, and
  with it those that hand over its objects: a new GUID, a warning that says why, version 2.0. Clients of a broken class get error 430, those of the
  other classes go on. In mode 1 a missing file is no warning: VB6 writes that mode into every new project.
- **Across processes** both sides must go by one description: a client takes that of the EXE itself (`SysProxy.ProxiesFrom`), not the one it was compiled with.
- **What COM has no form for** (fixed-length strings, Long128, classes that others do not see) is a
  warning, and that member is left out.
- **Types** with texts, Variants, objects or dynamic arrays (`RK_RICH`): the members have the same places on both sides, only what they hold
  differs. `ComTypes.WriteTurners` writes two procedures for each, `^lib^@in_T` and `^lib^@out_T`, which take the members over one by one; a call
  gets a buffer in COM's form. This works for the Types of other makers' libraries too.
- **Descriptions:** VB_Description, VB_HelpID and VB_MemberFlags of a class and its members go into the library (`SourceModule.AddNote`). A class
  lists the component's own classes that it implements.
- **An object that goes out** is a small object with the interface's table (`FaceNew`), which holds the real one. Asked for IDispatch it gives
  this one, with the library's numbers, never those of `ComInvoke`.
- **An object that comes in** for a parameter As Foo may be anybody's. If it is not the component's own, a stand-in is made: `^+^Foo~`
  implements `^=^Foo` and hands every call on. Only variables of a class ever hold a stand-in: a conversion to Object or Variant gives the real
  object (`ObjPlain`), one from there makes one (`ObjAsk`, `ObjStand`), and `Is`, TypeName and a cast to a second interface look at the real
  one (`ObjReal`). A stand-in is known by the "~" at the end of its class's name.
- **Collection** has its own stand-in, in every program that deals with COM: a Collection without items whose calls go to the other one
  (`CollStand.bas`).
- **Events:** `^+^Foo*` has handlers for the events of a Foo and calls the sink. `SysServe` keeps the connections by the address of the source,
  which is not held: when it ends (`EvFree`), they end (`ServeGone`).
- **The DLL's functions** (`CodeGen.ComponentEntry`): the first call of any starts the library (`ServerStart`), others wait for it. Every
  thread that calls gets a thread block, as in an AddressOf thunk. Sub Main runs before the first object is made. Module variables are
  one for all threads. End is refused by the compiler.
- **Leaving memory:** the component counts its objects (`@ube.objects`, in `$new` and `$destroy`). DllCanUnloadNow says yes with no object,
  no factory, no thread, no form. It has a heap of its own, which goes as a whole (`SysHeapGone`), after the window classes and the
  thread slot.
- **Forms** in a component belong to one thread at a time; another may have them once none is loaded (`FormData.GuiStop`).
- **Without registration:** `New` and `CreateObject` first look for the library's file (`ComFile`, or `Project.dll`) in the folder of the program. The
  export `UbeClassId` shows that it was made by UBE, and gives the class's GUID. Otherwise the registry is asked. `regsvr32` registers for the
  PC (administrator), `regsvr32 /n /i:user` for the user alone.
- **An object that comes in for a class of a third library** stays the interface that came (`ComKeep`), even when it is the component's own: that is
  the table the calls need.
- **What differs per system** is in `OleAut.bas` (BSTR, VARIANT and SAFEARRAY, finding a component, registering, telling errors); `SysCom.bas` and
  `SysServe.bas` are shared. A text of COM on Linux is `calloc`ed memory with 8 bytes in front, the length in the last 4 of them.
- **The `.so`:** the type library is in the section `.ube.typelib`; a Reference line may name the `.dll` and find the `.so`, and the other way round.
  Only the six functions are visible, so two components never see each other's std-lib. It stays in memory (`nodelete`); `UbeLeave` runs its end
  with the program's.
- **Windows of several modules on Linux** (`Partners.bas`): the program and each component have a connection to the X server and timers of their
  own. Per thread they know each other's `XEvents.Turn`; whichever waits, waits for the descriptors and timers of all and lets the others do
  what came. On Windows the thread's message queue does all that. A message box takes its keys (`XEvents.BoxKeys`) whoever takes the messages while it is
  open.
- **Modal:** a modal form and a box hold the windows of all modules of the thread (`OthersAtModal`; on Windows by asking for the thread's windows).
- **Arrays of classes** are SAFEARRAYs of interfaces, which know the interface's GUID (`SafeArrayCreateEx`). `ComServer.ArrayTurners` writes two procedures
  for each class, `[@atake_Foo]` and `[@agive_Foo]`: every element goes the way of a single object, with a stand-in for one that is not the
  component's own. A Type with such a member, or with an object, goes through its turners. A program that hands an array of objects to a late-bound member
  has no class to name: `ArgIn` marks the Variant with `LOOSE_ARRAY`, and `Late` makes it an array of the parameter's class, or gives error 13.
  An ActiveX EXE with such arrays holds a second description of itself, TYPELIB resource 1000 (`ComServer.ToWireBytes`), by which both sides carry the
  calls: there they are arrays of IDispatch. By the public one Windows' marshaller clears only half of the place for a ByRef array's address in the server,
  and 1 to 80 calls of 200 failed in each run (arrays of Long, String, Object and Variant never did). The elements still say what they are.
- **Tested** in `tests/step8/classarrays` (arrays of classes), `tests/step8/compatible` (four generations of one component, and clients made for the first) and `tests/step8/component`: a DLL with clients in UBE, VBScript, JScript, PowerShell and C#, `Loader.cs`, which loads and
  unloads it many times and uses it on eight threads, `Loader.c`, which does the latter on Linux, `more`, a second component that uses the first, and
  `host`, a program whose forms and boxes are open together with the component's.

## ActiveX EXE

Type=OleExe on Windows: a program like any other that is a component too (`Compilation.OutOfProcess`). On Linux nothing carries calls to objects
from one program to another: there it is an ordinary program, with a warning.

- **The start:** the entry calls `@ready` of the server module before Main: `ServeReady`, then `SysOffer.OfferStart`, which reads the command line:
  `/regserver`, `/unregserver`, `/regserverperuser`, `/unregserverperuser` register and end (exit code 5: it could not), `-Embedding` makes App.StartMode 1.
- **After Main** (`Runtime.ProgramWait`, `ServeLoop`) `OfferRun` tells Windows of the classes and runs the messages. So an object is made only when Main is
  done, as in VB6. A class with `MultiUse = 0` in its header (SingleUse): each object that others make gets a process.
- **The end**, by VB6's four rules: no form is loaded, no other process holds an object, no code runs, nobody is being served. Who holds what comes from
  COM itself, which asks an object for IExternalConnection and then tells of every connection. A connection to a class factory counts too, else a client that
  has the factory and asks for its first object is cut off. Before it ends it withdraws the classes and answers what came until then; if that was a new client, it offers them again.
  The program's own references to its objects do not count. A program that was started for an object nobody fetches ends after two minutes.
- **Without the registry:** `OleAut.OleServer` finds `Project.exe` beside the program, takes the CLSID from its type library, starts it with `-Embedding`
  and waits for its class. Threads and programs that want it at the same time take turns with a named mutex: else each starts one, and those that get no object stay for two minutes. A server that
  was ending when the call came (`ComIsGone`) has done nothing of it, so the next one is asked, three times at most. IDispatch goes between processes by itself; for the other interfaces `SysProxy` makes proxies and stubs from the type library
  (`CreateProxyFromTypeInfo`, `CoRegisterPSClsid`), which each program holds as a resource: number 1 is its own, from 2 on those of the EXEs that it uses.
- **TypeName** of an object in another process: the question of `SysComTypeName` for an interface is no use there, so it is asked as member `ID_NAME`.
- **Objects on several threads** (`ThreadPerObject=`, `MaxNumberOfThreads=`; `ProjectFile.ServerThreads`, `win-lib/SysApart.bas`):
  - Every module variable of the program is `PerThread` then (`Compilation.OwnPerThread`), also Static locals and the objects of predeclared classes,
    on Linux too. The library's own variables stay shared.
  - Each of these threads is an apartment of COM. It runs Sub Main before its first object (`SysServe.RunMain`) and has class factories of its own,
    which stand in COM's table for all threads (IGlobalInterfaceTable). The factories that Windows knows (`FactoryFor`, Routes) only call that of the
    thread whose turn it is, so COM carries the object and the error, and takes other calls while it waits.
  - Threads of a pool are started when their turn comes, the program's first thread is the last of them to get an object. `CreateObject` with the name of
    an own class (`ServeOwn`) goes the same way; `New` stays on the thread.
  - `SysOffer` counts the connections per thread. A thread made for one object ends when it has none left; the pool ends with the program (`ApartsEnd`,
    which takes calls meanwhile: a thread that ends may let go objects of the first one). What the module variables hold is freed while the thread still has
    COM, objects first.
- **Tested** in `tests/step8/threads` (objects on threads) and `tests/step8/server`: the classes of `tests/step8/component` with the same client, and `Life`, which looks at when processes start and end.

## Forms and threads

The owner (2026-12-30 to 2027-01-01): "I think every thread should be able to load its own forms and other objects, and receive the events in that thread." And: `Form1` "refers to only one object. Whichever thread
loads it receives the events. If a new thread wants to load a copy of the same window and get its events, it must create a new instance; `Set NewForm = New Form1`." `App` is one object for the program, MDI is allowed, and
all this holds in every kind of program. While a form's thread waits, clicks, keys and timers are held back and painting goes on. Shared data is protected by the programmer, with `SyncLock`.

*State (2027-01-01): built, in `Carry.bas`, `FormData.bas` and `Form.cls`, for Windows `win-lib/SysCross.bas`. Tests: `tests/step9/threads`, `tests/waits.sh`.*

### Who owns what

- **A form belongs to the thread that loads it,** not to the one that made the object. After Unload it belongs to nobody, and the next thread that loads it has it. Its controls, menus, timers and bound data belong to the same thread.
- A thread with windows, or one that is asked for an object of COM, is a **home**: a number that is never used twice, a queue of calls and a bell, in the thread's own variables. Each object of a class that is carried has the number of its home in a slot directly behind the object's header; 1 is nobody.
  The number is claimed with one atomic exchange, so of two threads that load `Form1` at once, one has it and the other's call is carried there.
- An MDI child goes to the thread of its MDI form: that one is loaded first, and the child is claimed for its home. A form shown with an owner form keeps its own thread; only Windows' order of the windows joins them.
- Objects that stand for no window (`StdFont`, `StdPicture`, `DataObject`) belong to nobody until they are given to a control. `Printer` is one object too. Outside a print job it
  belongs to a thread for the time of one member. From the first output to `EndDoc` or `KillDoc` the job belongs to the thread that began it: other threads' uses of `Printer` wait until then, so pages never mix (decided by the owner, 2027-01-01). The wait is like that for a lock: it serves, and the
  job is lent to a call on behalf of its thread. A thread that ends without `EndDoc` has its job finished, as VB6 does at the program's end. Settings made before the first output are not protected: threads that print with different settings put them and the job into one `SyncLock`. `App`, `Clipboard` and `Screen` run on the thread that asks;
  `Screen.ActiveForm` and `Forms` tell of all forms of the program.
- On Linux each home has an X connection and an event queue of its own: one shared connection would need a thread that reads for the others, and that is the design that was given up.
- `Drag`, `DragOver` and `DragDrop` stay within the forms of one thread, as in VB6's apartments: the event gets the control itself, and another thread's window is as one of another program for `FormData.VisualOf`. OLE drag goes everywhere.

### How a call reaches another thread

- The called member compares the slot with the number of its own thread: one load and one compare for a thread's own forms. If they differ, a frame on the caller's stack (arguments, error, place for the result) goes into the home's queue and the
  bell rings. The caller waits. ByRef and errors go back through the frame.
- If the form was unloaded before the home came to the frame, the frame comes back and the caller looks again who has the form. A form is given up only when no library code for it is on the stack any more.
- **Events** of a form, its controls and its `UserControl`s run on the form's thread, whoever caused them. Events of ordinary classes run on the thread that raises them, as now.
- **The program's own procedures in a form or a UserControl are plain calls** (decided by the owner, 2027-01-01): `Form1.AddLine "x"` from a worker runs `AddLine` on the worker, as a procedure of any class does; its properties and variables too. Only the library's members
  that it uses (`List1.AddItem`, `PopupMenu`, `Show vbModal`) are carried, each by itself. So there is one rule: *code runs on the thread that calls it, events run on the form's thread*.
  Why: a long procedure does not hold up the form, `CallNew Form1.Work` needs no exception, a call costs nothing more, and early and late binding do the same. The price: a variable of the form that its events use at the same time is shared
  data, for `SyncLock`, and two workers' `AddLine` can mix their statements.
  `RaiseEvent` in such a procedure is an event: its handlers run on the form's thread and `RaiseEvent` waits for them, ByRef arguments come back.
  An ActiveX control from an OCX is different in one thing: COM itself takes the whole member to the control's thread. Results are the same, only the thread differs.
- **Between Unload and the next load** `Form1` belongs to nobody, and a thread that only reads `Form1.Caption` then loads it, as in VB6, and so becomes its owner: the events come to that thread. To look without loading: go through `Forms`.

### Waiting, and why there is no deadlock of our making

- **One wait:** all of std-lib waits in `Carry.WaitWhile(Address, Value, Milliseconds)`; who changes the value calls `WakeAll` or `WakeOne`. `tests/waits.sh` finds the system's own waits elsewhere; `tests/waits.txt` has the few that are right, each with its reason.
- While a home waits, for whatever reason, it serves carried calls, calls of COM and painting. So two threads that use each other's forms at the same time serve each other. A thread without forms and without an apartment serves nothing, as nobody can ask it anything.
- A circle needs a member that waits without serving. Left are only those which the program writes itself: two locks taken in different order, or a home that computes without `DoEvents`.
- The library's own locks are leaves: who holds one does not wait, does not run code of the program and does not call COM.
- Enlist, look at the value again, sleep. A ring is also posted as a message, so that the loops of Windows (menus, `MsgBox`, sizing) serve calls too.
- `SyncLock` and `Mutex` are lent only to what their holder waits for: next section.

### Locks and calls from others

The promise: while a thread is in a `SyncLock` block or has a `Mutex`, the only other code that gets the lock is code that the holder waits for. A lock belongs to a piece of work, not to a thread: a
thread that waits and serves does work of several others on one stack.

- **The chain.** Each piece of work has a node: a carried call that the home does, or an event of a form that another thread shows modally. It says who waits for it, in the middle of which node that one was, and what lies
  below it on this thread's stack. From the running code one comes along these to everybody who waits for it. Calls of COM are known by COM's logical thread.
- **The lock is lent** to code whose chain comes to the holder, at or above the place where the lock was taken. That also decides for the holder's own thread: the same thread is not enough.
- **Calls are held back.** While a thread waits and has a lock, or does work for somebody who has one (also over several threads, of which some have no lock themselves), it does only
  1. calls on behalf of what it waits for: the chain of the call comes to the call, the dialog or the thread (`t.Wait`) that it waits for;
  2. a call without which its own wait could never end. Whom each waiting thread waits for is one way to go on; if it comes back to this thread by a call that is held here, that call is done.
     It gets none of the locks that lie below it on the stack.
  The others stay in the queue until the last lock is given back or the wait is over, reads and labels too: a list of members that can never run code of the program would have to be right for every event that
  there will ever be, and what it gives is only time.
  The question of the system whether the program may end (`AskHomes`, `WM_ENDSESSION`) is not held back.
- **Two threads that each hold a lock and use each other's forms** therefore go on by rule 2. Only when that event then wants the lock that lies below it there is a deadlock: the two locks are taken in two orders, or a lock is held while using a form
  whose events need it. That is the program's own fault, as with any two locks.
- **`DoEvents` and a modal form of the thread's own inside a lock** are not waits: the program asks for events. All calls are done there, and their events come into the lock as clicks and timers of the same thread do. (Held back, a worker that closes the
  "please wait" form would wait for ever.) In `MsgBox`, menus and other loops of the system, calls are held back as in a wait: the user ends these.
- **Painting** goes on during a wait, but the program's own `Paint` events wait until the lock is given back; then the window is painted again.
- **COM** calls an object of a thread that waits through that thread's message queue, and does not say beforehand for whom. They are done, as COM does them in every apartment.
- A thread that waits for another one in a way which the library cannot see (a loop with a variable, a file, a socket) is not in the chain. `SyncLock L: t.Wait`, where `t` waits in a loop for a variable that a third thread
  sets only after it has changed `Text1.Text` of the first: that hangs, as it does in every system where the waiting thread has the window.

### One way in

All code of the program that the library starts is an event. `RaiseEvent` in std-lib, and in the program's `UserControl`s, is written by the compiler with `Carry.EventComes` before the handlers and `Carry.EventGone` after them; events of ActiveX controls
go through the same pair in `SysCom`. `EventComes` marks the form as in use (it is not given up, and `Show vbModal` of another thread does not return, before the handler is done), makes the node of the chain, and says that no loop of the program is open. Nothing else in std-lib
may call a handler: `tests/waytest.sh` looks for that. Around each turn of the message loop stands `UseForm`, which keeps what the events in it used until the library is done with it too; a place where that is missing loses nothing but this.

### A ring that is lost

A ring only makes it faster. A home looks at its queue before it sleeps in any loop of the library and on the way out of every wait, and who waits for a call that nobody has looked at for a second rings again.
So neither a full message queue nor a loop of the system that swallows the message can stop a call for good.

### The library's locks are leaves

A lock of std-lib (`SysLockEnter`) guards a few numbers for a few instructions. Who has one uses plain memory, objects that no thread owns, and functions of the system that do not wait. He takes no second one, asks nothing of an object that belongs to a
thread, opens no door, starts no event and does not wait: any of these can come back to the same lock, on this thread or another one. Two exceptions, each with a fixed order: below everything lie the locks of the memory for small blocks and, on Linux, that of the
messages for other threads (`XEvents.PostAway`: a ring comes under `mGate`); and the locks of an open file (`F_LOCK`) of typing (`SysKeys`), of what X shows of the windows (`XServer.DrawLock`) and of opening and closing the console may have one leaf under them (`Runtime.LockOuter`), since they are held while the disk, the X server or the console works.

- **Who owns an object that stands on a form** must therefore be known without asking the object. Every object with a home number has three words behind its header (`Carry.OBJ_HOME`, `OBJ_ON`, `OBJ_NEXT`): the number of its thread, what it stands on, and the next one on the same. `RootBegins`, `CarryOn`, `CarryIn`,
  `CarryOff` and `RootEnds` keep them, under `mGate`; `RootAt` walks up, `GiveAll` and `IsRoot` walk over what stands on a form. A UserControl's inside that is not made yet has no words, and needs none: it gets them when it is made.
- **The option `-locks`** builds a program in which this rule is checked: taking a second lock, a wait, an event, a door, and the start of every member that has a door (also when the object is at home) ends the program with `LOCK RULE:` and what it was; so does a control that is destroyed while it is still in such a list. It is for tests of
  std-lib only; `LockCheck` is a constant that only std-lib sees.

### What the system has once for all threads

- **The clipboard:** a member of `Clipboard` is one turn, also when it opens the clipboard several times. The turn is not a lock that lets others wait in the dark: who waits for it still answers messages that other windows send (`win-lib/SysClip.bas`). Each module opens the
  clipboard with a window of its own, so Windows itself keeps two libraries of one process apart. A use inside a use of the same thread, and another program that does not let go within a second, give error 521.
- **libX11** has lists of all connections, with their extensions and input methods, and two threads that close theirs at the same moment free the same thing twice. Opening and closing a connection or an input method is one thread's turn
  (`XLib.XTurn`); `setlocale` is called once for the process. libXext also frees its list of connections when the last one in it is closed, without a look at a thread that is
  about to add one (`_xgeDpyClose`): each new connection is put into that list in the same turn (`XLib.XOpened`), so nobody adds one outside it.
- **Messages to every thread on Linux** (the messages of a program that are for a window of another connection) stay until each thread with windows has looked at them, however long that takes (`XEvents.Claim`). They used to go after ten seconds, and with them the ring of a thread that computed.

### Modal forms

- Each thread has its own newest modal form. That one blocks all other forms of its thread, and its owner form if it is given one of another thread. It does not block other threads' forms: those threads go on, and a thread that has to wait for a dialog
  shows it itself or calls `Show vbModal` of it. Error 401 comes only for the thread's own modal form.
- Modal forms close in any order: the newest that is left blocks the others. When two callers have a modal form each shown on the same thread, the newer one blocks the older one too.
- `Show vbModal` of another thread's form waits on the caller's side until the form is closed or hidden and its events are done.

### Lifetime

- A thread whose procedure has ended lives on while a form of its own is loaded; `Wait` and the end of the program wait for that. Then its variables, windows and X connection go.
- `Unload` from another thread is carried like any call. `End` ends at once, as VB6. The last reference may be given up on any thread; the window is taken down by its own.
- **The system ends the program** (the end of a session, SIGTERM). First each thread's forms are asked by their own thread: on Windows by the system, on Linux by the first home that hears the signal, one thread after the other. One refusal keeps the
  program. Then `Carry.CarryEnds`, whoever comes to it first, rings every home, and all of them unload their forms at the same time: an `Unload` may need a lock, or a thread, that another one only gives back when its own dialog or box is closed.
  A thread at its own end has no home and no forms any more, but still its hidden window, which the system tells of the end too: it does its part once and waits for nobody.
  - A `MsgBox` or `InputBox` is closed without an answer, so the code that asked does not go on. Its thread gives back the locks and documents which that code had (`CarryOver`), serves the others until their last `Unload` is over, and ends the
    program. Code round a modal form, a menu or a dialog of the system goes on.
  - Who waits for the end of the others does not wait for one that waits for him: then he returns, and what that one needs can happen.
  - The last wait looks at the numbers again at least once a second: it never depends on a ring. The library's hidden windows, which carry the rings, ignore `WM_CLOSE` (the system and `taskkill` send it to every window of a process), and
    `WM_ENDSESSION` comes to each thread's windows by the thread itself (`EndWindows`).
  - On Linux the timer that ends a program which still runs two seconds after that is started by the last one. A home that does not come to the question within two seconds, or not to unloading within five while no other one does anything, is not waited for.
    On Windows the system decides how long it waits.
- An ActiveX control, an OLE drag and ADO in a form live in the apartment of the form's thread, which is an STA ("Threads" in the chapter on COM). It leaves COM when its variables are gone.

### Module variables of a thread's own

With `ThreadPerObject`, and in a DLL or OCX used by several threads, each thread has its own module variables, as VB6 documents. So each has its own `Form1` there too (decided by the owner, 2027-01-01).

In a DLL or OCX (`ProjectFile.ThreadsApart`; `std-lib/ServeThreads.bas`) this holds for every thread of the host program, unless the project says `ThreadingModel=0`, VB6's "Single Threaded": then all threads share one copy, only one
of them at a time can have forms (error 5), and the library is registered without a threading model, so COM makes its objects on the host's first thread.

- **Variables:** `Compilation.OwnPerThread`, as with `ThreadPerObject`. The program's own come first in a thread's part of the block (`OwnThreadBytes`), so that they can be made as new.
- **`Sub Main`** runs on each thread before the first other code of the library there, also when that thread only uses an object that another one made: a thread sees its own copy, whoever made the object.
  Code comes in by a function that COM calls (`Runtime.ServerBlock`; `SysServe.RunMain` then runs Main, whose error the caller gets) or by an object's member (`CallbackBlock`, which tells `ServeThreads.HereTold`).
  A thread that the library starts with `CallNew` has its own variables too, but Main does not run on it.
- **The end of a thread** (`ServeThreads.HereEnd`): its forms are closed (`Unload` runs, nobody is asked), its variables freed, objects first, its hidden window goes. When the thread comes back all begins anew, also as a home: it gets a new number (`Carry.CarryLeave`), and a form that still has the old one is nobody's. On
  Windows this happens just before the thread leaves COM, while objects of others can still be used: COM tells an `IInitializeSpy` (`win-lib/SysHere.bas`). For a thread that has no apartment of its own, or never
  leaves COM, the thread's slot tells (`Runtime.ForeignEnd`). Measured: that callback runs without the loader's lock, except at the end of the process; then no code of the library runs. Linux has only the slot,
  and the thread that ends the program is done at its end.
- **Unloading:** `DllCanUnloadNow` says no while another thread has variables of the library, as its end is still to be told.
- **A class's small icon** is given with the class (`FormData.MakeClass`). Otherwise Windows makes it when a window first needs it; when two threads show their first window at once it makes one too many, which
  stays after `UnregisterClass`.
- **Forms of another thread:** used through COM they are COM's work. Uses inside the library are carried only when it starts threads itself (`Compilation.Carries`), so that others stay small.
- **The debugger** shows and sets the variables of the thread that is stopped. An edit works in all threads; a new module variable or Static local asks for a restart, as every variable is one of the threads'.
- Tests: `tests/step8/apart`, `tests/step10/debugger/apart.txt` and `apartedit.txt`.

### Tests that these rules need

A form's own procedure and property from a worker tell the worker's thread number, early and late bound, and its `List1.AddItem` arrives; `RaiseEvent` of a UserControl from a worker tells the form's thread number and brings ByRef back; a long procedure on a worker
leaves the form alive. In `tests/step9/threads`: `holds` has the locks, circles and modal forms, `over` the end that the system wishes, `clips` what all threads share. Two threads that print at once give two jobs with whole pages; a thread that ends without `EndDoc` does not hold the others. After Unload a reader of `Form1.Caption` has the events.

### Speed

A program that starts threads has all of this, also without a form (`Compilation.Carries`): about 13 KB more, and nothing at run time while no thread has a window. Whether it will have one is not known before the objects are
laid out: `New Timer`, `Printer`, `StdFont`, a picture or an object that is found by name may bring a class that belongs to a thread, and a part of what stands in `If ProjectCarried` and `If ProjectHomes` is for threads as such (Variants, late binding, file numbers, the clipboard). `Set c = v` must not take a lock for an object that is no `UserControl`. Programs with one thread stay the same byte for byte:
what only programs with threads need stands in `If ProjectCarried` or `If ProjectHomes` in std-lib, its state in variables of `Carry` and not in fields of `Form`, and the Friend members for it are named in the class's note
`"Carried members"`, so that other programs have no place for them in the tables of their forms.

### The debugger

Each home is held by itself. In break mode the homes that are held serve only what the stopped thread asks of them.

## ActiveX controls

Type=Control: an ActiveX DLL named `.ocx` (`.so` on Linux) whose Public UserControls others see too (`ProjectFile.OffersControls`).

- **The carrier** (`Carrier.cls`): each control that others make stands on a hidden form of its own without a border. When the container activates it, that
  form becomes a child of the container's window. So all that a UserControl does on a form (painting, focus, Tab, letters, timers) works unchanged.
- **Who holds whom:** others hold the UserControl itself; it holds its carrier (`mCarrier`), and the extender on that does not count the UserControl
  (`VBControlExtender.Loosen`). When the last reference goes, `UserControl.Class_Terminate` takes the rest down.
- **OLE's interfaces** (`Carriers.bas`): `SysServe.AskMore` asks `CarryAsk` through the hook `ServeControl`, which the first control sets. Each interface is
  a small object with a table of functions; the work is done in `Carrier`. There are IOleObject, IOleInPlaceObject, IOleInPlaceActiveObject, IOleControl,
  IViewObject2, IPersistStreamInit, IPersistStorage, IPersistPropertyBag, IQuickActivate; and IPropertyNotifySink as a connection point.
- **What the container tells:** the ambient properties go through `Form.Told`, which a Carrier answers from the container's IDispatch. Colors and font
  become those of the carrier itself, where `Ambient` reads them.
- **Font handles that a program keeps** (`FontHolds.bas`): one table for the whole program, with a lock. AddRefHfont sets the hook `FontGivesBack`, through
  which `StdFont.GiveBack` asks before it deletes a handle, so programs without AddRefHfont have none of it.
- **Fonts and pictures** (`FarLooks.bas`, hooks `LooksOut` and `LooksCast` in `SysCom`): a StdFont goes out as an object with IFontDisp and IFont over the StdFont,
  a picture as Windows' own. The type library names stdole's types.
- **Saving:** a stream holds "UBE1", the size, and a PropertyBag's contents. `FarBag` is a PropertyBag over the container's IPropertyBag.
- **The type library** has only what the `.ctl` declares, not the members of UserControl. No stand-in is made for a control. `ComServer.StockId` gives members and
  events the numbers of `VB_UserMemId`.
- **Registering** adds Control, MiscStatus, ToolboxBitmap32 (bitmap 30000 + the module's number) and the category of controls. `ComServer.MiscOf` has the flags.
- **Not yet:** the clip rectangle of SetObjectRects, verbs beyond the standard ones.
- **Tested** in `tests/step9/ocx`, with containers in C# (running and in the designer), on an HTA page, and with CreateObject on both systems.

## Hosting ActiveX controls

An `Object={GUID}#ver#lcid; name.ocx` line of a project, a form or a `.ctl` names a control library. `ComTypes` reads its type library when the
program is compiled, from the registered file or the one beside the project (there also with another GUID, when the name is right).

- **The class of a control** (`ComTypes.WriteHost`): for each control a class that extends `HostControl.cls`, which extends VBControlExtender. It has
  the control's members, called through the table or IDispatch as for any reference, and its events. `Knob1.Left` is the extender's, `Knob1.Value` the
  control's. `Lib.Class` as a type is that class, so `Dim`, `WithEvents`, control arrays and `Controls.Add` need nothing of their own.
- **HostControl** is a window on the form with the control's window in it. `Build` makes the object (`SysComRaw`: the file beside the program first,
  then the registry), gives it its site, its properties, its size and its events, and activates it. A control of UBE's own is active only while it is
  seen, so Show and Hide come when they should.
- **The site** (`Hosts.bas`): one block with IOleClientSite, IOleInPlaceSite, IOleInPlaceFrame, IOleControlSite and IDispatch (the ambient properties and
  the extender). The hooks `HostInside`, `HostFace` and `HostTells` in `SysCom` are set by the first control, so programs without one do not hold this.
- **Properties:** those in the `.frm` go through IPersistPropertyBag. `OleObjectBlob` in the `.frx` goes through IPersistStreamInit, or IPersistStorage when
  it is a file of OLE's. A `BeginProperty` with a GUID becomes an object of its own in the bag.
- **Keys:** the form's loop asks `HostKey` first; the control gets TranslateAccelerator. What it leaves (Tab, letters, Enter, Esc) the form handles as for
  its own controls: `CONTROLINFO` tells which letters it wants.
- **Fonts and pictures:** `Runtime.ObjLooks` makes a StdFont or StdPicture of one of another module when a variable of that type gets it
  (`FarLooks.LookCast`). Changes to such a font go to the one it was made of (`StdFont.Follow`); later changes on the other side are not seen.
  As this gives another object, `CodeGen.HeldObject` holds what a cast to these two classes gives.
- **ObjectEvent:** `TellerNew` connects one sink for all events and takes the names from the type information.
- **Libraries that cannot be used:** a 32-bit one, one that is not found and, for Linux, one that is for Windows only give a warning. The class is then a
  stub (`SourceModule.ComUnknown`): its members are found when the program runs, its events are not connected, and making it gives error 339.
- **Linux** (`Embeds.bas`): the control's window is a child of the form's for the X server. In its own module it is a top window with a sheet of its own
  (`WinData.Host`), which the window manager does not know. The mouse goes straight to the module that has the window. The keys stay with the form's
  window, so its loop sees them all; a window handle of another module goes to its owner through `Partners`. The form does not draw where a guest is
  (`WinData.Covered`). There is no reader of type libraries in a program, so the `.so` holds the names of its controls' events
  (`ComServer.EventNames`).
- **Names the control asks for:** its calls through Extender and Parent are late, and the program may have none of its own. A component holds the names that its
  code calls by name (`Driver.AsksText`, the constant after "UbeAsksByName"), and a program keeps those of its controls findable, and `Parent` (`ComTypes.HostAsks`).
  Of a control that UBE did not make, or an older compiler, those of `Driver.HostNames` that stand as text in its file. Of a component that uses CallByName with
  a name that is not a constant, all of `HostNames`. For Controls.Add the program's texts "Library.Class" tell which files to look at. When
  its ProgID is not a constant, or the control's file is neither registered here nor beside the project, any control may come: all of `HostNames` stay
  (`CodeGen.NoteProgID`, `Driver.AnyControl`). What stays unknown: names that a control made elsewhere puts together. Those get error 438.
- **Not yet:** IOleContainer and ISimpleFrameSite. On Linux the
  text that an input method is still composing is not shown in a hosted control; the result is.
- **Tested** in `tests/step9/hosting`.

## ActiveX controls without a window

What a user notices is in `vb6-lang/23-components.md`. The control's side is in `Carrier.cls`, the container's in `HostControl.cls`; between them are OLE's
own interfaces (IOleInPlaceSiteWindowless, IOleInPlaceObjectWindowless, IViewObjectEx), so either works with programs that others made.

- **Which:** `UserControl.MayBeBare`: Windowless, without a border, ControlContainer, InvisibleAtRuntime or a constituent that has a window. When the
  container cannot do it (.NET's AxHost), the control gets a window as before, and `SeeThrough` shows what is behind it as far as that goes.
- **The control keeps its windows:** they are never shown, and lie where the control is seen (`Carrier.Follow`), so all that asks for places, sizes and children
  works as always. `Form.IsBare` tells the few places that must know: focus (`FormData.GiveFocus`, `FocusNow`), the mouse (`BareHold`), painting again
  (`BareSpoil`, `BareNow`) and tips (`BareTip`) go through `Form.Bare` to the container. A constituent with a window that comes later is error 724.
- **Painting:** `Carrier.PaintTree` fetches what the container has painted so far into a `Shadow` (a bitmap), paints the control and what stands on it over that, and
  gives it back. Drawing outside Paint does the same (`Canvas.OpenContext`), so it is seen at once and gone with the next painting, as on any window.
- **The mouse:** the container's messages go to the hidden window under the place (`WindowAt`). Who gets a click among several is the container's question
  (QueryHitPoint: `HitOf`); what has a window of its own on the control always counts.
- **On Linux** a drawing context belongs to one module. There the site has a method more (slot 30: pixels out or in) and the view too (slot 15), which only
  UBE's own have (`OleAut.OleDcShared` is False).
- **In UBE's forms** such a control still has a window of the form's module around it, which gives it messages and its place in the order; it draws nothing
  itself. So `Form.Point` does not read the pixels of such a control.
- **BackStyle 0 without Windowless** keeps its window, so `hWnd` is there in Paint and constituents with windows can come at any time. In a container of another
  module that window has the shape of what is drawn, so the container shows, and gets the mouse, everywhere else (`Carrier.cls`, "BackStyle 0 with a window").
  The control is painted into a `Shadow` that is filled with the container's BackColor but for one bit; what is not that color is the shape, in
  rectangles, and all of each constituent with a window. The control's window shows that picture. Drawing outside Paint goes into the picture too.
  The shape is looked for after the messages that are there (message 32774), and set only when it is another one. Text is drawn on the container's BackColor: on
  a picture its edges have a trace of that.
- **The container's window** around such a control in UBE's forms gets the same shape with the registered message "UbeShape" (`Hosts.ShapeCode`). Others need
  nothing: they do not draw over the control's window, and the region lets them show.
- **Shapes on Linux** (`WinData.Shape`): X has a rectangle for the guest, so its module puts only the shape on the screen, the container's module puts what is around it
  (`Embeds.FindCovered`), and the mouse outside the shape is handed to that (`XEvents.IsAway`, `AskMouse`).
- **Tested** in `tests/step9/bare`.

## License keys

`RequireLicenseKey` with `Type=Control` (`ProjectFile.Licensed`).

- **The key** is 32 letters from the system's random source, made with the first build (`Driver.LicenseKeyFor`) and written to `Name.vbl` beside the library: VB6's
  file for regedit. Later builds take it from there, from the project's folder or from beside the older component (CompatibleEXE32). The number it
  is kept under follows from the library's name (`ComServer.LicenseId`).
- **The library** holds the MD5 of the key, not the key (`Licensing.bas`). Its class factory has IClassFactory2 (`SysServe`): CreateInstance only on a PC
  with the license, CreateInstanceLic with the key anywhere, RequestLicKey only with the license. A PC has it when the key is in the registry
  (`HKEY_CLASSES_ROOT\Licenses`), or on either system when the `.vbl` lies beside the library.
- **The program** that has such a control on a form (TYPEFLAG_FLICENSED) gets the key when it is compiled (`ComTypes.LicenseOf`): from the `.vbl` beside the
  library, from the registry, or from the control itself. It is the fourth part of `[@about]`. Without it the compiler warns.
- **`Licenses`** holds the keys for Controls.Add (`HostControl.Build`).
- **Tested** in `tests/step9/licensed`.

## Property pages

A `.pag` file is a class that extends `PropertyPage.cls`, which extends Form: a drawing area with controls on it, without a window frame. What VB6 does is
in `vb6-lang/23-components.md`.

- **The dialog** is `PageFrame.frm`, a form of the library, on both systems: a control inside a program is no COM object, so Windows' own dialog cannot be
  used for it. It does what Windows' dialog does: all pages are made at the start and get SelectionChanged; leaving a tab applies that page; OK and Apply
  go to every page that was seen, changed or not; Cancel does not take back what was applied.
- **Which pages:** `FormFile.ReadPages` takes the names from the `.ctx`, and `LooksOfCode` which properties are fonts, colors and pictures and which page
  `VB_Invoke_Property` names for a property. The `.ctl`'s class gives them to `UserControl.PagesAre`. `PageMaker.cls` makes the
  pages by their names. It extends `PageOpener.cls`, which does nothing and is all that a program without pages has. `PageBox.cls` is what a page stands
  on, as VBControlExtender is for a UserControl.
- **Standard pages:** `FontPage.pag`, `ColorPage.pag`, `PicturePage.pag` (with `PictureOpen.frm`) and `FormatPage.pag` (StandardDataFormat). Names that are not in the project
  are left out, with a warning.
- **Late names:** the standard pages get and set the control's properties by name, so the compiler keeps those (`Compilation.LookNames`).
- **Only what is used:** `Compilation.HasPages` is true when the program names ShowPropertyPages, or is a component with a control that has pages. Other
  programs carry none of this.
- **For other containers** (`Ports.bas`, Windows): `ComServer.PagesText` gives each page a GUID made of its name, and it is registered as a class. The port is
  an IPropertyPage2 over the page. The control has ISpecifyPropertyPages, IPerPropertyBrowsing, and the verbs -7 and
  1 ("Properties..."). The hooks `CarryPages` and `ServePages` are set only with pages.
- **Hosted controls** (`HostControl.ShowPropertyPages`): the control's own verb -7 first, then OleCreatePropertyFrame with the pages it names. On Linux the
  dialog of a control from an `.so` stands in the middle of the screen, as the other module does not know where the form is.
- **Help:** the dialog has a Help button when a page has a HelpContextID and the program (or component) a help file. It and F1 show that topic. For other
  containers `GetPageInfo` names the file and the topic, and `IPropertyPage.Help` shows it.
- **Keyboard:** Tab goes through the tabs, the page and the buttons, in that order.
- **Dark:** a program that sets `[@DarkPages]` (`PagesDark.bas`) gets the dialog and the library's pages in its own colours. The IDE does; nothing else
  contains that module.
- **Tested** in `tests/step9/pages`: in a program, inside an ActiveX DLL and EXE, and from other containers.

### Live controls

`-live` makes, instead of the project's program, one that shows its controls to the IDE's designer (ide/DESIGN.md "Live controls"). The IDE calls it; nobody else needs it.

- It starts in `Lives.LiveMain`, not in `Sub Main`; the project's own start does not run. All UserControls are in it, whether the code uses them or not, and all their members can be called by name.
- `Command$` names a pipe, a piece of shared memory and its size. A thread reads the questions (`new`, `size`, `set`, `pages`, `around`, `drop` ...), each a `PropertyBag`, and leaves out sizes that a newer one follows. The
  main thread does them in order and answers in groups; the pictures lie in the shared memory, half of which is filled while the IDE reads the other half.
- All controls stand on one window that nobody sees (`LiveSpot`). They are drawn into a bitmap, not read from the screen. It does not repaint while many are made or sized, which is most of the time that Windows would take.
- `App.Path` is the project's folder there, and components are looked for in it. On Linux the window of a component has a picture of its own in the component's module: `PrintWindow` asks for it (`Embeds.PrintGuests`), so a
  component must be made with this library or a newer one to be seen in the designer. `ProjectComponent` is 1 in a component.
- `ProjectLive` is a constant of the library, like the other `Project...` ones: 0 in every ordinary program, so nothing of this is in them. With it, an error that nobody handled is told to the IDE instead of shown in a box.

## User documents

A `.dob` file is a class that extends `UserDocument.cls`, which extends UserControl. There is no DocObject server, as no program that shows ActiveX documents
exists any more: each document runs in a window of the program, the same on both systems. What VB6 does is in `vb6-lang/23-components.md`.

- **A document's name** is also an object, as a form's is (`FormFile` sets Predeclared, whatever the file says): `UserDocument1.Show`. `New` makes more.
- **What the compiler writes into each** (`FormFile.WriteDocument`): `@born`, which stands in for Class_Initialize and calls `UserDocument.BeginLife`;
  `@doc`, the program's documents by name; `@drop`, after which the document's name means a new one.
- **The window** is `DocumentFrame.frm`, a form of the library, made as soon as the document is and shown by Show. It is what `Parent` gives, and it is in
  `Forms`. In it is a `DocumentView` (a PictureBox with scroll bars), and in that each document on a `DocBox`, as a UserControl on its VBControlExtender.
- **Life:** Initialize (the controls are there, Parent is not), InitProperties or ReadProperties, Resize, Show; Hide when the user goes elsewhere; when the
  window closes Hide, and Terminate as soon as the program lets go of it. `Unload` of a document is error 361: `Unload UserDocument1.Parent` closes it.
- **The viewport** (`UserDocument.LayOut`): the document is as large as the viewport, but not smaller than MinWidth and MinHeight (at first the size in the
  `.dob`). What does not fit is scrolled, with the bars that ScrollBars allows. Resize comes when the document or only the viewport has another size, Scroll
  whenever the viewport has another place, also by SetViewport. MinWidth, MinHeight and the small changes count in the units of ScaleMode.
- **Hyperlink:** NavigateTo, GoBack and GoForward reach `DocumentFrame.Travel` through `Form.Travel`, also from a UserControl on a document. A target is the
  name of a document, with or without `.vbd`, or a `.vbd` file, which says itself what it is of; anything else goes to the system. A document
  that is loaded but not shown moves into the window; one in another window comes to the front there. Going on after GoBack ends the documents that were
  further on. The window gets Back and Forward buttons with the first way back; Alt+Left and Alt+Right do the same.
- **Files** (`Documents.bas`): `<name>.vbd` beside the program, or the file that NavigateTo named: a header, the document's name, and the bytes of a
  PropertyBag. After PropertyChanged the document is saved, without a question, when the user leaves it or closes the window. A file that another program made
  (VB6's own `.vbd`) counts as none and is never written over: the user is told.
- **Menus** of a document are in its window while it is seen: the frame answers `HasMenus`, `Shortcut` and `BarShown` with the document's.
- **In a component** a document with VB_Exposed = True is a class like others, also when it is the only one: others see its own Public members and events, not its
  controls nor what it has from UserDocument.
- **Tested** in `tests/step9/documents`.

## Data binding

`DataSource`, `DataField`, `DataMember` and `DataChanged` of a control, and the `DataBindings` of a UserControl or ActiveX control. What VB6 does is in
`vb6-lang/23-components.md`.

- **DataBinding.cls:** one object for each property that shows a field. A control without a field has none. `FormData.BindProc` and `DataProc` are the
  hooks through which controls and forms tell what happens; the first DataBinding and the first Data control set them, so other programs hold nothing.
- **Feed.cls:** records whose current one is shown. It holds its DataBindings by address, and they hold it. `Feeds.FeedOf` makes one of a Data control,
  an ADO Recordset, or what a data source gives.
- **Writing back:** when the record moves, not when the focus does. DataChanged = False drops the change. The program's own recordsets
  tell nothing by themselves: after each message and each DoEvents the Feed looks whether the record is another one.
- **The program's classes:** the compiler lets a class with DataSourceBehavior or DataBindingBehavior extend `DataSourceClass`, `DataBoundClass` or
  `DataClass`, and with Persistable = 1 as well `KeptSourceClass`, `KeptBoundClass` or `BoundClass` ("Persistable classes"); `SourcePart` keeps the DataMembers and what GetDataMember gave. A UserControl has the same through `UserControl.cls`.
- **ActiveX controls** (`HostBinds.bas`): the type information names the bindable properties, IPropertyNotifySink tells of changes.
- **What Feed asks by name** of the records (`Fields`, `Value`, `BOF`, `EOF` ...) is kept in the program's own classes by `Compilation.BoundNames`.
- **For other programs** (`Givers.bas`, interfaces of Microsoft's MSDATSRC.TLB): a class or UserControl with DataSourceBehavior 1 has the interface
  DataSource, a class with DataBindingBehavior a connection point for IPropertyNotifySink, also in a normal program, so
  `Set rs.DataSource = MyObject` works with ADO. `SysCom.DataFace` is the hook; the first such object sets it. GetDataMember is raised once for each
  name until DataMemberChanged. `Listeners.cls` holds who wants to be told.
- **Sources of other programs:** `Feeds.FarFeed` asks their DataSource for an object with Fields and uses that itself, so everybody shares the
  current record; only when they do not give one (VB6's do not) an ADO Recordset is made of the source. `FarSource.cls` listens for each DataBinding.
- **BindingCollection.cls, Binding.cls:** the component MSBIND.DLL of VB6, which has no 64-bit version. A Binding extends DataBinding, with an object of
  any class in place of the control. A reference to MSBIND.DLL is accepted, and `MSBind.` before a name taken away.
- **Differences from VB6** (measured, m182 and m183): CanPropertyChange is True when nobody listens (VB6: False, but True in a UserControl); the
  listener gets the member's number with OnRequestEdit (VB6: -1); a source gives more interfaces of its Recordset; BindingCollection raises Error when a
  property refuses the value of a record that is moved to (VB6 says nothing), and a value of a wrong type is error 13 (VB6: 42002).
- **Forms of several threads on one ADO Recordset:** ADO calls its listeners by messages, and may bring those of all threads to one of them. What listens
  (`Feeds.SinkNew`) knows its thread: an event that arrives on another one only leaves a note and rings (`Carry.CarryLook`), and the home looks itself
  where the records stand. It does so also before each call of another thread (`Carry.BeforeCall`), so who moves the records and then reads a control gets
  the new value. What a control had changed is written where the records stood, through a clone; calls wait meanwhile (`Carry.CarryAlone`), as ADO takes
  messages while it writes. ADO does not bear a thread that connects with a Recordset or leaves it while another one reads it: `JoinBegins`, `ReadBegins`. Each DataBinding listens to its source a second time
  (`FarSource`), under the same rules.
- **Not yet:** OLE DB providers.
- **Tested** in `tests/step9/data`, and with other programs in `tests/step8/sources`.

## Persistable classes

A class module with `Persistable = 1` can be stored in a PropertyBag, in any kind of project (`vb6-lang/23-components.md` "Persistable classes").

- **What it extends:** `PersistableClass` (`SourceModule.TakeBehaviors`), which has the events InitProperties, ReadProperties and WriteProperties and
  PropertyChanged. What a class has from such a class of std-lib's only the class itself sees (`Compilation.BehaviorSlots`): not other modules, not the
  type library, not a class that implements it.
- **New** calls `$fresh`: `$new`, then `KeptBorn`, which raises InitProperties. An object that is read back is made with `$new` and gets ReadProperties.
  A component gives others raw objects; they ask for InitProperties through IPersistStreamInit::InitNew, as for any component (`SysCom`).
- **In the bag** an object is a `KeptObject`: the CLSID, and what the object wrote when it was stored. Each ReadProperty makes a new object of that. The
  CLSID is that of the component's type library, else one that follows from the names of project and class, so other builds read the same bytes.
- **The bytes** of an object: the length of its own PropertyBag's Contents (4 bytes), then those. What VB6 writes there is not known.
- **Objects of components** are stored through IPersistStreamInit or IPersistStream (`Kept.FarKept`, `FarBack`), and a component's Persistable classes have
  these and IPersistPropertyBag (`KeptReady`). A component that the program names is found beside it as with New, any other as it is registered.
- **An error** that WriteProperties or ReadProperties does not handle ends the program, as in any event procedure.
- **Only what is used:** `[@Handled]("@KEPT", "")` is true in a program with such a class, `[@Handled]("@COM", "")` in one that has to do with COM.
- **Tested** in `tests/step8/persist`.

### DataFormat

`StdDataFormat.cls`, `StdDataValue.cls` and `StdDataFormats.cls` are the classes of VB6's library StdFormat, the same on both systems; the reference to
MSSTDFMT.DLL in a project is accepted, and `StdFormat.` before a name taken away. What VB6 does was measured (m167) and is in
`vb6-lang/23-components.md`.

- **Where it is:** a DataBinding holds the format, made at the first question for it (General: the value as it is). `Shown` makes of a field's value
  what the property gets, `Taken` the way back; both raise the event that may change the value. One format can serve many controls.
- **From a `.frm`:** `FormFile.ReadFormat` turns the DataFormat block into `FromFile`, also one inside DataBindings.
- **Back from a text:** `LocalTexts.bas` reads numbers and dates as the user's system writes them. CDbl and CDate are the same everywhere and do not
  read those. The text that stands for Null gives Null. A text that does not fit stops the move, and the field's value is shown again.
- **Error 545** when a value cannot have the format, at binding; on a move the control is left empty.
- **The page** StandardDataFormat is `FormatPage.pag`.
- **Not as VB6:** numbers and dates without a format are written as CStr writes them (UBE's CStr is the same on every system); a Boolean in a TextBox is
  `True`, not `-1`; `Set DataFormat = Nothing` is error 5; `StdDataFormats.Add` without an Index appends; a Format event that gives Null leaves
  the control empty (VB6 hangs).
- **Tested** in `tests/step9/formats`, and with fields of the database engine in `tests/step9/data`.

## The Data control

`Data.cls` is the four buttons and the properties, `DataSet.cls` the recordset. What VB6 does is in `vb6-lang/22-controls-b.md`; it was measured with
m79 and m164.

- **The engine** is DAO, made by its name `DAO.DBEngine.120`. Where that is not, also on Linux, every open gives error 429: from code as an
  error, at the start through the Error event.
- **Data1.Recordset** (`DataSets.bas`) is an object with the table that DAO describes for its Recordset. Each member calls the same one of DAO's object.
  Those that leave or change the record go between `DataSet.Before` (Validate, writing back) and `After` (the controls, Reposition), so moving by code and
  by the buttons give the same events. DAO's object must know that interface; one that does not is only used by names.
- **Not as VB6:** a move that Validate changed to another one also gives Reposition; at BOF and EOF the controls are empty after a button too; DAO's own
  error number comes for a missing table.
- **Tested** in `tests/step9/data`, with Microsoft's Access Database Engine 2016 (64-bit), with the DAO 3.6 that is part of Windows, in a process of its own, and with no
  engine at all.
- **The engine is optional** (owner, 2026-12-29): "UBE must work just as well without it. And for a future update, we should make our own version of
  it." Nothing else asks for it: binding to the program's classes and controls, DataFormat and the OLE container work without. A type such as
  `DAO.Recordset` needs the type library that the project refers to, as in VB6; `As Object` needs nothing.

## The OLE container

`OLE.cls` is the control, the same source on both systems. `win-lib/OleBox.bas` is all that calls OLE; the one in `lin-lib` says that there is none, and
operations give error 429. What VB6 does is in `vb6-lang/22-controls-b.md` (m165, m166).

- **COM:** a program with a variable of the class OLE or Data has COM (`Compilation.OwnsOthers`), as those hold objects of other programs.
- **The site** is one block with IOleClientSite, IAdviseSink, IOleInPlaceSite and IOleInPlaceFrame. It has its own count, and outlives the control when the
  object still holds it. What the sink hears becomes Updated at the next message, not in the middle of the server's work.
- **Drawing:** OleDraw, or a metafile for `Picture`. While the object is open in its own window the control is hatched.
- **In place:** the object's window is a child of the control. The form's menus with a NegotiatePosition are put together with the object's
  (`BfMenus`). `OleBox.GuestMenu` sends the messages of the object's menus to its window: with OleSetMenuDescriptor
  the commands came to the form. Toolbars of the object are refused. `BoxKey` lets the object take keys first, as `HostKey` does for ActiveX controls.
- **Files:** SaveToFile writes 32 bytes (32, the size, the times of making and saving, 0, 0) and a compound file, as VB6. The `.frx` has 24 bytes: 32-bit
  size at 2, the two times at 6 and 14. ReadFromFile knows both, a compound file alone and OLE 1's stream. A bound field gets what Access writes: a head
  with the class (15 1C ...) and OLE 1's stream.
- **Names of parameters:** VB6 calls those of ObjectMove Left, Top, Width and Height.
- **Not as VB6:** where OLETypeAllowed forbids an object there is error 31032 or 31024 instead of a message box.
- **Tested** in `tests/step9/olebox`.

## Inheritance

VB6's forms and controls extend classes of its own. UBE's do the same, so the compiler knows inheritance. It is internal: a std-lib
class says `Inherits Control`; a form extends `Form` because it is a form. Programs have no such statement.

- **Finding the bases** (`Compilation.FindBases`, before the classes are built): each class gets its base; a circle is an error. An
  unqualified name of an inherited member in the class's code becomes `Me.Name`, and so does an own member that a derived class
  replaces; local names go first.
- **The layout:** the object starts with the whole of the base (its fields, interfaces, event list), so a method of the base runs on it
  unchanged. Then come the own interfaces, the own event list and the own fields.
- **The vtable** starts with the base's slots. A std-lib member with the name, kind and parameters of the base's takes its slot. Friend
  members of classes in a chain have slots too, so that a base can call what a derived class does (not listed for late binding).
- **A program's class** may not have a member with an inherited name ("X is already a member of Y, which Z extends"), as in VB6 (m134).
- **The class info** lists the bases among the interfaces with distance 0, so `Set`, `TypeOf` and `ObjCast` need nothing more.
- **Life:** `$new` runs the base's Class_Initialize first; at the end the own Class_Terminate runs, then the base's; the own fields are
  freed, then the base's.
- **Events:** those of the base come first and keep their numbers. A handler table holds its length, so a class can be told of events its
  table does not know (`Runtime.EvNext`). A WithEvents variable of an extended class takes derived objects.
- **Not possible:** Public variables and `Implements` in a base; calling the base's own version of a replaced member (give it another name).
- **Tested** in `tests/step9/inherit`.

## Only what is used

Std-lib is large, and most programs use little of it. Its code is made only when something needs it (`Compilation`: `Take`, `PendingModules`).

- The program's modules are made first. Each reference to a std-lib procedure, class or module variable is noted, by all threads at
  once. Then rounds follow: every module with something new asked of it makes that, until a round asks nothing.
- **Methods:** a method called through a vtable is made when some class that has it is made and the slot is called on that class or one
  it extends or implements (`SlotWanted`). Slots nobody calls are null, so `Console.WriteLine` alone does not bring the keys and colors.
  Late binding by name keeps the members of the class's table.
- **A class that is only named** (`TypeOf x Is Form`, a variable of its type that is `Set`) and of which nothing makes an object brings none of its
  members: `CodeGen.WriteNamedClasses` writes a class info for it that has only its name. So library code may ask about classes of any size.
- A module nothing asked for makes no object file at all. The result does not depend on the number of threads: what is made is written in
  the order of the source.
- **`-whole`** makes all of std-lib, so that errors anywhere in it are shown. For work on std-lib.
- An empty program takes 1.8 s to build instead of 6.1 s.

## Forms

Parts 1 to 3 of the order below are done; the rest is the plan.

What a form does is fixed in vb6-lang `20` to `22`; what names mean inside a form was measured in m134. This is how it is built.

- **The classes** are UBE code in std-lib. `Visual` holds what forms and controls share (window, name, colors, font, mouse, keys, position).
  `Form` extends it, and `Control`; `CommandButton`, `TextBox` and so on extend `Control`. Members that draw are handed to an object made
  when first needed, so a program that draws nothing carries no drawing code.
- **Each class has exactly VB6's members.** `Hides name name ...` in a std-lib class takes inherited members and events away from
  programs, `Shows ...` gives them back to a class further down. A hidden member is unknown to the program: a compile error, error 438 when
  late, and `Combo1_MouseDown` is an ordinary procedure. `Shows` does not make a Friend member Public.
- **The `.frm` header** (`FormFile.cls` reads it, and `.frx`) becomes UBE source after the user's code, so line numbers stay right:
  a `WithEvents` variable for each control, and hidden procedures that make the controls and set their properties.
  No program carries a reader of form files. Properties that are read-only when the program runs have Friend Lets for this.
- **Loading:** the variables of an unloaded form are Nothing. A reference to one, or a Public member of `Form`, loads the form first.
  A control's variable cannot be `Set` ("Invalid use of property").
- **The form's own events:** `Form_Load` and the others are the handlers of a table for the prefix `Form`, connected to the object itself
  without a count. Form_Initialize and Form_Terminate take the place of Class_Initialize and Class_Terminate.
- **Handlers** must have the event's parameters; an empty one is let through, as in VB6.
- **Events beyond VB6's** (owner, 2026-12-28): "You may add more events that VB6 normally doesn't support. All system-events that exist on
  Windows and Linux should ultimately be supported." So every message or signal the systems give a program gets an event with the same name,
  arguments and order on both: on the form or control it concerns (mouse wheel, enter, leave, move, dropped files, touch), or on the program
  (power, display, theme, settings, session, devices, clipboard). What only one system has is an event there and never comes on the
  other. Old code stays as it is: a procedure with the name of such an event but other parameters is an ordinary procedure, where for
  one of VB6's own events that is an error.
- **Names:** an inherited property without parameters, written with arguments, is std-lib's function of that name when there is one:
  `Left(s, 2)` in a form is the function, `Left` alone the form's place.
- **`As Form` and `As Control`** know the common members; any other member is found by name when the program runs, as in VB6.
- **Control arrays** are objects of std-lib (`ControlArray.cls`) with the elements' class known to the compiler: for each array the made
  code has a property `Name@(Index)` of that class, and `Name(i)` is read as that. Every element raises its events itself; for a handler the
  compiler makes a small procedure that finds the form and the Index of the element (`FormData.ElementForm`) and calls it with `Index` first.
- **Controls.Add** makes its controls in `ControlKinds.bas`: a program that uses it has all of them. `ControlList.cls` is `Controls`.
- **The layers:** the shared code is written once against a small part of the Windows API (windows, messages, GDI). In win-lib these are
  Declares; in lin-lib a module of the same name has procedures with the same names that do the same over X11. So what happens, and in which
  order, comes from the same code on both systems.
- **The files:** `FormData.bas` has the window procedure, the messages, focus and the errors of forms; `VBGlobal.bas` Load, Unload and
  Forms; `Visual.cls`, `Form.cls`, `Control.cls` and a class for each control; `Scales.cls`, `StdFont.cls`, `Screen.cls`, `ObjectList.cls`
  (Controls and Forms); `win-lib/Win32.bas` the part of the Windows API.
- **Life:** a form is not loaded, being made, loaded or being unloaded. Unload destroys the windows only: the objects of the controls
  live as long as the form's object, and are given their first properties again at the next Load.
- **Focus events** are queued when Windows moves the focus and raised from the message loop, as VB6 does: a handler then sees the focus where
  it ended.
- **Labels and Images** have no window (`Windowless.cls`). What they stand on draws them; a part drawn again only for a label raises no Paint.
- **Containers:** `Board.cls` is what a form and a PictureBox have in common: the controls without a window on it, the mouse, painting, and
  the messages of the windows on it. A control knows its container (`BoxOf`); the form's list has them all, in `.frm` order.
- **Drawing:** `Line`, `Circle`, `PSet`, `Scale` and `Print` are statements of their own (`Parser`), which become calls of methods with VB6's
  `Flags` first (m137), so late calls look the same as VB6's. The items of a Print are laid down as for Print # (`ItemTexts` in `Files.bas`).
  `Canvas.cls` does the drawing: `Visual.Surface` makes one when a program first draws, prints, or sets a picture. It draws on the window, on
  the context of WM_PAINT, or with AutoRedraw on a 32-bit bitmap in memory that WM_PAINT copies (what waits is painted before AutoRedraw
  goes off, so Cls and then `AutoRedraw = False` shows the cleared form, as VB6). Pens and brushes are made when needed and
  kept until a property changes. Places are kept in whole twips (`Scales.cls`), as VB6 does.
- **Pictures:** `StdPicture.cls` holds a bitmap (32 bits, color times alpha), an icon or a metafile, and the bytes of its file.
  `Pictures.bas` tells the kind of a file and reads BMP and GIF, `PicPng.bas` PNG, `PicJpeg.bas` JPEG (also progressive and CMYK). JPEG is
  calculated as the usual library does it (its exact integer transform and its smooth enlarging of the colors), so every pixel is VB6's.
  The readers are UBE code, so Linux gets the same pixels.
- **Data of a `.frx`:** each value becomes a constant of the program (its length, then its bytes), and the made code sets the property from
  it (`Pictures.PictureData`, `TextData`). The bytes never go through the source text: `[@Data](n)` is the address of the n-th.
- **The program's icon** is that of the form named by `IconForm`, or UBE's own: `ResFile.bas` puts it among the program's resources (see "Resources").
- **A graphical button** is an owner-drawn button of Windows; `CommandButton.DrawFace` draws it (sizes: `21`, "Style, pictures, MaskColor").
- **Buttons:** `Button.cls` is what CommandButton, CheckBox and OptionButton share; `Frame.cls` is Windows' group box with a `Board`, as a
  PictureBox. `Shape.cls` and `Line.cls` have no window (`StrokeData.cls` has their pens and brushes). `ScrollBar.cls` counts for Windows from 0.
- **Lists:** `ListControl.cls` is what all have in common, `BoxList.cls` those that are Windows' list box, `DropList.cls` those that are its
  combo box. Windows' control is the only place where the items are. `ListControl` speaks in messages of a list box (`Ask`), a `DropList`
  turns them into those of a combo box. What the user does goes through `ListControl.Native`: Windows first, and when it is completely done
  the events that came of it: Click, Change, Scroll. A combo box's text and list are windows of their own; their messages come to the
  control through `PartProc` and `PartMessage`.
- **The mouse wheel** goes to the control under the mouse, and when that has no use for it to what it stands on. `MouseWheel` comes before
  anything scrolls; Delta 0 stops it.
- **Menus:** `Menu.cls` is a control without a window; `MenuRow.cls` is one of Windows' menus with the items that stand in it, `MenuBar.cls` the
  row of the form's titles with its shortcuts. A hidden item is not in Windows' menu at all; it comes back at its place, which follows from
  the order in the form. `MenuRow.Fit` puts in and takes out only what has changed, so a menu that is open keeps the chosen item. On Linux
  `MenuBars.bas` does the menus itself: a change marks the open panes of that menu (`Touched`) and moves the chosen place with its item; `Settle`
  measures, places and draws them again, once for all changes before the next turn of the menu's loop, on the thread that has the menu open.
- **MDI:** `MDIForm.cls` is a Form around Windows' MDICLIENT window. A `.frm` with `MDIChild = -1` extends the internal `ChildForm.cls`, whose
  `[@mdi]` (the project's MDI form) the compiler writes. Both differ from a Form by hooks (Friend members they fill anew: `ShowWindowAs`,
  `HideWindow`, `PutBar`, `Rest`, `RestArea` ...), so a program without MDI carries none of it. The menu bar belongs to the MDI form
  (`ShowBars`): the active child's, else its own.
- **OLE drag and drop** (std-lib `DataObject`, `DataObjectFiles`; win-lib `OleDrag`, `Transfers`): the first use of a member that has to do with it sets
  `FormData.OleProc`, so other programs do not contain it. One IDropTarget serves every form window (registered with the form at the top) and finds the
  control under the mouse itself, as VB drag and drop does. The COM objects are records whose vtables hold functions by AddressOf. `Transfers`
  turns values into what the system passes on and back; the Clipboard uses it too. What the program drags to itself does not go through COM.
  A bitmap that is only promised is listed as PNG too (`DataObject.IsClear`), as the list cannot change during the drag; `SolidPng` makes the file when
  nothing shows through the answer.
- **The Clipboard:** `Clipboard.cls` over win-lib `SysClip.bas`. A picture that something shows through goes twice, as the
  plain bitmap on white and as a PNG file (`StdPicture.ClearPng`: the file it came from, or `PicPng.EncodePng`, not compressed: 0.1 to 0.2 s for
  1920 x 1080). On Linux the two stand one behind the other in one block (`Transfers`). `Screen.Fonts` and `Printer.Fonts` come from `FontNames.bas`; the list is read again after
  WM_FONTCHANGE.
- **The printer:** `Printer.cls` is a `Visual` like a form, so it draws with the same `Canvas`; what is special to it goes through hooks of `Visual`
  (`OpenContext`, `CloseContext`, `Inked`, `NextSheet`, `FontFor`, `FaceFor`). `Canvas` counts in the resolution of its device (`SetPaper`), which
  for windows is the screen's. `PrintData.bas` keeps the open documents, and `Runtime.PrintAtEnd` prints them when the program ends.
  `SysPrint.bas` holds what is the system's own; `win-lib` and `lin-lib` each have one, as they have a `SysClip.bas`.
- **`Printer` can be set,** the only one of the predeclared objects (`CodeGen`). A Declare's library name keeps an ending it has (`winspool.drv`).
- **Timers** are kept in `Timers.bas`; `Tips.bas` shows the tool tips.
- **What only some programs use** (default button, access keys, labels) is a Friend member of `Control` with an empty body that the class
  in question fills, so a form with a TextBox carries no CommandButton.
- **The hooks** `FormLoop` and `FormMessage` in `Runtime.bas` are set by the first form: a program without forms carries none of this.
- **Optimizing:** a procedure with a handler and more than 200 statements is compiled without LLVM's optimizer: a Sub
  Main with 400 of them took 50 seconds, now less than one.
- **Tested:** `FormUse` and `Looks` (`tests/step9/forms`) and m135 are compiled by VB6 and by UBE and run in the VM: events, order, errors
  and looks differ only on purpose (their READMEs). `tests/step9/forms/names` has the compile errors.
- **The message loop** runs after Main while a form is loaded; `DoEvents` gives the number of visible forms. Forms belong to the thread that
  made them: another thread gets error 5.
- **The order of the work:**
  1. Inheritance in the compiler. Done (see "Inheritance"; also "Only what is used").
  2. `.frm` files, the form's life, the message loop; CommandButton, Label, TextBox (Windows). Done.
  3. Scales, drawing, Print, fonts, pictures, AutoRedraw, `.frx`; PictureBox, Image, graphical buttons. Done (`tests/step9/drawing`, m142 in
     the VM). `StdPicture.SaveAsFile` and `SetHdc` wait for part 8 (streams).
  4. Keyboard, mouse, focus, Timer; the other standard controls; control arrays. Done (m144 to m147; the Data and OLE controls come with
     part 8).
  5. Menus, MDI, drag and drop, OLE drag and drop, Screen.Fonts, Clipboard, Printer. Done (m149 to m155 in the VM; `tests/step9`: menus, mdi,
     drag, oledrag, clipboard, printer).
  6. Linux: X11, the rasterizer, text, the controls' engine.
  7. The system's events beyond VB6's: first the full list of both systems with the event for each, then the events (mouse wheel, enter and
     leave come with part 4).
  8. Components (`23`), type libraries. UserControls inside a program with AsyncRead, PropertyBag, Hyperlink and Licenses are done (see
     "UserControls"; `tests/step9/usercontrol`, m80 to m83 and m158 to m160), and so are using type libraries ("References") and the
     ActiveX DLL on both systems ("Components"), ActiveX EXE, making OCX ("ActiveX controls") and
     hosting them ("Hosting ActiveX controls"), property pages ("Property pages"), user documents ("User documents"), "Data binding",
     "The Data control" and "The OLE container".

### Waiting for another process

`std-lib/win-lib/SysWaits.bas` is the thread's IMessageFilter (`OleStart` sets it, not in a DLL: there it is the host's matter). It does what VB6's does
with `App.OleServerBusy...` and `App.OleRequestPending...` (vb6-lang `24`, measured in m163). The box is `OleUIBusy` of Windows' oledlg.dll, loaded when it is needed.
Tested with `vb6-lang/measure/m163-far-calls` and `tests/step8/server/FarForms.ube`.

### System events (SysInfo)

`std-lib/SysInfo.cls` is the class and the control, `SysWatch.cls` what a thread's objects share, `SysInfos.bas` tells all objects of a thread
(`Announce`); each system has a `SysEvents.bas`. On Windows a hidden window for each thread gets the messages. On Linux all descriptors of a thread
(netlink, inotify, timerfd, the buses in `SysBus.cls` and `SysSession.bas`) are in one epoll descriptor, `SysProc.WatchFd`, which DoEvents and the
waiting for messages look at too.

- **Only what is used:** `If [@Handled]("SysInfo", "NetworkChanged") Then` in std-lib is decided by the compiler (`CodeGen.GenIf`,
  `Compilation.EventHandled`): without a handler for that event anywhere in the program the part is not made, and what only it uses is not in the program.
- **Handlers:** an event's LongPtr may be a Long in the handler, as VB6's control has it (`ClassGen.HandlerFits`, `WriteAdapter`).
- **The end of the session:** SysInfo hears of it first (`SysLin.EndCatcher`), then the forms (`EndNext`, `XEvents.OnSignal`).
- `Object=...SYSINFO.OCX` in a project needs nothing: the class is built in (`SysInfoLib.` before it is taken away).

### Window events beyond VB6's

The list and the state are in `vb6-lang/26-system-events.md`; the test is `tests/step9/events`.

- **Names of old programs:** `ClassGen.IsNewEvent` names them. A procedure with such a name whose parameters don't fit is an ordinary procedure.
- **Cost:** all are inside `If [@Handled](...)`, so a program without a handler has none of the code.
- **WindowMessage** is raised at the start of `FormData.WindowProc`, before anything else looks at the message.
- **ContextMenu and Help** go upward in `Board.MenuAsked` (what has no window), by Windows' own WM_CONTEXTMENU to the parent, and in `Helps.HelpAsked`.
  The form is the last: from an MDI child Windows would go on to the frame.
- **The "?" pointer:** Windows sends WM_HELP for a click on a window inside the form only. A click on the form itself is left in the queue;
  `Form.ClickedForHelp` takes it and sends WM_HELP, which finds the Label under the mouse.
- **Dragging on Linux** is done by the window manager. `XEvents` makes Windows' messages of its notices (`TellPull`, `PullTurn`); a changed rectangle is
  set when the button is let go, as the window manager overrules it before.
- **A mouse that rests while windows change:** Windows itself then sends one WM_MOUSEMOVE, with its WM_SETCURSOR before it, to the window that is below the
  mouse now or has the capture; X tells nothing, as only top windows are X windows. Whatever shows, hides, moves, sizes or restacks a window, gives it
  a shape or ends the capture sets `XEvents.MouseCheck`, and `RestingMouse` sends the message 10 ms later, once for all that changed. The pointer,
  MouseEnter, MouseLeave and the tool tips follow from it. **Tested** in `tests/step9/resting`.

- **Two connections to the X server:** libX11's serves the forms. What it does not tell comes over `XWire.cls`, which speaks the X protocol over the
  server's socket itself: for SysInfo `XNotices.bas` (looked at through `WatchFd`), for fingers `Fingers.bas` (looked at in `XEvents.ReadX` and
  `WaitForX` through `TouchProc` and `TouchFd`). Both connections can ask about the same windows, after an XSync.
- **Fingers:** `Touches.bas` (both systems) gets Windows' WM_POINTER... and WM_GESTURE. On Linux `Fingers.bas` makes them of XInput 2. Once a window asks
  for its fingers the server makes no mouse of them, so what nobody deals with comes back through `WinProc.PlainProc`, and the XTEST extension
  presses the mouse; that way menus, drags and the window manager see a real one. With Zoom or Rotate the press waits until the finger moves 10 pixels
  or goes up. A pen's mouse events do come of themselves: each belongs to a stroke (`Entry.Stroke`) and is dropped if the program took that.
- **Input methods:** `Compositions.bas` (both systems) gets WM_IME_...COMPOSITION. On Linux `InputMethods.bas` makes them of XIM's callbacks, which only note
  what they are told, as they run inside libX11; `TellComposition` tells it after the event. The text and its end may come in either order.
  `EditState.Compose` puts the text into the text box, others show it in a small window (`InputMethods.ShowBox`).

### The look of the controls

Every program has today's look; `VisualStyles=0` (`#Set VisualStyles = No` in a single `.bas` file) gives it VB6's classic one. The test is `tests/step9/styles`. A program whose
manifest is not made by the compiler has the look that this manifest asks for ("The manifest" below).

- **The compiler** adds the dependency on common controls 6 to the manifest. The library reads `ProjectStyled`, so a project with the classic look has none of the code.
- **`Styles.bas`** in `win-lib` draws what the library draws itself, with Windows' own parts (uxtheme). `StylesOn(hWnd)` asks the window: a component in a program without
  common controls 6, the user's setting, and `SetWindowTheme hWnd, "", ""` all give the classic drawings.
- **What VB6 programs with a manifest do wrong and UBE does not:** the ForeColor and BackColor of a CheckBox, OptionButton (`Button.DrawMarked`, in place of Windows'
  drawing by NM_CUSTOMDRAW) and Frame (`Frame.DrawBox`); graphical buttons (`Button.DrawFace`; one with a BackColor of its own is flat with a thin line), lists with check boxes and
  the Data control look like the others; sunken edges are a thin line (`FormData.WindowProc`, WM_NCPAINT); on a dark BackColor lines and disabled texts are made from the control's
  own colours.
- **Property pages and dialogs of the library** take Segoe UI 9 then (`FormData.StyleFonts`). The fonts of the program's own forms stay as the project says.
- **Linux:** `lin-lib/Styles.bas` draws it itself, as there is no theme to ask: white faces with a gray line and round corners, thin edges, scroll bars without
  raised parts, blue marks with soft edges. The controls' files (Buttons, ScrollBars, Frames, ComboState, MenuBars) ask `WindowLook`: `LOOK_CLASSIC`, `LOOK_LIGHT` or `LOOK_DARK`.
  With `VisualStyles=0` nothing of it is in the program, and every pixel is that of the classic look.
- **`SetWindowTheme` on Linux:** a program's `Declare ... Lib "uxtheme"` is answered by the library unless the project has `VisualStyles=0` (`SysLin.SysLoadLibrary`). Names that begin with `DarkMode` give a window the
  dark look, `""` and `" "` the classic one, 0 the project's. A top window gets a dark title bar too (`_GTK_THEME_VARIANT`). As on Windows it changes only that window, and the program sets BackColor and
  ForeColor itself. Message boxes have one look.

### The manifest

Windows reads from a program's manifest how to run it. The compiler makes one for every EXE (`ResFile.AddManifest`, resource 24 number 1), from the lines of the project, which are
also `#Set` lines and can be given with the option `-set Name=Value`. A line that is missing leaves Windows' own default. The test is `tests/step7/manifest`.

| Line | Values |
|---|---|
| `VisualStyles` | 0, 1 (the default) |
| `ExecutionLevel` | asInvoker (the default), highestAvailable, requireAdministrator |
| `UIAccess` | 0, 1; Windows starts such a program only when it is signed and installed in a protected folder |
| `DpiAwareness` | unaware, system, perMonitor, perMonitorV2 |
| `ActiveCodePage` | UTF-8, Legacy, or a language (da-DK) |
| `HeapType` | SegmentHeap |
| `GdiScaling`, `LongPathAware`, `HighResolutionScrolling`, `PrinterDriverIsolation`, `DisableWindowFiltering` | 0, 1 |
| `Manifest` | a file that is used as it is, or none |

- **Which one:** a manifest in the `.res` file decides alone, as with VB6; then the file of `Manifest=`; then the lines. The compiler warns of lines that so have no effect
  (`Driver.PickManifest`).
- **A library** (DLL, OCX) has the settings of the program that uses it. It gets a manifest, number 2, only when its project says `VisualStyles=1` or names a file.
- **It always says** asInvoker and Windows 7 to 11: without the first Windows guesses from the file name that a `Setup.exe` needs an administrator and turns on its
  virtual folders, without the second it tells the program that it runs on Windows 8.
- **UTF-8 as the code page:** strings for `Declare` are UTF-8 then. Files that are not UTF-8 and strings in records keep the code page of the user's language
  (`SysPages.FilePage`), so old files stay readable and records keep their length.
- **Linux and `-bare`:** no manifest.

### RightToLeft

It works with every system language, where VB6 has it only on a Hebrew or Arabic Windows (elsewhere it reads False). What is mirrored is VB6's choice there, measured
in m180; the test is `tests/step9/righttoleft`.

- **By Windows' styles:** each class names what it adds to the extended style (`Control.SideStyles`: WS_EX_RIGHT, WS_EX_RTLREADING, WS_EX_LEFTSCROLLBAR) and to the
  style (`SideKind`: BS_RIGHT). `MakeWindow` puts them on (a text box gets them just after: made with them it has no bar below), `SideTurned` changes them in a window that exists; VB6 makes the window again, which loses what is selected.
- **By the library:** Label, graphical buttons and lists with check boxes are drawn with DT_RTLREADING; `ScrollBar` counts from the other end.
- **Menus:** `MenuRow` puts the items of the bar in from the last to the first, all at the right (MFT_RIGHTJUSTIFY); the rows of a popup have MFT_RIGHTORDER.
- **On Linux** `lin-lib` gives those styles the meaning they have on Windows, at the start and when they change (WM_STYLECHANGED). The order of the characters of a line is
  Unicode's with Windows' own rules for brackets and for numbers beside Hebrew (`FontText.LevelsOf`, `OrderOf`, `PlacesOf`); text box, list, menu and `TextOutW`
  all use it, so a caret, a click and the arrow keys also go right in Hebrew text without RightToLeft. Every text of up to six characters of six kinds was
  compared with Windows: 151 of 111972 differ, all with a bracket that has no partner or with pairs right after each other. In menus only what is drawn is mirrored; where they open
  and the keys Left and Right are as always, as on Windows. One difference is meant: dragging out of a turned list with columns scrolls towards the mouse; Windows'
  scrolls away from it. The comparisons are in `tests/step9/righttoleft/linux`.
- **Not at all:** PictureBox, VScrollBar, what Print writes, and where controls stand.

### UserControls

What they do is in `vb6-lang/23-components.md`; the tests are `tests/step9/usercontrol` and the measuring projects m80 to m83 and m158 to m160.

- **Two classes for each `.ctl`:** `Mini` is the user's class and inherits `UserControl` (which inherits `Form`: a drawing area with controls on it). `Mini@`,
  made by the compiler right after it, inherits `VBControlExtender` (which inherits `Control`) and is what the form has: `Dim x As Mini` and
  `Form1.Mini1` are of this class. It makes the inner object (`[@inner]`) and holds it in `mInside`; the inner one knows it by `mOuter`.
- **Members** are looked for in the extender, then in the inner class; `Default`, `Cancel` and `Align` first in the inner one (`CodeGen.MemberOwner`, `Late.Find`).
  The class info of `Mini@` ends with that of `Mini` and where `mInside` is. Error texts leave the "@" out.
- **Life:** the extender lives as long as the form object. Each load makes the inner object anew (`VBControlExtender.Build`): Initialize, Resize, ReadProperties or
  InitProperties. Unload hides the form's window, then ends one control after the other: Hide, then it is released. What stands on one ends
  before it, the topmost first (`Components.CloseContents`): its window goes with that of the control it stands on.
- **Show** is a message that the control posts to itself (32770), so it comes after `Form1.Show` returned and before the focus events: after a message
  `FormData.MessageTaken` tells focus moves only if it was a key or the mouse.
- **Events** go to two lists: that of the extender (the form's handlers), then that of the inner object (`Runtime.EvNextOuter`).
- **A form's code is not run while building:** ReadProperties gets what the `.frm` says.
- **BackStyle 0** (`SeeThrough.cls`): the window has WS_EX_TRANSPARENT, so its container and what lies under it paint into its area too. The order must be from below
  upward, which Windows does not promise among several such windows, so `Board.Paint` sees to it:
  - before such a control is painted, `FormData.PaintUnder` paints what is under it and still waits;
  - after anything is painted, `FormData.PaintOver` has the ones above it painted again, with the windows in them;
  - its own change begins with what it stands on: `UserControl.Spoil` goes to the container.
  The mouse is let through by HTTRANSPARENT (`UserControl.IsHit`). What was painted, for HitBehavior 2, is found by comparing the pixels before and after Paint;
  it adds up until the control changes, as it may be painted over itself.
- **AsyncRead:** `Downloads.bas` starts a thread for each transfer, which nobody waits for (`Thread.LetGo`). It fills a `Download`, which has a lock; the control is
  told by a message (32771) and takes the news from there. `SysWeb.bas` of each system does the transfer. To stop one, its handle or
  socket is closed under it.
- **Messages between threads on Linux:** the tables of windows belong to a thread, so `PostMessage` to another thread's window goes through one inbox for the
  program (`XEvents.PostAway`), and wakes the thread the window belongs to.
- **AddressOf-like calls between modules** (`DownloadProc`, `ControlProc`) keep the code of what a program does not use out of it.

### Forms on Linux

The shared code of forms and controls speaks to the module `Win32`. On Linux that module (`std-lib/lin-lib/Win32.bas`) has procedures with the names,
parameters and meaning of Windows' functions. Behind it stand these parts, each in files of its own in `std-lib/lin-lib/`:

| Part | Files | What |
|-----|-----|-----|
| Windows | `Win32.bas`, `XWindows.bas`, `WinPos.bas`, `WinParts.bas`, `WinProc.bas`, `WinData.cls`, `WinKind.cls` | the tree of windows, messages, focus, places and sizes, painting, timers |
| X11 | `XLib.bas`, `XServer.bas`, `XEvents.bas`, `XScreens.bas` | the connection, its events as Windows messages, monitors |
| Boxes | `Boxes.bas`, `Desktop.bas`, `SysKeys.bas` | MsgBox, InputBox, the box of an unhandled error; AppActivate, SendKeys |
| Drawing | `Gdi.bas` and what it needs | device contexts, pens, brushes, bitmaps, regions, lines and shapes, blits, icons, metafiles, with GDI's exact pixels |
| Text | `GdiText.bas` and what it needs | fonts through fontconfig and FreeType, metrics, TextOut, DrawText, the list of fonts |
| Controls | `EditBox.bas`, `ListBoxes.bas`, `ComboBoxes.bas`, `Buttons.bas`, `ScrollBars.bas`, `Frames.bas`, `MenuBars.bas`, `MdiClient.bas`, `ToolTips.bas` | Windows' own kinds of window |

- **A control is a window procedure:** `Public Function EditProc(ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal W As LongPtr, ByVal L As LongPtr) As LongPtr`,
  used by AddressOf. It answers the messages, sends the notifications (WM_COMMAND, WM_CTLCOLOR..., WM_DRAWITEM) and has the styles of Windows' class
  with the classic look (no themes), at any DPI. It uses nothing but `Win32.` functions (with Windows' meaning) and std-lib. So the same file
  can be compiled for Windows, where it is compared with Windows' real control: same messages in, same answers, notifications and pixels out.
- **A held scroll bar** of a window is followed in a loop of its own (`Frames.Follow`), as in Windows, until the button is up: the control's own code never hears
  of that button. The caption, menus and drags do the same.
- **Its state** is an object of a class of its own, whose address is kept with `SetWindowLongPtrW(hWnd, 0, ...)` (each class has 8 bytes of its own);
  it is made at WM_NCCREATE and let go at WM_NCDESTROY.
- **A needed Windows function that `Win32` does not have yet** is added to both modules under Windows' name.
- **Handles** of windows are X11's ids: every window, also a control, is a real X window, so that other libraries can use it. But all drawing goes
  into one picture in memory for each top window; what changed is put on the screen when the program waits for messages, or a moment later.
- **Handles of GDI objects** are numbers from a table (`GdiHandles.bas`), always below 2^31, so an hDC also fits a Long. A number carries
  a check, so a handle that was already deleted is refused quietly, as Windows does, instead of reaching freed memory.
- **Threads:** a form belongs to the thread that made it, so each thread that has windows has its own X connection, windows, focus and
  messages (`PerThread` variables). Only the list of top windows is shared, under a lock: a helper thread shows what was drawn while the
  program is busy.
- **Monitors:** libXrandr is loaded when it is there. The main monitor's corner is 0,0 as on Windows, so X's root coordinates are moved
  by `OriginX` and `OriginY` on the way in and out.
- **Activation** uses the X server's own time (`ServerTime`), else window managers refuse the focus to a window opened by a program.
- **Signals:** SIGTERM and SIGHUP ask the forms to close: `QueryUnload` has UnloadMode 3 (vbAppTaskManager) for SIGTERM, as another process asks for the end, and 2 (vbAppWindows) for
  SIGHUP, as the session is ending. When they agree, they are unloaded and the program's code goes on, but not after an open
  MsgBox or InputBox: that has no answer then, and the program ends there as with End (`Runtime.BoxOver`; the same on Windows, which ends the program a moment later anyway).
  A `DoEvents` loop takes messages too, so its forms are asked. The program is ended with the signal (143 in a shell, 129 for SIGHUP) when it does not come to asking within 2 seconds (it computes or
  waits), and when it still runs 2 seconds after its forms are gone (the loop goes on, or another thread computes or has a box open). What the forms' events do meanwhile has no limit: a
  `QueryUnload` may show a box, an `Unload` may write files. `Cancel = True` keeps the program alive, and the next signal asks again. A signal that comes before that is decided ends the
  program at once, and so does the first one when it has no window. `SysLin.EndState` says how far it is, `SysEndIn` sets a timer of the system that sends the signal again, and
  `XEvents.OnSignal` wakes every thread with windows: the one that has the forms asks. The handlers (that one, `SysEndIn` and `SysEvents.EndCame`) may
  come at any place in the program, also inside `malloc`: nothing in them may take a lock or memory, and a local array takes memory. A Type of plain fields lies on the stack. Test: `tests/step9/linux/threadend`.
- **Only what is used:** a program carries a control's code only when it has the control: the shared code asks `Win32.EditClass()` and so on for the
  name of the class, which on Linux makes the class known on the way.
- **Tests:** what is compared on Windows runs there with the control's or drawing's own test program (`tests/step9/linux/`); the forms' tests run on Linux in
  the VM "UBE Build Mint".

### Controls drawn by GTK (`GtkControls=1`; owner, 2026-12-30)

A separate, optional set of controls that GTK 4 draws, the same on Windows and Linux. It exists only in a project that asks for it; every other program is the same to
the byte as before, and needs no library besides the system's.

**In a project:** the line `GtkControls=1`, in the code `#Set GtkControls = Yes`, on the command line `-set GtkControls=1`. The compiler then adds `std-lib/gtk-lib`:
`GtkLib.ube`, and `GtkWindows.ube` or `GtkLinux.ube`, which has the module `GtkSys` of that system. The rest of std-lib has a few lines behind
`#If GtkControls Then`: only std-lib sees that constant, and without the line in the project nothing is there. With `-bare` the line is an error.

**The form** is one of its own, GtkForm; it holds only controls of GTK, and those stand only on it. Its file is an ordinary `.frm`:

    Begin VB.GtkForm Form1
       Caption         =   "Hello"
       ClientHeight    =   3000
       Begin VB.GtkCommandButton Command1

- The classes are named as VB's with `Gtk` in front, and have VB's property, method and event names. `Command1_Click` is as always; the form's own events begin with
  its class, `GtkForm_Load`, as `MDIForm_Load` does.
- GtkForm and GtkControl do not extend Form and Control: their members of windows, drawing and OLE have no meaning here. So a variable `As Form` cannot hold a GtkForm
  (error 13); `As GtkForm`, `As Form1` and `As Object` can. `Load`, `Unload` and `Forms` know both kinds, `DoEvents` serves both.
- FormFile makes the same source from the file as for a Form, with GtkData and GtkControlArray in place of FormData and ControlArray.

**GTK is loaded, never linked.** The Declares of `GtkCalls.bas` have a library name with `~` (`"~gtk"`, `"~glib"`): the compiler calls `GtkCalls.GtkAddress` for those,
which loads the library at the first call. `GtkSys.GtkFiles` knows the names of the files (`libgtk-4.so.1`; `gtk-4-1.dll` of gvsbuild, `libgtk-4-1.dll` of MSYS2). So
the program starts without GTK. The first use of a GtkForm raises error 53, "This program needs GTK 4, which was not found on this computer (gtk-4-1.dll)", which a
program can catch. When GTK is there but does not load, the text names the file that it needs in vain: `GtkSys.MissingFile` reads what the DLLs import; a GTK that lacks a function gives 453 with its name. Texts go as UTF-8 through `U` and `GtkText`, whatever the program's code page.

**GTK has a thread of its own.** GTK works only on one thread, and it wants that thread's message queue for itself. So the library gives it one: hidden, started by the first use of GTK
(`GtkThread.GtkStart`), and no code of the program ever runs on it. It runs GLib's own loop and nothing else. The program's loops are those of every other program; nothing of GDK is in them, and
nothing looks at, sorts or keeps messages for it.

*Who does what.* A GtkForm belongs to the thread that loads it, its home (section "Forms and threads"), as every form. All of the library's code for it runs there: the properties, which events there are and in
which order, the focus, Validate, KeyPress, menus. GTK's thread is a server that this code calls. So every event runs on the thread that loaded the form, and there is no place where GTK could wait for it.
What GTK's thread does by itself it does with what it has: it draws, moves windows, lays out, gives the rows of a list their texts. What it needs for that stands in plain memory at the widget
(`g_object_set_data`: the place of a cell, the limit of a text, the width of a column, the boxes that are checked), written only there, by a call; never in an object of VB's.

*Calls* (`GtkThread.bas`). A Declare with `~` is called on GTK's thread. The compiler makes a small procedure for each that is used: it takes the arguments from a block, calls, and puts the result
there (`CodeGen.GtkWord`); the call itself becomes `GtkCross(procedure, block, size, kind)`. On GTK's thread that is the plain call. Elsewhere the block goes to the end of the one queue, and GTK's thread is told.
There are three kinds, by the library's name in the Declare:

| | | |
|---|---|---|
| `"~gtk"` | waits for the result | what gives one, what writes into the program's memory (VarPtr), and what makes GTK tell something at once (text, focus, choice) |
| `"~gtk>"` | sent, not waited for | the rest: title, place, colors, what is seen, `unref`. The block is copied; a text of `U()` goes along and is freed after the call |
| `"~gtk*"` | called where one is | what GLib and GDK let every thread do: memory, GBytes, textures, names of keys |

One queue for all, so each thread's calls are done in its order, and a call that waits comes after all that was sent before it. Several calls in a row cost one change of threads, when they are sent.
`GtkRun(AddressOf P, block)` runs a whole procedure of the library there and waits: for what has to be done in one go (taking an event, giving it to GTK, starting).
GTK may draw between any two calls. Where the library changes several things that belong together (the menu bar, another theme), it says so (`GtkHold`): GTK's thread then stays with the calls until the end of it, 50 ms at most.
Most properties never get there: Caption, Left, Enabled, Value, ListIndex, List, Font and so on are fields of the object, and the text of a text box is asked for only when GTK said that it changed.
Measured in the two VMs (`Owners cost`, Windows / Linux, microseconds for one use, on the form's own thread; in brackets the set before, when GTK ran on that thread): read Caption, Left, Text 0 (0, 0, 0.7); write Caption
7 / 3 (6 / 4), Enabled 4 / 2 (9 / 3), Text 500 / 450 (280 / 340), SelStart 280 / 180 (87 / 85); read SelStart, a call that waits and nothing else, 16 / 42 (1). What is dear is GTK's own work for a new text or cursor, and
that it draws meanwhile, which it did not when the program kept its thread busy. A use from another thread costs 60 to 300 more, as for the other set.

Only what is `PerThread` is GTK's thread's own; `PerFormThread` is one variable for all in a program that starts no thread, so the library's code that runs on GTK's thread may use none of these.

*What GTK tells* (`Listen`). A signal becomes a record (whom, what, numbers), never a call. When GTK gives it inside a call of the form's own thread, it goes into that call's list, and the
thread does it right after the call, before the next statement: as if GTK had called it (SetFocus gives GotFocus before the next line; what the program sets itself can be told from what the user does).
Else it goes into the queue of the form's home, and the home is rung by a message to its hidden window, as by another thread's call, but one of its own (`GTKRING`): every loop of the program serves it, also
MsgBox, menus and the dragging of a window; while the home waits for another thread (`DOOR_WAIT`) it stays. Each turn does one record. Moves, sizes and scrolling take the place of an older one that still waits. A
widget in a record is held (`g_object_ref`). When a control or form goes, its records are taken out after the call that destroys its widget: then GTK cannot make new ones.

*Input* is not told but fetched. GDK's events for a surface of a form (keys, buttons, the wheel, the mouse; also those of its menus and lists) never go to GTK directly: a hook holds GTK's handler, and the event is kept
in the list of its form, in order. The home is rung. In its turn it takes the next one (`TakeInput`, `ReadEvent`: what it is, and which control is there), raises what comes before GTK's own doing (FormKey, KeyDown, KeyPress,
Validate, MouseDown, shortcuts of menus, drags), and then says "give it to GTK" or "drop it" (`GivesEvent`), and waits until GTK has handled it. What GTK tells during that is done next, then the next event is taken. So:
- GTK's thread waits for nobody: an event that is not answered is an entry in a list;
- a form whose thread is busy keeps its own input back, in order, and only its own: all others go on, and all are drawn;
- what the user does reaches the widgets of a form only inside a turn of the form's thread. Between two statements of the program no text, choice or focus changes, as in VB6;
- what GDK sends because of a press or key (entering, leaving, a grab that ended) stays behind those that wait, and GTK hears of a button that goes up only when it had its press: it counts them;
- a MouseMove that waits is replaced by the next one; an event that came before the program disabled, hid or unloaded something is looked up when it is taken, not when it came.

*Timers.* GtkTimer and what the library puts off to the next turn (drawing, menus, sizes) are the home's: they are in its queue, a timer is one of its hidden window.

*Waiting for GTK.* The thread that waits looks at its answer for some microseconds and then sleeps. It runs no events meanwhile, no calls of other threads and no COM, so nothing of the program can
happen inside a property. Only what Windows *sends* to one of its windows is answered, see case 4.

*DoEvents* asks GTK's thread to say when it has nothing more to do (an idle source behind its drawing, at most 50 ms), then does the home's records and input, and so on until there are none, with a limit on time.

*The start and the end.* The first GtkForm of any thread starts GTK's thread under a lock and waits until GTK is there; error 53 or 453 is raised on the thread that asked. The thread is not one of the program's: it
does not keep the program running. It ends after the last form, before the system's `exit`: GTK's loop is told to end, and the program waits for the thread. With `End`, SIGTERM, the end of the session and a fatal error
it is the same call, from whatever thread. When all forms are unloaded from outside a loop's own work, the loop is rung, so that it sees that none is left and ends. If a thread of the program is waiting for GTK at that moment, it stays waiting: the process ends.

*Where a deadlock could be, and why there is none.* The rule: **GTK's thread never waits** for a thread of the program, for a lock that somebody holds while he waits, or for an answer. Then every wait for it ends.
1. *The form's thread calls GTK while GTK has an event of this form.* The event lies in a list, GTK's thread is in its loop: it does the call. The same in KeyDown, in Validate, in a drag.
2. *Two forms call each other's members (carried calls) and both use GTK.* Waiting for the other home serves its calls (`WaitWhile`), as without GTK; waiting for GTK serves none, but it ends by itself.
   So a call to a home that waits for GTK is late by that, not stuck. GTK is never part of a circle.
3. *A signal comes while its home waits for another home.* It is a record in the queue, the sender does not wait. It is done after the wait, as a click is.
4. *Windows sends messages between threads.* To GTK's windows (SetWindowPos, WM_SETICON): its thread takes them in its loop, and it is always there soon. From GTK's thread to a window of the program: only when the
   queues of the two are attached, which Windows does by itself when a window has an owner on another thread (MsgBox over a GtkForm) and the library only while an OLE drag lasts (`GtkSys.JoinInput`; tried:
   without it DoDragDrop never hears of the mouse. Two attached threads also have one line of input, so a busy one holds up the other: never longer than the drag). Then changing the focus sends to both. So a thread that
   waits for GTK wakes for sent messages and answers them (`MsgWaitForMultipleObjects` with QS_SENDMESSAGE).
5. *A window of GTK's owned by one of the program's, or the other way round*: never made, except by the boxes of Windows (4). A modal form between the two sets holds the others by its own flag.
6. *Modal forms.* Show of a modal form is a loop of the form's thread, and GTK knows nothing of it. Forms held by it (`CanBeUsed`) drop their input when it is taken; on Windows their windows are
   disabled too, by a sent call. Forms of other threads are held only when they are the owner, as in the other set.
7. *PopupMenu, MsgBox, InputBox, the common dialogs*: loops of the home; GTK's menus run on GTK's thread without a loop. PopupMenu waits for the record that says that the menu is closed. If the form goes meanwhile, its
   queue goes, and the loop looks at that.
8. *Locks.* GTK's queue and each home's queue have a lock, held for some instructions only: nobody allocates, waits, or takes another lock inside. GTK's thread takes no other lock of the library.
9. *The form is unloaded, or its thread ends, with events in the list.* `TearDown` destroys the window by a call that waits, and GTK's thread then empties the form's lists itself; what the home had taken is let go. A thread stays
   until its forms are closed, as for the other set. Events for a surface without a home are dropped.
10. *An object of the set is released on another thread* (`Class_Terminate`): what it still does is to send calls without waiting. GTK's thread releases no object of VB's.
11. *A call inside a call.* GTK's loop may run inside GTK's own work on Windows (a window is dragged, its menu is open): GDK keeps the loop going by a timer, and the message that brings calls is one to a window of GTK's thread,
    which Windows gives out in every loop. A call is not begun while another is being done, except by GTK's own nesting: then the later one is inside the earlier, and it ends first.
12. *OLE drag and drop.* The loop of the drag is the home's (DoDragDrop, or `OleDrag.FromGtk`); the target of a form is registered by the home, so its methods come there. GTK's thread has the mouse and only tells.
13. *The program ends while a thread is inside a call of GTK's.* The end takes its turn in the same queue; after it no call is done, and who waits then waits until the process is gone. A thread may not be needed for the end: the end waits
    for GTK's thread only, not for that one, and at most 2 s.
14. *The debugger stops a thread* at a breakpoint: all threads of the program stand still, GTK's too; when they go on, nothing was lost, as nobody waits with a limit that means anything.
15. *X's error handler and the locks of Xlib.* GTK has its own connection (Xlib's), lin-lib talks to the server without Xlib. Only GTK's thread calls `~x11`.

**Questions to GTK, GDK and the window manager.** *Nothing waits for a time that was guessed.* What the library has to know it hears from a signal or an event:

| Question | Answered by |
|---|---|
| Is the shown window there? (`WaitShown`) | Windows: `present` is enough. X11: XGetWindowAttributes says IsViewable; asked again when X's descriptor has something |
| Where is the window after a move? | the ConfigureNotify whose serial is not before that of the move; until then the place that was asked for |
| How wide is the frame of a window that is not shown yet? | PropertyNotify of `_NET_FRAME_EXTENTS` on a window of the library's; not asked when `_NET_SUPPORTED` does not have the request |
| Has another program taken PRIMARY? | the SelectionClear, and XFixes' event: late when X still names that same window as the owner, and then GDK does not get it |
| Did a click on the open item of a submenu close it? | GDK keeps such a press to itself: a button is held or goes up, and GTK has heard no press since the last time that one went up, or that was so less than 250 ms ago: GTK opens the submenu again by a timer of 80 ms, and the mouse may have told more by then (`GtkPressKept`) |
| Did the keys go to the menu bar after a menu closed? | `notify::focus-widget` of the window, when there was no input since |
| Is the picture for the designer ready? | `after-paint` of the frame clock, when nothing is put off (`GtkPutOff`); `invalidate-contents` of the control's GtkWidgetPaintable says which one changed |

**Show, Resize.** Show returns when the window is mapped. Activate and GotFocus come from the loop after that. Resize comes from the loop too, after the frame in which GTK laid the window out, and the controls are laid out again
after it. A Resize that the program's own Move, Width or Height causes comes at once, as in VB6.

**How many pixels a unit has** is GDK's scale of the surface, before there is one that of the monitor (Windows: the whole part of dpi / 96). The user's text scale is only in GTK's own font and in
what the library draws with text (`gtk-xft-dpi`); ScaleWidth, Width and places stay the same.
**Another theme, font or text scale** while the program runs: `notify` of GtkSettings, collected until the next turn. System colors are read anew, what is drawn on a form or picture box without a BackColor
of its own has the new background, and Paint comes. What stands in the picture of AutoRedraw is recolored (`Canvas.Retint`): the old background and text color become the new ones, and so do the steps
between them, which the edges of texts have. For that these texts have gray edges (`StdFont.Even`), as GTK's own have, not ClearType's, which go another part of the way in red, green and blue. The colors that
texts were printed in are remembered (`NoteInk`, 16), so the edges of a red text change too.

**Places and sizes** are the program's, in twips, to the pixel. GTK's layout is not used: each control is a widget in a cell with a layout of its own (`gtk_custom_layout_new`). The style
sheet of the library takes the theme's smallest sizes away (`min-height: 0`); what still does not fit is cut off at the cell's edge. GTK 4 has no function for the
place of a window: Windows and X11 have, so on Linux GTK always uses X11 (`gdk_set_allowed_backends`), also in a Wayland session. On Windows the windows have Windows'
own frame (`GTK_CSD=0`), so that they look like the others there and have the sizes that a Form has. There a visible window is sized by Windows (`GtkSys.PutExtent`):
GTK 4.24 gives its widgets the size of `gtk_window_set_default_size`, but leaves such a window as it is, and goes back to that at the next change.

**Fonts and colors** are the theme's until the program sets one: then the control gets a style sheet of its own. Style sheets hand font and text color down to all that stands in a
widget, VB does not: those of a form or picture box are only for what is drawn on it, those of a frame for its label (`InkPart`). FontName and FontSize give GTK's font, not MS Sans Serif 8.

**Drawing** (`GtkForm`, `GtkPictureBox`): `GtkPainter` inherits Visual, as Printer does, and has the library's Canvas; so PSet, Line, Circle, Print, PaintPicture, Point, AutoRedraw and the
scales are the same code as for the other set. It draws on a bitmap in memory. At most once in a turn of the loop its bits go to GTK as a texture, in a GtkPicture that is the lowest
widget of the area (`FloorOf`). What a program draws through `hDC` is seen after the next statement that draws, or Refresh.
**StdPictures** become textures with alpha (`GtkPictures.TextureOf`): drawn once on black and once on white; the difference says how solid each pixel is, for every kind of picture.
`GtkShape` and `GtkLine` are drawn in the same way. GTK cannot mix them with what is below: of DrawMode only 1, 11, 13 and 16 do what they do in VB6, the others draw as 13.

**Menus** are GMenu models (`GtkMenuRow`, one for each menu) and actions, shown by a GtkPopoverMenuBar above the form's area; its height is added to the window's, the area keeps its size. Each menu's
Click comes when it opens, before its items are filled in. Changes are collected until the next turn of the loop. The chosen item's Click comes after the menu is closed. PopupMenu
waits in a loop of its own until then. When a menu closes, GTK gives the keys to its title; the control with the focus gets them back (`KeysBack`), on Windows once more when GTK does it later.
On Windows GDK also leaves the keyboard with a menu that was closed inside another one, although it is not seen any more: `LetGo` unrealizes the closed menus then, and GTK makes new surfaces when
they open again.

**Buttons with Style 1** have a picture above the caption (`GtkButtonBase.MakeFace`); the signal `state-flags-changed` says when it is DownPicture's turn. Without a DisabledPicture the
picture is half as solid when the button is off. **Pointers of the program's own** (MousePointer 99) are textures too (`GtkPictures.PointerOf`), with the place that the .cur file names.

**A list box with Columns** is a GtkGridView that fills one column after the other; all else of `GtkListBase` is the same.
**The mouse on a list:** GTK chooses the item only after the control has heard that the button is up, so MouseUp waits for the next turn of the loop (`sgReleased`): Click, then MouseUp, as in VB6.
An item that is chosen again gives Click too; the second press of a double click gives DblClick and MouseUp, without MouseDown and Click (m147).

**The focus** is moved by the library only (`TakeFocus`), and it tells the form who has it. Validate is asked only for what the user does (Tab, a letter with Alt, a click) and when the control is disabled or
hidden; not for SetFocus, nor for Enter and Esc, which press a button and leave the focus where it is.
- *An open list* of a combo or drive box is a popover of GTK's with a grab: it gets all keys, also when another widget has the focus. So it is closed before the focus goes elsewhere or to another form (`CloseLists`).
  While it is open Enter and Esc are its own, not the Default and Cancel button's (`HasOpenList`); Alt with a letter closes it, and the event then goes to the window instead (`GtkToWindow`), as GTK looks for
  underlined letters only in what has the grab.
- *A container* (picture box) hears `notify::is-focus` of GTK's focus controller: `enter` also comes when a control on it gets the focus, and does not come when the focus goes from there to itself.
- *Who was the last?* What GTK does to the focus in a call that nobody waits for is told through the queue, later than what a newer call did. Each word about it has a number, and an older one is passed over
  (`IsOldFocus`).

**Alt with an underlined letter** is VB6's: Validate is asked, the control gets the focus, and a button is clicked at once (`GtkButtonBase.ByLetter`; GTK would click it 250 ms later and leave the focus). Two
with the same letter get the focus in turns. The letter of a label or frame is for the next control.
**Keys.** KeyDown and KeyUp come from the key. For a text box that can be written in, KeyPress comes from what GTK's input method gives: the signal `commit` of the widget's GtkIMContext, found among the
widget's controllers (`GtkData.WriterOf`). GTK's own handler of it stays blocked; the library raises KeyPress for each character and gives GTK the text that the program left, with the handler open for
that moment. So GTK itself puts the text in, in place of the selected one, in one Undo step, and dead keys, Chinese, emoji and Ctrl+Shift+U work as in every program of GTK. A character above FFFF gives two
KeyPress, as it has two in a String. While a text is being composed KeyDown has the KeyCode 229, as on Windows, and no KeyPress comes for Enter, Esc and Backspace, which are the input method's then; otherwise
these, Tab and Ctrl with a letter give KeyPress from the key. Controls without text, and a locked one, have no context of GTK's: they keep a simple one of the library's, for dead keys.
Change comes once for what the user did once, also when typed text replaces a selected one. Without a control that can have the focus the keys are the form's.
**MaxLength** is kept by GTK in one line, and by the buffer's `insert-text` with MultiLine, where a line end counts two characters as in VB6.

**Data binding** is the library's: `GtkBinding` inherits DataBinding and says how the value of one of these controls is read and set. There is no Data control in this set: a source is an object
that the program gives (an ADO Recordset, a class or a UserControl that is a data source). A DataSource named in the .frm is kept, but has nobody to answer.

**Drag and drop** inside the program (DragMode, Drag, DragOver, DragDrop) is in `GtkDrags.bas`; the pointer shows it (DragIcon, or a hand that holds), there is no outline.
Once a gesture of GTK has taken a press, only that one hears of the mouse until the button is up: its signals `update` and `end` say where the dragged control is.

**OLE drag and drop** (`GtkOle.bas`, `GtkOleFace.cls`) is the library's: `OleCarry.bas` and `OleDrag.bas` do for these controls what they do for the others, so data, order of events,
effects and automatic modes are the same, in the program and between programs. A GtkOleFace stands for the control there. GTK's own drag and drop is not used: it gives the data only
later, while VB's program reads it in the event. On Windows the form's window is registered in the place of GDK's; on Linux it says that UBE's window hears for it (XdndProxy), and a
control that is dragged has no capture: GDK holds the mouse, `OleDrag.FromGtk` asks X where that is. What another program drags over a form is for the window that its messages name (`GtkOffered`):
the topmost window there may be that program's picture of the data. GTK counts the presses of a double click on through a drag, so `OnButton` counts them itself from the last drag on. A bar shows where text would go, a frame the picture box that would take a picture
(`GtkPutMark`); on Windows the loop of the drag is OLE's, on the form's thread, and GTK draws on its own. A press on something that can be dragged waits until the mouse moves or the button goes up. The place in a line of text needs GTK 4.4 (`gtk_text_compute_cursor_extents`).

**IntegralHeight:** the height of a list becomes that of whole rows, as in VB6 (`GtkListBase.FitRows`), also in GtkDirListBox and GtkFileListBox. How high a row is is the theme's: a
list that is empty gets a row for a moment, to be asked. With Columns GTK gives the rows all of the height, so none is cut off.

**Both sets in one program:** Screen.ActiveForm and ActiveControl are Objects in such a program, and give the form of either set that has the focus or had it last; Screen.MousePointer
is for both.
A GtkForm gets Deactivate, and its control LostFocus, when a form of the other set becomes the active one.
Their windows are of two threads. Windows lets SetActiveWindow and SetFocus act only among the windows of one thread, so a form that is shown or gets the focus while a window of another thread of the program is in front
comes forward by SetForegroundWindow (`GtkSys.ComesFront`); while another program is in front nothing is done.

**Several threads.** See "GTK has a thread of its own" above and "Forms and threads". `GtkVisual`, `GtkControlArray` and `GtkControlList` have the door of the other set, `FormData.FormDoor`; a GtkForm is counted among all forms
(`Forms`, Screen.ActiveForm), by its name there is one for the program, and a member used by another thread is carried to its home. GTK's thread never touches an object, an array or a String of the program, so a program
with `GtkControls=1` that starts no thread itself counts references as any other does, without locks; programs without the line are not touched.
GtkForm keeps the same words of what stands on it as Form does (`RootBegins`, `CarryOn`, `CarryOff`, `RootEnds`), so who owns a control of GTK is known without asking it; the events of both sets come in by `EventComes`. While the
home waits and has a lock, a picture box of GTK's is shown without the program's Paint event, which comes when the lock is given back (`GtkPainter.PaintIt`, `DOOR_PAINT`).
At the end of a session and with SIGTERM the forms of both sets are asked and unloaded in the same way, each on its own thread. On Windows a box that has a GtkForm as its owner does not close with it, as the owner is another thread's
window: `Win32.EndWindow` closes it. `taskkill` without `/F` is different: in a program with forms of the other set only, `WM_CLOSE` comes to the
library's hidden window, and all forms are asked. A GtkForm's window has no owner; when one is visible, `taskkill` was seen to send the message to one such window only, so that form alone is asked and closed, as when the user closes it.

**What is given back.** `Many.vbp` opens and closes a form with every control 200 times and lets controls and menus come and go 1000 times. Handles do not grow, controls and menus keep
nothing. A window that was shown keeps 2 to 3 KB (Linux) or 4 to 8 KB (Windows) for ever; a window of GTK alone does the same, and on
Windows it cannot be helped from outside (GDK 4.24, `gdkevents-win32.c` and its surfaces): `fixup_event` takes a reference of the surface that nobody gives back for each event that GDK makes itself, so the surface is never freed,
and the IDCompositionTarget and the visual that are made for each surface are not released. Where GTK or GDK forgets something, the library goes around it: GTK keeps
the model of every submenu and section, so `GtkMenuRow` empties it, and there is no section before the first line; it keeps every style name, so names are used again; GDK on Windows keeps
the icons of a window, so they are given to the window directly (`GtkSys.PutIcons`). The controls made by code live until GTK's window is gone: it still tells them things then.

**The pictures for the designer** come from a program made with `-live` (`std-lib/Lives.bas`), which the IDE starts. `Spot` is one control in it: its number, size, the picture that was sent last and whether it is
old. It is no form. `FormSpot` holds a `LiveSpot`, the form on which a control of the other set stands; that class is unchanged, so a live program without this set is the same to the byte. `GtkSpot` has a
control or form of GTK. All of these stand on one window that nobody sees, `GtkStage`. Animations and the blinking cursor are off there, and the window does not look inactive, so the first picture is the
last one until something changes. The library does first what it had put off, then GTK draws a frame; when `after-paint` has come and nothing was put off meanwhile, the pictures are taken. A control that
a later frame changes sends another picture. Properties are set by the class's own list of what it knows (`TakeDesign`); the names of the others come back with the answer (`refused`). Tests: `Designer.vbp`
with `LiveSet.vbp`.

**The oldest GTK that works is 4.6** (Ubuntu 22.04; Debian 12 has 4.8): nothing newer is called. Functions that later
versions call deprecated but still have are kept for that reason. Tried with 4.14 (Mint 22) and 4.24 (Windows); 4.6 only by its list of functions.

**The designer and the property window** (stage 7; nothing of it is in `ide/` yet; its steps follow this list). What they need:
- *Is the set there?* The project has the line, and GTK is installed: the first file of `GtkSys.GtkFiles` loads. The IDE never loads it itself; the live program below says so, or how the file is
  called that is missing (the text of error 53). Without the line the toolbox has nothing of the set. With the line and without GTK the forms can be opened and changed, with the drawings below.
- *The toolbox*: Gtk + the names of the other set, in the same order, without Data and OLE. New controls are called as in the other set (`Command1`), a new form is `Begin VB.GtkForm`.
  On a GtkForm only these can be put, and on the other forms none of them. Containers are GtkFrame and GtkPictureBox; GtkLabel, GtkImage, GtkShape and GtkLine lie below the others.
- *Properties*: a control has those of the control of the other set, with the same types, values and defaults (`ide/ControlBook.bas`, `Sheet`), without these: `Appearance` and all `Link...`
  everywhere; `ClipControls` of the form, frame and picture box; `Negotiate` of the picture box; of the form also `MDIChild`, `Moveable`, `NegotiateMenus`, `Palette`, `PaletteMode`,
  `WhatsThisButton`, `WhatsThisHelp`. None is new. What differs in meaning: a control whose font or colors are not in the file has those of GTK's theme, so the property window shows such a font
  as "(GTK's own)" and writes `Begin Font` and the colors only when they are set; the default size of a new control is that of the other set, but at least 420 twips high for GtkCommandButton, GtkTextBox,
  GtkComboBox and GtkDriveListBox and 360 for GtkCheckBox and GtkOptionButton, which GTK's font needs.
- *Heights that the control decides*: the lists (IntegralHeight) and the combo boxes. The designer writes the height that the user gave; the live program tells the one that it became.
- *Events*: those of the other set, with the same arguments, and `GtkForm_` for the form's. The events of a link (`Link...`) are not there. A double click opens the same event as in the other set.
- *Types* in the code editor: the classes of gtk-lib as the compiler reads them (Public members), once more than those of std-lib when the project has the line.
- *The live picture*: `LiveDesk` (`-live`) starts one program that holds the forms of the set. The IDE sends it the lines of a form or control as they stand in the file, with a size, and gets
  a picture and the size that it has. GTK draws only what is shown (a form that is only loaded is 0 x 0), so the form is shown where nobody sees it: `BorderStyle` 0, on Windows with Left and
  Top -300000; the window manager of Linux brings it back to the screen, so there it also gets `gtk_widget_set_opacity` 0.004 (with 0 GTK draws nothing). The picture of the form's area
  (`gtk_widget_paintable_new`, `gsk_renderer_render_texture`, `gdk_texture_download` into the memory that both see) is complete then and has none of that opacity; what is behind the controls is
  clear in it, the form's color goes under it. Tried on both systems with a form of every control. A button in the task bar shows meanwhile: LiveDesk has to take it away. So GTK is never loaded into the IDE, a fault in it does not touch the IDE, and the picture is the control as it will be.
- *Without GTK*, or until the first picture comes, the designer draws the control itself, with Canvas: a rectangle with round corners (4 dots) in the colors of the theme `Adwaita`, light: edge
  #CDC7C2, face of a button #F6F5F4, paper #FFFFFF, form #F6F5F4, text #2E3436, chosen #3584E4; the caption or text in 11-point Sans (Linux) or 9-point Segoe UI (Windows); a circle or square of 14 dots for
  option and check boxes, a triangle at the right of combo and drive boxes, bars of 14 dots; for everything else what the designer draws for the other set.

*The steps of stage 7.* Each ends with a build that passes `tests/step11` unchanged and with a commit; a project without the line looks and works as before after each of them. Those for
the compiler and std-lib (1 and 2) do not touch `ide/`.
1. **What a form of the set looks like, from the library.** Built (see "The pictures for the designer" above), with the questions that `Lives` has for the other controls. Still open: the whole form from its
   `.frm` lines, and the test without GTK's files.
2. **Is GTK installed?** `GtkFiles` gets a twin that only looks for the file and loads nothing, as the IDE needs the answer at once: on Windows the project's folder, then the folders of `PATH`; on Linux the list
   of `ldconfig -p`. Found: the set is offered; the live program has the last word, since a file can be there and one that it needs not. *Test:* with the files, with none, with `vcruntime140_1.dll` taken away.
3. **The project's switch.** `ProjectBox.frm`, page Make or Components: a check box "Controls drawn by GTK", which writes or removes `GtkControls=1` (`ProjectDoc.PutSetting`), off in a new project and not to be
   chosen with `Bare`. Beside it stands what step 2 found: "GTK 4 is installed", or which file is missing and that the program will need it. `ProjectDoc.HasGtk` (the line, `#Set GtkControls` in the code) and
   `ProjectDoc.GtkIsHere` (step 2, asked again when the project is opened and when the box is) are the only two places that decide; all steps below ask them. *Test:* `tests/step11/ide`, a project
   with the line, without it, and with it but without GTK; the file is the same to the byte when nothing was changed.
4. **The book of the classes** (`ControlBook.bas`). `OwnClass` gives `GtkTextBox` for `VB.GtkTextBox`; a function `TwinOf` gives the class of the other set (`TextBox`), and `NewName`, `DefaultEvent`, `IsLight`, `IsBox`,
   `HasTab`, `IsRootClass` ask that. `Sheet` for a Gtk class is that of its twin without the names listed above under *Properties*. `Explained` says where the meaning differs (font and colors: GTK's own when empty).
   *Test:* `tests/step11/designer/Own.bas`: the property list of each class against what `GtkForm` and the controls accept in the compiler (each written into a form and compiled).
5. **The file and the rules** (`FormTree.cls`, `Designer.cls`). A root `VB.GtkForm` is read and written like a form; every comparison with `"form"`, `"line"`, `"timer"`, `"picturebox"` in `Designer.cls` and `FormBox.ctl` goes
   through `TwinOf`. `MayStandOn`: only Gtk classes on a GtkForm, none of them elsewhere, with a sentence that says so; the same for pasting. The least heights of new controls (420 and 360 twips). *Test:*
   the forms of `tests/step13/gtk` opened, one thing changed and undone, saved: the same bytes; `tests/step11/designer/Changes.bas` with a GtkForm.
6. **The toolbox and New form** (`ToolPane.ctl`, `NewBox.frm`, `IdeFiles.NewModuleText`, `MainWindow.frm`). `ToolClasses(GtkForm)` gives the 18 classes of the set when the designer in front shows a GtkForm, else those of today;
   the pane changes with the designer. With `HasGtk` and `GtkIsHere` the menu Project has "Add GTK Form", and `NewModuleText` writes `Begin VB.GtkForm`. Without either there is nothing of it anywhere. An existing
   GtkForm can still be opened without GTK, but new controls of the set cannot be put on it. *Test:* pictures of the toolbox and the menu in the four cases (line yes or no, GTK yes or no).
7. **The drawn stand-ins** (`FormBox.ctl`: `MakeLive`, `DrawNamed`). For a Gtk class no control of the IDE is made: a PictureBox is filled by `GtkFace.bas`, a new module of the IDE, one Sub for each class, with the colors and
   sizes given above, drawn with Canvas. Containers have an area for what stands on them. *Test:* pictures of a form with every class at 100 and 150 percent beside the same form run in a VM.
8. **The live pictures** (`LiveDesk.cls`, `FormBox.ctl`). A Gtk class goes the way of a control of a library: `TellLive`, `AskNew` send the lines (`FormTree.TextOf`) instead of a property bag; `mDesk_Answered` puts the picture over
   the stand-in and notes the height that the control decided (lists, combo boxes). `StampOf` counts the line `GtkControls`. The program is started with the project's folder in front of its `PATH`, so that it finds
   the DLLs that lie there. A control that ends the program keeps its stand-in, as with the others. One text or size typed gives one question, the newest. *Test:* `tests/step11/designer/live-*.txt` with
   GTK controls; the pictures; the time from a change to the picture (goal: under 50 ms after the first); the program ended from outside; GTK missing.
9. **The Properties window** (`PropPane.ctl`). Font shows "(GTK's own)" when the file has none, and its menu has "Back to GTK's own"; colors likewise. *Test:* the rows of each class, a font set and taken back: the
   file has no `BeginProperty Font` afterwards.
10. **The code editor** (`CodeModel.cls`, `NameBook.cls`, `HostBook.bas`). With the line the Public members and events of gtk-lib's classes are read as those of std-lib are; the lists of objects and events show `GtkForm` and its events, and the
    procedures are named `GtkForm_Load`. `Checker` needs nothing: the compiler knows the line. *Test:* `tests/step11/ide/names`, with a GtkForm; error lines are the compiler's.
11. **Run, debug, make.** F5 and Make already take the project's lines. New: when GTK is missing, the message at the start of a run is that of error 53, not "the program has ended". After Make on Windows nothing is copied; the help says what
    has to lie beside the program. *Test:* a breakpoint in a GTK Click on both systems, in the VMs.
12. **Help and the owner's look.** A page "Controls drawn by GTK" (which programs, what to ship, licences), the row in the project's options. Then pictures of steps 3, 6, 7, 8 and 9 for the owner, who decides the words in the menus and the box.

Order: 1 and 2 can be done now; 4 and 5 before 6 to 9; 3 before 6; 10 and 11 stand by themselves. The names of the classes, which are written into every form, are fixed (owner, 2027-01-01).

**What an author ships.** On Linux nothing: GTK 4 is a package of the system (`libgtk-4-1`). On Windows the files beside the program: 29 DLLs of 36 MB with gvsbuild's GTK
4.24, and Microsoft's `vcruntime140.dll` and `vcruntime140_1.dll`, which are not part of Windows (its redistributable package has them). The icons (7 MB) and the schemas are not needed by these
controls. gvsbuild is the source to recommend: MSYS2's package brings 73 packages (563 MB, up to 140 DLLs), needs no vcruntime, but `libgcc_s_seh-1`, `libstdc++-6` and
`libwinpthread-1` (read from its package lists, not tried). GTK, GLib, Pango and cairo are under the LGPL: the program may have any licence, but its author has to say that it uses them, add the licence texts of all these
libraries, offer their source, and let the user replace the files, which is so when they are DLLs beside the program.

**What it costs**, the same small form with 20 lines in a list (VMs of this PC, 2026-12-30):

| | UBE's own controls | GTK |
|---|---|---|
| Windows: until it is seen | 70-119 ms | 746-920 ms |
| Windows: memory (working set, own) | 12 MB, 3 MB | 65-73 MB, 35 MB |
| Linux: until it is seen | 46-56 ms | 596-1156 ms |
| Linux: memory (resident) | 12 MB | 124 MB |

**Stages:** 1 the loop, form, label, buttons, check and option boxes, frame, text box, timer; 2 list and combo boxes; 3 scroll bars; 4 picture box and image; 5 menus; 6 drive, folder and
file lists, shape and line, drag and drop, data binding; 7 the designer and the IDE; 8 calls from other threads. The tests are in `tests/step13/gtk`.

**State (2027-01-01):** stages 1 to 6 and 8 are written and pass their tests on both systems, with OLE drag and drop. After the review of 2026-12-31 these parts were built anew: the loop on Windows, scale, theme, Show,
Resize, MaxLength, keys, every wait by the clock, the designer's pictures. Somebody else has not tested them yet. Decided by the
owner (2027-01-01): the names (`GtkControls=1`, `GtkCommandButton` and the others, `GtkForm_Load`), Windows' own title bar, and GTK's own font where a program sets none. The set is published when the
rebuilding is done and somebody else has tested it. The places of these in the code: `GtkKinds.bas` and `GtkLib.ube`, `GtkSys.BeforeStart` (`GTK_CSD`), and `GtkData.GtkFont`.

Known gaps:
- WindowList of a menu does nothing: it lists the child forms of an MDI form, and a GtkForm can be neither (GTK 4 has no windows inside windows). VB6 too accepts it on a form outside
  MDI and shows nothing, so it is no error here either.

At each stage: programs without the set the same to the byte (`cmp`, both systems), the seed, the fixed point, the test programs.

## Dates

- **Storage:** a Double (`TY_DATE`, `double` in LLVM): days since 1899-12-30. `IsFloat` is true for it, so it takes the
  ways of a Double everywhere; `Convert` to a Date checks the range (error 6), and every result that is a Date goes
  through it. In a Variant the type word is 7.
- **Rules:** `Compilation.FractionResult` and `TextOperand` for typed operands, `VariantOps` for Variants (m114).
- **Literals and constants:** `Lexer.ReadDate` takes `#...#` when what is between looks like a date, else the `#` is the
  one of a file number. `DateText.bas` reads literals and text and writes text with the `Sf` functions, so that the seed
  gives the same bits. std-lib's `Dates.bas` does the same at run time; `DateUse` compares the two.
- **Tested:** `DateOps.bas` (m114) is compiled by VB6 and by UBE and differs only on purpose (its README). `DateUse` checks
  the text forms, literals, constants, places a Date is kept in, ranges, loops and threads; `DateErr` the compile errors.

## Date functions

- **Where:** `DateTime.bas` is VB6's module of that name. `Dates.bas` has the calendar and the weeks, `Clock.bas` the clock,
  `Date$`, `Time$` and their statements; both are Internal. The system's part is `SysClock`, `SysSetClock`, `SysFirstDay`,
  `SysFirstWeek` and `SysYearFirst` in SysWin and SysLin (on Linux from the locale table, see "Format").
- **`Date$` and `Time$`** are other procedures than `Date` and `Time`: `CodeGen.NamedProc` gives `Clock.DateText` and
  `TimeText` for the name with `$`, when read and when assigned to.
- **Timer** is a Single by type, but in an expression a Double with whole milliseconds, as VB6 has it (`Clock.TimerValue`).
  `HoldVariant` and `ToStringValue` make it a Single when Timer itself goes into a Variant or a text.
- **The calendar** (`Calendar = vbCalHijri`) is kept in the thread's block (`TB_CALENDAR`). `CalNumber`, `CalSplit` and
  `CalMonthDays` are `DayNumber`, `DaySplit` and `DaysInMonth` in the thread's calendar; whatever a program sees goes
  through them. Literals and the compiler are always Gregorian.
- **DateAdd** counts whole seconds when the date is one of a whole second, so `DateAdd("h", 1, #10:00#) = #11:00#`; other
  dates keep their part of a second.
- **Tested:** `DateFns.bas` (m115) is compiled by VB6 and by UBE and differs only on purpose (its README). `DateFnUse` checks
  what UBE has beyond VB6: early years, large numbers, every day of both calendars, ISO weeks 1583 to 2400, threads with
  their own calendar. `ClockSet` sets the clock and runs only in a virtual machine.

## DDE

Links between programs (LinkTopic, LinkItem, LinkMode, LinkTimeout, the Link methods and events). What VB6 does was measured; tested in
`tests/step9/dde` with UBE and VB6 programs on either side.

- **No cost without links.** Controls and forms tell `FormData.LinkProc` when a value changes, a control is made or goes away, and when a form is
  there or unloaded. It is 0 until the first `DdeLink` or the first form that is a source sets it to `Links.LinkTell`, so a program that uses no link
  has none of this code.
- **The side that shows the value** is a `DdeLink`, which the control gets with its first Link member. It keeps the properties, raises the errors
  and decides what a mode does. Mode 1 asks for the value and then follows the item; 3 follows it without values; 2 only keeps the conversation open.
- **The side that has the value** (Windows only) is a `DdeSource` for each form with LinkMode 1, with one `DdeTalk` for each program that has called.
  It answers to App.Title and LinkTopic. An item is the name of a TextBox, Label or PictureBox, also `Name(3)`. A picture is only sent with LinkSend.
- **`SysLinks`** is the system's part. On Windows each side of a conversation has a hidden window (class `UbeLink`) that gets the WM_DDE messages;
  its user data is the address of its object, 0 after this side has ended the conversation: then it only waits for the other's WM_DDE_TERMINATE. Texts go
  as Unicode when the other window is a Unicode one, else as ANSI. On Linux nobody ever answers: error 282.
- **Waiting** (`Await`) handles only WM_DDE messages, so no event other than those of links comes while a program waits for an answer. An answer that
  comes after LinkTimeout is counted (`DdeLink.Late`) and skipped, or it would be taken for the answer to the next question.
- **The call** goes to one window after the other, with a time limit for those that hang (SMTO_ABORTIFHUNG), until a source answers.
- **Changed values wait while a command or a poke is handled** (`mHolds`) and go out after its answer: a program made by VB6 shows a value that comes
  before the answer, but gives no Change or LinkNotify for it.
- **32-bit partners.** Their parameters come with the sign extended (`HighPart`), and a handle in their blocks has 4 bytes (`HandleIn`).
- **Links of the .frm** are made when the form is there, before its Load event; one that nobody answers stays at LinkMode 0 without an error.

## Format

- **Where:** `Strings.bas` has the functions, `Formats.bas` (Internal) the engine. `Scan` cuts a format into tokens, kept on
  the stack while they fit; `PutNumber`, `WriteDate` and `PutText` write the three kinds of format, `PutPicture` the
  pictures Windows uses for dates and times, `FormatLayout` the layouts of FormatNumber and its kin.
- **Digits** are always worked on as decimal text (`ValueDigits`, `TextDigits`, `RoundDigits`), so nothing is lost of
  LongLongs, Decimals and numbers in texts.
- **The user's settings** come from `SysLocale(What)`. `LocaleText` keeps the texts for the whole program until `SysLocaleAge`
  changes; the exchange is atomic, so threads need no lock.
- **Linux** has a table of Windows' values, `lin-lib/LocaleTable.bas`: one text per locale and one per set of names.
  `tools/locale-table/` makes it on a Windows PC (how is said at the top of `make-table.pl`); it is only needed to renew the
  table, never to build UBE. The table makes a Linux program that uses Format about 350 KB.
- **For the table** the compiler reads long constants in linear time: `Lexer.ReadString` takes pieces instead of
  characters, `ConstValue` counts only steps from one constant to another as depth, so any number of pieces may be joined,
  and `StringConst` writes a text of `LONG_TEXT` characters or more once per module.
- **`StrTake`** takes over the memory of a new string instead of copying it.
- **Tested:** `FormatFns.bas` (m116) is compiled by VB6 and by UBE and differs only on purpose (its README). `FormatUse`
  checks what UBE has beyond VB6 and that memory stays flat.

## Files

- **Where:** `Files.bas` has the file table, opening, buffers, positions, locks and text in and out; `FileRecords.bas` Get and
  Put; `FileSystem.bas` the functions and statements for files and folders, with `Folders.bas` (Internal) below it. What
  differs per system is `SysFiles.bas` in `win-lib/` and `lin-lib/`.
- **Syntax:** `Parser.ParseFile` reads every file statement. Those that are plain calls become `ND_LIBPROC` nodes, a call of a
  library procedure by name that a program's own names cannot hide. Print #, Write #, Input # and Get/Put have nodes
  of their own (`ND_PRINT`, `ND_INPUT`, `ND_GETPUT`), as each item is handled by its type.
- **Print # and Write #** collect the whole statement before the file gets it, so a failing item leaves no half line.
- **Get and Put:** the compiler writes one constant per Type (`udtf.` and its name) that says where each member lies in memory
  and what it is in a file. `FileRecords.bas` walks it; single values and arrays use the same words.
- **The program's end** calls the hook `FilesAtEnd`, set by the first Open, so programs without files carry none of this.
- **Linux:** share modes are locks on marker bytes far beyond the file's end, and every read and write of a record asks for
  others' locks first. Names are looked up without case only when the exact name is not there.
- **The Windows console** (`CON`) is written with WriteConsoleW and read with ReadConsoleW, so every character comes through.
- **Tested:** `FileFns.bas` (m117) is compiled by VB6 and by UBE and differs only on purpose (its README). `FileUse` checks
  what UBE has beyond VB6, the flush at the end of a program and that memory stays flat; `FileErr` and `FileSyntax` the
  messages. Locks between two processes, and typing into a console read through `CON`, were checked by hand-made runs.

## Interaction and Information

The parts that do not depend on the system are in `Interaction.bas`, `Information.bas` and `Conversion.bas` (`Error`); what each
system does its own way is in `SysProc.bas` of `win-lib` and `lin-lib`, two modules with the same procedures (the environment, starting
a program, the settings, `Beep`, `DoEvents`, the input method).

- **Erl** costs nothing while no statement fails. The compiler keeps the last line number written before each statement; the error
  block of a statement in a procedure with a handler stores it in the thread block (`TB_ERL`, beside the rest of Err, so that
  Class_Terminate leaves it alone too). A procedure without line numbers stores 0 in one place. When a called procedure failed, that is
  the line of the call; VB6 gives 0 there.
- **LastError** is an object like Err's: it keeps nothing itself, its members read three more fields of the thread block, which every
  raise fills (`LastErrorSet`).
- **Environ** gives what the program was started with. Windows makes the copy at the start (`SysStart`); on Linux the texts that the
  system laid beside the arguments stay as they are, so only their place is kept.
- **Settings** on Linux are a text file for each program. A save writes a new file that takes the old one's place, under a lock on the
  folder, so neither threads nor programs lose each other's settings. Deleting a section also deletes those under it (`up\under`), as
  the registry does. On Windows `DeleteSetting` refuses names that start or end with `\` or have `\\` in them: those would mean the
  key above, with other programs' settings.
- **Shell** on Linux splits the text as Windows does, also for a path with blanks and without quotes. Programs that have ended are asked
  for by the next `Shell` or `DoEvents`, else they would stay in the system's list.
- **MsgBox, InputBox, AppActivate and SendKeys** are in each system's `Desktop.bas` and `SysKeys.bas`, over the shared `DesktopData.bas`; what
  programs must not see of it (finding windows, sending bytes, help) is in `OtherWindows.bas`.
  On Linux the boxes are windows of UBE's own (`Boxes.bas`, "Forms on Linux"). On Windows InputBox describes its box to the system in
  memory, in units that follow the size of the letters. The Help button of a MsgBox gets a number, not an address: Windows cuts it
  to 32 bits. SendKeys works out all keys first and sends them in one go, so a fault in the text sends nothing and keys typed
  meanwhile do not come between; Caps Lock is off during it and the lock keys are afterwards as they were. AppActivate looks among the
  windows that can be used first, then among the hidden ones.
- `IMEStatus` follows VB6's code (`vb6-RE`) but has been run only with a Danish Windows, where it is 0; Chinese, Japanese and Korean are
  not tested.
- MsgBox and InputBox of a program made for unattended use come with App (step 7.6).

Tests: `Inter` (the same source as VB6's run m123), `InterLin` (Linux), and `Dialogs` and `Keys`, which take the focus and so run only in a
VM. `Dialogs` is VB6's measuring program m46 in 64 bits.

## App
`vb6-lang/24-app-and-globals.md`. `App.cls` is predeclared and cannot be made or Set; what the program can change is kept once in
`AppData.bas`, behind a lock. What the project file says comes as constants that only std-lib sees (`ProjectTitleText`,
`ProjectMajor`, `ProjectUnattended` ...: `CodeGen.ProjectValue`).

- **PrevInstance:** a program that names it marks itself before Main (`AppData.AppStart`): on Windows a named mutex made of the
  program's path, on Linux a lock on a file in `XDG_RUNTIME_DIR`: exclusive if possible, else shared, so a third start still sees
  the second when the first has ended.
- **Version resource:** `compiler/ResFile.bas` makes it when the project has version lines, as VB6 writes it (see "Resources"). `AutoIncrementVer` is left to the IDE: a compiler that changes the project it reads would build something else
  every time.
- **`#Set name = value`** in a program of a single `.bas` file is a line of the project file (`ProjectFile.TakeSettings`): each goes through the same
  `TakeLine` as the lines of a file, so rules and messages are the same. `SettingLine` has the names, also the short ones (`COMPANY`, `VERSION`). As
  `Console`, `Library` or `CondComp` must be known before the compilation starts, `Driver.ReadSettings` runs the lexer over the file once before it, with
  the same constants, and once more when the lines themselves give constants or `Bare`; the lexer's own errors come from the real reading. Options of
  the command line go first. Tests: `tests/step7/setlines` (a project and a `.bas` file that must give the same bytes).
- **Unattended programs** show no box, an unhandled error's neither: the text goes to the system's log.
- Tests: `tests/step7/AppUse`, `vb6-lang/measure/m124-app` (the same source in VB6 and UBE, in the VM: it writes to the event log).

## Resources
`vb6-lang/24-app-and-globals.md` "Resources". `ResourceList.cls` holds the resources of a program: it reads the `.res` file of `ResFile32=`, and
`ResFile.bas` adds the program's icon (number 1, its images from 30001, as VB6) and the version.

- **The icon** is, in this order: that of `#Set ICON="file"` in a program of a single `.bas` file, that of the form named by `IconForm`, none of these when
  the `.res` file has an icon, and else UBE's own, `std-lib/icon_Ube.ico` (only for projects, not for components in a DLL; on Linux only when the program
  has windows). A window without an icon shows the program's (`ProgramIcon` in `FormData.bas`; on Linux `LoadIconW` in `Gdi.bas`).
- `IconFile.bas` makes an icon file of a PNG, bitmap, cursor or Mac icon file: 16, 24, 32, 48 and the largest, at most 256 pixels, as PNG. It reads and
  writes PNG itself, as the seed has no library for it. Tests: `tests/step7/icons`.
- The compilers' own icon is in `bootstrap/UBE.res`: up to 256 pixels, and named `UBE`, because Windows shows the first icon and names come before the
  number 1 of VB6's own.

- **Windows:** all of them go to `lld-link` as one `.res` file. **Linux:** `TreeText` writes the same tree of types, names and languages as a
  constant, `@ube.resources` in the section `.ube.rsrc`, and only when the program reads resources (when std-lib's `SysRes` is wanted).
- **Reading:** std-lib `Resources.bas` walks the tree, on Windows the one in the program's memory; `SysRes.bas` (win-lib, lin-lib) says where it is
  and what the user's language is. Pictures become the bytes of a bitmap, icon or cursor file, which `StdPicture` reads as from a disk.
- **Names** are put in upper case by the compiler, as Windows looks them up.
- **Two of the same** type, name and language are a compile error (VB6 only says that the build failed); so is a file that is missing or broken.
- Tests: `tests/step7/resources`.

## The Console object
`vb6-lang/25-console.md`. `Console.cls` is predeclared and can also be made with New; each object only knows whether it is shown.
`ConsoleData.bas` has what they share: the number of shown objects, the input that was read and not used, the colors.
`SysConsole.bas` of win-lib and lin-lib have the rest.

- **Input** is one buffer of UTF-8 bytes, also from a console, so ReadLine, AtEnd, InKey and ReadKey can take turns. One thread
  reads at a time (`InGate`): the others sleep, and InKey gives "" at once. A line that ends with CR does not wait for the LF: it is
  skipped when it comes.
- **Windows:** the first Show of a windowed program without a standard output calls AllocConsole; standard handles that were given
  stay, and no standard error is made, so an unhandled error shows its box and not a line in a window that closes. Keys come from
  ReadConsoleInputW. The 16 colors are console attributes; RGB values are sequences, which the console takes only while there are
  any (`ENABLE_VIRTUAL_TERMINAL_PROCESSING`).
- **Linux:** the first InKey or ReadKey makes the terminal give keys at once without echo. ReadLine, AtEnd, the last Close and the
  end of the program (`Runtime.ConsoleAtExit`) give its settings back, and so do handlers for HUP, INT, QUIT, TERM and TSTP, which
  then let the signal do what it did before. A handler that does nothing for SIGPIPE keeps a program alive whose output nobody
  reads; programs it starts do not inherit it, as they would SIG_IGN.
- Tests: `tests/step7/ConsoleUse` (pipes), `ConsoleWindow` (a window of its own on Windows: types into its own console and looks at
  the screen), `ConsoleTerm` and `ConsoleKeysEnd` with `console-terminal.py` (a Linux terminal).

## Names of libraries
`VBA.`, `VB.`, `VBRUN.`, `stdole.` and the project's own name before another name go away once all declarations are known
(`Compilation.DropQualifiers`), so nothing after it knows them. All four mean std-lib as a whole. When the program has something
of the same name, the library's name gets a mark (`STD_MARK`) that the lookups understand: `VBA.Left$` in a program with its own
Left. `VBA.Array` counts from 0 whatever Option Base says, and `VBA.Width f, 80` is the Width # statement (`FileSystem.[@Width]`; without VBA. the name is free, as in VB6). A program that has something named VBA itself keeps it.
Tested with `tests/step7/qualifiers`, which VB6 compiles too (m125).

std-lib's project is called UBECore (owner, 2026-12-28), and `UBECore.` before a name means the same as `VBA.`.

## Names and type characters

- **Words of the language:** `Parser.ReadNewName` refuses them as names of variables, constants and parameters. A name in brackets
  keeps a mark (`SourceModule.MarkBracket`), so that the parser does not take `[If]` for the word.
- **Names of functions:** `Compilation.CheckNames` runs once at the end of `CollectDeclarations`. It refuses the names of `KEPT_NAMES` for
  variables, constants and Enum members of the program, and in a Function or Property Get a local or parameter with its own name. It
  notes which of their names procedures have too (`mAddedNames`; not those of modules named by `Internal=`, which no program sees: a std-lib
  module whose public procedures are not for programs must have that line). The rule: `vb6-lang/01-language.md`, "Identifiers
  and type characters". std-lib itself is not checked.
- **The nearest definition:** a class, a Type and an Enum of one name go by `NameLevel` (`ResolveTypes`); a variable or constant of
  std-lib gives way to a procedure of the program (`FindIn`, `OwnCallable`), and so do the functions that the compiler makes itself
  (`CodeGen.MadeHere`) and its own text constants (`ConstValue`). The parser knows `LongLong`, `LongPtr`, `Long128` and `Decimal` but keeps
  their names in `TypeText`, so that `ResolveTypes` can give them to a Type of the program. `Asm` and `SyncLock` need their `End` in the
  procedure (`Lexer.AtAsm`, `Parser.EndsLater`), else they are names; `CallNew` needs
  a name after it (`Parser.AtCallNew`), and a Public procedure CallNew in any standard module of the program makes it that procedure in all
  (`Driver.TakeOwnWords` reads the modules again that took the word for UBE's). Tested in `tests/step7/names`.
- **Controls with the name of a form's member** (Caption, Font; as VB6): `BuildClass` gives such a control no slot, and `NamesOfMe` makes the
  name Me.Name, so it is the form's member everywhere. The code made from the form's header uses the field, `Controls` the name that
  `.Attach` gets, and handlers are found by the field's name. Tested in `tests/step9/forms/controlnames`.
- **Parameters with the name of a function:** `Compilation.PartNames`, when the types are known. Where a use can only mean the function (a single
  value followed by arguments, a call statement, a type character of another type, named arguments, `.member` of a single value), the
  parameter gets `STD_MARK` after its name, in that procedure alone (`PM_BESIDE`), and so do all its other uses. The function keeps its
  name, so nothing that knows functions by name had to change. Callers and named arguments use the name as written. The Immediate window
  decides the same way (`DebugEval.Beside`). Tested in `tests/step7/paramnames` and `tests/step10/debugger/params.txt`.
- **Variables with the name of a procedure:** `KEPT_NAMES` lists the functions whose names VB6 refuses as well (words of its language); every other name,
  the library's or the program's own, is free. `Compilation.NamesBeside` marks each use where only the procedure can be meant, by the same test as for
  parameters. The mark before the name is `PROC_MARK` (the lookups
  of variables find nothing with it, those of procedures take it off), or `STD_MARK` when only the library has such a function. A public variable of one
  module and a public procedure of another are ambiguous where the variable is used without its module (`FindIn`), as in VB6. `Mid(s, 2, 1) =` is the statement beside a variable Mid too
  (`CodeGen.IsMidStatement`). Tested in `tests/step7/addednames` and `tests/step7/ownnames`.
- **The module's own names first:** the order is in the lookups themselves (`FindIn`, `FindPropertyKind`, `HidesEnum`), for std-lib's modules as for the
  program's: what a module has itself, a procedure or property of any kind too (`HasProc`), ends the search, also where it cannot be used as the line
  wants (a property without Get that is read: an error, as VB6). Nothing outside the lookups may be needed for it: a pass over the program's code, as
  `NamesBeside` was, leaves the library out. Tested in `tests/step7/nearnames`, every kind of name against every other.
- **Type characters:** `CodeGen.CheckSuffix` compares the character of a name that is read, called or assigned to with the
  type of what it names.
- **Tested:** `NameErr` and `SuffixErr` (step 7) hold one error per procedure; their `.txt` files are the messages.

## Fixed-length strings

`String * n` is a type of places only: a variable (also Static, a module's, a class's Private field),
a Type member, an array's elements. Its n UTF-16 units are stored inline (2n bytes, aligned to 2, no
header), U+0000 at the start. Each length is one type, `TY_FIXSTR` + an index into Compilation's table
of lengths. As in VB6 the length is a whole number or a constant's name (an expression, a sign or
parentheses are syntax errors there), and it is not allowed for a parameter, a Function's or
Property's result, a Const or a class's Public variable; these are reported and the line is read on as
`As String`. The parser keeps the length's node (`TY_FIXPEND`); `Compilation.ResolveTypes` works the
lengths out before any layout: the module's declarations and Types first, then each procedure in order,
so a procedure's own `Const` counts and a local of the same name hides a module's constant. The length
is 1 to 536,870,911 (1 GB of characters); VB6's cap of about 65,526 is lifted (00-foundations.md).

Inside the code generator a fixed-length place is like a Type: its value is its storage's address. The
only change at the boundary is in `Eval`: whatever reads a fixed place gets an ordinary String, a
temporary (`Runtime.StrFromFixed`), so comparisons, `&`, Len (n), LenB (2n), Like, Select Case and
every String parameter ByVal work unchanged. Writing goes through `Runtime.StrFixSet`, the LSet rule:
an assignment (`f = 12` is "12  "), LSet and RSet pad with spaces or cut. Given ByRef to a String
parameter, the callee gets a String with the value, and after the call returns without an error it is
written back by the same rule (VB6 measured: `"longer text"` comes back as `"long"`; nothing is written
back after an error; the same place given twice gets two copies, the last written back wins). The
Mid statement works this way too. A Type holding one is copied as bytes (nothing to free). `ReDim`,
`ReDim Preserve` and `Erase` give zeros. Every result was measured in VB6
(`vb6-lang/measure/m87-fixstr`). Tested in `tests/step4/fixstr/` (FixStr, and FixLeak for memory) and
the FixStr error files.

Large locals: the storage of a Type or `String * n` larger than 64 KB (a local, a Function's result, a
temporary, a thread's result) is kept on the heap, not the stack, which is about 1 MB on Windows (a
`String * 1000000` local stopped the program with a stack overflow, no message). `AllocUdt` lists it;
the procedure makes it zeroed in its entry block before anything else (when that fails, what was made
is freed and the procedure returns error 7 to its caller) and frees it on both ways out. The failures share one row of frees
(`HeapStart`): with rows of their own 1100 large locals gave clang half a million frees to work through, minutes and several GB
of memory (seen by the owner 2026-12-30); now it takes 2.6 s. Tested in
`tests/step4/fixstr/` BigLocal (40 calls deep with 2 MB each; flat memory over 5,000 rounds) and BigFail
(error 7 under a memory limit, on Linux).

## Events

`Event`, `RaiseEvent` and `WithEvents` between UBE objects, as VB6 does them (measured in
`vb6-lang/measure/m88-events`: `results.txt` for what happens at run time, `compile-checks.txt` for
what VB6 refuses).

The language:

- `[Public] Event Name(parameters)` only in a class; always Public (`Private Event` is an error, as
  VB6). No Optional, no ParamArray, no fixed-length String, no user-defined type (VB6 refuses these; a
  COM sink receives an event through IDispatch, where a Type cannot go), no result. The name is not
  Class_Initialize or Class_Terminate, and not given twice; a Sub may have the same name.
- `RaiseEvent Name[(arguments)]` only in the class that declares the event, with the event's
  arguments by position (no names, as VB6), passed like a call's: ByRef a variable itself, ByVal a
  value. It may be written anywhere in the class: Class_Initialize (no sink can be there yet), a
  Function, a Property.
- `Private|Public|Dim WithEvents Name As Class` only as a variable of a class, outside procedures. No
  array, no `As New`, and the class must have an event (VB6: "Object does not source automation
  events").
- A handler is the procedure `Variable_Event` of the class that has the variable (the letter case does
  not matter). It must be a Sub with the event's parameters: as many, each with the same ByVal/ByRef
  and type; their names may differ. It may be Private, Public, Friend or Static, and it can also be
  called as an ordinary Sub. VB6's IDE reports a wrong one ("Procedure declaration does not match
  description of event or procedure having the same name"); UBE does too. (VB6's /make drops an empty
  handler without looking at it; UBE checks every handler, empty or not.) An event without a handler
  is ignored.

What happens (all measured):

- The source calls every connected handler, in the order the variables were connected. `Set W = x`
  first lets go of the old source (W's connection is removed), then connects to x at the end of x's
  list; `Set W = W` therefore moves W to the end.
- During an event the list can change: a handler that is removed before its turn is not called; a
  variable connected during the event (also `Set W = W` in its own handler) is called in the same
  event, at its new place. A handler may raise events again (the inner event runs to its end, then the
  outer one goes on).
- ByRef arguments are the same places for every handler: what one handler writes the next one sees,
  and the raiser too. ByVal arguments are worked out once; each handler gets its own copy.
- The source does not keep the handlers' objects alive: `Set c = Nothing` ends c (Class_Terminate)
  even while c's variable is connected, and c is not called again. A WithEvents variable keeps its
  source alive, as any object variable.
- A WithEvents variable given to a ByRef parameter is passed as a copy: the callee's `Set` does not
  change it (VB6 measured).
- `Set W = x` where x's class only implements W's class gives error 459, "Object or class does not
  support the set of events", and W keeps what it had (the events belong to the class, not to its
  interface).
- An error a handler does not handle ends the program as in an event procedure (00-foundations.md
  "Unhandled errors and errors in event handlers"): the message, exit code 1. `End` in a handler ends
  the program. The error does not reach the RaiseEvent's caller.
- Events run on the thread that raises them.

How the code does it:

- **The source.** A class with events has one more hidden field, right after its interface pointers
  (`Compilation.EventListOffset`): the address of its list of connections, 0 until the first one. The
  list is made by `Runtime.EvAttach` (two threads at once: a compare-exchange, the loser's is freed)
  and freed by `$destroy`. It holds a lock, the number of entries, the last serial number given, and
  the entries in the order they were connected: (the handler's object, its handler table, its serial
  number), 24 bytes each. Each new entry gets the next serial number; a removed one is taken out at
  once (the entries after it move up), so the list is never longer than its live connections, also
  while threads raise through it all the time.
- **The sink.** A class with a WithEvents variable W has a constant table `Class.$ev.W`, one entry per
  event of W's class in declaration order: the handler, or null. Its handlers are ordinary procedures:
  `i32 @"Class.W_E"(ptr %tb, ptr %me, parameters...)`.
- **Set of a WithEvents variable** always goes through `@"Class.set.W"` (also the Set slot of a Public
  one): it checks the new object's class (459), removes W's entry from the old source's list
  (`Runtime.EvDetach`, by object and table), stores, adds an entry at the end of the new source's
  list (`Runtime.EvAttach`), and releases the old source.
- **RaiseEvent** works out the arguments once, then (when the list exists) calls `Runtime.EvNext`
  again and again, keeping the serial number of the last entry it called: under the list's lock
  EvNext finds (by halving) the first entry after that number, then the first from there whose table
  has a handler for this event, and takes a count on that object, but only if the object's count is
  not 0 (a compare-exchange: an object being destroyed is skipped). The handler is called through the
  table with the object as `%me`, the object released, and its status checked: not 0 goes to
  `Runtime.EventEnd`, which reports and ends the program. The lock is never held while a handler runs.
  An entry removed before its turn is not reached; one added during the event comes after every
  number given before, so it is reached.
- **The sink's end.** `$destroy` removes every connected WithEvents variable's entry before the fields
  are released. In a class with Class_Terminate this happens right after Class_Terminate, before the
  check whether Class_Terminate kept the object: until then another thread's EvNext may still take a
  count (the object holds one while Class_Terminate runs), and then the object lives on until that
  count is released. Without Class_Terminate the count is already 0, so EvNext cannot take one.
- Tested in `tests/step4/events/`.

## AddressOf

`AddressOf Name` or `AddressOf Module.Name` gives the address of a procedure that code outside UBE
can call with the system's C calling convention (Win64 on Windows, System V on Linux). What VB6
refuses is measured in `vb6-lang/measure/m89-addressof/compile-checks.txt`.

The language:

- The name is a Sub, a Function or a Property Get of a standard module of the program, Private ones
  only from their own module (as VB6). A class's procedure and a Declare are refused (as VB6); so is a
  std-lib procedure. A name in two modules needs its module's name. No parentheses after the name.
- The value is a LongPtr and may stand in any expression, not only as an argument (owner's decision
  "Anywhere", `vb6-lang/old-vision.md`): it can be kept in a variable, an array or a Type, and
  compared. Every `AddressOf` of one procedure gives the same address, from every module. A Long,
  Integer, Byte or Boolean cannot hold it (an error at compile time: 64-bit, use LongPtr).
- What a caller outside UBE can give and take (UBE checks it; VB6 checks nothing, and a wrong one
  crashes there): parameters that are numbers or Booleans, ByVal or ByRef (ByRef is the
  address), and ByRef Types that hold no String, object or dynamic array; a result that is a
  number or a Boolean, or none (a Sub). A Boolean, Integer or Byte result reaches the caller widened to
  32 bits (Boolean and Integer with their sign), as C callers may read the whole register.

What happens:

- A callback may come on any thread: the program's, one it started with `CallNew`, or one UBE did not
  start (`CreateThread` or `pthread_create` with `AddressOf`, a library's own thread). VB6 crashes on
  such a thread; in UBE it works, with its own `Err` (03-threads.md "Threads in VB6").
- An error the callback does not handle ends the program as in an event procedure: the message, exit
  code 1. `End` in it ends the program. Neither ever goes back into the code that called it.

How the code does it:

- **The thunk.** `AddressOf P` makes a function `P.$cb` (once per module; `linkonce_odr` in a comdat
  for a Public P, so the linker keeps one and every module gets the same address; `internal` for a
  Private one) with P's parameters as the C caller passes them. It calls `Runtime.CallbackBlock` for
  the thread's block, calls P with it, and on a status not 0 calls `Runtime.EventEnd`; then it
  returns P's result.
- **The thread's slot.** Every thread's block is also in a slot of its own thread (Windows: a
  fiber-local slot, `FlsAlloc`, as only that one has a destructor; Linux: `pthread_key_create`). The
  entry makes the slot right after `ProgramStart` (`Runtime.TlsStart`) and puts the first thread's
  block in it; `ThreadEnter` puts each new UBE thread's in, and `ThreadExit` empties it before the
  block is freed.
- **A thread UBE did not start.** `CallbackBlock` finds the slot empty, makes a block, marks it
  foreign (`TB_FOREIGN`) and puts it in the slot. When that thread ends the system calls the slot's
  destructor `@ube.threadgone` with the block, which calls `Runtime.ForeignEnd`: a foreign block is
  freed (UBE's own threads have emptied their slot by then; the first thread's block lives until the
  program ends). Measured: 64,000 foreign threads stay at 2.7 MB; without the free they reach 7.9 MB.
- Tested in `tests/step4/addressof/`.

## Stop

As VB6 in a compiled program (measured in `vb6-lang/measure/m14-stop`): `Stop` shows "Stop statement
encountered", then ends the program as `End` does: nothing after it runs, no Class_Terminate, exit
code 0, on any thread (the whole program ends), also under an error handler.

- The message goes where an unhandled error's goes (`SysShowError`): the console's error output in a
  program with a console; otherwise VB6's box, with the project's name as title, an exclamation icon
  and OK (seen side by side with VB6's). On Linux, the error output.
- The parser makes an `ND_END` node with Flags 1; the code calls `Runtime.StopMessage`, then does what
  End does (status 2).
- In a `-debug` program with a debugger Stop breaks instead (see "The debugger").
- Tested in `tests/step4/stop/`: StopTest and StopThread by the test runs; StopGui (no console) by
  hand, its box seen and OK pressed, exit code 0.

## The debugger

The source-level debugger has two halves: support that the compiler puts into a `-debug` program, and an engine (`debugger/`) that
starts such a program and talks to it. The IDE will use the engine; `debugger/DebugScript.ube` is a console program that drives it from a script.

### Why support in the program, not PDB and DWARF

Two ways were compared on the merits.

| What break mode needs | Debug information (CodeView/PDB, DWARF) read by a debugger of our own | Support compiled into `-debug` programs |
|---|---|---|
| The same on every system | two formats, two interfaces (Windows' debug functions, ptrace), a third for macOS | one design; only the pipe differs |
| Breakpoints, steps | machine code is changed and single-stepped; a line is a guess where statements were merged | the compiler knows its statements: exact |
| Set Next Statement | the instruction pointer is moved; the temporaries of the statement leak or break | a jump that the compiler made (as Resume's), refused where it cannot be right |
| Locals, watches | the debugger must know every layout of the library (Variant, String, array, object) from outside | the program's own library reads and converts them |
| Expressions, assignments, calls in the Immediate window | a thread is hijacked to call into the program | an ordinary call by name (Late), on the thread that stopped |
| Break on All, in Class Module, on Unhandled Errors | errors are statuses, not exceptions: nothing for a system debugger to see | the error block of every statement asks |
| Forms, DLLs, controls | the same | the same: every part talks for itself |
| A normal build | not touched | not touched: nothing of it is made without `-debug` |
| Its price | none for the program | a debug build is larger and slower; it cannot stop inside the system's or std-lib's code (neither could VB6) |

The second is better in all that VB6's break mode does, and is the one built. Without a debugger a `-debug` program runs as before
(Debug.Print to the system's debug output, Debug.Assert and Stop with their messages).

### In the program

Every procedure of the program's own modules (not std-lib's, not what the compiler makes from a form's header) has, in a debug build:

- **A frame** on its stack, linked to its caller's: which procedure, the statement it is at, Me, where its error mode is, and the address of each local.
  `DebugTalk.DebugEnter` and `DebugLeave` keep the list; its head is a PerThread variable.
- **Tables**, constants in the module's own file: the statements with their lines, and names, types and places of variables, constants, procedures
  (with an adapter as late binding has), and the fields of its Types and classes. A record of a variable (DV_ in DebugTalk) is the same for all of them.
- **A look before every statement** that VB6 would stop at: a word of the map (below) and the byte of its line. When both are 0 it goes on;
  else `DebugStep` decides, and may give the number of another statement to go on with (Set Next Statement).
- **A look in the error block** (`DebugFault`), before the error goes to a handler or the caller.
- Its code is not optimized (`noinline optnone`): the time to compile stays small, and every variable is where its record says.

**The map** is a piece of memory the debugger shares with the program: +0 "look at every statement" (the program's: a step or a watch is on, or a thread is stopped), +1 a wish to
break (Ctrl+Break), +2 the error mode, +3 to +15 what the parts of a program need of each other, then from +16 a byte for each line of each module: 1 a breakpoint, 2 Run To Cursor. So breakpoints can be
set and Break pressed while the program runs, with no thread of the debugger's in it. Until a debugger is there it is a constant piece
of the program, whose first byte makes the first statement look for one.

**Where it stops**, as VB6: the first line of a procedure, every statement, ElseIf, each Case line, End If, Loop, Next, Wend, End With, End Select,
End Sub. Declarations, labels and Else are passed over. (VB6's own stops are known from use, not measured: that needs its IDE.) Set Next Statement goes to
any statement of the procedure except into or out of a SyncLock and into a With from outside; a loop entered so gives error 92 at its end, as a GoTo.

**Errors.** Break on Unhandled Errors: an error stops where it happens unless a procedure on the way up to the event handler (or Main) has
an active handler; one inside a class stops at the line that called into the class. Break in Class Module: also in the class.
Break on All Errors: every one. After it Continue runs the statement again (VB6), Step the same, and "pass" gives the error to the program
(VB6's Alt+F5).

**Threads.** One thread talks at a time, under a lock. While it is stopped every other thread waits at its next statement: the map's first byte is set
as long, so that each asks there. A step belongs to its thread; when it leaves the thread's last procedure, the next statement on that thread stops (the next event, as VB6).
What the stopped thread needs of a window is carried to the home of the windows, which waits too and does only that ("Forms and threads"). The pipe is opened for both directions at once (overlapped): a line that is just being printed when another thread stops is shown then, not at the next command.

**Break while no code runs.** In a `-debug` program with a debugger the forms' loop looks at the map instead of only waiting (`DebugIdle`; std-lib sees the
constant `DebugBuild`). It stops there with no statement: the Immediate window works on what modules and forms hold, as in VB6.

**Parts.** A program and each DLL or control made with `-debug` have a DebugTalk of their own and connect on their own. When one stops, the debugger
marks the maps of the others: their threads wait, except the one that stopped. It also gives the one that stopped the others' cards (`Card`: where their
lists of threads are). Frames are compared by address (the stack grows down), which gives one call stack over all parts, and tells a step that began in
one part where it ends in another. What is asked about a frame is answered by the part that made it (`DebugRelay`): strings belong to a part.

### The conversation

The debugger starts the program with `UBE_DEBUG=<name>` in its environment. Every part (the program, each DLL or control made with `-debug`)
connects by itself at its first statement: a named pipe on Windows, a socket in a private folder on Linux. When the debugger is ended by force, the
program ends too, as in VB6, where it runs inside the IDE (a job object on Windows, the parent-death signal on Linux; `DebugPort.PortStart`). What the program itself starts goes on,
except with `Whole`, which the IDE uses for the compiler and LLVM's tools. The private folder on Linux is `/tmp/ube-debug-<process>-<letters>`; `PortDone` removes it, and `PortSweep`
removes those of debuggers that no longer run. The debugger refuses other processes than
the one it started and the ActiveX EXEs that one starts. Messages are a length (4 bytes) and UTF-16 text: lines, their fields separated by tabs (`\t`, `\n`, `\\` inside a field).

| From the program | |
|---|---|
| `hello` pid, size of the map, then a line for each module: name, file, first byte in the map, kind, and the lines one can stop at | answered with `map` name, or `no` |
| `stop` reason, module, procedure, line, thread, error number, text, address of the frame, column | then it waits for commands |
| `print` text | Debug.Print |
| `run` | it goes on |

Commands while stopped: `go`, `into`, `over`, `out`, `pass`, `end`, `next` line column, `stack` thread, `threads`, `locals` frame, `open` frame expression, `do` frame text (the
Immediate window), `value` frame expression, `watch` ... (`open` and `value` with a last field `free`), each answered with one message; `parts` cards has no answer.

**Expressions** are read and worked out in the program by `DebugEval`, with the library's own operators on Variants. A name means: a local, a
member of Me, something of the module, something Public of another module, a function of the language. `?` or Print shows, `a = b`
and `Set a = b` store, a name with arguments calls; breakpoints work in what the Immediate window calls. Arguments that are variables go ByRef. The language's numeric constants (vbRed) are in one text
of the program (`LibraryConstants`).
What they call may never be done: a loop, or a `SyncLock` on what a held thread has locked (every thread is held during a stop, and does not give it back). `Debugger.Execute` with a `Patience`
then lets the program count as running: Break stops a loop, End ends the program, and the answer comes with `Answered`, as after a breakpoint in it. The IDE gives a line 0.3 seconds. Tested by `heldlock.txt`.

**Values have a limit** (`Debugger.Ask`; tested by `asked.txt`). `value` and `open` take a last field `free`: then `DebugEval` runs nothing of the program (`NeedsCode`): no
procedure, no Property, no default member, no `As New`; the answer is error 1001. What the library's own objects tell without side effects is allowed (`Late.LateIsPlain`). Without
`free` code may run. The map's byte +1 says 32 while a question is worked out, and 16 when it is to be given up: the next statement of the thread that works on it
leaves its procedure (`DebugStep` gives -4, and the code of the procedure goes to its end as for an error 18 that no handler sees), and so do all below it; what waits for a `SyncLock`
(`ObjectLocks.SyncEnter`) looks for it too. What cannot be reached so, because it waits in the system, goes on: the debugger counts the program as running and raises `ValueCame` when the
answer is there. `Watches` does not wait: values that need code are worked out one after another from `Poll`, and `Known` says that one has come.

**Watches** that break are looked at before every statement in their module and procedure: "when true" stops at each statement where it is true, "when
changed" when the value is another than at the last look.

**Names that need help from the compiler:**

- `.Name` and `!Name`: each With block of a procedure has a hidden variable `.number` in its table (`CodeGen.DebugWith`): the slot with its object, or the
  address of its Type or Variant. The block around the statement, and those around it, are in the table of blocks.
- `As New` variables carry what makes their object. An expression that uses one makes it, as the program would; the Locals window does not.
- `New Class`: a module's table holds what makes an object of the class. Not for classes of a referenced component, unless as `CreateObject` in the program.
- What std-lib gives (`Load`, `Unload`, `Forms`, `App`, `Screen`, `Clipboard`, `DoEvents`, `MsgBox`, `New Collection` ...): the table `dbg.globals`
  (`CodeGen.WriteDebugGlobals`); a console program has only `App` and `Collection`. In the Immediate window the name of a form that is not loaded makes it, as in VB6.
- Declares: each one the program calls gets a hidden procedure `$declare.Name` that calls it (`Compilation.AddDeclareCalls`), so that its arguments are
  converted as anywhere. `As Any` takes a LongPtr there, which the evaluator makes: the address of a variable, or with `ByVal` the value. A text
  goes in as a copy; what the Declare writes into it does not come back.

**`stack` is never longer than it is useful.** A recursion that has used up the stack has 100,000 calls and more. Of more than 1,000 come the newest 1,000, a row with
two empty names and the number of those left out as its column, and for each procedure that is not among the 1,000 its newest call, with the number of its
frame as a last field: so a procedure that runs is always there, and `locals`, `open` and the others take its number. All of it is linear (`AllFrames` merges the lists of
the parts, `StackText` has a table of the procedures it has named): the whole stack takes less than half a second.

**Several statements on one line** are steps of their own; a breakpoint belongs to the line and stops at its first. The table of statements has a column for
those that are not the first, `stop` and `stack` give it, and `next` takes it.

**An ActiveX EXE** beside the program is started by the program itself (`OleAut.OleServer`), so it inherits `UBE_DEBUG` and connects too: its `hello`
says `server`. Under a debugger the first use of its file always starts it, because one that Windows starts through the registry would not know the
debugger. It is a process of its own: its threads run on while the program stands (VB6 needs a second IDE for it, with the same effect); a step
leads into it (the wish in its map is for any thread) and out of it again; if it stops while the program is looked at, that stop waits until the program
goes on. While an expression is worked out nothing stops in the other processes (the map's wish 8).

**What it does not do yet:** `If`, `For` and `Do` on a line of the Immediate window; `Printer` there; `New` of a referenced component's class; a Declare with a ParamArray; an ActiveX EXE that is
not beside the program, and other programs it starts, are not followed.

### Changing code in break mode

(The plan with all its stages is in `ide/DESIGN.md`; this is what is built.) `-edit folder` makes a debug build whose code can be changed while it is
stopped. Nothing of it is in a normal build, nor in one with only `-debug`: both are byte for byte what they were. `-patch addresses`, with the same command
line, compiles the changed sources and makes a library with only the procedures that differ; the debugger has the program load it.

**The folder.** `0/` keeps the LLVM text of every module of the program, its resources, the linker's map (`program.map`) and what is free of the
debugger's map (`places.txt`). `n/` is the same for patch n, with `patch.dll` or `patch.so`. The addresses, with a comma between, say where the program lies
(`dbg.program`) and each patch that it took (`UbePatch`); their number tells which texts are the newest.

**In the program** (only with `-edit`):

- The procedures of its own modules and all module variables, std-lib's too, are visible outside their object file. So LLVM may not assume what a variable
  holds, and all are in the map.
- Each of its procedures begins with two bytes that do nothing and has 16 free bytes before it (LLVM's `patchable-function`).
- Equal procedures are not folded into one (`/opt:noicf`; `ld.lld` does not do it).
- The debugger's map is 4 MB larger than the lines need. (It is shared memory: what is not used costs nothing.)
- The table of each procedure says where its lines are in the map, and that of a module lists its procedures.

**What is not made again** (`Compilation.TakeHad`). The program has nearly all of std-lib already, and a change does not touch it. `made.txt` in each folder says which procedures,
classes and members of it the program has. A patch starts with these as made: no text of such a module is written, compared or kept, and `PatchMaker` takes the newest folder that has
one when it needs an old text. The first new wish for something of a module opens it (`OpenHad`): then all of it is made, as in a full build, and compared. The same holds for
the tables for calls by name: with `-edit` those of std-lib's classes are a text of their own (`latestd.ll`), made again only when one of its classes is new (`LateIsHad`). None of this is
done when the library is not the same one (other modules, procedures or members), when the project has copies of its procedures, or when a handler changes the library's
own code (`ChangesMuch`).
A component is read twice ("Components"): the second time std-lib's modules are not read again but put back as they were (`SourceModule.KeepNodes`, `PutBack`).

**What has changed** (`compiler/PatchMaker.bas`). The texts are compared, definition by definition: all that decides what the program does is in them, so nothing
can be overlooked. Before that `ChangeJudge.bas` compares the declarations: `DeclarationsOf` lists those of the project's own modules, with their types, from what the front end
knows. Each folder keeps its list (`declares.txt`), and the IDE's check uses the same comparison while the user writes. A `PerThread` variable that is gone stays in the list (`WithGone`):
its place in the threads' blocks is still there, so it can come back as it was. Two definitions are the same when they differ only in running numbers (`%t17`, `@str.4`), each kind moved by the same amount, and what a
numbered constant holds is the same; and in the place of a line in the map (CodeGen marks it with `;@`). A procedure of the project's own that differs goes
into the patch. **Any other difference is refused with its reason** (exit code 4): a class's table, a procedure of the library, a resource. The debugger's
tables tell what the code does not show: a variable, a Type or a procedure that is in both must be declared alike.

**What is new** (a procedure, variable, constant, Static, Type or Declare; a procedure of std-lib that the program did not have) needs no check: only new code knows
it. It goes into the patch when something refers to it, and later patches find it there by its address. A variable that was taken out and is there again is a new one.

**The patch** has the changed and new procedures, their tables for the debugger, and the constants and private helpers they use. All else is written as its
address, a number, so it may lie anywhere. A private helper is not used by address, but by a table: LLVM may have given it other parameters. Only functions of the
system that the program did not call are imported.

**Lines.** A procedure whose code is as before goes on looking at the same bytes of the debugger's map, whatever its lines are now. The patch has its new table,
and `DebugTalk` writes that over the old one, with a list of where each statement's byte is. A changed procedure gets bytes that nobody used: the
patch takes them from the free part of the map. The tables of the changed modules are written over the old ones too, so the Immediate window knows the new names.
The answer to `patch` tells the debugger where the program stands now, and for each line of these modules where its bytes are; breakpoints are set there.

**In the program, at a stop** (`DebugTalk.Patched`): it loads the library, asks for each old procedure that is on a thread's call stack whether it can go on in the new
version (below), and only when all can, writes the jump into the free bytes, then the two bytes at the entry in one write. Whoever has the address of a procedure, AddressOf, an event or a class, gets
the new version. A second change leads from the same first entry to the newest one. The commands of the conversation are `base` (where `dbg.program` is) and `patch file`.

**A DLL or control that the program uses** is made with `-edit` into a folder of its own and gets patches of its own; it has its own library, map and `DebugTalk`.
The IDE makes the components of a group anew and leaves them in their own folders (ide/DESIGN.md "The components of the group"). `-parts file` tells the compiler where
they are: a line for each, the name of the file that programs know, a tab, the file, a tab, its project. A `Reference=` or `Object=` line finds its type library there first,
by its GUID, by the name of the file or by `*\AParts.vbp`. (Without `-parts` such a line means the file that this project makes.) The program that runs gets the first
two fields in `UBE_PARTS`; only a debug build looks at it (`DebugTalk.DebugPartAt`, asked by `OleAut.OleOpen`).
`Debugger.PatchBases` and `ApplyPatch` take the file of one of its modules. The part of the program that has stopped passes the command on (`at card command`), as it does for the
variables of another part's procedures; all procedures of the part that run change over at their next statement. What others see of it, its type library, cannot change.

**A procedure that is running** goes on in its new version, with its variables. The patch has two versions of its code: the usual one, and a *form*, a function
`form(table, old frame, result)`, which uses the variables of the old frame where they lie and starts at a given statement, as Set Next Statement does. The old
version calls the form (block `dbg.over`) and then leaves through its own exit, which releases what is in the frame.

- *Where it goes on.* The IDE says how the lines moved: `-moved file`, a line for each changed file, `path<tab>from-to>new ...` (a `to` of 0: to the end of the
  file; a file that is not named has not moved). The compiler makes from it, for each statement of the old version, the statement where the new one goes on
  (`PatchMaker.StatementMap`). A changed line runs with its new text; for a deleted one the next statement counts, or the end of the procedure. Without `-moved` a changed procedure that is running asks.
- *Paths.* A program made with `-edit` has the full paths of its modules in it, and the folder keeps them (`0/paths.txt`): however the project's path is written for the
  patch (`./`, `/` or `\`, another folder to start from, on Windows other capitals), it is the same program (`Driver.OneSpelling`). `-texts` and `-moved` find their files in the same way (`PathKey`).
- *When.* The procedure that stopped changes over at once. A caller is in the middle of a line: it ends that line in the old code, and its next statement
  changes over. For that its bytes in the debugger's map are set, so there is no new test in the code. Lines that were added right after the caller's line are run as well.
  A line that is taken out while its call runs and comes back in a later change (Undo) is not run again.
  The same goes for the procedures of other threads: each thread changes over its own frames, the one that takes the patch only reads them.
- *Variables* are matched by name. A new one starts at zero, one that was taken out is released when the procedure ends. The frame is as large as the old version made it, so new
  variables lie in the form's own frame, to which the old one points (`+64`; the variables begin at `+72`).
- *Hidden variables* (`DebugKeep`): the limit, step and "started" mark of For, the place in a For Each, the object of With, the lock of SyncLock, the active handler and the statement of its error,
  the returns of GoSub. With `-edit` they are in the frame too, after the named ones. The form takes them from the matching block of the old version. A loop
  around the current line that has no counterpart goes on; its Next gives error 92, as after a GoTo into a loop.
- *Several changes* while it runs: each form has a frame of its own that points to the one before; `DebugVars` finds a variable in all of them.
- *Refused with its reason*: a variable, parameter or result of another type; other parameters; a With or SyncLock around the current line that was changed, taken
  out or added; a handler or the place of a GoSub that is active and is no longer there.
- *A known limit:* a procedure of another thread or a caller that stands at the end of the Then part of an If does not run lines that were added at the end of that part.

**What the program was made for** (`Compilation.Abilities`, kept in `0/abilities.txt`): COM, objects made by name, property pages, locks, threads, and all PerThread
variables with their types and places. A patch is made for the same (`FitTo`), also when the changed code no longer needs one of them; so a program whose code was made
twice for COM gets a patch that is made once. When the changed code needs one that the program does not have, it is refused with that reason. A build with
`-edit` for Windows always expects that a variable may hold an object of another program (`ComLevel` 1), so that a Declare `As Any` can be added.

**PerThread variables** (`Compilation.FitThreadVars`). The block of a thread is as large as the program needed when the thread started, and the library's variables lie in it behind
the program's own. So in a patch each variable is where the program has it. One that is gone leaves its place empty; what it holds is released when the thread ends, by the program's own
`$threadvars`, which a patch never replaces. One that comes back with the same type is in its old place with its old value. A new one asks for a restart, also when nothing uses it yet, and so does
another type, and a procedure of the library whose module has such variables to release and was not in the program. In a program where each thread has all variables for itself (`OwnPerThread`)
this holds for every module variable and Static local.

**A class or form that is changed.** The objects that exist keep their shape, and new ones get the same, so a patch lays the class out as the program has it.
`shapes.txt` in the folders says how (`Compilation.ShapeText`): the place of each variable, the members and their places in the vtable, the event procedures.

- *New variables* (Public, Private, Static; `Compilation.FitFields`). With `-edit` an object of the project's own classes has 8 more bytes before its variables, the address of the first of
  its *parts*, 0 as long as there are none. The first use of a new variable makes its part (`DebugTalk.DebugPart`), also when several threads do it at once; the object's
  end releases them (`DebugPartsGone`). Each variable of a patch has a constant that names it, `Class.$part<patch>.<name>`, with its size and the function that releases what it holds.
- *Variables that are gone* stay in the objects unused, and are released with them. One of that name that comes back later is a new one.
- *Members* (`FitSlots`): a Public member that is gone keeps its place in the vtable. New ones are not in it: they are called directly, which is right because no other class
  implements the class (else it is refused). Calls by name use the table `$late` of the class; a changed one is made anew and its address written into the class info.
- *Handlers*: a class's tables of handlers (`$ev`) are visible with `-edit`, and `UbePatch` has a list of single addresses to write into them. So a handler may come, go
  or change for the objects that exist. `Class_Initialize` and `Class_Terminate` (of forms too) are called through such a table, `$hooks`.
- *Events that std-lib does more for* than call a handler, `[@Handled]`: a debug build made with `-edit` is made as if every event had a handler, but for those of `SysInfo` and of
  controls from other files, touch, `DataReceived` and `DpiChanged` (`ChangesMuch`), where that would change what the program does. A first handler for one of these is refused.
- *Refused with its reason*: a new WithEvents variable, or one that is gone (the objects have no place for the connection); another type of a variable; other events, another
  Implements; other Public members of a class that another one implements; controls.

**Not yet**: a new module. It is refused.

## The standard library

Everything above the building blocks is UBE code in `../std-lib/` (the project UBECore): string memory, concatenation,
conversions, Err, the console, threads. The compiler knows only the names it calls (for example
`StrConcat`, `ErrRaise`). A name used in std-lib is looked up in std-lib only, so a program's own procedure
or variable never takes the place of one std-lib calls (program names still shadow std-lib's for the
program). Module names follow the same rule: a program may have its own module or class named as one
of std-lib's (`Strings`, `ErrObject`), as a VB6 project may have a module named as one of VBA's. The
program's code then reaches its own, std-lib's code its own. Std-lib's symbols start with `std~` (a
character no name can hold), so the two never meet when linking. Two modules of one name in the
program are a compile error, as in VB6 (`tests/step3/shadow`). Code in `std-lib` may use a few low-level forms that user programs cannot (reading
and writing memory at an address); they are refused outside `std-lib`. `win-lib` and `lin-lib` hold the
system calls, through `Declare`.

### Another library for one program (`Library=`, `-library`; owner, 2026-12-29)

- **Which one:** the option `-library folder` (from the current folder), else the project's line `Library=folder` (from the project file's
  folder), else `std-lib` beside the compiler, else one folder up. `/` and `\` mean the same on every system, a whole path is taken as it is.
  The line is read in `.vbp` files too, and by the seed. An empty line counts as none.
- **What it is:** a whole std-lib, usually a changed copy, with `UBECore.ube`, `win-lib` and `lin-lib`. All of it is taken from there, so the library's
  own calls use what was changed. Errors and the debugger show the copy's files, because they are its module files.
- **Never a quiet return** to the normal library: a missing folder, project file or module file is an error that says who named the folder.
- **A library that does not fit:** what the compiler itself calls is found with `Compilation.NeedRuntime`; when it is missing, `Lacks` raises
  `ERR_LIBRARY`, on any thread, and `Driver.Main` names the procedure and the folder and ends with exit code 2. A procedure that is there with other
  arguments than this compiler gives is not noticed.
- Every project is compiled by itself, so each uses its own library. The kept object files go by the LLVM text, so two libraries never mix.
- **Tested:** `tests/step10/library`.

### Changed copies of library procedures in a project (`LibraryCopy=`; owner, 2026-12-29)

`LibraryCopy=Strings.bas; Strings.bas` names a file of the library (with `win-lib/` or `lin-lib/` where each system has its own) and the
project's file with changed procedures of it. The project uses them, the library itself does not.

- **The file** (`SourceParts.cls`, `LibraryCopies.bas`) is read in parts: procedures, constants, Types, Enums, variables, Declares, events. A part that was
  copied carries `Attribute Name.UBE_CopyOf = "fingerprint"`: 16 digits made from the words of the library's text at that time, without comments and layout.

  | A part of the copy file | What it is |
  |---|---|
  | with the library's words, or its own fingerprint still | the library's own: the text the library has now counts, there is one variable, no second procedure |
  | a procedure with other words | a changed copy; its first line must be the library's |
  | a name the library's file does not have | new, seen by the copies of that file alone |
  | carries a fingerprint, but the library has no such part | an error: the library no longer has it |
  | a constant, Type, Enum, variable or `Option` with other words | an error: only procedures can be changed; a new name can be used, or `Library=` |

  Refused as well: the functions that the compiler makes itself (`MADE_ITSELF`), `Class_Initialize` and `Class_Terminate`, a new `Event`, a new name that is a
  parameter of a changed procedure. A changed copy whose original has another fingerprint now gives a warning, and the copy is used.
- **Compiled as the end of the library's module** (`Driver.TakeCopies`, `WithCopies`): the changed and new parts, all other lines empty. So a copy sees what
  its original sees, and nothing is opened to other code. New names get the mark `~` on their tokens (`SourceModule.MarkCopyNames`), so the library's text cannot mean
  them. Names that only the program has are found from a copy as well, after the library's. Messages and the debugger give the copy's own file and line
  (`FindCopyPlace`, `SourceModule.CopyAt`). All copies are compiled, called or not, so an error in one is always found.
- **Whose calls** (`CodeGen.FromProgram`, `ToCopy`; `Compilation.CopyFor`):
  - *What a program can call* (`Left`, `TextBox.Text`): the calls written in the project and in copies reach the copy. `Environ$` and `Format$` call `Left`
    too, and keep the library's.
  - *What only the library can call* (a helper: `Piece`, which `Left` and `Mid` use): the project reaches it through procedures of the library, so those get
    a second version (`Compilation.MakeVersions`) that is made from the library's text and calls the changed helper; the project's calls go to the versions. With a
    changed `Piece`, the project's `Left` and `Mid` use it; the library's own work goes on with the original. In a version, a changed procedure that a program can call
    still counts as the library's call: it stays the original.
  - Operators and statements that are made with a procedure of the library (`Like` with `StrLike`) use the copy in the project's code, in copies and in versions. A procedure of the
    library gets no version for an operator alone: the versions are found by names.
- **How a call gets there:** a known procedure directly. Through the table of an object (`As Control`): the address found is compared with the original's first, as the object may be
  of another class. By name (`As Object`, `CallByName`, a default member): the project asks for the name with `~`, which leads to the copy in classes that have one, else to the usual
  member (`WriteLateTable`). The default member of an object inside a Variant, read by an operator, stays the library's.
- **The debugger:** copies are stepped through as the project's code, with breakpoints by the copy's file. In the Immediate window functions, members and
  default members are the project's; its operators are the library's.
- **A file of the other system** (`win-lib/…` in a build for Linux) is not used; without a line for the same file of this system the compiler warns.
- **Without `LibraryCopy=`** a program is the same, byte for byte.

**What the IDE needs** is in `LibraryCopies.bas` and works on texts, so also on what is not saved yet. `LibText` is the library's file, `CopyText` the project's (`""`: not there yet),
`Module` the name of its module, `Kind` is `sub` (Sub or Function), `get`, `let` or `set`:

| Function | Gives |
|---|---|
| `CopyRefusal(Module, Name)` | `""`, or why this procedure cannot be changed in a project |
| `CopyNeeds(LibText, Module, Name, Kind)` | what goes into the copy file: a line `kind name` for the procedure and each part of that file it needs |
| `CopyFileText(LibText, CopyText, File, Module, Name, Kind)` | the copy file's new text with all of that in it, unchanged; what it has already stays. Then the user's change is made there |
| `CompareCopy(LibText, CopyText)` | a line for each part: `state kind name first last libFirst libLast [newer]`, with state `same`, `changed`, `new`, `gone` or `refused`, and lines from 1 (0: none) |
| `KeepCopy(LibText, CopyText, Name, Kind)` | the copy file's text with the library's fingerprint of today, when the user has seen that the library's is newer |

**Tested:** `tests/step10/copies`, `tests/step10/debugger/copies.txt`.

## The compiler program

- Written in the VB6 subset UBE compiles: modules, classes, UDTs, arrays, Long, String, Boolean. No
  Variant, no Collection, so UBE can compile it early.
- **No global mutable state.** All state lives in objects passed along: one `Compilation` object per run,
  and one parser, binder and code generator per module. That keeps it thread-safe, so the UBE build can
  parse and generate modules on several threads (`#If UBE Then`); the VB6 seed runs them one after
  the other (`UBE = 0` in the seed's `.vbp`).
- **Stages:** read the project, lex and parse each module, bind names and types across modules, write
  one LLVM IR text file per module, then `clang -c` each one (in parallel) and link with `lld-link`
  (Windows) or `ld.lld` (Linux).
- **Errors:** a procedure reports its first compile error only; the code after it is not made, so
  what would follow could be an error of the compiler's own making. Other procedures and modules go on.
- **Speed:** `&H` and `&O` literals were checked against 2^1000 written out in decimal, about 55 ms
  each; with std-lib's case tables that made a build take 19 s. They are now checked against the size's
  own power of two (1.8 s).
- **Host:** the few services the compiler needs from the system (console, files, running a tool,
  environment) are in one module, `Host`. The seed's copy uses VB6 and kernel32
  (`../host/windows/HostSeed.bas`). The UBE builds use std-lib and Declares: `../host/windows/HostWin.bas`
  (the Windows API; CreateProcessW runs the tools) and `../host/linux/HostLin.bas` (the C library;
  `system` runs the tools through `/bin/sh`, so `Quote` gives a word in single quotes there). All three
  read a source file the same way: a byte order mark is skipped, then the text is UTF-8 when it is valid
  UTF-8, else the ANSI code page (Windows-1252 on Linux). They write UTF-8, and the console gets what
  std-lib's Console gives (UTF-16 to a console, UTF-8 to a pipe). So the seed and the UBE builds make the
  same program of the same source (`tests/step3/BomAnsi.bas`, `Utf8Src.bas`). A tool that cannot be
  started is reported and gives -1.
- **Target:** without `-target` a program is made for the system the compiler runs on. Each system
  makes programs for both: `clang` is always given the target, and the Linux side needs only
  LLVM's own tools.
- **Same bytes every time:** `lld-link` gets `/Brepro` (no time stamp), so building the same program
  twice gives the same file. That is what lets the fixed point below be checked with a byte compare.
- **Temporary files** go to `%TEMP%`, `$TMPDIR` or `/tmp`, in `ube-<process id>`, removed after the
  build with its `stub` folder (the Linux stand-ins); `-keep` keeps them.

- **Object files kept** (`ObjectCache.bas`, not in the seed): clang takes most of the time of a small program, and nearly all of it goes into
  std-lib's modules, whose LLVM text is often the same as the last time. So the object files are kept, on Windows in `%TEMP%\ube-objects`, on Linux in
  `~/.cache/ube-objects`, under a name worked out from the LLVM text, clang's options, and clang's own size and date. There is a folder for each
  day; a file used again moves to today's, and folders older than three days are deleted. Nothing depends on them: they may be deleted at any time,
  and when anything goes wrong with them clang simply runs. The program made is the same, byte for byte.
- **Names** of procedures and variables are found through lists by a number made from their letters (`Compilation.NameSlot`).
- **Measured** (2026-12-28, busy PC): a program with a form 9 to 11 s before, 2.3 to 3.6 s now when it was made before; the compiler itself 48 s
  before, 7 s now.
- **Size:** clang makes everything with `-O2`. Tried for the forms' side: the mark `optsize` on each procedure makes a program 7% smaller, `minsize` 13%
  (`-Os` alone does nothing for LLVM text), which is not worth the slower code. What costs neither speed nor function was done (2026-12-29); bytes before and after:

  | Program | Windows | Linux | Windows `-debug` | Linux `-debug` |
  |---|---|---|---|---|
  | One `Console.WriteLine` | 44,032 / 30,720 | 65,392 / 38,640 | 832,000 / 877,568 | 1,271,600 / 1,252,488 |
  | The prime finder of the README | 164,352 / 109,568 | 202,656 / 115,112 | 848,384 / 893,440 | 1,293,808 / 1,270,384 |
  | A form with a TextBox and a CommandButton | 709,632 / 414,208 | 3,066,056 / 1,878,128 | 3,299,328 / 3,304,960 | 7,397,872 / 6,212,296 |

  The rules for std-lib that this gave:
  - One procedure for many cases brings all of them into every program that needs one: Variant operators on objects have a procedure
    each (`VariantOps.ObjectVarAdd` and so on).
  - Texts to choose from are one constant that is searched, not a Select Case (`Runtime.ERROR_TEXTS`: 10 KB less).
  - No sums with IIf or Choose of texts, objects or mixed types: they are sums of Variants, 30 KB. Typed variables instead.
  - Lists of the library's own use `Collection.Put`, `At` and `TakeOut`, not `Add` and `Item`: keys need the tables that sort texts
    (on Linux 200 KB). Names that are plain words are compared with `AppData.SameWord` and `EndsIn`, not `StrComp(…, vbTextCompare)`.
  - What only some programs have is called through an address in `Runtime` that the maker sets: `MetaPlayer` for metafiles.
  - Text to and from the clipboard goes past what reads and writes pictures (`Transfers.UnpackedData`, `SysClip.ClipSetText`).
  - Linux programs carry no symbols and no unwind tables (`ld.lld -s`, no `uwtable`): nothing reads them; UBE's debugger has its own
    records. Windows needs its `.pdata` to find exception handlers.
  - `DebugEval` (the Immediate window, in every debug build) is marked `minsize`; a watch looked at after each statement takes as long as before.

## Small blocks

`std-lib/win-lib/SmallBlocks.bas` gives out memory of up to 512 bytes (strings, objects, small arrays); larger blocks come from Windows' heap. Each
thread has lists of free blocks of its own for each of 32 sizes, so threads do not wait for each other at every string. Lists are passed on
whole to a store shared by all threads and come back from it, so a thread that only frees what others made does not collect memory.
The lists lie in front of the thread's own block, the store in the first page of the range: an array of a module or a PerThread one
would need memory itself first. A call without a thread block (the first moments of a thread) goes to the store directly.
On Linux the C library's own allocator works in this way already.

The compiler on many threads spent about 40% of its time in Windows' heap; with this it is 5%.

## Building UBE, with no scripts (owner, 2026-12-26)

Anyone with VB6 and LLVM builds the final compiler from the source with these steps alone:

1. Open `bootstrap\UBE.vbp` in VB6 and make it. That gives `builds\ubec-seed.exe`, the 32-bit seed. Its
   project file makes it a console program (`[VBCompiler]` `LinkSwitches=/SUBSYSTEM:CONSOLE`), so it
   prints its messages where it is started.
2. `builds\ubec-seed.exe bootstrap\UBE64.ube builds\ubec.com` makes the 64-bit Windows compiler for a terminal,
   and `builds\ubec-seed.exe bootstrap\UBE64NoConsole.ube builds\ubec.exe` the same without a console window (for
   an IDE that reads its messages through pipes).
3. `builds\ubec.com bootstrap\UBELinux.ube builds\ubec -target linux` makes the Linux compiler.

`builds\` holds only the latest stable build of these four. They find `std-lib\` one folder up.

The four project files in `bootstrap\` (`UBE.vbp`, `UBE64.ube`, `UBE64NoConsole.ube`, `UBELinux.ube`)
list the same compiler modules from `compiler\`; only the `Host` module differs (`host\windows\HostSeed.bas`
for VB6, others for the UBE builds). A `.ube` file has the form of a `.vbp`, plus `Console=Yes` or `No`.

Checked (2026-12-26): the 64-bit compiler made by the seed makes the same IR as the seed for every
test (both targets) and the same program files byte for byte. Built by itself it gives the same file
again: `ubec.com` from the seed and `ubec.com` from `ubec.com` are identical (a fixed point), as is the
one `ubec.exe` (no console) makes. The Linux compiler on the Mint VM (LLVM 18) makes the same IR as
`ubec.com` for the tests and for the compiler itself, reaches its own fixed point, and makes Windows
programs; a Windows compiler made on Linux builds `ubec.com` byte for byte.

The UBE builds do each stage's jobs (parse, generate, clang) on up to 16 threads, fewer when the PC has
fewer processors (`Host.ProcessorCount`); the seed does them in order. Each job writes only its own
results, which are taken in module order, so the seed and the threaded compiler make the same files
and messages (checked: the same IR for every test, the fixed point holds, eight threaded self-builds
alike). A self-build takes 7.3 s on this PC (13.3 s in order) and 12.7 s on the VM (4 cores). Most of
it is clang on `CodeGen`'s module: 9.8 MB of IR from 214 KB of source takes 5.5 s alone. Smaller IR per
statement is the next gain.

Every compiler and the standard library are project files listing their modules. The compiler itself
runs LLVM's tools: `clang -c` for each module, `llvm-lib /def:` for the import libraries of the
system DLLs std-lib uses (written from std-lib's Declares, so no Windows SDK is needed), and
`lld-link` or `ld.lld` to link. No script, batch file or post-build step is part of a build.

## Programs for Linux

`-target linux` works on any system that has LLVM; nothing from Linux is needed to build.

- **System libraries:** for each library std-lib's Declares name (and `libc.so.6` always), the
  compiler writes a stand-in: a small shared library with that name and an empty function for every name
  used, made with `clang` and `ld.lld -shared`. The program is linked against the stand-ins; when it runs,
  the system's real libraries are loaded. This does the same job as the `.def` files on Windows.
- **Start:** a position-independent executable that starts at `_start`, written in `entry.ll`. It is the
  same start code glibc's `crt1.o` has: it calls `__libc_start_main`, which sets up the C library and
  then calls `main(argc, argv)`. `main` calls `Main` as on Windows.
- **The system side** of std-lib is `std-lib/lin-lib/SysLin.bas`. It uses calloc and free, write
  (UTF-16 text is converted to UTF-8 there), `_exit`, pthreads with a 16 MB stack as on Windows, and a
  spin lock that gives up its turn while it waits. The console's line end is LF (`25-console.md`).
- **The main thread's stack** is 16 MB on Windows (set when linking) and on Linux (see "Out of stack space, and faults").
- **glibc 2.34 or newer** (2021) is needed: std-lib takes pthreads, dlopen and dlsym from `libc.so.6`,
  where they are since 2.34 (before, they were in libpthread.so.0 and libdl.so.2). Older systems would
  need those names as well; that waits for a system to test it on.
- **Tested** on the "UBE Build Mint" VM (Linux Mint 22.2, glibc 2.39): every test in `tests/step1`
  gives the same output and exit code as on Windows.
- **The Linux compiler** made on Windows and the one it makes of itself on Linux are not the same bytes:
  each system's `clang` (23 on Windows, 18 on Mint) turns the same IR into different machine code. They
  are the same compiler: the one made on Windows builds a compiler on Linux that builds itself
  byte-identical (2026-12-26, self-build 13 s on 4 CPUs).

## Programs without an operating system (`-bare`; owner, 2026-12-29)

- **Two paths that exist already:** a raw file goes the way of Linux (ELF, the System V calling convention, `lin-lib`), a `.efi` the way of Windows (COFF, its calling
  convention, `win-lib`), on every host. `Compilation.Bare` and `Compilation.Efi` say so; `Driver.BuildBare` calls the tools.
- **Main is the start:** `GenerateEntry` writes `UbeStart`, into which `Main` is inlined. In a raw file it has the section `.text.ube.first`, which the linker
  script (`image.txt`) puts first; code, constants, variables and zeroed variables follow in one block, everything else is discarded. The code is
  position-independent, so any 64-bit address will do, and `-z text` makes the linker refuse a file that would still need relocations. A UEFI program is
  linked with `/subsystem:efi_application` and no libraries.
- **What is allowed is a list** (`CodeGen.BareHas`): the few library procedures that need nothing. Every other call ends in `BareRefuse`, which names the thing at the line of the
  statement; `CheckBareVar` and `BareType` do the same for declarations. Errors inside the library are left out when the program has errors itself, as they follow from those.
- **Arrays with bounds** are their elements, in the variable itself; no descriptor and no memory management. A whole array as an argument gets a descriptor in the
  caller's frame (`BareDesc`), so procedures with array parameters are the same as elsewhere.
- **Errors:** no status is passed up. `RaiseIf` calls `ube.bare.fail`, which never returns.
- **Attributes:** no red zone (interrupts use the same stack), no stack probes, no built-in library functions, in raw files no implicit SSE; no check of the
  stack's end. Module variables are read and written as atomics of the weakest kind, so a loop that waits for an interrupt handler sees the change; `Mem` functions are volatile.
- **memcpy, memmove, memset,** which LLVM may call for large copies, are in `memory.ll`: a few instructions each, dropped when not used.
- **Same bytes:** the .ll files and the options do not depend on the host. LLVM's versions differ in the machine code, as for the Linux compiler (above).
- **Tested:** `tests/step12/bare`, booted in VirtualBox with BIOS and with UEFI.

## Steps

1. Procedures, Long/LongLong/Boolean/String, expressions with overflow and division checks, If/For/Do,
   `On Error` in all forms, `Resume` in all forms, `Error n`, `Err` as a value, `Error$`, `Exit`,
   `End`, the console, `CallNew` (statement form) and the end of the program waiting for threads. On
   Windows, then Linux. Each test runs several threads.
2. Classes and objects between UBE code: class modules, New, `As New`, Set, Nothing, Is, TypeOf, Me,
   Property Get/Let/Set, Public variables of classes, Friend, Implements, Class_Initialize and
   Class_Terminate, reference counting that is safe on threads, the end of the program terminating
   every object still alive. `Err` becomes the real object. Done and tested on Windows and Linux,
   including default members (`Attribute Name.VB_UserMemId = 0` after a procedure's first line or
   after a variable) and `Err` as std-lib's `ErrObject` class, reached through `Information.Err`.
3. Arrays and UDTs, then the rest of the subset the compiler uses, then UBE compiles itself. Found by
   giving the compiler's own project to the seed (2026-12-26), in this order:
   1. Select Case (all forms) and `#If`/`#Const` conditional compilation. Select Case is done and
      tested (`tests/step3/SelectCase`, Windows and Linux): the test value is kept in a hidden slot
      (a String owned like a local), each Case item is a statement of its own, so items are worked
      out in order only until one matches and, under On Error Resume Next, a failing item counts as
      not matching; a failing test value goes to Case Else. `Case < 5` is read as `Case Is < 5`.
      Conditional compilation is done and tested (`tests/step3/CondComp`, Windows and Linux): the
      Lexer works out the # lines itself and drops the tokens of branches not taken (they are still
      split into tokens, and only an unclosed string there is an error). Constants live in
      `CondTable`: the predefined ones of the target, the project's `CondComp=` and `-d` (program
      modules only; std-lib sees just the predefined ones), and each module's `#Const`. Values are
      whole numbers (Long), Booleans, Strings and Doubles (since step 5.1, `^` since 5.5).
   2. Arrays: fixed and dynamic, ReDim and ReDim Preserve, Erase, UBound/LBound, arrays as
      parameters and results, arrays of Strings and objects, As New arrays, thread-safe as everything
      else. Done and tested on Windows and Linux (see "Arrays").
   3. UDTs (`Type`): members of every type, nested, in arrays, as parameters and results, in classes
      and threads. Done and tested on Windows and Linux (see "User-defined types"). It also brought
      stack probes for big frames (see "The code the compiler makes").
   4. The String functions the compiler calls: Mid$, Left$, Right$, LCase$, UCase$, Trim$, Len, InStr,
      InStrRev, Replace, Split, Chr$, Asc, AscW, Space$, CStr; `Len`/`LenB` of a UDT and `LSet` for
      Strings and UDTs. Done and tested on Windows and Linux, with the rest of the Strings module, the
      Mid statement, RSet, text to integers and the conversion functions (see "Strings"). The
      compiler's one `Format$` (the build time) became integer arithmetic, and its one text-compare
      `InStr` a search in `LCase$` of the text.
   5. The Host module for the UBE builds, then `bootstrap\UBE64.ube` and `UBELinux.ube`, and UBE
      compiles itself. Found when the seed compiled the compiler's modules with a stand-in Host
      (2026-12-26): everything else compiles already, so only the Host is missing. VB6 itself has no
      way to run a program and wait for its exit code (Shell returns at once), so the Host needs the
      system's API, as the seed's does. In this order:
      1. `Declare` in programs, as `00-foundations.md` "Declare statements" fixes it: the library is
         loaded at the first call (LoadLibraryW / GetProcAddress, dlopen / dlsym) and kept, with VB6's
         error numbers, and `Err.LastDllError` is set after each call. Numbers, LongPtr, `As Any`,
         Types without Strings, and elements ByRef first; String parameters and results (the narrow
         copy-in/copy-back rules) come with the encodings. std-lib's own Declares stay linked
         directly (system libraries only).
         Done and tested on Windows and Linux (see "Declares in programs").
      2. `Command$` in std-lib (00 "Command$"), used by both Hosts. Done and tested on Windows and
         Linux (see "The command line").
      3. `host/windows/HostWin.bas` and `host/linux/HostLin.bas`: the seed Host's procedures on the
         system API through Declares; `bootstrap\UBE64.ube`, `UBE64NoConsole.ube`, `UBELinux.ube`.
         Done.
      4. Check: the 64-bit compiler makes the same IR as the seed for every test and for itself, and
         builds itself again (a fixed point); the Linux compiler runs on the Mint VM. Done (see
         "Building UBE"); it found that the Windows `clang` call did not name its target, that the
         Linux stand-in folder was never removed, and that a compiler on Linux made Windows programs
         by default.
      5. The UBE builds parse and generate modules on several threads (`#If UBE Then`), as the owner
         requires of the compiler UBE makes. Done, with CallNew's value and the Thread object it
         needs (see "Threads" and "Building UBE"). Step 3.5 is done.
4. The statements and declarations that need no new type (chosen 2026-12-26, after step 3: each later
   step needs the one before it, and these need none): `Enum`, `With`, `Static` locals and procedures,
   `GoSub`/`Return`, `On ... GoTo`/`On ... GoSub`, named arguments, `Like` (binary compare), fixed-length
   strings, `Event`/`RaiseEvent`/`WithEvents` between UBE objects, `AddressOf`, `Stop`.
   1. `Enum`, with `As Module.Name` and the rest of the constant operators. Done (see "Enums").
   2. `With`. Done (see "With").
   3. `Static` locals and procedures, and assigning to a standard module's Property. Done (see
      "Static").
   4. `GoSub`/`Return`. Done (see "GoSub").
   5. `On ... GoTo`/`On ... GoSub`. Done (see "GoSub").
   6. Named arguments. Done (see "Named arguments").
   7. `Like` with binary compare. Done (see "Like").
      Text compare: step 7.5 (see "Text without case").
   8. Fixed-length strings, `String * n`, and large locals on the heap. Done (see "Fixed-length
      strings"). Checked on Linux Mint with step 4.7: every program gives Windows' output (CondComp
      differs by design), memory stays flat, BigFail gives error 7 under `ulimit -v`, and the Linux
      compiler reaches its fixed point.
   9. `Event`, `RaiseEvent` and `WithEvents` between UBE objects. Done (see "Events"). Checked on
      Linux Mint too: every program gives Windows' output, EvThreads passes 100 runs in a row, its long
      run (1.6 million listeners on 8 threads) stays at 1.9 MB, and the Linux compiler reaches its
      fixed point.
   10. `AddressOf`. Done (see "AddressOf"). Checked on Linux Mint too: every program gives Windows'
      output, AddrOf passes 100 runs in a row, its long run (16,000 threads from `pthread_create`)
      stays at 1.9 MB, and the Linux compiler reaches its fixed point.
   11. `Stop`. Done (see "Stop"). Checked on Linux Mint too: Stop and End give Windows' output,
      StopThread passes 100 runs in a row, and the Linux compiler reaches its fixed point.

   Step 4 is done.
5. Numbers with a fraction: Single, Double and Currency (literals, `/` and `^`, conversions and their
   rounding, For loops), the math functions, `Rnd`/`Randomize`, and numbers as text both ways (`CStr`,
   `Str`, `Val`, `Hex`, `Oct`; `11-numbers.md`). In this order (chosen 2026-12-27; each part needs the
   ones before it, and tests print numbers only from part 2 on):
   1. Single and Double values: literals, variables, arrays, Type members, parameters
      and Declares, `+ - * /`, unary minus, comparisons, the conversions between all number types
      (`CByte` to `CDbl`, half to even, error 6) and on assignment and arguments, For loops, constant
      expressions with the same bits as at run time, errors 6 and 11. The compiler works these numbers
      out without Double of its own (the VB6 seed's x87 would give other bits than UBE's code):
      `SoftFloat.bas`, IEEE arithmetic in whole numbers.
      Done (see "Numbers with a fraction"). Checked on
      Linux Mint too: `Fract` gives Windows' bits, `FractUse` passes 20 runs in a row, and the Linux compiler
      reaches its fixed point.
   2. Numbers as text: `CStr`, `&` and `Str` of Single and Double, and printing them. Done (see "Numbers
      with a fraction"). Checked on Linux Mint too: `TextNums` gives Windows' text, `FractUse` passes 20
      runs in a row, and the Linux compiler reaches its fixed point.
   3. Text as numbers: the conversions of Strings, `Val`, a String where a number is wanted. Done (see
      "Numbers with a fraction"). Checked on Linux Mint too: `TextRead` gives Windows' output and the Linux
      compiler reaches its fixed point.
   4. Currency. Done (see "Currency"). Checked on Linux Mint too: `Money` gives Windows' output, `MoneyUse` passes 20
      runs in a row, and the Linux compiler reaches its fixed point.
   5. The math functions (see "Math functions"):
      1. `Abs`, `Sgn`, `Fix`, `Int`, `Round`, `Sqr` (`\` and `Mod` with fractions came with 5.1).
      2. `^`, `Exp`, `Log`, also `^` in constants and `#If` lines.
      3. `Sin`, `Cos`, `Tan`, `Atn`.

      Done. Checked on Linux Mint too: every test gives Windows' output, to the bit, and the Linux compiler
      reaches its fixed point.
   6. `Rnd` and `Randomize`. Done (see "Rnd, Randomize, Hex and Oct").
   7. `Hex` and `Oct` of every type. Done. Both checked on Linux Mint too: every test gives Windows' output, and
      the Linux compiler reaches its fixed point.

   Step 5 is done.
6. Variants (they hold every type above). A Variant is 24 bytes of storage, and its value in an expression is
   the storage's address, as for a user-defined type (`TY_VARIANT`, a temporary kind of its own). The rules
   of the operators and conversions are written once, in std-lib, and work on addresses; a typed operand
   beside a Variant is put into a Variant on the stack first. In this order:
   1. Variables, arrays, members, parameters and results `As Variant` or without `As`; Empty, Null, Error values
      and objects in them; assignment, `Set`, conversions to and from every type; `VarType`, `TypeName`,
      `IsEmpty`, `IsNull`, `IsNumeric`, `IsObject`, `IsError`, `CVar`, `CVErr`. Done (see "Variants").
   2. The operators, conditions, `Select Case` and `For` with Variants, checked against VB6 over every pair of types. Done (see
      "Variants").
   3. Decimal: `CDec`, `As Decimal`, its arithmetic and text. Done (see "Decimal").
   4. Arrays and Types in Variants: `v(i)`, `Array`, `IsArray`, `ReDim v(n)`, `For Each`. Done (see "Arrays in Variants" and
      "For Each").
   5. ByRef Variants (a typed variable given to a Variant parameter), `ParamArray`, Optional Variants and
      `IsMissing`; `Err.Raise` takes Variants. Done (see "ByRef Variants").
   6. The Variant forms of the library's functions beside the `$` forms, with their Null rules.
   7. `Thread.Result`; Variants, objects and Types that hold them through `CallNew`, and methods and Declares as its targets. Done (see
      "Threads").
7. Dates and `Format` (`12-dates-format.md`), then files (`13-files.md`), then the rest of the library
   (`14-interaction-info-errors.md`, `24-app-and-globals.md`, Collection, the Console object with Show), and
   `VBA.` before the name of a library procedure or module (`VBA.Rnd`, `VBA.Math.Rnd`), which VB6 programs use.
   In this order (chosen 2026-12-27):
   1. The Date type: literals, constants, text, calculations, `CDate`, `CVDate`, `IsDate`. Done (see "Dates").
      Checked on Linux Mint too: every test gives Windows' output, and the Linux compiler reaches its fixed point.
   2. The clock (`Now`, `Date`, `Time`, `Timer` and the statements that set it) and the date functions (`DateSerial` to
      `DatePart`, `DateValue`, `TimeValue`, `Calendar`). Done (see "Date functions"). Checked on Linux Mint too: every test gives
      Windows' output, and the Linux compiler reaches its fixed point.
   3. `Format` and its family, `MonthName`, `WeekdayName`. Done (see "Format"). Checked on Linux Mint too: every test
      gives Windows' output in the same locale, and the Linux compiler reaches its fixed point.
   4. Files. Done (see "Files"). Checked on Linux Mint too: every test gives Windows' output, apart from hidden files, which
      Linux marks by name, and the Linux compiler reaches its fixed point.
   5. `Collection`, `Filter`, comparing text without case (`Option Compare Text`, the Compare arguments), and the rest of
      the Interaction and Information modules. Done (see "Text without case", "Collection", "Interaction and Information").
      Checked on Linux Mint too: every test gives Windows' output apart from the orders of text that the table leaves to Windows,
      and the Linux compiler reaches its fixed point. CreateObject, GetObject and CallByName: step 8.
   6. App, the Console object, `VBA.` before a name. Done (see "App", "The Console object", "Names of libraries"). Checked on Linux
      Mint too. Screen, Clipboard and Printer come with forms.
   7. What is left of VBA's functions: the byte functions, StrConv, the financial functions; and Strings, Types with Strings, arrays,
      Variants, varargs and ByVal at the call in the program's Declares. Done (see "Bytes, StrConv and code pages", "Financial
      functions", "Declares in programs"). Checked on Linux Mint too: the same output.
   8. What is left of the language: `DefBool` to `DefVar`, `Debug.Print` and `Debug.Assert`, PerThread, SyncLock, `Asm`, Long128, VBRUN's
      constants. Done (see "SyncLock, Mutex and PerThread", "Asm", "Debug builds and undeclared variables", "Long128").
      Checked on Linux Mint too.
8. Objects whose class is not known, then forms and controls (`20`-`23`), then the IDE and the source-level debugger.
   1. Late binding through `As Object` and Variants, CallByName, For Each over a program's own classes. Done (see "Late binding").
   2. The COM side: IDispatch, CreateObject and GetObject, UBE objects handed to COM. Done (see "COM").
   3. Type libraries (`Reference=`): COM classes and constants known by name, COM's events: done (see "References"). A description of the
      program's own classes for others comes with part 8 of "Forms".
9. Forms and controls, in the order given in "Forms". Parts 1 to 6 are done: everything on Windows, and forms on Linux.

The order was chosen by the agents (owner, 2026-12-26: "You decide."). The COM side waits for Variants
because late binding passes Variants; building its shape earlier would have meant parts that answer
"not supported", which the rules forbid. Step 2's objects are made so the COM side can be added
without changing programs (see "Objects" below).

Attribute VB_Name = "modTargetWindows"
'The Windows target (modBuild): the start-up code of a program for 64-bit Windows, then LLVM (llvm-dlltool, clang,
'lld-link) turns its IR into an EXE that needs no C library and no runtime DLL.
Option Explicit

'The main thread's stack: its size, given to the linker, and the part kept free below the lowest address a
'call may start from (for the frame of the call itself).
Private Const STACK_SIZE As Long = 67108864     '64 MB
Private Const STACK_SPARE As Long = 1048576     '1 MB
'The part of the stack the system commits when the program starts: calls within it never need memory the
'program may have used up by then (found 2026-12-12: objects that filled a job's 64 MB ended in a crash when
'their release needed a new stack page).
Private Const STACK_COMMIT As Long = 1048576    '1 MB
'The functions of kernel32 that the start-up code and its routines call (WindowsStartupIR, LibraryIR, HeapIR, ThreadIR,
'MemoryIR), as a list of modBuild's (ImportDeclarations): the IR declares them all at its start, and kernel32.def names
'them all (LLVM drops those a program does not call, and the program imports only the others). Made programs are
'marked for Windows Vista (lld-link writes 6.0 as their system version) and run on Windows 7 and later (seen on Windows 7
'SP1; Vista is not tested: no Vista at hand), so only functions that Vista's kernel32 has by Microsoft's documentation go
'here (the case import-floor-exists checks them against Windows 7's kernel32).
'One that came later is looked up when it is needed instead (ThreadIR: GetCurrentThreadStackLimits, Windows 8). A Declare
'of a function listed here is bound to the import (WindowsBoundImport, modEmit BoundImport); a Declare of any other stays
'lazy, found at its first call (error 453 where the system has none).
Private Const KERNEL32_FLOOR As String = "|void @ExitProcess(i32) noreturn|i32 @GetLocaleInfoW(i32, i32, ptr, i32)|ptr @LoadLibraryW(ptr)|ptr @GetModuleHandleW(ptr)|ptr @GetProcAddress(ptr, ptr)|i32 @GetLastError()|void @SetLastError(i32)|ptr @GetProcessHeap()|ptr @HeapAlloc(ptr, i32, i64)|i32 @HeapFree(ptr, i32, ptr)|ptr @HeapReAlloc(ptr, i32, ptr, i64)|i64 @HeapSize(ptr, i32, ptr)|i32 @FlsAlloc(ptr)|ptr @FlsGetValue(i32)|i32 @FlsSetValue(i32, ptr)|i32 @FlsFree(i32)|i32 @SwitchToThread()|void @Sleep(i32)|ptr @AddVectoredExceptionHandler(i32, ptr)|"

'Tells whether a function of kernel32 (Name, with its case) is one every Windows a made program loads on has, which the
'start-up code declares (KERNEL32_FLOOR): a Declare of it is bound to the import (modEmit BoundImport).
Public Function WindowsBoundImport(ByVal Name As String) As Boolean
  WindowsBoundImport = ImportListed(KERNEL32_FLOOR, Name)
End Function

'Returns the IR of the program's start: it makes the main thread's context (zeroed, with the stack limit
'that calls check), calls Main with it and ends the process with Main's value (0 for Sub Main). The context
'is the first thing on the stack, so its address is where the stack starts. The routines for procedures in
'DLLs follow it (LibraryIR), then those for arrays' memory (HeapIR). When the program uses Peek or Poke (UsesMemory), their routines follow too
'(MemoryIR), and the start registers the handler that catches their faults. Before Main it asks Windows once for
'a setting of the user's locale (the name of January, into a buffer of its own): made for the first time with
'the memory full, Windows falls back to English names of months for the rest of the process, while the other
'settings stay the user's (measured 2026-12-17: MonthName(3) "March" instead of "marts"); asked once at the start,
'they stay right.
Public Function WindowsStartupIR(ByVal MainIsFunction As Boolean, ByVal UsesMemory As Boolean, ByVal ContextSize As Long) As String
  Dim Text As String

  'Every function of kernel32 it and its routines call (KERNEL32_FLOOR).
  Text = ImportDeclarations(KERNEL32_FLOOR, "dllimport ")
  Text = Text & "@ube.locale.text = internal global [80 x i16] zeroinitializer" & vbLf
  Text = Text & "@ube.main.ctx = internal global ptr null" & vbLf & vbLf
  Text = Text & "define void @ube_start() noreturn nounwind {" & vbLf & "entry:" & vbLf
  If UsesMemory Then Text = Text & "  %handler = call ptr @AddVectoredExceptionHandler(i32 1, ptr @ube.memory.handler)" & vbLf
  Text = Text & "  %ctx = alloca [" & CStr(ContextSize) & " x i8], align 16" & vbLf
  'Zeroed by memset: a store of a whole [n x i8] made clang take 4 s on any program once PerThread arrays made the
  'context 31 KB (LLVM split it into a store per byte).
  Text = Text & "  call void @llvm.memset.p0.i64(ptr align 16 %ctx, i8 0, i64 " & CStr(ContextSize) & ", i1 false)" & vbLf
  Text = Text & "  %stack.top = ptrtoint ptr %ctx to i64" & vbLf
  Text = Text & "  %stack.limit = sub i64 %stack.top, " & CStr(STACK_SIZE - STACK_SPARE) & vbLf
  Text = Text & "  %stack.limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT) & vbLf
  Text = Text & "  store i64 %stack.limit, ptr %stack.limitp" & vbLf
  Text = Text & "  %stack.topp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_TOP) & vbLf
  Text = Text & "  store i64 %stack.top, ptr %stack.topp" & vbLf
  'The main thread's context, for the entries the system calls (modEmit EmitCallbackEntries, T42).
  Text = Text & "  store ptr %ctx, ptr @ube.main.ctx" & vbLf
  'Main's frame must fit above the limit too; else error 28 (Out of stack space) ends the program at once, with its
  'message and exit code 1 (MainNoStackIR), as a call that does not fit fails with error 28. The stack's size is fixed
  'here, so only a frame larger than the room above the limit can fail it, and only such a program carries the check
  '(it fails always then).
  If (MainFrameBytes() > (STACK_SIZE - STACK_SPARE)) Then
    Text = Text & "  %main.frame = load i64, ptr @ube.main.frame" & vbLf
    Text = Text & "  %main.need = add i64 %stack.limit, %main.frame" & vbLf
    Text = Text & "  %main.deep = icmp ult i64 %stack.top, %main.need" & vbLf
    Text = Text & "  br i1 %main.deep, label %deep, label %run" & vbLf
    Text = Text & "deep:" & vbLf
    Text = Text & MainNoStackIR()
    Text = Text & "run:" & vbLf
  End If
  'LOCALE_USER_DEFAULT (&H400), LOCALE_SMONTHNAME1 (&H38).
  Text = Text & "  %located = call i32 @GetLocaleInfoW(i32 1024, i32 56, ptr @ube.locale.text, i32 80)" & vbLf
  If MainIsFunction Then
    Text = Text & "  %code = call i32 " & IR_MAIN_NAME & "(ptr %ctx)" & vbLf
    Text = Text & MainRaisedCheck()
    Text = Text & "  call void @ube.program.end(ptr %ctx)" & vbLf
    Text = Text & "  call void @ExitProcess(i32 %code)" & vbLf
  Else
    Text = Text & "  call void " & IR_MAIN_NAME & "(ptr %ctx)" & vbLf
    Text = Text & MainRaisedCheck()
    Text = Text & "  call void @ube.program.end(ptr %ctx)" & vbLf
    Text = Text & "  call void @ExitProcess(i32 0)" & vbLf
  End If
  Text = Text & "  unreachable" & vbLf & "}" & vbLf
  Text = Text & LibraryIR() & HeapIR() & RuntimeIR() & ThreadIR(ContextSize)
  If UsesMemory Then Text = Text & MemoryIR()
  WindowsStartupIR = Text
End Function

'Returns the IR that finds the context of the thread a callback runs on (T42 part 2, T43; modEmit's entries call
'@ube.thread.context). On the main thread's stack (between its limit less STACK_SPARE and its context, at the top
'of that stack) it is the main thread's. Another thread's is kept in a fiber-local slot of Windows (FlsAlloc,
'taken the first time any thread needs it; two threads at once: one keeps its slot, the other frees its own): the
'first callback on a thread makes it (ContextSize bytes, all 0), with the stack limit at the thread's lowest
'stack address plus a quarter of its stack, at most STACK_SPARE (@ube.thread.stacklimits). Without memory or
'a slot it gives null. On another thread it keeps the system's last error for the code that called back. When the
'thread ends, Windows calls @ube.thread.ended with it: what its PerThread variables and Err hold goes back
'(@ube.thread.end, modEmit), then its memory. A program without AddressOf calls
'none of this, so LLVM leaves it and its imports out.
Private Function ThreadIR(ByVal ContextSize As Long) As String
  Dim Text As String

  Text = vbLf
  'FLS_OUT_OF_INDEXES (-1) until a slot is taken.
  Text = Text & "@ube.thread.slot = internal global i32 -1, align 4" & vbLf & vbLf
  Text = Text & "define internal ptr @ube.thread.context() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %lowp = alloca i64, align 8" & vbLf
  Text = Text & "  %highp = alloca i64, align 8" & vbLf
  Text = Text & MainStackTest(STACK_SPARE)
  Text = Text & "other:" & vbLf
  'The system's last error stays as the caller left it: FlsGetValue sets it (0, or 87 when the thread has no value yet;
  'measured 2026-12-25), and so can the rest (FlsAlloc, HeapAlloc, the lookup in @ube.thread.stacklimits: 127 where it
  'finds nothing). Outside code that calls back into the program reads what it set before the call (case
  'addressof-thread-stack-fallback).
  Text = Text & "  %lasterror = call i32 @GetLastError()" & vbLf
  Text = Text & "  %slot = load atomic i32, ptr @ube.thread.slot acquire, align 4" & vbLf
  Text = Text & "  %noslot = icmp eq i32 %slot, -1" & vbLf
  Text = Text & "  br i1 %noslot, label %makeslot, label %look" & vbLf
  Text = Text & "makeslot:" & vbLf
  Text = Text & "  %new = call i32 @FlsAlloc(ptr @ube.thread.ended)" & vbLf
  Text = Text & "  %failed = icmp eq i32 %new, -1" & vbLf
  Text = Text & "  br i1 %failed, label %none, label %claim" & vbLf
  Text = Text & "claim:" & vbLf
  Text = Text & "  %pair = cmpxchg ptr @ube.thread.slot, i32 -1, i32 %new acq_rel acquire" & vbLf
  Text = Text & "  %won = extractvalue { i32, i1 } %pair, 1" & vbLf
  Text = Text & "  %seen = extractvalue { i32, i1 } %pair, 0" & vbLf
  Text = Text & "  br i1 %won, label %look, label %lost" & vbLf
  Text = Text & "lost:" & vbLf
  Text = Text & "  %freed = call i32 @FlsFree(i32 %new)" & vbLf
  Text = Text & "  br label %look" & vbLf
  Text = Text & "look:" & vbLf
  Text = Text & "  %index = phi i32 [ %slot, %other ], [ %new, %claim ], [ %seen, %lost ]" & vbLf
  Text = Text & "  %ctx = call ptr @FlsGetValue(i32 %index)" & vbLf
  Text = Text & "  %has = icmp ne ptr %ctx, null" & vbLf
  Text = Text & "  br i1 %has, label %found, label %make" & vbLf
  Text = Text & "found:" & vbLf
  Text = Text & "  call void @SetLastError(i32 %lasterror)" & vbLf
  Text = Text & "  ret ptr %ctx" & vbLf
  Text = Text & "make:" & vbLf
  Text = Text & "  %made = call ptr @ube.heap.allocate(i64 " & CStr(ContextSize) & ")" & vbLf
  Text = Text & "  %nomemory = icmp eq ptr %made, null" & vbLf
  Text = Text & "  br i1 %nomemory, label %none, label %limits" & vbLf
  Text = Text & "limits:" & vbLf
  Text = Text & "  call void @ube.thread.stacklimits(ptr %lowp, ptr %highp)" & vbLf
  Text = Text & "  %low = load i64, ptr %lowp" & vbLf
  Text = Text & "  %high = load i64, ptr %highp" & vbLf
  Text = Text & ThreadLimit("%low", "%high", "%made", STACK_SPARE)
  Text = Text & "  %toppp = getelementptr i8, ptr %made, i64 " & CStr(CONTEXT_STACK_TOP) & vbLf
  Text = Text & "  store i64 %high, ptr %toppp" & vbLf
  Text = Text & "  %set = call i32 @FlsSetValue(i32 %index, ptr %made)" & vbLf
  Text = Text & "  %unset = icmp eq i32 %set, 0" & vbLf
  Text = Text & "  br i1 %unset, label %drop, label %done" & vbLf
  Text = Text & "drop:" & vbLf
  Text = Text & "  call void @ube.heap.free(ptr %made)" & vbLf
  Text = Text & "  br label %none" & vbLf
  Text = Text & "done:" & vbLf
  Text = Text & "  call void @SetLastError(i32 %lasterror)" & vbLf
  Text = Text & "  ret ptr %made" & vbLf
  Text = Text & "none:" & vbLf
  Text = Text & "  call void @SetLastError(i32 %lasterror)" & vbLf
  Text = Text & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  'The lowest and the highest address of the thread's stack. Windows 8 and later have GetCurrentThreadStackLimits for
  'it, found here when it is needed (in kernel32, which every process has loaded: GetModuleHandleW, no load to count),
  'so that a program still loads on Windows Vista and 7, which have none. There they are read where that function reads
  'them (disassembled in Windows 11's kernelbase.dll, 2026-12-25): the thread's environment block (at gs:0), the end of
  'the stack's reserved memory at 0x1478 (DeallocationStack) and its top at 8 (StackBase), at the same places in every
  'x64 Windows (seen on Windows 7; on Windows 8 and later the case addressof-thread-stack-fallback refuses the lookup).
  Text = Text & "@ube.thread.kernel32 = private unnamed_addr constant [13 x i16] [i16 107, i16 101, i16 114, i16 110, i16 101, i16 108, i16 51, i16 50, i16 46, i16 100, i16 108, i16 108, i16 0]" & vbLf
  Text = Text & "@ube.thread.limitsname = private unnamed_addr constant [28 x i8] c""GetCurrentThreadStackLimits\00""" & vbLf
  Text = Text & "define internal void @ube.thread.stacklimits(ptr %lowp, ptr %highp) noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %library = call ptr @GetModuleHandleW(ptr @ube.thread.kernel32)" & vbLf
  Text = Text & "  %loaded = icmp ne ptr %library, null" & vbLf & "  br i1 %loaded, label %find, label %block" & vbLf & "find:" & vbLf
  Text = Text & "  %limits = call ptr @GetProcAddress(ptr %library, ptr @ube.thread.limitsname)" & vbLf
  Text = Text & "  %found = icmp ne ptr %limits, null" & vbLf & "  br i1 %found, label %call, label %block" & vbLf & "call:" & vbLf
  Text = Text & "  call void %limits(ptr %lowp, ptr %highp)" & vbLf & "  ret void" & vbLf & "block:" & vbLf
  Text = Text & "  %low = load volatile i64, ptr addrspace(256) inttoptr (i64 5240 to ptr addrspace(256)), align 8" & vbLf
  Text = Text & "  %high = load volatile i64, ptr addrspace(256) inttoptr (i64 8 to ptr addrspace(256)), align 8" & vbLf
  Text = Text & "  store i64 %low, ptr %lowp" & vbLf & "  store i64 %high, ptr %highp" & vbLf & "  ret void" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.thread.ended(ptr %ctx) {" & vbLf & "entry:" & vbLf
  Text = Text & "  %none = icmp eq ptr %ctx, null" & vbLf
  Text = Text & "  br i1 %none, label %done, label %end" & vbLf
  Text = Text & "end:" & vbLf
  Text = Text & "  call void @ube.thread.end(ptr %ctx)" & vbLf
  Text = Text & "  call void @ube.heap.free(ptr %ctx)" & vbLf
  Text = Text & "  br label %done" & vbLf
  Text = Text & "done:" & vbLf
  Text = Text & "  ret void" & vbLf & "}" & vbLf
  'Lets another thread run (@ube.lock.wait, @ube.thread.enter).
  Text = Text & vbLf & "define internal void @ube.thread.yield() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %switched = call i32 @SwitchToThread()" & vbLf & "  ret void" & vbLf & "}" & vbLf
  Text = Text & vbLf & "define internal void @ube.thread.sleep() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  call void @Sleep(i32 1)" & vbLf & "  ret void" & vbLf & "}" & vbLf
  ThreadIR = Text
End Function

'Returns the routines LLVM's code may call that a C library would have: memset, memcpy and memmove (for
'copying and clearing records) and __chkstk (it touches each page of a frame larger than 4 KB in order, so
'Windows grows the stack). Written in assembly, so LLVM cannot turn them into calls of themselves. Then the
'symbol _fltused, which the C library defines.
Private Function RuntimeIR() As String
  Dim Text As String

  Text = vbLf & AsmLine(".text") & AsmLine(".globl memset") & AsmLine(".globl memcpy") & AsmLine(".globl memmove") & AsmLine(".globl __chkstk")
  'memset(rcx = place, edx = byte, r8 = count): rep stosb; returns the place.
  Text = Text & AsmLine("memset:") & AsmCode("pushq %rdi") & AsmCode("movq %rcx, %rdi") & AsmCode("movq %rcx, %r9") & _
    AsmCode("movl %edx, %eax") & AsmCode("movq %r8, %rcx") & AsmCode("rep stosb") & AsmCode("movq %r9, %rax") & AsmCode("popq %rdi") & AsmCode("retq")
  'memcpy(rcx = to, rdx = from, r8 = count): rep movsb; returns to.
  Text = Text & AsmLine("memcpy:") & AsmCode("pushq %rdi") & AsmCode("pushq %rsi") & AsmCode("movq %rcx, %rax") & AsmCode("movq %rcx, %rdi") & _
    AsmCode("movq %rdx, %rsi") & AsmCode("movq %r8, %rcx") & AsmCode("rep movsb") & AsmCode("popq %rsi") & AsmCode("popq %rdi") & AsmCode("retq")
  'memmove: as memcpy, but backwards (from the last byte) when the places overlap with to after from.
  Text = Text & AsmLine("memmove:") & AsmCode("pushq %rdi") & AsmCode("pushq %rsi") & AsmCode("movq %rcx, %rax") & AsmCode("movq %rcx, %rdi") & _
    AsmCode("movq %rdx, %rsi") & AsmCode("movq %r8, %rcx") & AsmCode("cmpq %rsi, %rdi") & AsmCode("jbe ube.move.forward") & _
    AsmCode("leaq (%rsi,%rcx), %r9") & AsmCode("cmpq %r9, %rdi") & AsmCode("jae ube.move.forward") & _
    AsmCode("leaq -1(%rdi,%rcx), %rdi") & AsmCode("leaq -1(%rsi,%rcx), %rsi") & AsmCode("std") & AsmCode("rep movsb") & AsmCode("cld") & _
    AsmCode("jmp ube.move.done") & AsmLine("ube.move.forward:") & AsmCode("rep movsb") & AsmLine("ube.move.done:") & _
    AsmCode("popq %rsi") & AsmCode("popq %rdi") & AsmCode("retq")
  '__chkstk(rax = frame size): touches every page from the caller's stack pointer down; keeps every register.
  Text = Text & AsmLine("__chkstk:") & AsmCode("pushq %rcx") & AsmCode("pushq %rax") & AsmCode("cmpq $4096, %rax") & _
    AsmCode("leaq 24(%rsp), %rcx") & AsmCode("jb ube.chkstk.last") & AsmLine("ube.chkstk.page:") & AsmCode("subq $4096, %rcx") & _
    AsmCode("testq %rcx, (%rcx)") & AsmCode("subq $4096, %rax") & AsmCode("cmpq $4096, %rax") & AsmCode("ja ube.chkstk.page") & _
    AsmLine("ube.chkstk.last:") & AsmCode("subq %rax, %rcx") & AsmCode("testq %rcx, (%rcx)") & AsmCode("popq %rax") & AsmCode("popq %rcx") & AsmCode("retq")
  '_fltused: a program that uses Singles or Doubles refers to it (the C library's sign that floating point is used).
  Text = Text & vbLf & "@_fltused = dso_local global i32 0" & vbLf
  RuntimeIR = Text
End Function

'Returns the IR of Peek's and Poke's routines (modEmit): @ube.memory.read<bits>(rcx = address, rdx unused,
'r8 = ok) returns what is there; @ube.memory.write<bits>(rcx = address, rdx = value, r8 = ok) writes there.
'They are written in assembly between ube.memory.begin and ube.memory.end, so a fault inside them is known by
'where it happened: the handler (registered first in the chain by the start) sends such a fault to
'ube.memory.fault, which stores 0 at ok and returns 0. Any other fault goes on to Windows as before.
Private Function MemoryIR() As String
  Dim Text As String

  Text = vbLf & "module asm ""\09.text""" & vbLf
  Text = Text & "module asm ""\09.p2align 4""" & vbLf
  Text = Text & "module asm ""ube.memory.begin:""" & vbLf
  Text = Text & MemoryRoutine("read8", "movzbl (%rcx), %eax")
  Text = Text & MemoryRoutine("read16", "movzwl (%rcx), %eax")
  Text = Text & MemoryRoutine("read32", "movl (%rcx), %eax")
  Text = Text & MemoryRoutine("read64", "movq (%rcx), %rax")
  Text = Text & MemoryRoutine("write8", "movb %dl, (%rcx)")
  Text = Text & MemoryRoutine("write16", "movw %dx, (%rcx)")
  Text = Text & MemoryRoutine("write32", "movl %edx, (%rcx)")
  Text = Text & MemoryRoutine("write64", "movq %rdx, (%rcx)")
  Text = Text & "module asm ""ube.memory.fault:""" & vbLf
  Text = Text & "module asm ""\09movb $0, (%r8)""" & vbLf
  Text = Text & "module asm ""\09xorl %eax, %eax""" & vbLf
  Text = Text & "module asm ""\09retq""" & vbLf
  Text = Text & "module asm ""ube.memory.end:""" & vbLf & vbLf
  Text = Text & "declare void @ube.memory.begin()" & vbLf
  Text = Text & "declare void @ube.memory.end()" & vbLf
  Text = Text & "declare void @ube.memory.fault()" & vbLf
  Text = Text & vbLf
  'The handler gets EXCEPTION_POINTERS: the record (code at 0, address at 16) and the context (Rip at 248).
  'Caught: access violation (C0000005), in-page error (C0000006) and guard page (80000001).
  Text = Text & "define internal i32 @ube.memory.handler(ptr %info) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %record = load ptr, ptr %info" & vbLf
  Text = Text & "  %code = load i32, ptr %record" & vbLf
  Text = Text & "  %access = icmp eq i32 %code, -1073741819" & vbLf
  Text = Text & "  %inpage = icmp eq i32 %code, -1073741818" & vbLf
  Text = Text & "  %guard = icmp eq i32 %code, -2147483647" & vbLf
  Text = Text & "  %either = or i1 %access, %inpage" & vbLf
  Text = Text & "  %known = or i1 %either, %guard" & vbLf
  Text = Text & "  br i1 %known, label %where, label %pass" & vbLf
  Text = Text & "where:" & vbLf
  Text = Text & "  %addressp = getelementptr i8, ptr %record, i64 16" & vbLf
  Text = Text & "  %address = load i64, ptr %addressp" & vbLf
  Text = Text & "  %begin = ptrtoint ptr @ube.memory.begin to i64" & vbLf
  Text = Text & "  %end = ptrtoint ptr @ube.memory.end to i64" & vbLf
  Text = Text & "  %low = icmp uge i64 %address, %begin" & vbLf
  Text = Text & "  %high = icmp ult i64 %address, %end" & vbLf
  Text = Text & "  %inside = and i1 %low, %high" & vbLf
  Text = Text & "  br i1 %inside, label %catch, label %pass" & vbLf
  Text = Text & "catch:" & vbLf
  Text = Text & "  %contextp = getelementptr i8, ptr %info, i64 8" & vbLf
  Text = Text & "  %context = load ptr, ptr %contextp" & vbLf
  Text = Text & "  %ripp = getelementptr i8, ptr %context, i64 248" & vbLf
  Text = Text & "  %fault = ptrtoint ptr @ube.memory.fault to i64" & vbLf
  Text = Text & "  store i64 %fault, ptr %ripp" & vbLf
  Text = Text & "  ret i32 -1" & vbLf
  Text = Text & "pass:" & vbLf
  Text = Text & "  ret i32 0" & vbLf & "}" & vbLf
  MemoryIR = Text
End Function

'Returns one routine of MemoryIR: its label, the one instruction that reads or writes, and its return; and its
'declaration for the IR.
Private Function MemoryRoutine(ByVal Name As String, ByVal Instruction As String) As String
  MemoryRoutine = "module asm ""ube.memory." & Name & ":""" & vbLf & "module asm ""\09" & Instruction & """" & vbLf & _
    "module asm ""\09retq""" & vbLf & "declare i64 @ube.memory." & Name & "(i64, i64, ptr)" & vbLf
End Function

'Returns the IR of the routines that procedures in DLLs (Declare) use (modEmit): load a DLL by its UTF-16
'name, find a procedure in it by its ASCII name or number, and read the system's last error.
Private Function LibraryIR() As String
  Dim Text As String

  Text = vbLf
  Text = Text & "define internal ptr @ube.library.load(ptr %name) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %library = call ptr @LoadLibraryW(ptr %name)" & vbLf & "  ret ptr %library" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal ptr @ube.library.find(ptr %library, ptr %name) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %address = call ptr @GetProcAddress(ptr %library, ptr %name)" & vbLf & "  ret ptr %address" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal i32 @ube.library.lasterror() nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %number = call i32 @GetLastError()" & vbLf & "  ret i32 %number" & vbLf & "}" & vbLf & vbLf
  'A SAFEARRAY a DLL put in a record after UBE took a copy of it (modEmit: @ube.array.taken) goes back to
  'oleaut32's SafeArrayDestroy, found as a Declare's procedure is (nothing when oleaut32 has none).
  Text = Text & "@ube.library.oleaut32 = private unnamed_addr constant [13 x i16] [i16 111, i16 108, i16 101, i16 97, i16 117, i16 116, i16 51, i16 50, i16 46, i16 100, i16 108, i16 108, i16 0]" & vbLf
  Text = Text & "@ube.library.destroyname = private unnamed_addr constant [17 x i8] c""SafeArrayDestroy\00""" & vbLf
  Text = Text & "define internal void @ube.library.destroyarray(ptr %array) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %library = call ptr @LoadLibraryW(ptr @ube.library.oleaut32)" & vbLf
  Text = Text & "  %loaded = icmp ne ptr %library, null" & vbLf & "  br i1 %loaded, label %find, label %done" & vbLf & "find:" & vbLf
  Text = Text & "  %destroy = call ptr @GetProcAddress(ptr %library, ptr @ube.library.destroyname)" & vbLf
  Text = Text & "  %found = icmp ne ptr %destroy, null" & vbLf & "  br i1 %found, label %call, label %done" & vbLf & "call:" & vbLf
  Text = Text & "  %result = call i32 %destroy(ptr %array)" & vbLf & "  br label %done" & vbLf & "done:" & vbLf & "  ret void" & vbLf & "}" & vbLf
  LibraryIR = Text
End Function

'Returns the IR of the routines for arrays' memory (modEmit): take memory from the process heap, all 0 (null
'when there is none), resize it (new bytes 0), give it back, and end the program. The process heap is about 100 times faster than
'VirtualAlloc for small blocks (31 ns against 3.2 microseconds, measured 2026-12-10), which every ReDim paid, and
'it takes no 64 KB of address space per block; a large block is still given as fresh pages, not written (1 GB
'all 0 as fast as VirtualAlloc). A program that has no dynamic or large array does not call them, so LLVM
'leaves them and their imports out.
Private Function HeapIR() As String
  Dim Text As String

  Text = vbLf
  'HEAP_ZERO_MEMORY (8).
  Text = Text & "define internal ptr @ube.heap.allocate(i64 %bytes) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %heap = call ptr @GetProcessHeap()" & vbLf
  Text = Text & "  %memory = call ptr @HeapAlloc(ptr %heap, i32 8, i64 %bytes)" & vbLf & "  ret ptr %memory" & vbLf & "}" & vbLf & vbLf
  'HeapReAlloc with HEAP_ZERO_MEMORY gives the added bytes 0 and leaves the block as it was when it fails.
  Text = Text & "define internal ptr @ube.heap.reallocate(ptr %memory, i64 %bytes) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %heap = call ptr @GetProcessHeap()" & vbLf
  Text = Text & "  %moved = call ptr @HeapReAlloc(ptr %heap, i32 8, ptr %memory, i64 %bytes)" & vbLf & "  ret ptr %moved" & vbLf & "}" & vbLf & vbLf
  'HeapSize gives the size the block was last given (all of it 0 past what was written), or -1 on failure:
  'then 0, so the caller resizes it.
  Text = Text & "define internal i64 @ube.heap.size(ptr %memory) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %heap = call ptr @GetProcessHeap()" & vbLf
  Text = Text & "  %size = call i64 @HeapSize(ptr %heap, i32 0, ptr %memory)" & vbLf
  Text = Text & "  %failed = icmp eq i64 %size, -1" & vbLf
  Text = Text & "  %room = select i1 %failed, i64 0, i64 %size" & vbLf & "  ret i64 %room" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.heap.free(ptr %memory) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %heap = call ptr @GetProcessHeap()" & vbLf
  Text = Text & "  %freed = call i32 @HeapFree(ptr %heap, i32 0, ptr %memory)" & vbLf & "  ret void" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.exit(i32 %code) noreturn nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  call void @ExitProcess(i32 %code)" & vbLf & "  unreachable" & vbLf & "}" & vbLf
  HeapIR = Text
End Function


'Makes the program OutputPath in TempFolder with LLVM's tools in ToolFolder (modBuild): a console program
'(IsConsole: it uses the console it is started in, or Windows gives it one) or a windowed one (no console until
'it opens one). Returns 0, or an exit code with the reason in Problem.
Public Function WindowsBuild(IRParts() As String, ByVal OutputPath As String, ByVal IsConsole As Boolean, ByVal ToolFolder As String, ByVal TempFolder As String, ByRef Problem As String) As Long
  Dim Subsystem As String

  WindowsBuild = WriteBuildFile(TempFolder, "program.ll", "", IRParts, Problem)
  If (WindowsBuild <> 0) Then Exit Function
  WindowsBuild = WriteBuildFile(TempFolder, "kernel32.def", "LIBRARY kernel32.dll" & vbLf & "EXPORTS" & vbLf & ImportNames(KERNEL32_FLOOR), _
    IRParts, Problem)
  If (WindowsBuild <> 0) Then Exit Function
  'The tools run in TempFolder and are given their files' names alone (RunTool).
  WindowsBuild = RunTool(ToolFolder, "llvm-dlltool", "-m i386:x86-64 -d kernel32.def -l kernel32.lib", TempFolder, Problem)
  If (WindowsBuild <> 0) Then Exit Function
  '-fno-crash-diagnostics: a clang that fails (out of memory) leaves no copy of the IR in the user's temporary folder
  '(measured 2026-12-22: about 1 MB for each failure, never removed).
  WindowsBuild = RunTool(ToolFolder, "clang", "-c -O2 -fno-crash-diagnostics --target=x86_64-pc-windows-msvc -o program.obj program.ll", TempFolder, Problem)
  If (WindowsBuild <> 0) Then Exit Function
  If IsConsole Then Subsystem = "CONSOLE" Else Subsystem = "WINDOWS"
  '/threads:1: lld-link's worker threads (one for each core) got no memory under a small commit limit, and it failed
  '(exit 3, 0xC00000FD, 0xC0000005 or a hang) up to 140 MB; on one thread it links from 14 MB, as fast (0.0.298).
  WindowsBuild = RunTool(ToolFolder, "lld-link", "/NOLOGO /threads:1 /ENTRY:ube_start /SUBSYSTEM:" & Subsystem & " /NODEFAULTLIB /STACK:" & CStr(STACK_SIZE) & "," & CStr(STACK_COMMIT) & " /OUT:program.exe program.obj kernel32.lib", _
    TempFolder, Problem)
  If (WindowsBuild <> 0) Then Exit Function
  WindowsBuild = PlaceProgram(ToolFolder, "lld-link", TempFolder, "program.exe", OutputPath, Problem)
End Function

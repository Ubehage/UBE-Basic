Attribute VB_Name = "modTargetLinux"
'The Linux target (modBuild): the start-up code of a program for 64-bit Linux (x86-64), then LLVM (clang, ld.lld)
'turns its IR into a program linked to the system's C library, libc.so.6 (LANGUAGE.md, "Linux"). It is linked
'against a stand-in made here that only names the functions it uses, so any system with LLVM can make it; the
'system's own library is loaded when it runs.
Option Explicit

'The main thread's stack, as on Windows (modTargetWindows): its size, which the start asks the system for, and
'the part kept free below the lowest address a call may start from.
Private Const STACK_SIZE As Long = 67108864     '64 MB
Private Const STACK_SPARE As Long = 1048576     '1 MB
'The functions of the C library the start-up code and the routines here call.
Private Const LIBC_FUNCTIONS As String = "__libc_start_main exit getrlimit setrlimit calloc realloc free memset memcpy memmove memcmp bcmp dlopen dlsym __errno_location sigaction signal newlocale pthread_key_create pthread_key_delete pthread_getspecific pthread_setspecific pthread_self pthread_getattr_np pthread_attr_getstack pthread_attr_destroy sched_yield usleep"

'Returns the IR of the program's start: _start hands the program to the C library's __libc_start_main, which
'calls @ube_main once the library is ready and ends the process with what it returns. @ube_main asks for a
'64 MB stack (Linux lets the main stack grow up to its limit, 8 MB unless set), makes the main thread's context
'(zeroed, with the stack limit that calls check) and calls Main with it, as on Windows. Before Main it makes the
'user's locale once and keeps it, never freed (the library's PlatformLocale makes its own when it needs it): while
'one locale holds them, glibc keeps the locale's data loaded, so making it later needs only a little memory, and a
'failure for lack of memory can be tried again. Loaded with the memory nearly full, glibc may answer that the
'locale is missing (ENOENT), and the program would use the "C" locale for the rest of the run (measured
'2026-12-17). Freed again at the start, the data of a locale loaded from files (LOCPATH, not the system's
'locale-archive) went with it, and the library loaded it anew later, with the memory full (measured 2026-12-17). The routines
'for procedures in libraries (Declare), for arrays' memory and, when the program uses Peek or Poke, theirs follow.
Public Function LinuxStartupIR(ByVal MainIsFunction As Boolean, ByVal UsesMemory As Boolean, ByVal ContextSize As Long) As String
  Dim Text As String

  'The System V start: no return address, argc then argv on the stack; rdx is the loader's exit routine.
  Text = AsmLine(".text") & AsmLine(".globl _start") & AsmLine("_start:") & AsmCode("xorl %ebp, %ebp") & AsmCode("movq %rdx, %r9") & _
    AsmCode("popq %rsi") & AsmCode("movq %rsp, %rdx") & AsmCode("andq $-16, %rsp") & AsmCode("pushq %rax") & AsmCode("pushq %rsp") & _
    AsmCode("xorl %r8d, %r8d") & AsmCode("xorl %ecx, %ecx") & AsmCode("leaq ube_main(%rip), %rdi") & _
    AsmCode("callq *__libc_start_main@GOTPCREL(%rip)") & AsmCode("hlt") & vbLf
  Text = Text & "declare void @exit(i32) noreturn nounwind" & vbLf
  Text = Text & "declare i32 @getrlimit(i32, ptr) nounwind" & vbLf
  Text = Text & "declare i32 @setrlimit(i32, ptr) nounwind" & vbLf
  Text = Text & "declare ptr @newlocale(i32, ptr, ptr) nounwind" & vbLf
  Text = Text & "@ube.locale.name = private unnamed_addr constant [1 x i8] zeroinitializer" & vbLf
  'The stack limit the program was started with when its start raised it (0 when it raised nothing), under a name the
  'program exports (LinuxBuild), so that the compiler's host, itself a UBE program, gives the programs it starts that
  'limit and not the raised one (0.0.298; GiveUserStackLimit in host\linux\modHost64.bas).
  Text = Text & "@ube_user_stack_limit = global i64 0" & vbLf
  Text = Text & "@ube.main.ctx = internal global ptr null" & vbLf & vbLf
  Text = Text & "define i32 @ube_main(i32 %argc, ptr %argv, ptr %envp) nounwind {" & vbLf & "entry:" & vbLf
  If UsesMemory Then Text = Text & "  call void @ube.memory.install()" & vbLf
  'RLIMIT_STACK (3): {current, largest}; raised to 64 MB when it is less and the largest allows (else as much as
  'it allows). The limit the checks use is what the system gives, at most 64 MB; 8 MB when it cannot be read.
  Text = Text & "  %limits = alloca [2 x i64], align 8" & vbLf
  Text = Text & "  %largestp = getelementptr i8, ptr %limits, i64 8" & vbLf
  Text = Text & "  %got = call i32 @getrlimit(i32 3, ptr %limits)" & vbLf
  Text = Text & "  %gotten = icmp eq i32 %got, 0" & vbLf
  Text = Text & "  %current = load i64, ptr %limits" & vbLf
  Text = Text & "  %largest = load i64, ptr %largestp" & vbLf
  Text = Text & "  %small = icmp ult i64 %current, " & CStr(STACK_SIZE) & vbLf
  Text = Text & "  %raise = and i1 %gotten, %small" & vbLf
  Text = Text & "  br i1 %raise, label %raising, label %sized" & vbLf
  Text = Text & "raising:" & vbLf
  Text = Text & "  %capped = icmp ult i64 %largest, " & CStr(STACK_SIZE) & vbLf
  Text = Text & "  %wanted = select i1 %capped, i64 %largest, i64 " & CStr(STACK_SIZE) & vbLf
  Text = Text & "  store i64 %wanted, ptr %limits" & vbLf
  Text = Text & "  %set = call i32 @setrlimit(i32 3, ptr %limits)" & vbLf
  Text = Text & "  %raised = icmp eq i32 %set, 0" & vbLf
  Text = Text & "  %kept = select i1 %raised, i64 %current, i64 0" & vbLf
  Text = Text & "  store i64 %kept, ptr @ube_user_stack_limit" & vbLf
  Text = Text & "  %given = select i1 %raised, i64 %wanted, i64 %current" & vbLf
  Text = Text & "  br label %sized" & vbLf
  Text = Text & "sized:" & vbLf
  Text = Text & "  %found = phi i64 [ %current, %entry ], [ %given, %raising ]" & vbLf
  Text = Text & "  %known = select i1 %gotten, i64 %found, i64 8388608" & vbLf
  Text = Text & "  %large = icmp ugt i64 %known, " & CStr(STACK_SIZE) & vbLf
  Text = Text & "  %size = select i1 %large, i64 " & CStr(STACK_SIZE) & ", i64 %known" & vbLf
  Text = Text & "  %usable = sub i64 %size, " & CStr(STACK_SPARE) & vbLf
  Text = Text & "  %ctx = alloca [" & CStr(ContextSize) & " x i8], align 16" & vbLf
  'Zeroed by memset: a store of a whole [n x i8] made clang take 4 s on any program once PerThread arrays made the
  'context 31 KB (LLVM split it into a store per byte).
  Text = Text & "  call void @llvm.memset.p0.i64(ptr align 16 %ctx, i8 0, i64 " & CStr(ContextSize) & ", i1 false)" & vbLf
  Text = Text & "  %stack.top = ptrtoint ptr %ctx to i64" & vbLf
  Text = Text & "  %stack.limit = sub i64 %stack.top, %usable" & vbLf
  Text = Text & "  %stack.limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT) & vbLf
  Text = Text & "  store i64 %stack.limit, ptr %stack.limitp" & vbLf
  'The main thread's context, for the entries the system calls (modEmit EmitCallbackEntries, T42).
  Text = Text & "  store ptr %ctx, ptr @ube.main.ctx" & vbLf
  'Main's frame must fit above the limit too; else the program ends at once with exit code 28 (out of stack
  'space), as on Windows.
  Text = Text & "  %main.frame = load i64, ptr @ube.main.frame" & vbLf
  Text = Text & "  %main.need = add i64 %stack.limit, %main.frame" & vbLf
  Text = Text & "  %main.deep = icmp ult i64 %stack.top, %main.need" & vbLf
  Text = Text & "  br i1 %main.deep, label %deep, label %run" & vbLf
  Text = Text & "deep:" & vbLf
  Text = Text & "  call void @exit(i32 28)" & vbLf
  Text = Text & "  unreachable" & vbLf
  Text = Text & "run:" & vbLf
  'The locale of LC_NUMERIC, LC_TIME and LC_MONETARY (masks 2, 4 and 16), as PlatformLocale makes it.
  Text = Text & "  %locale = call ptr @newlocale(i32 22, ptr @ube.locale.name, ptr null)" & vbLf
  'Kept, never freed: its data stays loaded for the whole run (see above).
  If MainIsFunction Then
    Text = Text & "  %code = call i32 " & IR_MAIN_NAME & "(ptr %ctx)" & vbLf
    Text = Text & "  call void @ube.program.end(ptr %ctx)" & vbLf
    Text = Text & "  ret i32 %code" & vbLf & "}" & vbLf
  Else
    Text = Text & "  call void " & IR_MAIN_NAME & "(ptr %ctx)" & vbLf
    Text = Text & "  call void @ube.program.end(ptr %ctx)" & vbLf
    Text = Text & "  ret i32 0" & vbLf & "}" & vbLf
  End If
  Text = Text & LinuxLibraryIR() & LinuxHeapIR() & LinuxThreadIR(ContextSize)
  If UsesMemory Then Text = Text & LinuxMemoryIR()
  LinuxStartupIR = Text
End Function

'Returns the IR that finds the context of the thread a callback runs on (T42 part 2, T43), as on Windows
'(modTargetWindows ThreadIR) but with the C library's thread-specific data: a key made the first time any thread
'needs it (pthread_key_create; two threads at once: one keeps its key, the other deletes its own), its stack
'from pthread_getattr_np (when that fails, the limit is 64 KB below where the callback runs). When the thread
'ends, the C library calls @ube.thread.ended with the context: it is put back under the key while what the
'thread holds goes back (a callback then finds it), then taken away and its memory freed.
Private Function LinuxThreadIR(ByVal ContextSize As Long) As String
  Dim Text As String

  Text = vbLf & "declare i32 @pthread_key_create(ptr, ptr) nounwind" & vbLf
  Text = Text & "declare i32 @pthread_key_delete(i32) nounwind" & vbLf
  Text = Text & "declare ptr @pthread_getspecific(i32) nounwind" & vbLf
  Text = Text & "declare i32 @pthread_setspecific(i32, ptr) nounwind" & vbLf
  Text = Text & "declare i64 @pthread_self() nounwind" & vbLf
  Text = Text & "declare i32 @pthread_getattr_np(i64, ptr) nounwind" & vbLf
  Text = Text & "declare i32 @pthread_attr_getstack(ptr, ptr, ptr) nounwind" & vbLf
  Text = Text & "declare i32 @pthread_attr_destroy(ptr) nounwind" & vbLf
  Text = Text & "declare i32 @sched_yield() nounwind" & vbLf
  Text = Text & "declare i32 @usleep(i32) nounwind" & vbLf
  '-1 until a key is made (a key is an unsigned int).
  Text = Text & "@ube.thread.slot = internal global i64 -1, align 8" & vbLf & vbLf
  Text = Text & "define internal ptr @ube.thread.context() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %keyp = alloca i32, align 4" & vbLf
  'pthread_attr_t is 56 bytes on x86-64.
  Text = Text & "  %attr = alloca [64 x i8], align 16" & vbLf
  Text = Text & "  %addrp = alloca i64, align 8" & vbLf
  Text = Text & "  %sizep = alloca i64, align 8" & vbLf
  Text = Text & MainStackTest(STACK_SPARE)
  Text = Text & "other:" & vbLf
  Text = Text & "  %slot = load atomic i64, ptr @ube.thread.slot acquire, align 8" & vbLf
  Text = Text & "  %noslot = icmp eq i64 %slot, -1" & vbLf
  Text = Text & "  br i1 %noslot, label %makeslot, label %look" & vbLf
  Text = Text & "makeslot:" & vbLf
  Text = Text & "  %made.key = call i32 @pthread_key_create(ptr %keyp, ptr @ube.thread.ended)" & vbLf
  Text = Text & "  %failed = icmp ne i32 %made.key, 0" & vbLf
  Text = Text & "  br i1 %failed, label %none, label %claim" & vbLf
  Text = Text & "claim:" & vbLf
  Text = Text & "  %key = load i32, ptr %keyp" & vbLf
  Text = Text & "  %new = zext i32 %key to i64" & vbLf
  Text = Text & "  %pair = cmpxchg ptr @ube.thread.slot, i64 -1, i64 %new acq_rel acquire" & vbLf
  Text = Text & "  %won = extractvalue { i64, i1 } %pair, 1" & vbLf
  Text = Text & "  %seen = extractvalue { i64, i1 } %pair, 0" & vbLf
  Text = Text & "  br i1 %won, label %look, label %lost" & vbLf
  Text = Text & "lost:" & vbLf
  Text = Text & "  %deleted = call i32 @pthread_key_delete(i32 %key)" & vbLf
  Text = Text & "  br label %look" & vbLf
  Text = Text & "look:" & vbLf
  Text = Text & "  %index.wide = phi i64 [ %slot, %other ], [ %new, %claim ], [ %seen, %lost ]" & vbLf
  Text = Text & "  %index = trunc i64 %index.wide to i32" & vbLf
  Text = Text & "  %ctx = call ptr @pthread_getspecific(i32 %index)" & vbLf
  Text = Text & "  %has = icmp ne ptr %ctx, null" & vbLf
  Text = Text & "  br i1 %has, label %found, label %make" & vbLf
  Text = Text & "found:" & vbLf
  Text = Text & "  ret ptr %ctx" & vbLf
  Text = Text & "make:" & vbLf
  Text = Text & "  %made = call ptr @ube.heap.allocate(i64 " & CStr(ContextSize) & ")" & vbLf
  Text = Text & "  %nomemory = icmp eq ptr %made, null" & vbLf
  Text = Text & "  br i1 %nomemory, label %none, label %stack" & vbLf
  Text = Text & "stack:" & vbLf
  Text = Text & "  %self = call i64 @pthread_self()" & vbLf
  Text = Text & "  %gotattr = call i32 @pthread_getattr_np(i64 %self, ptr %attr)" & vbLf
  Text = Text & "  %noattr = icmp ne i32 %gotattr, 0" & vbLf
  Text = Text & "  br i1 %noattr, label %guess, label %read" & vbLf
  Text = Text & "read:" & vbLf
  Text = Text & "  %gotstack = call i32 @pthread_attr_getstack(ptr %attr, ptr %addrp, ptr %sizep)" & vbLf
  Text = Text & "  %destroyed = call i32 @pthread_attr_destroy(ptr %attr)" & vbLf
  Text = Text & "  %nostack = icmp ne i32 %gotstack, 0" & vbLf
  Text = Text & "  br i1 %nostack, label %guess, label %known" & vbLf
  Text = Text & "guess:" & vbLf
  Text = Text & "  %near = sub i64 %at, 65536" & vbLf
  Text = Text & "  %guesslimitp = getelementptr i8, ptr %made, i64 " & CStr(CONTEXT_STACK_LIMIT) & vbLf
  Text = Text & "  store i64 %near, ptr %guesslimitp" & vbLf
  Text = Text & "  br label %keep" & vbLf
  Text = Text & "known:" & vbLf
  Text = Text & "  %low = load i64, ptr %addrp" & vbLf
  Text = Text & "  %size = load i64, ptr %sizep" & vbLf
  Text = Text & "  %high = add i64 %low, %size" & vbLf
  Text = Text & ThreadLimit("%low", "%high", "%made", STACK_SPARE)
  Text = Text & "  br label %keep" & vbLf
  Text = Text & "keep:" & vbLf
  Text = Text & "  %set = call i32 @pthread_setspecific(i32 %index, ptr %made)" & vbLf
  Text = Text & "  %unset = icmp ne i32 %set, 0" & vbLf
  Text = Text & "  br i1 %unset, label %drop, label %done" & vbLf
  Text = Text & "drop:" & vbLf
  Text = Text & "  call void @ube.heap.free(ptr %made)" & vbLf
  Text = Text & "  br label %none" & vbLf
  Text = Text & "done:" & vbLf
  Text = Text & "  ret ptr %made" & vbLf
  Text = Text & "none:" & vbLf
  Text = Text & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.thread.ended(ptr %ctx) {" & vbLf & "entry:" & vbLf
  Text = Text & "  %none = icmp eq ptr %ctx, null" & vbLf
  Text = Text & "  br i1 %none, label %done, label %end" & vbLf
  Text = Text & "end:" & vbLf
  Text = Text & "  %slot = load atomic i64, ptr @ube.thread.slot acquire, align 8" & vbLf
  Text = Text & "  %index = trunc i64 %slot to i32" & vbLf
  Text = Text & "  %back = call i32 @pthread_setspecific(i32 %index, ptr %ctx)" & vbLf
  Text = Text & "  call void @ube.thread.end(ptr %ctx)" & vbLf
  Text = Text & "  %away = call i32 @pthread_setspecific(i32 %index, ptr null)" & vbLf
  Text = Text & "  call void @ube.heap.free(ptr %ctx)" & vbLf
  Text = Text & "  br label %done" & vbLf
  Text = Text & "done:" & vbLf
  Text = Text & "  ret void" & vbLf & "}" & vbLf
  'Lets another thread run (@ube.lock.wait, @ube.thread.enter).
  Text = Text & vbLf & "define internal void @ube.thread.yield() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %yielded = call i32 @sched_yield()" & vbLf & "  ret void" & vbLf & "}" & vbLf
  Text = Text & vbLf & "define internal void @ube.thread.sleep() noinline nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %slept = call i32 @usleep(i32 1000)" & vbLf & "  ret void" & vbLf & "}" & vbLf
  LinuxThreadIR = Text
End Function

'Returns the IR of Peek's and Poke's routines (modEmit), as on Windows but with System V's registers:
'@ube.memory.read<bits>(rdi = address, rsi unused, rdx = ok) returns what is there; @ube.memory.write<bits>(rdi =
'address, rsi = value, rdx = ok) writes there. A fault inside them (SIGSEGV or SIGBUS) is sent to
'ube.memory.fault, which stores 0 at ok and returns 0, by the handler @ube.memory.install sets: it moves the
'interrupted instruction's address (ucontext_t's uc_mcontext.gregs[REG_RIP], at 168) there. Any other fault gets
'the system's own handling back and happens again, ending the program as it would have.
Private Function LinuxMemoryIR() As String
  Dim Text As String

  Text = vbLf & AsmCode(".text") & AsmCode(".p2align 4") & AsmLine("ube.memory.begin:")
  Text = Text & LinuxMemoryRoutine("read8", "movzbl (%rdi), %eax")
  Text = Text & LinuxMemoryRoutine("read16", "movzwl (%rdi), %eax")
  Text = Text & LinuxMemoryRoutine("read32", "movl (%rdi), %eax")
  Text = Text & LinuxMemoryRoutine("read64", "movq (%rdi), %rax")
  Text = Text & LinuxMemoryRoutine("write8", "movb %sil, (%rdi)")
  Text = Text & LinuxMemoryRoutine("write16", "movw %si, (%rdi)")
  Text = Text & LinuxMemoryRoutine("write32", "movl %esi, (%rdi)")
  Text = Text & LinuxMemoryRoutine("write64", "movq %rsi, (%rdi)")
  Text = Text & AsmLine("ube.memory.fault:") & AsmCode("movb $0, (%rdx)") & AsmCode("xorl %eax, %eax") & AsmCode("retq") & AsmLine("ube.memory.end:") & vbLf
  Text = Text & "declare void @ube.memory.begin()" & vbLf
  Text = Text & "declare void @ube.memory.end()" & vbLf
  Text = Text & "declare void @ube.memory.fault()" & vbLf
  Text = Text & "declare i32 @sigaction(i32, ptr, ptr) nounwind" & vbLf
  Text = Text & "declare ptr @signal(i32, ptr) nounwind" & vbLf & vbLf
  'struct sigaction (glibc, x86-64): the handler at 0, the mask (128 bytes) at 8, the flags at 136
  '(SA_SIGINFO = 4), the restorer at 144 (the C library sets its own); 152 bytes.
  Text = Text & "define internal void @ube.memory.install() nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %action = alloca [152 x i8], align 8" & vbLf
  Text = Text & "  store [152 x i8] zeroinitializer, ptr %action" & vbLf
  Text = Text & "  store ptr @ube.memory.handler, ptr %action" & vbLf
  Text = Text & "  %flagsp = getelementptr i8, ptr %action, i64 136" & vbLf
  Text = Text & "  store i32 4, ptr %flagsp" & vbLf
  Text = Text & "  %segv = call i32 @sigaction(i32 11, ptr %action, ptr null)" & vbLf
  Text = Text & "  %bus = call i32 @sigaction(i32 7, ptr %action, ptr null)" & vbLf
  Text = Text & "  ret void" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.memory.handler(i32 %signal, ptr %info, ptr %context) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %ripp = getelementptr i8, ptr %context, i64 168" & vbLf
  Text = Text & "  %rip = load i64, ptr %ripp" & vbLf
  Text = Text & "  %begin = ptrtoint ptr @ube.memory.begin to i64" & vbLf
  Text = Text & "  %end = ptrtoint ptr @ube.memory.end to i64" & vbLf
  Text = Text & "  %low = icmp uge i64 %rip, %begin" & vbLf
  Text = Text & "  %high = icmp ult i64 %rip, %end" & vbLf
  Text = Text & "  %inside = and i1 %low, %high" & vbLf
  Text = Text & "  br i1 %inside, label %catch, label %pass" & vbLf
  Text = Text & "catch:" & vbLf
  Text = Text & "  %fault = ptrtoint ptr @ube.memory.fault to i64" & vbLf
  Text = Text & "  store i64 %fault, ptr %ripp" & vbLf
  Text = Text & "  ret void" & vbLf
  Text = Text & "pass:" & vbLf
  Text = Text & "  %old = call ptr @signal(i32 %signal, ptr null)" & vbLf
  Text = Text & "  ret void" & vbLf & "}" & vbLf
  LinuxMemoryIR = Text
End Function

'Returns one routine of LinuxMemoryIR: its label, the one instruction that reads or writes, and its return; and
'its declaration for the IR.
Private Function LinuxMemoryRoutine(ByVal Name As String, ByVal Instruction As String) As String
  LinuxMemoryRoutine = AsmLine("ube.memory." & Name & ":") & AsmCode(Instruction) & AsmCode("retq") & "declare i64 @ube.memory." & Name & "(i64, i64, ptr)" & vbLf
End Function

'Returns the IR of the routines procedures in libraries (Declare) use (modEmit): load a library by its name (the
'UTF-16 name the program gives, made UTF-8 for dlopen; RTLD_NOW = 2), find a procedure in it by its ASCII name
'(a number, which only Windows has, finds none: error 453), and read the system's last error (errno).
Private Function LinuxLibraryIR() As String
  Dim Text As String

  Text = vbLf & "declare ptr @dlopen(ptr, i32) nounwind" & vbLf
  Text = Text & "declare ptr @dlsym(ptr, ptr) nounwind" & vbLf
  Text = Text & "declare ptr @__errno_location() nounwind" & vbLf & vbLf
  'The name in UTF-8 in a buffer of 4096 bytes (a name that does not fit finds no library): a unit below &H80 is
  'one byte, below &H800 two, a surrogate pair four, any other three.
  Text = Text & "define internal ptr @ube.library.load(ptr %name) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %buffer = alloca [4096 x i8], align 1" & vbLf
  Text = Text & "  br label %next" & vbLf
  Text = Text & "next:" & vbLf
  Text = Text & "  %in = phi i64 [ 0, %entry ], [ %in.1, %one ], [ %in.1, %two ], [ %in.1, %three ], [ %in.2, %four ]" & vbLf
  Text = Text & "  %out = phi i64 [ 0, %entry ], [ %out.1, %one ], [ %out.2, %two ], [ %out.3, %three ], [ %out.4, %four ]" & vbLf
  Text = Text & "  %unitp = getelementptr i16, ptr %name, i64 %in" & vbLf
  Text = Text & "  %unit16 = load i16, ptr %unitp" & vbLf
  Text = Text & "  %unit = zext i16 %unit16 to i32" & vbLf
  Text = Text & "  %in.1 = add i64 %in, 1" & vbLf
  Text = Text & "  %at = getelementptr i8, ptr %buffer, i64 %out" & vbLf
  Text = Text & "  %ended = icmp eq i32 %unit, 0" & vbLf
  Text = Text & "  br i1 %ended, label %open, label %room" & vbLf
  Text = Text & "room:" & vbLf
  Text = Text & "  %full = icmp ugt i64 %out, 4090" & vbLf
  Text = Text & "  br i1 %full, label %none, label %sort" & vbLf
  Text = Text & "sort:" & vbLf
  Text = Text & "  %ascii = icmp ult i32 %unit, 128" & vbLf
  Text = Text & "  br i1 %ascii, label %one, label %sort.2" & vbLf
  Text = Text & "one:" & vbLf
  Text = Text & "  %byte = trunc i32 %unit to i8" & vbLf
  Text = Text & "  store i8 %byte, ptr %at" & vbLf
  Text = Text & "  %out.1 = add i64 %out, 1" & vbLf
  Text = Text & "  br label %next" & vbLf
  Text = Text & "sort.2:" & vbLf
  Text = Text & "  %small = icmp ult i32 %unit, 2048" & vbLf
  Text = Text & "  br i1 %small, label %two, label %sort.3" & vbLf
  Text = Text & "two:" & vbLf
  Text = Text & LeadByte("two.a", "%unit", 6, 192, "%at", 0)
  Text = Text & FollowByte("two.b", "%unit", 0, "%at", 1)
  Text = Text & "  %out.2 = add i64 %out, 2" & vbLf
  Text = Text & "  br label %next" & vbLf
  Text = Text & "sort.3:" & vbLf
  Text = Text & "  %high = and i32 %unit, 64512" & vbLf
  Text = Text & "  %leading = icmp eq i32 %high, 55296" & vbLf
  Text = Text & "  br i1 %leading, label %pair, label %three" & vbLf
  Text = Text & "pair:" & vbLf
  Text = Text & "  %lowp = getelementptr i16, ptr %name, i64 %in.1" & vbLf
  Text = Text & "  %low16 = load i16, ptr %lowp" & vbLf
  Text = Text & "  %low = zext i16 %low16 to i32" & vbLf
  Text = Text & "  %lowhigh = and i32 %low, 64512" & vbLf
  Text = Text & "  %trailing = icmp eq i32 %lowhigh, 56320" & vbLf
  Text = Text & "  br i1 %trailing, label %four, label %three" & vbLf
  Text = Text & "three:" & vbLf
  Text = Text & LeadByte("three.a", "%unit", 12, 224, "%at", 0)
  Text = Text & FollowByte("three.b", "%unit", 6, "%at", 1)
  Text = Text & FollowByte("three.c", "%unit", 0, "%at", 2)
  Text = Text & "  %out.3 = add i64 %out, 3" & vbLf
  Text = Text & "  br label %next" & vbLf
  Text = Text & "four:" & vbLf
  Text = Text & "  %top = sub i32 %unit, 55296" & vbLf
  Text = Text & "  %topbits = shl i32 %top, 10" & vbLf
  Text = Text & "  %bottom = sub i32 %low, 56320" & vbLf
  Text = Text & "  %bits = or i32 %topbits, %bottom" & vbLf
  Text = Text & "  %point = add i32 %bits, 65536" & vbLf
  Text = Text & LeadByte("four.a", "%point", 18, 240, "%at", 0)
  Text = Text & FollowByte("four.b", "%point", 12, "%at", 1)
  Text = Text & FollowByte("four.c", "%point", 6, "%at", 2)
  Text = Text & FollowByte("four.d", "%point", 0, "%at", 3)
  Text = Text & "  %in.2 = add i64 %in, 2" & vbLf
  Text = Text & "  %out.4 = add i64 %out, 4" & vbLf
  Text = Text & "  br label %next" & vbLf
  Text = Text & "open:" & vbLf
  Text = Text & "  store i8 0, ptr %at" & vbLf
  Text = Text & "  %library = call ptr @dlopen(ptr %buffer, i32 2)" & vbLf
  Text = Text & "  ret ptr %library" & vbLf
  Text = Text & "none:" & vbLf
  Text = Text & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal ptr @ube.library.find(ptr %library, ptr %name) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %number = ptrtoint ptr %name to i64" & vbLf
  Text = Text & "  %ordinal = icmp ult i64 %number, 65536" & vbLf
  Text = Text & "  br i1 %ordinal, label %none, label %find" & vbLf
  Text = Text & "find:" & vbLf
  Text = Text & "  %address = call ptr @dlsym(ptr %library, ptr %name)" & vbLf & "  ret ptr %address" & vbLf
  Text = Text & "none:" & vbLf & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal i32 @ube.library.lasterror() nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %errno = call ptr @__errno_location()" & vbLf
  Text = Text & "  %number = load i32, ptr %errno" & vbLf & "  ret i32 %number" & vbLf & "}" & vbLf & vbLf
  'A SAFEARRAY a library put in a record after UBE took a copy of it (modEmit: @ube.array.taken): Linux has no
  'oleaut32 to give it back to, so it is left as it is.
  Text = Text & "define internal void @ube.library.destroyarray(ptr %array) nounwind {" & vbLf & "entry:" & vbLf & "  ret void" & vbLf & "}" & vbLf
  LinuxLibraryIR = Text
End Function

'Returns the IR that stores the first byte of a character in UTF-8 (Value shifted right by Shift, with the
'lead bits Mark) at Place + Offset; Name names its values.
Private Function LeadByte(ByVal Name As String, ByVal Value As String, ByVal Shift As Long, ByVal Mark As Long, ByVal Place As String, ByVal Offset As Long) As String
  LeadByte = "  %" & Name & ".s = lshr i32 " & Value & ", " & CStr(Shift) & vbLf & _
    "  %" & Name & ".m = or i32 %" & Name & ".s, " & CStr(Mark) & vbLf & _
    "  %" & Name & ".b = trunc i32 %" & Name & ".m to i8" & vbLf & _
    "  %" & Name & ".p = getelementptr i8, ptr " & Place & ", i64 " & CStr(Offset) & vbLf & _
    "  store i8 %" & Name & ".b, ptr %" & Name & ".p" & vbLf
End Function

'Returns the IR that stores a following byte of a character in UTF-8 (six bits of Value, shifted right by
'Shift, with the bits 10) at Place + Offset; Name names its values.
Private Function FollowByte(ByVal Name As String, ByVal Value As String, ByVal Shift As Long, ByVal Place As String, ByVal Offset As Long) As String
  FollowByte = "  %" & Name & ".s = lshr i32 " & Value & ", " & CStr(Shift) & vbLf & _
    "  %" & Name & ".k = and i32 %" & Name & ".s, 63" & vbLf & _
    "  %" & Name & ".m = or i32 %" & Name & ".k, 128" & vbLf & _
    "  %" & Name & ".b = trunc i32 %" & Name & ".m to i8" & vbLf & _
    "  %" & Name & ".p = getelementptr i8, ptr " & Place & ", i64 " & CStr(Offset) & vbLf & _
    "  store i8 %" & Name & ".b, ptr %" & Name & ".p" & vbLf
End Function

'Returns the IR of the routines for arrays' memory (modEmit), from the C library's calloc, realloc and free. Each
'block starts with 16 bytes that hold the size it was last given (@ube.heap.size gives it, as Windows' HeapSize
'does); the program gets the address after them. New bytes are 0, also those a block grows by. Then @ube.exit,
'which ends the program. The C library's calls are nobuiltin: LLVM knows calloc and free by name and would leave
'out a block nothing reads, so a program that runs out of memory on Windows would not on Linux (found with
'array-heap-out-of-memory-main, 2026-12-16).
Private Function LinuxHeapIR() As String
  Dim Text As String

  Text = vbLf & "declare ptr @calloc(i64, i64) nounwind" & vbLf
  Text = Text & "declare ptr @realloc(ptr, i64) nounwind" & vbLf
  Text = Text & "declare void @free(ptr) nounwind" & vbLf
  'A size that cannot have 16 bytes added (beyond 2^62) gets no memory.
  Text = Text & "define internal ptr @ube.heap.allocate(i64 %bytes) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %huge = icmp ugt i64 %bytes, 4611686018427387904" & vbLf
  Text = Text & "  br i1 %huge, label %none, label %take" & vbLf
  Text = Text & "take:" & vbLf
  Text = Text & "  %total = add i64 %bytes, 16" & vbLf
  Text = Text & "  %block = call ptr @calloc(i64 1, i64 %total) nobuiltin" & vbLf
  Text = Text & "  %failed = icmp eq ptr %block, null" & vbLf
  Text = Text & "  br i1 %failed, label %none, label %given" & vbLf
  Text = Text & "given:" & vbLf
  Text = Text & "  store i64 %bytes, ptr %block" & vbLf
  Text = Text & "  %memory = getelementptr i8, ptr %block, i64 16" & vbLf
  Text = Text & "  ret ptr %memory" & vbLf
  Text = Text & "none:" & vbLf & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  'Resizing leaves the block as it was when it fails (realloc does).
  Text = Text & "define internal ptr @ube.heap.reallocate(ptr %memory, i64 %bytes) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %empty = icmp eq ptr %memory, null" & vbLf
  Text = Text & "  br i1 %empty, label %new, label %check" & vbLf
  Text = Text & "new:" & vbLf
  Text = Text & "  %fresh = call ptr @ube.heap.allocate(i64 %bytes)" & vbLf
  Text = Text & "  ret ptr %fresh" & vbLf
  Text = Text & "check:" & vbLf
  Text = Text & "  %huge = icmp ugt i64 %bytes, 4611686018427387904" & vbLf
  Text = Text & "  br i1 %huge, label %none, label %resize" & vbLf
  Text = Text & "resize:" & vbLf
  Text = Text & "  %block = getelementptr i8, ptr %memory, i64 -16" & vbLf
  Text = Text & "  %old = load i64, ptr %block" & vbLf
  Text = Text & "  %total = add i64 %bytes, 16" & vbLf
  Text = Text & "  %moved = call ptr @realloc(ptr %block, i64 %total) nobuiltin" & vbLf
  Text = Text & "  %failed = icmp eq ptr %moved, null" & vbLf
  Text = Text & "  br i1 %failed, label %none, label %done" & vbLf
  Text = Text & "done:" & vbLf
  Text = Text & "  store i64 %bytes, ptr %moved" & vbLf
  Text = Text & "  %grown = icmp ugt i64 %bytes, %old" & vbLf
  Text = Text & "  br i1 %grown, label %clear, label %given" & vbLf
  Text = Text & "clear:" & vbLf
  Text = Text & "  %start = add i64 %old, 16" & vbLf
  Text = Text & "  %added = getelementptr i8, ptr %moved, i64 %start" & vbLf
  Text = Text & "  %count = sub i64 %bytes, %old" & vbLf
  Text = Text & "  call void @llvm.memset.p0.i64(ptr %added, i8 0, i64 %count, i1 false)" & vbLf
  Text = Text & "  br label %given" & vbLf
  Text = Text & "given:" & vbLf
  Text = Text & "  %result = getelementptr i8, ptr %moved, i64 16" & vbLf
  Text = Text & "  ret ptr %result" & vbLf
  Text = Text & "none:" & vbLf & "  ret ptr null" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal i64 @ube.heap.size(ptr %memory) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %empty = icmp eq ptr %memory, null" & vbLf
  Text = Text & "  br i1 %empty, label %none, label %read" & vbLf
  Text = Text & "read:" & vbLf
  Text = Text & "  %block = getelementptr i8, ptr %memory, i64 -16" & vbLf
  Text = Text & "  %size = load i64, ptr %block" & vbLf & "  ret i64 %size" & vbLf
  Text = Text & "none:" & vbLf & "  ret i64 0" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.heap.free(ptr %memory) nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  %empty = icmp eq ptr %memory, null" & vbLf
  Text = Text & "  br i1 %empty, label %done, label %give" & vbLf
  Text = Text & "give:" & vbLf
  Text = Text & "  %block = getelementptr i8, ptr %memory, i64 -16" & vbLf
  Text = Text & "  call void @free(ptr %block) nobuiltin" & vbLf
  Text = Text & "  br label %done" & vbLf
  Text = Text & "done:" & vbLf & "  ret void" & vbLf & "}" & vbLf & vbLf
  Text = Text & "define internal void @ube.exit(i32 %code) noreturn nounwind {" & vbLf & "entry:" & vbLf
  Text = Text & "  call void @exit(i32 %code)" & vbLf & "  unreachable" & vbLf & "}" & vbLf
  LinuxHeapIR = Text
End Function

'Returns the assembly of the stand-in for libc.so.6 the program is linked against: each function of
'LIBC_FUNCTIONS, named only (the system's library is the one loaded when the program runs).
Private Function LibcStandIn() As String
  Dim Text As String
  Dim Names As String
  Dim Name As String
  Dim Start As Long
  Dim Gap As Long

  Text = ".text" & vbLf
  Names = LIBC_FUNCTIONS & " "
  Start = 1
  Do
    Gap = InStr(Start, Names, " ")
    If (Gap = 0) Then Exit Do
    Name = Mid$(Names, Start, (Gap - Start))
    If (Len(Name) > 0) Then Text = Text & ".globl " & Name & vbLf & ".type " & Name & ", @function" & vbLf & Name & ":" & vbLf
    Start = (Gap + 1)
  Loop
  LibcStandIn = Text & "  ret" & vbLf
End Function

'Makes the program OutputPath in TempFolder with LLVM's tools in ToolFolder (modBuild): the program's object,
'the stand-in libc.so.6 (LibcStandIn), and the link with Linux's loader as the program's interpreter and no symbol
'table (-s: a Windows EXE has none either); one name is exported, ube_user_stack_limit (LinuxStartupIR), which the
'compiler's own host finds with dlsym. Returns 0, or an exit code with the reason in Problem.
Public Function LinuxBuild(IRParts() As String, ByVal OutputPath As String, ByVal ToolFolder As String, ByVal TempFolder As String, ByRef Problem As String) As Long
  LinuxBuild = WriteBuildFile(TempFolder, "program.ll", "", IRParts, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  LinuxBuild = WriteBuildFile(TempFolder, "libc.s", LibcStandIn(), IRParts, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  'The tools run in TempFolder and are given their files' names alone (RunTool).
  LinuxBuild = RunTool(ToolFolder, "clang", "-c -O2 -fno-crash-diagnostics --target=x86_64-pc-linux-gnu -o program.o program.ll", TempFolder, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  LinuxBuild = RunTool(ToolFolder, "clang", "-c -fno-crash-diagnostics --target=x86_64-pc-linux-gnu -o libc.o libc.s", TempFolder, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  '--threads=1: ld.lld starts a thread for each core, and each takes a stack of the size of the stack limit it gets;
  'under ulimit -d or -v those stacks did not fit and ld.lld ended with "std::system_error: Resource temporarily
  'unavailable" (exit 134): at -d 104-256 MB and -v 270-490 MB while it got the compiler's 64 MB (0.0.298; it now gets
  'the user's, GiveUserStackLimit), and still at -d 16-32 MB and -v 200 MB with 8 MB stacks (the compiler's own link,
  '4 cores, measured on Mint), where one thread links, as fast (16 ms either way).
  LinuxBuild = RunTool(ToolFolder, "ld.lld", "--threads=1 -shared -soname libc.so.6 -o libc.so.6 libc.o", TempFolder, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  LinuxBuild = RunTool(ToolFolder, "ld.lld", "--threads=1 -s -e _start --dynamic-linker=/lib64/ld-linux-x86-64.so.2 -z noexecstack --export-dynamic-symbol=ube_user_stack_limit -o program program.o libc.so.6", TempFolder, Problem)
  If (LinuxBuild <> 0) Then Exit Function
  LinuxBuild = PlaceProgram(ToolFolder, "ld.lld", TempFolder, "program", OutputPath, Problem)
End Function

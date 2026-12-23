Attribute VB_Name = "modEmit"
'Writes a checked unit as LLVM IR text. Portable: the start-up code that ties the program to an
'operating system comes from the target (modBuild), and so do the routines a procedure in a DLL
'uses: @ube.library.load(ptr <UTF-16 name>) gives the DLL or null, @ube.library.find(ptr <DLL>, ptr <ASCII
'name or ordinal>) the procedure's address or null, i32 @ube.library.lasterror() the system's last error, and
'@ube.library.destroyarray(ptr <SAFEARRAY>) gives a DLL's array back (oleaut32; nothing where there is none);
'and the routines of Peek and Poke: i64 @ube.memory.read<bits>(i64 address, i64 0, ptr ok) and
'@ube.memory.write<bits>(i64 address, i64 value, ptr ok) for 8, 16, 32 and 64 bits, which store 0 at ok
'instead of failing when there is no memory at the address, or none that may be written; and for large
'arrays ptr @ube.heap.allocate(i64 bytes), which gives memory that is all 0 or null, @ube.heap.free(ptr),
'ptr @ube.heap.reallocate(ptr, i64 bytes), which gives the block that size, where it is or moved, with any new
'bytes 0, or null leaving it as it was, i64 @ube.heap.size(ptr), the size a block was last given (0 when unknown),
'and @ube.exit(i32 code), which ends the program.
'Every procedure gets the thread's context as its hidden first parameter (%ctx). Whole numbers are carried
'as i64 (a Long128 as i128; CarryOf) and worked out with overflow checks. Each statement has its own exit: a run-time error stores its number
'in the context and jumps there, so the statement is abandoned and the next one runs.
Option Explicit

'The IR name of the program's Main procedure.
Public Const IR_MAIN_NAME As String = "@""Main"""

Private Const ERROR_OVERFLOW As Long = 6
Private Const ERROR_DIVISION_BY_ZERO As Long = 11
Private Const ERROR_OUT_OF_STACK As Long = 28

'The IR type of an entry in a class's table of late binding (EmitLateTable).
Private Const LATE_ENTRY_TYPE As String = "{ ptr, i64, i64, ptr, i64, i64, i64, i64 }"
'Noted (DepthCalls) for a Declare of the program's: its DLL may run what AddressOf gave out (StackDepths).
Private Const DLL_CALLS As String = " ? dll "
Private Const ERROR_WITH_NOT_SET As Long = 91         'a name with a dot in a With block that was entered by a jump
Private Const ERROR_RESUME_WITHOUT_ERROR As Long = 20
'A frame of this many bytes or more is never inlined into its callers (EmitProcedure).
Private Const LARGE_FRAME As Long = 4096
'A procedure of more than this many lines of IR is not inlined: inlined, its whole frame and saved registers
'would weigh on the caller's common path (VariantArithmeticAll in VariantArithmetic, 2026-12-14).
Private Const LARGE_BODY As Long = 2000
Private Const ERROR_BAD_ADDRESS As Long = 5          'a Peek or Poke where there is no memory, or none that may be written
Private Const ERROR_SUBSCRIPT As Long = 9            'an index outside an array's bounds, or a dimension it does not have
Private Const ERROR_OUT_OF_MEMORY As Long = 7        'no memory for a procedure's large array
Private Const ERROR_LOCKED As Long = 10              'ReDim or Erase of an array whose element is passed ByRef (VB6: This array is fixed or temporarily locked)
Private Const ERROR_TYPE_MISMATCH As Long = 13       'an array stored into a fixed array passed to an array parameter (VB6); an object of another class from a Variant
Private Const ERROR_NO_SUCH_MEMBER As Long = 438     'a Variant's object copied without Set (VB6: Object doesn't support this property or method)
Private Const ERROR_NOTHING As Long = 91             'a Variant's Nothing copied without Set (VB6: Object variable not set)
Private Const ERROR_NULL As Long = 94                'a Null given to a Declare's ParamArray (VB6: Invalid use of Null)
Private Const ERROR_ARGUMENT_COUNT As Long = 450     'more arguments for a Declare's ParamArray than a call can take
'The most arguments a Declare's ParamArray gives a DLL (EmitDeclareParamArray; C promises at least 127).
Private Const DECLARE_EXTRA_MOST As Long = 128
'A local array of more than this many bytes takes its memory from the system at each call, not from the stack
'(EmitLargeArrays).
Private Const LARGE_ARRAY As Long = 65536

'The bytes of an object before its fields (EmitClassRoutines): its table, its count and its two links.
Public Const OBJECT_HEADER As Long = 32

'The stack a String routine of the library may need for its own calls, beyond its frame: a call of one needs
'this much room above the stack limit (EmitStringCall), and freeing a String may go this far below the limit
'(EmitFree). Far more than the routines and the system's routines behind them need, and a small part of the
'spare kept below the limit (modBuild, 1 MB).
Private Const LIBRARY_STACK As Long = 65536
'A call whose callee is in no cycle of calls with its caller is not checked when the depth it adds (the
'callee's .frame, its room and StackSlack) is at most this many bytes: the caller's own check covers it, so a
'program may fail with error 28 this much earlier than the stack's end (owner, 2026-12-14; StackDepths).
Private Const STACK_COVERED As Long = 1048576
'The bytes LLVM may add to a procedure's allocas (StackSlack): this many, and one for each this many lines of
'its IR. Measured 2026-12-14 (clang -fstack-usage, -O2): LLVM's frames were at most 296 bytes more than UBE
'counted in 12326 procedures of 1674 test programs, 456 in the compiler (with procedures inlined into it), and
'never more in large procedures.
Private Const STACK_SLACK As Long = 1024
Private Const STACK_SLACK_LINES As Long = 4
'How deep objects may end inside objects that are ending (a field's object as its holder ends) before the next
'ones wait for the outermost release (@ube.obj.release): a long chain uses little stack.
Private Const OBJECT_NESTING As Long = 64
'How deep the arrays Variants hold may be freed or copied inside each other (an array in an element of an array)
'before the deeper ones wait for the outermost free or copy (@ube.vararray.release, @ube.vararray.copy): a nest
'of any depth then uses little stack. Before 0.0.188 each level used stack, and a deep nest freed or copied with
'the stack nearly full crashed (proven 2026-12-15: about 112 bytes a level below the stack limit).
Private Const ARRAY_NESTING As Long = 64
'A Declare's call store (%tx, EmitCall; @ube.text.alloc): its bytes in the procedure's frame (five pointers), and
'the bytes of the block each thread keeps for the room of its calls' stores (CONTEXT_STORE_BASE).
Private Const STORE_BYTES As Long = 48
Private Const STORE_BLOCK As Long = 65536
'An array's block (EmitArrayRoutines; the owner's choice, 2026-12-18: a 64-bit SAFEARRAY). A variable holds the
'address of its SAFEARRAY part (P): at P the number of dimensions (i16), P+2 its features (i16), P+4 an element's
'size (i32), P+BLOCK_LOCKS the number of locks (i32, also UBE's), P+BLOCK_DATA the elements' address, from
'P+BLOCK_SAFE_BOUNDS each dimension's count (i32) and lower bound (i32), the last dimension first, 8 bytes each.
'Before P: 16 bytes for OLE (P-16 to P-1, 0; UBE keeps a link at BLOCK_WAITING while a Variant's array waits to be
'freed, @ube.vararray.release), then UBE's own i64s: the number of elements (BLOCK_TOTAL), an
'element's size (BLOCK_SIZE), the flags (BLOCK_FLAGS: 1 for a block a caller made; a Variant's array keeps its
'kind there), the bytes from the block's start to P (BLOCK_LEAD), and for each dimension D (from 0) its 64-bit
'lower bound at BLOCK_BOUNDS + BLOCK_BOUND_STEP * D and its count 8 bytes after it (the owner's choice,
'2026-12-19: UBE keeps 64-bit bounds; UBE reads only these). The block starts at P - BLOCK_LEAD, which is
'BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE * dimensions; the elements follow the SAFEARRAY part, 16-aligned.
Private Const BLOCK_LOCKS As Long = 8
Private Const BLOCK_DATA As Long = 16
Private Const BLOCK_SAFE_BOUNDS As Long = 24
Private Const BLOCK_WAITING As Long = -16
'A ParamArray's block (ParamArrayPlace, one dimension) keeps the address of its links after its SAFEARRAY part.
Private Const BLOCK_PARAM_LINKS As Long = 32
Private Const BLOCK_TOTAL As Long = -24
Private Const BLOCK_SIZE As Long = -32
Private Const BLOCK_FLAGS As Long = -40
Private Const BLOCK_LEAD As Long = -48
Private Const BLOCK_BOUNDS As Long = -64
Private Const BLOCK_BOUND_STEP As Long = -16
Private Const BLOCK_LEAD_FIXED As Long = 48
Private Const BLOCK_BOUND_SIZE As Long = 16
'The cycle collector (@ube.gc.collect): it runs when a New finds this many objects alive or more, and next when
'twice as many are alive as it left (so its work per object made stays small). While it runs, an object it
'reached has this bit in its count (counts never come near it); the objects it frees are held by this many
'references while their Terminates run, so none ends on its own meanwhile.
Private Const COLLECT_START As Long = 10000
Private Const COLLECT_MARK As String = "2305843009213693952"
Private Const COLLECT_UNMARK As String = "-2305843009213693953"
Private Const COLLECT_HOLD As String = "1099511627776"
'Where a class's entry (@m<c>.meta) keeps the routine that shows the collector the objects its fields hold.
Private Const META_VISIT As Long = 48
'Where a class's entry keeps the library's StringFree and StringCopy when the class has a Class_Terminate (else
'null), for @ube.obj.terminate, which gives Class_Terminate a copy of Err's description and frees what it leaves.
Private Const META_STRING_FREE As Long = 56
Private Const META_STRING_COPY As Long = 64

'The thread's context (%ctx): the number of the last run-time error (i32, Err) at 0, WasError's flag (i8,
'1 after an error until WasError reads it) at CONTEXT_WAS_ERROR, the raising flag (i8, 1 while a procedure
'left by Err.Raise returns to its caller) at CONTEXT_RAISING, and at CONTEXT_STACK_LIMIT the lowest stack
'address a call may start from (i64), set by the start-up code (modBuild), and at CONTEXT_LAST_DLL_ERROR
'the error the last call of a DLL procedure left (i32, Err.LastDllError); at CONTEXT_ERR_TEXT a description of
'the program's own (a String, i64), which Err.Description gives while the i8 at CONTEXT_ERR_HAS_TEXT is 1
'(EmitKeepErrText). LastError (T39, LANGUAGE.md): its number (i32) at CONTEXT_LAST_NUMBER, whether it has a
'description of the program's own (i8) at CONTEXT_LAST_HAS_TEXT, that text (i64, 0 for none) at
'CONTEXT_LAST_TEXT, whether the text is LastError's own (i8, else it is Err's) at CONTEXT_LAST_OWNS_TEXT, and
'a text of its own that a newer error replaced, waiting to be freed (i64, 0 for none), at CONTEXT_LAST_WAITING
'(EmitLastErrorRoutines). Err.Source (0.0.251, owner 2026-12-18, LANGUAGE.md): at CONTEXT_ERR_SOURCE_KIND what
'it is (i8: ERR_SOURCE_NONE "", ERR_SOURCE_PROGRAM the program's name, ERR_SOURCE_OWN the String at
'CONTEXT_ERR_SOURCE); Err.HelpFile: the String at CONTEXT_ERR_HELP_FILE while the i8 at CONTEXT_ERR_HAS_HELP_FILE
'is 1, else ""; Err.HelpContext (i32) at CONTEXT_ERR_HELP_CONTEXT. Only a new source or help file replaces (and
'frees) the String there; clearing them only changes the kind or flag, so a library routine's On Error that
'clears Err is undone by putting the kind and flag back (EmitRestoreError). Each thread's lists of what waits to
'be given back or copied while it works through
'arrays in arrays or objects that end inside each other, too deep for its stack (T43: each thread has its own):
'how deep it is (i64) and the first that waits (ptr), at CONTEXT_FREE_DEPTH and CONTEXT_FREE_WAITING
'(@ube.vararray.release), CONTEXT_COPY_DEPTH and CONTEXT_COPY_WAITING (@ube.vararray.copy), CONTEXT_OBJECT_DEPTH
'and CONTEXT_OBJECT_WAITING (@ube.obj.release.some). The block the thread's Declare calls take their stores' room
'from (0.0.288, @ube.text.reset): where its free room starts (CONTEXT_STORE_NEXT), where it ends (CONTEXT_STORE_END)
'and the block (CONTEXT_STORE_BASE, given back as the thread ends). These fields are CONTEXT_FIXED bytes; the thread's own
'PerThread variables (T43) follow them (modCheck LayoutPerThread, PerThreadPlaces). The context is all 0 at the
'start (modTargetWindows, modTargetLinux).
Public Const CONTEXT_FREE_DEPTH As Long = 64
Public Const CONTEXT_FREE_WAITING As Long = 72
Public Const CONTEXT_COPY_DEPTH As Long = 80
Public Const CONTEXT_COPY_WAITING As Long = 88
Public Const CONTEXT_OBJECT_DEPTH As Long = 96
Public Const CONTEXT_OBJECT_WAITING As Long = 104
Public Const CONTEXT_ERR_SOURCE As Long = 112
Public Const CONTEXT_ERR_HELP_FILE As Long = 120
Public Const CONTEXT_ERR_HELP_CONTEXT As Long = 128
Public Const CONTEXT_ERR_SOURCE_KIND As Long = 132
Public Const CONTEXT_ERR_HAS_HELP_FILE As Long = 133
Public Const CONTEXT_STORE_NEXT As Long = 136
Public Const CONTEXT_STORE_END As Long = 144
Public Const CONTEXT_STORE_BASE As Long = 152
Public Const CONTEXT_FIXED As Long = 160
Public Const CONTEXT_WAS_ERROR As Long = 4
Public Const CONTEXT_RAISING As Long = 5
Public Const CONTEXT_STACK_LIMIT As Long = 8
Public Const CONTEXT_LAST_DLL_ERROR As Long = 16
Public Const CONTEXT_ERR_TEXT As Long = 24
Public Const CONTEXT_ERR_HAS_TEXT As Long = 32
Public Const CONTEXT_LAST_NUMBER As Long = 36
Public Const CONTEXT_LAST_HAS_TEXT As Long = 40
Public Const CONTEXT_LAST_OWNS_TEXT As Long = 41
Public Const CONTEXT_LAST_TEXT As Long = 48
Public Const CONTEXT_LAST_WAITING As Long = 56

'What Err.Source is (CONTEXT_ERR_SOURCE_KIND): "" (after Err.Clear and at the start), the program's name (an
'error whose source the program did not give), or a source the program gave (VB6, measured 2026-12-18: it stays
'for later Err.Raise without one, also when it is "").
Private Const ERR_SOURCE_NONE As Long = 0
Private Const ERR_SOURCE_PROGRAM As Long = 1
Private Const ERR_SOURCE_OWN As Long = 2

'The program's name, Err.Source of its errors (SetProgramName; @ube.program.name, EmitShared).
Private ProgramName As String

'Errors of a procedure in a DLL (Declare), when it is called the first time (VB6, measured 2026-12-09).
Private Const ERROR_FILE_NOT_FOUND As Long = 53     'the DLL is not there
Private Const ERROR_NO_ENTRY As Long = 453          'the DLL has no procedure of that name or number

'The IR being written for one unit.
Private Type EmitState
  Lines() As String
  Count As Long
  Values() As String     'per node: the IR value of an expression node (a constant or %name)
  Places() As String     'per node: the address of a field of an object that a name or target uses (EmitObjectPlace)
  Temp As Long           'the last number used for a %t name
  UsesDivide As Boolean  'a \ or Mod was written, so @ube.divide is added after the procedure
  ClassWritten As Boolean 'a class's tables and routines are written (EmitClassRoutines)
  LateBinding As Boolean  'the program calls members late somewhere, so classes get their tables of late binding
  UsesMemory As Boolean  'a Peek or Poke was written, so the host adds its memory routines (modBuild)
  HasAsm As Boolean      'the procedure being written has an Asm block (EmitAsm), so it keeps its frame pointer, has no red zone and is never inlined
  FrameBytes As Long     'the bytes of the allocas of the procedure being written (AddFrame)
  EntryLine As Long      'the line kept free at the start of the procedure being written, for EntryAllocas
  EntryAllocas As String 'one alloca each for the copies passed to ByRef parameters and each For loop's end and step, so a loop does not grow the stack
  'Error handling, in a procedure with On Error GoTo <label> (HasHandler). Each place where a run-time error
  'can happen is a site, numbered from 1: where UBE goes on after it without a handler (SiteNext, also
  'Resume Next) and the block that runs its statement again (SiteRetry, for Resume).
  HasHandler As Boolean
  HasResumeNext As Boolean 'the procedure has On Error Resume Next and Err.Raise: eh.rn is 1 while Resume Next is on
  RetryLabel As String   'the block that starts the statement (or condition, Case item, Next) being written
  SiteNext() As String
  SiteRetry() As String
  SiteCount As Long
  Handlers() As String   'the labels On Error GoTo names (node numbers), each once
  HandlerCount As Long
  UsesLeave As Boolean   'an Err.Raise leaves the procedure (block leave, which keeps Err)
  'Temporary Strings (made by &): each lives in a slot of the procedure (an i64, 0 when empty), freed as soon
  'as its value is used, or by the error exits of its statement when the statement fails before that.
  TempSlots As String    'the slots of the expression being written, each with a space before it
  VariantTemps As String 'the Variants of its arguments (%v<node>), each with a space before it: their objects end on its error exits
  LockSlots As String    'the lock slots of the expression being written (%lk<node>), each with a space before it
  LockFlags As String    'each lock slot of the procedure that a call's flag decides (EmitLock): " <slot>=<touch index>@<line> "
  SlotsMade As String    'every slot of the procedure, each between spaces
  'A temporary String's slot is emptied at the start of the statement that uses it, not in the entry block: a
  'store in the entry block made LLVM's mem2reg cost time in proportion to the whole procedure for each slot, so
  'a long procedure compiled in time growing with the square of its length (measured 2026-12-15, T34 b3).
  StatementLine As Long     'the label line of the statement being written (0: none, then the entry block)
  StatementInits As String  'the stores that empty its slots, written into that line when the next statement starts
  SlotStatements As String  'each temporary slot with the line where it is emptied (<slot>@<line>, 0 for the entry block), between spaces
  FreeName As String     'the IR name of the library's StringFree, once known
  'Temporary objects (a New or a Function's object in an expression, a copy passed ByRef): each lives in a slot
  'of the procedure (%o<node>, an i64, 0 when empty) that holds one reference, given back when the next
  'statement starts (VB6, measured 2026-12-12: a temporary ends after its statement), by the statement's error
  'exits, before the slot is filled again, and as the procedure ends.
  ObjectTemps As String  'the object slots of the statements written since the last let go (EmitObjectTempsDone), each with a space before it
  ObjectSlots As String  'every object slot of the procedure, each with a space before it
  OwnedTop As Long       'the value of the Set being written, whose new reference the variable takes (no slot), else 0
  'Records that hold Strings or dynamic arrays (RecordNeedsRoutines): the Types whose routines the module needs (RecordRoutine), and
  'the places of the procedure being written where a call puts the record its Function returns (EmitCall).
  RecordTypes As String  'their NODE_TYPEs, each with a space after it (a space first)
  TakeTypes As String    'those of them passed to a DLL, which also need their merge routine (RecordRoutine), the same way
  ThreadPlaces As String 'the lines that make the places of the PerThread variables the module sees, in the context (PerThreadPlaces)
  ThreadEndWritten As Boolean 'its routine for a thread's end is written, or it needs none (EmitThreadEnds)
  Callbacks As String    'the procedures AddressOf names (T42), whose entries for the system the module needs (CallbackEntry): their nodes, each with a space after it (a space first)
  ArrayCopies As String  'the arrays (Dims or members) whose copy routine the module needs (ArrayCopyRoutine), each with a space after it (a space first)
  ArrayTemps As String   'the Functions' values (Dims) whose arrays wait in temporary slots: each one's release routine (ArrayTempRoutine), each with a space after it (a space first)
  ResultPlaces As String 'each "%r<call>:<NODE_TYPE>" with a space after it (a space first)
  LargePlaces As String  'those of them over LARGE_ARRAY bytes, from the system (EmitLargePlaces): "%r<call>:<bytes>", the same way
  LargeLine As Long      'the line kept free after the large arrays for them (EmitLargeArrays), 0 outside a procedure
  StoreTarget As Long    'the target of the assignment being written while its value is (EmitIndex), else 0
  HeldNodes As String    'nodes whose conversion waits (" 12 15 ", EmitStoreExpression), else ""
  SetTarget As Long      'the target of the Set being written that is an element or a member (its Index), else 0: an
                         'As New place gets its object made where it is used, but not where a Set stores into it
  'The error exits written (EmitErrorExits): each block's label and its lines, from ExitFirst up to before
  'ExitEnd. The ones nothing jumps to are left out at the end (DropUnusedExits).
  ExitLabels() As String
  ExitFirst() As Long
  ExitEnd() As Long
  ExitCount As Long
  'The procedures of this module written so far (by node), and the procedures the IR written calls (Refer):
  'their module's number and their node there, each once.
  Emitted() As Boolean
  ReferUnits() As Long
  ReferNodes() As Long
  ReferCount As Long
  'The strings in quotes written (EmitStringConstants): up to which node, the String constants written (by
  'node), and whether the texts of a Boolean are.
  StringsUpTo As Long
  StringsDone() As Boolean
  BooleanTexts As Boolean
  'The stack checks of calls (StackDepths): the procedure being written (its node, 0 outside one) and its
  'frame's IR name; each call it checks once per callee and room, as " <callee frame>:<room>=<edge> ".
  Procedure As Long
  ProcedureFrame As String
  EdgeKeys As String
  'Each procedure written, by the IR name of its .frame: the bytes of its own allocas, the bytes LLVM may add
  'to them (StackSlack), and whether StackDepths writes the constant (1, 2 for Main) or it is written (0).
  DepthNames() As String
  DepthOwn() As Long
  DepthSlack() As Long
  DepthWrite() As Long
  DepthCount As Long
  'Each call checked in a procedure (once per callee and room): the caller's and the callee's .frame names,
  'the room, and the IR name of its i1 constant (true: the check is made).
  EdgeCallers() As String
  EdgeCallees() As String
  EdgeRooms() As Long
  EdgeNames() As String
  EdgeCount As Long
  'The raising flag (RaiseFlags): whether the IR written since the procedure started sets it (Err.Raise,
  'EmitCallFailure); for each procedure noted in Depth*, whether it may return with the flag set without the
  'calls below (DepthRaises) and the .frame names of the procedures it calls without a check after them
  'that matter (DepthFrees: StringFree, " @a.frame @b.frame "). Each check after a call that depends on
  'its callees (once per caller and callees, as " [<callees>]=<name> " in RaiseKeys): the callees and the IR
  'name of its i1 constant (true: the check is made).
  SetsRaising As Boolean
  DepthRaises() As Boolean
  DepthFrees() As String
  RaiseKeys As String
  RaiseCallees() As String
  RaiseNames() As String
  RaiseCount As Long
  'Whether an array an element given ByRef is in must be locked during the call (0.0.288; TouchEdge, LockFlags): for
  'each procedure noted in Depth*, whether its IR may change an array's block or run code that may (DepthTouches,
  'apart from the procedures it calls: DepthCalls, " @a.frame @b.frame "; a Declare of the program's: DLL_CALLS);
  'for each lock that depends on it, the procedures that run while the lock is held (TouchCallees, " ? " when
  'unknown) and the IR name of its i1 constant (TouchNames; true: the lock is taken).
  DepthTouches() As Boolean
  DepthCalls() As String
  TouchCallees() As String
  TouchNames() As String
  TouchCount As Long
  'Whether the module is the program's own, whose errors LastError records (EmitSetError, Err.Raise, the
  'raised exit); the library's are not. FirstLibrary: the first library module's number (0: none), for
  'CalleesRecorded. Unrecorded: the prefixes (" a b ") of the statements whose raised exit must record, as a
  'callee may be the library's (EmitRaisedCheck); EmitErrorExits takes its own out.
  RecordsErrors As Boolean
  FirstLibrary As Long
  Unrecorded As String
End Type

'The unit where reading or checking a library procedure's statements (ReadLibraryProcedure) recorded an error,
'else 0: EmitProgram then stops, and the caller reports it (EmitFailedUnit).
Private FailedUnit As Long
'FailedUnit when a statement of EmitProgram itself failed (a run-time error: without memory, joining the modules' IR),
'which is no unit's error: its exit code and message (EmitFault).
Public Const EMIT_FAULT As Long = -1
Private FaultExitCode As Long
Private FaultText As String
'An error WriteStringData noted for the copy of a String constant or Optional default of another module (CopyDeclarations):
'the module the constant is declared in (0: none noted), its node there, the copy's module and token, and the message.
'PlaceStringFault records it at the constant's own place, as CopyFault and DefaultsFault do (the copy's token has the
'original's line and column, so a message in the using module named the wrong file).
Private StringFaultUnit As Long
Private StringFaultCopyUnit As Long
Private StringFaultNode As Long
Private StringFaultToken As Long
Private StringFaultText As String
'The calls @ube.program.end makes after it ends the objects (EmitProgramEnd): the library's FilesEnd when the
'program opens files (EmitFilesEnd), else nothing.
Private ProgramEndCalls As String
'The entries the system calls that a module writes already (CallbackEntry): their names, each with a space after it (a space
'first), so each procedure has one entry and one address whichever modules name it.
Private CallbackNames As String
'What a thread's end does (EmitThreadEnds, EmitThreadEnd; T43): whether it is started, StringFree's IR name ("" when the
'program has none), the calls of the modules' routines, of the library's ThreadEnded procedures, and of Strings' last.
Private ThreadEndStarted As Boolean
Private ThreadFreeName As String
'Whether the program gives a DLL a Variant (EmitCall, a record's Variant member): then EmitShared writes the routines
'that stage and merge it (@ube.text.stagevariant, @ube.stage.variant and theirs).
Private UsesVariantStage As Boolean
Private ThreadEndCalls As String
Private ThreadHookCalls As String
Private ThreadLastCalls As String
'The registers an Asm block may change as a call does (EmitAsm, T44), as LLVM's clobbers: the target's volatile ones,
'Windows x64's (rax, rcx, rdx, r8 to r11, xmm0 to xmm5) or System V's on Linux (rsi, rdi and xmm6 to xmm15 too).
Private AsmVolatile As String
'The system the program is for (TARGET_*, modBuild): how a Declare's ParamArray reaches the DLL (EmitDeclareParamArray).
Private EmitTarget As Long
'The IR of the strings in quotes and the String constants (AddStringData): pieces never joined, each of at most
'STRING_PIECE characters, so a String constant has no fixed limit (T45 item 9, 0.0.295); they become parts of the
'program's IR after the others (TakeStringData). StringDataCount pieces are in use. StringDataBytes: the bytes of all of
'them in the program (a Double: they may pass a Long), for Windows' limit (AddStringData).
Private StringData() As String
Private StringDataCount As Long
Private StringDataBytes As Double
'Which strings' data is in the program already (StringDataSeen), for each unit a text with "1" at a node's place: each
'string's data is written once for the whole program, so copies in other modules add nothing (until 0.0.296 every module
'that used a copy of a constant wrote its own: 7 copies of 172 MB passed clang's limit, and Windows' limit counted them).
Private StringDataWritten() As String
'Windows starts no program of 2 GB or more (Microsoft's linker refuses one: LNK1248, image size above 80000000 hex;
'Windows 11 refused to start one of 1996910592 bytes, error 193, and started one of 1995350016, measured 2026-12-21).
Private Const WINDOWS_PROGRAM_LIMIT As Double = 2147483648#
'A lower limit than WINDOWS_PROGRAM_LIMIT, set by the compiler's -windows-strings-limit (SetWindowsStringsLimit; 0: none):
'how the tests reach the refusal without 2 GB of memory, which the 32-bit seed cannot have.
Private WindowsStringsLimit As Double
'A String constant of at least this many characters is "large" data on Linux (code_model "large": its address is a whole
'64-bit number), so that data past 2 GB in all can be reached (as LLVM's medium code model does from 64 KB on; without
'it lld refused a 2.4 GB constant: relocation R_X86_64_PC32 out of range, measured 2026-12-21).
Private Const LARGE_STRING As Long = 32768
'The shorter ones are small data, reached from the code with 32 bits: all of them and the code must lie within 2 GB.
'Once they would pass LINUX_SMALL_STRINGS bytes in all (SmallStringBytes), every String after is large data too
'(SmallStringsFull), so no number of short Strings can pass that limit (T45 item 9, after the review of 0.0.295).
Private Const LINUX_SMALL_STRINGS As Double = 1073741824#
Private SmallStringBytes As Double
Private SmallStringsFull As Boolean
'The strings of INCBIN_STRING characters or more (AddStringData): their IR names, what messages call them, their values
'("$" and the characters; a constant's moved in from its unit and node by TakeStringData), whether they are large data
'on Linux. Their characters go into a file of their own, strings.bin, as raw bytes, which clang's assembler takes in
'with .incbin (WriteStreamedStrings), not into the IR as text: 4 characters of IR text for each UTF-16 character made a
'program with more than about 530 MB of String data pass clang's limit of 2^31 bytes of source ("ran out of source
'locations", 0.0.295), and clang read them slowly. .incbin names the file alone: clang runs in its folder (RunTool), so
'no character of the temporary folder's path, nor a relative one, matters. StreamCount are in use.
Private StreamNames() As String
Private StreamTitles() As String
Private StreamTexts() As String
Private StreamUnits() As Long
Private StreamNodes() As Long
Private StreamLarge() As Boolean
Private StreamCount As Long
'A string of this many characters or more goes into strings.bin: below it its IR text is shorter than the assembler
'lines that take it in, so the IR grows with the number of strings, never with their length.
Private Const INCBIN_STRING As Long = 64
'The most characters written into strings.bin at a time (16 MB): a String constant is never whole in memory twice.
Private Const BINARY_PIECE As Long = 8388608
'How each byte of a String's UTF-16 characters is written in LLVM's c"..." (ByteTexts): itself when it is printable
'ASCII other than " and \, else \ and two hex digits; UnitTexts: a character whose second byte is 0, both bytes.
Private ByteTexts() As String
Private UnitTexts() As String
Private Const STRING_PIECE As Long = 262144   'the most characters of a String constant in one piece of the IR

'Returns the LLVM IR of the program's modules and the library's (Units(1 To Count); the library's from
'FirstLibrary): each module's variables, strings and procedures. Every procedure of the program's modules is
'written; of the library's only those that IR already written calls (Refer), then those they call, until
'nothing new is called: a program pays only for the part of the library it uses, however large the library
'grows. Each module keeps its own EmitState, so its procedures may be written in several rounds; the order is
'always the same for the same program. The IR of all modules goes into one LLVM module, after EmitShared;
'names carry the module's number (@m<unit>.g<node>, @m<unit>.p<node>), so they never clash. UsesDivide is set
'when a module needs @ube.divide, UsesMemory when one needs the host's memory routines. Function Main returns
'an i32 (a Long); Sub Main returns nothing. ProgramTarget: the system the program is for (modBuild, TARGET_*), whose
'volatile registers an Asm block may change. WholeLibrary (the compiler's -whole-library, for the tests): every
'procedure of the library's modules is written too, its statements read and checked first, as for the program's
'own; a library class whole (EmitClassRoutines).
Public Function EmitProgram(Units() As SourceUnit, ByVal Count As Long, ByVal FirstLibrary As Long, ByVal ProgramTarget As Long, ByVal WholeLibrary As Boolean, _
  ByRef UsesDivide As Boolean, ByRef UsesMemory As Boolean) As String
  Dim States() As EmitState
  Dim Scanned() As Long
  Dim Index As Long
  Dim Node As Long
  Dim Target As Long
  Dim Found As Boolean
  Dim Late As Boolean

  On Error GoTo Failed
  FailedUnit = 0
  StringFaultUnit = 0
  StringFaultCopyUnit = 0
  ProgramEndCalls = ""
  CallbackNames = " "
  ThreadEndStarted = False
  ThreadFreeName = ""
  UsesVariantStage = False
  ThreadEndCalls = ""
  ThreadHookCalls = ""
  ThreadLastCalls = ""
  EmitTarget = ProgramTarget
  StartStringData
  AsmVolatile = "~{rax},~{rcx},~{rdx},~{r8},~{r9},~{r10},~{r11},~{xmm0},~{xmm1},~{xmm2},~{xmm3},~{xmm4},~{xmm5},"
  If (ProgramTarget = TARGET_LINUX) Then
    AsmVolatile = AsmVolatile & "~{rsi},~{rdi},~{xmm6},~{xmm7},~{xmm8},~{xmm9},~{xmm10},~{xmm11},~{xmm12},~{xmm13},~{xmm14},~{xmm15},"
  End If
  ReDim States(1 To Count) As EmitState
  ReDim Scanned(1 To Count) As Long
  'Without a call of late binding anywhere, no class needs its table of late binding nor the hidden procedures
  'it names (modLate), and a program stays small.
  For Index = 1 To Count
    If HasLateCalls(Units(Index)) Then Late = True
  Next Index
  For Index = 1 To Count
    States(Index).LateBinding = Late
    StartModule Units(Index), States(Index)
    If (FailedUnit <> 0) Then Exit Function
  Next Index
  For Index = 1 To (FirstLibrary - 1)
    EmitAllProcedures Units(Index), States(Index)
    If (FailedUnit <> 0) Then Exit Function
  Next Index
  If WholeLibrary Then
    For Index = FirstLibrary To Count
      If (Units(Index).IsClass And Not States(Index).ClassWritten) Then EmitClassRoutines Units(Index), States(Index)
      EmitAllProcedures Units(Index), States(Index)
      If (FailedUnit <> 0) Then Exit Function
    Next Index
  End If
  'The procedures called, each written once, until a round finds none new. A class of the library is written
  'whole (its tables and all its procedures, which the tables name) once anything uses it (ReferClass).
  Do
    Found = False
    For Index = 1 To Count
      Do While (Scanned(Index) < States(Index).ReferCount)
        Scanned(Index) = (Scanned(Index) + 1)
        Target = States(Index).ReferUnits(Scanned(Index))
        Node = States(Index).ReferNodes(Scanned(Index))
        If ((Target >= 1) And (Target <= Count)) Then
          If (Units(Target).IsClass And Not States(Target).ClassWritten) Then
            EmitClassRoutines Units(Target), States(Target)
            EmitAllProcedures Units(Target), States(Target)
            Found = True
          End If
          If ((Node >= 1) And (Node <= Units(Target).NodeCount)) Then
            If Not States(Target).Emitted(Node) Then
              EmitModuleProcedure Units(Target), States(Target), Node
              If (FailedUnit <> 0) Then Exit Function
              Found = True
            End If
          End If
        End If
      Loop
    Next Index
    If Not Found Then
      Found = EmitFilesEnd(Units, States, Count, FirstLibrary)
      If (FailedUnit <> 0) Then Exit Function
      If Not Found Then Found = EmitThreadEnds(Units, States, Count, FirstLibrary)
      If (FailedUnit <> 0) Then Exit Function
    End If
  Loop While Found
  StackDepths States, Count
  For Index = 1 To Count
    EmitProgram = EmitProgram & FinishModule(Units(Index), States(Index), UsesDivide, UsesMemory)
  Next Index
  Exit Function
Failed:
  'A statement here that fails (without memory: joining the modules' IR) must stop the compile: skipped, it would leave
  'a module out of the IR (an error goes up one level only in the self-built compiler; measured 2026-12-22 with 430 MB:
  'error 7 here for each of the library's modules, and clang refused the IR without them).
  'It is no error of the program's source: the compiler's own message (EmitFault), the memory message with exit code 2
  'as every other memory end of the compiler (until 0.0.298 "Program.bas: error: There is not memory enough ..." with
  'exit code 1). When even the message gets no memory, the statement that makes it is skipped and the caller writes a
  'fixed one.
  If (FailedUnit = 0) Then
    FailedUnit = EMIT_FAULT
    If ((Err.Number = 7) Or (Err.Number = 14)) Then FaultExitCode = EXIT_CANNOT_RUN Else FaultExitCode = EXIT_INTERNAL_ERROR
    FaultText = ""
    FaultText = CaughtErrorText(Err.Number, Err.Description, "write the program's IR")
  End If
  EmitProgram = ""
End Function

'After EmitProgram stopped on a run-time error of its own (EmitFailedUnit gives EMIT_FAULT): the exit code (2 without
'memory, else 3) and the message without "Error: " ("" when it got no memory itself).
Public Function EmitFault(ByRef Text As String) As Long
  Text = FaultText
  EmitFault = FaultExitCode
End Function

'When the program opens files (the library's FileOpen is written), writes the library's FilesEnd, which
'@ube.program.end calls (EmitProgramEnd, ProgramEndCalls) to write out what waits in the buffers of files left
'open, as VB6 does when a program ends. Returns True when it wrote it now (what it calls is written next).
Private Function EmitFilesEnd(Units() As SourceUnit, States() As EmitState, ByVal Count As Long, ByVal FirstLibrary As Long) As Boolean
  Dim Index As Long
  Dim Node As Long

  If (Len(ProgramEndCalls) > 0) Then Exit Function
  For Index = FirstLibrary To Count
    If (FoldName(Units(Index).ModuleName) = "files") Then
      Node = FindLibraryProcedure(Units(Index), "files", "fileopen")
      If (Node = 0) Then Exit Function
      If Not States(Index).Emitted(Node) Then Exit Function
      Node = FindLibraryProcedure(Units(Index), "files", "filesend")
      If (Node = 0) Then Exit Function
      EmitModuleProcedure Units(Index), States(Index), Node
      ProgramEndCalls = "  call void " & ProcedureName(Units(Index), Node, False) & "(ptr %ctx)" & vbLf
      EmitFilesEnd = True
      Exit Function
    End If
  Next Index
End Function

'When the program has entries the system may call on threads of its own (AddressOf, CallbackNames), writes what
'a thread's end needs (@ube.thread.end, EmitThreadEnd; T43): for each module with PerThread variables, the
'program's and the library's in use, the routine that gives back what they hold (EmitModuleThreadEnd); the
'library's ThreadEnded procedures, which give back what a library module keeps for a thread (Strings' last:
'the others give it Strings); StringFree, for the texts of Err and LastError. Called while nothing new is to be
'written; returns True when it wrote something now (what that calls is written next).
Private Function EmitThreadEnds(Units() As SourceUnit, States() As EmitState, ByVal Count As Long, ByVal FirstLibrary As Long) As Boolean
  Dim Index As Long
  Dim Node As Long
  Dim Name As String

  If (CallbackNames = " ") Then Exit Function
  If Not ThreadEndStarted Then
    ThreadEndStarted = True
    Node = FindLibraryProcedure(Units(1), "strings", "stringfree")
    If (Node <> 0) Then ThreadFreeName = CalledName(Units(1), States(1), Node, False)
    EmitThreadEnds = True
  End If
  For Index = 1 To Count
    If Not States(Index).ThreadEndWritten Then
      If (Index < FirstLibrary) Or ModuleInUse(Units(Index), States(Index)) Then
        States(Index).ThreadEndWritten = True
        If HasPerThread(Units(Index)) Then
          EmitModuleThreadEnd Units(Index), States(Index)
          ThreadEndCalls = ThreadEndCalls & "  call void @m" & CStr(Index) & ".threadend(ptr %ctx)" & vbLf
        End If
        If (Index >= FirstLibrary) Then
          Node = FindLibraryProcedure(Units(Index), FoldName(Units(Index).ModuleName), "threadended")
          If (Node <> 0) Then
            EmitModuleProcedure Units(Index), States(Index), Node
            Name = "  call void " & ProcedureName(Units(Index), Node, False) & "(ptr %ctx)" & vbLf
            If (FoldName(Units(Index).ModuleName) = "strings") Then ThreadLastCalls = Name Else ThreadHookCalls = ThreadHookCalls & Name
          End If
        End If
        EmitThreadEnds = True
      End If
    End If
  Next Index
End Function

'Tells whether any procedure of a module is written (a library module the program uses).
Private Function ModuleInUse(Unit As SourceUnit, State As EmitState) As Boolean
  Dim Node As Long

  For Node = 1 To UBound(State.Emitted)
    If State.Emitted(Node) Then
      ModuleInUse = True
      Exit Function
    End If
  Next Node
End Function

'Tells whether a module declares PerThread variables of its own.
Private Function HasPerThread(Unit As SourceUnit) As Boolean
  Dim Node As Long

  If Unit.IsClass Then Exit Function
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If (Unit.Nodes(Node).PerThread <> 0) Then
        HasPerThread = True
        Exit Function
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Function

'Writes @m<unit>.threadend(ctx): gives back what the module's PerThread variables hold in a thread's context as
'the thread ends (T43), as a procedure gives back its own variables: each String, each object's reference (its
'Class_Terminate may run), what records and Variants hold, the elements and block of each dynamic array.
Private Sub EmitModuleThreadEnd(Unit As SourceUnit, State As EmitState)
  Dim Node As Long
  Dim Slot As String
  Dim TypeNode As Long
  Dim Temp As String

  AddLine State, ""
  AddLine State, "define internal void @m" & CStr(Unit.Index) & ".threadend(ptr %ctx) {"
  AddLine State, "entry:"
  If (Len(State.ThreadPlaces) > 0) Then AddLine State, State.ThreadPlaces
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If (Unit.Nodes(Node).PerThread <> 0) Then
        Slot = VariableName(Unit, Node)
        TypeNode = 0
        If (Unit.Nodes(Node).Flags = TYPE_RECORD) Then TypeNode = Unit.Nodes(Node).Record
        If (Unit.Nodes(Node).Flags = TYPE_OBJECT) Then
          If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
            EmitReleaseDynamicElements Unit, State, Node, Slot
          ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
            EmitReleaseElements Unit, State, Node, Slot, "0", CStr(Unit.Nodes(Node).Size \ 8), True
          Else
            Temp = NewTemp(State)
            AddLine State, "  " & Temp & " = load i64, ptr " & Slot
            AddLine State, "  store i64 0, ptr " & Slot
            AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Temp & ")"
          End If
        ElseIf (TypeNode <> 0) Then
          If RecordNeedsRoutines(Unit, TypeNode) Then
            Call StartFreeing(Unit, State, False)
            EmitFreeLocalRecords Unit, State, Node, TypeNode, Slot
          End If
        ElseIf (Unit.Nodes(Node).Flags = TYPE_STRING) Then
          Call StartFreeing(Unit, State, False)
          If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
            EmitReleaseDynamicElements Unit, State, Node, Slot
          ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
            EmitFreeArrayStrings State, Slot, (Unit.Nodes(Node).Size \ 8)
          Else
            Temp = NewTemp(State)
            AddLine State, "  " & Temp & " = load i64, ptr " & Slot
            AddLine State, "  store i64 0, ptr " & Slot
            EmitFree State, Temp
          End If
        End If
        If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then AddLine State, "  call i32 @ube.array.erase(ptr " & Slot & ", ptr null)"
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Returns the IR of @ube.thread.end(ctx), which a thread's end calls (the target's @ube.thread.ended) with the
'thread's context before its memory goes back (T43): it counts as a thread that runs the program's code while it
'gives back what the PerThread variables hold (EmitThreadEnds wrote the routines), then the texts of Err and
'LastError, and last what the library keeps for the thread (ThreadEnded; Strings' last of all).
Public Function EmitThreadEnd() As String
  Dim Text As String

  Text = "define internal void @ube.thread.end(ptr %ctx) {" & vbLf & "entry:" & vbLf
  Text = Text & "  call void @ube.thread.enter(i64 1)" & vbLf
  Text = Text & ThreadEndCalls
  If (Len(ThreadFreeName) > 0) Then
    'Err's description (LastError may keep it: @ube.errtext.drop), then LastError's own, then one waiting.
    Text = Text & "  %errtextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_TEXT) & vbLf
    Text = Text & "  %errtext = load i64, ptr %errtextp" & vbLf
    Text = Text & "  store i64 0, ptr %errtextp" & vbLf
    Text = Text & "  call void @ube.errtext.drop(ptr %ctx, i64 %errtext, ptr " & ThreadFreeName & ")" & vbLf
    'Err's source and help file (0.0.251).
    Text = Text & "  %srctextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE) & vbLf
    Text = Text & "  %srctext = load i64, ptr %srctextp" & vbLf
    Text = Text & "  store i64 0, ptr %srctextp" & vbLf
    Text = Text & "  call void @ube.string.free(ptr %ctx, i64 %srctext, ptr " & ThreadFreeName & ")" & vbLf
    Text = Text & "  %helptextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_FILE) & vbLf
    Text = Text & "  %helptext = load i64, ptr %helptextp" & vbLf
    Text = Text & "  store i64 0, ptr %helptextp" & vbLf
    Text = Text & "  call void @ube.string.free(ptr %ctx, i64 %helptext, ptr " & ThreadFreeName & ")" & vbLf
    Text = Text & "  %ownsp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_OWNS_TEXT) & vbLf
    Text = Text & "  %owns = load i8, ptr %ownsp" & vbLf
    Text = Text & "  %lasttextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_TEXT) & vbLf
    Text = Text & "  %lasttext = load i64, ptr %lasttextp" & vbLf
    Text = Text & "  %owned = icmp ne i8 %owns, 0" & vbLf
    Text = Text & "  %drop = select i1 %owned, i64 %lasttext, i64 0" & vbLf
    Text = Text & "  store i64 0, ptr %lasttextp" & vbLf
    Text = Text & "  store i8 0, ptr %ownsp" & vbLf
    Text = Text & "  call void @ube.string.free(ptr %ctx, i64 %drop, ptr " & ThreadFreeName & ")" & vbLf
    Text = Text & "  %waitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_WAITING) & vbLf
    Text = Text & "  %waiting = load i64, ptr %waitp" & vbLf
    Text = Text & "  store i64 0, ptr %waitp" & vbLf
    Text = Text & "  call void @ube.string.free(ptr %ctx, i64 %waiting, ptr " & ThreadFreeName & ")" & vbLf
  End If
  Text = Text & ThreadHookCalls & ThreadLastCalls
  'The block of the thread's Declare calls' stores (0.0.288, @ube.text.reset).
  Text = Text & "  call void @ube.text.blockend(ptr %ctx)" & vbLf
  Text = Text & "  %out = atomicrmw sub ptr @ube.threads.running, i64 1 seq_cst" & vbLf
  EmitThreadEnd = Text & "  ret void" & vbLf & "}" & vbLf
End Function

'Writes every procedure of a module (those written already are left); a class's hidden procedures of late
'binding only when the program calls members late (State.LateBinding).
Private Sub EmitAllProcedures(Unit As SourceUnit, State As EmitState)
  Dim Node As Long

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If State.LateBinding Or Not IsLateHelper(Unit, Node) Then EmitModuleProcedure Unit, State, Node
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Sub

'Starts the IR of one module (State): its variables and the Static ones of its procedures, which live as long
'as the program and start at 0, and its strings in quotes. Its procedures follow (EmitModuleProcedure).
Private Sub StartModule(Unit As SourceUnit, State As EmitState)
  Dim Node As Long
  Dim Statement As Long

  ReDim State.Lines(0 To 63) As String
  ReDim State.Values(0 To Unit.NodeCount) As String
  ReDim State.Places(0 To Unit.NodeCount) As String
  ReDim State.Emitted(0 To Unit.NodeCount) As Boolean
  ReDim State.ReferUnits(1 To 16) As Long
  ReDim State.ReferNodes(1 To 16) As Long
  ReDim State.DepthNames(1 To 16) As String
  ReDim State.DepthOwn(1 To 16) As Long
  ReDim State.DepthSlack(1 To 16) As Long
  ReDim State.DepthWrite(1 To 16) As Long
  ReDim State.EdgeCallers(1 To 16) As String
  ReDim State.EdgeCallees(1 To 16) As String
  ReDim State.EdgeRooms(1 To 16) As Long
  ReDim State.EdgeNames(1 To 16) As String
  ReDim State.DepthRaises(1 To 16) As Boolean
  ReDim State.DepthFrees(1 To 16) As String
  ReDim State.RaiseCallees(1 To 16) As String
  ReDim State.RaiseNames(1 To 16) As String
  ReDim State.DepthTouches(1 To 16) As Boolean
  ReDim State.DepthCalls(1 To 16) As String
  ReDim State.TouchCallees(1 To 16) As String
  ReDim State.TouchNames(1 To 16) As String
  State.RecordsErrors = ((Unit.FirstLibrary = 0) Or (Unit.Index < Unit.FirstLibrary))
  State.FirstLibrary = Unit.FirstLibrary
  State.Unrecorded = " "
  State.RecordTypes = " "
  State.TakeTypes = " "
  State.Callbacks = " "
  State.ArrayCopies = " "
  State.ArrayTemps = " "
  'The module's variables, and the Static ones of its procedures, live as long as the program and start at 0;
  'a class's variables and the Static ones of its procedures are the fields of each of its objects instead.
  'A class of the library waits until something uses it (EmitProgram, ReferClass).
  If Unit.IsClass Then
    If ((Unit.FirstLibrary = 0) Or (Unit.Index < Unit.FirstLibrary)) Then EmitClassRoutines Unit, State
  End If
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_DIM) And (Not Unit.IsClass)) Then
      EmitLastingVariable Unit, State, Node
    ElseIf (((Unit.Nodes(Node).Kind = NODE_SUB) Or (Unit.Nodes(Node).Kind = NODE_FUNCTION)) And (Not Unit.IsClass)) Then
      Statement = Unit.Nodes(Node).FirstChild
      Do While (Statement <> 0)
        If (Unit.Nodes(Statement).Kind = NODE_DIM) Then
          If (Unit.Nodes(Statement).Link = VARIABLE_STATIC) Then EmitLastingVariable Unit, State, Statement
        End If
        Statement = NextInSource(Unit, Statement, Node)
      Loop
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  State.ThreadPlaces = PerThreadPlaces(Unit)
  EmitStringConstants Unit, State
End Sub

'Returns the lines that make the place of each PerThread variable (T43) a module sees, its own and the Public
'ones of other modules it uses (their copies under its NODE_FOREIGNs): %pt<node>, at its offset in the thread's
'context (modCheck LayoutPerThread). Every procedure starts with them (EmitProcedure); LLVM drops those it does
'not use.
Private Function PerThreadPlaces(Unit As SourceUnit) As String
  Dim Node As Long
  Dim Group As Long
  Dim Text As String

  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If (Unit.Nodes(Node).PerThread <> 0) Then Text = Text & vbLf & "  %pt" & CStr(Node) & " = getelementptr i8, ptr %ctx, i64 " & CStr(Unit.Nodes(Node).PerThread)
    ElseIf (Unit.Nodes(Node).Kind = NODE_FOREIGN) Then
      Group = Unit.Nodes(Node).FirstChild
      Do While (Group <> 0)
        If (Unit.Nodes(Group).Kind = NODE_DIM) Then
          If (Unit.Nodes(Group).PerThread <> 0) Then Text = Text & vbLf & "  %pt" & CStr(Group) & " = getelementptr i8, ptr %ctx, i64 " & CStr(Unit.Nodes(Group).PerThread)
        End If
        Group = Unit.Nodes(Group).NextSibling
      Loop
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If (Len(Text) > 0) Then PerThreadPlaces = Mid$(Text, 2)
End Function

'Writes one procedure of a module (Node; nothing for a node that is no procedure or is written already).
Private Sub EmitModuleProcedure(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim First As Long
  Dim Depths As Long
  Dim Frees As String
  Dim Lines As Long

  If ((Unit.Nodes(Node).Kind <> NODE_SUB) And (Unit.Nodes(Node).Kind <> NODE_FUNCTION)) Then Exit Sub
  If State.Emitted(Node) Then Exit Sub
  If (Unit.Nodes(Node).Body <> 0) Then
    If Not ReadLibraryProcedure(Unit, State, Node) Then Exit Sub
  End If
  State.Emitted(Node) = True
  AddLine State, ""
  First = State.Count
  Depths = State.DepthCount
  State.SetsRaising = False
  EmitProcedure Unit, State, Node, TokenIs(Unit, Unit.Nodes(Node).Extra, "main")
  DropUnusedExits State, First
  'The size of its IR as it was before an error exit called @ube.seterror (one line for five: SetErrorCalls)
  'and before LastError was recorded (Err.Raise's line of its own and the raised exit's one line for two:
  'RecordCalls), which is what StackSlack and LARGE_BODY were measured with.
  Lines = ((State.Count - First) + (4 * SetErrorCalls(State, First)) - RecordCalls(State, First))
  If (State.DepthCount > Depths) Then
    State.DepthSlack(State.DepthCount) = StackSlack(Lines)
    Frees = " "
    State.DepthRaises(State.DepthCount) = (State.SetsRaising Or CallsMayRaise(State, First, State.Count, False, Frees))
    State.DepthFrees(State.DepthCount) = Frees
    Frees = " "
    State.DepthTouches(State.DepthCount) = CallsMayTouch(State, First, State.Count, Frees)
    State.DepthCalls(State.DepthCount) = Frees
    'A DLL runs the program's code only through an entry AddressOf gave it (on its thread or another), so a
    'Declare's call may change an array's block only when the program has one (StackDepths: CallbackNames). The
    'library's own DLLs (HeapFree, WriteFile, memmove) take no callback and never see the program's arrays.
    If (Unit.Nodes(Node).LastChild <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Node).LastChild).Kind = NODE_LIBRARY) Then
        State.DepthTouches(State.DepthCount) = False
        State.DepthCalls(State.DepthCount) = " "
        If State.RecordsErrors Then State.DepthCalls(State.DepthCount) = DLL_CALLS
      End If
    End If
  End If
  If (Lines > LARGE_BODY) Then
    If ((Left$(State.Lines(First), 16) = "define internal ") And (Right$(State.Lines(First), 2) = " {") And (InStr(State.Lines(First), " noinline {") = 0)) Then
      State.Lines(First) = Left$(State.Lines(First), Len(State.Lines(First)) - 2) & " noinline {"
    End If
  End If
End Sub

'Reads and checks the statements of a library procedure (Node) that waited until the program needs it (modCheck:
'CheckLibraryBody), now that the IR calls it, and writes what StartModule writes for a module's procedures:
'its Static variables and its strings in quotes. The unit gets new nodes, so the State's lists grow with it.
'Returns False after noting the unit in FailedUnit (its error is recorded there), unless an earlier fault is noted already:
'the first fault is the one reported.
Private Function ReadLibraryProcedure(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As Boolean
  Dim Statement As Long

  If Not CheckLibraryBody(Unit, Node) Then
    If (FailedUnit = 0) Then FailedUnit = Unit.Index
    Exit Function
  End If
  If (HasLateCalls(Unit) And Not State.LateBinding) Then
    'Late binding decides what every class writes before any procedure is (EmitProgram); the library's
    'modules do not call members late.
    SetErrorAt Unit, Unit.Nodes(Node).Extra, "Internal error in UBE: " & TokenText(Unit, Unit.Nodes(Node).Extra) & " of the library calls a member late, which a library module cannot do."
    If (FailedUnit = 0) Then FailedUnit = Unit.Index
    Exit Function
  End If
  If (UBound(State.Emitted) < Unit.NodeCount) Then
    ReDim Preserve State.Values(0 To Unit.NodeCount) As String
    ReDim Preserve State.Places(0 To Unit.NodeCount) As String
    ReDim Preserve State.Emitted(0 To Unit.NodeCount) As Boolean
  End If
  If Not Unit.IsClass Then
    Statement = Unit.Nodes(Node).FirstChild
    Do While (Statement <> 0)
      If (Unit.Nodes(Statement).Kind = NODE_DIM) Then
        If (Unit.Nodes(Statement).Link = VARIABLE_STATIC) Then EmitLastingVariable Unit, State, Statement
      End If
      Statement = NextInSource(Unit, Statement, Node)
    Loop
  End If
  EmitStringConstants Unit, State
  ReadLibraryProcedure = True
End Function

'Returns the unit where reading or checking a library procedure's statements failed while EmitProgram wrote
'the IR (its error is recorded there), else 0.
Public Function EmitFailedUnit() As Long
  EmitFailedUnit = FailedUnit
End Function

'Ends the IR of one module: the copy routines of the arrays and records its procedures used. Returns all of
'its IR, and sets UsesDivide and UsesMemory when it needs those routines.
Private Function FinishModule(Unit As SourceUnit, State As EmitState, ByRef UsesDivide As Boolean, ByRef UsesMemory As Boolean) As String
  Dim First As Long

  First = State.Count
  EmitLateCallers Unit, State
  EmitArrayCopyRoutines Unit, State
  'Before the records' routines: the release of an array of records notes its Type's (RecordRoutine).
  EmitArrayTempRoutines Unit, State
  EmitRecordRoutines Unit, State
  EmitCallbackEntries Unit, State
  DropUnusedExits State, First
  If State.UsesDivide Then UsesDivide = True
  If State.UsesMemory Then UsesMemory = True
  If (State.Count = 0) Then Exit Function
  ReDim Preserve State.Lines(0 To (State.Count - 1)) As String
  FinishModule = Join(State.Lines, vbLf) & vbLf
End Function

'Writes the memory of a variable that lives as long as the program (a module's, or a Static one of a
'procedure), all 0. A PerThread one (T43) lives in each thread's context instead (PerThreadPlaces).
Private Sub EmitLastingVariable(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  If (Unit.Nodes(Node).PerThread <> 0) Then
    Exit Sub
  ElseIf (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
    'A dynamic array: the address of its block, null until ReDim (EmitArrayRoutines).
    AddLine State, VariableName(Unit, Node) & " = internal global ptr null, align 8"
  ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
    AddLine State, VariableName(Unit, Node) & " = internal global " & ArrayIRType(Unit, Node) & " zeroinitializer, align 16"
  ElseIf (Unit.Nodes(Node).Flags = TYPE_RECORD) Then
    AddLine State, VariableName(Unit, Node) & " = internal global " & RecordIRType(Unit, Unit.Nodes(Node).Record) & " zeroinitializer, align 8"
  Else
    AddLine State, VariableName(Unit, Node) & " = internal global " & IRType(Unit.Nodes(Node).Flags) & " " & ZeroOf(Unit.Nodes(Node).Flags)
  End If
End Sub

'Gets the module ready for its strings in quotes and String constants (StringsDone; WriteStringData writes each when
'the IR first uses it), and writes the texts & gives a Boolean when the module joins one. Each node is looked at once:
'those the unit got since the last time (the statements of a library procedure read when needed) are next.
Private Sub EmitStringConstants(Unit As SourceUnit, State As EmitState)
  Dim Node As Long
  Dim HasConcat As Boolean

  If (State.StringsUpTo = 0) Then
    ReDim State.StringsDone(0 To Unit.NodeCount) As Boolean
  ElseIf (UBound(State.StringsDone) < Unit.NodeCount) Then
    ReDim Preserve State.StringsDone(0 To Unit.NodeCount) As Boolean
  End If
  For Node = (State.StringsUpTo + 1) To Unit.NodeCount
    If (Unit.Nodes(Node).Kind = NODE_CONCAT) Then HasConcat = True
    If ((Unit.Nodes(Node).Kind = NODE_ASSIGNMENT) Or (Unit.Nodes(Node).Kind = NODE_ARGUMENT)) And (Unit.Nodes(Node).Size = CONVERT_BOOLEAN_TO_STRING) Then HasConcat = True
  Next Node
  State.StringsUpTo = Unit.NodeCount
  If (HasConcat And Not State.BooleanTexts) Then
    State.BooleanTexts = True
    'What & writes for a Boolean (BooleanStringName).
    AddLine State, BooleanStringName(Unit, True) & " = private unnamed_addr constant <{ i64, [5 x i16] }> <{ i64 4, [5 x i16] [i16 84, i16 114, i16 117, i16 101, i16 0] }>, align 8"
    AddLine State, BooleanStringName(Unit, False) & " = private unnamed_addr constant <{ i64, [6 x i16] }> <{ i64 5, [6 x i16] [i16 70, i16 97, i16 108, i16 115, i16 101, i16 0] }>, align 8"
  End If
End Sub

'Writes the memory of a string in quotes or a String constant (Constant: its NODE_STRING or NODE_CONST) the first time
'the IR uses it, as a constant laid out like a String's memory (std-lib\Strings.bas): the number of its UTF-16
'characters (i64), then the characters and a 0 (AddStringData). A String's value is the address of the characters
'(@m<unit>.s<node>, 8 bytes in). Written when used, not for every one the module has (until 0.0.295), so a constant that
'only makes others (K2 = K1 & K1) adds nothing to the program (T45 item 9). Without memory for it, on any other run-time
'error, and when a Windows program would pass its limit (AddStringData), records the error and sets FailedUnit
'(EmitExpressionPart, which calls it, has no handler: an error goes up one level only in the self-built compiler).
Private Sub WriteStringData(Unit As SourceUnit, State As EmitState, ByVal Constant As Long)
  Dim Units() As Long
  Dim Count As Long
  Dim Index As Long
  Dim Text As String
  Dim Title As String
  Dim Fault As Long
  Dim Description As String
  Dim HomeUnit As Long
  Dim HomeNode As Long

  On Error GoTo Failed
  'After the first fault nothing more is written: the program is not made, and its message stays the first one's.
  If (FailedUnit <> 0) Then Exit Sub
  Title = "a string of the program"
  If (Constant > UBound(State.StringsDone)) Then ReDim Preserve State.StringsDone(0 To Unit.NodeCount) As Boolean
  If State.StringsDone(Constant) Then Exit Sub
  State.StringsDone(Constant) = True
  'Once for the whole program: a copy of another module's constant uses the original's data (StringConstantName).
  Call StringDataHome(Unit, Constant, HomeUnit, HomeNode)
  If StringDataSeen(HomeUnit, HomeNode) Then Exit Sub
  'What a message calls it.
  If (Unit.Nodes(Constant).Kind = NODE_STRING) Then
    Title = "the string in quotes in line " & CStr(Unit.Tokens(Unit.Nodes(Constant).Token).Line)
  ElseIf (Unit.Nodes(Unit.Nodes(Constant).Parent).Kind = NODE_DIM) Then
    Title = "the default of " & TokenText(Unit, Unit.Nodes(Constant).Token)
  Else
    Title = TokenText(Unit, Unit.Nodes(Constant).Token)
  End If
  If (Unit.Nodes(Constant).Kind = NODE_STRING) Then
    'A string in quotes: "$" and its characters, as a constant's value is.
    Count = StringUnits(Unit, Unit.Nodes(Constant).Token, Units)
    Text = String$((Count + 1), 0)
    Mid$(Text, 1, 1) = "$"
    For Index = 0 To (Count - 1)
      Mid$(Text, (Index + 2), 1) = ChrW$(Units(Index))
    Next Index
    Fault = AddStringData(StringConstantName(Unit, Constant), Title, Text, 0, 0, Description)
  Else
    Count = (Len(Unit.Nodes(Constant).Value) - 1)
    Fault = AddStringData(StringConstantName(Unit, Constant), Title, Unit.Nodes(Constant).Value, Unit.Index, Constant, Description)
  End If
  If (Fault = 0) Then Exit Sub
  If (Fault = -1) Then
    NoteStringFault Unit, Constant, "A Windows program cannot be 2 GB or more, and " & Title & " (" & CStr(Count) & _
      " characters, 2 bytes each) would make this one that large: Windows does not start such a program (a Linux program can hold it)."
  Else
    NoteStringFault Unit, Constant, CaughtErrorText(Fault, Description, "write " & Title & " (" & CStr(Count) & " characters) into the program")
  End If
  Exit Sub

Failed:
  NoteStringFault Unit, Constant, CaughtErrorText(Err.Number, Err.Description, "write " & Title & " (" & CStr(Count) & " characters) into the program")
End Sub

'Notes the error Text of WriteStringData at Constant and sets FailedUnit (Unit). For a copy of a String constant or of
'an Optional default of another module (under its NODE_FOREIGN or NODE_CLASS: CopyDeclarations) it is kept for
'PlaceStringFault, which records it at the original in that module (the copy's token has the original's line and
'column); else it is recorded here. Only the first fault counts: once FailedUnit is set, a later one is not noted (it
'would replace the message of the string that really failed). Has no handler: SetErrorAt and the walk up the tree
'raise none.
Private Sub NoteStringFault(Unit As SourceUnit, ByVal Constant As Long, ByVal Text As String)
  Dim Node As Long
  Dim Steps As Long

  If (FailedUnit <> 0) Then Exit Sub
  FailedUnit = Unit.Index
  If (Unit.Nodes(Constant).Kind = NODE_CONST) Then
    'Up to the group under the module's root: a copy's group names the module of the original (Flags).
    Node = Unit.Nodes(Constant).Parent
    Do While ((Node > 0) And (Node <= Unit.NodeCount) And (Steps < 8))
      If (Unit.Nodes(Node).Parent = Unit.Root) Then
        If ((Unit.Nodes(Node).Kind = NODE_FOREIGN) Or (Unit.Nodes(Node).Kind = NODE_CLASS)) Then
          If ((Unit.Nodes(Node).Flags > 0) And (Unit.Nodes(Constant).Origin > 0)) Then
            StringFaultUnit = Unit.Nodes(Node).Flags
            StringFaultCopyUnit = Unit.Index
            StringFaultNode = Unit.Nodes(Constant).Origin
            StringFaultToken = Unit.Nodes(Constant).Token
            StringFaultText = Text
            Exit Sub
          End If
        End If
        Exit Do
      End If
      Node = Unit.Nodes(Node).Parent
      Steps = (Steps + 1)
    Loop
  End If
  SetErrorAt Unit, Unit.Nodes(Constant).Token, Text
End Sub

'Records the error NoteStringFault kept for a copy (StringFaultUnit) at the String constant or Optional default in its
'own module, and returns that module; Failed (EmitFailedUnit) when none was kept, its error recorded already. Should the
'original not be found, the error goes to the copy in its own module (StringFaultCopyUnit), which is Failed (only the
'first fault is noted). modCompiler calls it before it reports the error.
Public Function PlaceStringFault(Units() As SourceUnit, ByVal Count As Long, ByVal Failed As Long) As Long
  Dim Place As Long

  PlaceStringFault = Failed
  If (StringFaultUnit = 0) Then Exit Function
  Place = StringFaultUnit
  StringFaultUnit = 0
  If ((Place >= 1) And (Place <= Count)) Then
    If ((StringFaultNode >= 1) And (StringFaultNode <= Units(Place).NodeCount)) Then
      SetErrorAt Units(Place), Units(Place).Nodes(StringFaultNode).Token, StringFaultText
      StringFaultText = ""
      PlaceStringFault = Place
      Exit Function
    End If
  End If
  Place = Failed
  If ((StringFaultCopyUnit >= 1) And (StringFaultCopyUnit <= Count)) Then Place = StringFaultCopyUnit
  SetErrorAt Units(Place), StringFaultToken, StringFaultText
  StringFaultText = ""
  PlaceStringFault = Place
End Function

'Returns the value to give a DLL for a String's address (Value, an i64): the shared empty text becomes an empty
'text of the call's own (a zeroed 16-byte place of the procedure: its length 0, then a 0), so what a DLL writes into
'it, past its end too, reaches no other String (T45 item 8, 0.0.287); any other address goes as it is.
Private Function EmitOwnEmptyText(State As EmitState, ByVal Value As String) As String
  Dim Name As String

  Name = NewTemp(State)
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Name & ".fe = alloca [2 x i64], align 8"
  AddFrame State, 16
  AddLine State, "  store i64 0, ptr " & Name & ".fe"
  AddLine State, "  " & Name & ".ft = getelementptr i8, ptr " & Name & ".fe, i64 8"
  AddLine State, "  store i64 0, ptr " & Name & ".ft"
  AddLine State, "  " & Name & ".fi = ptrtoint ptr " & Name & ".ft to i64"
  AddLine State, "  " & Name & ".e = getelementptr i8, ptr @ube.emptytext, i64 8"
  AddLine State, "  " & Name & ".ei = ptrtoint ptr " & Name & ".e to i64"
  AddLine State, "  " & Name & ".is = icmp eq i64 " & Value & ", " & Name & ".ei"
  AddLine State, "  " & Name & " = select i1 " & Name & ".is, i64 " & Name & ".fi, i64 " & Value
  EmitOwnEmptyText = Name
End Function

'Tells whether a call of a DLL's procedure (CallNode) may give the DLL the shared empty text or its address, which
'it could write into, so that the text is checked after the call (EmitCall; T45 item 8, 0.0.287): an argument for a
'Variant, a record, an array, a ParamArray or As Any, or a whole number passed ByVal (it may be a StrPtr). A String
'itself goes as an empty text of the call's own (EmitOwnEmptyText). The library's own calls are not checked: they
'give a DLL no String's characters to write into past its length (memory blocks, handles, sizes and text to read).
Private Function MayGiveEmptyText(Unit As SourceUnit, ByVal CallNode As Long) As Boolean
  Dim Argument As Long
  Dim Parameter As Long
  Dim TypeCode As Long

  If (Unit.FirstLibrary <> 0) Then
    If (Unit.Index >= Unit.FirstLibrary) Then Exit Function
  End If
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Kind = NODE_ARGUMENT) Then
      Parameter = Unit.Nodes(Argument).Link
      If (Parameter = 0) Then
        MayGiveEmptyText = True
      ElseIf IsParamArrayArgument(Unit, Argument) Then
        MayGiveEmptyText = True
      Else
        TypeCode = Unit.Nodes(Parameter).Flags
        If ((Unit.Nodes(Parameter).Bounds <> 0) Or (TypeCode = TYPE_RECORD) Or (Unit.Nodes(Parameter).Length = PASSED_AS_ANY)) Then MayGiveEmptyText = True
        If (Unit.Nodes(Parameter).Link = PARAMETER_BYVAL) Then
          If ((TypeCode = TYPE_LONGPTR) Or (TypeCode = TYPE_LONGLONG) Or (TypeCode = TYPE_LONG)) Then MayGiveEmptyText = True
        End If
      End If
      If MayGiveEmptyText Then Exit Function
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Function

'Writes the value of the empty text (@ube.emptytext, 8 bytes in: T45 item 8, 0.0.287) and returns its name.
Private Function EmitEmptyText(State As EmitState) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".p = getelementptr i8, ptr @ube.emptytext, i64 8"
  AddLine State, "  " & Name & " = ptrtoint ptr " & Name & ".p to i64"
  EmitEmptyText = Name
End Function

'Returns the IR name of the memory of a string in quotes or a String constant (WriteStringData): @m<unit>.s<node> of the
'module that declares it, also for a copy of another module's constant or Optional default (StringDataHome), so the
'whole program has one copy of its data, whichever modules use it.
Private Function StringConstantName(Unit As SourceUnit, ByVal Node As Long) As String
  Dim HomeUnit As Long
  Dim HomeNode As Long

  Call StringDataHome(Unit, Node, HomeUnit, HomeNode)
  StringConstantName = "@m" & CStr(HomeUnit) & ".s" & CStr(HomeNode)
End Function

'Finds where the data of a string in quotes or a String constant (Node) belongs: HomeUnit and HomeNode are the unit and
'node of the constant itself, and for a copy of a Public constant or an Optional default of another module (under
'its NODE_FOREIGN or NODE_CLASS: CopyDeclarations, which sets the copy's Origin to the node there) those of the
'original. Tells whether it is such a copy. Has no handler: it only reads the tree.
Private Function StringDataHome(Unit As SourceUnit, ByVal Node As Long, ByRef HomeUnit As Long, ByRef HomeNode As Long) As Boolean
  Dim Group As Long
  Dim Steps As Long

  HomeUnit = Unit.Index
  HomeNode = Node
  If (Unit.Nodes(Node).Kind <> NODE_CONST) Then Exit Function
  If (Unit.Nodes(Node).Origin <= 0) Then Exit Function
  'Up to the group under the module's root (a module's own constant that waited for another has an Origin too, but is
  'under no such group).
  Group = Unit.Nodes(Node).Parent
  Do While ((Group > 0) And (Group <= Unit.NodeCount) And (Steps < 8))
    If (Unit.Nodes(Group).Parent = Unit.Root) Then
      If ((Unit.Nodes(Group).Kind = NODE_FOREIGN) Or (Unit.Nodes(Group).Kind = NODE_CLASS)) Then
        If (Unit.Nodes(Group).Flags > 0) Then
          HomeUnit = Unit.Nodes(Group).Flags
          HomeNode = Unit.Nodes(Node).Origin
          StringDataHome = True
        End If
      End If
      Exit Function
    End If
    Group = Unit.Nodes(Group).Parent
    Steps = (Steps + 1)
  Loop
End Function

'Tells whether the data of the string at HomeUnit and HomeNode (StringDataHome) is in the program already, and notes
'that it is now (StringDataWritten): a constant's data is written once for the whole program, by the first module
'that uses it. Without memory for the note: error 7 or 14 (WriteStringData's handler catches it).
Private Function StringDataSeen(ByVal HomeUnit As Long, ByVal HomeNode As Long) As Boolean
  If (HomeUnit > UBound(StringDataWritten)) Then ReDim Preserve StringDataWritten(0 To (HomeUnit + 8)) As String
  If (HomeNode > Len(StringDataWritten(HomeUnit))) Then
    StringDataWritten(HomeUnit) = StringDataWritten(HomeUnit) & String$(((HomeNode - Len(StringDataWritten(HomeUnit))) + 1024), "0")
  End If
  If (Mid$(StringDataWritten(HomeUnit), HomeNode, 1) = "1") Then
    StringDataSeen = True
    Exit Function
  End If
  Mid$(StringDataWritten(HomeUnit), HomeNode, 1) = "1"
End Function

'Sets a lower limit than 2 GB for a Windows program's strings (WindowsStringsLimit): the compiler's -windows-strings-limit,
'for the tests. 0 or more than WINDOWS_PROGRAM_LIMIT: that limit.
Public Sub SetWindowsStringsLimit(ByVal Bytes As Double)
  WindowsStringsLimit = Bytes
End Sub

'Starts the program's String data (StringData, the Stream lists) empty, and the texts of its bytes (ByteTexts,
'UnitTexts).
Private Sub StartStringData()
  Dim Code As Long

  ReDim StringData(0 To 63) As String
  StringDataCount = 0
  StringDataBytes = 0
  ReDim StringDataWritten(0 To 7) As String
  SmallStringBytes = 0
  SmallStringsFull = False
  ClearStreamedStrings
  ReDim ByteTexts(0 To 255) As String
  ReDim UnitTexts(0 To 255) As String
  For Code = 0 To 255
    If ((Code >= 32) And (Code <= 126) And (Code <> 34) And (Code <> 92)) Then
      ByteTexts(Code) = ChrW$(Code)
    Else
      ByteTexts(Code) = "\" & Right$("0" & Hex$(Code), 2)
    End If
    UnitTexts(Code) = ByteTexts(Code) & "\00"
  Next Code
End Sub

'Empties the Stream lists (StartStringData; WriteStreamedStrings when it is done), so nothing of one program is left
'for the next.
Public Sub ClearStreamedStrings()
  ReDim StreamNames(0 To 7) As String
  ReDim StreamTitles(0 To 7) As String
  ReDim StreamTexts(0 To 7) As String
  ReDim StreamUnits(0 To 7) As Long
  ReDim StreamNodes(0 To 7) As Long
  ReDim StreamLarge(0 To 7) As Boolean
  StreamCount = 0
End Sub

'Adds the constant Name of a String's memory for the characters of Text from its second on (Text: "$" and the
'characters, as a constant's value is): its number of characters (i64), then the characters' UTF-16 bytes and a 0. One
'of fewer than INCBIN_STRING characters is LLVM's c"..." text (StringDataText), a part of StringData; a longer one goes
'as raw bytes into strings.bin, which the assembler takes in (WriteStreamedStrings, 0.0.296; 0.0.295 wrote its text into
'the IR's file, which passed clang's limit of 2^31 bytes at about 530 MB of String data). For a constant (UnitIndex and Node; 0 for a string in
'quotes) its value is moved there from its node once the IR is done (TakeStringData), else Text is kept. Returns 0;
'-1 when the program is for Windows and its strings would make it 2 GB or more (WINDOWS_PROGRAM_LIMIT: certain never
'to start, so refused; or WindowsStringsLimit); or the number of a run-time error (without memory: 7 or 14), with its
'Description. On Linux it counts the short ones' bytes (SmallStringBytes).
Private Function AddStringData(ByVal Name As String, ByVal Title As String, Text As String, ByVal UnitIndex As Long, ByVal Node As Long, _
  ByRef Description As String) As Long
  Dim Piece As String
  Dim Last As Boolean
  Dim Fault As Long
  Dim Bytes As Double
  Dim Limit As Double

  On Error GoTo Failed
  'Its bytes: the length (8), 2 a character and the 0 after them.
  Bytes = ((2# * CDbl(Len(Text) - 1)) + 10#)
  StringDataBytes = (StringDataBytes + Bytes)
  Limit = WINDOWS_PROGRAM_LIMIT
  If ((WindowsStringsLimit > 0) And (WindowsStringsLimit < Limit)) Then Limit = WindowsStringsLimit
  If ((EmitTarget = TARGET_WINDOWS) And (StringDataBytes >= Limit)) Then
    AddStringData = -1
    Exit Function
  End If
  If ((EmitTarget = TARGET_LINUX) And ((Len(Text) - 1) < LARGE_STRING) And Not SmallStringsFull) Then
    'Small data while the short ones stay below LINUX_SMALL_STRINGS in all; from then on large (StringDataText).
    If ((SmallStringBytes + Bytes) > LINUX_SMALL_STRINGS) Then SmallStringsFull = True Else SmallStringBytes = (SmallStringBytes + Bytes)
  End If
  If ((Len(Text) - 1) < INCBIN_STRING) Then
    'One piece: the opening, the piece and the end in one part.
    Piece = StringDataText(Name, Text, 0, Last, Fault, Description)
    If (Fault = 0) Then Piece = Piece & StringDataText(Name, Text, 1, Last, Fault, Description)
    If (Fault <> 0) Then
      AddStringData = Fault
      Exit Function
    End If
    If (StringDataCount > UBound(StringData)) Then ReDim Preserve StringData(0 To (StringDataCount * 2&)) As String
    StringData(StringDataCount) = Piece
    StringDataCount = (StringDataCount + 1)
  Else
    If (StreamCount > UBound(StreamNames)) Then
      ReDim Preserve StreamNames(0 To (StreamCount * 2&)) As String
      ReDim Preserve StreamTitles(0 To (StreamCount * 2&)) As String
      ReDim Preserve StreamTexts(0 To (StreamCount * 2&)) As String
      ReDim Preserve StreamUnits(0 To (StreamCount * 2&)) As Long
      ReDim Preserve StreamNodes(0 To (StreamCount * 2&)) As Long
      ReDim Preserve StreamLarge(0 To (StreamCount * 2&)) As Boolean
    End If
    StreamNames(StreamCount) = Name
    StreamTitles(StreamCount) = Title
    StreamUnits(StreamCount) = UnitIndex
    StreamNodes(StreamCount) = Node
    StreamLarge(StreamCount) = ((EmitTarget = TARGET_LINUX) And (((Len(Text) - 1) >= LARGE_STRING) Or SmallStringsFull))
    If (UnitIndex = 0) Then StreamTexts(StreamCount) = Text
    StreamCount = (StreamCount + 1)
  End If
  Exit Function

Failed:
  'Without memory (VB6's run time: error 7, or 14 for a String; UBE's library: 7), or any other run-time error: its
  'number, which WriteStringData reports.
  AddStringData = Err.Number
  Description = Err.Description
End Function

'Returns a part of the IR of the String constant Name whose value is Text (AddStringData): Piece 0 its opening (the
'name, the type with one array per piece, and the number of characters), Piece 1 on the pieces of its characters, the
'last with the 0 after them and the end (Last is True then); on Linux a long one is large data (LARGE_STRING), and every
'one once the short ones would pass LINUX_SMALL_STRINGS (SmallStringsFull). On a
'run-time error (without memory: 7 or 14) "", with its number in Fault (else 0) and its Description: the callers have
'their own messages for it (an error goes up one level only in the self-built compiler).
Private Function StringDataText(ByVal Name As String, Text As String, ByVal Piece As Long, ByRef Last As Boolean, ByRef Fault As Long, _
  ByRef Description As String) As String
  Dim Count As Long
  Dim Pieces As Long
  Dim Index As Long
  Dim First As Long
  Dim Length As Long
  Dim Size As Long
  Dim Bytes() As Byte
  Dim Part As String
  Dim Head As String
  Dim Position As Long

  On Error GoTo Failed
  Fault = 0
  Count = (Len(Text) - 1)
  'The characters and the 0 after them, in pieces: (Count + 1) / STRING_PIECE rounded up, written so that it cannot
  'pass a Long (Count is at most 2147483642: modCheck, MAX_CONSTANT_CHARACTERS).
  Pieces = ((Count \ STRING_PIECE) + 1)
  Last = (Piece = Pieces)
  If (Piece = 0) Then
    Part = "<{ i64"
    For Index = 1 To Pieces
      Length = STRING_PIECE
      If (Index = Pieces) Then Length = ((Count - ((Pieces - 1) * STRING_PIECE)) + 1)
      Part = Part & ", [" & CStr(Length * 2) & " x i8]"
    Next Index
    StringDataText = vbLf & Name & " = private unnamed_addr constant " & Part & " }> <{ i64 " & CStr(Count)
    Exit Function
  End If
  First = (((Piece - 1) * STRING_PIECE) + 1)
  Length = STRING_PIECE
  Size = (Length * 2)
  If Last Then
    'The last piece: its characters and the 0.
    Length = ((Count - First) + 1)
    Size = ((Length + 1) * 2)
  End If
  'Its bytes, each as ByteTexts writes it: 3 characters at most.
  Head = ", [" & CStr(Size) & " x i8] c"""
  Part = String$((Len(Head) + (Size * 3) + 48), 0)
  Mid$(Part, 1) = Head
  Position = (Len(Head) + 1)
  If (Length > 0) Then
    Bytes = Mid$(Text, (First + 1), Length)
    For Index = 0 To ((Length * 2) - 1) Step 2
      If (Bytes(Index + 1) = 0) Then
        Mid$(Part, Position) = UnitTexts(Bytes(Index))
        Position = (Position + Len(UnitTexts(Bytes(Index))))
      Else
        Mid$(Part, Position) = ByteTexts(Bytes(Index))
        Position = (Position + Len(ByteTexts(Bytes(Index))))
        Mid$(Part, Position) = ByteTexts(Bytes(Index + 1))
        Position = (Position + Len(ByteTexts(Bytes(Index + 1))))
      End If
    Next Index
  End If
  If Last Then
    Head = "\00\00"" }>, align 8"
    If ((EmitTarget = TARGET_LINUX) And ((Count >= LARGE_STRING) Or SmallStringsFull)) Then Head = Head & ", code_model ""large"""
    Mid$(Part, Position) = Head
    Position = (Position + Len(Head))
  Else
    Mid$(Part, Position) = """"
    Position = (Position + 1)
  End If
  StringDataText = Left$(Part, (Position - 1))
  If Last Then StringDataText = StringDataText & vbLf
  Exit Function

Failed:
  Fault = Err.Number
  Description = Err.Description
  StringDataText = ""
  Last = False
End Function

'Moves the program's String data (AddStringData) to the end of Parts, the parts of its IR, piece by piece, so the
'data is never twice in memory, and the values of the long constants (Units: the program's and the library's) from
'their nodes into the Stream list, which WriteStreamedStrings writes (modCompiler, after EmitProgram; the IR no longer
'needs them). Returns 0, or after a run-time error (without memory: 7 or 14) EXIT_CANNOT_RUN, or EXIT_INTERNAL_ERROR
'for any other, with the message in Problem.
Public Function TakeStringData(Parts() As String, Units() As SourceUnit, ByRef Problem As String) As Long
  Dim Last As Long
  Dim Index As Long
  Dim Title As String

  On Error GoTo Failed
  Title = "the program's strings"
  For Index = 0 To (StreamCount - 1)
    If (StreamUnits(Index) <> 0) Then
      Title = StreamTitles(Index)
      Title = Title & " (" & CStr(Len(Units(StreamUnits(Index)).Nodes(StreamNodes(Index)).Value) - 1) & " characters)"
      StreamTexts(Index) = Units(StreamUnits(Index)).Nodes(StreamNodes(Index)).Value
      Units(StreamUnits(Index)).Nodes(StreamNodes(Index)).Value = ""
      StreamUnits(Index) = 0
    End If
  Next Index
  Title = "the program's strings"
  If (StringDataCount > 0) Then
    Last = UBound(Parts)
    ReDim Preserve Parts(LBound(Parts) To (Last + StringDataCount)) As String
    For Index = 0 To (StringDataCount - 1)
      Parts(Last + 1 + Index) = StringData(Index)
      StringData(Index) = ""
    Next Index
    StringDataCount = 0
  End If
  Exit Function

Failed:
  Problem = CaughtErrorText(Err.Number, Err.Description, "write " & Title & " into the program")
  If ((Err.Number = 7) Or (Err.Number = 14)) Then TakeStringData = EXIT_CANNOT_RUN Else TakeStringData = EXIT_INTERNAL_ERROR
End Function

'Writes the long String constants (AddStringData) after the rest of the program's IR in the file Path (HostWriteTextParts
'wrote it), a few pieces at a time, then empties the Stream lists (ClearStreamedStrings). Returns 0, the system's error
'code, or minus the number of a run-time error (without memory: -7 or -14; also from HostAppendTextParts), with Title:
'what the message names then (WriteBuildFile), and FilePath: the file that failed (strings.bin or Path).
Public Function WriteStreamedStrings(ByVal Path As String, ByRef Title As String, ByRef FilePath As String) As Long
  Dim Parts() As String
  Dim Bytes() As Byte
  Dim BinaryPath As String
  Dim Index As Long
  Dim Count As Long
  Dim First As Long
  Dim Length As Long
  Dim Offset As Double
  Dim Size As Double
  Dim Section As String
  Dim Symbol As String

  On Error GoTo Failed
  If (StreamCount = 0) Then Exit Function
  'strings.bin beside the IR's file (Path ends in program.ll).
  BinaryPath = Left$(Path, (Len(Path) - Len("program.ll"))) & "strings.bin"
  HostDeleteFile BinaryPath
  ReDim Parts(0 To 0) As String
  For Index = 0 To (StreamCount - 1)
    Title = StreamTitles(Index)
    Count = (Len(StreamTexts(Index)) - 1)
    Title = Title & " (" & CStr(Count) & " characters)"
    'Its characters' bytes, BINARY_PIECE characters at a time.
    First = 1
    Do While (First <= Count)
      Length = ((Count - First) + 1)
      If (Length > BINARY_PIECE) Then Length = BINARY_PIECE
      Bytes = Mid$(StreamTexts(Index), (First + 1), Length)
      WriteStreamedStrings = HostAppendFile(BinaryPath, Bytes, (Length * 2))
      If (WriteStreamedStrings <> 0) Then
        FilePath = BinaryPath
        ClearStreamedStrings
        Exit Function
      End If
      First = (First + Length)
    Loop
    Size = (2# * CDbl(Count))
    'Where it lies: its number of characters, its characters from strings.bin, then a 0, as a String's memory is
    '(StringDataText), aligned to 8; its IR name stands for it (a symbol of the assembler, without the @).
    If (EmitTarget = TARGET_WINDOWS) Then
      Section = ".section .rdata,\22dr\22"
    ElseIf StreamLarge(Index) Then
      Section = ".section .lrodata,\22al\22,@progbits"
    Else
      Section = ".section .rodata,\22a\22,@progbits"
    End If
    Symbol = Mid$(StreamNames(Index), 2)
    Parts(0) = vbLf & "module asm """ & Section & """" & vbLf & "module asm "".p2align 3""" & vbLf & "module asm "".globl " & Symbol & """" & vbLf & _
      "module asm """ & Symbol & ":""" & vbLf & "module asm "".quad " & CStr(Count) & """" & vbLf & _
      "module asm "".incbin \22strings.bin\22," & WholeDigits(Offset) & "," & WholeDigits(Size) & """" & vbLf & _
      "module asm "".short 0""" & vbLf & "module asm "".text""" & vbLf & StreamNames(Index) & " = external dso_local constant [0 x i8], align 8"
    If StreamLarge(Index) Then Parts(0) = Parts(0) & ", code_model ""large"""
    Parts(0) = Parts(0) & vbLf
    WriteStreamedStrings = HostAppendTextParts(Path, Parts)
    If (WriteStreamedStrings <> 0) Then
      ClearStreamedStrings
      Exit Function
    End If
    Offset = (Offset + Size)
    StreamTexts(Index) = ""
  Next Index
  ClearStreamedStrings
  Exit Function

Failed:
  WriteStreamedStrings = -Err.Number
  ClearStreamedStrings
End Function

'Returns a whole number (a Double that holds one, 0 or more) as its digits, without an exponent.
Private Function WholeDigits(ByVal Number As Double) As String
  Dim High As Double

  If (Number < 1000000000#) Then
    WholeDigits = CStr(CLng(Number))
    Exit Function
  End If
  High = Int(Number / 1000000000#)
  WholeDigits = CStr(CLng(High)) & Right$("00000000" & CStr(CLng(Number - (High * 1000000000#))), 9)
End Function

'Sets the program's name, which Err.Source gives for an error whose source the program did not give (owner,
'2026-12-18): Name= of its project, else the name of its project or source file without the extension
'(modCompiler). Set before EmitProgram.
Public Sub SetProgramName(ByVal Name As String)
  ProgramName = Name
End Sub

'Returns the IR every program needs once, before its modules: the LLVM functions it uses, and UBE's division
'routine when a module uses it.
Public Function EmitShared(ByVal UsesDivide As Boolean) As String
  Dim State As EmitState

  ReDim State.Lines(0 To 63) As String
  AddLine State, "declare {i64, i1} @llvm.sadd.with.overflow.i64(i64, i64)"
  AddLine State, "declare {i64, i1} @llvm.ssub.with.overflow.i64(i64, i64)"
  AddLine State, "declare {i64, i1} @llvm.smul.with.overflow.i64(i64, i64)"
  AddLine State, "declare {i128, i1} @llvm.sadd.with.overflow.i128(i128, i128)"
  AddLine State, "declare {i128, i1} @llvm.ssub.with.overflow.i128(i128, i128)"
  AddLine State, "declare {i128, i1} @llvm.smul.with.overflow.i128(i128, i128)"
  AddLine State, "declare ptr @llvm.frameaddress.p0(i32)"
  AddLine State, "declare double @llvm.fabs.f64(double)"
  AddLine State, "declare double @llvm.sqrt.f64(double)"
  AddLine State, "declare float @llvm.fabs.f32(float)"
  AddLine State, "declare double @llvm.copysign.f64(double, double)"
  AddLine State, "declare void @llvm.memset.p0.i64(ptr, i8, i64, i1)"
  AddLine State, "declare void @llvm.memmove.p0.p0.i64(ptr, ptr, i64, i1)"
  'How many threads run the program's code (T43): the main thread from the start, another while the system calls
  'the program on it (EmitCallbackEntries) or while it ends (@ube.thread.end). The collector runs only at 1.
  AddLine State, "@ube.threads.running = internal global i64 1, align 8"
  'The empty text (T45 item 8, 0.0.287): "" and every empty String an operation makes is the address 8 bytes in (its
  'length 0, then a 0; EmitEmptyText); vbNullString and a String never set are 0. The library never copies or
  'frees it (StringCopy, StringFree). It is writable: a DLL gets an empty text of the call's own instead
  '(EmitOwnEmptyText), and it is made whole again after a DLL call that may have got it (MayGiveEmptyText).
  'It has a 64-byte line of its own, so the threads' reads of it share no line with anything written.
  AddLine State, "@ube.emptytext = internal global [8 x i64] zeroinitializer, align 64"
  'The program's name as a String's constant (its length, then its characters and a 0), for Err.Source.
  If (Len(ProgramName) > 0) Then
    AddLine State, "@ube.program.name = private unnamed_addr constant <{ i64, [" & CStr(Len(ProgramName) + 1) & " x i16] }> <{ i64 " & _
      CStr(Len(ProgramName)) & ", [" & CStr(Len(ProgramName) + 1) & " x i16] [" & NameCharacters(ProgramName) & "] }>, align 8"
  End If
  EmitThreadRoutines State
  EmitStringFreeRoutine State
  EmitSetErrorRoutine State
  EmitLastErrorRoutines State
  If UsesDivide Then
    EmitDivideRoutine State
    EmitDivide128Routine State
  End If
  EmitArrayRoutines State
  EmitCurrencyRoutines State
  EmitLong128Routines State
  EmitObjectRoutines State
  EmitVariantArrayRoutines State
  EmitCollectorRoutines State
  EmitLateRoutine State
  ReDim Preserve State.Lines(0 To (State.Count - 1)) As String
  EmitShared = Join(State.Lines, vbLf) & vbLf
End Function

'Writes the conversions between a Long128 and a Double, without the C library calls LLVM would make of them.
'@ube.long128.todouble(v): a value that fits 64 bits converts with the processor; a larger one keeps its top 64
'bits with a 1 in the lowest when any bit below them is 1 (so the one rounding to 53 bits is the exact value's,
'half to even), converted and multiplied by 2 to the bits dropped (exact). @ube.long128.fromdouble(d): d is a
'whole Double from -2^127 to below 2^127 (EmitConvert rounds and checks it); below 2^63 the processor converts
'it, above it is its 53 bits shifted into place, with its sign.
Private Sub EmitLong128Routines(State As EmitState)
  AddLine State, ""
  AddLine State, "declare i128 @llvm.ctlz.i128(i128, i1)"
  AddLine State, "define internal double @ube.long128.todouble(i128 %v) {"
  AddLine State, "entry:"
  AddLine State, "  %small = trunc i128 %v to i64"
  AddLine State, "  %back = sext i64 %small to i128"
  AddLine State, "  %fits = icmp eq i128 %back, %v"
  AddLine State, "  br i1 %fits, label %direct, label %large"
  AddLine State, "direct:"
  AddLine State, "  %direct.value = sitofp i64 %small to double"
  AddLine State, "  ret double %direct.value"
  AddLine State, "large:"
  AddLine State, "  %negative = icmp slt i128 %v, 0"
  AddLine State, "  %minus = sub i128 0, %v"
  AddLine State, "  %size = select i1 %negative, i128 %minus, i128 %v"
  AddLine State, "  %zeros = call i128 @llvm.ctlz.i128(i128 %size, i1 true)"
  AddLine State, "  %dropped = sub i128 64, %zeros"
  AddLine State, "  %top.wide = lshr i128 %size, %dropped"
  AddLine State, "  %top = trunc i128 %top.wide to i64"
  AddLine State, "  %unit = shl i128 1, %dropped"
  AddLine State, "  %mask = sub i128 %unit, 1"
  AddLine State, "  %rest = and i128 %size, %mask"
  AddLine State, "  %sticky = icmp ne i128 %rest, 0"
  AddLine State, "  %sticky.bit = zext i1 %sticky to i64"
  AddLine State, "  %kept = or i64 %top, %sticky.bit"
  AddLine State, "  %kept.value = uitofp i64 %kept to double"
  AddLine State, "  %dropped.small = trunc i128 %dropped to i64"
  AddLine State, "  %scale.exponent = add i64 %dropped.small, 1023"
  AddLine State, "  %scale.bits = shl i64 %scale.exponent, 52"
  AddLine State, "  %scale = bitcast i64 %scale.bits to double"
  AddLine State, "  %large.size = fmul double %kept.value, %scale"
  AddLine State, "  %large.minus = fneg double %large.size"
  AddLine State, "  %large.value = select i1 %negative, double %large.minus, double %large.size"
  AddLine State, "  ret double %large.value"
  AddLine State, "}"
  AddLine State, "define internal i128 @ube.long128.fromdouble(double %d) {"
  AddLine State, "entry:"
  AddLine State, "  %bits = bitcast double %d to i64"
  AddLine State, "  %negative = icmp slt i64 %bits, 0"
  AddLine State, "  %exponent.raw = lshr i64 %bits, 52"
  AddLine State, "  %exponent = and i64 %exponent.raw, 2047"
  AddLine State, "  %small = icmp ult i64 %exponent, 1086"
  AddLine State, "  br i1 %small, label %direct, label %large"
  AddLine State, "direct:"
  AddLine State, "  %direct.whole = fptosi double %d to i64"
  AddLine State, "  %direct.value = sext i64 %direct.whole to i128"
  AddLine State, "  ret i128 %direct.value"
  AddLine State, "large:"
  AddLine State, "  %fraction = and i64 %bits, 4503599627370495"
  AddLine State, "  %digits = or i64 %fraction, 4503599627370496"
  AddLine State, "  %shift = sub i64 %exponent, 1075"
  AddLine State, "  %digits.wide = zext i64 %digits to i128"
  AddLine State, "  %shift.wide = zext i64 %shift to i128"
  AddLine State, "  %size = shl i128 %digits.wide, %shift.wide"
  AddLine State, "  %minus = sub i128 0, %size"
  AddLine State, "  %large.value = select i1 %negative, i128 %minus, i128 %size"
  AddLine State, "  ret i128 %large.value"
  AddLine State, "}"
End Sub

'Writes @ube.string.free(ctx, text, free): StringFree (free) for a String, nothing for 0. Only its test of 0 is
'inlined where it is called (most Strings freed are 0, and the call alone cost more than the freeing); the call
'of StringFree, with the stack limit lowered by LIBRARY_STACK bytes and put back, is @ube.string.free.some, not
'inlined: inlined too, it made LLVM take 20% longer on a large program and 7% on the compiler, with no gain in
'speed (measured 2026-12-14; this way 0% on the compiler, 14% on that program).
Private Sub EmitStringFreeRoutine(State As EmitState)
  AddLine State, "define internal void @ube.string.free(ptr %ctx, i64 %text, ptr %free) alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %none = icmp eq i64 %text, 0"
  AddLine State, "  br i1 %none, label %done, label %some"
  AddLine State, "some:"
  AddLine State, "  call void @ube.string.free.some(ptr %ctx, i64 %text, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.string.free.some(ptr %ctx, i64 %text, ptr %free) noinline {"
  AddLine State, "entry:"
  'A text of length 0 is never freed (StringFree): the shared empty text, or a ByRef String's own one on the stack
  'during a DLL's call, which a callback may free. StringFree is not called for it (T45 item 8, 0.0.287; tested
  'inline too, it made the compiler 20% larger and its self-build 13% slower, measured 2026-12-20).
  AddLine State, "  %length.at = sub i64 %text, 8"
  AddLine State, "  %length.p = inttoptr i64 %length.at to ptr"
  AddLine State, "  %length = load i64, ptr %length.p"
  AddLine State, "  %empty = icmp eq i64 %length, 0"
  AddLine State, "  br i1 %empty, label %skip, label %call"
  AddLine State, "skip:"
  AddLine State, "  ret void"
  AddLine State, "call:"
  AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  %limit = load i64, ptr %limitp"
  AddLine State, "  %lower = sub i64 %limit, " & CStr(LIBRARY_STACK)
  AddLine State, "  store i64 %lower, ptr %limitp"
  AddLine State, "  notail call void %free(ptr %ctx, i64 %text)"
  AddLine State, "  store i64 %limit, ptr %limitp"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes the routines of the arrays Variants hold (VARIANT_ARRAY + the elements' VarType; Number: the block, as a
'dynamic array's, or 0 for none). Only the kind tells the elements' type, so these work on every kind; free and
'copy are the library's StringFree and StringCopy, passed in. LLVM drops those a program does not call.
'@ube.vararray.drop(ctx, block, kind, free) gives back a block (nothing for 0) with what its elements hold
'(@ube.vararray.release, not inlined): Strings, objects, and Variants (@ube.variant.clear, so arrays in arrays).
'Arrays in arrays more than ARRAY_NESTING deep wait in a list (the thread's, in its context at CONTEXT_FREE_WAITING, linked through the
'block's first i64, its kind in its flags) that the outermost release gives back (@ube.vararray.release.one
'does one block), so freeing a nest of any depth uses little stack.
'@ube.variant.clear(ctx, variant, free) makes a Variant Empty and lets go of what it held: its String (not a
'Long128's high bits), its object, its array.
'@ube.variant.dup(ctx, variant, copy, failed) gives a Variant whose bytes were copied from another a String,
'reference or array of its own; when failed is set already (a copy before it failed) it is made Empty instead,
'so nothing is shared or lost. @ube.vararray.copy(ctx, variant, copy, failed) gives its array a copy of its own
'(@ube.array.clone, the elements copied in turn, @ube.vararray.copy.one). Without memory the array has no block
'(no elements), failed is set and error 7 raised; a String that fails is left empty (its raise stays), as in a
'record's copy. Arrays in arrays more than ARRAY_NESTING deep wait in a list (the thread's, at CONTEXT_COPY_WAITING: the
'Variants whose array is still the original's, linked through their Text, which an array's Variant leaves 0)
'that the outermost copy works through; one waiting when failed is set is made Empty, as @ube.variant.dup does.
'@ube.vararray.copy is noinline: inlined, it made the frames of procedures that store an array in a Variant larger
'(a recursion storing Array() reached 152429 levels instead of 164623 before error 28, measured 2026-12-15).
'@ube.vararray.redim(ctx, variant, limits, dims, preserve, want, free) is ReDim of a Variant (EmitReDimVariant): 0,
'or 7, 9, 10 or 13 with the Variant as it was. Without Preserve it makes a new array (want: the elements' VarType
'after As, 0 for the old array's, or Variant), then lets go of what the Variant held; with Preserve the Variant
'must hold an array of that type, and the last dimension may get another lower bound. @ube.vararray.size(element)
'gives an element's bytes, @ube.vararray.trim(ctx, block, from, element, free) gives back an old block with what
'its elements from that one on still hold.
Private Sub EmitVariantArrayRoutines(State As EmitState)
  AddLine State, "define internal void @ube.vararray.drop(ptr %ctx, i64 %block, i16 %kind, ptr %free) alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %none = icmp eq i64 %block, 0"
  AddLine State, "  %byref = icmp uge i16 %kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  %skip = or i1 %none, %byref"
  AddLine State, "  br i1 %skip, label %done, label %some"
  AddLine State, "some:"
  AddLine State, "  call void @ube.vararray.release(ptr %ctx, i64 %block, i16 %kind, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.release(ptr %ctx, i64 %bits, i16 %kind, ptr %free) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %freedepthp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_FREE_DEPTH)
  AddLine State, "  %freewaitingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_FREE_WAITING)
  AddLine State, "  %block = inttoptr i64 %bits to ptr"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %unlocked = icmp eq i32 %locks, 0"
  AddLine State, "  %depth = load i64, ptr %freedepthp"
  AddLine State, "  %nested = icmp uge i64 %depth, " & CStr(ARRAY_NESTING)
  AddLine State, "  %later = and i1 %unlocked, %nested"
  AddLine State, "  br i1 %later, label %wait, label %now"
  'Too deep: it waits for the outermost release (a locked block is only marked, which needs no stack).
  AddLine State, "wait:"
  AddLine State, "  %waiting = load ptr, ptr %freewaitingp"
  AddLine State, "  %waitp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_WAITING)
  AddLine State, "  store ptr %waiting, ptr %waitp"
  AddLine State, "  %kindwide = zext i16 %kind to i64"
  AddLine State, "  %flagsp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  store i64 %kindwide, ptr %flagsp"
  AddLine State, "  store ptr %block, ptr %freewaitingp"
  AddLine State, "  ret void"
  AddLine State, "now:"
  AddLine State, "  %deeper = add i64 %depth, 1"
  AddLine State, "  store i64 %deeper, ptr %freedepthp"
  AddLine State, "  call void @ube.vararray.release.one(ptr %ctx, i64 %bits, i16 %kind, ptr %free)"
  AddLine State, "  store i64 %depth, ptr %freedepthp"
  AddLine State, "  %outermost = icmp eq i64 %depth, 0"
  AddLine State, "  br i1 %outermost, label %drain, label %done"
  AddLine State, "drain:"
  AddLine State, "  %next = load ptr, ptr %freewaitingp"
  AddLine State, "  %empty = icmp eq ptr %next, null"
  AddLine State, "  br i1 %empty, label %done, label %one"
  AddLine State, "one:"
  AddLine State, "  %nwaitp = getelementptr i8, ptr %next, i64 " & CStr(BLOCK_WAITING)
  AddLine State, "  %nextnext = load ptr, ptr %nwaitp"
  AddLine State, "  store ptr %nextnext, ptr %freewaitingp"
  AddLine State, "  %nflagsp = getelementptr i8, ptr %next, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %nkindwide = load i64, ptr %nflagsp"
  AddLine State, "  store i64 0, ptr %nflagsp"
  AddLine State, "  %nkind = trunc i64 %nkindwide to i16"
  AddLine State, "  %nbits = ptrtoint ptr %next to i64"
  AddLine State, "  store i64 1, ptr %freedepthp"
  AddLine State, "  call void @ube.vararray.release.one(ptr %ctx, i64 %nbits, i16 %nkind, ptr %free)"
  AddLine State, "  store i64 0, ptr %freedepthp"
  AddLine State, "  br label %drain"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.release.one(ptr %ctx, i64 %bits, i16 %kind, ptr %free) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  %block = inttoptr i64 %bits to ptr"
  'A locked array (an element passed itself, EmitLinkedArgument) stays until it is unlocked: its flags keep its
  'kind plus 65536, and @ube.vararray.unlock gives it back then.
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %locked = icmp ne i32 %locks, 0"
  AddLine State, "  br i1 %locked, label %later, label %now"
  AddLine State, "later:"
  AddLine State, "  %kindwide = zext i16 %kind to i64"
  AddLine State, "  %mark = add i64 %kindwide, 65536"
  AddLine State, "  %flagsp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  store i64 %mark, ptr %flagsp"
  AddLine State, "  ret void"
  AddLine State, "now:"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %data = load ptr, ptr %datap"
  AddLine State, "  %element = and i16 %kind, " & CStr(VARIANT_ARRAY - 1)
  AddLine State, "  %any = icmp ne i64 %total, 0"
  AddLine State, "  br i1 %any, label %which, label %give"
  AddLine State, "which:"
  AddLine State, "  switch i16 %element, label %give [ i16 " & CStr(VARIANT_STRING) & ", label %loop i16 " & CStr(VARIANT_OBJECT) & ", label %loop i16 " & CStr(VARIANT_VARIANT) & ", label %loop ]"
  AddLine State, "loop:"
  AddLine State, "  %at = load i64, ptr %i"
  AddLine State, "  %more = icmp ult i64 %at, %total"
  AddLine State, "  br i1 %more, label %body, label %give"
  AddLine State, "body:"
  AddLine State, "  %next = add i64 %at, 1"
  AddLine State, "  store i64 %next, ptr %i"
  AddLine State, "  switch i16 %element, label %give [ i16 " & CStr(VARIANT_STRING) & ", label %string i16 " & CStr(VARIANT_OBJECT) & ", label %object i16 " & CStr(VARIANT_VARIANT) & ", label %variant ]"
  AddLine State, "string:"
  AddLine State, "  %sp = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %s = load i64, ptr %sp"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %s, ptr %free)"
  AddLine State, "  br label %loop"
  AddLine State, "object:"
  AddLine State, "  %op = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %o = load i64, ptr %op"
  AddLine State, "  store i64 0, ptr %op"
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 %o)"
  AddLine State, "  br label %loop"
  AddLine State, "variant:"
  AddLine State, "  %vat = mul i64 %at, 24"
  AddLine State, "  %vp = getelementptr i8, ptr %data, i64 %vat"
  AddLine State, "  call void @ube.variant.clear(ptr %ctx, ptr %vp, ptr %free)"
  AddLine State, "  br label %loop"
  AddLine State, "give:"
  AddLine State, "  call void @ube.array.free(ptr %block)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.unlock(ptr %ctx, ptr %slot, ptr %free) {"
  AddLine State, "entry:"
  AddLine State, "  %block = load ptr, ptr %slot"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %unlock, label %done"
  AddLine State, "unlock:"
  AddLine State, "  store ptr null, ptr %slot"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  %fewer = sub i32 %locks, 1"
  AddLine State, "  %free0 = icmp eq i32 %fewer, 0"
  AddLine State, "  %flagsp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %flags = load i64, ptr %flagsp"
  AddLine State, "  %dropped = icmp uge i64 %flags, 65536"
  AddLine State, "  %give = and i1 %free0, %dropped"
  AddLine State, "  br i1 %give, label %release, label %done"
  AddLine State, "release:"
  AddLine State, "  store i64 0, ptr %flagsp"
  AddLine State, "  %kindwide = sub i64 %flags, 65536"
  AddLine State, "  %kind = trunc i64 %kindwide to i16"
  AddLine State, "  %bits = ptrtoint ptr %block to i64"
  AddLine State, "  call void @ube.vararray.release(ptr %ctx, i64 %bits, i16 %kind, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.variant.clear(ptr %ctx, ptr %v, ptr %free) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %kind = load i16, ptr %v"
  AddLine State, "  %numberp = getelementptr i8, ptr %v, i64 8"
  AddLine State, "  %number = load i64, ptr %numberp"
  AddLine State, "  %textp = getelementptr i8, ptr %v, i64 16"
  AddLine State, "  %text = load i64, ptr %textp"
  AddLine State, "  store i16 0, ptr %v"
  AddLine State, "  store i64 0, ptr %numberp"
  AddLine State, "  store i64 0, ptr %textp"
  AddLine State, "  %wide = icmp eq i16 %kind, " & CStr(VARIANT_LONG128)
  AddLine State, "  %oldtext = select i1 %wide, i64 0, i64 %text"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %oldtext, ptr %free)"
  AddLine State, "  %isobject = icmp eq i16 %kind, " & CStr(VARIANT_OBJECT)
  AddLine State, "  %object = select i1 %isobject, i64 %number, i64 0"
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 %object)"
  AddLine State, "  %isarray = icmp uge i16 %kind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  %array = select i1 %isarray, i64 %number, i64 0"
  AddLine State, "  call void @ube.vararray.drop(ptr %ctx, i64 %array, i16 %kind, ptr %free)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  'Gives back a value made for a Variant that did not take it (EmitVariantPut: its array is locked): its kind,
  'Number and Text as a Variant would hold them, let go of as @ube.variant.clear lets go of a Variant's.
  AddLine State, "define internal void @ube.variant.discard(ptr %ctx, i16 %kind, i64 %number, i64 %text, ptr %free) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %v = alloca [3 x i64], align 8"
  AddLine State, "  store i16 %kind, ptr %v"
  AddLine State, "  %numberp = getelementptr i8, ptr %v, i64 8"
  AddLine State, "  store i64 %number, ptr %numberp"
  AddLine State, "  %textp = getelementptr i8, ptr %v, i64 16"
  AddLine State, "  store i64 %text, ptr %textp"
  AddLine State, "  call void @ube.variant.clear(ptr %ctx, ptr %v, ptr %free)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.variant.dup(ptr %ctx, ptr %v, ptr %copy, ptr %failed) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %kind = load i16, ptr %v"
  AddLine State, "  %numberp = getelementptr i8, ptr %v, i64 8"
  AddLine State, "  %textp = getelementptr i8, ptr %v, i64 16"
  AddLine State, "  %f = load i8, ptr %failed"
  AddLine State, "  %isf = icmp ne i8 %f, 0"
  AddLine State, "  br i1 %isf, label %empty, label %which"
  AddLine State, "empty:"
  AddLine State, "  store i16 0, ptr %v"
  AddLine State, "  store i64 0, ptr %numberp"
  AddLine State, "  store i64 0, ptr %textp"
  AddLine State, "  ret void"
  AddLine State, "which:"
  AddLine State, "  switch i16 %kind, label %arraycheck [ i16 " & CStr(VARIANT_STRING) & ", label %string i16 " & CStr(VARIANT_OBJECT) & ", label %object ]"
  AddLine State, "string:"
  AddLine State, "  %s = load i64, ptr %textp"
  AddLine State, "  %set = icmp ne i64 %s, 0"
  AddLine State, "  br i1 %set, label %scopy, label %done"
  AddLine State, "scopy:"
  AddLine State, "  %n = notail call i64 %copy(ptr %ctx, i64 %s)"
  AddLine State, "  %rp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %r = load i8, ptr %rp"
  AddLine State, "  %bad = icmp ne i8 %r, 0"
  AddLine State, "  br i1 %bad, label %sfail, label %sgood"
  AddLine State, "sfail:"
  AddLine State, "  store i8 1, ptr %failed"
  AddLine State, "  store i64 0, ptr %textp"
  AddLine State, "  br label %done"
  AddLine State, "sgood:"
  AddLine State, "  store i64 %n, ptr %textp"
  AddLine State, "  br label %done"
  AddLine State, "object:"
  AddLine State, "  %o = load i64, ptr %numberp"
  AddLine State, "  call void @ube.obj.addref(i64 %o)"
  AddLine State, "  br label %done"
  AddLine State, "arraycheck:"
  AddLine State, "  %isarray = icmp uge i16 %kind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  br i1 %isarray, label %array, label %done"
  AddLine State, "array:"
  'A copy of a caller's array passed itself (VARIANT_BYREF) is a copy of the array its place holds.
  AddLine State, "  %byref = icmp uge i16 %kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  br i1 %byref, label %deref, label %own"
  AddLine State, "deref:"
  AddLine State, "  %placebits = load i64, ptr %numberp"
  AddLine State, "  %place = inttoptr i64 %placebits to ptr"
  AddLine State, "  %held = load i64, ptr %place"
  AddLine State, "  store i64 %held, ptr %numberp"
  AddLine State, "  %plain = sub i16 %kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  store i16 %plain, ptr %v"
  AddLine State, "  br label %own"
  AddLine State, "own:"
  AddLine State, "  call void @ube.vararray.copy(ptr %ctx, ptr %v, ptr %copy, ptr %failed)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.copy(ptr %ctx, ptr %v, ptr %copy, ptr %failed) noinline {"
  AddLine State, "entry:"
  AddLine State, "  %copydepthp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_COPY_DEPTH)
  AddLine State, "  %copywaitingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_COPY_WAITING)
  AddLine State, "  %depth = load i64, ptr %copydepthp"
  AddLine State, "  %nested = icmp uge i64 %depth, " & CStr(ARRAY_NESTING)
  AddLine State, "  br i1 %nested, label %wait, label %now"
  AddLine State, "wait:"
  AddLine State, "  %waiting = load ptr, ptr %copywaitingp"
  AddLine State, "  %waitingbits = ptrtoint ptr %waiting to i64"
  AddLine State, "  %textp = getelementptr i8, ptr %v, i64 16"
  AddLine State, "  store i64 %waitingbits, ptr %textp"
  AddLine State, "  store ptr %v, ptr %copywaitingp"
  AddLine State, "  ret void"
  AddLine State, "now:"
  AddLine State, "  %deeper = add i64 %depth, 1"
  AddLine State, "  store i64 %deeper, ptr %copydepthp"
  AddLine State, "  call void @ube.vararray.copy.one(ptr %ctx, ptr %v, ptr %copy, ptr %failed)"
  AddLine State, "  store i64 %depth, ptr %copydepthp"
  AddLine State, "  %outermost = icmp eq i64 %depth, 0"
  AddLine State, "  br i1 %outermost, label %drain, label %done"
  AddLine State, "drain:"
  AddLine State, "  %next = load ptr, ptr %copywaitingp"
  AddLine State, "  %none = icmp eq ptr %next, null"
  AddLine State, "  br i1 %none, label %done, label %one"
  AddLine State, "one:"
  AddLine State, "  %ntextp = getelementptr i8, ptr %next, i64 16"
  AddLine State, "  %nextnextbits = load i64, ptr %ntextp"
  AddLine State, "  %nextnext = inttoptr i64 %nextnextbits to ptr"
  AddLine State, "  store ptr %nextnext, ptr %copywaitingp"
  AddLine State, "  store i64 0, ptr %ntextp"
  AddLine State, "  %f = load i8, ptr %failed"
  AddLine State, "  %isf = icmp ne i8 %f, 0"
  AddLine State, "  br i1 %isf, label %blank, label %again"
  'A copy that failed before: this one still holds the original's array, so it becomes Empty.
  AddLine State, "blank:"
  AddLine State, "  store i16 0, ptr %next"
  AddLine State, "  %nnumberp = getelementptr i8, ptr %next, i64 8"
  AddLine State, "  store i64 0, ptr %nnumberp"
  AddLine State, "  br label %drain"
  AddLine State, "again:"
  AddLine State, "  store i64 1, ptr %copydepthp"
  AddLine State, "  call void @ube.vararray.copy.one(ptr %ctx, ptr %next, ptr %copy, ptr %failed)"
  AddLine State, "  store i64 0, ptr %copydepthp"
  AddLine State, "  br label %drain"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.copy.one(ptr %ctx, ptr %v, ptr %copy, ptr %failed) {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  %kind = load i16, ptr %v"
  AddLine State, "  %numberp = getelementptr i8, ptr %v, i64 8"
  AddLine State, "  %bits = load i64, ptr %numberp"
  AddLine State, "  %has = icmp ne i64 %bits, 0"
  AddLine State, "  br i1 %has, label %clone, label %done"
  AddLine State, "clone:"
  AddLine State, "  %block = inttoptr i64 %bits to ptr"
  AddLine State, "  %new = call ptr @ube.array.clone(ptr %block)"
  AddLine State, "  %got = icmp ne ptr %new, null"
  AddLine State, "  br i1 %got, label %copied, label %fail"
  AddLine State, "fail:"
  AddLine State, "  store i64 0, ptr %numberp"
  AddLine State, "  store i8 1, ptr %failed"
  EmitCallFailure State, ERROR_OUT_OF_MEMORY
  AddLine State, "  br label %done"
  AddLine State, "copied:"
  AddLine State, "  %newbits = ptrtoint ptr %new to i64"
  AddLine State, "  store i64 %newbits, ptr %numberp"
  AddLine State, "  %totalp = getelementptr i8, ptr %new, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %datap = getelementptr i8, ptr %new, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %data = load ptr, ptr %datap"
  AddLine State, "  %element = and i16 %kind, " & CStr(VARIANT_ARRAY - 1)
  AddLine State, "  switch i16 %element, label %done [ i16 " & CStr(VARIANT_STRING) & ", label %loop i16 " & CStr(VARIANT_OBJECT) & ", label %loop i16 " & CStr(VARIANT_VARIANT) & ", label %loop ]"
  AddLine State, "loop:"
  AddLine State, "  %at = load i64, ptr %i"
  AddLine State, "  %more = icmp ult i64 %at, %total"
  AddLine State, "  br i1 %more, label %body, label %done"
  AddLine State, "body:"
  AddLine State, "  %next = add i64 %at, 1"
  AddLine State, "  store i64 %next, ptr %i"
  AddLine State, "  switch i16 %element, label %done [ i16 " & CStr(VARIANT_STRING) & ", label %string i16 " & CStr(VARIANT_OBJECT) & ", label %object i16 " & CStr(VARIANT_VARIANT) & ", label %variant ]"
  AddLine State, "string:"
  AddLine State, "  %sp = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %sf = load i8, ptr %failed"
  AddLine State, "  %sisf = icmp ne i8 %sf, 0"
  AddLine State, "  br i1 %sisf, label %szero, label %sread"
  AddLine State, "szero:"
  AddLine State, "  store i64 0, ptr %sp"
  AddLine State, "  br label %loop"
  AddLine State, "sread:"
  AddLine State, "  %s = load i64, ptr %sp"
  AddLine State, "  %sset = icmp ne i64 %s, 0"
  AddLine State, "  br i1 %sset, label %scopy, label %loop"
  AddLine State, "scopy:"
  AddLine State, "  %sn = notail call i64 %copy(ptr %ctx, i64 %s)"
  AddLine State, "  %rp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %r = load i8, ptr %rp"
  AddLine State, "  %bad = icmp ne i8 %r, 0"
  AddLine State, "  br i1 %bad, label %sfail, label %sgood"
  AddLine State, "sfail:"
  AddLine State, "  store i8 1, ptr %failed"
  AddLine State, "  store i64 0, ptr %sp"
  AddLine State, "  br label %loop"
  AddLine State, "sgood:"
  AddLine State, "  store i64 %sn, ptr %sp"
  AddLine State, "  br label %loop"
  AddLine State, "object:"
  AddLine State, "  %op = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %o = load i64, ptr %op"
  AddLine State, "  call void @ube.obj.addref(i64 %o)"
  AddLine State, "  br label %loop"
  AddLine State, "variant:"
  AddLine State, "  %vat = mul i64 %at, 24"
  AddLine State, "  %vp = getelementptr i8, ptr %data, i64 %vat"
  AddLine State, "  call void @ube.variant.dup(ptr %ctx, ptr %vp, ptr %copy, ptr %failed)"
  AddLine State, "  br label %loop"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal i64 @ube.vararray.size(i16 %element) alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  switch i16 %element, label %eight [ i16 " & CStr(VARIANT_BYTE) & ", label %one i16 " & CStr(VARIANT_INTEGER) & ", label %two i16 " & CStr(VARIANT_BOOLEAN) & ", label %two i16 " & _
    CStr(VARIANT_LONG) & ", label %four i16 " & CStr(VARIANT_SINGLE) & ", label %four i16 " & CStr(VARIANT_VARIANT) & ", label %variant i16 " & CStr(VARIANT_LONG128) & ", label %wide ]"
  AddLine State, "one:"
  AddLine State, "  ret i64 1"
  AddLine State, "two:"
  AddLine State, "  ret i64 2"
  AddLine State, "four:"
  AddLine State, "  ret i64 4"
  AddLine State, "variant:"
  AddLine State, "  ret i64 24"
  AddLine State, "wide:"
  AddLine State, "  ret i64 16"
  AddLine State, "eight:"
  AddLine State, "  ret i64 8"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal i32 @ube.vararray.redim(ptr %ctx, ptr %v, ptr %limits, i64 %dims, i1 %preserve, i16 %want, ptr %free) {"
  AddLine State, "entry:"
  AddLine State, "  %tmp = alloca ptr"
  AddLine State, "  %oldout = alloca ptr"
  AddLine State, "  %lshifted = alloca ptr"
  AddLine State, "  %lsaved = alloca i64"
  AddLine State, "  store ptr null, ptr %tmp"
  AddLine State, "  store ptr null, ptr %oldout"
  AddLine State, "  %kind = load i16, ptr %v"
  AddLine State, "  %isarray = icmp uge i16 %kind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  %own = and i16 %kind, " & CStr(VARIANT_ARRAY - 1)
  AddLine State, "  %wanted = icmp ne i16 %want, 0"
  AddLine State, "  %blockp = getelementptr i8, ptr %v, i64 8"
  AddLine State, "  %block = load ptr, ptr %blockp"
  AddLine State, "  %isbyref = icmp uge i16 %kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  br i1 %isbyref, label %linked, label %plain"
  'A caller's array passed itself (VARIANT_BYREF): ReDim works on its place as on the array itself (a fixed or
  'locked one is error 10), and its type stays (another after As is error 13).
  AddLine State, "linked:"
  AddLine State, "  %lplace = load ptr, ptr %blockp"
  AddLine State, "  %lkind = sub i16 %kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  %lown = and i16 %lkind, " & CStr(VARIANT_ARRAY - 1)
  AddLine State, "  %lother = icmp ne i16 %want, %lown"
  AddLine State, "  %lclash = and i1 %wanted, %lother"
  AddLine State, "  br i1 %lclash, label %mismatch, label %lsized"
  AddLine State, "lsized:"
  AddLine State, "  %lsize = call i64 @ube.vararray.size(i16 %lown)"
  'Preserve may change the last dimension's lower bound here too (VB6, measured 2026-12-14: through a Variant,
  'not on the array itself), as for a Variant's own array (keepold below).
  AddLine State, "  store ptr null, ptr %lshifted"
  AddLine State, "  %lblock = load ptr, ptr %lplace"
  AddLine State, "  %lhas = icmp ne ptr %lblock, null"
  AddLine State, "  %lkeeps = and i1 %preserve, %lhas"
  AddLine State, "  br i1 %lkeeps, label %lcheckdims, label %lcall"
  AddLine State, "lcheckdims:"
  AddLine State, "  %lolddims16 = load i16, ptr %lblock"
  AddLine State, "  %lolddims = zext i16 %lolddims16 to i64"
  AddLine State, "  %lsamedims = icmp eq i64 %lolddims, %dims"
  AddLine State, "  br i1 %lsamedims, label %lshift, label %lcall"
  AddLine State, "lshift:"
  AddLine State, "  %llastdim = sub i64 %dims, 1"
  AddLine State, "  %llastoff = mul i64 %llastdim, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %llastoff2 = add i64 %llastoff, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %loldlowp = getelementptr i8, ptr %lblock, i64 %llastoff2"
  AddLine State, "  %loldlow = load i64, ptr %loldlowp"
  AddLine State, "  store i64 %loldlow, ptr %lsaved"
  AddLine State, "  store ptr %loldlowp, ptr %lshifted"
  AddLine State, "  %lpair = mul i64 %llastdim, 2"
  AddLine State, "  %lnewlowp = getelementptr i64, ptr %limits, i64 %lpair"
  AddLine State, "  %lnewlow = load i64, ptr %lnewlowp"
  AddLine State, "  store i64 %lnewlow, ptr %loldlowp"
  AddLine State, "  br label %lcall"
  AddLine State, "lcall:"
  AddLine State, "  %lr = call i32 @ube.array.redim(ptr %lplace, ptr %limits, i64 %dims, i64 %lsize, i1 %preserve, ptr %oldout, i1 false)"
  AddLine State, "  %ldone = icmp eq i32 %lr, 0"
  AddLine State, "  br i1 %ldone, label %ltrim, label %lfailed"
  AddLine State, "lfailed:"
  AddLine State, "  %lback = load ptr, ptr %lshifted"
  AddLine State, "  %lwasshifted = icmp ne ptr %lback, null"
  AddLine State, "  br i1 %lwasshifted, label %lrestore, label %lgiveup"
  AddLine State, "lrestore:"
  AddLine State, "  %lsavedlow = load i64, ptr %lsaved"
  AddLine State, "  store i64 %lsavedlow, ptr %lback"
  AddLine State, "  br label %lgiveup"
  AddLine State, "lgiveup:"
  AddLine State, "  ret i32 %lr"
  AddLine State, "ltrim:"
  AddLine State, "  %lold = load ptr, ptr %oldout"
  AddLine State, "  %lnew = load ptr, ptr %lplace"
  AddLine State, "  %lnewtotalp = getelementptr i8, ptr %lnew, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %lnewtotal = load i64, ptr %lnewtotalp"
  AddLine State, "  %lfrom = select i1 %preserve, i64 %lnewtotal, i64 0"
  AddLine State, "  call void @ube.vararray.trim(ptr %ctx, ptr %lold, i64 %lfrom, i16 %lown, ptr %free, i1 false)"
  AddLine State, "  ret i32 0"
  AddLine State, "plain:"
  AddLine State, "  br i1 %preserve, label %keep, label %fresh"
  'Preserve: only an array, of the same type; its last dimension may get another lower bound, so the old block
  'is given the new one first (the elements keep their places), and gets the old one back when it fails.
  AddLine State, "keep:"
  AddLine State, "  br i1 %isarray, label %keeptype, label %mismatch"
  AddLine State, "keeptype:"
  AddLine State, "  %other = icmp ne i16 %want, %own"
  AddLine State, "  %clash = and i1 %wanted, %other"
  AddLine State, "  br i1 %clash, label %mismatch, label %keepsize"
  AddLine State, "keepsize:"
  AddLine State, "  %ksize = call i64 @ube.vararray.size(i16 %own)"
  AddLine State, "  %hasblock = icmp ne ptr %block, null"
  AddLine State, "  br i1 %hasblock, label %keepold, label %keepnew"
  AddLine State, "keepnew:"
  AddLine State, "  %rn = call i32 @ube.array.redim(ptr %blockp, ptr %limits, i64 %dims, i64 %ksize, i1 false, ptr null, i1 false)"
  AddLine State, "  ret i32 %rn"
  AddLine State, "keepold:"
  AddLine State, "  %olddims16 = load i16, ptr %block"
  AddLine State, "  %olddims = zext i16 %olddims16 to i64"
  AddLine State, "  %samedims = icmp eq i64 %olddims, %dims"
  AddLine State, "  br i1 %samedims, label %shift, label %bad"
  AddLine State, "shift:"
  AddLine State, "  %lastdim = sub i64 %dims, 1"
  AddLine State, "  %lastoff = mul i64 %lastdim, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %lastoff2 = add i64 %lastoff, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %oldlowp = getelementptr i8, ptr %block, i64 %lastoff2"
  AddLine State, "  %oldlow = load i64, ptr %oldlowp"
  AddLine State, "  %pair = mul i64 %lastdim, 2"
  AddLine State, "  %newlowp = getelementptr i64, ptr %limits, i64 %pair"
  AddLine State, "  %newlow = load i64, ptr %newlowp"
  AddLine State, "  store i64 %newlow, ptr %oldlowp"
  AddLine State, "  %rk = call i32 @ube.array.redim(ptr %blockp, ptr %limits, i64 %dims, i64 %ksize, i1 true, ptr %oldout, i1 false)"
  AddLine State, "  %kept = icmp eq i32 %rk, 0"
  AddLine State, "  br i1 %kept, label %trim, label %restore"
  AddLine State, "restore:"
  AddLine State, "  store i64 %oldlow, ptr %oldlowp"
  AddLine State, "  ret i32 %rk"
  AddLine State, "trim:"
  AddLine State, "  %old = load ptr, ptr %oldout"
  AddLine State, "  %newblock = load ptr, ptr %blockp"
  AddLine State, "  %newtotalp = getelementptr i8, ptr %newblock, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %newtotal = load i64, ptr %newtotalp"
  AddLine State, "  call void @ube.vararray.trim(ptr %ctx, ptr %old, i64 %newtotal, i16 %own, ptr %free, i1 false)"
  AddLine State, "  ret i32 0"
  'Without Preserve: the new array is made first, so a failure leaves the Variant as it was.
  AddLine State, "fresh:"
  AddLine State, "  %ownelement = select i1 %isarray, i16 %own, i16 " & CStr(VARIANT_VARIANT)
  AddLine State, "  %element = select i1 %wanted, i16 %want, i16 %ownelement"
  AddLine State, "  %fsize = call i64 @ube.vararray.size(i16 %element)"
  AddLine State, "  %oldset = icmp ne ptr %block, null"
  AddLine State, "  %oldarray = and i1 %isarray, %oldset"
  AddLine State, "  br i1 %oldarray, label %guard, label %make"
  AddLine State, "guard:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %locked = icmp ne i32 %locks, 0"
  AddLine State, "  br i1 %locked, label %busy, label %make"
  AddLine State, "make:"
  AddLine State, "  %rf = call i32 @ube.array.redim(ptr %tmp, ptr %limits, i64 %dims, i64 %fsize, i1 false, ptr null, i1 false)"
  AddLine State, "  %made = icmp eq i32 %rf, 0"
  AddLine State, "  br i1 %made, label %give, label %failed"
  AddLine State, "failed:"
  AddLine State, "  ret i32 %rf"
  AddLine State, "give:"
  AddLine State, "  call void @ube.variant.clear(ptr %ctx, ptr %v, ptr %free)"
  AddLine State, "  %new = load ptr, ptr %tmp"
  AddLine State, "  %newkind = or i16 %element, " & CStr(VARIANT_ARRAY)
  AddLine State, "  store i16 %newkind, ptr %v"
  AddLine State, "  store ptr %new, ptr %blockp"
  AddLine State, "  ret i32 0"
  AddLine State, "mismatch:"
  AddLine State, "  ret i32 13"
  AddLine State, "bad:"
  AddLine State, "  ret i32 9"
  AddLine State, "busy:"
  AddLine State, "  ret i32 10"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.vararray.trim(ptr %ctx, ptr %block, i64 %from, i16 %element, ptr %free, i1 %keep) noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  store i64 %from, ptr %i"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %start, label %done"
  AddLine State, "start:"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %data = load ptr, ptr %datap"
  AddLine State, "  switch i16 %element, label %give [ i16 " & CStr(VARIANT_STRING) & ", label %loop i16 " & CStr(VARIANT_OBJECT) & ", label %loop i16 " & CStr(VARIANT_VARIANT) & ", label %loop ]"
  AddLine State, "loop:"
  AddLine State, "  %at = load i64, ptr %i"
  AddLine State, "  %more = icmp ult i64 %at, %total"
  AddLine State, "  br i1 %more, label %body, label %give"
  AddLine State, "body:"
  AddLine State, "  %next = add i64 %at, 1"
  AddLine State, "  store i64 %next, ptr %i"
  AddLine State, "  switch i16 %element, label %give [ i16 " & CStr(VARIANT_STRING) & ", label %string i16 " & CStr(VARIANT_OBJECT) & ", label %object i16 " & CStr(VARIANT_VARIANT) & ", label %variant ]"
  AddLine State, "string:"
  AddLine State, "  %sp = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %s = load i64, ptr %sp"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %s, ptr %free)"
  AddLine State, "  br label %loop"
  AddLine State, "object:"
  AddLine State, "  %op = getelementptr i64, ptr %data, i64 %at"
  AddLine State, "  %o = load i64, ptr %op"
  AddLine State, "  store i64 0, ptr %op"
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 %o)"
  AddLine State, "  br label %loop"
  AddLine State, "variant:"
  AddLine State, "  %vat = mul i64 %at, 24"
  AddLine State, "  %vp = getelementptr i8, ptr %data, i64 %vat"
  AddLine State, "  call void @ube.variant.clear(ptr %ctx, ptr %vp, ptr %free)"
  AddLine State, "  br label %loop"
  AddLine State, "give:"
  AddLine State, "  br i1 %keep, label %clean, label %release"
  'A fixed array's block stays, its elements set to 0 (Erase).
  AddLine State, "clean:"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  %size = load i64, ptr %sizep"
  AddLine State, "  %bytes = mul i64 %total, %size"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %data, i8 0, i64 %bytes, i1 false)"
  AddLine State, "  br label %done"
  AddLine State, "release:"
  AddLine State, "  call void @ube.array.free(ptr %block)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal i32 @ube.vararray.eraselinked(ptr %ctx, ptr %place, i16 %element, ptr %free) {"
  AddLine State, "entry:"
  AddLine State, "  %oldout = alloca ptr"
  AddLine State, "  store ptr null, ptr %oldout"
  AddLine State, "  %r = call i32 @ube.array.erase(ptr %place, ptr %oldout)"
  AddLine State, "  %erased = icmp eq i32 %r, 0"
  AddLine State, "  br i1 %erased, label %which, label %failed"
  AddLine State, "failed:"
  AddLine State, "  ret i32 %r"
  AddLine State, "which:"
  AddLine State, "  %old = load ptr, ptr %oldout"
  AddLine State, "  %set = icmp ne ptr %old, null"
  AddLine State, "  br i1 %set, label %release, label %done"
  AddLine State, "release:"
  AddLine State, "  %flagsp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %flags = load i64, ptr %flagsp"
  AddLine State, "  %fixed = icmp ne i64 %flags, 0"
  AddLine State, "  call void @ube.vararray.trim(ptr %ctx, ptr %old, i64 0, i16 %element, ptr %free, i1 %fixed)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret i32 0"
  AddLine State, "}"
End Sub

'Writes the routines all classes share (EmitClassRoutines has the layout of an object). An object's class entry
'(@m<c>.meta) holds its name (a String's characters, for TypeName), its size, its Class_Terminate (or null), the routine that empties its
'fields, the constant of Class_Terminate's frame (or null), its late-binding table, its visit routine and the
'library's StringFree and StringCopy (or null, without a Class_Terminate).
'@ube.obj.addref(object) gives it one more reference (nothing for Nothing).
'@ube.obj.release(ctx, object) takes one away; when that was the last, the object leaves the list of objects and
'ends (@ube.obj.end). An object whose last reference goes while the stack is nearly used up (a long chain of
'objects that each hold the next) waits in a list of its own instead (the thread's, at CONTEXT_OBJECT_WAITING), and the outermost release ends it, so
'ending objects never runs out of stack. After the program's end (@ube.obj.ending) it does nothing.
'@ube.obj.end(ctx, object, terminate) runs its Class_Terminate when terminate is true (@ube.obj.terminate),
'empties its fields and gives its memory back. The raising flag is kept aside meanwhile, so the library's
'calls that free its Strings do not take a raise that is under way as theirs (an object ending as a procedure is
'left by Err.Raise, or after its Class_Initialize raised one).
'@ube.obj.terminate(ctx, object) runs Class_Terminate as UBE's silent rule says (owner, 2026-12-12): Err and the
'raising flag are kept around it, so an error in it, or its Err.Raise, never reaches the code whose Set or End
'Sub ended the object; Err.Description too: Class_Terminate gets a copy of the caller's (StringCopy, from the
'class entry; without memory for it, none), what it holds at the end is freed and the caller's put back. When
'its frame does not fit the stack it does not run (its error 28 is silent too).
'@ube.obj.link and @ube.obj.unlink put an object into and out of the list of objects (@ube.obj.head, newest
'first).
'@ube.obj.leftovers(ctx) ends the objects still there when the program ends, such as objects that hold each
'other (owner, 2026-12-12: VB6 runs their Class_Terminate at the end too): each gets a reference that never
'goes, so none ends twice, then each one's Class_Terminate runs, newest first (VB6, measured); then nothing
'ends any more, and the system takes the memory back.
'@ube.obj.markfailed(object) puts an object whose Class_Initialize failed while something else already held it
'(it stored Me) in the list of objects that never run Class_Terminate (VB6, measured 2026-12-13: it lives on
'where it is held and ends without it); false when there is no memory for the list (its Terminate then runs).
'@ube.obj.isfailed(object) tells whether it is in that list, @ube.obj.forget(object) takes it out as its memory
'is given back (an address may come again). Such objects are rare: the list is searched from the start.
Private Sub EmitObjectRoutines(State As EmitState)
  AddLine State, "@ube.obj.head = internal global ptr null"
  AddLine State, "@ube.obj.ending = internal global i8 0"
  AddLine State, "@ube.obj.live = internal global i64 0"
  AddLine State, "@ube.obj.failed = internal global ptr null"
  AddLine State, "@ube.obj.failedcount = internal global i64 0"
  AddLine State, "@ube.obj.failedsize = internal global i64 0"
  AddLine State, "@ube.obj.lock = internal global i32 0, align 4"
  AddLine State, "@ube.obj.failedlock = internal global i32 0, align 4"
  AddLine State, ""
  AddLine State, "define internal i1 @ube.obj.isfailed(ptr %p) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.lock.enter(ptr @ube.obj.failedlock)"
  AddLine State, "  %count = load i64, ptr @ube.obj.failedcount"
  AddLine State, "  %list = load ptr, ptr @ube.obj.failed"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %i = phi i64 [ 0, %entry ], [ %next, %step ]"
  AddLine State, "  %end = icmp eq i64 %i, %count"
  AddLine State, "  br i1 %end, label %no, label %look"
  AddLine State, "look:"
  AddLine State, "  %ip = getelementptr ptr, ptr %list, i64 %i"
  AddLine State, "  %q = load ptr, ptr %ip"
  AddLine State, "  %same = icmp eq ptr %q, %p"
  AddLine State, "  br i1 %same, label %yes, label %step"
  AddLine State, "step:"
  AddLine State, "  %next = add i64 %i, 1"
  AddLine State, "  br label %loop"
  AddLine State, "yes:"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.failedlock)"
  AddLine State, "  ret i1 true"
  AddLine State, "no:"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.failedlock)"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.forget(ptr %p) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %quick = load atomic i64, ptr @ube.obj.failedcount monotonic, align 8"
  AddLine State, "  %any = icmp ne i64 %quick, 0"
  AddLine State, "  br i1 %any, label %start, label %done"
  AddLine State, "start:"
  AddLine State, "  call void @ube.lock.enter(ptr @ube.obj.failedlock)"
  AddLine State, "  %count = load i64, ptr @ube.obj.failedcount"
  AddLine State, "  %list = load ptr, ptr @ube.obj.failed"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %i = phi i64 [ 0, %start ], [ %next, %step ]"
  AddLine State, "  %end = icmp eq i64 %i, %count"
  AddLine State, "  br i1 %end, label %unlock, label %look"
  AddLine State, "look:"
  AddLine State, "  %ip = getelementptr ptr, ptr %list, i64 %i"
  AddLine State, "  %q = load ptr, ptr %ip"
  AddLine State, "  %same = icmp eq ptr %q, %p"
  AddLine State, "  br i1 %same, label %remove, label %step"
  AddLine State, "step:"
  AddLine State, "  %next = add i64 %i, 1"
  AddLine State, "  br label %loop"
  AddLine State, "remove:"
  AddLine State, "  %fewer = sub i64 %count, 1"
  AddLine State, "  %lastp = getelementptr ptr, ptr %list, i64 %fewer"
  AddLine State, "  %last = load ptr, ptr %lastp"
  AddLine State, "  store ptr %last, ptr %ip"
  AddLine State, "  store atomic i64 %fewer, ptr @ube.obj.failedcount monotonic, align 8"
  AddLine State, "  br label %unlock"
  AddLine State, "unlock:"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.failedlock)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal i1 @ube.obj.markfailed(ptr %p) {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.lock.enter(ptr @ube.obj.failedlock)"
  AddLine State, "  %count = load i64, ptr @ube.obj.failedcount"
  AddLine State, "  %size = load i64, ptr @ube.obj.failedsize"
  AddLine State, "  %full = icmp eq i64 %count, %size"
  AddLine State, "  br i1 %full, label %grow, label %put"
  AddLine State, "grow:"
  AddLine State, "  %twice = shl i64 %size, 1"
  AddLine State, "  %small = icmp ult i64 %twice, 16"
  AddLine State, "  %newsize = select i1 %small, i64 16, i64 %twice"
  AddLine State, "  %bytes = shl i64 %newsize, 3"
  AddLine State, "  %new = call ptr @ube.heap.allocate(i64 %bytes)"
  AddLine State, "  %none = icmp eq ptr %new, null"
  AddLine State, "  br i1 %none, label %nomemory, label %copy"
  AddLine State, "copy:"
  AddLine State, "  %old = load ptr, ptr @ube.obj.failed"
  AddLine State, "  br label %move"
  AddLine State, "move:"
  AddLine State, "  %i = phi i64 [ 0, %copy ], [ %inext, %moveone ]"
  AddLine State, "  %moved = icmp eq i64 %i, %count"
  AddLine State, "  br i1 %moved, label %swap, label %moveone"
  AddLine State, "moveone:"
  AddLine State, "  %from = getelementptr ptr, ptr %old, i64 %i"
  AddLine State, "  %item = load ptr, ptr %from"
  AddLine State, "  %to = getelementptr ptr, ptr %new, i64 %i"
  AddLine State, "  store ptr %item, ptr %to"
  AddLine State, "  %inext = add i64 %i, 1"
  AddLine State, "  br label %move"
  AddLine State, "swap:"
  AddLine State, "  %hadold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hadold, label %freeold, label %stored"
  AddLine State, "freeold:"
  AddLine State, "  call void @ube.heap.free(ptr %old)"
  AddLine State, "  br label %stored"
  AddLine State, "stored:"
  AddLine State, "  store ptr %new, ptr @ube.obj.failed"
  AddLine State, "  store i64 %newsize, ptr @ube.obj.failedsize"
  AddLine State, "  br label %put"
  AddLine State, "put:"
  AddLine State, "  %list = load ptr, ptr @ube.obj.failed"
  AddLine State, "  %at = getelementptr ptr, ptr %list, i64 %count"
  AddLine State, "  store ptr %p, ptr %at"
  AddLine State, "  %more = add i64 %count, 1"
  AddLine State, "  store atomic i64 %more, ptr @ube.obj.failedcount monotonic, align 8"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.failedlock)"
  AddLine State, "  ret i1 true"
  AddLine State, "nomemory:"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.failedlock)"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.addref(i64 %object) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %none = icmp eq i64 %object, 0"
  AddLine State, "  br i1 %none, label %done, label %add"
  AddLine State, "add:"
  AddLine State, "  %p = inttoptr i64 %object to ptr"
  AddLine State, "  %countp = getelementptr i8, ptr %p, i64 8"
  AddLine State, "  %old = atomicrmw add ptr %countp, i64 1 seq_cst"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.link(ptr %p) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.lock.enter(ptr @ube.obj.lock)"
  AddLine State, "  %head = load ptr, ptr @ube.obj.head"
  AddLine State, "  %prevp = getelementptr i8, ptr %p, i64 16"
  AddLine State, "  store ptr null, ptr %prevp"
  AddLine State, "  %nextp = getelementptr i8, ptr %p, i64 24"
  AddLine State, "  store ptr %head, ptr %nextp"
  AddLine State, "  %empty = icmp eq ptr %head, null"
  AddLine State, "  br i1 %empty, label %first, label %older"
  AddLine State, "older:"
  AddLine State, "  %headprevp = getelementptr i8, ptr %head, i64 16"
  AddLine State, "  store ptr %p, ptr %headprevp"
  AddLine State, "  br label %first"
  AddLine State, "first:"
  AddLine State, "  store ptr %p, ptr @ube.obj.head"
  AddLine State, "  %live = load i64, ptr @ube.obj.live"
  AddLine State, "  %more = add i64 %live, 1"
  AddLine State, "  store atomic i64 %more, ptr @ube.obj.live monotonic, align 8"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.lock)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.unlink(ptr %p) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.lock.enter(ptr @ube.obj.lock)"
  AddLine State, "  %live = load i64, ptr @ube.obj.live"
  AddLine State, "  %fewer = sub i64 %live, 1"
  AddLine State, "  store atomic i64 %fewer, ptr @ube.obj.live monotonic, align 8"
  AddLine State, "  %prevp = getelementptr i8, ptr %p, i64 16"
  AddLine State, "  %prev = load ptr, ptr %prevp"
  AddLine State, "  %nextp = getelementptr i8, ptr %p, i64 24"
  AddLine State, "  %next = load ptr, ptr %nextp"
  AddLine State, "  %hasnext = icmp ne ptr %next, null"
  AddLine State, "  br i1 %hasnext, label %fixnext, label %checkprev"
  AddLine State, "fixnext:"
  AddLine State, "  %nextprevp = getelementptr i8, ptr %next, i64 16"
  AddLine State, "  store ptr %prev, ptr %nextprevp"
  AddLine State, "  br label %checkprev"
  AddLine State, "checkprev:"
  AddLine State, "  %hasprev = icmp ne ptr %prev, null"
  AddLine State, "  br i1 %hasprev, label %fixprev, label %fixhead"
  AddLine State, "fixprev:"
  AddLine State, "  %prevnextp = getelementptr i8, ptr %prev, i64 24"
  AddLine State, "  store ptr %next, ptr %prevnextp"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.lock)"
  AddLine State, "  ret void"
  AddLine State, "fixhead:"
  AddLine State, "  store ptr %next, ptr @ube.obj.head"
  AddLine State, "  call void @ube.lock.leave(ptr @ube.obj.lock)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.terminate(ptr %ctx, ptr %p) {"
  AddLine State, "entry:"
  AddLine State, "  %failedcount = load atomic i64, ptr @ube.obj.failedcount monotonic, align 8"
  AddLine State, "  %anyfailed = icmp ne i64 %failedcount, 0"
  AddLine State, "  br i1 %anyfailed, label %checkfailed, label %find"
  AddLine State, "checkfailed:"
  AddLine State, "  %isfailed = call i1 @ube.obj.isfailed(ptr %p)"
  AddLine State, "  br i1 %isfailed, label %done, label %find"
  AddLine State, "find:"
  AddLine State, "  %vtable = load ptr, ptr %p"
  AddLine State, "  %metap = getelementptr i8, ptr %vtable, i64 -8"
  AddLine State, "  %meta = load ptr, ptr %metap"
  AddLine State, "  %terminatep = getelementptr i8, ptr %meta, i64 16"
  AddLine State, "  %terminate = load ptr, ptr %terminatep"
  AddLine State, "  %none = icmp eq ptr %terminate, null"
  AddLine State, "  br i1 %none, label %done, label %check"
  AddLine State, "check:"
  AddLine State, "  %framepp = getelementptr i8, ptr %meta, i64 32"
  AddLine State, "  %framep = load ptr, ptr %framepp"
  AddLine State, "  %frame = load i64, ptr %framep"
  AddLine State, "  %sp = call ptr @llvm.frameaddress.p0(i32 0)"
  AddLine State, "  %at = ptrtoint ptr %sp to i64"
  AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  %limit = load i64, ptr %limitp"
  AddLine State, "  %need = add i64 %limit, %frame"
  AddLine State, "  %deep = icmp ult i64 %at, %need"
  AddLine State, "  br i1 %deep, label %done, label %run"
  AddLine State, "run:"
  AddLine State, "  %number = load i32, ptr %ctx"
  AddLine State, "  %wasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  %was = load i8, ptr %wasp"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %raising = load i8, ptr %raisingp"
  AddLine State, "  %hastextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  %hastext = load i8, ptr %hastextp"
  AddLine State, "  %textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_TEXT)
  AddLine State, "  %text = load i64, ptr %textp"
  AddLine State, "  %srckindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
  AddLine State, "  %srckind = load i8, ptr %srckindp"
  AddLine State, "  %srctextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE)
  AddLine State, "  %srctext = load i64, ptr %srctextp"
  AddLine State, "  %hashelpp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
  AddLine State, "  %hashelp = load i8, ptr %hashelpp"
  AddLine State, "  %helptextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_FILE)
  AddLine State, "  %helptext = load i64, ptr %helptextp"
  AddLine State, "  %helpctxp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
  AddLine State, "  %helpctx = load i32, ptr %helpctxp"
  AddLine State, "  %freep = getelementptr i8, ptr %meta, i64 " & CStr(META_STRING_FREE)
  AddLine State, "  %free = load ptr, ptr %freep"
  AddLine State, "  %canfree = icmp ne ptr %free, null"
  AddLine State, "  br i1 %canfree, label %owntext, label %call"
  'Its own copy of the caller's description, made as @ube.string.free.some calls StringFree; StringCopy's error
  '7 (no memory) is undone, and Class_Terminate then sees no description of the program's own.
  AddLine State, "owntext:"
  AddLine State, "  %hasany = icmp ne i8 %hastext, 0"
  AddLine State, "  %textany = icmp ne i64 %text, 0"
  AddLine State, "  %needcopy = and i1 %hasany, %textany"
  AddLine State, "  br i1 %needcopy, label %copytext, label %starttext"
  AddLine State, "copytext:"
  AddLine State, "  %copyp = getelementptr i8, ptr %meta, i64 " & CStr(META_STRING_COPY)
  AddLine State, "  %copy = load ptr, ptr %copyp"
  AddLine State, "  %copylimit = load i64, ptr %limitp"
  AddLine State, "  %copylower = sub i64 %copylimit, " & CStr(LIBRARY_STACK)
  AddLine State, "  store i64 %copylower, ptr %limitp"
  AddLine State, "  %copied = notail call i64 %copy(ptr %ctx, i64 %text)"
  AddLine State, "  store i64 %copylimit, ptr %limitp"
  AddLine State, "  %copyok = icmp ne i64 %copied, 0"
  AddLine State, "  %inhastext = select i1 %copyok, i8 %hastext, i8 0"
  AddLine State, "  store i32 %number, ptr %ctx"
  AddLine State, "  store i8 %was, ptr %wasp"
  AddLine State, "  store i8 %inhastext, ptr %hastextp"
  AddLine State, "  br label %starttext"
  AddLine State, "starttext:"
  AddLine State, "  %intext = phi i64 [ 0, %owntext ], [ %copied, %copytext ]"
  AddLine State, "  %indeschas = phi i8 [ %hastext, %owntext ], [ %inhastext, %copytext ]"
  AddLine State, "  store i64 %intext, ptr %textp"
  'Its own copies of the source and help file the caller gave, made the same way (a failed copy: none).
  AddLine State, "  %srcown = icmp eq i8 %srckind, " & CStr(ERR_SOURCE_OWN)
  AddLine State, "  %srcany = icmp ne i64 %srctext, 0"
  AddLine State, "  %srcneed = and i1 %srcown, %srcany"
  AddLine State, "  br i1 %srcneed, label %copysource, label %startsource"
  AddLine State, "copysource:"
  AddLine State, "  %copysp = getelementptr i8, ptr %meta, i64 " & CStr(META_STRING_COPY)
  AddLine State, "  %copys = load ptr, ptr %copysp"
  AddLine State, "  %srclimit = load i64, ptr %limitp"
  AddLine State, "  %srclower = sub i64 %srclimit, " & CStr(LIBRARY_STACK)
  AddLine State, "  store i64 %srclower, ptr %limitp"
  AddLine State, "  %srccopied = notail call i64 %copys(ptr %ctx, i64 %srctext)"
  AddLine State, "  store i64 %srclimit, ptr %limitp"
  AddLine State, "  %srcok = icmp ne i64 %srccopied, 0"
  AddLine State, "  %srccopykind = select i1 %srcok, i8 " & CStr(ERR_SOURCE_OWN) & ", i8 " & CStr(ERR_SOURCE_NONE)
  AddLine State, "  br label %startsource"
  AddLine State, "startsource:"
  AddLine State, "  %insrc = phi i64 [ 0, %starttext ], [ %srccopied, %copysource ]"
  AddLine State, "  %insrckind = phi i8 [ %srckind, %starttext ], [ %srccopykind, %copysource ]"
  AddLine State, "  store i64 %insrc, ptr %srctextp"
  AddLine State, "  %helpown = icmp ne i8 %hashelp, 0"
  AddLine State, "  %helpany = icmp ne i64 %helptext, 0"
  AddLine State, "  %helpneed = and i1 %helpown, %helpany"
  AddLine State, "  br i1 %helpneed, label %copyhelp, label %starthelp"
  AddLine State, "copyhelp:"
  AddLine State, "  %copyhp = getelementptr i8, ptr %meta, i64 " & CStr(META_STRING_COPY)
  AddLine State, "  %copyh = load ptr, ptr %copyhp"
  AddLine State, "  %helplimit = load i64, ptr %limitp"
  AddLine State, "  %helplower = sub i64 %helplimit, " & CStr(LIBRARY_STACK)
  AddLine State, "  store i64 %helplower, ptr %limitp"
  AddLine State, "  %helpcopied = notail call i64 %copyh(ptr %ctx, i64 %helptext)"
  AddLine State, "  store i64 %helplimit, ptr %limitp"
  AddLine State, "  %helpok = icmp ne i64 %helpcopied, 0"
  AddLine State, "  %helpcopyhas = zext i1 %helpok to i8"
  AddLine State, "  br label %starthelp"
  AddLine State, "starthelp:"
  AddLine State, "  %inhelp = phi i64 [ 0, %startsource ], [ %helpcopied, %copyhelp ]"
  AddLine State, "  %inhashelp = phi i8 [ %hashelp, %startsource ], [ %helpcopyhas, %copyhelp ]"
  AddLine State, "  store i64 %inhelp, ptr %helptextp"
  'What a failed copy (error 7) changed in Err goes back.
  AddLine State, "  store i32 %number, ptr %ctx"
  AddLine State, "  store i8 %was, ptr %wasp"
  AddLine State, "  store i8 %indeschas, ptr %hastextp"
  AddLine State, "  store i8 %insrckind, ptr %srckindp"
  AddLine State, "  store i8 %inhashelp, ptr %hashelpp"
  AddLine State, "  store i32 %helpctx, ptr %helpctxp"
  AddLine State, "  br label %call"
  AddLine State, "call:"
  AddLine State, "  store i8 0, ptr %raisingp"
  AddLine State, "  notail call void %terminate(ptr %ctx, ptr %p)"
  AddLine State, "  store i32 %number, ptr %ctx"
  AddLine State, "  store i8 %was, ptr %wasp"
  AddLine State, "  store i8 %raising, ptr %raisingp"
  AddLine State, "  store i8 %hastext, ptr %hastextp"
  AddLine State, "  store i8 %srckind, ptr %srckindp"
  AddLine State, "  store i8 %hashelp, ptr %hashelpp"
  AddLine State, "  store i32 %helpctx, ptr %helpctxp"
  AddLine State, "  br i1 %canfree, label %restoretext, label %done"
  AddLine State, "restoretext:"
  AddLine State, "  %lefttext = load i64, ptr %textp"
  AddLine State, "  store i64 %text, ptr %textp"
  'What it leaves may be LastError's, which then keeps it (@ube.errtext.drop); its source and help file are
  'freed.
  AddLine State, "  call void @ube.errtext.drop(ptr %ctx, i64 %lefttext, ptr %free)"
  AddLine State, "  %leftsrc = load i64, ptr %srctextp"
  AddLine State, "  store i64 %srctext, ptr %srctextp"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %leftsrc, ptr %free)"
  AddLine State, "  %lefthelp = load i64, ptr %helptextp"
  AddLine State, "  store i64 %helptext, ptr %helptextp"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %lefthelp, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.end(ptr %ctx, ptr %p, i1 %terminate) {"
  AddLine State, "entry:"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %raising = load i8, ptr %raisingp"
  AddLine State, "  store i8 0, ptr %raisingp"
  AddLine State, "  br i1 %terminate, label %run, label %fields"
  AddLine State, "run:"
  AddLine State, "  call void @ube.obj.terminate(ptr %ctx, ptr %p)"
  AddLine State, "  br label %fields"
  AddLine State, "fields:"
  AddLine State, "  %vtable = load ptr, ptr %p"
  AddLine State, "  %metap = getelementptr i8, ptr %vtable, i64 -8"
  AddLine State, "  %meta = load ptr, ptr %metap"
  AddLine State, "  %fieldsp = getelementptr i8, ptr %meta, i64 24"
  AddLine State, "  %empty = load ptr, ptr %fieldsp"
  AddLine State, "  call void %empty(ptr %ctx, ptr %p)"
  AddLine State, "  call void @ube.obj.forget(ptr %p)"
  AddLine State, "  call void @ube.heap.free(ptr %p)"
  AddLine State, "  store i8 %raising, ptr %raisingp"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.release(ptr %ctx, i64 %object) alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %none = icmp eq i64 %object, 0"
  AddLine State, "  br i1 %none, label %done, label %some"
  AddLine State, "some:"
  AddLine State, "  call void @ube.obj.release.some(ptr %ctx, i64 %object)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.release.some(ptr %ctx, i64 %object) {"
  AddLine State, "entry:"
  AddLine State, "  %objdepthp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_OBJECT_DEPTH)
  AddLine State, "  %objwaitingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_OBJECT_WAITING)
  AddLine State, "  %none = icmp eq i64 %object, 0"
  AddLine State, "  br i1 %none, label %done, label %count"
  AddLine State, "count:"
  AddLine State, "  %p = inttoptr i64 %object to ptr"
  AddLine State, "  %countp = getelementptr i8, ptr %p, i64 8"
  AddLine State, "  %old = atomicrmw sub ptr %countp, i64 1 seq_cst"
  AddLine State, "  %last = icmp eq i64 %old, 1"
  AddLine State, "  br i1 %last, label %ending, label %done"
  AddLine State, "ending:"
  AddLine State, "  %ended = load atomic i8, ptr @ube.obj.ending monotonic, align 1"
  AddLine State, "  %after = icmp ne i8 %ended, 0"
  AddLine State, "  br i1 %after, label %done, label %unlink"
  AddLine State, "unlink:"
  AddLine State, "  call void @ube.obj.unlink(ptr %p)"
  AddLine State, "  %sp = call ptr @llvm.frameaddress.p0(i32 0)"
  AddLine State, "  %at = ptrtoint ptr %sp to i64"
  AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  %limit = load i64, ptr %limitp"
  AddLine State, "  %need = add i64 %limit, " & CStr(LIBRARY_STACK * 2)
  AddLine State, "  %low = icmp ult i64 %at, %need"
  'Also when objects end inside objects ending more than OBJECT_NESTING deep: a program whose memory is
  'limited (a job) may not get the stack pages a long chain would use (found 2026-12-12: a chain of 300000
  'in 64 MB crashed).
  AddLine State, "  %depth = load i64, ptr %objdepthp"
  AddLine State, "  %nested = icmp uge i64 %depth, " & CStr(OBJECT_NESTING)
  AddLine State, "  %deep = or i1 %low, %nested"
  AddLine State, "  br i1 %deep, label %wait, label %now"
  AddLine State, "wait:"
  AddLine State, "  %waiting = load ptr, ptr %objwaitingp"
  AddLine State, "  %waitnextp = getelementptr i8, ptr %p, i64 24"
  AddLine State, "  store ptr %waiting, ptr %waitnextp"
  AddLine State, "  store ptr %p, ptr %objwaitingp"
  AddLine State, "  br label %done"
  AddLine State, "now:"
  AddLine State, "  %deeper = add i64 %depth, 1"
  AddLine State, "  store i64 %deeper, ptr %objdepthp"
  AddLine State, "  call void @ube.obj.end(ptr %ctx, ptr %p, i1 true)"
  AddLine State, "  store i64 %depth, ptr %objdepthp"
  AddLine State, "  %outermost = icmp eq i64 %depth, 0"
  AddLine State, "  br i1 %outermost, label %drain, label %done"
  AddLine State, "drain:"
  AddLine State, "  %next = load ptr, ptr %objwaitingp"
  AddLine State, "  %empty = icmp eq ptr %next, null"
  AddLine State, "  br i1 %empty, label %done, label %one"
  AddLine State, "one:"
  AddLine State, "  %nextnextp = getelementptr i8, ptr %next, i64 24"
  AddLine State, "  %nextnext = load ptr, ptr %nextnextp"
  AddLine State, "  store ptr %nextnext, ptr %objwaitingp"
  AddLine State, "  store i64 1, ptr %objdepthp"
  AddLine State, "  call void @ube.obj.end(ptr %ctx, ptr %next, i1 true)"
  AddLine State, "  store i64 0, ptr %objdepthp"
  AddLine State, "  br label %drain"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.obj.leftovers(ptr %ctx) {"
  AddLine State, "entry:"
  'No collecting any more: what is left ends here, as in VB6.
  AddLine State, "  store i8 1, ptr @ube.gc.busy"
  AddLine State, "  %first = load ptr, ptr @ube.obj.head"
  AddLine State, "  br label %hold"
  AddLine State, "hold:"
  AddLine State, "  %held = phi ptr [ %first, %entry ], [ %heldnext, %holdone ]"
  AddLine State, "  %heldnone = icmp eq ptr %held, null"
  AddLine State, "  br i1 %heldnone, label %start, label %holdone"
  AddLine State, "holdone:"
  AddLine State, "  %countp = getelementptr i8, ptr %held, i64 8"
  AddLine State, "  %old = atomicrmw add ptr %countp, i64 4611686018427387904 seq_cst"
  AddLine State, "  %heldnextp = getelementptr i8, ptr %held, i64 24"
  AddLine State, "  %heldnext = load ptr, ptr %heldnextp"
  AddLine State, "  br label %hold"
  AddLine State, "start:"
  AddLine State, "  br label %walk"
  AddLine State, "walk:"
  AddLine State, "  %q = phi ptr [ %first, %start ], [ %qnext, %walkone ]"
  AddLine State, "  %qnone = icmp eq ptr %q, null"
  AddLine State, "  br i1 %qnone, label %done, label %walkone"
  AddLine State, "walkone:"
  AddLine State, "  call void @ube.obj.terminate(ptr %ctx, ptr %q)"
  AddLine State, "  %qnextp = getelementptr i8, ptr %q, i64 24"
  AddLine State, "  %qnext = load ptr, ptr %qnextp"
  AddLine State, "  br label %walk"
  AddLine State, "done:"
  AddLine State, "  store atomic i8 1, ptr @ube.obj.ending monotonic, align 1"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes the routines that keep the run time's shared state safe with several threads (T43):
'@ube.thread.enter(count) counts a thread that starts to run the program's code (count 1; 0 for the main thread,
'which counts from the start) in @ube.threads.running, then waits while the cycle collector runs
'(@ube.gc.running): the collector runs only while the main thread alone runs the program's code, and both sides
'write their own flag before they read the other's, so one of them always sees the other (@ube.gc.collect).
'@ube.lock.enter(lock) takes a lock (an i32, 0 when free): it tries again with a pause, after 64 tries letting
'other threads run (@ube.thread.yield, the target's), after 256 sleeping 1 ms between tries (@ube.thread.sleep), so
'a thread that waits long (for a lock the library holds while another thread waits for typed input) uses no CPU.
'@ube.lock.leave(lock) frees it. The run time's own locks are held for a few instructions; the library's
'(LockEnter, NODE_LOCK) longer, never while it calls the program's code.
Private Sub EmitThreadRoutines(State As EmitState)
  AddLine State, ""
  AddLine State, "define internal void @ube.thread.enter(i64 %count) noinline nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %in = atomicrmw add ptr @ube.threads.running, i64 %count seq_cst"
  AddLine State, "  br label %look"
  AddLine State, "look:"
  AddLine State, "  %collecting = load atomic i8, ptr @ube.gc.running seq_cst, align 1"
  AddLine State, "  %wait = icmp ne i8 %collecting, 0"
  AddLine State, "  br i1 %wait, label %yield, label %done"
  AddLine State, "yield:"
  AddLine State, "  call void @ube.thread.yield()"
  AddLine State, "  br label %look"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.lock.enter(ptr %lock) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %pair = cmpxchg ptr %lock, i32 0, i32 1 acquire monotonic, align 4"
  AddLine State, "  %got = extractvalue { i32, i1 } %pair, 1"
  AddLine State, "  br i1 %got, label %done, label %wait"
  AddLine State, "wait:"
  AddLine State, "  call void @ube.lock.wait(ptr %lock)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.lock.wait(ptr %lock) noinline cold nounwind {"
  AddLine State, "entry:"
  AddLine State, "  br label %try"
  AddLine State, "try:"
  AddLine State, "  %tries = phi i32 [ 0, %entry ], [ %more, %paused ], [ %more, %yielded ]"
  AddLine State, "  %now = load atomic i32, ptr %lock monotonic, align 4"
  AddLine State, "  %free = icmp eq i32 %now, 0"
  AddLine State, "  br i1 %free, label %take, label %busy"
  AddLine State, "take:"
  AddLine State, "  %pair = cmpxchg ptr %lock, i32 0, i32 1 acquire monotonic, align 4"
  AddLine State, "  %got = extractvalue { i32, i1 } %pair, 1"
  AddLine State, "  br i1 %got, label %done, label %busy"
  AddLine State, "busy:"
  AddLine State, "  %more = add i32 %tries, 1"
  AddLine State, "  %long = icmp ugt i32 %more, 64"
  AddLine State, "  br i1 %long, label %slow, label %pause"
  AddLine State, "pause:"
  AddLine State, "  call void asm sideeffect ""pause"", """"()"
  AddLine State, "  br label %paused"
  AddLine State, "paused:"
  AddLine State, "  br label %try"
  AddLine State, "slow:"
  AddLine State, "  %verylong = icmp ugt i32 %more, 256"
  AddLine State, "  br i1 %verylong, label %sleep, label %yield"
  AddLine State, "sleep:"
  AddLine State, "  call void @ube.thread.sleep()"
  AddLine State, "  br label %yielded"
  AddLine State, "yield:"
  AddLine State, "  call void @ube.thread.yield()"
  AddLine State, "  br label %yielded"
  AddLine State, "yielded:"
  AddLine State, "  br label %try"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.lock.leave(ptr %lock) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  store atomic i32 0, ptr %lock release, align 4"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes the cycle collector (owner, 2026-12-12: "Collector + VB6 at end"): objects that only hold each other
'(a cycle nothing else reaches) end while the program runs, not only at its end.
'@ube.gc.child(object, mode) is what a class's visit routine (@m<c>.visit, META_VISIT) does with each object its
'fields hold: mode 1 takes a reference away, 2 gives it back, 3 marks the object and puts it on the mark stack
'(@ube.gc.push; without memory for the stack the collector frees nothing: @ube.gc.failed).
'@ube.gc.visit(object, mode) calls the object's visit routine.
'@ube.gc.collect(ctx), from a New when @ube.obj.live reaches @ube.gc.next: with the references the objects in
'the list hold of each other taken away, an object whose count is still above 0 is held from outside (a
'variable, a temporary, an object that is ending, a field the visit routines do not show: such an object is
'kept, never freed too early); every object reached from those is marked; the references are given back. The
'objects not marked are cycles nothing reaches: out of the list, held (COLLECT_HOLD), their Class_Terminates run
'(newest first, as at the program's end), then their fields are emptied (their objects lose a reference), then
'each is freed; one whose Terminate made it reachable again (stored Me) keeps living, emptied. It does nothing
'while it runs already, or once the program is ending (@ube.obj.leftovers), or while a thread other than the main one runs the program's code (T43: @ube.threads.running; it holds @ube.gc.running meanwhile, which @ube.thread.enter waits for).
Private Sub EmitCollectorRoutines(State As EmitState)
  AddLine State, ""
  AddLine State, "@ube.gc.busy = internal global i8 0"
  AddLine State, "@ube.gc.running = internal global i8 0, align 1"
  AddLine State, "@ube.gc.failed = internal global i8 0"
  AddLine State, "@ube.gc.next = internal global i64 " & CStr(COLLECT_START)
  AddLine State, "@ube.gc.stack = internal global ptr null"
  AddLine State, "@ube.gc.size = internal global i64 0"
  AddLine State, "@ube.gc.top = internal global i64 0"
  AddLine State, ""
  AddLine State, "define internal void @ube.gc.push(ptr %p) {"
  AddLine State, "entry:"
  AddLine State, "  %top = load i64, ptr @ube.gc.top"
  AddLine State, "  %size = load i64, ptr @ube.gc.size"
  AddLine State, "  %full = icmp eq i64 %top, %size"
  AddLine State, "  br i1 %full, label %grow, label %put"
  AddLine State, "grow:"
  AddLine State, "  %twice = shl i64 %size, 1"
  AddLine State, "  %small = icmp ult i64 %twice, 1024"
  AddLine State, "  %newsize = select i1 %small, i64 1024, i64 %twice"
  AddLine State, "  %bytes = shl i64 %newsize, 3"
  AddLine State, "  %new = call ptr @ube.heap.allocate(i64 %bytes)"
  AddLine State, "  %nomemory = icmp eq ptr %new, null"
  AddLine State, "  br i1 %nomemory, label %failed, label %move"
  AddLine State, "failed:"
  AddLine State, "  store i8 1, ptr @ube.gc.failed"
  AddLine State, "  ret void"
  AddLine State, "move:"
  AddLine State, "  %old = load ptr, ptr @ube.gc.stack"
  AddLine State, "  %hadold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hadold, label %copy, label %stored"
  AddLine State, "copy:"
  AddLine State, "  %oldbytes = shl i64 %top, 3"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %new, ptr %old, i64 %oldbytes, i1 false)"
  AddLine State, "  call void @ube.heap.free(ptr %old)"
  AddLine State, "  br label %stored"
  AddLine State, "stored:"
  AddLine State, "  store ptr %new, ptr @ube.gc.stack"
  AddLine State, "  store i64 %newsize, ptr @ube.gc.size"
  AddLine State, "  br label %put"
  AddLine State, "put:"
  AddLine State, "  %stack = load ptr, ptr @ube.gc.stack"
  AddLine State, "  %slot = getelementptr ptr, ptr %stack, i64 %top"
  AddLine State, "  store ptr %p, ptr %slot"
  AddLine State, "  %next = add i64 %top, 1"
  AddLine State, "  store i64 %next, ptr @ube.gc.top"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.gc.child(i64 %object, i64 %mode) {"
  AddLine State, "entry:"
  AddLine State, "  %none = icmp eq i64 %object, 0"
  AddLine State, "  br i1 %none, label %done, label %some"
  AddLine State, "some:"
  AddLine State, "  %p = inttoptr i64 %object to ptr"
  AddLine State, "  %countp = getelementptr i8, ptr %p, i64 8"
  AddLine State, "  %count = load i64, ptr %countp"
  AddLine State, "  switch i64 %mode, label %mark [ i64 1, label %down i64 2, label %up ]"
  AddLine State, "down:"
  AddLine State, "  %less = sub i64 %count, 1"
  AddLine State, "  store i64 %less, ptr %countp"
  AddLine State, "  br label %done"
  AddLine State, "up:"
  AddLine State, "  %more = add i64 %count, 1"
  AddLine State, "  store i64 %more, ptr %countp"
  AddLine State, "  br label %done"
  AddLine State, "mark:"
  AddLine State, "  %bit = and i64 %count, " & COLLECT_MARK
  AddLine State, "  %marked = icmp ne i64 %bit, 0"
  AddLine State, "  br i1 %marked, label %done, label %reached"
  AddLine State, "reached:"
  AddLine State, "  %with = or i64 %count, " & COLLECT_MARK
  AddLine State, "  store i64 %with, ptr %countp"
  AddLine State, "  call void @ube.gc.push(ptr %p)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.gc.visit(ptr %p, i64 %mode) {"
  AddLine State, "entry:"
  AddLine State, "  %vtable = load ptr, ptr %p"
  AddLine State, "  %metap = getelementptr i8, ptr %vtable, i64 -8"
  AddLine State, "  %meta = load ptr, ptr %metap"
  AddLine State, "  %visitp = getelementptr i8, ptr %meta, i64 " & CStr(META_VISIT)
  AddLine State, "  %visit = load ptr, ptr %visitp"
  AddLine State, "  call void %visit(ptr %p, i64 %mode)"
  AddLine State, "  ret void"
  AddLine State, "}"
  EmitCollectRoutine State
End Sub

'Writes @ube.gc.collect (EmitCollectorRoutines).
Private Sub EmitCollectRoutine(State As EmitState)
  AddLine State, ""
  AddLine State, "define internal void @ube.gc.collect(ptr %ctx) {"
  AddLine State, "entry:"
  AddLine State, "  %gheadp = alloca ptr"
  AddLine State, "  %gtailp = alloca ptr"
  AddLine State, "  store ptr null, ptr %gheadp"
  AddLine State, "  store ptr null, ptr %gtailp"
  AddLine State, "  %busy = load i8, ptr @ube.gc.busy"
  AddLine State, "  %ended = load i8, ptr @ube.obj.ending"
  AddLine State, "  %either = or i8 %busy, %ended"
  AddLine State, "  %skip = icmp ne i8 %either, 0"
  AddLine State, "  br i1 %skip, label %out, label %start"
  AddLine State, "start:"
  'Only while the main thread alone runs the program's code (@ube.thread.enter waits meanwhile).
  AddLine State, "  store atomic i8 1, ptr @ube.gc.running seq_cst, align 1"
  AddLine State, "  %threads = load atomic i64, ptr @ube.threads.running seq_cst, align 8"
  AddLine State, "  %alone = icmp eq i64 %threads, 1"
  AddLine State, "  br i1 %alone, label %begin, label %notalone"
  AddLine State, "notalone:"
  AddLine State, "  store atomic i8 0, ptr @ube.gc.running seq_cst, align 1"
  AddLine State, "  br label %out"
  AddLine State, "begin:"
  AddLine State, "  store i8 1, ptr @ube.gc.busy"
  AddLine State, "  store i8 0, ptr @ube.gc.failed"
  AddLine State, "  store i64 0, ptr @ube.gc.top"
  AddLine State, "  %first = load ptr, ptr @ube.obj.head"
  AddLine State, "  br label %down"
  'Every reference an object in the list holds of another is taken away.
  AddLine State, "down:"
  AddLine State, "  %d = phi ptr [ %first, %begin ], [ %dnext, %downone ]"
  AddLine State, "  %dnone = icmp eq ptr %d, null"
  AddLine State, "  br i1 %dnone, label %roots, label %downone"
  AddLine State, "downone:"
  AddLine State, "  call void @ube.gc.visit(ptr %d, i64 1)"
  AddLine State, "  %dnextp = getelementptr i8, ptr %d, i64 24"
  AddLine State, "  %dnext = load ptr, ptr %dnextp"
  AddLine State, "  br label %down"
  'An object still counted is held from outside: it and all it reaches are marked.
  AddLine State, "roots:"
  AddLine State, "  %r = phi ptr [ %first, %down ], [ %rnext, %rootnext ]"
  AddLine State, "  %rnone = icmp eq ptr %r, null"
  AddLine State, "  br i1 %rnone, label %up, label %rootone"
  AddLine State, "rootone:"
  AddLine State, "  %rcountp = getelementptr i8, ptr %r, i64 8"
  AddLine State, "  %rcount = load i64, ptr %rcountp"
  AddLine State, "  %rheld = icmp ne i64 %rcount, 0"
  AddLine State, "  %rbit = and i64 %rcount, " & COLLECT_MARK
  AddLine State, "  %rnew = icmp eq i64 %rbit, 0"
  AddLine State, "  %rroot = and i1 %rheld, %rnew"
  AddLine State, "  br i1 %rroot, label %rootmark, label %rootnext"
  AddLine State, "rootmark:"
  AddLine State, "  %rwith = or i64 %rcount, " & COLLECT_MARK
  AddLine State, "  store i64 %rwith, ptr %rcountp"
  AddLine State, "  call void @ube.gc.push(ptr %r)"
  AddLine State, "  br label %drain"
  AddLine State, "drain:"
  AddLine State, "  %top = load i64, ptr @ube.gc.top"
  AddLine State, "  %drained = icmp eq i64 %top, 0"
  AddLine State, "  br i1 %drained, label %rootnext, label %pop"
  AddLine State, "pop:"
  AddLine State, "  %below = sub i64 %top, 1"
  AddLine State, "  store i64 %below, ptr @ube.gc.top"
  AddLine State, "  %stack = load ptr, ptr @ube.gc.stack"
  AddLine State, "  %slot = getelementptr ptr, ptr %stack, i64 %below"
  AddLine State, "  %o = load ptr, ptr %slot"
  AddLine State, "  call void @ube.gc.visit(ptr %o, i64 3)"
  AddLine State, "  br label %drain"
  AddLine State, "rootnext:"
  AddLine State, "  %rnextp = getelementptr i8, ptr %r, i64 24"
  AddLine State, "  %rnext = load ptr, ptr %rnextp"
  AddLine State, "  br label %roots"
  'The references are given back.
  AddLine State, "up:"
  AddLine State, "  %u = phi ptr [ %first, %roots ], [ %unext, %upone ]"
  AddLine State, "  %unone = icmp eq ptr %u, null"
  AddLine State, "  br i1 %unone, label %sortstart, label %upone"
  AddLine State, "upone:"
  AddLine State, "  call void @ube.gc.visit(ptr %u, i64 2)"
  AddLine State, "  %unextp = getelementptr i8, ptr %u, i64 24"
  AddLine State, "  %unext = load ptr, ptr %unextp"
  AddLine State, "  br label %up"
  'The marked objects lose their mark; the others leave the list for the list of cycles, in the same order.
  AddLine State, "sortstart:"
  AddLine State, "  %failedflag = load i8, ptr @ube.gc.failed"
  AddLine State, "  %keepall = icmp ne i8 %failedflag, 0"
  AddLine State, "  br label %sort"
  AddLine State, "sort:"
  AddLine State, "  %s = phi ptr [ %first, %sortstart ], [ %snext, %sortkeep ], [ %snext, %gset ]"
  AddLine State, "  %snone = icmp eq ptr %s, null"
  AddLine State, "  br i1 %snone, label %ending, label %sortone"
  AddLine State, "sortone:"
  AddLine State, "  %snextp = getelementptr i8, ptr %s, i64 24"
  AddLine State, "  %snext = load ptr, ptr %snextp"
  AddLine State, "  %scountp = getelementptr i8, ptr %s, i64 8"
  AddLine State, "  %scount = load i64, ptr %scountp"
  AddLine State, "  %sbit = and i64 %scount, " & COLLECT_MARK
  AddLine State, "  %smarked = icmp ne i64 %sbit, 0"
  AddLine State, "  %skeep = or i1 %smarked, %keepall"
  AddLine State, "  br i1 %skeep, label %sortkeep, label %sortcycle"
  AddLine State, "sortkeep:"
  AddLine State, "  %sclear = and i64 %scount, " & COLLECT_UNMARK
  AddLine State, "  store i64 %sclear, ptr %scountp"
  AddLine State, "  br label %sort"
  AddLine State, "sortcycle:"
  AddLine State, "  call void @ube.obj.unlink(ptr %s)"
  AddLine State, "  store ptr null, ptr %snextp"
  AddLine State, "  %gtail = load ptr, ptr %gtailp"
  AddLine State, "  %gfirst = icmp eq ptr %gtail, null"
  AddLine State, "  br i1 %gfirst, label %ghead, label %gappend"
  AddLine State, "ghead:"
  AddLine State, "  store ptr %s, ptr %gheadp"
  AddLine State, "  br label %gset"
  AddLine State, "gappend:"
  AddLine State, "  %gtailnextp = getelementptr i8, ptr %gtail, i64 24"
  AddLine State, "  store ptr %s, ptr %gtailnextp"
  AddLine State, "  br label %gset"
  AddLine State, "gset:"
  AddLine State, "  store ptr %s, ptr %gtailp"
  AddLine State, "  br label %sort"
  'The cycles: held, then their Terminates, then their fields, then their memory.
  AddLine State, "ending:"
  AddLine State, "  %g0 = load ptr, ptr %gheadp"
  AddLine State, "  %nocycles = icmp eq ptr %g0, null"
  AddLine State, "  br i1 %nocycles, label %finish, label %hold"
  AddLine State, "hold:"
  AddLine State, "  %h = phi ptr [ %g0, %ending ], [ %hnext, %holdone ]"
  AddLine State, "  %hnone = icmp eq ptr %h, null"
  AddLine State, "  br i1 %hnone, label %terminates, label %holdone"
  AddLine State, "holdone:"
  AddLine State, "  %hcountp = getelementptr i8, ptr %h, i64 8"
  AddLine State, "  %hcount = load i64, ptr %hcountp"
  AddLine State, "  %hheld = add i64 %hcount, " & COLLECT_HOLD
  AddLine State, "  store i64 %hheld, ptr %hcountp"
  AddLine State, "  %hnextp = getelementptr i8, ptr %h, i64 24"
  AddLine State, "  %hnext = load ptr, ptr %hnextp"
  AddLine State, "  br label %hold"
  AddLine State, "terminates:"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %raising = load i8, ptr %raisingp"
  AddLine State, "  store i8 0, ptr %raisingp"
  AddLine State, "  br label %term"
  AddLine State, "term:"
  AddLine State, "  %t = phi ptr [ %g0, %terminates ], [ %tnext, %termone ]"
  AddLine State, "  %tnone = icmp eq ptr %t, null"
  AddLine State, "  br i1 %tnone, label %empty, label %termone"
  AddLine State, "termone:"
  AddLine State, "  call void @ube.obj.terminate(ptr %ctx, ptr %t)"
  AddLine State, "  %tnextp = getelementptr i8, ptr %t, i64 24"
  AddLine State, "  %tnext = load ptr, ptr %tnextp"
  AddLine State, "  br label %term"
  AddLine State, "empty:"
  AddLine State, "  %e = phi ptr [ %g0, %term ], [ %enext, %emptyone ]"
  AddLine State, "  %enone = icmp eq ptr %e, null"
  AddLine State, "  br i1 %enone, label %free, label %emptyone"
  AddLine State, "emptyone:"
  AddLine State, "  %evtable = load ptr, ptr %e"
  AddLine State, "  %emetap = getelementptr i8, ptr %evtable, i64 -8"
  AddLine State, "  %emeta = load ptr, ptr %emetap"
  AddLine State, "  %efieldsp = getelementptr i8, ptr %emeta, i64 24"
  AddLine State, "  %efields = load ptr, ptr %efieldsp"
  AddLine State, "  call void %efields(ptr %ctx, ptr %e)"
  'All 0 again, as after New: one whose Terminate stored Me lives on, and its fields must not point to what was
  'given back.
  AddLine State, "  %esizep = getelementptr i8, ptr %emeta, i64 8"
  AddLine State, "  %esize = load i64, ptr %esizep"
  AddLine State, "  %efieldbytes = sub i64 %esize, " & CStr(OBJECT_HEADER)
  AddLine State, "  %efieldstart = getelementptr i8, ptr %e, i64 " & CStr(OBJECT_HEADER)
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %efieldstart, i8 0, i64 %efieldbytes, i1 false)"
  AddLine State, "  %enextp = getelementptr i8, ptr %e, i64 24"
  AddLine State, "  %enext = load ptr, ptr %enextp"
  AddLine State, "  br label %empty"
  AddLine State, "free:"
  AddLine State, "  %f = phi ptr [ %g0, %empty ], [ %fnext, %freed ], [ %fnext, %kept ]"
  AddLine State, "  %fnone = icmp eq ptr %f, null"
  AddLine State, "  br i1 %fnone, label %restore, label %freeone"
  AddLine State, "freeone:"
  AddLine State, "  %fnextp = getelementptr i8, ptr %f, i64 24"
  AddLine State, "  %fnext = load ptr, ptr %fnextp"
  AddLine State, "  %fcountp = getelementptr i8, ptr %f, i64 8"
  AddLine State, "  %fcount = load i64, ptr %fcountp"
  AddLine State, "  %fleft = sub i64 %fcount, " & COLLECT_HOLD
  AddLine State, "  store i64 %fleft, ptr %fcountp"
  AddLine State, "  %fgone = icmp eq i64 %fleft, 0"
  AddLine State, "  br i1 %fgone, label %freed, label %kept"
  AddLine State, "freed:"
  AddLine State, "  call void @ube.obj.forget(ptr %f)"
  AddLine State, "  call void @ube.heap.free(ptr %f)"
  AddLine State, "  br label %free"
  AddLine State, "kept:"
  AddLine State, "  call void @ube.obj.link(ptr %f)"
  AddLine State, "  br label %free"
  AddLine State, "restore:"
  AddLine State, "  store i8 %raising, ptr %raisingp"
  AddLine State, "  br label %finish"
  'The mark stack goes back; the next collection waits until twice as many objects are alive.
  AddLine State, "finish:"
  AddLine State, "  %oldstack = load ptr, ptr @ube.gc.stack"
  AddLine State, "  %hadstack = icmp ne ptr %oldstack, null"
  AddLine State, "  br i1 %hadstack, label %freestack, label %again"
  AddLine State, "freestack:"
  AddLine State, "  call void @ube.heap.free(ptr %oldstack)"
  AddLine State, "  store ptr null, ptr @ube.gc.stack"
  AddLine State, "  store i64 0, ptr @ube.gc.size"
  AddLine State, "  br label %again"
  AddLine State, "again:"
  AddLine State, "  %live = load i64, ptr @ube.obj.live"
  AddLine State, "  %twice = shl i64 %live, 1"
  AddLine State, "  %low = icmp ult i64 %twice, " & CStr(COLLECT_START)
  AddLine State, "  %nextat = select i1 %low, i64 " & CStr(COLLECT_START) & ", i64 %twice"
  AddLine State, "  store atomic i64 %nextat, ptr @ube.gc.next monotonic, align 8"
  AddLine State, "  store i8 0, ptr @ube.gc.busy"
  AddLine State, "  store atomic i8 0, ptr @ube.gc.running seq_cst, align 1"
  AddLine State, "  br label %out"
  AddLine State, "out:"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes the routines of Currency (a whole number of 1/10000ths in an i64); LLVM drops those a program does not
'call. They use only 64-bit division and 128-bit shifts and products, which need no C library:
'@ube.currency.round(raw) gives the whole number nearest raw / 10000, halves to even (VB6: 2.5@ is 2 in a Long);
'@ube.currency.multiply(a, b) the product of two Currencies, exact and then rounded half to even to 1/10000ths
'(the 128-bit product of the sizes is divided by 10000 in four steps of 32 bits), and whether it is too large;
'@ube.currency.fromdouble(d) the exact value of a Double (its mantissa and power of two from its bits) rounded
'half to even to 1/10000ths, and whether it is too large (also infinity and not a number).
Private Sub EmitCurrencyRoutines(State As EmitState)
  Const RESULT As String = "{i64, i1}"
  Dim Limb As Long

  AddLine State, ""
  AddLine State, "define internal i64 @ube.currency.round(i64 %raw) {"
  AddLine State, "entry:"
  AddLine State, "  %q = sdiv i64 %raw, 10000"
  AddLine State, "  %r = srem i64 %raw, 10000"
  AddLine State, "  %negative = icmp slt i64 %r, 0"
  AddLine State, "  %r.minus = sub i64 0, %r"
  AddLine State, "  %r.size = select i1 %negative, i64 %r.minus, i64 %r"
  AddLine State, "  %twice = shl i64 %r.size, 1"
  AddLine State, "  %above = icmp ugt i64 %twice, 10000"
  AddLine State, "  %half = icmp eq i64 %twice, 10000"
  AddLine State, "  %q.bit = and i64 %q, 1"
  AddLine State, "  %q.odd = icmp ne i64 %q.bit, 0"
  AddLine State, "  %tie = and i1 %half, %q.odd"
  AddLine State, "  %up = or i1 %above, %tie"
  AddLine State, "  %step = select i1 %negative, i64 -1, i64 1"
  AddLine State, "  %q.next = add i64 %q, %step"
  AddLine State, "  %rounded = select i1 %up, i64 %q.next, i64 %q"
  AddLine State, "  ret i64 %rounded"
  AddLine State, "}"

  AddLine State, ""
  AddLine State, "define internal " & RESULT & " @ube.currency.multiply(i128 %a, i128 %b) {"
  AddLine State, "entry:"
  AddLine State, "  %a.small = trunc i128 %a to i64"
  AddLine State, "  %b.small = trunc i128 %b to i64"
  AddLine State, "  %a.negative = icmp slt i64 %a.small, 0"
  AddLine State, "  %b.negative = icmp slt i64 %b.small, 0"
  AddLine State, "  %negative = xor i1 %a.negative, %b.negative"
  AddLine State, "  %a.minus = sub i64 0, %a.small"
  AddLine State, "  %b.minus = sub i64 0, %b.small"
  'The sizes as unsigned numbers (the smallest i64's is 2^63) and their product, below 2^126.
  AddLine State, "  %a.size = select i1 %a.negative, i64 %a.minus, i64 %a.small"
  AddLine State, "  %b.size = select i1 %b.negative, i64 %b.minus, i64 %b.small"
  AddLine State, "  %a.wide = zext i64 %a.size to i128"
  AddLine State, "  %b.wide = zext i64 %b.size to i128"
  AddLine State, "  %p = mul i128 %a.wide, %b.wide"
  'Long division by 10000, from the highest 32 bits down; each step divides less than 10000 * 2^32.
  AddLine State, "  %r4 = add i64 0, 0"
  For Limb = 3 To 0 Step -1
    AddLine State, "  %p" & CStr(Limb) & ".shifted = lshr i128 %p, " & CStr(Limb * 32)
    AddLine State, "  %p" & CStr(Limb) & ".wide = and i128 %p" & CStr(Limb) & ".shifted, 4294967295"
    AddLine State, "  %p" & CStr(Limb) & " = trunc i128 %p" & CStr(Limb) & ".wide to i64"
    AddLine State, "  %c" & CStr(Limb) & ".high = shl i64 %r" & CStr(Limb + 1) & ", 32"
    AddLine State, "  %c" & CStr(Limb) & " = or i64 %c" & CStr(Limb) & ".high, %p" & CStr(Limb)
    AddLine State, "  %q" & CStr(Limb) & " = udiv i64 %c" & CStr(Limb) & ", 10000"
    AddLine State, "  %r" & CStr(Limb) & " = urem i64 %c" & CStr(Limb) & ", 10000"
    AddLine State, "  %q" & CStr(Limb) & ".wide = zext i64 %q" & CStr(Limb) & " to i128"
    AddLine State, "  %q" & CStr(Limb) & ".placed = shl i128 %q" & CStr(Limb) & ".wide, " & CStr(Limb * 32)
  Next Limb
  AddLine State, "  %q.high = or i128 %q3.placed, %q2.placed"
  AddLine State, "  %q.low = or i128 %q1.placed, %q0.placed"
  AddLine State, "  %q = or i128 %q.high, %q.low"
  AddLine State, "  %twice = shl i64 %r0, 1"
  AddLine State, "  %above = icmp ugt i64 %twice, 10000"
  AddLine State, "  %half = icmp eq i64 %twice, 10000"
  AddLine State, "  %q.bit = and i128 %q, 1"
  AddLine State, "  %q.odd = icmp ne i128 %q.bit, 0"
  AddLine State, "  %tie = and i1 %half, %q.odd"
  AddLine State, "  %up = or i1 %above, %tie"
  AddLine State, "  %q.next = add i128 %q, 1"
  AddLine State, "  %size = select i1 %up, i128 %q.next, i128 %q"
  AddLine State, "  br label %sign"
  EmitCurrencySign State, ""

  AddLine State, ""
  AddLine State, "define internal " & RESULT & " @ube.currency.fromdouble(double %d) {"
  AddLine State, "entry:"
  AddLine State, "  %bits = bitcast double %d to i64"
  AddLine State, "  %negative = icmp slt i64 %bits, 0"
  AddLine State, "  %field.shifted = lshr i64 %bits, 52"
  AddLine State, "  %field = and i64 %field.shifted, 2047"
  AddLine State, "  %fraction = and i64 %bits, 4503599627370495"
  AddLine State, "  %special = icmp eq i64 %field, 2047"
  AddLine State, "  br i1 %special, label %overflow, label %finite"
  'value = mantissa * 2^power; in 1/10000ths: (mantissa * 10000) * 2^power, below 2^67 * 2^power.
  AddLine State, "finite:"
  AddLine State, "  %normal = icmp ne i64 %field, 0"
  AddLine State, "  %hidden = select i1 %normal, i64 4503599627370496, i64 0"
  AddLine State, "  %mantissa = or i64 %fraction, %hidden"
  AddLine State, "  %field.used = select i1 %normal, i64 %field, i64 1"
  AddLine State, "  %power = sub i64 %field.used, 1075"
  AddLine State, "  %mantissa.wide = zext i64 %mantissa to i128"
  AddLine State, "  %units = mul i128 %mantissa.wide, 10000"
  AddLine State, "  %whole = icmp sge i64 %power, 0"
  AddLine State, "  br i1 %whole, label %larger, label %smaller"
  'Beyond 2^60 times it is far beyond a Currency (2^127 would not even fit).
  AddLine State, "larger:"
  AddLine State, "  %far = icmp sgt i64 %power, 60"
  AddLine State, "  br i1 %far, label %overflow, label %shift.left"
  AddLine State, "shift.left:"
  AddLine State, "  %power.wide = zext i64 %power to i128"
  AddLine State, "  %size.larger = shl i128 %units, %power.wide"
  AddLine State, "  br label %sign"
  'Shifted right by 68 or more, below 2^67 is less than half: 0.
  AddLine State, "smaller:"
  AddLine State, "  %drop = sub i64 0, %power"
  AddLine State, "  %tiny = icmp uge i64 %drop, 68"
  AddLine State, "  br i1 %tiny, label %sign, label %shift.right"
  AddLine State, "shift.right:"
  AddLine State, "  %drop.wide = zext i64 %drop to i128"
  AddLine State, "  %kept = lshr i128 %units, %drop.wide"
  AddLine State, "  %unit = shl i128 1, %drop.wide"
  AddLine State, "  %mask = sub i128 %unit, 1"
  AddLine State, "  %rest = and i128 %units, %mask"
  AddLine State, "  %halfway = lshr i128 %unit, 1"
  AddLine State, "  %above = icmp ugt i128 %rest, %halfway"
  AddLine State, "  %half = icmp eq i128 %rest, %halfway"
  AddLine State, "  %kept.bit = and i128 %kept, 1"
  AddLine State, "  %kept.odd = icmp ne i128 %kept.bit, 0"
  AddLine State, "  %tie = and i1 %half, %kept.odd"
  AddLine State, "  %up = or i1 %above, %tie"
  AddLine State, "  %kept.next = add i128 %kept, 1"
  AddLine State, "  %size.smaller = select i1 %up, i128 %kept.next, i128 %kept"
  AddLine State, "  br label %sign"
  EmitCurrencySign State, "[ %size.larger, %shift.left ], [ 0, %smaller ], [ %size.smaller, %shift.right ]"
End Sub

'Writes the end of @ube.currency.multiply and @ube.currency.fromdouble: the block %sign takes the size of the
'result (%size, an unsigned i128; a phi of Sources when they are not "") and %negative, and returns the signed
'i64 with false, or 0 with true (the block %overflow) when it does not fit: up to 2^63 - 1, or 2^63 when negative.
Private Sub EmitCurrencySign(State As EmitState, ByVal Sources As String)
  AddLine State, "sign:"
  If (Len(Sources) > 0) Then AddLine State, "  %size = phi i128 " & Sources
  AddLine State, "  %limit = select i1 %negative, i128 9223372036854775808, i128 9223372036854775807"
  AddLine State, "  %too.large = icmp ugt i128 %size, %limit"
  AddLine State, "  br i1 %too.large, label %overflow, label %done"
  AddLine State, "done:"
  AddLine State, "  %size.small = trunc i128 %size to i64"
  AddLine State, "  %size.minus = sub i64 0, %size.small"
  AddLine State, "  %value = select i1 %negative, i64 %size.minus, i64 %size.small"
  AddLine State, "  %done.1 = insertvalue {i64, i1} undef, i64 %value, 0"
  AddLine State, "  %done.2 = insertvalue {i64, i1} %done.1, i1 false, 1"
  AddLine State, "  ret {i64, i1} %done.2"
  AddLine State, "overflow:"
  AddLine State, "  ret {i64, i1} {i64 0, i1 true}"
  AddLine State, "}"
End Sub

'Writes the routines of dynamic arrays; LLVM drops those a program does not call. A dynamic array's variable
'holds the address of its block's SAFEARRAY part (P, null while it has no elements; the layout is at BLOCK_LOCKS).
'The block comes from the host's @ube.heap.allocate (all 0); the elements follow its header, the first index running
'fastest (VB6, measured). While an element is passed ByRef the array is locked, so the element stays where it is:
'ReDim and Erase return 10 (VB6, measured 2026-12-09). ReDim of a fixed array returns 10 too; Erase sets its
'elements to 0.
'i32 @ube.array.redim(ptr place, ptr limits, i64 dims, i64 size, i1 preserve, ptr old, i1 empty) gives the array at
'place the bounds in limits (lower and upper of each dimension, i64s) and returns 0, 9 (an upper bound below its
'lower bound, unless empty is set and it is one below: a dimension without elements, which only UBE's library
'may make, as VB6's own Split does, EmitReDim; with Preserve also another number of dimensions, or another bound than the last upper one) or 7 (no
'memory, also for more than 2^48 bytes). Without Preserve the old elements are given back first, so a failure
'leaves none; with Preserve a failure keeps them, and success copies as many as both have (VB6, measured
'2026-12-09). i32 @ube.array.erase(ptr place, ptr old) gives an array's elements back (0) unless it is locked
'(10). When old is not null, both leave the block they would give back there instead (null when none), so
'the caller can give back the Strings in it first (EmitReleaseOld); a fixed array's block is left there
'by Erase without setting its elements to 0.
'Then @ube.array.lockif(ptr slot, ptr block, i1 take, i1 private) locks a block and keeps it in a slot; @ube.array.unlock(ptr slot)
'unlocks the block in a slot, if any, and empties it; @ube.array.free(ptr block) gives a block back from its start.
Private Sub EmitArrayRoutines(State As EmitState)
  AddLine State, "define internal void @ube.array.free(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %leadp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  %lead = load i64, ptr %leadp"
  AddLine State, "  %back = sub i64 0, %lead"
  AddLine State, "  %start = getelementptr i8, ptr %block, i64 %back"
  AddLine State, "  call void @ube.heap.free(ptr %start)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal i32 @ube.array.redim(ptr %place, ptr %limits, i64 %dims, i64 %size, i1 %preserve, ptr %oldout, i1 %empty) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  %total = alloca i128"
  AddLine State, "  %old = load ptr, ptr %place"
  AddLine State, "  %hasold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hasold, label %guard, label %choose"
  AddLine State, "guard:"
  AddLine State, "  %oldlocksp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %oldlocks = load i32, ptr %oldlocksp"
  AddLine State, "  %oldflagsp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %oldflags = load i64, ptr %oldflagsp"
  AddLine State, "  %oldlocked = icmp ne i32 %oldlocks, 0"
  AddLine State, "  %oldfixed = icmp ne i64 %oldflags, 0"
  AddLine State, "  %locked = or i1 %oldlocked, %oldfixed"
  AddLine State, "  br i1 %locked, label %busy, label %choose"
  AddLine State, "choose:"
  AddLine State, "  %keep = and i1 %preserve, %hasold"
  AddLine State, "  br i1 %keep, label %check, label %drop"
  AddLine State, "drop:"
  AddLine State, "  br i1 %hasold, label %release, label %count"
  AddLine State, "release:"
  AddLine State, "  store ptr null, ptr %place"
  AddLine State, "  %wantold = icmp ne ptr %oldout, null"
  AddLine State, "  br i1 %wantold, label %giveold, label %freeold"
  AddLine State, "giveold:"
  AddLine State, "  store ptr %old, ptr %oldout"
  AddLine State, "  br label %count"
  AddLine State, "freeold:"
  AddLine State, "  call void @ube.array.free(ptr %old)"
  AddLine State, "  br label %count"
  'Preserve: the same dimensions, every bound the same but the last upper one.
  AddLine State, "check:"
  AddLine State, "  %olddims16 = load i16, ptr %old"
  AddLine State, "  %olddims = zext i16 %olddims16 to i64"
  AddLine State, "  %samedims = icmp eq i64 %olddims, %dims"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  br i1 %samedims, label %checkloop, label %bad"
  AddLine State, "checkloop:"
  AddLine State, "  %ci = load i64, ptr %i"
  AddLine State, "  %cmore = icmp slt i64 %ci, %dims"
  AddLine State, "  br i1 %cmore, label %checkone, label %count"
  AddLine State, "checkone:"
  AddLine State, "  %cpair = mul i64 %ci, 2"
  AddLine State, "  %clowp = getelementptr i64, ptr %limits, i64 %cpair"
  AddLine State, "  %clow = load i64, ptr %clowp"
  AddLine State, "  %cupp = getelementptr i64, ptr %clowp, i64 1"
  AddLine State, "  %cup = load i64, ptr %cupp"
  AddLine State, "  %coff = mul i64 %ci, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %coff2 = add i64 %coff, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %coldlowp = getelementptr i8, ptr %old, i64 %coff2"
  AddLine State, "  %coldlow = load i64, ptr %coldlowp"
  AddLine State, "  %coldcountp = getelementptr i8, ptr %coldlowp, i64 8"
  AddLine State, "  %coldcount = load i64, ptr %coldcountp"
  AddLine State, "  %csamelow = icmp eq i64 %clow, %coldlow"
  AddLine State, "  %cnext = add i64 %ci, 1"
  AddLine State, "  store i64 %cnext, ptr %i"
  AddLine State, "  %clast = icmp eq i64 %cnext, %dims"
  AddLine State, "  %cupw = sext i64 %cup to i128"
  AddLine State, "  %cloww = sext i64 %clow to i128"
  AddLine State, "  %cdiff = sub i128 %cupw, %cloww"
  AddLine State, "  %ccount = add i128 %cdiff, 1"
  AddLine State, "  %coldcountw = zext i64 %coldcount to i128"
  AddLine State, "  %csamecount = icmp eq i128 %ccount, %coldcountw"
  AddLine State, "  %cfree = or i1 %clast, %csamecount"
  AddLine State, "  %cfits = and i1 %csamelow, %cfree"
  AddLine State, "  br i1 %cfits, label %checkloop, label %bad"
  'The number of elements, at most 2^48 (so no step overflows 128 bits).
  AddLine State, "count:"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  store i128 1, ptr %total"
  AddLine State, "  br label %countloop"
  AddLine State, "countloop:"
  AddLine State, "  %ni = load i64, ptr %i"
  AddLine State, "  %nmore = icmp slt i64 %ni, %dims"
  AddLine State, "  br i1 %nmore, label %countone, label %make"
  AddLine State, "countone:"
  AddLine State, "  %npair = mul i64 %ni, 2"
  AddLine State, "  %nlowp = getelementptr i64, ptr %limits, i64 %npair"
  AddLine State, "  %nlow = load i64, ptr %nlowp"
  AddLine State, "  %nupp = getelementptr i64, ptr %nlowp, i64 1"
  AddLine State, "  %nup = load i64, ptr %nupp"
  AddLine State, "  %nloww = sext i64 %nlow to i128"
  AddLine State, "  %nupw = sext i64 %nup to i128"
  AddLine State, "  %ndiff = sub i128 %nupw, %nloww"
  AddLine State, "  %ncount = add i128 %ndiff, 1"
  'An upper bound below the lower one is error 9; one just below it (no elements) only with %empty.
  AddLine State, "  %nbelow = icmp slt i128 %ncount, 0"
  AddLine State, "  %nnone = icmp eq i128 %ncount, 0"
  AddLine State, "  %nrefused = xor i1 %empty, true"
  AddLine State, "  %nnonebad = and i1 %nnone, %nrefused"
  AddLine State, "  %nbad = or i1 %nbelow, %nnonebad"
  AddLine State, "  br i1 %nbad, label %bad, label %countmul"
  AddLine State, "countmul:"
  AddLine State, "  %nt = load i128, ptr %total"
  AddLine State, "  %nprod = mul i128 %nt, %ncount"
  AddLine State, "  store i128 %nprod, ptr %total"
  AddLine State, "  %nnext = add i64 %ni, 1"
  AddLine State, "  store i64 %nnext, ptr %i"
  AddLine State, "  %nbig = icmp ugt i128 %nprod, 281474976710656"
  AddLine State, "  br i1 %nbig, label %nomemory, label %countloop"
  AddLine State, "make:"
  AddLine State, "  %t = load i128, ptr %total"
  AddLine State, "  %sizew = zext i64 %size to i128"
  AddLine State, "  %bytes = mul i128 %t, %sizew"
  AddLine State, "  %toobig = icmp ugt i128 %bytes, 281474976710656"
  AddLine State, "  br i1 %toobig, label %nomemory, label %allocate"
  'The block: UBE's part (lead), the SAFEARRAY part, then the elements from the next 16 bytes (head).
  AddLine State, "allocate:"
  AddLine State, "  %t64 = trunc i128 %t to i64"
  AddLine State, "  %databytes = trunc i128 %bytes to i64"
  AddLine State, "  %leaddims = mul i64 %dims, " & CStr(BLOCK_BOUND_SIZE)
  AddLine State, "  %lead = add i64 %leaddims, " & CStr(BLOCK_LEAD_FIXED)
  AddLine State, "  %safedims = mul i64 %dims, 8"
  AddLine State, "  %safe = add i64 %safedims, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %head0 = add i64 %lead, %safe"
  AddLine State, "  %head15 = add i64 %head0, 15"
  AddLine State, "  %head = and i64 %head15, -16"
  AddLine State, "  %all = add i64 %head, %databytes"
  AddLine State, "  br i1 %keep, label %growcheck, label %fresh"
  'Preserve that keeps or adds elements keeps the old block when it has room, else resizes it (its new bytes
  'all 0) to half as much again as it had, or failing that to just enough, so adding one element at a time
  'takes time in step with the number of elements (1,280,000 Longs and Strings: 3.2 s with just enough each
  'time, measured 2026-12-16, as blocks over 512 KB move every time; VB6 1.6 s). The bytes after a block's
  'elements are always 0: no block is written past its elements. Fewer elements are copied into a new block,
  'because the caller gives back the Strings of the dropped ones from the old block first. Preserve keeps the
  'dimensions, so the old block's lead is the new one's.
  AddLine State, "growcheck:"
  AddLine State, "  %growtotalp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %growtotal = load i64, ptr %growtotalp"
  AddLine State, "  %grows = icmp uge i64 %t64, %growtotal"
  AddLine State, "  br i1 %grows, label %roomcheck, label %fresh"
  AddLine State, "roomcheck:"
  AddLine State, "  %oldback = sub i64 0, %lead"
  AddLine State, "  %oldstart = getelementptr i8, ptr %old, i64 %oldback"
  AddLine State, "  %room = call i64 @ube.heap.size(ptr %oldstart)"
  AddLine State, "  %hasroom = icmp ule i64 %all, %room"
  AddLine State, "  br i1 %hasroom, label %fill, label %regrow"
  AddLine State, "regrow:"
  AddLine State, "  %roomhalf = lshr i64 %room, 1"
  AddLine State, "  %roommore = add i64 %room, %roomhalf"
  AddLine State, "  %roomwide = icmp ugt i64 %roommore, %all"
  AddLine State, "  %ask = select i1 %roomwide, i64 %roommore, i64 %all"
  AddLine State, "  %moved = call ptr @ube.heap.reallocate(ptr %oldstart, i64 %ask)"
  AddLine State, "  %regot = icmp ne ptr %moved, null"
  AddLine State, "  br i1 %regot, label %fill, label %regrowjust"
  AddLine State, "regrowjust:"
  AddLine State, "  %justmoved = call ptr @ube.heap.reallocate(ptr %oldstart, i64 %all)"
  AddLine State, "  %justgot = icmp ne ptr %justmoved, null"
  AddLine State, "  br i1 %justgot, label %fill, label %nomemory"
  AddLine State, "fresh:"
  AddLine State, "  %new = call ptr @ube.heap.allocate(i64 %all)"
  AddLine State, "  %got = icmp ne ptr %new, null"
  AddLine State, "  br i1 %got, label %fill, label %nomemory"
  AddLine State, "fill:"
  AddLine State, "  %start = phi ptr [ %oldstart, %roomcheck ], [ %moved, %regrow ], [ %justmoved, %regrowjust ], [ %new, %fresh ]"
  AddLine State, "  %grown = phi i1 [ true, %roomcheck ], [ true, %regrow ], [ true, %regrowjust ], [ false, %fresh ]"
  AddLine State, "  %block = getelementptr i8, ptr %start, i64 %lead"
  AddLine State, "  %dims16 = trunc i64 %dims to i16"
  AddLine State, "  store i16 %dims16, ptr %block"
  AddLine State, "  %safesizep = getelementptr i8, ptr %block, i64 4"
  AddLine State, "  %safesize = trunc i64 %size to i32"
  AddLine State, "  store i32 %safesize, ptr %safesizep"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  store i64 %t64, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  store i64 %size, ptr %sizep"
  AddLine State, "  %leadp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  store i64 %lead, ptr %leadp"
  AddLine State, "  %data = getelementptr i8, ptr %start, i64 %head"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  store ptr %data, ptr %datap"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  br label %fillloop"
  'Each dimension's bounds: UBE's 64-bit ones, and the SAFEARRAY's 32 bits of them (the last dimension first).
  AddLine State, "fillloop:"
  AddLine State, "  %fi = load i64, ptr %i"
  AddLine State, "  %fmore = icmp slt i64 %fi, %dims"
  AddLine State, "  br i1 %fmore, label %fillone, label %copy"
  AddLine State, "fillone:"
  AddLine State, "  %fpair = mul i64 %fi, 2"
  AddLine State, "  %flowp = getelementptr i64, ptr %limits, i64 %fpair"
  AddLine State, "  %flow = load i64, ptr %flowp"
  AddLine State, "  %fupp = getelementptr i64, ptr %flowp, i64 1"
  AddLine State, "  %fup = load i64, ptr %fupp"
  AddLine State, "  %fdiff = sub i64 %fup, %flow"
  AddLine State, "  %fcount = add i64 %fdiff, 1"
  AddLine State, "  %foff = mul i64 %fi, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %foff2 = add i64 %foff, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %fbp = getelementptr i8, ptr %block, i64 %foff2"
  AddLine State, "  store i64 %flow, ptr %fbp"
  AddLine State, "  %fcp = getelementptr i8, ptr %fbp, i64 8"
  AddLine State, "  store i64 %fcount, ptr %fcp"
  AddLine State, "  %frev = sub i64 %dims, %fi"
  AddLine State, "  %frev1 = sub i64 %frev, 1"
  AddLine State, "  %fsoff = mul i64 %frev1, 8"
  AddLine State, "  %fsoff2 = add i64 %fsoff, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %fsp = getelementptr i8, ptr %block, i64 %fsoff2"
  AddLine State, "  %fcount32 = trunc i64 %fcount to i32"
  AddLine State, "  store i32 %fcount32, ptr %fsp"
  AddLine State, "  %fslp = getelementptr i8, ptr %fsp, i64 4"
  AddLine State, "  %flow32 = trunc i64 %flow to i32"
  AddLine State, "  store i32 %flow32, ptr %fslp"
  AddLine State, "  %fnext = add i64 %fi, 1"
  AddLine State, "  store i64 %fnext, ptr %i"
  AddLine State, "  br label %fillloop"
  AddLine State, "copy:"
  AddLine State, "  %notgrown = xor i1 %grown, true"
  AddLine State, "  %copies = and i1 %keep, %notgrown"
  AddLine State, "  br i1 %copies, label %copyold, label %done"
  AddLine State, "copyold:"
  AddLine State, "  %oldtotalp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %oldtotal = load i64, ptr %oldtotalp"
  AddLine State, "  %fewer = icmp ult i64 %oldtotal, %t64"
  AddLine State, "  %kept = select i1 %fewer, i64 %oldtotal, i64 %t64"
  AddLine State, "  %keptbytes = mul i64 %kept, %size"
  AddLine State, "  %olddatap = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %olddata = load ptr, ptr %olddatap"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %data, ptr %olddata, i64 %keptbytes, i1 false)"
  AddLine State, "  %wantkept = icmp ne ptr %oldout, null"
  AddLine State, "  br i1 %wantkept, label %givekept, label %freekept"
  AddLine State, "givekept:"
  AddLine State, "  store ptr %old, ptr %oldout"
  AddLine State, "  br label %done"
  AddLine State, "freekept:"
  AddLine State, "  call void @ube.array.free(ptr %old)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  store ptr %block, ptr %place"
  AddLine State, "  ret i32 0"
  AddLine State, "bad:"
  AddLine State, "  ret i32 9"
  AddLine State, "nomemory:"
  AddLine State, "  ret i32 7"
  AddLine State, "busy:"
  AddLine State, "  ret i32 10"
  AddLine State, "}"
  AddLine State, "define internal i32 @ube.array.erase(ptr %place, ptr %oldout) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %block = load ptr, ptr %place"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %guard, label %done"
  AddLine State, "guard:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %locked = icmp ne i32 %locks, 0"
  AddLine State, "  br i1 %locked, label %busy, label %kind"
  AddLine State, "kind:"
  AddLine State, "  %flagsp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %flags = load i64, ptr %flagsp"
  AddLine State, "  %fixed = icmp ne i64 %flags, 0"
  AddLine State, "  %wantold = icmp ne ptr %oldout, null"
  AddLine State, "  br i1 %fixed, label %fixedkind, label %release"
  AddLine State, "fixedkind:"
  AddLine State, "  br i1 %wantold, label %givefixed, label %zero"
  AddLine State, "givefixed:"
  AddLine State, "  store ptr %block, ptr %oldout"
  AddLine State, "  ret i32 0"
  AddLine State, "zero:"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  %size = load i64, ptr %sizep"
  AddLine State, "  %bytes = mul i64 %total, %size"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %data = load ptr, ptr %datap"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %data, i8 0, i64 %bytes, i1 false)"
  AddLine State, "  ret i32 0"
  AddLine State, "release:"
  AddLine State, "  store ptr null, ptr %place"
  AddLine State, "  br i1 %wantold, label %give, label %free"
  AddLine State, "give:"
  AddLine State, "  store ptr %block, ptr %oldout"
  AddLine State, "  br label %done"
  AddLine State, "free:"
  AddLine State, "  call void @ube.array.free(ptr %block)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret i32 0"
  AddLine State, "busy:"
  AddLine State, "  ret i32 10"
  AddLine State, "}"
  'A copy of a dynamic array's block (a record's copy, EmitDynamicMemberWalk): its header and elements, not
  'locked; null without memory.
  AddLine State, "define internal ptr @ube.array.clone(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %dims16 = load i16, ptr %block"
  AddLine State, "  %dims = zext i16 %dims16 to i64"
  AddLine State, "  %leaddims = mul i64 %dims, " & CStr(BLOCK_BOUND_SIZE)
  AddLine State, "  %lead = add i64 %leaddims, " & CStr(BLOCK_LEAD_FIXED)
  AddLine State, "  %safedims = mul i64 %dims, 8"
  AddLine State, "  %safe = add i64 %safedims, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %head0 = add i64 %lead, %safe"
  AddLine State, "  %head15 = add i64 %head0, 15"
  AddLine State, "  %head = and i64 %head15, -16"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  %size = load i64, ptr %sizep"
  AddLine State, "  %databytes = mul i64 %total, %size"
  AddLine State, "  %all = add i64 %head, %databytes"
  AddLine State, "  %new = call ptr @ube.heap.allocate(i64 %all)"
  AddLine State, "  %got = icmp ne ptr %new, null"
  AddLine State, "  br i1 %got, label %copy, label %none"
  AddLine State, "none:"
  AddLine State, "  ret ptr null"
  AddLine State, "copy:"
  AddLine State, "  %back = sub i64 0, %lead"
  AddLine State, "  %start = getelementptr i8, ptr %block, i64 %back"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %new, ptr %start, i64 %head0, i1 false)"
  AddLine State, "  %newblock = getelementptr i8, ptr %new, i64 %lead"
  AddLine State, "  %newleadp = getelementptr i8, ptr %newblock, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  store i64 %lead, ptr %newleadp"
  AddLine State, "  %olddatap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %olddata = load ptr, ptr %olddatap"
  AddLine State, "  %newdata = getelementptr i8, ptr %new, i64 %head"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %newdata, ptr %olddata, i64 %databytes, i1 false)"
  AddLine State, "  %newdatap = getelementptr i8, ptr %newblock, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  store ptr %newdata, ptr %newdatap"
  AddLine State, "  %flagsp = getelementptr i8, ptr %newblock, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  store i64 0, ptr %flagsp"
  AddLine State, "  %locksp = getelementptr i8, ptr %newblock, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  store i32 0, ptr %locksp"
  AddLine State, "  ret ptr %newblock"
  AddLine State, "}"
  'i32 @ube.array.bytes(ptr place, i64 text) gives the array at place the bytes of a String (text: the address
  'of its characters, 0 for ""), from 0: one dimension, elements of 1 byte; none for "" (bounds 0 To -1, VB6).
  'Returns 0, 10 (locked, or a fixed array's block) or 7 (no memory, the old elements kept). Its block: the lead
  'of one dimension (64), the SAFEARRAY part (32), the bytes.
  AddLine State, "define internal i32 @ube.array.bytes(ptr %place, i64 %text) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %old = load ptr, ptr %place"
  AddLine State, "  %hasold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hasold, label %guard, label %size"
  AddLine State, "guard:"
  AddLine State, "  %locksp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %flagsp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %flags = load i64, ptr %flagsp"
  AddLine State, "  %islocked = icmp ne i32 %locks, 0"
  AddLine State, "  %isfixed = icmp ne i64 %flags, 0"
  AddLine State, "  %busy = or i1 %islocked, %isfixed"
  AddLine State, "  br i1 %busy, label %locked, label %size"
  AddLine State, "size:"
  AddLine State, "  %chars = inttoptr i64 %text to ptr"
  AddLine State, "  %empty = icmp eq i64 %text, 0"
  AddLine State, "  br i1 %empty, label %make, label %length"
  AddLine State, "length:"
  AddLine State, "  %lengthp = getelementptr i8, ptr %chars, i64 -8"
  AddLine State, "  %units = load i64, ptr %lengthp"
  AddLine State, "  %unitbytes = mul i64 %units, 2"
  AddLine State, "  br label %make"
  AddLine State, "make:"
  AddLine State, "  %bytes = phi i64 [ 0, %size ], [ %unitbytes, %length ]"
  AddLine State, "  %all = add i64 %bytes, " & CStr(BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE + BLOCK_SAFE_BOUNDS + 8)
  AddLine State, "  %start = call ptr @ube.heap.allocate(i64 %all)"
  AddLine State, "  %got = icmp ne ptr %start, null"
  AddLine State, "  br i1 %got, label %fill, label %nomemory"
  AddLine State, "fill:"
  AddLine State, "  %block = getelementptr i8, ptr %start, i64 " & CStr(BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE)
  AddLine State, "  store i16 1, ptr %block"
  AddLine State, "  %safesizep = getelementptr i8, ptr %block, i64 4"
  AddLine State, "  store i32 1, ptr %safesizep"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  store i64 %bytes, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  store i64 1, ptr %sizep"
  AddLine State, "  %leadp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  store i64 " & CStr(BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE) & ", ptr %leadp"
  AddLine State, "  %data = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SAFE_BOUNDS + 8)
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  store ptr %data, ptr %datap"
  AddLine State, "  %countp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_BOUNDS + 8)
  AddLine State, "  store i64 %bytes, ptr %countp"
  AddLine State, "  %safecountp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %bytes32 = trunc i64 %bytes to i32"
  AddLine State, "  store i32 %bytes32, ptr %safecountp"
  AddLine State, "  br i1 %empty, label %release, label %copy"
  AddLine State, "copy:"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %data, ptr %chars, i64 %bytes, i1 false)"
  AddLine State, "  br label %release"
  AddLine State, "release:"
  AddLine State, "  br i1 %hasold, label %freeold, label %done"
  AddLine State, "freeold:"
  AddLine State, "  call void @ube.array.free(ptr %old)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  store ptr %block, ptr %place"
  AddLine State, "  ret i32 0"
  AddLine State, "nomemory:"
  AddLine State, "  ret i32 7"
  AddLine State, "locked:"
  AddLine State, "  ret i32 10"
  AddLine State, "}"
  'A lock EmitLock writes: taken only when Take (the call's constant), plainly when Private (no other thread reaches the
  'array; the slot then holds the block's address plus 1), else atomically.
  AddLine State, "define internal void @ube.array.lockif(ptr %slot, ptr %block, i1 %take, i1 %private) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  br i1 %take, label %which, label %done"
  AddLine State, "which:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  br i1 %private, label %plain, label %shared"
  AddLine State, "plain:"
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %more = add i32 %locks, 1"
  AddLine State, "  store i32 %more, ptr %locksp"
  AddLine State, "  %marked = getelementptr i8, ptr %block, i64 1"
  AddLine State, "  store ptr %marked, ptr %slot"
  AddLine State, "  ret void"
  AddLine State, "shared:"
  AddLine State, "  store ptr %block, ptr %slot"
  AddLine State, "  %was = atomicrmw add ptr %locksp, i32 1 seq_cst"
  AddLine State, "  ret void"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal void @ube.array.unlock(ptr %slot) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %held = load ptr, ptr %slot"
  AddLine State, "  %set = icmp ne ptr %held, null"
  AddLine State, "  br i1 %set, label %unlock, label %done"
  AddLine State, "unlock:"
  AddLine State, "  store ptr null, ptr %slot"
  AddLine State, "  %bits = ptrtoint ptr %held to i64"
  AddLine State, "  %mark = and i64 %bits, 1"
  AddLine State, "  %back = sub i64 0, %mark"
  AddLine State, "  %start = getelementptr i8, ptr %held, i64 %back"
  AddLine State, "  %locksp = getelementptr i8, ptr %start, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %private = icmp ne i64 %mark, 0"
  AddLine State, "  br i1 %private, label %plain, label %shared"
  AddLine State, "plain:"
  AddLine State, "  %locks = load i32, ptr %locksp"
  AddLine State, "  %fewer = sub i32 %locks, 1"
  AddLine State, "  store i32 %fewer, ptr %locksp"
  AddLine State, "  br label %done"
  AddLine State, "shared:"
  AddLine State, "  %was = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  EmitDeclareArrayRoutines State
End Sub

'Writes the routines for the dynamic arrays of a record a DLL gets (Declare; 0.0.265, the owner's choices of
'2026-12-18 and 2026-12-19): the array goes as UBE's own 64-bit SAFEARRAY (its block's SAFEARRAY part), locked
'during the call, so oleaut32 refuses to resize or destroy it (DISP_E_ARRAYISLOCKED, measured 2026-12-19) instead
'of crashing on memory it does not own.
'- i1 @ube.array.fits(ptr block): whether its bounds fit the SAFEARRAY's 32 bits (each lower and upper bound a
'  Long, the count at most 2^32 - 1); true for null. UBE's bounds are 64-bit (owner, 2026-12-19); one that does
'  not fit is error 6 before the call, which is not made.
'- @ube.array.hold(ptr block) locks it (null: nothing); the record's merge routine unlocks it after the call (@ube.array.unhold; atomic, as every lock count, 0.0.288).
'- i32 @ube.array.taken(ptr place, ptr old, i64 size, ptr dll, ptr store), after the call, for the array at place,
'  whose block was old as the call started (locked then): old is unlocked; when the DLL left the place as it was,
'  that is all. A null it put there frees old (the DLL emptied the array). A SAFEARRAY of its own (one with elements of size
'  bytes) becomes a copy of UBE's own: a block with its bounds and elements; the DLL's goes back to it
'  (@ube.library.destroyarray) and old is freed. Another element size is error 13 (Type mismatch), no memory error
'  7, and old still locked by another (0.0.288) error 10: old is put back, the DLL's given back. Returns 0, 13, 10 or
'  7. With dll not null (an array of Strings or records, 0.0.266) the caller does the rest: a replaced array returns
'  1 with the DLL's at dll (its contents are copied before it goes back) and old not freed, a null one 2 with old not
'  freed (their elements still to be given back). Since 0.0.288 place is the call's own slot (the stage, EmitCall),
'  which the caller then stores into the program's place; with store not null old waits there to be freed after
'  every argument is merged (@ube.text.defer), as the DLL may have put it in another place of the call.
'- The call's store (0.0.288, EmitCall): everything a Declare's call makes for the DLL (the copies of the texts it
'  gets, the stages of arrays of Strings, Variants or records) comes from the call's store, and what the merge
'  replaces waits there (the program's old texts and Variants, the blocks of arrays the DLL may have seen); all of it
'  is given back only once every argument is merged (@ube.text.release), so nothing a slot may still point at is
'  freed while another slot is merged (a DLL that moves texts between its slots, as a sort does). The store (%tx,
'  STORE_BYTES in the procedure's frame): at 0 the list of pieces from the system (each one's first i64 the next),
'  at 8 the mark (where the thread's block was free when the call started), at 16 the list of what waits to be
'  freed (@ube.text.later), at 24 the list of arrays' blocks to free (linked at BLOCK_WAITING), at 32 the context,
'  at 40 the list of the call's copies of texts (@ube.text.stage; @ube.text.length looks an address up in it).
'  The room comes from a block of the thread's own (CONTEXT_STORE_BASE, STORE_BLOCK bytes, made at the thread's first
'  such call and kept until it ends): a call takes room from CONTEXT_STORE_NEXT on and gives it back by putting the
'  mark back, so calls nested in callbacks take room after it; a piece that does not fit is a block of the system's
'  of its exact size. Nothing is zeroed.
'  @ube.text.reset(ptr ctx, ptr store) starts it, or @ube.text.firststage with the first String's stage (calls of their own);
'  ptr @ube.text.alloc(ptr store, i64 bytes) gives 16-aligned room (null without memory);
'  @ube.text.defer(ptr store, ptr block) gives an array's block to free at the end (null: nothing), locked once
'  meanwhile, so oleaut32 refuses to destroy it if the DLL put it in another place of the call;
'  @ube.text.later(ptr store, ptr fn, ptr aux, ptr payload) keeps 24 bytes (a String, a Variant) for fn(ctx, those
'  bytes, aux) at the end; without memory for that it is left (lost, never freed early).
'- A text the DLL gets (VB6 gives a DLL a copy of each String too): i1 @ube.text.stage(ptr store, ptr slot, ptr
'  start) replaces the String in slot by a copy of the call's own (also of the empty text; 0 stays 0) and puts it at
'  start too; false without memory. A routine of its own (noinline, as the merge: inline they made a call site four
'  times as big). The copy: a piece whose first 8 bytes link it into the store's list of copies, the program's String it
'  was made from (at -16 from the text), its length (at -8, as a String has it), its characters and a 0, then from the
'  next 16 bytes on the characters again (the pristine copy, 16 aligned as the copy), so after the call
'  @ube.merge.text tells text the DLL changed in place from text it left as it was (@ube.text.same, 8 bytes at a time).
'- @ube.merge.text(ptr ctx, ptr place, ptr slot, ptr start, ptr store, ptr take, ptr free), after the call: when the
'  DLL pointed the slot somewhere new, the place gets a String with a copy of the text there: all of it when it is
'  one of the call's copies (its length known, a 0 inside too), else up to its first 0 (@ube.text.take, take: the
'  library's StringTakeUnits; 0 gives the null String); when it changed the copy's characters, they go into the
'  program's String itself when the place still holds it (so the String stays the same, as when a DLL writes into a
'  buffer), else into a new String of the same length: the DLL's change wins over a callback's assignment. The String
'  the place held then waits in the store (@ube.text.later). Else the place keeps what it holds. Error 7 from take
'  leaves the place as it is, and the raising flag is kept aside meanwhile, so every later slot is still merged.
'  A ByVal String's copy is merged with slot and start the same (only its characters).
'- The stage of an array whose elements hold Strings, Variants or records with Strings or arrays (0.0.288, EmitCall):
'  the DLL gets a block of the call's own instead of the program's, so whatever the DLL writes there never reaches a
'  place of the program. i1 @ube.stage.make(ptr store, ptr block, ptr out) makes it in the store (false without
'  memory): a copy of the block's lead and SAFEARRAY part, locked once (so oleaut32 refuses to resize or destroy it),
'  with two copies of the elements' bytes after it: the first is what the DLL gets (its data address), the second the
'  start, kept to see what the DLL changed; at BLOCK_WAITING the program's block, 8 bytes after it the start's
'  address. Its texts are then staged (the stage routines). The program's block is locked before (EmitCall).
'- @ube.stage.bytes(ptr place, ptr stage, ptr start, i64 n), after the call: n bytes of a record's member that are
'  not Strings or arrays (numbers) are copied from the stage into the place when the stage differs from the start
'  (the DLL changed them). A Variant: @ube.text.stagevariant gives its String a copy, @ube.stage.variant merges it.
Private Sub EmitDeclareArrayRoutines(State As EmitState)
  AddLine State, "define internal void @ube.text.block(ptr %ctx) nounwind noinline cold {"
  AddLine State, "entry:"
  AddLine State, "  %block = call ptr @ube.heap.allocate(i64 " & CStr(STORE_BLOCK) & ")"
  AddLine State, "  %got = icmp ne ptr %block, null"
  AddLine State, "  br i1 %got, label %set, label %done"
  AddLine State, "set:"
  AddLine State, "  %basep = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_BASE) & ""
  AddLine State, "  store ptr %block, ptr %basep"
  AddLine State, "  %nextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_NEXT) & ""
  AddLine State, "  store ptr %block, ptr %nextp"
  AddLine State, "  %end = getelementptr i8, ptr %block, i64 " & CStr(STORE_BLOCK) & ""
  AddLine State, "  %endp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_END) & ""
  AddLine State, "  store ptr %end, ptr %endp"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  '@ube.text.blockend(ptr ctx) gives the thread's block back as the thread ends (@ube.thread.end).
  AddLine State, "define internal void @ube.text.blockend(ptr %ctx) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %basep = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_BASE)
  AddLine State, "  %base = load ptr, ptr %basep"
  AddLine State, "  store ptr null, ptr %basep"
  AddLine State, "  %nextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_NEXT)
  AddLine State, "  store ptr null, ptr %nextp"
  AddLine State, "  %endp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_END)
  AddLine State, "  store ptr null, ptr %endp"
  AddLine State, "  %set = icmp ne ptr %base, null"
  AddLine State, "  br i1 %set, label %free, label %done"
  AddLine State, "free:"
  AddLine State, "  call void @ube.heap.free(ptr %base)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  '@ube.text.reset and @ube.text.stage are calls of their own (inline they made each call site four times as big);
  '@ube.text.firststage does both for a call whose first argument staged is a String, so most calls make one call
  'before the DLL's, not two. Their work is in the inline-only bodies below.
  AddLine State, "define internal void @ube.text.reset(ptr %ctx, ptr %store) nounwind noinline {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.text.resetbody(ptr %ctx, ptr %store)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal i1 @ube.text.stage(ptr %store, ptr %slot, ptr %start) nounwind noinline {"
  AddLine State, "entry:"
  AddLine State, "  %ok = call i1 @ube.text.stagebody(ptr %store, ptr %slot, ptr %start)"
  AddLine State, "  ret i1 %ok"
  AddLine State, "}"
  AddLine State, "define internal i1 @ube.text.firststage(ptr %ctx, ptr %store, ptr %slot, ptr %start) nounwind noinline {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.text.resetbody(ptr %ctx, ptr %store)"
  AddLine State, "  %ok = call i1 @ube.text.stagebody(ptr %store, ptr %slot, ptr %start)"
  AddLine State, "  ret i1 %ok"
  AddLine State, "}"
  AddLine State, "define internal void @ube.text.resetbody(ptr %ctx, ptr %store) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %endp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_END) & ""
  AddLine State, "  %end = load ptr, ptr %endp"
  AddLine State, "  %none = icmp eq ptr %end, null"
  AddLine State, "  br i1 %none, label %make, label %ready"
  AddLine State, "make:"
  AddLine State, "  call void @ube.text.block(ptr %ctx)"
  AddLine State, "  br label %ready"
  AddLine State, "ready:"
  AddLine State, "  %nextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_NEXT) & ""
  AddLine State, "  %next = load ptr, ptr %nextp"
  AddLine State, "  store ptr null, ptr %store"
  AddLine State, "  %markp = getelementptr i8, ptr %store, i64 8"
  AddLine State, "  store ptr %next, ptr %markp"
  AddLine State, "  %laterp = getelementptr i8, ptr %store, i64 16"
  AddLine State, "  store ptr null, ptr %laterp"
  AddLine State, "  %blocksp = getelementptr i8, ptr %store, i64 24"
  AddLine State, "  store ptr null, ptr %blocksp"
  AddLine State, "  %ctxp = getelementptr i8, ptr %store, i64 32"
  AddLine State, "  store ptr %ctx, ptr %ctxp"
  AddLine State, "  %copiesp = getelementptr i8, ptr %store, i64 40"
  AddLine State, "  store ptr null, ptr %copiesp"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal ptr @ube.text.piece(ptr %store, i64 %n16) nounwind noinline {"
  AddLine State, "entry:"
  AddLine State, "  %all = add i64 %n16, 16"
  AddLine State, "  %block = call ptr @ube.heap.allocate(i64 %all)"
  AddLine State, "  %got = icmp ne ptr %block, null"
  AddLine State, "  br i1 %got, label %link, label %no"
  AddLine State, "link:"
  AddLine State, "  %first = load ptr, ptr %store"
  AddLine State, "  store ptr %first, ptr %block"
  AddLine State, "  store ptr %block, ptr %store"
  AddLine State, "  %data = getelementptr i8, ptr %block, i64 16"
  AddLine State, "  ret ptr %data"
  AddLine State, "no:"
  AddLine State, "  ret ptr null"
  AddLine State, "}"
  AddLine State, "define internal ptr @ube.text.alloc(ptr %store, i64 %n) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %huge = icmp ugt i64 %n, 1152921504606846976"
  AddLine State, "  br i1 %huge, label %no, label %size"
  AddLine State, "size:"
  AddLine State, "  %n15 = add i64 %n, 15"
  AddLine State, "  %n16 = and i64 %n15, -16"
  AddLine State, "  %ctxp = getelementptr i8, ptr %store, i64 32"
  AddLine State, "  %ctx = load ptr, ptr %ctxp"
  AddLine State, "  %nextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_NEXT) & ""
  AddLine State, "  %cur = load ptr, ptr %nextp"
  AddLine State, "  %endp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_END) & ""
  AddLine State, "  %end = load ptr, ptr %endp"
  AddLine State, "  %curi = ptrtoint ptr %cur to i64"
  AddLine State, "  %endi = ptrtoint ptr %end to i64"
  AddLine State, "  %left = sub i64 %endi, %curi"
  AddLine State, "  %fits = icmp ule i64 %n16, %left"
  AddLine State, "  %some = icmp ne ptr %cur, null"
  AddLine State, "  %here = and i1 %fits, %some"
  AddLine State, "  br i1 %here, label %take, label %more"
  AddLine State, "take:"
  AddLine State, "  %next = getelementptr i8, ptr %cur, i64 %n16"
  AddLine State, "  store ptr %next, ptr %nextp"
  AddLine State, "  ret ptr %cur"
  AddLine State, "more:"
  AddLine State, "  %data = call ptr @ube.text.piece(ptr %store, i64 %n16)"
  AddLine State, "  ret ptr %data"
  AddLine State, "no:"
  AddLine State, "  ret ptr null"
  AddLine State, "}"
  AddLine State, "define internal void @ube.text.defer(ptr %store, ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %link, label %done"
  AddLine State, "link:"
  AddLine State, "  %blocksp = getelementptr i8, ptr %store, i64 24"
  AddLine State, "  %first = load ptr, ptr %blocksp"
  AddLine State, "  %linkp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_WAITING) & ""
  AddLine State, "  store ptr %first, ptr %linkp"
  AddLine State, "  store ptr %block, ptr %blocksp"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS) & ""
  AddLine State, "  store i32 1, ptr %locksp"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal i1 @ube.text.later(ptr %store, ptr %fn, ptr %aux, ptr %payload) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %node = call ptr @ube.text.alloc(ptr %store, i64 48)"
  AddLine State, "  %got = icmp ne ptr %node, null"
  AddLine State, "  br i1 %got, label %link, label %done"
  AddLine State, "link:"
  AddLine State, "  %fnp = getelementptr i8, ptr %node, i64 8"
  AddLine State, "  store ptr %fn, ptr %fnp"
  AddLine State, "  %auxp = getelementptr i8, ptr %node, i64 16"
  AddLine State, "  store ptr %aux, ptr %auxp"
  AddLine State, "  %data = getelementptr i8, ptr %node, i64 24"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %data, ptr %payload, i64 24, i1 false)"
  AddLine State, "  %laterp = getelementptr i8, ptr %store, i64 16"
  AddLine State, "  %first = load ptr, ptr %laterp"
  AddLine State, "  store ptr %first, ptr %node"
  AddLine State, "  store ptr %node, ptr %laterp"
  AddLine State, "  ret i1 true"
  AddLine State, "done:"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
  AddLine State, "define internal void @ube.later.text(ptr %ctx, ptr %p, ptr %free) {"
  AddLine State, "entry:"
  AddLine State, "  %text = load i64, ptr %p"
  AddLine State, "  call void %free(ptr %ctx, i64 %text)"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal void @ube.text.latertext(ptr %store, i64 %text, ptr %free) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %payload = alloca [3 x i64], align 8"
  AddLine State, "  %set = icmp ne i64 %text, 0"
  AddLine State, "  br i1 %set, label %keep, label %done"
  AddLine State, "keep:"
  AddLine State, "  store i64 %text, ptr %payload"
  AddLine State, "  %kept = call i1 @ube.text.later(ptr %store, ptr @ube.later.text, ptr %free, ptr %payload)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal void @ube.text.release(ptr %store) {"
  AddLine State, "entry:"
  AddLine State, "  %ctxp = getelementptr i8, ptr %store, i64 32"
  AddLine State, "  %ctx = load ptr, ptr %ctxp"
  AddLine State, "  %laterp = getelementptr i8, ptr %store, i64 16"
  AddLine State, "  %firstlater = load ptr, ptr %laterp"
  AddLine State, "  store ptr null, ptr %laterp"
  AddLine State, "  br label %later"
  AddLine State, "later:"
  AddLine State, "  %n = phi ptr [ %firstlater, %entry ], [ %nnext, %run ]"
  AddLine State, "  %nset = icmp ne ptr %n, null"
  AddLine State, "  br i1 %nset, label %run, label %blocksstart"
  AddLine State, "run:"
  AddLine State, "  %nnext = load ptr, ptr %n"
  AddLine State, "  %fnp = getelementptr i8, ptr %n, i64 8"
  AddLine State, "  %fn = load ptr, ptr %fnp"
  AddLine State, "  %auxp = getelementptr i8, ptr %n, i64 16"
  AddLine State, "  %aux = load ptr, ptr %auxp"
  AddLine State, "  %data = getelementptr i8, ptr %n, i64 24"
  AddLine State, "  call void %fn(ptr %ctx, ptr %data, ptr %aux)"
  AddLine State, "  br label %later"
  AddLine State, "blocksstart:"
  AddLine State, "  %blocksp = getelementptr i8, ptr %store, i64 24"
  AddLine State, "  %firstblock = load ptr, ptr %blocksp"
  AddLine State, "  store ptr null, ptr %blocksp"
  AddLine State, "  br label %blocks"
  AddLine State, "blocks:"
  AddLine State, "  %b = phi ptr [ %firstblock, %blocksstart ], [ %bnext, %freeblock ]"
  AddLine State, "  %bset = icmp ne ptr %b, null"
  AddLine State, "  br i1 %bset, label %freeblock, label %pieces"
  AddLine State, "freeblock:"
  AddLine State, "  %blinkp = getelementptr i8, ptr %b, i64 " & CStr(BLOCK_WAITING) & ""
  AddLine State, "  %bnext = load ptr, ptr %blinkp"
  AddLine State, "  store ptr null, ptr %blinkp"
  AddLine State, "  call void @ube.array.free(ptr %b)"
  AddLine State, "  br label %blocks"
  AddLine State, "pieces:"
  AddLine State, "  %firstpiece = load ptr, ptr %store"
  AddLine State, "  store ptr null, ptr %store"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %c = phi ptr [ %firstpiece, %pieces ], [ %cnext, %free ]"
  AddLine State, "  %cset = icmp ne ptr %c, null"
  AddLine State, "  br i1 %cset, label %free, label %done"
  AddLine State, "free:"
  AddLine State, "  %cnext = load ptr, ptr %c"
  AddLine State, "  call void @ube.heap.free(ptr %c)"
  AddLine State, "  br label %loop"
  AddLine State, "done:"
  AddLine State, "  %markp = getelementptr i8, ptr %store, i64 8"
  AddLine State, "  %mark = load ptr, ptr %markp"
  AddLine State, "  %nextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STORE_NEXT) & ""
  AddLine State, "  store ptr %mark, ptr %nextp"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal i1 @ube.text.stagebody(ptr %store, ptr %slot, ptr %start) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %text = load ptr, ptr %slot"
  AddLine State, "  %set = icmp ne ptr %text, null"
  AddLine State, "  br i1 %set, label %copy, label %none"
  AddLine State, "none:"
  AddLine State, "  store ptr null, ptr %start"
  AddLine State, "  ret i1 true"
  AddLine State, "copy:"
  AddLine State, "  %lengthp = getelementptr i8, ptr %text, i64 -8"
  AddLine State, "  %length = load i64, ptr %lengthp"
  AddLine State, "  %bytes = shl i64 %length, 1"
  AddLine State, "  %own0 = add i64 %bytes, 33"
  AddLine State, "  %ownall = and i64 %own0, -16"
  AddLine State, "  %pristine0 = add i64 %bytes, 15"
  AddLine State, "  %pristineall = and i64 %pristine0, -16"
  AddLine State, "  %both = add i64 %ownall, %pristineall"
  AddLine State, "  %all = add i64 %both, 16"
  AddLine State, "  %piece = call ptr @ube.text.alloc(ptr %store, i64 %all)"
  AddLine State, "  %got = icmp ne ptr %piece, null"
  AddLine State, "  br i1 %got, label %fill, label %no"
  AddLine State, "fill:"
'  The copy joins the store's list of copies (@ube.text.length).
  AddLine State, "  %copiesp = getelementptr i8, ptr %store, i64 40"
  AddLine State, "  %copies = load ptr, ptr %copiesp"
  AddLine State, "  store ptr %copies, ptr %piece"
  AddLine State, "  store ptr %piece, ptr %copiesp"
  AddLine State, "  %origp = getelementptr i8, ptr %piece, i64 16"
  AddLine State, "  store ptr %text, ptr %origp"
  AddLine State, "  %shownp = getelementptr i8, ptr %piece, i64 24"
  AddLine State, "  store i64 %length, ptr %shownp"
  AddLine State, "  %own = getelementptr i8, ptr %piece, i64 32"
  AddLine State, "  %pristineat = add i64 %ownall, 16"
  AddLine State, "  %pristine = getelementptr i8, ptr %piece, i64 %pristineat"
'  The pristine copy is written with the call's own, so the program's text is read once (another thread may change
'  it). A short text 8 bytes at a time (volatile, so it stays a loop), its last bytes masked to the length (the
'  String's characters are 8-aligned, so that load stays in its block), which also ends the call's copy with a 0; a
'  long one by the runtime's memmove.
  AddLine State, "  %short = icmp ult i64 %bytes, 512"
  AddLine State, "  br i1 %short, label %units, label %long"
  AddLine State, "units:"
  AddLine State, "  %count = lshr i64 %bytes, 3"
  AddLine State, "  br label %unit"
  AddLine State, "unit:"
  AddLine State, "  %u = phi i64 [ 0, %units ], [ %unext, %unitone ]"
  AddLine State, "  %umore = icmp ult i64 %u, %count"
  AddLine State, "  br i1 %umore, label %unitone, label %unitsdone"
  AddLine State, "unitone:"
  AddLine State, "  %uoff = shl i64 %u, 3"
  AddLine State, "  %up = getelementptr i8, ptr %text, i64 %uoff"
  AddLine State, "  %uv = load volatile i64, ptr %up, align 8"
  AddLine State, "  %uo = getelementptr i8, ptr %own, i64 %uoff"
  AddLine State, "  store i64 %uv, ptr %uo, align 8"
  AddLine State, "  %ur = getelementptr i8, ptr %pristine, i64 %uoff"
  AddLine State, "  store i64 %uv, ptr %ur, align 8"
  AddLine State, "  %unext = add i64 %u, 1"
  AddLine State, "  br label %unit"
  AddLine State, "unitsdone:"
  AddLine State, "  %rest = and i64 %bytes, 7"
  AddLine State, "  %partial = icmp ne i64 %rest, 0"
  AddLine State, "  br i1 %partial, label %lastunit, label %copied"
  AddLine State, "lastunit:"
  AddLine State, "  %loff = shl i64 %count, 3"
  AddLine State, "  %lp = getelementptr i8, ptr %text, i64 %loff"
  AddLine State, "  %lv = load volatile i64, ptr %lp, align 8"
  AddLine State, "  %lbits = shl i64 %rest, 3"
  AddLine State, "  %lunit = shl i64 1, %lbits"
  AddLine State, "  %lmask = sub i64 %lunit, 1"
  AddLine State, "  %lm = and i64 %lv, %lmask"
  AddLine State, "  %lo = getelementptr i8, ptr %own, i64 %loff"
  AddLine State, "  store i64 %lm, ptr %lo, align 8"
  AddLine State, "  %lr = getelementptr i8, ptr %pristine, i64 %loff"
  AddLine State, "  store i64 %lm, ptr %lr, align 8"
  AddLine State, "  br label %stored"
  AddLine State, "long:"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr align 16 %own, ptr %text, i64 %bytes, i1 false)"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr align 16 %pristine, ptr align 16 %own, i64 %bytes, i1 false)"
  AddLine State, "  br label %copied"
  AddLine State, "copied:"
  AddLine State, "  %endp = getelementptr i8, ptr %own, i64 %bytes"
  AddLine State, "  store i16 0, ptr %endp"
  AddLine State, "  br label %stored"
  AddLine State, "stored:"
  AddLine State, "  store ptr %own, ptr %slot"
  AddLine State, "  store ptr %own, ptr %start"
  AddLine State, "  ret i1 true"
  AddLine State, "no:"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
'  The length of the text at an address when it is one of the copies the store holds (@ube.text.stage), so a DLL that
'  points a slot at another slot's copy gives every character of it, a 0 inside too; else -1 (up to its first 0).
  AddLine State, "define internal i64 @ube.text.length(ptr %store, i64 %d) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %copiesp = getelementptr i8, ptr %store, i64 40"
  AddLine State, "  %first = load ptr, ptr %copiesp"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %c = phi ptr [ %first, %entry ], [ %next, %other ]"
  AddLine State, "  %more = icmp ne ptr %c, null"
  AddLine State, "  br i1 %more, label %one, label %unknown"
  AddLine State, "one:"
  AddLine State, "  %own = getelementptr i8, ptr %c, i64 32"
  AddLine State, "  %owni = ptrtoint ptr %own to i64"
  AddLine State, "  %hit = icmp eq i64 %owni, %d"
  AddLine State, "  br i1 %hit, label %found, label %other"
  AddLine State, "other:"
  AddLine State, "  %next = load ptr, ptr %c"
  AddLine State, "  br label %loop"
  AddLine State, "found:"
  AddLine State, "  %lengthp = getelementptr i8, ptr %c, i64 24"
  AddLine State, "  %length = load i64, ptr %lengthp"
  AddLine State, "  ret i64 %length"
  AddLine State, "unknown:"
  AddLine State, "  ret i64 -1"
  AddLine State, "}"
'  Whether a copy @ube.text.stage made still holds the characters it was made with: 8 bytes at a time (as they were
'  written, so the loads read what the stores left without waiting), the last ones masked to the length.
  AddLine State, "define internal i1 @ube.text.same(ptr %own) nounwind alwaysinline {"
  AddLine State, "entry:"
  AddLine State, "  %lengthp = getelementptr i8, ptr %own, i64 -8"
  AddLine State, "  %length = load i64, ptr %lengthp"
  AddLine State, "  %bytes = shl i64 %length, 1"
  AddLine State, "  %own0 = add i64 %bytes, 33"
  AddLine State, "  %ownall = and i64 %own0, -16"
  AddLine State, "  %back = sub i64 %ownall, 16"
  AddLine State, "  %pristine = getelementptr i8, ptr %own, i64 %back"
  AddLine State, "  %units = lshr i64 %bytes, 3"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %i = phi i64 [ 0, %entry ], [ %inext, %one ]"
  AddLine State, "  %acc = phi i64 [ 0, %entry ], [ %acc2, %one ]"
  AddLine State, "  %more = icmp ult i64 %i, %units"
  AddLine State, "  br i1 %more, label %one, label %tail"
  AddLine State, "one:"
  AddLine State, "  %off = shl i64 %i, 3"
  AddLine State, "  %ap = getelementptr i8, ptr %own, i64 %off"
  AddLine State, "  %a = load i64, ptr %ap, align 8"
  AddLine State, "  %bp = getelementptr i8, ptr %pristine, i64 %off"
  AddLine State, "  %b = load i64, ptr %bp, align 8"
  AddLine State, "  %x = xor i64 %a, %b"
  AddLine State, "  %acc2 = or i64 %acc, %x"
  AddLine State, "  %inext = add i64 %i, 1"
  AddLine State, "  br label %loop"
  AddLine State, "tail:"
  AddLine State, "  %rest = and i64 %bytes, 7"
  AddLine State, "  %partial = icmp ne i64 %rest, 0"
  AddLine State, "  br i1 %partial, label %last, label %final"
  AddLine State, "last:"
  AddLine State, "  %loff = shl i64 %units, 3"
  AddLine State, "  %lap = getelementptr i8, ptr %own, i64 %loff"
  AddLine State, "  %la = load i64, ptr %lap, align 8"
  AddLine State, "  %lbp = getelementptr i8, ptr %pristine, i64 %loff"
  AddLine State, "  %lb = load i64, ptr %lbp, align 8"
  AddLine State, "  %lx = xor i64 %la, %lb"
  AddLine State, "  %bits = shl i64 %rest, 3"
  AddLine State, "  %unit = shl i64 1, %bits"
  AddLine State, "  %mask = sub i64 %unit, 1"
  AddLine State, "  %lm = and i64 %lx, %mask"
  AddLine State, "  %accl = or i64 %acc, %lm"
  AddLine State, "  br label %final"
  AddLine State, "final:"
  AddLine State, "  %accf = phi i64 [ %acc, %tail ], [ %accl, %last ]"
  AddLine State, "  %same = icmp eq i64 %accf, 0"
  AddLine State, "  ret i1 %same"
  AddLine State, "}"
  AddLine State, "define internal void @ube.merge.text(ptr %ctx, ptr %place, ptr %slot, ptr %start, ptr %store, ptr %take, ptr %free) noinline {"
  AddLine State, "entry:"
  AddLine State, "  %d = load ptr, ptr %slot"
  AddLine State, "  %s = load ptr, ptr %start"
  AddLine State, "  %moved = icmp ne ptr %d, %s"
  AddLine State, "  br i1 %moved, label %repointed, label %kept"
  AddLine State, "kept:"
  AddLine State, "  %sset = icmp ne ptr %s, null"
  AddLine State, "  br i1 %sset, label %check, label %done"
  AddLine State, "check:"
  AddLine State, "  %same = call i1 @ube.text.same(ptr %s)"
  AddLine State, "  br i1 %same, label %done, label %changed"
  AddLine State, "changed:"
  AddLine State, "  call void @ube.text.changed(ptr %ctx, ptr %place, ptr %s, ptr %store, ptr %take, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "repointed:"
'  The DLL pointed the slot at other text (d; null for none): the place gets a copy of it, all of it when it is one of
'  the call's copies (@ube.text.length).
  AddLine State, "  %di = ptrtoint ptr %d to i64"
  AddLine State, "  %known = call i64 @ube.text.length(ptr %store, i64 %di)"
  AddLine State, "  call void @ube.text.take(ptr %ctx, ptr %place, i64 %di, i64 %known, ptr %store, ptr %take, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
'  The DLL changed the characters of the copy (own): into the program's String when the place still holds it, else a
'  new String of them.
  AddLine State, "define internal void @ube.text.changed(ptr %ctx, ptr %place, ptr %own, ptr %store, ptr %take, ptr %free) noinline {"
  AddLine State, "entry:"
  AddLine State, "  %origp = getelementptr i8, ptr %own, i64 -16"
  AddLine State, "  %orig = load ptr, ptr %origp"
  AddLine State, "  %lengthp = getelementptr i8, ptr %own, i64 -8"
  AddLine State, "  %length = load i64, ptr %lengthp"
  AddLine State, "  %bytes = shl i64 %length, 1"
  AddLine State, "  %now = load ptr, ptr %place"
  AddLine State, "  %inplace = icmp eq ptr %now, %orig"
  AddLine State, "  br i1 %inplace, label %sized, label %new"
'  A String a callback made at the same address (the old one freed) may have another length.
  AddLine State, "sized:"
  AddLine State, "  %nowlengthp = getelementptr i8, ptr %now, i64 -8"
  AddLine State, "  %nowlength = load i64, ptr %nowlengthp"
  AddLine State, "  %fits = icmp eq i64 %nowlength, %length"
  AddLine State, "  br i1 %fits, label %write, label %new"
  AddLine State, "write:"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %orig, ptr align 16 %own, i64 %bytes, i1 false)"
  AddLine State, "  ret void"
  AddLine State, "new:"
  AddLine State, "  %owni = ptrtoint ptr %own to i64"
  AddLine State, "  call void @ube.text.take(ptr %ctx, ptr %place, i64 %owni, i64 %length, ptr %store, ptr %take, ptr %free)"
  AddLine State, "  ret void"
  AddLine State, "}"
'  A new String of the text at address (length characters, -1: up to its first 0; take: the library's
'  StringTakeUnits) into the place, whose String waits in the store; when the copy fails (error 7) the place keeps its
'  String. The raising flag is kept aside meanwhile, so an error of a slot merged before does not stop this one (each
'  slot is merged), and put back with this one's.
  AddLine State, "define internal void @ube.text.take(ptr %ctx, ptr %place, i64 %address, i64 %length, ptr %store, ptr %take, ptr %free) noinline {"
  AddLine State, "entry:"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING) & ""
  AddLine State, "  %before = load i8, ptr %raisingp"
  AddLine State, "  store i8 0, ptr %raisingp"
  AddLine State, "  %text = call i64 %take(ptr %ctx, i64 %address, i64 %length)"
  AddLine State, "  %now = load i8, ptr %raisingp"
  AddLine State, "  %both = or i8 %before, %now"
  AddLine State, "  store i8 %both, ptr %raisingp"
  AddLine State, "  %failed = icmp ne i8 %now, 0"
  AddLine State, "  br i1 %failed, label %done, label %put"
  AddLine State, "put:"
  AddLine State, "  %old = load i64, ptr %place"
  AddLine State, "  store i64 %text, ptr %place"
  AddLine State, "  call void @ube.text.latertext(ptr %store, i64 %old, ptr %free)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  'The routines for a Variant a DLL gets, written only when the program gives one (UsesVariantStage): unused,
  'they call each other, so LLVM removes them only at its end, after they kept @ube.obj.head alive in a program without
  'objects (the self-built compiler was 150 KB bigger).
  If UsesVariantStage Then
'  A Variant the DLL gets (d the stage's, s the start's 24 bytes, both copies of the program's; 0.0.288). Its String
'  gets a copy of the call's own. Its object gets one more reference for the call, so a callback that lets go of it
'  frees nothing the DLL holds. Its array is locked for the call (a callback's ReDim or Erase of it is error 10; one
'  that lets go of it, V = 5, leaves it to the last unlock, @ube.vararray.unlock); when its elements are Strings or
'  Variants the DLL gets a stage of the array (@ube.stage.make) with those staged in turn, so the DLL never holds a
'  text of the program's (a ByRef array's, VARIANT_BYREF, through a cell of the call's own: the stage, then the stage
'  again to tell whether the DLL replaced it). The lock and the reference are let go of with the store
'  (@ube.text.release). False without memory.
    AddLine State, "define internal i1 @ube.text.stagevariant(ptr %store, ptr %d, ptr %s, ptr %free) nounwind {"
    AddLine State, "entry:"
    AddLine State, "  %payload = alloca [3 x i64], align 8"
    AddLine State, "  %out = alloca ptr, align 8"
    AddLine State, "  %kind = load i16, ptr %d"
    AddLine State, "  %text = icmp eq i16 %kind, " & CStr(VARIANT_STRING) & ""
    AddLine State, "  br i1 %text, label %copy, label %notext"
    AddLine State, "copy:"
    AddLine State, "  %dt = getelementptr i8, ptr %d, i64 16"
    AddLine State, "  %st = getelementptr i8, ptr %s, i64 16"
    AddLine State, "  %ok = call i1 @ube.text.stage(ptr %store, ptr %dt, ptr %st)"
    AddLine State, "  ret i1 %ok"
    AddLine State, "notext:"
    AddLine State, "  %dnp = getelementptr i8, ptr %d, i64 8"
    AddLine State, "  %number = load i64, ptr %dnp"
    AddLine State, "  %some = icmp ne i64 %number, 0"
    AddLine State, "  %object = icmp eq i16 %kind, " & CStr(VARIANT_OBJECT) & ""
    AddLine State, "  %heldobject = and i1 %object, %some"
    AddLine State, "  br i1 %heldobject, label %hold, label %arraycheck"
    AddLine State, "hold:"
    AddLine State, "  %holdok = call i1 @ube.text.later(ptr %store, ptr @ube.later.object, ptr null, ptr %d)"
    AddLine State, "  br i1 %holdok, label %addref, label %no"
    AddLine State, "addref:"
    AddLine State, "  call void @ube.obj.addref(i64 %number)"
    AddLine State, "  ret i1 true"
    AddLine State, "arraycheck:"
    AddLine State, "  %isarray = icmp uge i16 %kind, " & CStr(VARIANT_ARRAY) & ""
    AddLine State, "  %witharray = and i1 %isarray, %some"
    AddLine State, "  br i1 %witharray, label %array, label %done"
    AddLine State, "array:"
    AddLine State, "  %byref = icmp uge i16 %kind, " & CStr(VARIANT_BYREF) & ""
    AddLine State, "  %element = and i16 %kind, " & CStr(VARIANT_ARRAY - 1) & ""
    AddLine State, "  %strings = icmp eq i16 %element, " & CStr(VARIANT_STRING) & ""
    AddLine State, "  %variants = icmp eq i16 %element, " & CStr(VARIANT_VARIANT) & ""
    AddLine State, "  %deep = or i1 %strings, %variants"
    AddLine State, "  %np = inttoptr i64 %number to ptr"
    AddLine State, "  br i1 %byref, label %linked, label %plain"
    AddLine State, "linked:"
    AddLine State, "  %lblock = load ptr, ptr %np"
    AddLine State, "  br label %got"
    AddLine State, "plain:"
    AddLine State, "  br label %got"
    AddLine State, "got:"
    AddLine State, "  %block = phi ptr [ %lblock, %linked ], [ %np, %plain ]"
    AddLine State, "  %hasblock = icmp ne ptr %block, null"
    AddLine State, "  br i1 %hasblock, label %lock, label %emptied"
    AddLine State, "lock:"
    AddLine State, "  %pl = getelementptr i8, ptr %payload, i64 8"
    AddLine State, "  store ptr %block, ptr %pl"
    AddLine State, "  %lockok = call i1 @ube.text.later(ptr %store, ptr @ube.later.vararray, ptr %free, ptr %payload)"
    AddLine State, "  br i1 %lockok, label %locked, label %no"
    AddLine State, "locked:"
    AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS) & ""
    AddLine State, "  %was = atomicrmw add ptr %locksp, i32 1 seq_cst"
    AddLine State, "  br i1 %deep, label %stage, label %done"
    AddLine State, "stage:"
    AddLine State, "  %made = call i1 @ube.stage.make(ptr %store, ptr %block, ptr %out)"
    AddLine State, "  br i1 %made, label %fill, label %no"
    AddLine State, "fill:"
    AddLine State, "  %sblock = load ptr, ptr %out"
    AddLine State, "  %filled = call i1 @ube.stage.fill(ptr %store, ptr %sblock, i1 %strings, ptr %free)"
    AddLine State, "  br i1 %filled, label %point, label %no"
    AddLine State, "point:"
    AddLine State, "  br i1 %byref, label %cell, label %pointown"
    AddLine State, "pointown:"
    AddLine State, "  %sbi = ptrtoint ptr %sblock to i64"
    AddLine State, "  store i64 %sbi, ptr %dnp"
    AddLine State, "  %snp = getelementptr i8, ptr %s, i64 8"
    AddLine State, "  store i64 %sbi, ptr %snp"
    AddLine State, "  ret i1 true"
'  A ByRef array of Strings or Variants with no elements: the DLL gets a cell of the call's own too.
    AddLine State, "emptied:"
    AddLine State, "  %emptydeep = and i1 %byref, %deep"
    AddLine State, "  br i1 %emptydeep, label %cell, label %done"
    AddLine State, "cell:"
    AddLine State, "  %cellblock = phi ptr [ %sblock, %point ], [ null, %emptied ]"
    AddLine State, "  %cellp = call ptr @ube.text.alloc(ptr %store, i64 16)"
    AddLine State, "  %cellok = icmp ne ptr %cellp, null"
    AddLine State, "  br i1 %cellok, label %pointcell, label %no"
    AddLine State, "pointcell:"
    AddLine State, "  store ptr %cellblock, ptr %cellp"
    AddLine State, "  %cellkeep = getelementptr i8, ptr %cellp, i64 8"
    AddLine State, "  store ptr %cellblock, ptr %cellkeep"
    AddLine State, "  %celli = ptrtoint ptr %cellp to i64"
    AddLine State, "  store i64 %celli, ptr %dnp"
    AddLine State, "  %snc = getelementptr i8, ptr %s, i64 8"
    AddLine State, "  store i64 %celli, ptr %snc"
    AddLine State, "  ret i1 true"
    AddLine State, "done:"
    AddLine State, "  ret i1 true"
    AddLine State, "no:"
    AddLine State, "  ret i1 false"
    AddLine State, "}"
'  Stages the elements of an array's stage (@ube.stage.make): each String (strings) or Variant a copy of the call's own.
    AddLine State, "define internal i1 @ube.stage.fill(ptr %store, ptr %stage, i1 %strings, ptr %free) nounwind {"
    AddLine State, "entry:"
    AddLine State, "  %totalp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_TOTAL) & ""
    AddLine State, "  %total = load i64, ptr %totalp"
    AddLine State, "  %datap = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_DATA) & ""
    AddLine State, "  %data = load ptr, ptr %datap"
    AddLine State, "  %startp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_WAITING + 8) & ""
    AddLine State, "  %start = load ptr, ptr %startp"
    AddLine State, "  %size = select i1 %strings, i64 8, i64 24"
    AddLine State, "  br label %loop"
    AddLine State, "loop:"
    AddLine State, "  %i = phi i64 [ 0, %entry ], [ %inext, %next ]"
    AddLine State, "  %more = icmp ult i64 %i, %total"
    AddLine State, "  br i1 %more, label %one, label %yes"
    AddLine State, "one:"
    AddLine State, "  %off = mul i64 %i, %size"
    AddLine State, "  %dp = getelementptr i8, ptr %data, i64 %off"
    AddLine State, "  %sp = getelementptr i8, ptr %start, i64 %off"
    AddLine State, "  %inext = add i64 %i, 1"
    AddLine State, "  br i1 %strings, label %text, label %variant"
    AddLine State, "text:"
    AddLine State, "  %tok = call i1 @ube.text.stage(ptr %store, ptr %dp, ptr %sp)"
    AddLine State, "  br i1 %tok, label %next, label %no"
    AddLine State, "variant:"
    AddLine State, "  %vok = call i1 @ube.text.stagevariant(ptr %store, ptr %dp, ptr %sp, ptr %free)"
    AddLine State, "  br i1 %vok, label %next, label %no"
    AddLine State, "next:"
    AddLine State, "  br label %loop"
    AddLine State, "yes:"
    AddLine State, "  ret i1 true"
    AddLine State, "no:"
    AddLine State, "  ret i1 false"
    AddLine State, "}"
'  Merges the elements of an array's stage into the program's array it was made from (at BLOCK_WAITING): each String
'  (strings) or Variant as a slot of its own.
    AddLine State, "define internal void @ube.stage.elements(ptr %ctx, ptr %stage, i1 %strings, ptr %store, ptr %free, ptr %take) {"
    AddLine State, "entry:"
    AddLine State, "  %progp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_WAITING) & ""
    AddLine State, "  %prog = load ptr, ptr %progp"
    AddLine State, "  %pdatap = getelementptr i8, ptr %prog, i64 " & CStr(BLOCK_DATA) & ""
    AddLine State, "  %pdata = load ptr, ptr %pdatap"
    AddLine State, "  %totalp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_TOTAL) & ""
    AddLine State, "  %total = load i64, ptr %totalp"
    AddLine State, "  %datap = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_DATA) & ""
    AddLine State, "  %data = load ptr, ptr %datap"
    AddLine State, "  %startp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_WAITING + 8) & ""
    AddLine State, "  %start = load ptr, ptr %startp"
    AddLine State, "  %size = select i1 %strings, i64 8, i64 24"
    AddLine State, "  br label %loop"
    AddLine State, "loop:"
    AddLine State, "  %i = phi i64 [ 0, %entry ], [ %inext, %next ]"
    AddLine State, "  %more = icmp ult i64 %i, %total"
    AddLine State, "  br i1 %more, label %one, label %done"
    AddLine State, "one:"
    AddLine State, "  %off = mul i64 %i, %size"
    AddLine State, "  %pp = getelementptr i8, ptr %pdata, i64 %off"
    AddLine State, "  %dp = getelementptr i8, ptr %data, i64 %off"
    AddLine State, "  %sp = getelementptr i8, ptr %start, i64 %off"
    AddLine State, "  %inext = add i64 %i, 1"
    AddLine State, "  br i1 %strings, label %text, label %variant"
    AddLine State, "text:"
    AddLine State, "  call void @ube.merge.text(ptr %ctx, ptr %pp, ptr %dp, ptr %sp, ptr %store, ptr %take, ptr %free)"
    AddLine State, "  br label %next"
    AddLine State, "variant:"
    AddLine State, "  call void @ube.stage.variant(ptr %ctx, ptr %pp, ptr %dp, ptr %sp, ptr %store, ptr %free, ptr %take)"
    AddLine State, "  br label %next"
    AddLine State, "next:"
    AddLine State, "  br label %loop"
    AddLine State, "done:"
    AddLine State, "  ret void"
    AddLine State, "}"
    AddLine State, "define internal void @ube.later.object(ptr %ctx, ptr %p, ptr %aux) {"
    AddLine State, "entry:"
    AddLine State, "  %op = getelementptr i8, ptr %p, i64 8"
    AddLine State, "  %o = load i64, ptr %op"
    AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 %o)"
    AddLine State, "  ret void"
    AddLine State, "}"
    AddLine State, "define internal void @ube.later.vararray(ptr %ctx, ptr %p, ptr %free) {"
    AddLine State, "entry:"
    AddLine State, "  %slot = getelementptr i8, ptr %p, i64 8"
    AddLine State, "  call void @ube.vararray.unlock(ptr %ctx, ptr %slot, ptr %free)"
    AddLine State, "  ret void"
    AddLine State, "}"
'  A Variant after the call (d the stage, s the start, place the program's): when the DLL changed it (its Kind and
'  Number, or its String's characters or address, or for another kind its last 8 bytes) the DLL's value wins: the
'  place's Variant waits in the store (@ube.text.later, freed by @ube.variant.clear at the end) and the place gets the
'  stage's Kind and Number, and for a String a copy of the text the stage points at (StringTakeUnits: all of it when it
'  is one of the call's copies, else up to its first 0; without memory error 7 and the place keeps its Variant), for a
'  Long128 its high bits. An array the DLL put there is not taken (UBE takes no array from a DLL's Variant, 0.0.269):
'  error 13 and the place keeps its Variant. Else the place keeps what the program left there, and when the stage holds
'  an array of Strings or Variants of the call's own, its elements are merged into the program's array
'  (@ube.stage.elements), also when a callback let go of that array meanwhile (it is still locked).
    AddLine State, "define internal void @ube.stage.variant(ptr %ctx, ptr %place, ptr %d, ptr %s, ptr %store, ptr %free, ptr %take) {"
    AddLine State, "entry:"
    AddLine State, "  %dhead = load i128, ptr %d, align 8"
    AddLine State, "  %shead = load i128, ptr %s, align 8"
    AddLine State, "  %headsame = icmp eq i128 %dhead, %shead"
    AddLine State, "  %dtp = getelementptr i8, ptr %d, i64 16"
    AddLine State, "  %dt = load i64, ptr %dtp"
    AddLine State, "  %stp = getelementptr i8, ptr %s, i64 16"
    AddLine State, "  %st = load i64, ptr %stp"
    AddLine State, "  %tailsame = icmp eq i64 %dt, %st"
    AddLine State, "  %bothsame = and i1 %headsame, %tailsame"
    AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING) & ""
    AddLine State, "  br i1 %bothsame, label %textcheck, label %changed"
    AddLine State, "textcheck:"
    AddLine State, "  %skind = load i16, ptr %s"
    AddLine State, "  %stext = icmp eq i16 %skind, " & CStr(VARIANT_STRING) & ""
    AddLine State, "  %sset = icmp ne i64 %st, 0"
    AddLine State, "  %owncopy = and i1 %stext, %sset"
    AddLine State, "  br i1 %owncopy, label %compare, label %arraycheck"
    AddLine State, "compare:"
    AddLine State, "  %stptr = inttoptr i64 %st to ptr"
    AddLine State, "  %same = call i1 @ube.text.same(ptr %stptr)"
    AddLine State, "  br i1 %same, label %done, label %changed"
    AddLine State, "arraycheck:"
    AddLine State, "  %snp = getelementptr i8, ptr %s, i64 8"
    AddLine State, "  %sn = load i64, ptr %snp"
    AddLine State, "  %isarray = icmp uge i16 %skind, " & CStr(VARIANT_ARRAY) & ""
    AddLine State, "  %snset = icmp ne i64 %sn, 0"
    AddLine State, "  %element = and i16 %skind, " & CStr(VARIANT_ARRAY - 1) & ""
    AddLine State, "  %strings = icmp eq i16 %element, " & CStr(VARIANT_STRING) & ""
    AddLine State, "  %variants = icmp eq i16 %element, " & CStr(VARIANT_VARIANT) & ""
    AddLine State, "  %deep = or i1 %strings, %variants"
    AddLine State, "  %withblock = and i1 %isarray, %snset"
    AddLine State, "  %staged = and i1 %withblock, %deep"
    AddLine State, "  br i1 %staged, label %elements, label %done"
    AddLine State, "elements:"
    AddLine State, "  %byref = icmp uge i16 %skind, " & CStr(VARIANT_BYREF) & ""
    AddLine State, "  %snptr = inttoptr i64 %sn to ptr"
    AddLine State, "  br i1 %byref, label %cell, label %direct"
    AddLine State, "cell:"
    AddLine State, "  %cur = load ptr, ptr %snptr"
    AddLine State, "  %origcp = getelementptr i8, ptr %snptr, i64 8"
    AddLine State, "  %origc = load ptr, ptr %origcp"
    AddLine State, "  %replaced = icmp ne ptr %cur, %origc"
    AddLine State, "  br i1 %replaced, label %refuse, label %cellkept"
    AddLine State, "cellkept:"
    AddLine State, "  %cellset = icmp ne ptr %origc, null"
    AddLine State, "  br i1 %cellset, label %merge, label %done"
    AddLine State, "direct:"
    AddLine State, "  br label %merge"
    AddLine State, "merge:"
    AddLine State, "  %sb = phi ptr [ %origc, %cellkept ], [ %snptr, %direct ]"
    AddLine State, "  call void @ube.stage.elements(ptr %ctx, ptr %sb, i1 %strings, ptr %store, ptr %free, ptr %take)"
    AddLine State, "  br label %done"
    AddLine State, "changed:"
    AddLine State, "  %dkind = load i16, ptr %d"
    AddLine State, "  %darray = icmp uge i16 %dkind, " & CStr(VARIANT_ARRAY) & ""
    AddLine State, "  br i1 %darray, label %refuse, label %kindcheck"
    AddLine State, "kindcheck:"
    AddLine State, "  %dtext = icmp eq i16 %dkind, " & CStr(VARIANT_STRING) & ""
    AddLine State, "  br i1 %dtext, label %copytext, label %other"
    AddLine State, "copytext:"
    AddLine State, "  %takelen = call i64 @ube.text.length(ptr %store, i64 %dt)"
    AddLine State, "  %before = load i8, ptr %raisingp"
    AddLine State, "  store i8 0, ptr %raisingp"
    AddLine State, "  %copied = call i64 %take(ptr %ctx, i64 %dt, i64 %takelen)"
    AddLine State, "  %now = load i8, ptr %raisingp"
    AddLine State, "  %flags = or i8 %before, %now"
    AddLine State, "  store i8 %flags, ptr %raisingp"
    AddLine State, "  %failed = icmp ne i8 %now, 0"
    AddLine State, "  br i1 %failed, label %done, label %put"
    AddLine State, "other:"
    AddLine State, "  %dwide = icmp eq i16 %dkind, " & CStr(VARIANT_LONG128) & ""
    AddLine State, "  %bits = select i1 %dwide, i64 %dt, i64 0"
    AddLine State, "  br label %put"
    AddLine State, "put:"
    AddLine State, "  %newtext = phi i64 [ %copied, %copytext ], [ %bits, %other ]"
    AddLine State, "  %waits = call i1 @ube.text.later(ptr %store, ptr @ube.variant.clear, ptr %free, ptr %place)"
    AddLine State, "  store i128 %dhead, ptr %place, align 8"
    AddLine State, "  %ptp = getelementptr i8, ptr %place, i64 16"
    AddLine State, "  store i64 %newtext, ptr %ptp"
    AddLine State, "  br label %done"
    AddLine State, "refuse:"
    AddLine State, "  call void @ube.seterror.record(ptr %ctx, i32 13)"
    AddLine State, "  store i8 1, ptr %raisingp"
    AddLine State, "  br label %done"
    AddLine State, "done:"
    AddLine State, "  ret void"
    AddLine State, "}"
  End If
  AddLine State, "define internal i1 @ube.stage.make(ptr %store, ptr %block, ptr %out) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %total = load i64, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  %size = load i64, ptr %sizep"
  AddLine State, "  %leadp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  %lead = load i64, ptr %leadp"
  AddLine State, "  %dims16 = load i16, ptr %block"
  AddLine State, "  %dims = zext i16 %dims16 to i64"
  AddLine State, "  %safedims = mul i64 %dims, 8"
  AddLine State, "  %safe = add i64 %safedims, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %head0 = add i64 %lead, %safe"
  AddLine State, "  %head15 = add i64 %head0, 15"
  AddLine State, "  %head = and i64 %head15, -16"
  AddLine State, "  %bytes = mul i64 %total, %size"
  AddLine State, "  %two = shl i64 %bytes, 1"
  AddLine State, "  %all = add i64 %head, %two"
  AddLine State, "  %start = call ptr @ube.text.alloc(ptr %store, i64 %all)"
  AddLine State, "  %got = icmp ne ptr %start, null"
  AddLine State, "  br i1 %got, label %fill, label %no"
  AddLine State, "fill:"
  AddLine State, "  %back = sub i64 0, %lead"
  AddLine State, "  %from = getelementptr i8, ptr %block, i64 %back"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %start, ptr %from, i64 %head0, i1 false)"
  AddLine State, "  %stage = getelementptr i8, ptr %start, i64 %lead"
  AddLine State, "  %d = getelementptr i8, ptr %start, i64 %head"
  AddLine State, "  %s = getelementptr i8, ptr %d, i64 %bytes"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %data = load ptr, ptr %datap"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %d, ptr %data, i64 %bytes, i1 false)"
  'The start is copied from the stage, not read from the program's elements again: another thread may store into
  'an element in between, and a start that differs from the stage would look like the DLL's change.
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %s, ptr %d, i64 %bytes, i1 false)"
  AddLine State, "  %sdatap = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  store ptr %d, ptr %sdatap"
  AddLine State, "  %slocksp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  store i32 1, ptr %slocksp"
  AddLine State, "  %sourcep = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_WAITING)
  AddLine State, "  store ptr %block, ptr %sourcep"
  AddLine State, "  %startp = getelementptr i8, ptr %stage, i64 " & CStr(BLOCK_WAITING + 8)
  AddLine State, "  store ptr %s, ptr %startp"
  AddLine State, "  store ptr %stage, ptr %out"
  AddLine State, "  ret i1 true"
  AddLine State, "no:"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
  AddLine State, "define internal void @ube.stage.bytes(ptr %place, ptr %stage, ptr %start, i64 %n) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  br label %dll"
  AddLine State, "dll:"
  AddLine State, "  %j = phi i64 [ 0, %entry ], [ %jnext, %dnext ]"
  AddLine State, "  %dmore = icmp ult i64 %j, %n"
  AddLine State, "  br i1 %dmore, label %dllone, label %done"
  AddLine State, "dllone:"
  AddLine State, "  %dp = getelementptr i8, ptr %stage, i64 %j"
  AddLine State, "  %db = load i8, ptr %dp"
  AddLine State, "  %tp = getelementptr i8, ptr %start, i64 %j"
  AddLine State, "  %tb = load i8, ptr %tp"
  AddLine State, "  %jnext = add i64 %j, 1"
  AddLine State, "  %dsame = icmp eq i8 %db, %tb"
  AddLine State, "  br i1 %dsame, label %dnext, label %copy"
  AddLine State, "dnext:"
  AddLine State, "  br label %dll"
  AddLine State, "copy:"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %place, ptr %stage, i64 %n, i1 false)"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, "define internal i1 @ube.array.fits(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %start, label %yes"
  AddLine State, "start:"
  AddLine State, "  %dims16 = load i16, ptr %block"
  AddLine State, "  %dims = zext i16 %dims16 to i64"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  br label %loop"
  AddLine State, "loop:"
  AddLine State, "  %at = load i64, ptr %i"
  AddLine State, "  %more = icmp slt i64 %at, %dims"
  AddLine State, "  br i1 %more, label %one, label %yes"
  AddLine State, "one:"
  AddLine State, "  %off = mul i64 %at, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %off2 = add i64 %off, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %lowp = getelementptr i8, ptr %block, i64 %off2"
  AddLine State, "  %low = load i64, ptr %lowp"
  AddLine State, "  %countp = getelementptr i8, ptr %lowp, i64 8"
  AddLine State, "  %count = load i64, ptr %countp"
  AddLine State, "  %lowabove = icmp sge i64 %low, -2147483648"
  AddLine State, "  %lowbelow = icmp sle i64 %low, 2147483647"
  AddLine State, "  %countfits = icmp ule i64 %count, 4294967295"
  AddLine State, "  %past = add i64 %low, %count"
  AddLine State, "  %upfits = icmp sle i64 %past, 2147483648"
  AddLine State, "  %fit1 = and i1 %lowabove, %lowbelow"
  AddLine State, "  %fit2 = and i1 %fit1, %countfits"
  AddLine State, "  %fit = and i1 %fit2, %upfits"
  AddLine State, "  %next = add i64 %at, 1"
  AddLine State, "  store i64 %next, ptr %i"
  AddLine State, "  br i1 %fit, label %loop, label %no"
  AddLine State, "yes:"
  AddLine State, "  ret i1 true"
  AddLine State, "no:"
  AddLine State, "  ret i1 false"
  AddLine State, "}"
  AddLine State, "define internal void @ube.array.hold(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %lock, label %done"
  AddLine State, "lock:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw add ptr %locksp, i32 1 seq_cst"
  AddLine State, "  %more = add i32 %locks, 1"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  '@ube.array.unhold(ptr block) unlocks what hold locked (null: nothing; 0.0.288).
  AddLine State, "define internal void @ube.array.unhold(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %set = icmp ne ptr %block, null"
  AddLine State, "  br i1 %set, label %unlock, label %done"
  AddLine State, "unlock:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  br label %done"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
  '@ube.array.drop(ptr block) unlocks what hold locked and returns true when that was its last lock (0.0.288): only
  'that caller may then free a block that is no longer the program's.
  AddLine State, "define internal i1 @ube.array.drop(ptr %block) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %locksp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  %last = icmp eq i32 %locks, 1"
  AddLine State, "  ret i1 %last"
  AddLine State, "}"
  '@ube.array.keep (a dynamic Variant array in a record a Declare got; 0.0.269): unlocks the block the call started
  'with (old; null for none) and returns 0 when the DLL left it there; else gives the DLL's back (SafeArrayDestroy),
  'puts old back and returns 13: UBE takes nothing from a DLL's Variants.
  AddLine State, "define internal i32 @ube.array.keep(ptr %place, ptr %old) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %new = load ptr, ptr %place"
  AddLine State, "  %hasold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hasold, label %unlock, label %compare"
  AddLine State, "unlock:"
  AddLine State, "  %locksp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  %fewer = sub i32 %locks, 1"
  AddLine State, "  br label %compare"
  AddLine State, "compare:"
  AddLine State, "  %same = icmp eq ptr %new, %old"
  AddLine State, "  br i1 %same, label %kept, label %changed"
  AddLine State, "changed:"
  AddLine State, "  %hasnew = icmp ne ptr %new, null"
  AddLine State, "  br i1 %hasnew, label %give, label %restore"
  AddLine State, "give:"
  AddLine State, "  call void @ube.library.destroyarray(ptr %new)"
  AddLine State, "  br label %restore"
  AddLine State, "restore:"
  AddLine State, "  store ptr %old, ptr %place"
  AddLine State, "  ret i32 13"
  AddLine State, "kept:"
  AddLine State, "  ret i32 0"
  AddLine State, "}"
  AddLine State, "define internal i32 @ube.array.taken(ptr %place, ptr %old, i64 %size, ptr %dll, ptr %store) nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %i = alloca i64"
  AddLine State, "  %total = alloca i128"
  AddLine State, "  %new = load ptr, ptr %place"
  AddLine State, "  %callerdoes = icmp ne ptr %dll, null"
  AddLine State, "  %hasold = icmp ne ptr %old, null"
  AddLine State, "  br i1 %hasold, label %unlock, label %compare"
  AddLine State, "unlock:"
  AddLine State, "  %locksp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  %locks = atomicrmw sub ptr %locksp, i32 1 seq_cst"
  AddLine State, "  %fewer = sub i32 %locks, 1"
  AddLine State, "  br label %compare"
  AddLine State, "compare:"
  AddLine State, "  %left = phi i32 [ %fewer, %unlock ], [ 0, %entry ]"
  AddLine State, "  %same = icmp eq ptr %new, %old"
  AddLine State, "  br i1 %same, label %done, label %changed"
  AddLine State, "changed:"
  'A block the caller made (BLOCK_FLAGS 1: a fixed array passed to an array parameter, 0.0.270) cannot be replaced or
  'emptied: the DLL's is given back, the block put back, error 13 (VB6's for an array stored into a fixed array
  'passed to an array parameter).
  AddLine State, "  br i1 %hasold, label %oldkind, label %changednew"
  AddLine State, "oldkind:"
  AddLine State, "  %oflagsp = getelementptr i8, ptr %old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  %oflags = load i64, ptr %oflagsp"
  AddLine State, "  %callers = icmp eq i64 %oflags, 1"
  'Still locked by another (a second argument of the same call, a call on another thread): it cannot be freed now,
  'so the DLL's is given back and the block kept, error 10 (0.0.288).
  AddLine State, "  %ostill = icmp ne i32 %left, 0"
  AddLine State, "  %keepold = or i1 %callers, %ostill"
  AddLine State, "  %code = select i1 %callers, i32 13, i32 10"
  AddLine State, "  br i1 %keepold, label %fixedchanged, label %changednew"
  AddLine State, "fixedchanged:"
  AddLine State, "  %fhasnew = icmp ne ptr %new, null"
  AddLine State, "  br i1 %fhasnew, label %fgive, label %frestore"
  AddLine State, "fgive:"
  AddLine State, "  call void @ube.library.destroyarray(ptr %new)"
  AddLine State, "  br label %frestore"
  AddLine State, "frestore:"
  AddLine State, "  store ptr %old, ptr %place"
  AddLine State, "  ret i32 %code"
  AddLine State, "changednew:"
  AddLine State, "  %hasnew = icmp ne ptr %new, null"
  AddLine State, "  br i1 %hasnew, label %check, label %emptied"
  AddLine State, "emptied:"
  AddLine State, "  br i1 %callerdoes, label %leftold, label %dropold"
  AddLine State, "leftold:"
  AddLine State, "  ret i32 2"
  AddLine State, "dropold:"
  AddLine State, "  br i1 %hasold, label %freeold, label %done"
  AddLine State, "freeold:"
  AddLine State, "  %later = icmp ne ptr %store, null"
  AddLine State, "  br i1 %later, label %deferold, label %freenow"
  AddLine State, "deferold:"
  AddLine State, "  call void @ube.text.defer(ptr %store, ptr %old)"
  AddLine State, "  br label %done"
  AddLine State, "freenow:"
  AddLine State, "  call void @ube.array.free(ptr %old)"
  AddLine State, "  br label %done"
  'The DLL's SAFEARRAY: 1 to 60 dimensions (VB6's most) of elements of the array's size.
  AddLine State, "check:"
  AddLine State, "  %dims16 = load i16, ptr %new"
  AddLine State, "  %dims = zext i16 %dims16 to i64"
  AddLine State, "  %esizep = getelementptr i8, ptr %new, i64 4"
  AddLine State, "  %esize32 = load i32, ptr %esizep"
  AddLine State, "  %esize = zext i32 %esize32 to i64"
  AddLine State, "  %samesize = icmp eq i64 %esize, %size"
  AddLine State, "  %somedims = icmp ugt i64 %dims, 0"
  AddLine State, "  %fewdims = icmp ule i64 %dims, 60"
  AddLine State, "  %dimsfine = and i1 %somedims, %fewdims"
  AddLine State, "  %fine = and i1 %samesize, %dimsfine"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  store i128 1, ptr %total"
  AddLine State, "  br i1 %fine, label %countloop, label %mismatch"
  AddLine State, "countloop:"
  AddLine State, "  %ni = load i64, ptr %i"
  AddLine State, "  %nmore = icmp slt i64 %ni, %dims"
  AddLine State, "  br i1 %nmore, label %countone, label %make"
  AddLine State, "countone:"
  AddLine State, "  %noff = mul i64 %ni, 8"
  AddLine State, "  %noff2 = add i64 %noff, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %ncountp = getelementptr i8, ptr %new, i64 %noff2"
  AddLine State, "  %ncount32 = load i32, ptr %ncountp"
  AddLine State, "  %ncount = zext i32 %ncount32 to i128"
  AddLine State, "  %nt = load i128, ptr %total"
  AddLine State, "  %nprod = mul i128 %nt, %ncount"
  AddLine State, "  store i128 %nprod, ptr %total"
  AddLine State, "  %nnext = add i64 %ni, 1"
  AddLine State, "  store i64 %nnext, ptr %i"
  AddLine State, "  %nbig = icmp ugt i128 %nprod, 281474976710656"
  AddLine State, "  br i1 %nbig, label %nomemory, label %countloop"
  AddLine State, "make:"
  AddLine State, "  %t = load i128, ptr %total"
  AddLine State, "  %sizew = zext i64 %size to i128"
  AddLine State, "  %bytesw = mul i128 %t, %sizew"
  AddLine State, "  %toobig = icmp ugt i128 %bytesw, 281474976710656"
  AddLine State, "  br i1 %toobig, label %nomemory, label %allocate"
  AddLine State, "allocate:"
  AddLine State, "  %t64 = trunc i128 %t to i64"
  AddLine State, "  %bytes = trunc i128 %bytesw to i64"
  AddLine State, "  %leaddims = mul i64 %dims, " & CStr(BLOCK_BOUND_SIZE)
  AddLine State, "  %lead = add i64 %leaddims, " & CStr(BLOCK_LEAD_FIXED)
  AddLine State, "  %safedims = mul i64 %dims, 8"
  AddLine State, "  %safe = add i64 %safedims, " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %head0 = add i64 %lead, %safe"
  AddLine State, "  %head15 = add i64 %head0, 15"
  AddLine State, "  %head = and i64 %head15, -16"
  AddLine State, "  %all = add i64 %head, %bytes"
  AddLine State, "  %start = call ptr @ube.heap.allocate(i64 %all)"
  AddLine State, "  %got = icmp ne ptr %start, null"
  AddLine State, "  br i1 %got, label %fill, label %nomemory"
  AddLine State, "fill:"
  AddLine State, "  %block = getelementptr i8, ptr %start, i64 %lead"
  AddLine State, "  store i16 %dims16, ptr %block"
  AddLine State, "  %safesizep = getelementptr i8, ptr %block, i64 4"
  AddLine State, "  store i32 %esize32, ptr %safesizep"
  AddLine State, "  %totalp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  store i64 %t64, ptr %totalp"
  AddLine State, "  %sizep = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  store i64 %size, ptr %sizep"
  AddLine State, "  %leadp = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_LEAD)
  AddLine State, "  store i64 %lead, ptr %leadp"
  AddLine State, "  %data = getelementptr i8, ptr %start, i64 %head"
  AddLine State, "  %datap = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  store ptr %data, ptr %datap"
  'Its bounds, the SAFEARRAY's as they are, and UBE's 64-bit ones from them (the first dimension's last there).
  AddLine State, "  %newsafe = getelementptr i8, ptr %new, i64 " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  %blocksafe = getelementptr i8, ptr %block, i64 " & CStr(BLOCK_SAFE_BOUNDS)
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %blocksafe, ptr %newsafe, i64 %safedims, i1 false)"
  AddLine State, "  store i64 0, ptr %i"
  AddLine State, "  br label %fillloop"
  AddLine State, "fillloop:"
  AddLine State, "  %fi = load i64, ptr %i"
  AddLine State, "  %fmore = icmp slt i64 %fi, %dims"
  AddLine State, "  br i1 %fmore, label %fillone, label %copy"
  AddLine State, "fillone:"
  AddLine State, "  %frev = sub i64 %dims, %fi"
  AddLine State, "  %frev1 = sub i64 %frev, 1"
  AddLine State, "  %fsoff = mul i64 %frev1, 8"
  AddLine State, "  %fsp = getelementptr i8, ptr %newsafe, i64 %fsoff"
  AddLine State, "  %fcount32 = load i32, ptr %fsp"
  AddLine State, "  %fcount = zext i32 %fcount32 to i64"
  AddLine State, "  %fslp = getelementptr i8, ptr %fsp, i64 4"
  AddLine State, "  %flow32 = load i32, ptr %fslp"
  AddLine State, "  %flow = sext i32 %flow32 to i64"
  AddLine State, "  %foff = mul i64 %fi, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  %foff2 = add i64 %foff, " & CStr(BLOCK_BOUNDS)
  AddLine State, "  %fbp = getelementptr i8, ptr %block, i64 %foff2"
  AddLine State, "  store i64 %flow, ptr %fbp"
  AddLine State, "  %fcp = getelementptr i8, ptr %fbp, i64 8"
  AddLine State, "  store i64 %fcount, ptr %fcp"
  AddLine State, "  %fnext = add i64 %fi, 1"
  AddLine State, "  store i64 %fnext, ptr %i"
  AddLine State, "  br label %fillloop"
  AddLine State, "copy:"
  AddLine State, "  %newdatap = getelementptr i8, ptr %new, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %newdata = load ptr, ptr %newdatap"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %data, ptr %newdata, i64 %bytes, i1 false)"
  AddLine State, "  store ptr %block, ptr %place"
  AddLine State, "  br i1 %callerdoes, label %handover, label %giveback"
  AddLine State, "handover:"
  AddLine State, "  store ptr %new, ptr %dll"
  AddLine State, "  ret i32 1"
  AddLine State, "giveback:"
  AddLine State, "  call void @ube.library.destroyarray(ptr %new)"
  AddLine State, "  br label %dropold"
  AddLine State, "mismatch:"
  AddLine State, "  call void @ube.library.destroyarray(ptr %new)"
  AddLine State, "  store ptr %old, ptr %place"
  AddLine State, "  ret i32 13"
  AddLine State, "nomemory:"
  AddLine State, "  call void @ube.library.destroyarray(ptr %new)"
  AddLine State, "  store ptr %old, ptr %place"
  AddLine State, "  ret i32 7"
  AddLine State, "done:"
  AddLine State, "  ret i32 0"
  AddLine State, "}"
End Sub

'Writes one procedure. Every variable, also one declared inside a block, lives for the whole call and starts
'at 0, except a Static one, which lives in the module (EmitLastingVariable); a ByVal parameter starts with the value passed to it (%a<node>). A ByRef parameter is no variable of
'its own: it is the address passed (%a<node>). A Function's value is one of the variables and is returned at
'the end. Only Main is seen outside the program's own IR (the start-up code calls it).
Private Sub EmitProcedure(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal IsMain As Boolean)
  Dim Statement As Long
  Dim Linkage As String
  Dim Result As Long
  Dim Parameters As String
  Dim Start As String
  Dim DefineLine As Long

  If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then
    EmitLibraryProcedure Unit, State, Procedure
    Exit Sub
  End If
  State.Procedure = Procedure
  State.ProcedureFrame = FrameName(Unit, Procedure)
  State.EdgeKeys = " "
  State.RaiseKeys = " "
  If Not IsMain Then Linkage = "internal "
  Result = Unit.Nodes(Procedure).Link
  'A procedure of a class works on one object (Me, %me), which comes first.
  If IsClassProcedure(Unit, Procedure) Then Parameters = ", ptr %me"
  If (Result <> 0) Then
    'A Function that returns a record writes it where its caller says (IsRecordValue).
    If IsRecordValue(Unit, Result) Then Parameters = Parameters & ", ptr " & VariableName(Unit, Result)
  End If
  Statement = Unit.Nodes(Procedure).FirstChild
  Do While (Statement <> 0)
    If IsParameter(Unit, Statement) Then
      Parameters = Parameters & ", " & ParameterType(Unit, Statement) & " %a" & CStr(Statement)
      'A ByRef Variant parameter: the link to a variable passed itself, or null (EmitLinkedStore).
      If IsLinkedParameter(Unit, Statement) Then Parameters = Parameters & ", ptr %k" & CStr(Statement)
    End If
    Statement = Unit.Nodes(Statement).NextSibling
  Loop
  DefineLine = State.Count
  AddLine State, "define " & Linkage & ReturnType(Unit, Procedure) & " " & ProcedureName(Unit, Procedure, IsMain) & "(ptr %ctx" & Parameters & ") {"
  AddLine State, "entry:"
  State.EntryLine = State.Count
  State.EntryAllocas = ""
  State.FrameBytes = 0
  State.TempSlots = ""
  State.HasAsm = False
  State.VariantTemps = ""
  State.LockSlots = ""
  State.LockFlags = " "
  State.SlotsMade = " "
  State.StatementLine = 0
  State.StatementInits = ""
  State.SlotStatements = " "
  State.ResultPlaces = " "
  State.LargePlaces = " "
  State.LargeLine = 0
  State.ObjectTemps = ""
  State.ObjectSlots = ""
  State.OwnedTop = 0
  AddLine State, ""
  If IsClassProcedure(Unit, Procedure) Then EmitFieldPlaces Unit, State
  If (Len(State.ThreadPlaces) > 0) Then AddLine State, State.ThreadPlaces
  Statement = Unit.Nodes(Procedure).FirstChild
  Do While (Statement <> 0)
    If (Unit.Nodes(Statement).Kind = NODE_WITH) Then
      'Whether the With block is set: only its With statement sets it, End With clears it (EmitWith).
      AddFrame State, 16
      AddLine State, "  %w" & CStr(Statement) & " = alloca i8"
      AddLine State, "  store i8 0, ptr %w" & CStr(Statement)
    ElseIf IsStringSelect(Unit, Statement) Then
      'The String a Select Case on Strings compares with: empty until it is worked out (EmitSelectString).
      AddFrame State, 16
      AddLine State, "  " & SelectSlot(Statement) & " = alloca i64"
      AddLine State, "  store i64 0, ptr " & SelectSlot(Statement)
    ElseIf (Unit.Nodes(Statement).Kind <> NODE_DIM) Then
      'Not a variable.
    ElseIf (Unit.Nodes(Statement).Link = VARIABLE_STATIC) Then
      'A Static variable: it lives in the module (EmitLastingVariable), or in the object in a class (a field,
      'EmitFieldPlaces), and keeps its value.
    ElseIf (Unit.Nodes(Statement).Link = PLACE_ADDRESS) Then
      'A With's place for a record that is used itself: its address (EmitWith).
      AddFrame State, 16
      AddLine State, "  " & VariableName(Unit, Statement) & " = alloca ptr"
      AddLine State, "  store ptr null, ptr " & VariableName(Unit, Statement)
    ElseIf IsDynamicArray(Unit, Statement) Then
      'A dynamic array: the address of its block, null until ReDim; given back at the end (EmitFreeDynamicArrays).
      AddFrame State, 16
      AddLine State, "  " & VariableName(Unit, Statement) & " = alloca ptr"
      AddLine State, "  store ptr null, ptr " & VariableName(Unit, Statement)
    ElseIf (Unit.Nodes(Statement).Bounds = DYNAMIC_BOUNDS) Then
      'An array parameter: the place of the caller's array (%a<node>, EmitArrayPlace).
    ElseIf IsLargeLocal(Unit, Statement) Then
      'A large array or record: its memory is taken after the variables, all 0 (EmitLargeArrays).
    ElseIf (Unit.Nodes(Statement).Bounds <> 0) Then
      'An array: its elements side by side, all 0 at each call.
      AddFrame State, Unit.Nodes(Statement).Size
      AddLine State, "  " & VariableName(Unit, Statement) & " = alloca " & ArrayIRType(Unit, Statement) & ", align 16"
      AddLine State, "  call void @llvm.memset.p0.i64(ptr " & VariableName(Unit, Statement) & ", i8 0, i64 " & CStr(Unit.Nodes(Statement).Size) & ", i1 false)"
    Else
      If ((Unit.Nodes(Statement).Flags = TYPE_RECORD) And (Unit.Nodes(Statement).Link <> PARAMETER_BYREF)) Then
        'A record: its bytes, aligned for its largest member, all 0 (a Function's record too, at each call).
        If Not IsRecordValue(Unit, Statement) Then
          AddFrame State, Unit.Nodes(Unit.Nodes(Statement).Record).Size
          AddLine State, "  " & VariableName(Unit, Statement) & " = alloca " & RecordIRType(Unit, Unit.Nodes(Statement).Record) & ", align 8"
        End If
        AddLine State, "  call void @llvm.memset.p0.i64(ptr " & VariableName(Unit, Statement) & ", i8 0, i64 " & CStr(Unit.Nodes(Unit.Nodes(Statement).Record).Size) & ", i1 false)"
      ElseIf (Unit.Nodes(Statement).Link <> PARAMETER_BYREF) Then
        If IsParameter(Unit, Statement) Then Start = "%a" & CStr(Statement) Else Start = ZeroOf(Unit.Nodes(Statement).Flags)
        AddFrame State, 16
        AddLine State, "  " & VariableName(Unit, Statement) & " = alloca " & IRType(Unit.Nodes(Statement).Flags)
        AddLine State, "  store " & IRType(Unit.Nodes(Statement).Flags) & " " & Start & ", ptr " & VariableName(Unit, Statement)
      End If
    End If
    Statement = NextInSource(Unit, Statement, Procedure)
  Loop
  StartHandling Unit, State, Procedure
  EmitLargeArrays Unit, State, Procedure, IsMain
  'A ByVal object parameter holds a reference of its own, given back as the procedure ends (EmitReleaseObjects).
  Statement = Unit.Nodes(Procedure).FirstChild
  Do While (Statement <> 0)
    If ((Unit.Nodes(Statement).Kind = NODE_DIM) And (Unit.Nodes(Statement).Link = PARAMETER_BYVAL)) Then
      If (Unit.Nodes(Statement).Flags = TYPE_OBJECT) Then AddLine State, "  call void @ube.obj.addref(i64 %a" & CStr(Statement) & ")"
    End If
    Statement = Unit.Nodes(Statement).NextSibling
  Loop
  EmitStatements Unit, State, Procedure
  FlushStatementInits State
  If (State.LargeLine <> 0) Then State.Lines(State.LargeLine) = LargePlacesText(Unit, State, Procedure, IsMain)
  State.LargeLine = 0
  State.Lines(State.EntryLine) = State.EntryAllocas
  AddLine State, "  br label %return"
  AddLine State, "return:"
  If State.HasHandler Then
    'Leaving while the handler runs clears Err (VB6, measured 2026-12-09).
    AddLine State, "  %return.busy = load i8, ptr %eh.busy"
    AddLine State, "  %return.handling = icmp ne i8 %return.busy, 0"
    AddLine State, "  br i1 %return.handling, label %return.clear, label %return.done"
    AddLine State, "return.clear:"
    EmitClearError State
    AddLine State, "  br label %return.done"
    AddLine State, "return.done:"
  End If
  'The arrays its Withs locked first, so its own can be given back; then Strings: those of a large String
  'array are in its memory.
  EmitWithUnlocks Unit, State, Procedure
  EmitReleaseObjectSlots State, State.ObjectSlots
  EmitReleaseObjects Unit, State, Procedure, False
  EmitFreeStrings Unit, State, Procedure, False
  EmitFreeLargeArrays Unit, State, Procedure, 0
  EmitFreeLargePlaces State, ""
  EmitFreeDynamicArrays Unit, State, Procedure, False
  If (ReturnType(Unit, Procedure) = "ptr") Then
    'Its array goes to the caller, elements and all.
    AddLine State, "  %result = load ptr, ptr " & VariableName(Unit, Result)
    AddLine State, "  ret ptr %result"
  ElseIf (ReturnType(Unit, Procedure) <> "void") Then
    AddLine State, "  %result = load " & IRType(Unit.Nodes(Result).Flags) & ", ptr " & VariableName(Unit, Result)
    AddLine State, "  ret " & IRType(Unit.Nodes(Result).Flags) & " %result"
  Else
    AddLine State, "  ret void"
  End If
  If State.UsesLeave Then
    'Left by Err.Raise: Err keeps the raised number, also from inside the handler.
    AddLine State, "leave:"
    EmitWithUnlocks Unit, State, Procedure
    EmitReleaseObjectSlots State, State.ObjectSlots
    EmitReleaseObjects Unit, State, Procedure, True
    EmitFreeStrings Unit, State, Procedure, True
    EmitFreeLargeArrays Unit, State, Procedure, 0
    EmitFreeLargePlaces State, ""
    EmitFreeDynamicArrays Unit, State, Procedure, True
    If (ReturnType(Unit, Procedure) = "void") Then
      AddLine State, "  ret void"
    ElseIf (ReturnType(Unit, Procedure) = "ptr") Then
      'Its array was given back above; the caller does not use the value.
      AddLine State, "  ret ptr null"
    ElseIf ((Unit.Nodes(Result).Flags = TYPE_STRING) Or (Unit.Nodes(Result).Flags = TYPE_OBJECT)) Then
      'Its String was freed above, its object let go; the caller does not use the value.
      AddLine State, "  ret i64 0"
    Else
      AddLine State, "  %leave.result = load " & IRType(Unit.Nodes(Result).Flags) & ", ptr " & VariableName(Unit, Result)
      AddLine State, "  ret " & IRType(Unit.Nodes(Result).Flags) & " %leave.result"
    End If
  End If
  If State.HasHandler Then EmitHandling State
  AddLine State, "}"
  State.Procedure = 0
  'Its frame's size, for the stack check of its callers (EmitCall): with the depth of the calls it makes
  'unchecked, written by StackDepths. A large frame is never inlined, so no caller's frame grows beyond what
  'its own callers checked for.
  If IsMain Then AddDepth State, FrameName(Unit, Procedure), State.FrameBytes, 2 Else AddDepth State, FrameName(Unit, Procedure), State.FrameBytes, 1
  If (State.FrameBytes >= LARGE_FRAME) Then State.Lines(DefineLine) = Left$(State.Lines(DefineLine), Len(State.Lines(DefineLine)) - 2) & " noinline {"
  If State.HasAsm Then
    'An Asm block (EmitAsm): its operands stay in the frame, at rbp, while it pushes; it is never inlined into a
    'procedure without a frame pointer.
    If (Right$(State.Lines(DefineLine), 10) <> " noinline {") Then State.Lines(DefineLine) = Left$(State.Lines(DefineLine), Len(State.Lines(DefineLine)) - 2) & " noinline {"
    State.Lines(DefineLine) = Left$(State.Lines(DefineLine), Len(State.Lines(DefineLine)) - 2) & " noredzone ""frame-pointer""=""all"" {"
  End If
End Sub

'Tells whether a node of a procedure is a large local: an array or a record of more than LARGE_ARRAY bytes,
'whose memory comes from the system at each call instead of from the stack (EmitLargeArrays). Not a
'parameter, nor a Function's record (the caller's place).
Private Function IsLargeLocal(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If ((Unit.Nodes(Node).Flags = TYPE_NONE) Or (Unit.Nodes(Node).Link = PLACE_ADDRESS) Or (Unit.Nodes(Node).Link = VARIABLE_STATIC)) Then Exit Function
  If (Unit.Nodes(Node).Bounds = 0) Then
    If (Unit.Nodes(Node).Flags <> TYPE_RECORD) Then Exit Function
    If IsParameter(Unit, Node) Then Exit Function
    If IsRecordValue(Unit, Node) Then Exit Function
    IsLargeLocal = (Unit.Nodes(Unit.Nodes(Node).Record).Size > LARGE_ARRAY)
    Exit Function
  End If
  If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then Exit Function
  IsLargeLocal = (Unit.Nodes(Node).Size > LARGE_ARRAY)
End Function

'Returns the bytes of a large local (IsLargeLocal): an array's, or a record's.
Private Function LargeLocalSize(Unit As SourceUnit, ByVal Node As Long) As Long
  If (Unit.Nodes(Node).Bounds = 0) Then LargeLocalSize = Unit.Nodes(Unit.Nodes(Node).Record).Size Else LargeLocalSize = Unit.Nodes(Node).Size
End Function

'Takes the memory of a procedure's large arrays from the system, one after the other at the start of each
'call: the host's @ube.heap.allocate(i64 bytes) gives it all 0, or null when there is none. Then the array's
'name (%v<node>) is that address, so it is used like any other array; it does not count in the frame. When one
'gets no memory, those taken before it are given back and the call fails with error 7 (Out of memory) like
'Err.Raise, before its own handler is set, so its caller's statement is abandoned; Main ends the program with
'exit code 7 instead (the host's @ube.exit).
Private Sub EmitLargeArrays(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal IsMain As Boolean)
  Dim Node As Long
  Dim Name As String
  Dim Label As String
  Dim Returns As String

  Returns = ReturnType(Unit, Procedure)
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsLargeLocal(Unit, Node) Then
      Name = VariableName(Unit, Node)
      Label = "large" & CStr(Node)
      AddLine State, "  " & Name & " = call ptr @ube.heap.allocate(i64 " & CStr(LargeLocalSize(Unit, Node)) & ")"
      AddLine State, "  %" & Label & ".taken = icmp ne ptr " & Name & ", null"
      AddLine State, "  br i1 %" & Label & ".taken, label %" & Label & ".next, label %" & Label & ".none"
      AddLine State, Label & ".none:"
      EmitFreeLargeArrays Unit, State, Procedure, Node
      If IsMain Then
        AddLine State, "  call void @ube.exit(i32 " & CStr(ERROR_OUT_OF_MEMORY) & ")"
        AddLine State, "  unreachable"
      Else
        EmitCallFailure State, ERROR_OUT_OF_MEMORY
        If (Returns = "void") Then AddLine State, "  ret void" Else AddLine State, "  ret " & Returns & " zeroinitializer"
      End If
      AddLine State, Label & ".next:"
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
  'The large records Functions return to this procedure's calls are found as its statements are written: a
  'line is kept for them (LargePlacesText).
  State.LargeLine = State.Count
  AddLine State, ""
End Sub

'Returns the IR that takes the memory of a procedure's large call places (State.LargePlaces: the record a
'Function returns, over LARGE_ARRAY bytes) from the system, all 0, one after the other after its large arrays,
'as EmitLargeArrays does: without memory, what was taken is given back and the call fails with error 7 (Main:
'the program ends with 7). "" when there are none.
Private Function LargePlacesText(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal IsMain As Boolean) As String
  Dim Start As Long
  Dim Finish As Long
  Dim Item As String
  Dim Place As String
  Dim Text As String
  Dim First As Long
  Dim Index As Long
  Dim Returns As String

  Returns = ReturnType(Unit, Procedure)
  Start = 2
  Do While (Start <= Len(State.LargePlaces))
    Finish = InStr(Start, State.LargePlaces, " ")
    Item = Mid$(State.LargePlaces, Start, (Finish - Start))
    Place = Left$(Item, (InStr(Item, ":") - 1))
    Text = Text & "  " & Place & " = call ptr @ube.heap.allocate(i64 " & Mid$(Item, (InStr(Item, ":") + 1)) & ")" & vbLf
    Text = Text & "  " & Place & ".taken = icmp ne ptr " & Place & ", null" & vbLf
    Text = Text & "  br i1 " & Place & ".taken, label " & Place & ".next, label " & Place & ".none" & vbLf
    Text = Text & Mid$(Place, 2) & ".none:" & vbLf
    'What was taken before it goes back: the large arrays, the places before this one.
    First = State.Count
    EmitFreeLargeArrays Unit, State, Procedure, 0
    EmitFreeLargePlaces State, Place
    If IsMain Then
      AddLine State, "  call void @ube.exit(i32 " & CStr(ERROR_OUT_OF_MEMORY) & ")"
      AddLine State, "  unreachable"
    Else
      EmitCallFailure State, ERROR_OUT_OF_MEMORY
      If (Returns = "void") Then AddLine State, "  ret void" Else AddLine State, "  ret " & Returns & " zeroinitializer"
    End If
    'The lines just written are taken back out: they go into the kept line instead.
    For Index = First To (State.Count - 1)
      Text = Text & State.Lines(Index) & vbLf
    Next Index
    State.Count = First
    Text = Text & Mid$(Place, 2) & ".next:"
    Start = (Finish + 1)
    If (Start <= Len(State.LargePlaces)) Then Text = Text & vbLf
  Loop
  LargePlacesText = Text
End Function

'Gives back the memory of the procedure's large call places (State.LargePlaces), all of them, or with Before
'set (a place's IR name) only those that come before that one.
Private Sub EmitFreeLargePlaces(State As EmitState, ByVal Before As String)
  Dim Start As Long
  Dim Finish As Long
  Dim Item As String
  Dim Place As String

  Start = 2
  Do While (Start <= Len(State.LargePlaces))
    Finish = InStr(Start, State.LargePlaces, " ")
    Item = Mid$(State.LargePlaces, Start, (Finish - Start))
    Place = Left$(Item, (InStr(Item, ":") - 1))
    If (Place = Before) Then Exit Do
    AddLine State, "  call void @ube.heap.free(ptr " & Place & ")"
    Start = (Finish + 1)
  Loop
End Sub

'Gives back the memory of a procedure's large arrays (the host's @ube.heap.free), all of them, or with Before
'set only those that come before that one.
Private Sub EmitFreeLargeArrays(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Before As Long)
  Dim Node As Long

  Node = Unit.Nodes(Procedure).FirstChild
  Do While ((Node <> 0) And (Node <> Before))
    If IsLargeLocal(Unit, Node) Then AddLine State, "  call void @ube.heap.free(ptr " & VariableName(Unit, Node) & ")"
    Node = NextInSource(Unit, Node, Procedure)
  Loop
End Sub

'Returns the address of the place that holds an array's block, for an element of it (Node: a NODE_INDEX) or
'a reference to it (a ReDim, an Erase, a name): its variable's (VariableName), or, for an array in a record,
'where it is in the record: after an element or a Function's record (Extra: that member, worked out), else
'in the variable or With place (NameAddress). A ReDim's or Erase's array that an element gives (Index: the
'reference, X(2).Arr, worked out by EmitHeldArray) is where the reference's value says.
Private Function ArrayPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  If (ArrayCallValue(Unit, Node) <> 0) Then
    'The array a Function gave: the call's value is its temporary slot (EmitArrayTemp).
    ArrayPlace = State.Values(Node)
    Exit Function
  End If
  If (Unit.Nodes(Node).Kind = NODE_INDEX) Then
    If (Unit.Nodes(Node).Extra <> 0) Then
      ArrayPlace = State.Values(Unit.Nodes(Node).Extra)
      Exit Function
    End If
  ElseIf ((Unit.Nodes(Node).Kind = NODE_REDIM) Or (Unit.Nodes(Node).Kind = NODE_ERASE) Or (Unit.Nodes(Node).Kind = NODE_ARRAY_SET) Or _
      (Unit.Nodes(Node).Kind = NODE_BYTES_SET) Or (Unit.Nodes(Node).Kind = NODE_ARRAY_TAKE)) Then
    'Also the target of T(1).V = A (Index: the target's top, a NODE_MEMBER, ParseElementAssignment).
    If (Unit.Nodes(Node).Index <> 0) Then
      If (Unit.Nodes(Unit.Nodes(Node).Index).Kind = NODE_MEMBER) Then
        ArrayPlace = State.Values(Unit.Nodes(Node).Index)
        Exit Function
      End If
    End If
  ElseIf (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
    'An array in a record that an element or a Function gives (T(1).V): the member's value is its place
    '(EmitMemberValue).
    ArrayPlace = State.Values(Node)
    Exit Function
  End If
  If (Unit.Nodes(Node).Member <> 0) Then
    ArrayPlace = NameAddress(Unit, State, Node)
  Else
    ArrayPlace = VariableName(Unit, Unit.Nodes(Node).Link)
  End If
End Function

'Tells whether the elements of an array (DimNode) hold what must be given back with them: Strings, objects
'(a reference each), or records that need routines (RecordNeedsRoutines: Strings or dynamic arrays in them).
Private Function ElementsNeedRelease(Unit As SourceUnit, ByVal DimNode As Long) As Boolean
  If ((Unit.Nodes(DimNode).Flags = TYPE_STRING) Or (Unit.Nodes(DimNode).Flags = TYPE_OBJECT)) Then
    ElementsNeedRelease = True
  ElseIf (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    ElementsNeedRelease = RecordNeedsRoutines(Unit, Unit.Nodes(DimNode).Record)
  End If
End Function

'Returns the Type of an array's records (DimNode), or 0 for an array of anything else.
Private Function ElementRecord(Unit As SourceUnit, ByVal DimNode As Long) As Long
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then ElementRecord = Unit.Nodes(DimNode).Record
End Function

'Returns the bytes of one element of an array (DimNode).
Private Function ElementBytes(Unit As SourceUnit, ByVal DimNode As Long) As Long
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    ElementBytes = Unit.Nodes(Unit.Nodes(DimNode).Record).Size
  Else
    ElementBytes = (TypeBits(Unit.Nodes(DimNode).Flags) \ 8)
  End If
End Function

'Tells whether a node of a procedure is a dynamic array of its own (Dim A() As ...).
Private Function IsDynamicArray(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If ((Unit.Nodes(Node).Flags = TYPE_NONE) Or (Unit.Nodes(Node).Link = PLACE_ADDRESS) Or (Unit.Nodes(Node).Link = PARAMETER_BYREF)) Then Exit Function
  If (Unit.Nodes(Node).Link = VARIABLE_STATIC) Then Exit Function
  If IsParameter(Unit, Node) Then Exit Function
  IsDynamicArray = (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS)
End Function

'Unlocks the arrays a procedure's Withs on their elements locked (WithLock), when it ends: a With left by Exit
'or a jump has not reached its End With.
Private Sub EmitWithUnlocks(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long)
  Dim Node As Long

  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_WITH) Then
      If (WithLock(Unit, Node) <> 0) Then AddLine State, "  call void @ube.array.unlock(ptr %lkw" & CStr(Node) & ")"
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
End Sub

'Returns the dynamic array a With (WithNode) locks while it is on one of its elements, or on members of one
'(VB6, measured 2026-12-09: ReDim and Erase of it are error 10 inside); else 0.
Private Function WithLock(Unit As SourceUnit, ByVal WithNode As Long) As Long
  If (Unit.Nodes(Unit.Nodes(WithNode).FirstChild).Link <> PLACE_ADDRESS) Then Exit Function
  WithLock = LockedArray(Unit, Unit.Nodes(WithNode).Extra)
End Function

'Returns the element of a dynamic array that an element or member reference (Node) is in: a NODE_INDEX of a
'dynamic array, itself or under members (A(1).L, R.V(1).L), the nearest one; else 0. Its array is the one
'locked (its place: ArrayPlace).
Private Function LockedArray(Unit As SourceUnit, ByVal Node As Long) As Long
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_INDEX) Then
      If (Unit.Nodes(ArrayOf(Unit, Node)).Bounds = DYNAMIC_BOUNDS) Then
        LockedArray = Node
        Exit Function
      End If
      Node = Unit.Nodes(Node).Extra
    ElseIf (Unit.Nodes(Node).Kind = NODE_MEMBER) Then
      Node = Unit.Nodes(Node).FirstChild
    Else
      Exit Function
    End If
  Loop
End Function

'Gives back the blocks of a procedure's dynamic arrays, when it ends (@ube.array.erase; what their elements
'hold went back before). A Function's array goes to its caller, unless it is left by Err.Raise (Leaving).
Private Sub EmitFreeDynamicArrays(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Leaving As Boolean)
  Dim Node As Long

  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsDynamicArray(Unit, Node) Then
      If (Leaving Or Not IsArrayValue(Unit, Node)) Then AddLine State, "  call i32 @ube.array.erase(ptr " & VariableName(Unit, Node) & ", ptr null)"
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
End Sub

'Tells whether a node of a procedure is its Function's array, which goes to the caller as the procedure ends
'(not Leaving by Err.Raise): what its elements hold is not given back then.
Private Function IsKeptArray(Unit As SourceUnit, ByVal Node As Long, ByVal Leaving As Boolean) As Boolean
  If Leaving Then Exit Function
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  IsKeptArray = IsArrayValue(Unit, Node)
End Function

'Returns the IR name of the constant that holds a procedure's frame size in bytes.
Private Function FrameName(Unit As SourceUnit, ByVal Procedure As Long) As String
  FrameName = "@" & ModulePrefix(Unit, Procedure) & ".p" & CStr(NumberInModule(Unit, Procedure)) & ".frame"
End Function

'Adds the bytes of one alloca to the frame of the procedure being written, rounded up to 16. Past 1 GB it
'stops counting: such a frame never fits the stack anyway.
Private Sub AddFrame(State As EmitState, ByVal Bytes As Long)
  If (State.FrameBytes > 1073741824) Then Exit Sub
  If (Bytes > 1073741824) Then
    State.FrameBytes = 1073741840
    Exit Sub
  End If
  State.FrameBytes = (State.FrameBytes + (((Bytes + 15) \ 16) * 16))
End Sub

'Writes a procedure in a DLL (Declare) as a procedure of the program that calls it, so its callers need
'nothing else. The DLL is loaded and the procedure found at the first call, as in VB6, and its address is
'kept (@<name>.address). When either is missing, the call fails like Err.Raise 53 or 453, so the caller's
'statement is abandoned; the next call tries again. Every whole number goes to the DLL widened to 64 bits
'(Byte without a sign, True as -1, as VB6 does) but a Long128 (on Windows the address of a copy, as Windows passes
'any value wider than 8 bytes; on Linux in two registers, and it may be the result there), a ByRef parameter as its
'address. Afterwards the system's
'last error is kept for Err.LastDllError (not after a Declare of the library), and the value is cut to the
'Function's type.
'A Variant the DLL gives (0.0.274) it writes to 24 bytes it is given first, the 64-bit way for a 24-byte result
'(Windows' and Linux's): EmitDeclareVariantResult makes them the caller's Variant. A ParamArray's arguments (0.0.275)
'follow the others, each as its value (EmitDeclareParamArray).
Private Sub EmitLibraryProcedure(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long)
  Dim Library As Long
  Dim Name As String
  Dim Returns As String
  Dim Failed As String
  Dim Node As Long
  Dim Parameters As String
  Dim Arguments As String
  Dim Value As String
  Dim Count As Long
  Dim Elements As String
  Dim Entry As String
  Dim Ordinal As Long
  Dim TypeCode As Long
  Dim VariantResult As Boolean
  Dim Extra As Long
  Dim Registers As Long

  Library = Unit.Nodes(Procedure).LastChild
  Name = ProcedureName(Unit, Procedure, False)
  Returns = ReturnType(Unit, Procedure)
  If (Returns = "void") Then
    Failed = "  ret void"
  ElseIf ((Returns = "double") Or (Returns = "float")) Then
    Failed = "  ret " & Returns & " 0.0"
  Else
    Failed = "  ret " & Returns & " 0"
  End If
  AddLine State, Name & ".address = internal global ptr null"
  Elements = StringElements(Unit, Unit.Nodes(Library).Token, True, "i16", Count)
  AddLine State, Name & ".library = private constant [" & CStr(Count) & " x i16] " & Elements
  If (Unit.Nodes(Library).Extra <> 0) Then Ordinal = OrdinalOf(Unit, Unit.Nodes(Library).Extra)
  If (Ordinal <> 0) Then
    Entry = "inttoptr (i64 " & CStr(Ordinal) & " to ptr)"
  Else
    Entry = Name & ".entry"
    If (Unit.Nodes(Library).Extra <> 0) Then
      Elements = StringElements(Unit, Unit.Nodes(Library).Extra, True, "i8", Count)
    Else
      Elements = StringElements(Unit, Unit.Nodes(Procedure).Extra, False, "i8", Count)
    End If
    AddLine State, Entry & " = private constant [" & CStr(Count) & " x i8] " & Elements
  End If

  'Linux: the integer registers the arguments take so far (of six), the Variant result's place first.
  If (Unit.Nodes(Procedure).Kind = NODE_FUNCTION) Then VariantResult = IsRecordValue(Unit, Unit.Nodes(Procedure).Link)
  If VariantResult Then Registers = 1
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      Parameters = Parameters & ", " & ParameterType(Unit, Node) & " %a" & CStr(Node)
      TypeCode = Unit.Nodes(Node).Flags
      If (Unit.Nodes(Node).Length = PASSED_AS_ARGUMENTS) Then
        'A ParamArray: its arguments follow the others (EmitDeclareParamArray).
        Extra = Node
      ElseIf (Unit.Nodes(Node).Link = PARAMETER_BYREF) Then
        Arguments = Arguments & ", ptr %a" & CStr(Node)
        Registers = (Registers + 1)
      ElseIf IsFloatType(TypeCode) Then
        'A Single or Double goes as itself: Windows x64 passes it in a floating-point register.
        Arguments = Arguments & ", " & IRType(TypeCode) & " %a" & CStr(Node)
      ElseIf ((TypeCode = TYPE_LONG128) And (EmitTarget = TARGET_LINUX)) Then
        'On Linux a Long128 goes as System V passes __int128: in two integer registers, or whole on the stack when
        'fewer than two are left, and then a later whole number still takes the one left, as GCC does and the System V
        'psABI says (Mint's clang 18.1.3 does not: it leaves that register empty and puts the next one on the stack, seen
        'in 2026-12-21's review; raw LLVM i128 did the same, measured 2026-12-21 with snprintf).
        If (Registers <= 4) Then
          Arguments = Arguments & ", i128 %a" & CStr(Node)
          Registers = (Registers + 2)
        Else
          Arguments = Arguments & ", ptr byval(i128) align 16 %w" & CStr(Node)
        End If
      ElseIf (TypeCode = TYPE_LONG128) Then
        'A Long128 goes as Windows x64 passes any value wider than 8 bytes: as the address of a copy (made
        'below; LLVM itself would pass an i128 in two registers).
        Arguments = Arguments & ", ptr %w" & CStr(Node)
      ElseIf (TypeBits(TypeCode) = 64) Then
        Arguments = Arguments & ", i64 %a" & CStr(Node)
        Registers = (Registers + 1)
      Else
        Arguments = Arguments & ", i64 %w" & CStr(Node)
        Registers = (Registers + 1)
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If VariantResult Then
    'The caller's place for the Variant comes first, as for the program's own Functions; the DLL gets 24 bytes
    'of its own first.
    Parameters = ", ptr " & VariableName(Unit, Unit.Nodes(Procedure).Link) & Parameters
    Arguments = ", ptr %given" & Arguments
  End If
  AddLine State, "define internal " & Returns & " " & Name & "(ptr %ctx" & Parameters & ") {"
  AddLine State, "entry:"
  If VariantResult Then
    AddLine State, "  %given = alloca [24 x i8], align 8"
    AddLine State, "  call void @llvm.memset.p0.i64(ptr %given, i8 0, i64 24, i1 false)"
  End If
  If (Extra <> 0) Then
    'The places of the ParamArray's values: in their order (Windows), or by kind and then in order (Linux).
    AddLine State, "  %xslots = alloca [" & CStr(DECLARE_EXTRA_MOST) & " x i64], align 16"
    AddLine State, "  %xints = alloca [6 x i64], align 16"
    AddLine State, "  %xfloats = alloca [8 x i64], align 16"
    'An empty text of each String's own (T45 item 8, 0.0.287; EmitDeclareParamArray).
    AddLine State, "  %xempties = alloca [" & CStr(DECLARE_EXTRA_MOST) & " x [2 x i64]], align 16"
  End If
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then
      TypeCode = Unit.Nodes(Node).Flags
      If ((Unit.Nodes(Node).Link <> PARAMETER_BYREF) And (TypeCode = TYPE_LONG128)) Then
        'The copy a Long128 goes as (Windows, and Linux when no two registers are left; LLVM drops it when unused).
        AddLine State, "  %w" & CStr(Node) & " = alloca i128, align 16"
        AddLine State, "  store i128 %a" & CStr(Node) & ", ptr %w" & CStr(Node)
      ElseIf ((Unit.Nodes(Node).Link <> PARAMETER_BYREF) And (TypeBits(TypeCode) <> 64) And Not IsFloatType(TypeCode)) Then
        If TypeIsSigned(TypeCode) Then Value = "sext" Else Value = "zext"
        AddLine State, "  %w" & CStr(Node) & " = " & Value & " " & IRType(TypeCode) & " %a" & CStr(Node) & " to i64"
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  AddLine State, "  %known = load atomic ptr, ptr " & Name & ".address monotonic, align 8"
  AddLine State, "  %isknown = icmp ne ptr %known, null"
  AddLine State, "  br i1 %isknown, label %call, label %load"
  AddLine State, "load:"
  AddLine State, "  %module = call ptr @ube.library.load(ptr " & Name & ".library)"
  AddLine State, "  %loaded = icmp ne ptr %module, null"
  AddLine State, "  br i1 %loaded, label %find, label %nolibrary"
  AddLine State, "find:"
  AddLine State, "  %found = call ptr @ube.library.find(ptr %module, ptr " & Entry & ")"
  AddLine State, "  %isfound = icmp ne ptr %found, null"
  AddLine State, "  br i1 %isfound, label %keep, label %noentry"
  AddLine State, "keep:"
  AddLine State, "  store atomic ptr %found, ptr " & Name & ".address monotonic, align 8"
  AddLine State, "  br label %call"
  AddLine State, "nolibrary:"
  EmitCallFailure State, ERROR_FILE_NOT_FOUND
  AddLine State, Failed
  AddLine State, "noentry:"
  EmitCallFailure State, ERROR_NO_ENTRY
  AddLine State, Failed
  AddLine State, "call:"
  AddLine State, "  %address = phi ptr [ %known, %entry ], [ %found, %keep ]"
  If (Extra <> 0) Then
    EmitDeclareParamArray State, Extra, Returns, Arguments, Failed
  ElseIf (Returns = "void") Then
    AddLine State, "  call void %address(" & Mid$(Arguments, 3) & ")"
  ElseIf ((Returns = "double") Or (Returns = "float")) Then
    'A Single or Double comes back in a floating-point register, as itself.
    AddLine State, "  %value = call " & Returns & " %address(" & Mid$(Arguments, 3) & ")"
  ElseIf (Returns = "i128") Then
    'A Long128 (Linux only, modCheck) comes back in rax and rdx, as System V gives an __int128.
    AddLine State, "  %value = call i128 %address(" & Mid$(Arguments, 3) & ")"
  Else
    AddLine State, "  %value = call i64 %address(" & Mid$(Arguments, 3) & ")"
  End If
  If ((Unit.FirstLibrary = 0) Or (Unit.Index < Unit.FirstLibrary)) Then
    'The library's own DLL calls (such as a String's memory) leave Err.LastDllError as the program's left it.
    AddLine State, "  %lasterror = call i32 @ube.library.lasterror()"
    AddLine State, "  %lasterrorp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_DLL_ERROR)
    AddLine State, "  store i32 %lasterror, ptr %lasterrorp"
  End If
  If VariantResult Then
    EmitDeclareVariantResult State, VariableName(Unit, Unit.Nodes(Procedure).Link)
  ElseIf (Returns = "void") Then
    AddLine State, "  ret void"
  ElseIf (Unit.Nodes(Unit.Nodes(Procedure).Link).Flags = TYPE_BOOLEAN) Then
    'VB6 reads the low 16 bits; any value but 0 is True (-1) in UBE.
    AddLine State, "  %short = trunc i64 %value to i16"
    AddLine State, "  %true = icmp ne i16 %short, 0"
    AddLine State, "  %result = select i1 %true, i16 -1, i16 0"
    AddLine State, "  ret i16 %result"
  ElseIf ((Returns = "i64") Or (Returns = "i128") Or (Returns = "double") Or (Returns = "float")) Then
    AddLine State, "  ret " & Returns & " %value"
  Else
    AddLine State, "  %result = trunc i64 %value to " & Returns
    AddLine State, "  ret " & Returns & " %result"
  End If
  AddLine State, "}"
  'Its own frame is small (with a ParamArray, its places and the call's arguments); what the DLL uses is its own
  'concern (the spare kept below the stack limit).
  If (Extra <> 0) Then Count = (64 + (16 * (DECLARE_EXTRA_MOST + 32)) + (16 * DECLARE_EXTRA_MOST)) Else Count = 64
  AddLine State, FrameName(Unit, Procedure) & " = internal constant i64 " & CStr(Count)
  AddDepth State, FrameName(Unit, Procedure), Count, 0
End Sub

'Writes the call of a Declare with a ParamArray (Extra: its Dim; the owner's choice, 2026-12-19): each argument
'given to it goes to the DLL as its value after the other arguments (Arguments, their IR), the way C functions with
'a variable number of arguments take them (wsprintfW, printf): a whole number or a Boolean as 64 bits, a Single,
'Double or Date as a Double (a Currency or a Decimal too: the caller made it one, EmitCall, 0.0.277), a String as
'the address of its text (as for a ByVal String), an object as its address, Empty as 0, a Long128 as the address of
'its 16 bytes (as Windows passes a value wider than 8 bytes). Null is error 94, an array or another kind (a
'Currency or a Decimal the caller did not make a Double) error 13, more than DECLARE_EXTRA_MOST arguments error
'450; the caller's statement fails then (Failed:
'the line that returns). The call is variadic, so it suits a function with a fixed list too: on Windows each value
'goes as a Double, which a variadic call puts in an integer register and a floating-point register both (Windows
'x64's rule for them), and each takes the next place; on Linux the whole numbers and addresses take the integer
'registers left, the Doubles the floating-point ones, and what does not fit goes on the stack in order (System V's
'rule). Places no argument fills get 0, which the DLL never reads (the caller clears the stack). The call passes
'8, 32 or DECLARE_EXTRA_MOST places beyond the registers, the fewest that hold them, so a short call copies little.
'Leaves the DLL's value in %value (not for "void") in the block it ends in.
Private Sub EmitDeclareParamArray(State As EmitState, ByVal Extra As Long, ByVal Returns As String, ByVal Arguments As String, ByVal Failed As String)
  Dim Linux As Boolean
  Dim Rest As String
  Dim Item As String
  Dim Cut As Long
  Dim CallType As String
  Dim Types As String
  Dim Integers As Long
  Dim Floats As Long
  Dim Sizes(1 To 3) As Long
  Dim Size As Long
  Dim Places As String
  Dim Values As String
  Dim Slot As Long
  Dim Need As String

  Linux = (EmitTarget = TARGET_LINUX)
  'The fixed part's types (its arguments are ", <type> <name>"), and the registers it takes on Linux.
  Rest = Mid$(Arguments, 3)
  Do While (Len(Rest) > 0)
    Cut = InStr(Rest, ", ")
    If (Cut = 0) Then
      Item = Rest
      Rest = ""
    Else
      Item = Left$(Rest, (Cut - 1))
      Rest = Mid$(Rest, (Cut + 2))
    End If
    If (InStr(Item, " byval(") > 0) Then
      'A Long128 on the stack (Linux, EmitLibraryProcedure): no register.
      Item = Left$(Item, (InStr(Item, " ") - 1))
    Else
      Item = Left$(Item, (InStr(Item, " ") - 1))
      If ((Item = "double") Or (Item = "float")) Then
        Floats = (Floats + 1)
      ElseIf (Item = "i128") Then
        Integers = (Integers + 2)
      Else
        Integers = (Integers + 1)
      End If
    End If
    Types = Types & ", " & Item
  Loop
  'A whole number comes back as an i64 (EmitLibraryProcedure cuts it), a Single or Double as itself.
  If ((Returns = "void") Or (Returns = "double") Or (Returns = "float") Or (Returns = "i128")) Then CallType = Returns Else CallType = "i64"
  If (Len(Types) > 0) Then Types = (Mid$(Types, 3) & ", ...") Else Types = "..."
  If (Integers > 6) Then Integers = 6
  If (Floats > 8) Then Floats = 8
  Integers = (6 - Integers)
  Floats = (8 - Floats)
  Sizes(1) = 8
  Sizes(2) = 32
  Sizes(3) = DECLARE_EXTRA_MOST

  AddLine State, "  %xblock = load ptr, ptr %a" & CStr(Extra)
  AddLine State, "  %xcount.p = getelementptr i8, ptr %xblock, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  %xcount = load i64, ptr %xcount.p"
  AddLine State, "  %xdata.p = getelementptr i8, ptr %xblock, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  %xdata = load ptr, ptr %xdata.p"
  AddLine State, "  %xmany = icmp ugt i64 %xcount, " & CStr(DECLARE_EXTRA_MOST)
  AddLine State, "  br i1 %xmany, label %xtoomany, label %xstart"
  AddLine State, "xtoomany:"
  EmitCallFailure State, ERROR_ARGUMENT_COUNT
  AddLine State, Failed
  AddLine State, "xstart:"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %xslots, i8 0, i64 " & CStr(8 * DECLARE_EXTRA_MOST) & ", i1 false)"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %xints, i8 0, i64 48, i1 false)"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr %xfloats, i8 0, i64 64, i1 false)"
  AddLine State, "  br label %xloop"
  'One argument after another: %xi counts them, %xg, %xf and %xs the integer registers, the floating-point ones and
  'the places on the stack filled (Linux; on Windows each goes to the next place, %xs).
  AddLine State, "xloop:"
  AddLine State, "  %xi = phi i64 [ 0, %xstart ], [ %xi.next, %xput ]"
  AddLine State, "  %xg = phi i64 [ 0, %xstart ], [ %xg.next, %xput ]"
  AddLine State, "  %xf = phi i64 [ 0, %xstart ], [ %xf.next, %xput ]"
  AddLine State, "  %xs = phi i64 [ 0, %xstart ], [ %xs.next, %xput ]"
  AddLine State, "  %xmore = icmp ult i64 %xi, %xcount"
  AddLine State, "  br i1 %xmore, label %xitem, label %xdone"
  AddLine State, "xitem:"
  AddLine State, "  %xe.o = mul i64 %xi, 24"
  AddLine State, "  %xe = getelementptr i8, ptr %xdata, i64 %xe.o"
  AddLine State, "  %xkind = load i16, ptr %xe"
  AddLine State, "  %xnumber.p = getelementptr i8, ptr %xe, i64 8"
  AddLine State, "  %xnumber = load i64, ptr %xnumber.p"
  AddLine State, "  %xtext.p = getelementptr i8, ptr %xe, i64 16"
  AddLine State, "  %xtext = load i64, ptr %xtext.p"
  AddLine State, "  %xnumber.at = ptrtoint ptr %xnumber.p to i64"
  AddLine State, "  switch i16 %xkind, label %xbad [ i16 0, label %xwhole i16 1, label %xnull i16 2, label %xwhole i16 3, label %xwhole " & _
    "i16 9, label %xwhole i16 11, label %xwhole i16 17, label %xwhole i16 20, label %xwhole " & _
    "i16 4, label %xfloat i16 5, label %xfloat i16 7, label %xfloat i16 8, label %xstring i16 128, label %xwide ]"
  AddLine State, "xnull:"
  EmitCallFailure State, ERROR_NULL
  AddLine State, Failed
  AddLine State, "xbad:"
  EmitCallFailure State, ERROR_TYPE_MISMATCH
  AddLine State, Failed
  AddLine State, "xwhole:"
  AddLine State, "  br label %xput"
  AddLine State, "xfloat:"
  AddLine State, "  br label %xput"
  AddLine State, "xstring:"
  'The shared empty text goes as an empty text of its own (a zeroed place of %xempties), so what the DLL writes into
  'it reaches no other String (T45 item 8, 0.0.287).
  AddLine State, "  %xown.o = mul i64 %xi, 16"
  AddLine State, "  %xown = getelementptr i8, ptr %xempties, i64 %xown.o"
  AddLine State, "  store i64 0, ptr %xown"
  AddLine State, "  %xown.t = getelementptr i8, ptr %xown, i64 8"
  AddLine State, "  store i64 0, ptr %xown.t"
  AddLine State, "  %xown.v = ptrtoint ptr %xown.t to i64"
  AddLine State, "  %xshared.p = getelementptr i8, ptr @ube.emptytext, i64 8"
  AddLine State, "  %xshared = ptrtoint ptr %xshared.p to i64"
  AddLine State, "  %xisshared = icmp eq i64 %xtext, %xshared"
  AddLine State, "  %xtext.own = select i1 %xisshared, i64 %xown.v, i64 %xtext"
  AddLine State, "  br label %xput"
  AddLine State, "xwide:"
  AddLine State, "  br label %xput"
  'Empty's Number is 0, as is a Nothing's.
  AddLine State, "xput:"
  AddLine State, "  %xvalue = phi i64 [ %xnumber, %xwhole ], [ %xnumber, %xfloat ], [ %xtext.own, %xstring ], [ %xnumber.at, %xwide ]"
  AddLine State, "  %xisfloat = phi i1 [ false, %xwhole ], [ true, %xfloat ], [ false, %xstring ], [ false, %xwide ]"
  AddLine State, "  %xi.next = add i64 %xi, 1"
  If Linux Then
    AddLine State, "  %xfroom = icmp ult i64 %xf, " & CStr(Floats)
    AddLine State, "  %xgroom = icmp ult i64 %xg, " & CStr(Integers)
    AddLine State, "  %xtofloat = and i1 %xisfloat, %xfroom"
    AddLine State, "  %xisint = xor i1 %xisfloat, true"
    AddLine State, "  %xtoint = and i1 %xisint, %xgroom"
    AddLine State, "  %xinreg = or i1 %xtofloat, %xtoint"
    AddLine State, "  %xtostack = xor i1 %xinreg, true"
    AddLine State, "  %xat.f = getelementptr i64, ptr %xfloats, i64 %xf"
    AddLine State, "  %xat.g = getelementptr i64, ptr %xints, i64 %xg"
    AddLine State, "  %xat.s = getelementptr i64, ptr %xslots, i64 %xs"
    AddLine State, "  %xat.gs = select i1 %xtoint, ptr %xat.g, ptr %xat.s"
    AddLine State, "  %xat = select i1 %xtofloat, ptr %xat.f, ptr %xat.gs"
    AddLine State, "  store i64 %xvalue, ptr %xat"
    AddLine State, "  %xf.add = zext i1 %xtofloat to i64"
    AddLine State, "  %xg.add = zext i1 %xtoint to i64"
    AddLine State, "  %xs.add = zext i1 %xtostack to i64"
    AddLine State, "  %xf.next = add i64 %xf, %xf.add"
    AddLine State, "  %xg.next = add i64 %xg, %xg.add"
    AddLine State, "  %xs.next = add i64 %xs, %xs.add"
  Else
    AddLine State, "  %xat = getelementptr i64, ptr %xslots, i64 %xs"
    AddLine State, "  store i64 %xvalue, ptr %xat"
    AddLine State, "  %xf.next = add i64 %xf, 0"
    AddLine State, "  %xg.next = add i64 %xg, 0"
    AddLine State, "  %xs.next = add i64 %xs, 1"
  End If
  AddLine State, "  br label %xloop"

  'The call, with the fewest places that hold what goes on the stack (Linux) or every argument (Windows).
  AddLine State, "xdone:"
  AddLine State, "  br label %xsize1"
  For Size = 1 To 3
    AddLine State, "xsize" & CStr(Size) & ":"
    If (Size < 3) Then
      AddLine State, "  %xfits" & CStr(Size) & " = icmp ule i64 %xs, " & CStr(Sizes(Size))
      AddLine State, "  br i1 %xfits" & CStr(Size) & ", label %xcall" & CStr(Size) & ", label %xsize" & CStr(Size + 1)
    Else
      AddLine State, "  br label %xcall3"
    End If
  Next Size
  For Size = 1 To 3
    AddLine State, "xcall" & CStr(Size) & ":"
    Values = ""
    If Linux Then
      For Slot = 0 To (Integers - 1)
        Places = "%xr" & CStr(Size) & "g" & CStr(Slot)
        AddLine State, "  " & Places & ".p = getelementptr i64, ptr %xints, i64 " & CStr(Slot)
        AddLine State, "  " & Places & " = load i64, ptr " & Places & ".p"
        Values = Values & ", i64 " & Places
      Next Slot
      For Slot = 0 To (Floats - 1)
        Places = "%xr" & CStr(Size) & "f" & CStr(Slot)
        AddLine State, "  " & Places & ".p = getelementptr i64, ptr %xfloats, i64 " & CStr(Slot)
        AddLine State, "  " & Places & " = load double, ptr " & Places & ".p"
        Values = Values & ", double " & Places
      Next Slot
      Need = "i64"
    Else
      Need = "double"
    End If
    For Slot = 0 To (Sizes(Size) - 1)
      Places = "%xr" & CStr(Size) & "s" & CStr(Slot)
      AddLine State, "  " & Places & ".p = getelementptr i64, ptr %xslots, i64 " & CStr(Slot)
      AddLine State, "  " & Places & " = load " & Need & ", ptr " & Places & ".p"
      Values = Values & ", " & Need & " " & Places
    Next Slot
    If (Len(Arguments) > 0) Then Values = (Mid$(Arguments, 3) & Values) Else Values = Mid$(Values, 3)
    If (Returns = "void") Then
      AddLine State, "  call void (" & Types & ") %address(" & Values & ")"
    Else
      AddLine State, "  %xvalue" & CStr(Size) & " = call " & CallType & " (" & Types & ") %address(" & Values & ")"
    End If
    AddLine State, "  br label %xcalled"
  Next Size
  AddLine State, "xcalled:"
  If (Returns <> "void") Then
    AddLine State, "  %value = phi " & CallType & " [ %xvalue1, %xcall1 ], [ %xvalue2, %xcall2 ], [ %xvalue3, %xcall3 ]"
  End If
End Sub

'Writes the end of a Declare that gives a Variant (0.0.274; the owner's choice, 2026-12-19): the 24 bytes the DLL
'filled (%given, zeroed before the call; laid out as Windows' VARIANT, whose kind and number sit where UBE's do)
'become the caller's Variant (Place, Empty before the call). A number comes as its value: OLE writes an Integer's 2
'bytes, a Long's 4, a Single's 4 (UBE holds a Single as a Double), a Boolean's 2 (any but 0 is True), a Byte's 1; a
'Double, Currency, Date and LongLong whole; a Decimal as it is (UBE's layout is DECIMAL's). OLE's kinds VB has none
'for become the smallest that holds them: I1 an Integer, UI2 and INT a Long, UI4 and UINT a LongLong, UI8 a LongLong
'or, beyond one, a Decimal. A String (an OLE BSTR, Windows; 0.0.277) goes on as kind 8 with the BSTR's address as its
'Number and no Text, for the caller's VariantFromDeclare, which copies its text into a String of the program's own
'and frees it (EmitCall). Every call of the wrapper must be followed by that call (EmitCall is the only caller), or
'the program gets "" and the BSTR is lost. Any other kind that holds an address (an object, an array, a ByRef, an
'error value), a String on Linux (which has no OLE) or an unknown kind is error 13 and the caller's Variant stays
'Empty: UBE cannot take what the address points to as its own (what the DLL made there is the program's concern, as
'with As Any).
Private Sub EmitDeclareVariantResult(State As EmitState, ByVal Place As String)
  Dim Text As String

  'Windows: a BSTR is passed on as it is (vwhole keeps the kind and the address).
  If (EmitTarget <> TARGET_LINUX) Then Text = " i16 8, label %vwhole"
  AddLine State, "  %vk = load i16, ptr %given"
  AddLine State, "  %vk.w = zext i16 %vk to i64"
  AddLine State, "  %vn.p = getelementptr i8, ptr %given, i64 8"
  AddLine State, "  %vn = load i64, ptr %vn.p"
  AddLine State, "  switch i16 %vk, label %vbad [ i16 0, label %vplain i16 1, label %vplain i16 5, label %vwhole i16 6, label %vwhole i16 7, label %vwhole i16 20, label %vwhole " & _
    "i16 2, label %vi2 i16 3, label %vi4 i16 4, label %vr4 i16 11, label %vbool i16 17, label %vui1 i16 14, label %vdec i16 16, label %vi1 i16 18, label %vui2 " & _
    "i16 19, label %vui4 i16 21, label %vui8 i16 22, label %vi4 i16 23, label %vui4" & Text & " ]"
  AddLine State, "vplain:"
  AddLine State, "  br label %vdone"
  AddLine State, "vwhole:"
  AddLine State, "  br label %vdone"
  AddLine State, "vi2:"
  AddLine State, "  %vi2.t = trunc i64 %vn to i16"
  AddLine State, "  %vi2.n = sext i16 %vi2.t to i64"
  AddLine State, "  br label %vdone"
  AddLine State, "vi4:"
  AddLine State, "  %vi4.t = trunc i64 %vn to i32"
  AddLine State, "  %vi4.n = sext i32 %vi4.t to i64"
  AddLine State, "  br label %vdone"
  AddLine State, "vr4:"
  AddLine State, "  %vr4.t = trunc i64 %vn to i32"
  AddLine State, "  %vr4.f = bitcast i32 %vr4.t to float"
  AddLine State, "  %vr4.d = fpext float %vr4.f to double"
  AddLine State, "  %vr4.n = bitcast double %vr4.d to i64"
  AddLine State, "  br label %vdone"
  AddLine State, "vbool:"
  AddLine State, "  %vbool.t = trunc i64 %vn to i16"
  AddLine State, "  %vbool.true = icmp ne i16 %vbool.t, 0"
  AddLine State, "  %vbool.n = select i1 %vbool.true, i64 -1, i64 0"
  AddLine State, "  br label %vdone"
  AddLine State, "vui1:"
  AddLine State, "  %vui1.n = and i64 %vn, 255"
  AddLine State, "  br label %vdone"
  AddLine State, "vdec:"
  AddLine State, "  %vdec.head = load i64, ptr %given"
  AddLine State, "  br label %vdone"
  AddLine State, "vi1:"
  AddLine State, "  %vi1.t = trunc i64 %vn to i8"
  AddLine State, "  %vi1.n = sext i8 %vi1.t to i64"
  AddLine State, "  br label %vdone"
  AddLine State, "vui2:"
  AddLine State, "  %vui2.n = and i64 %vn, 65535"
  AddLine State, "  br label %vdone"
  AddLine State, "vui4:"
  AddLine State, "  %vui4.n = and i64 %vn, 4294967295"
  AddLine State, "  br label %vdone"
  AddLine State, "vui8:"
  AddLine State, "  %vui8.large = icmp slt i64 %vn, 0"
  AddLine State, "  %vui8.k = select i1 %vui8.large, i64 14, i64 20"
  AddLine State, "  br label %vdone"
  AddLine State, "vbad:"
  EmitCallFailure State, ERROR_TYPE_MISMATCH
  AddLine State, "  ret void"
  AddLine State, "vdone:"
  'The first 8 bytes: the kind (a Decimal's with its scale, sign and high 32 bits); then the number.
  AddLine State, "  %vhead = phi i64 [ %vk.w, %vplain ], [ %vk.w, %vwhole ], [ 2, %vi2 ], [ 3, %vi4 ], [ 4, %vr4 ], [ 11, %vbool ], [ 17, %vui1 ], [ %vdec.head, %vdec ], " & _
    "[ 2, %vi1 ], [ 3, %vui2 ], [ 20, %vui4 ], [ %vui8.k, %vui8 ]"
  AddLine State, "  %vnumber = phi i64 [ 0, %vplain ], [ %vn, %vwhole ], [ %vi2.n, %vi2 ], [ %vi4.n, %vi4 ], [ %vr4.n, %vr4 ], [ %vbool.n, %vbool ], [ %vui1.n, %vui1 ], [ %vn, %vdec ], " & _
    "[ %vi1.n, %vi1 ], [ %vui2.n, %vui2 ], [ %vui4.n, %vui4 ], [ %vn, %vui8 ]"
  AddLine State, "  store i64 %vhead, ptr " & Place
  AddLine State, "  %vplace.n = getelementptr i8, ptr " & Place & ", i64 8"
  AddLine State, "  store i64 %vnumber, ptr %vplace.n"
  AddLine State, "  %vplace.t = getelementptr i8, ptr " & Place & ", i64 16"
  AddLine State, "  store i64 0, ptr %vplace.t"
  AddLine State, "  ret void"
End Sub

'Writes the failure of a call before it starts (a DLL procedure's first call, a large array without memory):
'like Err.Raise, the error is set and the raising flag makes the caller's statement fail.
Private Sub EmitCallFailure(State As EmitState, ByVal Number As Long)
  Dim Flag As String

  EmitSetError State, Number
  Flag = NewTemp(State)
  AddLine State, "  " & Flag & " = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  store i8 1, ptr " & Flag
  State.SetsRaising = True
End Sub

'Returns the characters of a token as the elements of an IR array that ends in a 0, and their count in Count
'(the 0 included). Quoted: a string token, written without its quotes and with "" as one quote. ElementType
'"i16" writes UTF-16 (a character above FFFF as two); "i8" writes each character as one byte (the parser
'allows only ASCII there).
Private Function StringElements(Unit As SourceUnit, ByVal Token As Long, ByVal Quoted As Boolean, ByVal ElementType As String, ByRef Count As Long) As String
  Dim Index As Long
  Dim Last As Long
  Dim Code As Long
  Dim Text As String

  Count = 0
  Index = Unit.Tokens(Token).Start
  Last = ((Unit.Tokens(Token).Start + Unit.Tokens(Token).Length) - 1)
  If Quoted Then
    Index = (Index + 1)
    Last = (Last - 1)
  End If
  Do While (Index <= Last)
    Code = Unit.Text(Index)
    If (Quoted And (Code = 34&)) Then Index = (Index + 1)
    If ((ElementType = "i16") And (Code > 65535)) Then
      Text = Text & "i16 " & CStr(55296 + ((Code - 65536) \ 1024)) & ", i16 " & CStr(56320 + ((Code - 65536) Mod 1024)) & ", "
      Count = (Count + 2)
    Else
      Text = Text & ElementType & " " & CStr(Code) & ", "
      Count = (Count + 1)
    End If
    Index = (Index + 1)
  Loop
  Count = (Count + 1)
  StringElements = "[" & Text & ElementType & " 0]"
End Function

'Returns the number an Alias "#<number>" names a procedure of a DLL by (1 to 65535), or 0 when the Alias is a
'name.
Private Function OrdinalOf(Unit As SourceUnit, ByVal Token As Long) As Long
  Dim Index As Long
  Dim Last As Long
  Dim Code As Long
  Dim Value As Long

  Index = (Unit.Tokens(Token).Start + 1)
  Last = ((Unit.Tokens(Token).Start + Unit.Tokens(Token).Length) - 2)
  If (Index > Last) Then Exit Function
  If (Unit.Text(Index) <> 35&) Then Exit Function
  If ((Last - Index) > 5) Then Exit Function
  For Index = (Index + 1) To Last
    Code = Unit.Text(Index)
    If ((Code < 48) Or (Code > 57)) Then Exit Function
    Value = ((Value * 10) + (Code - 48))
  Next Index
  If ((Value >= 1) And (Value <= 65535)) Then OrdinalOf = Value
End Function

'Gets a procedure ready for error handling: HasHandler when it has an On Error GoTo <label>, and then the
'memory its call needs (eh.handler: the label's node number or 0; eh.busy: 1 while the handler runs;
'eh.last: the site of the last error; eh.site: the site of the error being handled). HasResumeNext when it has
'On Error Resume Next and Err.Raise, and then eh.rn: 1 while Resume Next is on (EmitOnError, EmitErrRaise).
Private Sub StartHandling(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long)
  Dim Node As Long
  Dim Index As Long
  Dim Name As String
  Dim ResumesNext As Boolean
  Dim Raises As Boolean

  State.HasHandler = False
  State.UsesLeave = False
  State.SiteCount = 0
  State.HandlerCount = 0
  ReDim State.SiteNext(1 To 16) As String
  ReDim State.SiteRetry(1 To 16) As String
  ReDim State.Handlers(1 To 4) As String
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Kind = NODE_ERR_RAISE) Then Raises = True
    If (Unit.Nodes(Node).Kind = NODE_ON_ERROR) Then
      If (Unit.Nodes(Node).Flags = ON_ERROR_RESUME_NEXT) Then ResumesNext = True
      If (Unit.Nodes(Node).Flags = ON_ERROR_GOTO) Then
        State.HasHandler = True
        Name = CStr(Unit.Nodes(Node).Link)
        For Index = 1 To State.HandlerCount
          If (State.Handlers(Index) = Name) Then Exit For
        Next Index
        If (Index > State.HandlerCount) Then
          If (State.HandlerCount = UBound(State.Handlers)) Then ReDim Preserve State.Handlers(1 To (State.HandlerCount * 2&)) As String
          State.HandlerCount = (State.HandlerCount + 1)
          State.Handlers(State.HandlerCount) = Name
        End If
      End If
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
  State.HasResumeNext = (ResumesNext And Raises)
  If State.HasResumeNext Then
    AddLine State, "  %eh.rn = alloca i8"
    AddLine State, "  store i8 0, ptr %eh.rn"
  End If
  If State.HasHandler Then
    AddLine State, "  %eh.handler = alloca i32"
    AddLine State, "  store i32 0, ptr %eh.handler"
    AddLine State, "  %eh.busy = alloca i8"
    AddLine State, "  store i8 0, ptr %eh.busy"
    AddLine State, "  %eh.last = alloca i32"
    AddLine State, "  store i32 0, ptr %eh.last"
    AddLine State, "  %eh.site = alloca i32"
    AddLine State, "  store i32 0, ptr %eh.site"
  End If
End Sub

'Writes the blocks of a procedure's error handling. eh.catch: an error with a handler set and not yet
'running goes to the handler (eh.dispatch), any other goes on where UBE goes on without one
'(eh.continue). eh.next and eh.retry are where Resume Next and Resume go.
Private Sub EmitHandling(State As EmitState)
  Dim Index As Long
  Dim Cases As String

  AddLine State, "eh.catch:"
  AddLine State, "  %eh.h = load i32, ptr %eh.handler"
  AddLine State, "  %eh.b = load i8, ptr %eh.busy"
  AddLine State, "  %eh.free = icmp eq i8 %eh.b, 0"
  AddLine State, "  %eh.on = icmp ne i32 %eh.h, 0"
  AddLine State, "  %eh.go = and i1 %eh.free, %eh.on"
  AddLine State, "  br i1 %eh.go, label %eh.dispatch, label %eh.continue"
  AddLine State, "eh.dispatch:"
  AddLine State, "  store i8 1, ptr %eh.busy"
  AddLine State, "  %eh.l = load i32, ptr %eh.last"
  AddLine State, "  store i32 %eh.l, ptr %eh.site"
  Cases = ""
  For Index = 1 To State.HandlerCount
    Cases = Cases & " i32 " & State.Handlers(Index) & ", label %L" & State.Handlers(Index)
  Next Index
  AddLine State, "  switch i32 %eh.h, label %eh.continue [" & Cases & " ]"
  AddLine State, "eh.continue:"
  AddLine State, "  %eh.c = load i32, ptr %eh.last"
  EmitSiteSwitch State, "%eh.c", True
  AddLine State, "eh.next:"
  AddLine State, "  %eh.n = load i32, ptr %eh.site"
  EmitSiteSwitch State, "%eh.n", True
  AddLine State, "eh.retry:"
  AddLine State, "  %eh.r = load i32, ptr %eh.site"
  EmitSiteSwitch State, "%eh.r", False
End Sub

'Writes a switch on a site number in Value to each site's SiteNext (ToNext) or SiteRetry block. A number
'that is no site cannot happen; it leaves the procedure.
Private Sub EmitSiteSwitch(State As EmitState, ByVal Value As String, ByVal ToNext As Boolean)
  Dim Index As Long
  Dim Cases() As String

  ReDim Cases(0 To State.SiteCount) As String
  Cases(0) = "  switch i32 " & Value & ", label %return ["
  For Index = 1 To State.SiteCount
    If ToNext Then
      Cases(Index) = "    i32 " & CStr(Index) & ", label %" & State.SiteNext(Index)
    Else
      Cases(Index) = "    i32 " & CStr(Index) & ", label %" & State.SiteRetry(Index)
    End If
  Next Index
  AddLine State, Join(Cases, vbLf)
  AddLine State, "  ]"
End Sub

'Adds a site where a run-time error can happen: Target is where UBE goes on after it without a handler.
'Returns its number.
Private Function AddSite(State As EmitState, ByVal Target As String) As Long
  If (State.SiteCount = UBound(State.SiteNext)) Then
    ReDim Preserve State.SiteNext(1 To (State.SiteCount * 2&)) As String
    ReDim Preserve State.SiteRetry(1 To (State.SiteCount * 2&)) As String
  End If
  State.SiteCount = (State.SiteCount + 1)
  State.SiteNext(State.SiteCount) = Target
  State.SiteRetry(State.SiteCount) = State.RetryLabel
  AddSite = State.SiteCount
End Function

'Writes the jump after a run-time error was stored: to Target, where UBE goes on without a handler; in a
'procedure with a handler through eh.catch, with the site's number Site (from AddSite) in eh.last. In the
'program's own modules LastError took the error already, where it was stored (EmitSetError, the raised exit,
'Err.Raise).
Private Sub EmitErrorJump(State As EmitState, ByVal Site As Long, ByVal Target As String)
  If State.HasHandler Then
    AddLine State, "  store i32 " & CStr(Site) & ", ptr %eh.last"
    AddLine State, "  br label %eh.catch"
  Else
    AddLine State, "  br label %" & Target
  End If
End Sub

'Writes On Error (Kind: an ON_ERROR_ value; Label: the handler's NODE_LABEL for ON_ERROR_GOTO). Every form
'clears Err (VB6, measured 2026-12-09). GoTo <label> sets the handler, GoTo 0 and Resume Next take it away,
'GoTo -1 ends the handling of an error so a new one reaches the handler again. Resume Next turns eh.rn on, GoTo
'<label> and GoTo 0 turn it off, GoTo -1 leaves it (VB6, measured 2026-12-20).
Private Sub EmitOnError(State As EmitState, ByVal Kind As Long, ByVal Label As Long)
  EmitClearError State
  If State.HasResumeNext Then
    Select Case Kind
      Case ON_ERROR_RESUME_NEXT
        AddLine State, "  store i8 1, ptr %eh.rn"
      Case ON_ERROR_GOTO, ON_ERROR_OFF
        AddLine State, "  store i8 0, ptr %eh.rn"
    End Select
  End If
  If Not State.HasHandler Then Exit Sub
  Select Case Kind
    Case ON_ERROR_GOTO
      AddLine State, "  store i32 " & CStr(Label) & ", ptr %eh.handler"
    Case ON_ERROR_OFF, ON_ERROR_RESUME_NEXT
      AddLine State, "  store i32 0, ptr %eh.handler"
    Case ON_ERROR_RESET
      AddLine State, "  store i8 0, ptr %eh.busy"
  End Select
End Sub

'Writes Err.Raise <number>[, <source>, <description>, <help file>, <help context>] as the statement whose block
'is Prefix. The number and the help context must fit a Long (else error 6, an ordinary error: nothing is
'raised); 0 and numbers over 65535 raise 5 (VB6, measured 2026-12-09). The arguments are worked out in their
'order before the number is tested (VB6, measured 2026-12-13: with a number that overflows, the description is
'worked out too), and stored with it; without a description, one of the program's own stays only when the
'number does (EmitKeepErrText). A source, help file or help context left out keeps what Err has (VB6, measured
'2026-12-18), except that a source the program never gave becomes the program's name; in the library's modules
'Err.Raise is a run-time error of VB6's own, so they become the program's name, "" and 0 (EmitRunTimeSource).
'The error goes to the handler when one is set and not running; else, while On Error Resume Next is on and no
'handler runs, on to the next statement (VB6; owner, 2026-12-20); otherwise the procedure is left at once
'(LANGUAGE.md), with the raising flag set so the caller's statement fails.
Private Sub EmitErrRaise(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As String
  Dim Name As String
  Dim Carry As String
  Dim Source As Long
  Dim HelpFile As Long
  Dim HelpContext As Long
  Dim Fits As String

  Source = Unit.Nodes(Statement).Record
  HelpFile = Unit.Nodes(Statement).Length
  HelpContext = Unit.Nodes(Statement).Size
  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra, Prefix
  Value = State.Values(Unit.Nodes(Statement).Extra)
  Carry = CarryOf(Unit, Unit.Nodes(Statement).Extra)
  If (Source <> 0) Then EmitExpression Unit, State, Unit.Nodes(Source).Member, Unit.Nodes(Source).FirstChild, Prefix
  If (Unit.Nodes(Statement).Offset <> 0) Then EmitExpression Unit, State, Unit.Nodes(Statement).Member, Unit.Nodes(Unit.Nodes(Statement).Offset).FirstChild, Prefix
  If (HelpFile <> 0) Then EmitExpression Unit, State, Unit.Nodes(HelpFile).Member, Unit.Nodes(HelpFile).FirstChild, Prefix
  If (HelpContext <> 0) Then EmitExpression Unit, State, Unit.Nodes(HelpContext).Member, Unit.Nodes(HelpContext).FirstChild, Prefix
  Name = NewTemp(State)
  Fits = EmitFitsTest(State, Name, Value, Carry, TYPE_LONG)
  If (HelpContext <> 0) Then
    AddLine State, "  " & Name & ".fitsboth = and i1 " & Fits & ", " & _
      EmitFitsTest(State, Name & ".ctx", State.Values(Unit.Nodes(HelpContext).FirstChild), CarryOf(Unit, Unit.Nodes(HelpContext).FirstChild), TYPE_LONG)
    Fits = Name & ".fitsboth"
  End If
  AddLine State, "  br i1 " & Fits & ", label %" & Prefix & ".raise, label %" & Prefix & ".overflow"
  AddLine State, Prefix & ".raise:"
  EmitCutTo State, Name & ".value", Value, Carry, 32
  AddLine State, "  " & Name & ".zero = icmp eq i32 " & Name & ".value, 0"
  AddLine State, "  " & Name & ".big = icmp sgt i32 " & Name & ".value, 65535"
  AddLine State, "  " & Name & ".bad = or i1 " & Name & ".zero, " & Name & ".big"
  AddLine State, "  " & Name & ".number = select i1 " & Name & ".bad, i32 5, i32 " & Name & ".value"
  If (Unit.Nodes(Statement).Offset <> 0) Then
    EmitErrTextStore Unit, State, Unit.Nodes(Statement).Offset, Unit.Nodes(Unit.Nodes(Statement).Offset).FirstChild, Prefix
  Else
    EmitKeepErrText State, Name & ".number"
  End If
  If Not State.RecordsErrors Then EmitRunTimeSource State, Name & "."
  AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
  If (Source <> 0) Then
    EmitErrStringStore Unit, State, Source, Unit.Nodes(Source).FirstChild, CONTEXT_ERR_SOURCE, Prefix
    AddLine State, "  store i8 " & CStr(ERR_SOURCE_OWN) & ", ptr " & Name & ".kindp"
  ElseIf State.RecordsErrors Then
    AddLine State, "  " & Name & ".kind = load i8, ptr " & Name & ".kindp"
    AddLine State, "  " & Name & ".own = icmp eq i8 " & Name & ".kind, " & CStr(ERR_SOURCE_OWN)
    AddLine State, "  " & Name & ".newkind = select i1 " & Name & ".own, i8 " & CStr(ERR_SOURCE_OWN) & ", i8 " & CStr(ERR_SOURCE_PROGRAM)
    AddLine State, "  store i8 " & Name & ".newkind, ptr " & Name & ".kindp"
  End If
  If (HelpFile <> 0) Then
    EmitErrStringStore Unit, State, HelpFile, Unit.Nodes(HelpFile).FirstChild, CONTEXT_ERR_HELP_FILE, Prefix
    AddLine State, "  " & Name & ".hasfilep = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
    AddLine State, "  store i8 1, ptr " & Name & ".hasfilep"
  End If
  If (HelpContext <> 0) Then
    EmitCutTo State, Name & ".context", State.Values(Unit.Nodes(HelpContext).FirstChild), CarryOf(Unit, Unit.Nodes(HelpContext).FirstChild), 32
    AddLine State, "  " & Name & ".contextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
    AddLine State, "  store i32 " & Name & ".context, ptr " & Name & ".contextp"
  End If
  AddLine State, "  store i32 " & Name & ".number, ptr %ctx"
  AddLine State, "  " & Name & ".flag = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  store i8 1, ptr " & Name & ".flag"
  'LastError takes it here, also when the procedure is left: a caller that is not the program's
  '(Class_Terminate's) never checks it.
  If State.RecordsErrors Then AddLine State, "  call void @ube.lasterror.record(ptr %ctx)"
  If State.HasHandler Then
    AddLine State, "  " & Name & ".h = load i32, ptr %eh.handler"
    AddLine State, "  " & Name & ".b = load i8, ptr %eh.busy"
    AddLine State, "  " & Name & ".free = icmp eq i8 " & Name & ".b, 0"
    AddLine State, "  " & Name & ".on = icmp ne i32 " & Name & ".h, 0"
    AddLine State, "  " & Name & ".go = and i1 " & Name & ".free, " & Name & ".on"
    AddLine State, "  br i1 " & Name & ".go, label %" & Prefix & ".catch, label %" & Prefix & ".uncaught"
    AddLine State, Prefix & ".catch:"
    EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
    AddLine State, Prefix & ".uncaught:"
  End If
  If State.HasResumeNext Then
    AddLine State, "  " & Name & ".rn = load i8, ptr %eh.rn"
    AddLine State, "  " & Name & ".goon = icmp ne i8 " & Name & ".rn, 0"
    If State.HasHandler Then
      AddLine State, "  " & Name & ".goonfree = and i1 " & Name & ".goon, " & Name & ".free"
      AddLine State, "  br i1 " & Name & ".goonfree, label %" & Prefix & ".end, label %" & Prefix & ".leave"
    Else
      AddLine State, "  br i1 " & Name & ".goon, label %" & Prefix & ".end, label %" & Prefix & ".leave"
    End If
  Else
    AddLine State, "  br label %" & Prefix & ".leave"
  End If
  AddLine State, Prefix & ".leave:"
  AddLine State, "  " & Name & ".raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  store i8 1, ptr " & Name & ".raisingp"
  AddLine State, "  br label %leave"
  State.UsesLeave = True
  State.SetsRaising = True
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes Resume (Kind: a RESUME_ value; Label: the NODE_LABEL of Resume <label>) as the statement whose block
'is Prefix. While the handler runs it clears Err, ends the handling and goes back to the error's site: to
'run it again (Resume), to go on after it (Resume Next), or to the label. Without an error being handled it
'is error 20 (VB6: Resume without error), which reaches the handler like any other.
Private Sub EmitResume(State As EmitState, ByVal Kind As Long, ByVal Label As Long, ByVal Prefix As String)
  Dim Site As Long

  If State.HasHandler Then
    AddLine State, "  %" & Prefix & ".busy = load i8, ptr %eh.busy"
    AddLine State, "  %" & Prefix & ".handling = icmp ne i8 %" & Prefix & ".busy, 0"
    AddLine State, "  br i1 %" & Prefix & ".handling, label %" & Prefix & ".resume, label %" & Prefix & ".noerror"
    AddLine State, Prefix & ".resume:"
    EmitClearError State
    AddLine State, "  store i8 0, ptr %eh.busy"
    Select Case Kind
      Case RESUME_NEXT
        AddLine State, "  br label %eh.next"
      Case RESUME_LABEL
        AddLine State, "  br label %L" & CStr(Label)
      Case Else
        AddLine State, "  br label %eh.retry"
    End Select
    AddLine State, Prefix & ".noerror:"
  End If
  Site = NewSite(State, Prefix & ".after")
  EmitSetError State, ERROR_RESUME_WITHOUT_ERROR
  EmitErrorJump State, Site, Prefix & ".after"
  AddLine State, Prefix & ".after:"
End Sub

'Returns a new site for Target in a procedure with a handler, else 0 (no site needed).
Private Function NewSite(State As EmitState, ByVal Target As String) As Long
  If State.HasHandler Then NewSite = AddSite(State, Target)
End Function

'Returns the IR type a parameter is passed as: its own type for ByVal, an address (ptr) for ByRef.
Private Function ParameterType(Unit As SourceUnit, ByVal Parameter As Long) As String
  If (Unit.Nodes(Parameter).Link = PARAMETER_BYREF) Then ParameterType = "ptr" Else ParameterType = IRType(Unit.Nodes(Parameter).Flags)
End Function

'Returns the IR name of a procedure the IR being written calls (ProcedureName), and notes the call (Refer).
Private Function CalledName(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal IsMain As Boolean) As String
  Refer Unit, State, Procedure
  CalledName = ProcedureName(Unit, Procedure, IsMain)
End Function

'Notes that the IR being written uses a procedure (Procedure: its node in Unit, or its copy under a
'NODE_FOREIGN), so that its module writes it too (EmitProgram): its module's number and its node there, once.
Private Sub Refer(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long)
  Dim Parent As Long
  Dim Target As Long
  Dim Node As Long
  Dim Index As Long

  If (Procedure = 0) Then Exit Sub
  Parent = Unit.Nodes(Procedure).Parent
  If ((Unit.Nodes(Parent).Kind = NODE_FOREIGN) Or (Unit.Nodes(Parent).Kind = NODE_CLASS)) Then Target = Unit.Nodes(Parent).Flags Else Target = Unit.Index
  Node = NumberInModule(Unit, Procedure)
  For Index = 1 To State.ReferCount
    If ((State.ReferNodes(Index) = Node) And (State.ReferUnits(Index) = Target)) Then Exit Sub
  Next Index
  If (State.ReferCount = UBound(State.ReferUnits)) Then
    ReDim Preserve State.ReferUnits(1 To (State.ReferCount * 2)) As Long
    ReDim Preserve State.ReferNodes(1 To (State.ReferCount * 2)) As Long
  End If
  State.ReferCount = (State.ReferCount + 1)
  State.ReferUnits(State.ReferCount) = Target
  State.ReferNodes(State.ReferCount) = Node
End Sub

'Notes that the IR being written uses the class in the unit numbered ClassUnit (its New, its table), so a class
'of the library is written (EmitProgram): its number with node 0, once.
Private Sub ReferClass(State As EmitState, ByVal ClassUnit As Long)
  Dim Index As Long

  For Index = 1 To State.ReferCount
    If ((State.ReferNodes(Index) = 0) And (State.ReferUnits(Index) = ClassUnit)) Then Exit Sub
  Next Index
  If (State.ReferCount = UBound(State.ReferUnits)) Then
    ReDim Preserve State.ReferUnits(1 To (State.ReferCount * 2)) As Long
    ReDim Preserve State.ReferNodes(1 To (State.ReferCount * 2)) As Long
  End If
  State.ReferCount = (State.ReferCount + 1)
  State.ReferUnits(State.ReferCount) = ClassUnit
  State.ReferNodes(State.ReferCount) = 0
End Sub

'Notes the library's StringCopy and StringFree as used (Refer): the routines of records and arrays, written at
'the end of the module (FinishModule), call them.
Private Sub ReferStringRoutines(Unit As SourceUnit, State As EmitState)
  Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy")
  Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree")
End Sub

'Returns the IR name of a procedure: Main's is fixed (the start-up code calls it), the others are named after
'their node, so any name works.
Private Function ProcedureName(Unit As SourceUnit, ByVal Procedure As Long, ByVal IsMain As Boolean) As String
  If IsMain Then
    ProcedureName = IR_MAIN_NAME
  Else
    ProcedureName = "@" & ModulePrefix(Unit, Procedure) & ".p" & CStr(NumberInModule(Unit, Procedure))
  End If
End Function

'Returns "m<unit>" for the module a procedure or module variable belongs to: this unit, or for a copy under
'a NODE_FOREIGN the module it comes from.
Private Function ModulePrefix(Unit As SourceUnit, ByVal Declaration As Long) As String
  Dim Parent As Long

  Parent = Unit.Nodes(Declaration).Parent
  If IsLateGroup(Unit, Parent) Then
    'A member reached by late binding: this module's own procedure that finds it (EmitLateCaller).
    ModulePrefix = "m" & CStr(Unit.Index) & ".l"
  ElseIf ((Unit.Nodes(Parent).Kind = NODE_FOREIGN) Or (Unit.Nodes(Parent).Kind = NODE_CLASS)) Then
    ModulePrefix = "m" & CStr(Unit.Nodes(Parent).Flags)
  Else
    ModulePrefix = "m" & CStr(Unit.Index)
  End If
End Function

'Returns the node number of a procedure or module variable in its own module (a copy keeps it in Origin).
Private Function NumberInModule(Unit As SourceUnit, ByVal Declaration As Long) As Long
  If (Unit.Nodes(Declaration).Origin <> 0) Then NumberInModule = Unit.Nodes(Declaration).Origin Else NumberInModule = Declaration
End Function

'Tells whether a Dim is the value of a Function that returns a record: it is no variable of its own but the
'place the caller passes (%a<node>, after %ctx).
Private Function IsRecordValue(Unit As SourceUnit, ByVal Declaration As Long) As Boolean
  Dim Parent As Long

  If (Unit.Nodes(Declaration).Flags <> TYPE_RECORD) Then Exit Function
  If (Unit.Nodes(Declaration).Bounds <> 0) Then Exit Function
  Parent = Unit.Nodes(Declaration).Parent
  If (Unit.Nodes(Parent).Kind = NODE_FUNCTION) Then IsRecordValue = (Unit.Nodes(Parent).Link = Declaration)
End Function

'Tells whether a Dim is the value of a Function that returns an array (As <type>()): a dynamic array of the
'Function's own, whose block it returns (a ptr; null for none). The caller takes it (EmitArrayTake) or gives it
'back (ArrayCallSlot).
Private Function IsArrayValue(Unit As SourceUnit, ByVal Declaration As Long) As Boolean
  Dim Parent As Long

  If (Unit.Nodes(Declaration).Bounds = 0) Then Exit Function
  Parent = Unit.Nodes(Declaration).Parent
  If (Unit.Nodes(Parent).Kind = NODE_FUNCTION) Then IsArrayValue = (Unit.Nodes(Parent).Link = Declaration)
End Function

'Returns the IR type a procedure returns: void for a Sub and for a Function that returns a record (it writes
'it where its caller says), ptr for one that returns an array (its block), else the type of its value.
Private Function ReturnType(Unit As SourceUnit, ByVal Procedure As Long) As String
  If (Unit.Nodes(Procedure).Kind <> NODE_FUNCTION) Then
    ReturnType = "void"
  ElseIf IsRecordValue(Unit, Unit.Nodes(Procedure).Link) Then
    ReturnType = "void"
  ElseIf IsArrayValue(Unit, Unit.Nodes(Procedure).Link) Then
    ReturnType = "ptr"
  Else
    ReturnType = IRType(Unit.Nodes(Unit.Nodes(Procedure).Link).Flags)
  End If
End Function

'Writes a call (CallNode: a NODE_CALL, or a NODE_NAME that calls a Function without arguments) of a
'procedure as part of the statement whose exits are named Prefix, and returns the IR value of a Function's
'value, widened to 128 bits ("" for a Sub). The arguments are already worked out and checked (their
'NODE_ARGUMENTs come before the call). The stack is checked first: when the callee's frame (its .frame
'constant) does not fit above the stack limit, the call is not made and the statement fails with error 28 (VB6: Out of stack space), so a
'program never crashes from calling too deep. The check reads the address of the caller's frame
'(llvm.stacksave made LLVM's inlining very slow on long chains of calls; measured 2026-12-08), and calls are
'notail, so LLVM cannot turn endless recursion into an endless loop. A call the program writes of a library
'procedure does not keep the program's Err: one that uses a handler clears it, as the program's own procedures
'do (owner, 2026-12-16: "If usercode calls a function while it still has not read the previous error, that is
'their own problem"). Where the program writes no call (Variant operators, conversions), the library is
'called elsewhere and Err is kept (EmitSaveError).
Private Function EmitCall(Unit As SourceUnit, State As EmitState, ByVal CallNode As Long, ByVal Procedure As Long, ByVal Prefix As String) As String
  Dim Name As String
  Dim IsMain As Boolean
  Dim Returns As String
  Dim Arguments As String
  Dim Argument As Long
  Dim Record As String
  Dim TypeNode As Long
  Dim Held As String
  Dim Kept As String
  Dim KeptStart As Long
  Dim KeptEnd As Long
  Dim CallLine As Long
  Dim Callees As String
  Dim Takes As String
  Dim Old As String
  Dim KeptValue As String
  Dim Position As Long
  Dim Taken As Long
  Dim Bytes As Long
  Dim Fits As String
  Dim FitsValue As String
  Dim Locks As String
  Dim Stages As String
  Dim StagesValue As String
  Dim Loads As String
  Dim Staged As Boolean
  Dim Saved As String
  Dim Unlocks As String

  FitsValue = "true"
  StagesValue = "true"
  If (Unit.Nodes(CallNode).Holder <> 0) Then
    'A procedure of the object a variable holds (X.Run): that object, loaded after the stack check (EmitHeldObject).
    Held = NewTemp(State)
    Arguments = ", ptr " & Held & ".p"
  ElseIf IsClassProcedure(Unit, Procedure) Then
    'A procedure of this class, called by another of its procedures: the same object (Me).
    Arguments = ", ptr %me"
  End If
  If (Unit.Nodes(Procedure).Kind = NODE_FUNCTION) Then
    If IsRecordValue(Unit, Unit.Nodes(Procedure).Link) Then
      'The record it returns goes to a place of this call's own (%r<node>), allocated once at the start.
      Record = "%r" & CStr(CallNode)
      TypeNode = Unit.Nodes(Unit.Nodes(Procedure).Link).Record
      If ((Unit.Nodes(TypeNode).Size > LARGE_ARRAY) And (State.LargeLine <> 0)) Then
        'A large one from the system, all 0, at the procedure's start (LargePlacesText).
        If (InStr(State.LargePlaces, " " & Record & ":") = 0) Then State.LargePlaces = State.LargePlaces & Record & ":" & CStr(Unit.Nodes(TypeNode).Size) & " "
      Else
        State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Record & " = alloca " & RecordIRType(Unit, TypeNode) & ", align 8"
        AddFrame State, Unit.Nodes(TypeNode).Size
        If RecordNeedsRoutines(Unit, TypeNode) Then State.EntryAllocas = State.EntryAllocas & vbLf & "  call void @llvm.memset.p0.i64(ptr " & Record & ", i8 0, i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
      End If
      Arguments = Arguments & ", ptr " & Record
      If RecordNeedsRoutines(Unit, TypeNode) Then
        'Its Strings are this procedure's: those of the call before are freed now, the last as it ends
        '(EmitFreeStrings); the place is empty at the start.
        If (InStr(State.ResultPlaces, " " & Record & ":") = 0) Then State.ResultPlaces = State.ResultPlaces & Record & ":" & CStr(TypeNode) & " "
        AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Record & ")"
        'A Variant's object ends with the statement, as a temporary object does (VB6, measured 2026-12-12:
        'TypeName(MakeV()) ends it then): noted with a "v" (EmitReleaseObjectSlots).
        If IsVariantRecord(Unit, TypeNode) Then
          'Its array is given back too, with the library's StringFree (EmitReleaseVariantObject).
          If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
          If (InStr(State.ObjectTemps & " ", " v" & Record & " ") = 0) Then State.ObjectTemps = State.ObjectTemps & " v" & Record
        End If
      End If
    End If
  End If
  'The arguments: those written are worked out already; those left out at the end (made after the call by
  'the checks, AddDefaultArguments; also of a Function called without parentheses) are worked out now. Those
  'for a ParamArray are in the array the call makes (ParamArrayPlace), which is passed in their stead.
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Argument > CallNode) Then EmitExpression Unit, State, Argument, Argument, Prefix
    If Not IsParamArrayArgument(Unit, Argument) Then
      If IsDeclareStringByPlace(Unit, Argument) Then
        'A ByVal String that is a variable, an element or a member: the copy's characters (%sg<node>.v, below).
        Arguments = Arguments & ", " & DeclareStringValueType(Unit, Argument) & " %sg" & CStr(Argument) & ".a"
      ElseIf IsDeclareStaged(Unit, Argument) Then
        'A DLL gets a ByRef String, Variant, record with Strings or arrays, or an array as a stage of the call's own
        '(%sg<node>, filled below; 0.0.288).
        Arguments = Arguments & ", ptr %sg" & CStr(Argument)
      Else
        Arguments = Arguments & ", " & State.Values(Argument)
      End If
      'A ByRef Variant parameter of the program's own gets its link after it (ArgumentLink).
      If IsLinkedParameter(Unit, Unit.Nodes(Argument).Link) Then Arguments = Arguments & ", ptr " & ArgumentLink(Unit, Argument)
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If TakesParamArray(Unit, Procedure) Then
    If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then
      'A Currency or a Decimal given to a Declare's ParamArray goes as a Double of its value (0.0.277): the library's
      'VariantForDeclare makes the call's own copy of it one, once every argument is worked out. It uses On Error,
      'which clears Err: the program's Err is kept, as by a conversion (it puts its own error there when it fails).
      Argument = Unit.Nodes(CallNode).FirstChild
      Do While (Argument <> 0)
        If IsDeclareDoubleArgument(Unit, Argument) Then
          Saved = EmitSaveError(State)
          Call EmitLibraryCall(Unit, State, "variants", "variantfordeclare", "ptr %v" & CStr(Argument), Prefix)
          EmitRestoreError State, Saved
        End If
        Argument = Unit.Nodes(Argument).NextSibling
      Loop
    End If
    Arguments = Arguments & ", ptr " & ParamArrayPlace(Unit, State, CallNode)
  End If
  If IsLibrarySquareRoot(Unit, Procedure, Arguments) Then
    EmitCall = EmitSquareRoot(State, Mid$(Arguments, 10), Prefix)
    Exit Function
  End If
  Name = NewTemp(State)
  IsMain = TokenIs(Unit, Unit.Nodes(Procedure).Extra, "main")
  If (IsNewString(Unit, CallNode) And (VariantReadType(Unit, CallNode) = 0)) Then
    'The String it returns is new: it goes into a temporary slot (%c<node>), freed where it is used.
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
    AddTempSlot State, "%c" & CStr(CallNode)
  End If
  'A Declare's String (ByRef, or ByVal from a variable, an element or a member), Variant (ByRef), record with Strings,
  'Variants or arrays, or array (0.0.288): the DLL never gets the program's own place or text, but a stage, a place of
  'the call's own (%sg<node>, in the entry block), made after every argument is worked out as a copy of the program's
  'place, and the call keeps the start, the stage as it was made. Each String in a stage is a copy of the call's own
  '(@ube.text.stage; VB6 gives a DLL a copy of each String too), so the DLL never holds text of the program's, which a
  'callback may free; the elements of arrays of numbers are shared; an array whose elements hold Strings, Variants or
  'records with Strings or arrays gets a stage of its own (the stage routines, below). An element of an array goes as
  'that one element, as in VB6 and C. All of it comes from the call's store (%tx). After the call each stage is merged
  'into the program's place (Takes: @ube.merge.text, @ube.stage.variant, the merge routines): what the DLL changed
  'goes there, what the place held then waiting in the store; the rest keeps what the program left there (a
  'callback's assignment). Only then is the store given back, so no slot is merged from text or a block already
  'freed. Nothing but the call itself touches the stage, so nested calls, the same place given twice, other threads
  'and the library's own calls need nothing more.
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (IsDeclareStringByRef(Unit, Argument) Or IsDeclareStringByPlace(Unit, Argument)) Then
      'The program's String goes into the stage, which gets a copy of it before the call (Stages); the start (Old.st)
      'is that copy's address. A ByVal one's copy goes as its characters (%sg<node>.a) and only they are merged.
      Old = NewTemp(State)
      Staged = True
      State.EntryAllocas = State.EntryAllocas & vbLf & "  %sg" & CStr(Argument) & " = alloca i64, align 8" & vbLf & "  " & Old & ".st = alloca i64, align 8"
      AddFrame State, 16
      AddLine State, "  " & Old & " = load i64, " & State.Values(Argument)
      AddLine State, "  store i64 " & Old & ", ptr %sg" & CStr(Argument)
      Stages = Stages & vbLf & "  " & Old & ".stage = call i1 @ube.text.stage(ptr %tx, ptr %sg" & CStr(Argument) & ", ptr " & Old & ".st)" & vbLf & _
        "  " & Old & ".staged = and i1 " & StagesValue & ", " & Old & ".stage"
      StagesValue = Old & ".staged"
      If IsDeclareStringByPlace(Unit, Argument) Then
        Loads = Loads & vbLf & "  %sg" & CStr(Argument) & ".v = load i64, ptr %sg" & CStr(Argument)
        If (DeclareStringValueType(Unit, Argument) = "ptr") Then
          Loads = Loads & vbLf & "  %sg" & CStr(Argument) & ".a = inttoptr i64 %sg" & CStr(Argument) & ".v to ptr"
        Else
          Loads = Loads & vbLf & "  %sg" & CStr(Argument) & ".a = add i64 %sg" & CStr(Argument) & ".v, 0"
        End If
        Takes = Takes & vbLf & "  call void @ube.merge.text(ptr %ctx, " & State.Values(Argument) & ", ptr " & Old & ".st, ptr " & Old & ".st, ptr %tx, ptr " & _
          CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringtakeunits"), False) & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")"
      Else
        Takes = Takes & vbLf & "  call void @ube.merge.text(ptr %ctx, " & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".st, ptr %tx, ptr " & _
          CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringtakeunits"), False) & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")"
      End If
    ElseIf IsDeclareVariantByRef(Unit, Argument) Then
      'A Variant: the stage and the start copies of its 24 bytes, its String a copy of the call's own; merged whole.
      Old = NewTemp(State)
      Staged = True
      State.EntryAllocas = State.EntryAllocas & vbLf & "  %sg" & CStr(Argument) & " = alloca [24 x i8], align 8" & vbLf & "  " & Old & ".rec = alloca [24 x i8], align 8"
      AddFrame State, 48
      AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %sg" & CStr(Argument) & ", " & State.Values(Argument) & ", i64 24, i1 false)"
      AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr " & Old & ".rec, ptr %sg" & CStr(Argument) & ", i64 24, i1 false)"
      UsesVariantStage = True
      Stages = Stages & vbLf & "  " & Old & ".stage = call i1 @ube.text.stagevariant(ptr %tx, ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")" & vbLf & _
        "  " & Old & ".staged = and i1 " & StagesValue & ", " & Old & ".stage"
      StagesValue = Old & ".staged"
      Takes = Takes & vbLf & "  call void @ube.stage.variant(ptr %ctx, " & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr %tx, ptr " & _
        CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringtakeunits"), False) & ")"
    ElseIf IsDeclareRecordTake(Unit, Argument) Then
      'A record with Strings, Variants or arrays: the stage and the start (%t<n>.rec) copies of its bytes, its Strings
      'and arrays then staged (the stage routine).
      Taken = Unit.Nodes(Unit.Nodes(Argument).Link).Record
      Bytes = Unit.Nodes(Taken).Size
      Old = NewTemp(State)
      Staged = True
      State.EntryAllocas = State.EntryAllocas & vbLf & "  %sg" & CStr(Argument) & " = alloca [" & CStr(Bytes) & " x i8], align 8" & _
        vbLf & "  " & Old & ".rec = alloca [" & CStr(Bytes) & " x i8], align 8"
      AddFrame State, (2 * Bytes)
      AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr %sg" & CStr(Argument) & ", " & State.Values(Argument) & ", i64 " & CStr(Bytes) & ", i1 false)"
      'The start from the stage, so both hold the same bytes even when another thread stores into the record.
      AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr " & Old & ".rec, ptr %sg" & CStr(Argument) & ", i64 " & CStr(Bytes) & ", i1 false)"
      Takes = Takes & vbLf & "  notail call void " & RecordRoutine(Unit, State, Taken, "merge") & "(ptr %ctx, " & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr %tx)"
      If RecordHasArrays(Unit, Taken) Then
        'Its dynamic arrays: their bounds checked, then the program's locked, after the stack check (below).
        Fits = Fits & vbLf & "  " & Old & ".fits = notail call i1 " & RecordRoutine(Unit, State, Taken, "fits") & "(" & State.Values(Argument) & ")" & vbLf & _
          "  " & Old & ".fine = and i1 " & FitsValue & ", " & Old & ".fits"
        FitsValue = Old & ".fine"
        Locks = Locks & vbLf & "  notail call void " & RecordRoutine(Unit, State, Taken, "lock") & "(" & State.Values(Argument) & ")"
        Unlocks = Unlocks & vbLf & "  notail call void " & RecordRoutine(Unit, State, Taken, "unlock") & "(" & State.Values(Argument) & ")"
      End If
      Stages = Stages & vbLf & "  " & Old & ".stage = notail call i1 " & RecordRoutine(Unit, State, Taken, "stage") & "(" & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr %tx)" & vbLf & _
        "  " & Old & ".staged = and i1 " & StagesValue & ", " & Old & ".stage"
      StagesValue = Old & ".staged"
    ElseIf IsDeclareArrayTake(Unit, Argument) Then
      'An array parameter (0.0.270): the stage and the start (%t<n>.rec) hold the block its variable holds as the call
      'starts; its bounds checked, the program's array locked, then its stage made (Strings, Variants, records), as a
      'record's arrays are.
      Taken = Unit.Nodes(Argument).Link
      Old = NewTemp(State)
      Staged = True
      State.EntryAllocas = State.EntryAllocas & vbLf & "  %sg" & CStr(Argument) & " = alloca ptr, align 8" & vbLf & "  " & Old & ".rec = alloca ptr, align 8"
      AddFrame State, 16
      AddLine State, "  " & Old & ".block = load ptr, " & State.Values(Argument)
      AddLine State, "  store ptr " & Old & ".block, ptr %sg" & CStr(Argument)
      AddLine State, "  store ptr " & Old & ".block, ptr " & Old & ".rec"
      Takes = Takes & vbLf & "  notail call void " & ArrayParameterRoutine(Unit, State, Taken, "merge") & "(ptr %ctx, " & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr %tx)"
      Fits = Fits & vbLf & "  " & Old & ".fits = notail call i1 " & ArrayParameterRoutine(Unit, State, Taken, "fits") & "(" & State.Values(Argument) & ")" & vbLf & _
        "  " & Old & ".fine = and i1 " & FitsValue & ", " & Old & ".fits"
      FitsValue = Old & ".fine"
      Stages = Stages & vbLf & "  " & Old & ".stage = notail call i1 " & ArrayParameterRoutine(Unit, State, Taken, "stage") & "(" & State.Values(Argument) & ", ptr %sg" & CStr(Argument) & ", ptr " & Old & ".rec, ptr %tx)" & vbLf & _
        "  " & Old & ".staged = and i1 " & StagesValue & ", " & Old & ".stage"
      StagesValue = Old & ".staged"
      Locks = Locks & vbLf & "  notail call void " & ArrayParameterRoutine(Unit, State, Taken, "lock") & "(" & State.Values(Argument) & ")"
      Unlocks = Unlocks & vbLf & "  notail call void " & ArrayParameterRoutine(Unit, State, Taken, "unlock") & "(" & State.Values(Argument) & ")"
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If Staged Then
    'The call's store, one for the procedure (a call's store is given back before the next call starts).
    If (InStr(State.EntryAllocas, vbLf & "  %tx = alloca ") = 0) Then
      State.EntryAllocas = State.EntryAllocas & vbLf & "  %tx = alloca [" & CStr(STORE_BYTES) & " x i8], align 16"
      AddFrame State, STORE_BYTES
    End If
  End If
  If (IsDeclareStringValue(Unit, Procedure) Or IsDeclareVariantValue(Unit, Procedure) Or (Len(Takes) > 0)) Then
    'Room for the library's StringFromUnits, VariantFromDeclare or StringTakeUnits too, called after it without a
    'check of their own (below).
    EmitStackCheck Unit, State, Procedure, Name, Prefix, LIBRARY_STACK
  Else
    EmitStackCheck Unit, State, Procedure, Name, Prefix, 0
  End If
  If (Len(Held) > 0) Then EmitHeldObject Unit, State, Unit.Nodes(CallNode).Holder, Unit.Nodes(CallNode).Offset, (Unit.Nodes(CallNode).HeldInVariant <> 0), Held, Prefix
  If Staged Then
    If (Len(Fits) > 0) Then
      'The dynamic arrays of the records a Declare gets go as SAFEARRAYs: when one's bounds do not fit its 32 bits
      '(UBE's are 64-bit; owner, 2026-12-19), the call is not made: error 6 (Overflow), nothing locked yet. Else
      'each is locked during the call (the owner's choice, 2026-12-19), unlocked by the merge routines after it.
      AddLines State, Fits
      AddLine State, "  br i1 " & FitsValue & ", label %" & Mid$(Name, 2) & ".fit, label %" & Prefix & ".overflow"
      AddLine State, Mid$(Name, 2) & ".fit:"
    End If
    'The program's arrays are locked first, so no other thread's Erase or ReDim frees a block while its stage is
    'copied from it; then the stages are made (0.0.288; copies of arrays' elements since 0.0.266): without memory for
    'one, the arrays are unlocked, the store is given back and the statement fails with error 7, no call made.
    AddLines State, Locks
    'The store is started by the first String's stage when the stages begin with one (@ube.text.firststage).
    Position = InStr(Stages, " = call i1 @ube.text.stage(ptr %tx, ")
    If ((Position > 0) And (InStr(2, Stages & vbLf, vbLf) > Position)) Then
      Stages = Left$(Stages, (Position - 1)) & " = call i1 @ube.text.firststage(ptr %ctx, ptr %tx, " & _
        Mid$(Stages, (Position + Len(" = call i1 @ube.text.stage(ptr %tx, ")))
    Else
      AddLine State, "  call void @ube.text.reset(ptr %ctx, ptr %tx)"
    End If
    AddLines State, Stages
    AddLine State, "  br i1 " & StagesValue & ", label %" & Mid$(Name, 2) & ".staged, label %" & Mid$(Name, 2) & ".nostage"
    AddLine State, Mid$(Name, 2) & ".nostage:"
    AddLines State, Unlocks
    AddLine State, "  call void @ube.text.release(ptr %tx)"
    EmitSetError State, ERROR_OUT_OF_MEMORY
    AddLine State, "  br label %" & Prefix & ".raised"
    AddLine State, Mid$(Name, 2) & ".staged:"
    AddLines State, Loads
  End If
  Returns = ReturnType(Unit, Procedure)
  CallLine = State.Count
  If (Returns = "void") Then
    AddLine State, "  notail call void " & CalledName(Unit, State, Procedure, IsMain) & "(ptr %ctx" & Arguments & ")"
    EmitCall = Record
  ElseIf (Returns = "ptr") Then
    'An array: the block it gives (null for none, and when the callee left by Err.Raise), the caller's now.
    AddLine State, "  " & Name & " = notail call ptr " & CalledName(Unit, State, Procedure, IsMain) & "(ptr %ctx" & Arguments & ")"
    EmitCall = Name
  ElseIf (IsNewString(Unit, CallNode) And (VariantReadType(Unit, CallNode) = 0)) Then
    'A String is the address of its characters (0 when the callee left by Err.Raise), not widened.
    AddLine State, "  " & Name & " = notail call i64 " & CalledName(Unit, State, Procedure, IsMain) & "(ptr %ctx" & Arguments & ")"
    'A Declare's is the DLL's text, copied below.
    If Not IsDeclareStringValue(Unit, Procedure) Then AddLine State, "  store i64 " & Name & ", ptr %c" & CStr(CallNode)
    EmitCall = Name
  ElseIf (Unit.Nodes(Unit.Nodes(Procedure).Link).Flags = TYPE_OBJECT) Then
    'An object, with a reference that is the caller's now (0 when the callee left by Err.Raise): the Set's,
    'or a temporary's.
    AddLine State, "  " & Name & " = notail call i64 " & CalledName(Unit, State, Procedure, IsMain) & "(ptr %ctx" & Arguments & ")"
    If (CallNode <> State.OwnedTop) Then EmitObjectTemp State, "%o" & CStr(CallNode), Name
    EmitCall = Name
  Else
    AddLine State, "  " & Name & ".value = notail call " & Returns & " " & CalledName(Unit, State, Procedure, IsMain) & "(ptr %ctx" & Arguments & ")"
    EmitCall = Widened(State, Name & ".value", Unit.Nodes(Unit.Nodes(Procedure).Link).Flags)
  End If
  If (Unit.Nodes(Procedure).LastChild <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY) Then
      If MayGiveEmptyText(Unit, CallNode) Then
        'After a DLL's call that may have got the shared empty text (in a record, an array or a Variant, or its
        'address as a number), it is made whole again (its length 0, then 0s) when it is not: read first, written
        'only when changed, both atomic (other threads read it meanwhile; T45 item 8, 0.0.287).
        Old = NewTemp(State)
        AddLine State, "  " & Old & ".el = load atomic i64, ptr @ube.emptytext monotonic, align 8"
        AddLine State, "  " & Old & ".et = getelementptr i8, ptr @ube.emptytext, i64 8"
        AddLine State, "  " & Old & ".ec = load atomic i64, ptr " & Old & ".et monotonic, align 8"
        AddLine State, "  " & Old & ".eo = or i64 " & Old & ".el, " & Old & ".ec"
        AddLine State, "  " & Old & ".ebad = icmp ne i64 " & Old & ".eo, 0"
        AddLine State, "  br i1 " & Old & ".ebad, label %" & Mid$(Old, 2) & ".efix, label %" & Mid$(Old, 2) & ".eok"
        AddLine State, Mid$(Old, 2) & ".efix:"
        AddLine State, "  store atomic i64 0, ptr @ube.emptytext monotonic, align 8"
        AddLine State, "  store atomic i64 0, ptr " & Old & ".et monotonic, align 8"
        AddLine State, "  br label %" & Mid$(Old, 2) & ".eok"
        AddLine State, Mid$(Old, 2) & ".eok:"
      End If
    End If
  End If
  'What follows the call before its raise check (freeing its arguments' Strings, unlocking arrays, letting go
  'of objects) calls the library, whose own raise checks would take a raised error for theirs and clear it:
  'the raising flag is kept aside meanwhile and put back before the check. Not written when nothing follows.
  Kept = NewTemp(State)
  KeptStart = State.Count
  AddLine State, "  " & Kept & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  " & Kept & " = load i8, ptr " & Kept & ".p"
  AddLine State, "  store i8 0, ptr " & Kept & ".p"
  KeptEnd = State.Count
  KeptValue = Kept
  If (IsDeclareStringValue(Unit, Procedure) And IsNewString(Unit, CallNode) And (VariantReadType(Unit, CallNode) = 0)) Then
    'The UTF-16 text whose address a Declare gives becomes a new String (the library's StringFromUnits), before
    'the arguments' new Strings are freed: the address may be one of theirs. 0 (also after a failed call) gives
    '"". Its error 7 joins the call's flag (EmitKeptCall); the stack check before the call made room for it.
    EmitCall = NewTemp(State)
    EmitKeptCall State, "  " & EmitCall & " = notail call i64 " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfromunits"), False) & "(ptr %ctx, i64 " & Name & ")", Kept & ".p", KeptValue
    AddLine State, "  store i64 " & EmitCall & ", ptr %c" & CStr(CallNode)
  End If
  If IsDeclareVariantValue(Unit, Procedure) Then
    'A String a DLL gives in its Variant (an OLE BSTR, 0.0.277) becomes the Variant's own String and the BSTR is freed
    '(the library's VariantFromDeclare; nothing for other kinds, or after a failed call, which leaves it Empty). Its
    'error 7 joins the call's flag (EmitKeptCall); the stack check before the call made room for it. It uses On
    'Error, which clears Err: unless it fails, Err is put back as the call left it (the DLL's call's own error, or
    'the program's).
    Saved = EmitSaveError(State)
    AddLine State, "  notail call void " & CalledName(Unit, State, FindLibraryProcedure(Unit, "variants", "variantfromdeclare"), False) & "(ptr %ctx, ptr " & Record & ")"
    EmitRestoreErrorUnless State, Saved, Kept & ".p"
    Old = NewTemp(State)
    AddLine State, "  " & Old & ".raised = load i8, ptr " & Kept & ".p"
    AddLine State, "  " & Old & " = or i8 " & KeptValue & ", " & Old & ".raised"
    AddLine State, "  store i8 0, ptr " & Kept & ".p"
    KeptValue = Old
  End If
  'Each stage is merged into the program's place (StringTakeUnits, the merge routines; also after a failed call,
  'where nothing changed): a String the DLL pointed somewhere new or changed in place gets a copy of its text, any
  'other place keeps what the program left in it (a callback's assignment); before the arrays are unlocked and the
  'copies' slots freed. Each one's error 7 joins the call's flag (EmitKeptCall). Then the call's store is given back.
  Do While (Len(Takes) > 0)
    Position = InStr(2, Takes, vbLf)
    If (Position = 0) Then Position = (Len(Takes) + 1)
    EmitKeptCall State, Mid$(Takes, 2, (Position - 2)), Kept & ".p", KeptValue
    Takes = Mid$(Takes, Position)
  Loop
  If Staged Then AddLine State, "  call void @ube.text.release(ptr %tx)"
  If ((Unit.Nodes(CallNode).Kind = NODE_CALL) Or (Unit.Nodes(CallNode).FirstChild <> 0)) Then
    'The arrays whose elements it got are unlocked, also when it left by Err.Raise.
    Argument = Unit.Nodes(CallNode).FirstChild
    Do While (Argument <> 0)
      If LocksArray(Unit, Argument) Then
        TouchDecided State, "%lk" & CStr(Argument)
        AddLine State, "  call void @ube.array.unlock(ptr %lk" & CStr(Argument) & ")"
      End If
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    EmitLinkedObjectsBack Unit, State, CallNode
    EmitStringArgumentsDone Unit, State, CallNode
  End If
  If (Len(Held) > 0) Then AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Held & ")"
  'The check is made when the callee, or a procedure called after it, may have set the flag; any other routine
  'there that may set it keeps the check (CallsMayRaise).
  Callees = " " & FrameName(Unit, Procedure) & " "
  If CallsMayRaise(State, (CallLine + 1), KeptStart, True, Callees) Then Callees = ""
  If (State.Count = KeptEnd) Then
    State.Count = KeptStart
  Else
    If CallsMayRaise(State, KeptEnd, State.Count, True, Callees) Then Callees = ""
    AddLine State, "  " & Kept & ".now = load i8, ptr " & Kept & ".p"
    AddLine State, "  " & Kept & ".both = or i8 " & KeptValue & ", " & Kept & ".now"
    AddLine State, "  store i8 " & Kept & ".both, ptr " & Kept & ".p"
  End If
  EmitRaisedCheck State, Name, Prefix, Callees
End Function

'Writes lines (Text: each one after a vbLf) one by one.
Private Sub AddLines(State As EmitState, ByVal Text As String)
  Dim Position As Long

  Do While (Len(Text) > 0)
    Position = InStr(2, Text, vbLf)
    If (Position = 0) Then Position = (Len(Text) + 1)
    AddLine State, Mid$(Text, 2, (Position - 2))
    Text = Mid$(Text, Position)
  Loop
End Sub

'Writes a call (Line) of the library after a call, while the raising flag (at FlagPlace) is kept aside
'(EmitCall): what the call raises joins the kept flag (KeptValue: the IR value that holds it, replaced by the new
'one), and the flag is cleared again, so the library routines after it do not take it for an error of theirs.
Private Sub EmitKeptCall(State As EmitState, ByVal Line As String, ByVal FlagPlace As String, ByRef KeptValue As String)
  Dim Name As String

  AddLine State, Line
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".raised = load i8, ptr " & FlagPlace
  AddLine State, "  " & Name & " = or i8 " & KeptValue & ", " & Name & ".raised"
  AddLine State, "  store i8 0, ptr " & FlagPlace
  KeptValue = Name
End Sub

'Tells whether a call is of the library's Sqr (std-lib\Math.bas; a program's own Sqr is another procedure) with
'its one Double argument worked out (Arguments: ", double <value>"): EmitSquareRoot writes it then.
Private Function IsLibrarySquareRoot(Unit As SourceUnit, ByVal Procedure As Long, ByVal Arguments As String) As Boolean
  If Not TokenIs(Unit, Unit.Nodes(Procedure).Extra, "sqr") Then Exit Function
  If (Left$(Arguments, 9) <> ", double ") Then Exit Function
  If (InStr(10, Arguments, ",") > 0) Then Exit Function
  IsLibrarySquareRoot = (Procedure = FindLibraryProcedure(Unit, "math", "sqr"))
End Function

'Writes the library's Sqr of a Double (Value) as the processor's square root (llvm.sqrt: IEEE's, correctly
'rounded, as the library's own is; measured 27 times faster, 2026-12-14): a number below 0 fails the statement
'with error 5 (Invalid procedure call), as the library's Err.Raise 5 does. Returns the root's IR value.
Private Function EmitSquareRoot(State As EmitState, ByVal Value As String, ByVal Prefix As String) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".below = fcmp olt double " & Value & ", 0.0"
  AddLine State, "  br i1 " & Name & ".below, label %" & Prefix & ".memory, label %" & Mid$(Name, 2) & ".root"
  AddLine State, Mid$(Name, 2) & ".root:"
  AddLine State, "  " & Name & " = call double @llvm.sqrt.f64(double " & Value & ")"
  EmitSquareRoot = Name
End Function

'Writes the object a call of one of its procedures is made with (Holder: the Dim of the variable that holds it,
'read now, at Offset in it when it is a record, a Variant when InVariant (late binding: the object it holds, else
'error 424), or the expression node that gave it, worked out before; Name:
'the IR name it gets, Name.p its address): Nothing fails the statement with error 91 (VB6: Object variable not
'set); else the object gets one more reference for the call (EmitCall takes it away after), so it cannot end
'while its procedure runs, even when that procedure lets go of the variable's object.
Private Sub EmitHeldObject(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Offset As Long, ByVal InVariant As Boolean, ByVal Name As String, ByVal Prefix As String)
  Dim Saved As String
  Dim Found As String

  If InVariant Then
    'A Variant (late binding, V.Name): the object it holds, else error 424 (VB6: Object required). A With's
    'Variant (.Name) is first checked to be set: a With whose value failed is error 91 at the dots (VB6,
    'measured 2026-12-15), not the 424 of the Empty its place holds.
    If IsWithPlace(Unit, Holder) Then
      AddLine State, "  " & Name & ".w = load i8, ptr %w" & CStr(Unit.Nodes(Holder).Parent)
      AddLine State, "  " & Name & ".wset = icmp ne i8 " & Name & ".w, 0"
      AddLine State, "  br i1 " & Name & ".wset, label %" & Mid$(Name, 2) & ".with, label %" & Prefix & ".unset"
      AddLine State, Mid$(Name, 2) & ".with:"
    End If
    Saved = EmitSaveError(State)
    Found = EmitLibraryCall(Unit, State, "variants", "varianttoobject", "ptr " & VariablePlace(Unit, State, Holder, Offset), Prefix)
    EmitRestoreError State, Saved
    AddLine State, "  " & Name & " = add i64 " & Found & ", 0"
  ElseIf (Unit.Nodes(Holder).Kind = NODE_DIM) Then
    'As New makes the object of the variable (or record member) here.
    EmitMadeAtUse Unit, State, ObjectPlaceDim(Unit, Holder, Offset), VariablePlace(Unit, State, Holder, Offset), 0, "", Prefix
    AddLine State, "  " & Name & " = load i64, ptr " & VariablePlace(Unit, State, Holder, Offset)
  ElseIf (Unit.Nodes(Holder).Flags = CALL_TARGET) Then
    'An element that is part of a store's target gives its place (B(2).Thing.Name = 1; EmitHeldFieldPlace).
    EmitMadeAtUse Unit, State, ReferencePlaceDim(Unit, Holder), State.Values(Holder), LockedArray(Unit, Holder), "", Prefix
    AddLine State, "  " & Name & " = load i64, ptr " & State.Values(Holder)
  Else
    AddLine State, "  " & Name & " = add i64 " & State.Values(Holder) & ", 0"
  End If
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ", 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Prefix & ".unset, label %" & Mid$(Name, 2) & ".set"
  AddLine State, Mid$(Name, 2) & ".set:"
  AddLine State, "  call void @ube.obj.addref(i64 " & Name & ")"
  AddLine State, "  " & Name & ".p = inttoptr i64 " & Name & " to ptr"
End Sub

'Writes the place of a member of an object (Node: a name or assignment target whose Member is a field's copy
'under a NODE_CLASS, Link the variable that holds the object) into State.Places, for NameAddress: the
'object's address moved by the field's Offset. Nothing fails the statement with error 91 (VB6: Object
'variable not set). Nothing for any other node.
Private Sub EmitObjectPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String

  If Not IsClassMember(Unit, Unit.Nodes(Node).Member) Then Exit Sub
  If ((Unit.Nodes(Node).Kind = NODE_ASSIGNMENT) Or (Unit.Nodes(Node).Kind = NODE_SET)) Then
    'A field after an element (A(1).Name = 5): its place comes with the target's expression (EmitHeldField).
    If (Unit.Nodes(Node).Index <> 0) Then Exit Sub
  End If
  Name = NewTemp(State)
  'The object's place: the variable, or a record's member (R.First.Name: Offset); As New makes its object.
  EmitMadeAtUse Unit, State, ObjectPlaceDim(Unit, Unit.Nodes(Node).Link, Unit.Nodes(Node).Offset), VariablePlace(Unit, State, Unit.Nodes(Node).Link, Unit.Nodes(Node).Offset), 0, "", Prefix
  AddLine State, "  " & Name & ".object = load i64, ptr " & VariablePlace(Unit, State, Unit.Nodes(Node).Link, Unit.Nodes(Node).Offset)
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ".object, 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Prefix & ".unset, label %" & Mid$(Name, 2) & ".set"
  AddLine State, Mid$(Name, 2) & ".set:"
  AddLine State, "  " & Name & ".p = inttoptr i64 " & Name & ".object to ptr"
  AddLine State, "  " & Name & " = getelementptr i8, ptr " & Name & ".p, i64 " & CStr(Unit.Nodes(Unit.Nodes(Node).Member).Offset)
  State.Places(Node) = Name
End Sub

'Tells whether an argument (NODE_ARGUMENT) of a call locks an array: an element of a dynamic array, or a member
'of one, passed ByRef itself (also to a Variant, ARGUMENT_LINKED), or an array in a member of one passed to an
'array parameter (P(1).Items; 0.0.288). The array is locked when the argument is worked out (EmitArgument) and
'unlocked when the call
'returns (EmitCall) or the statement fails (EmitErrorExits), so the element cannot be given back meanwhile.
Private Function LocksArray(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Element As Long

  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  If ((Unit.Nodes(Argument).Flags <> ARGUMENT_BY_REFERENCE) And (Unit.Nodes(Argument).Flags <> ARGUMENT_LINKED) And (Unit.Nodes(Argument).Flags <> ARGUMENT_ARRAY)) Then Exit Function
  If (Unit.Nodes(Argument).Link = 0) Then Exit Function
  Element = Unit.Nodes(Argument).FirstChild
  If (Element = 0) Then Exit Function
  LocksArray = (LockedArray(Unit, Element) <> 0)
End Function

'Writes what follows a call (CallNode) for its String arguments that are no variable passed ByRef itself,
'before its raise check: a ByVal parameter's copy belongs to the callee now (it frees it), so its slot is
'emptied; a ByRef parameter's copy (which the callee may have changed) is freed (EmitArgument).
Private Sub EmitStringArgumentsDone(Unit As SourceUnit, State As EmitState, ByVal CallNode As Long)
  Dim Argument As Long
  Dim Parameter As Long

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    Parameter = Unit.Nodes(Argument).Link
    If (Unit.Nodes(Argument).FirstChild <> 0) Then EmitTemporaryAddressDone Unit, State, Unit.Nodes(Argument).FirstChild
    If ((Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT) Or (Unit.Nodes(Argument).Size = CONVERT_VARIANT_COPY)) Then
      'The String of the call's own Variant (VariantArgumentPlace).
      EmitReleaseTemp State, "%v" & CStr(Argument) & ".t"
      EmitReleaseVariantObject State, "%v" & CStr(Argument)
    ElseIf (Parameter <> 0) Then
      If ((Unit.Nodes(Parameter).Flags = TYPE_STRING) And (Unit.Nodes(Argument).Flags <> ARGUMENT_BY_REFERENCE) And (Unit.Nodes(Argument).Flags <> ARGUMENT_ARRAY)) Then
        If IsDeclareString(Unit, Argument) Then
          'A DLL frees nothing: the new String made for it (or the copy) is freed now.
          EmitReleaseTemp State, ArgumentSlot(Unit, Argument)
        ElseIf (Unit.Nodes(Parameter).Link = PARAMETER_BYREF) Then
          EmitReleaseTemp State, ArgumentSlot(Unit, Argument)
        Else
          AddLine State, "  store i64 0, ptr " & ArgumentSlot(Unit, Argument)
        End If
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Sub

'Writes VarPtr or StrPtr (Node) of a value as a call's argument (ARGUMENT_TEMPORARY; LANGUAGE.md, 0.0.285): the
'value, worked out, goes into a copy of its own (%tp<node>) of the type in Node's Offset, which lives until the call
'returns (EmitTemporaryAddressDone). VarPtr gives the copy's address, StrPtr the address of its characters (0 for
'an empty String). A String's copy is a temporary slot (freed by the statement's exits too); a Variant's or
'record's a place of the procedure's, copied whole and freed after the call (when an error stops the call before it
'is made: at the copy's next use, or as the procedure ends); a number
'must fit its type (error 6, the call is not made).
Private Sub EmitTemporaryAddress(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Argument As Long
  Dim Top As Long
  Dim TypeCode As Long
  Dim Place As String
  Dim Value As String
  Dim Name As String
  Dim Carry As String
  Dim TypeNode As Long

  Argument = Unit.Nodes(Node).FirstChild
  Top = Unit.Nodes(Argument).FirstChild
  TypeCode = Unit.Nodes(Node).Offset
  Place = TemporarySlot(Unit, Node)
  Name = NewTemp(State)
  If (TypeCode = TYPE_STRING) Then
    If ((Unit.Nodes(Argument).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING)) Then
      Value = EmitNumberAsString(Unit, State, Top, (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING), Place, Prefix)
    Else
      If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
      If IsNewString(Unit, Top) Then
        'A new String: kept in its own slot (TemporarySlot).
        Value = State.Values(Top)
      Else
        'A String that is there already (in quotes, a variable in parentheses): a copy, so a write through the
        'address changes only the copy.
        AddTempSlot State, Place
        Value = EmitStringCall(Unit, State, "stringcopy", "i64 " & State.Values(Top), Prefix)
        AddLine State, "  store i64 " & Value & ", ptr " & Place
      End If
    End If
    If (Unit.Nodes(Node).Kind = NODE_STRPTR) Then
      State.Values(Node) = Value
    Else
      AddLine State, "  " & Name & " = ptrtoint ptr " & Place & " to i64"
      State.Values(Node) = Name
    End If
    Exit Sub
  End If
  If (TypeCode = TYPE_RECORD) Then
    TypeNode = ReferenceRecord(Unit, Top)
    If (InStr(State.SlotsMade, " " & Place & " ") = 0) Then
      State.SlotsMade = State.SlotsMade & Place & " "
      State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Place & " = alloca " & RecordIRType(Unit, TypeNode) & ", align 8" & vbLf & _
        "  call void @llvm.memset.p0.i64(ptr " & Place & ", i8 0, i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
      AddFrame State, Unit.Nodes(TypeNode).Size
      If (InStr(State.ResultPlaces, " " & Place & ":") = 0) Then State.ResultPlaces = State.ResultPlaces & Place & ":" & CStr(TypeNode) & " "
    End If
    EmitRecordCopy Unit, State, TypeNode, Place, State.Values(Top), Prefix
    AddLine State, "  " & Name & " = ptrtoint ptr " & Place & " to i64"
    State.Values(Node) = Name
    Exit Sub
  End If
  If (InStr(State.SlotsMade, " " & Place & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Place & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Place & " = alloca " & IRType(TypeCode) & ", align 8"
    AddFrame State, 16
  End If
  Value = State.Values(Top)
  Carry = CarryOf(Unit, Top)
  If (IsFloatType(TypeCode) Or (TypeCode = TYPE_CURRENCY) Or (TypeCode = TYPE_LONG128)) Then
    'The value has that type already.
    AddLine State, "  store " & IRType(TypeCode) & " " & Value & ", ptr " & Place
  ElseIf (TypeCode = TYPE_BOOLEAN) Then
    AddLine State, "  " & Name & ".true = icmp ne " & Carry & " " & Value & ", 0"
    AddLine State, "  " & Name & ".b = select i1 " & Name & ".true, i16 -1, i16 0"
    AddLine State, "  store i16 " & Name & ".b, ptr " & Place
  Else
    AddLine State, "  br i1 " & EmitFitsTest(State, Name & ".n", Value, Carry, TypeCode) & ", label %" & Mid$(Name, 2) & ".pass, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".pass:"
    EmitNarrow State, Name & ".n", Value, Carry, TypeCode
    AddLine State, "  store " & IRType(TypeCode) & " " & Name & ".n, ptr " & Place
  End If
  AddLine State, "  " & Name & " = ptrtoint ptr " & Place & " to i64"
  State.Values(Node) = Name
End Sub

'Returns the place of the copy VarPtr or StrPtr (Node) makes of a value as a call's argument (EmitTemporaryAddress):
'a new String's own slot (%c<its node>, where it was made), else %tp<node>.
Private Function TemporarySlot(Unit As SourceUnit, ByVal Node As Long) As String
  Dim Argument As Long

  Argument = Unit.Nodes(Node).FirstChild
  TemporarySlot = "%tp" & CStr(Node)
  If (Unit.Nodes(Node).Offset <> TYPE_STRING) Then Exit Function
  If ((Unit.Nodes(Argument).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING)) Then Exit Function
  If IsNewString(Unit, Unit.Nodes(Argument).FirstChild) Then TemporarySlot = "%c" & CStr(Unit.Nodes(Argument).FirstChild)
End Function

'Frees, after a call, the copy VarPtr or StrPtr (Node: an argument's whole expression) made of a value for it
'(EmitTemporaryAddress): a String's, or a Variant's or record's Strings; nothing for any other node.
Private Sub EmitTemporaryAddressDone(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  If ((Unit.Nodes(Node).Kind <> NODE_VARPTR) And (Unit.Nodes(Node).Kind <> NODE_STRPTR)) Then Exit Sub
  If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Flags <> ARGUMENT_TEMPORARY) Then Exit Sub
  If (Unit.Nodes(Node).Offset = TYPE_STRING) Then
    EmitReleaseTemp State, TemporarySlot(Unit, Node)
  ElseIf (Unit.Nodes(Node).Offset = TYPE_RECORD) Then
    AddLine State, "  notail call void " & RecordRoutine(Unit, State, ReferenceRecord(Unit, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild), "free") & _
      "(ptr %ctx, ptr %tp" & CStr(Node) & ")"
  End If
End Sub

'Tells whether an argument (its NODE_ARGUMENT) is for a ByVal String parameter of a Declare, passed as the
'address of the UTF-16 characters (the owner's decision, 2026-12-11). A ByRef one is passed as for the program's
'own procedures (the address of the variable, or of a copy's slot), and StringTakeUnits follows (EmitCall).
Private Function IsDeclareString(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Parameter As Long
  Dim Procedure As Long

  Parameter = Unit.Nodes(Argument).Link
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Flags <> TYPE_STRING) Then Exit Function
  If (Unit.Nodes(Parameter).Link = PARAMETER_BYREF) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareString = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Tells whether a procedure is a Declare that gives a String: the address of UTF-16 text, which the caller copies
'(EmitCall; the owner's choice, 2026-12-18).
Private Function IsDeclareStringValue(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Unit.Nodes(Procedure).Kind <> NODE_FUNCTION) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind <> NODE_LIBRARY) Then Exit Function
  IsDeclareStringValue = (Unit.Nodes(Unit.Nodes(Procedure).Link).Flags = TYPE_STRING)
End Function

'Tells whether a procedure is a Declare that gives a Variant (0.0.274): a String the DLL gives in it is taken by
'VariantFromDeclare after the call (EmitCall, 0.0.277).
Private Function IsDeclareVariantValue(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If (Unit.Nodes(Procedure).Kind <> NODE_FUNCTION) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind <> NODE_LIBRARY) Then Exit Function
  IsDeclareVariantValue = IsRecordValue(Unit, Unit.Nodes(Procedure).Link)
End Function

'Tells whether an argument (its NODE_ARGUMENT) for a Declare's ParamArray may hold a Currency or a Decimal, which
'VariantForDeclare makes a Double before the call (EmitCall, 0.0.277): a Currency stored into the call's Variant,
'or a copy of a Variant.
Private Function IsDeclareDoubleArgument(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  If Not IsParamArrayArgument(Unit, Argument) Then Exit Function
  If (Unit.Nodes(Argument).Size = CONVERT_VARIANT_COPY) Then
    IsDeclareDoubleArgument = True
  ElseIf (Unit.Nodes(Argument).Size = CONVERT_TO_VARIANT) Then
    IsDeclareDoubleArgument = (Unit.Nodes(Argument).Length = VARIANT_CURRENCY)
  End If
End Function

'Tells whether an argument (its NODE_ARGUMENT) goes to a Declare as a stage of the call's own (0.0.288, EmitCall): a
'ByRef String or Variant, a record with Strings, Variants or arrays, or an array. (A ByVal String from a variable,
'an element or a member is staged too, but goes as its copy's characters: IsDeclareStringByPlace.)
Private Function IsDeclareStaged(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  If IsDeclareStringByRef(Unit, Argument) Then
    IsDeclareStaged = True
  ElseIf IsDeclareVariantByRef(Unit, Argument) Then
    IsDeclareStaged = True
  ElseIf IsDeclareRecordTake(Unit, Argument) Then
    IsDeclareStaged = True
  Else
    IsDeclareStaged = IsDeclareArrayTake(Unit, Argument)
  End If
End Function

'Tells whether an argument (its NODE_ARGUMENT) is a String variable, element or member for a ByVal String of a
'Declare (also ByVal for As Any; modCheck: MarkDeclareStringPlace passes its place): the DLL gets a copy of the call's
'own and what it writes into it goes into the String after the call, as VB6 copies a ByVal String and back (0.0.288,
'EmitCall).
Private Function IsDeclareStringByPlace(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  If (Unit.Nodes(Argument).Flags <> ARGUMENT_BY_REFERENCE) Then Exit Function
  IsDeclareStringByPlace = IsDeclareString(Unit, Argument)
End Function

'Returns the IR type a ByVal String goes to a DLL as (IsDeclareStringByPlace): ptr for ByVal S given to a ByRef As
'Any (EmitArgument), else i64.
Private Function DeclareStringValueType(Unit As SourceUnit, ByVal Argument As Long) As String
  Dim Parameter As Long

  DeclareStringValueType = "i64"
  Parameter = Unit.Nodes(Argument).Link
  If ((Parameter = 0) Or (Unit.Nodes(Argument).Holder <> Parameter)) Then Exit Function
  If (Unit.Nodes(Parameter).Link <> PARAMETER_BYVAL) Then Exit Function
  If (Unit.Nodes(Unit.Nodes(Parameter).Holder).Link <> PARAMETER_BYREF) Then Exit Function
  DeclareStringValueType = "ptr"
End Function

'Tells whether an argument (its NODE_ARGUMENT) is a Variant variable or element passed itself to a ByRef Variant of a
'Declare (also As Any): the DLL gets a stage of the call's own, its String a copy (0.0.288, EmitCall).
Private Function IsDeclareVariantByRef(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Parameter As Long
  Dim Procedure As Long

  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  If (Unit.Nodes(Argument).Flags <> ARGUMENT_BY_REFERENCE) Then Exit Function
  Parameter = Unit.Nodes(Argument).Link
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Flags <> TYPE_RECORD) Then Exit Function
  If Not IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> 0) Then Exit Function
  If (Unit.Nodes(Parameter).Link = PARAMETER_BYVAL) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareVariantByRef = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Tells whether an argument (its NODE_ARGUMENT) is for a ByRef String parameter of a Declare: the DLL may point
'the stage at new text, which StringTakeUnits copies after the call (EmitCall; the owner's choice, 2026-12-18).
Private Function IsDeclareStringByRef(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Parameter As Long
  Dim Procedure As Long

  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  Parameter = Unit.Nodes(Argument).Link
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Flags <> TYPE_STRING) Then Exit Function
  If (Unit.Nodes(Parameter).Link <> PARAMETER_BYREF) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> 0) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareStringByRef = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Tells whether an argument (its NODE_ARGUMENT) is a record with Strings or dynamic arrays for a Declare (its
'parameter, or the one an As Any argument gets): its Strings go as the addresses of their UTF-16 text, and its take
'routine takes back the text the DLL pointed one at (EmitCall; the owner's choice, 2026-12-18); its arrays are
'locked during the call, then unlocked or taken over (0.0.265). Not a Variant (As Any: its bytes).
Private Function IsDeclareRecordTake(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Parameter As Long
  Dim Procedure As Long

  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  Parameter = Unit.Nodes(Argument).Link
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Flags <> TYPE_RECORD) Then Exit Function
  If IsVariantRecord(Unit, Unit.Nodes(Parameter).Record) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> 0) Then Exit Function
  If Not (RecordHasStrings(Unit, Unit.Nodes(Parameter).Record) Or RecordHasArrays(Unit, Unit.Nodes(Parameter).Record)) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareRecordTake = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Tells whether an argument (its NODE_ARGUMENT) goes to an array parameter of a Declare (0.0.270): the address of the
'array variable, the array locked during the call and taken back after it (EmitCall).
Private Function IsDeclareArrayTake(Unit As SourceUnit, ByVal Argument As Long) As Boolean
  Dim Parameter As Long
  Dim Procedure As Long

  If (Unit.Nodes(Argument).Kind <> NODE_ARGUMENT) Then Exit Function
  Parameter = Unit.Nodes(Argument).Link
  If (Parameter = 0) Then Exit Function
  If (Unit.Nodes(Parameter).Bounds <> DYNAMIC_BOUNDS) Then Exit Function
  'A ParamArray gives its arguments as values (EmitDeclareParamArray).
  If (Unit.Nodes(Parameter).Length = PASSED_AS_ARGUMENTS) Then Exit Function
  Procedure = Unit.Nodes(Parameter).Parent
  If (Procedure = 0) Then Exit Function
  If (Unit.Nodes(Procedure).LastChild = 0) Then Exit Function
  IsDeclareArrayTake = (Unit.Nodes(Unit.Nodes(Procedure).LastChild).Kind = NODE_LIBRARY)
End Function

'Returns the temporary slot that holds the String passed for a String parameter (Argument: its NODE_ARGUMENT,
'not a variable passed ByRef itself): the slot of its expression's new String, or else the argument's own,
'which holds a copy (EmitArgument).
Private Function ArgumentSlot(Unit As SourceUnit, ByVal Argument As Long) As String
  If IsNewString(Unit, Unit.Nodes(Argument).FirstChild) Then
    ArgumentSlot = "%c" & CStr(Unit.Nodes(Argument).FirstChild)
  Else
    ArgumentSlot = "%c" & CStr(Argument)
  End If
End Function

'Writes the stack check before a call of Procedure (Name: the call's %t name, Prefix: the statement's exits):
'when the callee's frame (its .frame: with the depth of the calls it makes unchecked), and Room bytes more, do
'not fit above the stack limit, the statement fails with error 28. In a procedure, the check is made only when
'the call's constant (StackEdge) says so; LLVM leaves out the others. Leaves the block of the call open.
Private Sub EmitStackCheck(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Name As String, ByVal Prefix As String, ByVal Room As Long)
  AddLine State, "  " & Name & ".sp = call ptr @llvm.frameaddress.p0(i32 0)"
  AddLine State, "  " & Name & ".at = ptrtoint ptr " & Name & ".sp to i64"
  AddLine State, "  " & Name & ".limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  " & Name & ".limit = load i64, ptr " & Name & ".limitp"
  Refer Unit, State, Procedure
  AddLine State, "  " & Name & ".frame = load i64, ptr " & FrameName(Unit, Procedure)
  If (Room > 0) Then
    AddLine State, "  " & Name & ".room = add i64 " & Name & ".limit, " & CStr(Room)
    AddLine State, "  " & Name & ".need = add i64 " & Name & ".room, " & Name & ".frame"
  Else
    AddLine State, "  " & Name & ".need = add i64 " & Name & ".limit, " & Name & ".frame"
  End If
  AddLine State, "  " & Name & ".deep = icmp ult i64 " & Name & ".at, " & Name & ".need"
  If (State.Procedure <> 0) Then
    AddLine State, "  " & Name & ".made = load i1, ptr " & StackEdge(Unit, State, Procedure, Room)
    AddLine State, "  " & Name & ".fails = and i1 " & Name & ".made, " & Name & ".deep"
    AddLine State, "  br i1 " & Name & ".fails, label %" & Prefix & ".stack, label %" & Mid$(Name, 2) & ".call"
  Else
    AddLine State, "  br i1 " & Name & ".deep, label %" & Prefix & ".stack, label %" & Mid$(Name, 2) & ".call"
  End If
  AddLine State, Mid$(Name, 2) & ".call:"
End Sub

'Returns the IR name of the i1 constant that says whether the procedure being written checks the stack before
'its calls of Procedure with Room (StackDepths writes it), noting the call the first time.
Private Function StackEdge(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Room As Long) As String
  Dim Key As String
  Dim Position As Long

  Key = " " & FrameName(Unit, Procedure) & ":" & CStr(Room) & "="
  Position = InStr(State.EdgeKeys, Key)
  If (Position > 0) Then
    Position = (Position + Len(Key))
    StackEdge = Mid$(State.EdgeKeys, Position, (InStr(Position, State.EdgeKeys, " ") - Position))
    Exit Function
  End If
  If (State.EdgeCount = UBound(State.EdgeNames)) Then
    ReDim Preserve State.EdgeCallers(1 To (State.EdgeCount * 2)) As String
    ReDim Preserve State.EdgeCallees(1 To (State.EdgeCount * 2)) As String
    ReDim Preserve State.EdgeRooms(1 To (State.EdgeCount * 2)) As Long
    ReDim Preserve State.EdgeNames(1 To (State.EdgeCount * 2)) As String
  End If
  State.EdgeCount = (State.EdgeCount + 1)
  State.EdgeCallers(State.EdgeCount) = State.ProcedureFrame
  State.EdgeCallees(State.EdgeCount) = FrameName(Unit, Procedure)
  State.EdgeRooms(State.EdgeCount) = Room
  StackEdge = Left$(State.ProcedureFrame, (Len(State.ProcedureFrame) - 6)) & ".k" & CStr(State.EdgeCount)
  State.EdgeNames(State.EdgeCount) = StackEdge
  State.EdgeKeys = State.EdgeKeys & Mid$(Key, 2) & StackEdge & " "
End Function

'Returns the IR name of the i1 constant that says whether the procedure being written checks the raising flag
'after a call where only Callees (" @a.frame @b.frame ") may have set it (StackDepths writes it: true when one
'of them may leave it set), noting it the first time.
Private Function RaiseEdge(State As EmitState, ByVal Callees As String) As String
  Dim Key As String
  Dim Position As Long

  Key = "[" & Trim$(Callees) & "]="
  Position = InStr(State.RaiseKeys, Key)
  If (Position > 0) Then
    Position = (Position + Len(Key))
    RaiseEdge = Mid$(State.RaiseKeys, Position, (InStr(Position, State.RaiseKeys, " ") - Position))
    Exit Function
  End If
  If (State.RaiseCount = UBound(State.RaiseNames)) Then
    ReDim Preserve State.RaiseCallees(1 To (State.RaiseCount * 2)) As String
    ReDim Preserve State.RaiseNames(1 To (State.RaiseCount * 2)) As String
  End If
  State.RaiseCount = (State.RaiseCount + 1)
  State.RaiseCallees(State.RaiseCount) = Callees
  RaiseEdge = Left$(State.ProcedureFrame, (Len(State.ProcedureFrame) - 6)) & ".r" & CStr(State.RaiseCount)
  State.RaiseNames(State.RaiseCount) = RaiseEdge
  State.RaiseKeys = State.RaiseKeys & Key & RaiseEdge & " "
End Function

'Notes a procedure written (Name: its .frame's IR name, Own: its allocas' bytes) for StackDepths: Writes 1 when
'StackDepths writes its .frame, 2 also @ube.main.frame (Main), 0 when the constant is written already.
Private Sub AddDepth(State As EmitState, ByVal Name As String, ByVal Own As Long, ByVal Writes As Long)
  If (State.DepthCount = UBound(State.DepthNames)) Then
    ReDim Preserve State.DepthNames(1 To (State.DepthCount * 2)) As String
    ReDim Preserve State.DepthOwn(1 To (State.DepthCount * 2)) As Long
    ReDim Preserve State.DepthSlack(1 To (State.DepthCount * 2)) As Long
    ReDim Preserve State.DepthWrite(1 To (State.DepthCount * 2)) As Long
    ReDim Preserve State.DepthRaises(1 To (State.DepthCount * 2)) As Boolean
    ReDim Preserve State.DepthFrees(1 To (State.DepthCount * 2)) As String
    ReDim Preserve State.DepthTouches(1 To (State.DepthCount * 2)) As Boolean
    ReDim Preserve State.DepthCalls(1 To (State.DepthCount * 2)) As String
  End If
  State.DepthCount = (State.DepthCount + 1)
  State.DepthNames(State.DepthCount) = Name
  State.DepthOwn(State.DepthCount) = Own
  State.DepthSlack(State.DepthCount) = StackSlack(0)
  State.DepthWrite(State.DepthCount) = Writes
  'Until EmitModuleProcedure has looked at its IR, it may leave the flag set.
  State.DepthRaises(State.DepthCount) = True
  State.DepthFrees(State.DepthCount) = " "
  'Until then (a DLL's procedure: always), it may change an array's block.
  State.DepthTouches(State.DepthCount) = True
  State.DepthCalls(State.DepthCount) = " "
End Sub

'Returns the IR name of a new i1 constant that says whether a lock of an array is taken (StackDepths writes it: true
'unless TouchDecided finds that nothing run while it is held may change an array's block), " ? " (unknown, true) until
'then.
Private Function TouchEdge(State As EmitState) As String
  If (State.TouchCount = UBound(State.TouchNames)) Then
    ReDim Preserve State.TouchCallees(1 To (State.TouchCount * 2)) As String
    ReDim Preserve State.TouchNames(1 To (State.TouchCount * 2)) As String
  End If
  State.TouchCount = (State.TouchCount + 1)
  State.TouchCallees(State.TouchCount) = " ? "
  TouchEdge = Left$(State.ProcedureFrame, (Len(State.ProcedureFrame) - 6)) & ".a" & CStr(State.TouchCount)
  State.TouchNames(State.TouchCount) = TouchEdge
End Function

'Decides the constant of a lock slot's lock (Slot, noted by EmitLock in LockFlags), as its call is about to unlock it:
'what ran since the lock was taken (the IR lines from it to now: the other arguments, the call) may change an
'array's block itself, or only through the procedures it calls (noted for StackDepths). A slot not noted: nothing.
Private Sub TouchDecided(State As EmitState, ByVal Slot As String)
  Dim Position As Long
  Dim Finish As Long
  Dim Item As Long
  Dim Line As Long
  Dim Calls As String

  Position = InStr(State.LockFlags, " " & Slot & "=")
  If (Position = 0) Then Exit Sub
  Position = (Position + Len(Slot) + 2)
  Finish = InStr(Position, State.LockFlags, "@")
  Item = CLng(Mid$(State.LockFlags, Position, (Finish - Position)))
  Position = (Finish + 1)
  Finish = InStr(Position, State.LockFlags, " ")
  Line = CLng(Mid$(State.LockFlags, Position, (Finish - Position)))
  Calls = " "
  If CallsMayTouch(State, Line, State.Count, Calls) Then
    State.TouchCallees(Item) = " ? "
  Else
    State.TouchCallees(Item) = Calls
  End If
End Sub

'Tells whether a call in the IR lines First to Finish - 1 may change the block of one of the program's arrays (a
'ReDim, Erase or array assignment, a Variant or object let go of, which may run a Class_Terminate, a DLL, which may call
'back, a record's or object's routine, a call through an address), apart from the procedures they call, whose .frame
'names go into Calls (" @a.frame "), StringFree's too (@ube.string.free). Only routines known to touch no array are
'left out: LLVM's own, Err's, division, memory, counts and the array locks themselves (0.0.288), and a Declare's call
'store with its texts: @ube.text.reset, firststage and stage copy texts, @ube.stage.bytes copies a record's numbers,
'@ube.merge.text gives a slot's text back through the routines it is given (the library's StringTakeUnits and
'StringFree, whose .frame names go into Calls too), and @ube.text.release frees what the store holds: the copies,
'the Strings the merge replaced (through that StringFree), and what only routines not left out here put there:
'Variants and objects (@ube.text.stagevariant and @ube.stage.variant, whose calls stand in the same lines and count
'on their own) and array blocks (@ube.text.defer and @ube.array.taken, which run inside the merge, discard and adopt
'routines of a record or an array parameter, @m<unit>.r<node>.merge or @m<unit>.a<node>.merge: the calls of those
'routines stand in the lines and count). A record's and an array parameter's stage and merge routines for a Declare
'(@m<unit>.r<node>.stage) are written after StackDepths decides (FinishModule), so a call of one counts as touching:
'a record's element given to a DLL still takes its lock, and so does an element of an array the same call gets whole.
Private Function CallsMayTouch(State As EmitState, ByVal First As Long, ByVal Finish As Long, ByRef Calls As String) As Boolean
  Dim Line As Long
  Dim Position As Long
  Dim Paren As Long
  Dim Callee As String

  For Line = First To (Finish - 1)
    Position = InStr(State.Lines(Line), "call ")
    Do While (Position > 0)
      Paren = InStr(Position, State.Lines(Line), "(")
      If (Paren = 0) Then Exit Do
      Callee = Mid$(State.Lines(Line), (Position + 5), (Paren - Position - 5))
      Callee = Mid$(Callee, (InStrRev(Callee, " ") + 1))
      If (Left$(Callee, 6) = "@llvm.") Then
        'LLVM's own: never.
      ElseIf ((Callee = "@ube.string.free") Or (Callee = "@ube.errtext.drop")) Then
        Callee = Mid$(State.Lines(Line), (InStrRev(State.Lines(Line), "ptr @") + 4))
        Callee = Left$(Callee, (InStr(Callee & ")", ")") - 1))
        If (InStr(Calls, " " & Callee & ".frame ") = 0) Then Calls = Calls & Callee & ".frame "
      ElseIf ((Left$(Callee, 13) = "@ube.seterror") Or (Callee = "@ube.divide") Or (Callee = "@ube.divide128") Or (Left$(Callee, 10) = "@ube.heap.") Or _
          (Callee = "@ube.lasterror.record") Or (Callee = "@ube.raised.record") Or (Callee = "@ube.obj.addref") Or _
          (Callee = "@ube.array.lockif") Or (Callee = "@ube.array.unlock") Or (Callee = "@ube.array.fits") Or (Left$(Callee, 13) = "@ube.long128.") Or _
          (Left$(Callee, 14) = "@ube.currency.") Or (Left$(Callee, 10) = "@ube.lock.")) Then
        'Touches no array.
      ElseIf ((Callee = "@ube.text.reset") Or (Callee = "@ube.text.firststage") Or (Callee = "@ube.text.stage") Or _
          (Callee = "@ube.stage.bytes") Or (Callee = "@ube.text.release")) Then
        'Touches no array (above).
      ElseIf (Callee = "@ube.merge.text") Then
        NoteRoutinesGiven State.Lines(Line), Paren, Calls
      ElseIf IsProcedureName(Callee) Then
        If (InStr(Calls, " " & Callee & ".frame ") = 0) Then Calls = Calls & Callee & ".frame "
      Else
        CallsMayTouch = True
        Exit Function
      End If
      Position = InStr(Paren, State.Lines(Line), "call ")
    Loop
  Next Line
End Function

'Notes in Calls (" @a.frame ") the .frame names of the procedures whose addresses a call's arguments give (" ptr
'@m<unit>.p<node>"), from Paren (the call's opening parenthesis) on: the routines @ube.merge.text runs.
Private Sub NoteRoutinesGiven(ByVal Text As String, ByVal Paren As Long, ByRef Calls As String)
  Dim Position As Long
  Dim Finish As Long
  Dim Name As String

  Position = InStr(Paren, Text, "ptr @")
  Do While (Position > 0)
    Position = (Position + 4)
    Finish = Position
    Do While (Finish <= Len(Text))
      If ((Mid$(Text, Finish, 1) = ",") Or (Mid$(Text, Finish, 1) = ")") Or (Mid$(Text, Finish, 1) = " ")) Then Exit Do
      Finish = (Finish + 1)
    Loop
    Name = Mid$(Text, Position, (Finish - Position))
    If IsProcedureName(Name) Then
      If (InStr(Calls, " " & Name & ".frame ") = 0) Then Calls = Calls & Name & ".frame "
    End If
    Position = InStr(Finish, Text, "ptr @")
  Loop
End Sub

'Tells whether a call in the IR lines First to Finish - 1 may leave the raising flag set, apart from the
'procedures they call, whose .frame names go into Frees (" @a.frame "): StringFree, which @ube.string.free calls
'with no check after it, and, when AfterCall (the lines between a call and its check, EmitCall), every
'procedure called; elsewhere a check follows every call of a procedure. LLVM's own routines, and those of UBE's
'that never set the flag or put it back as it was (arrays, a Declare's call store, division, memory, DLLs, an
'object's count, its release with its Class_Terminate, Err and LastError's: they were missing from this list in
'0.0.220, which kept a check after every call and made the compiler 15% bigger), do not; every other call may (a
'record's routines, New, a call through an address). @ube.errtext.drop frees with the StringFree it is given, as
'@ube.string.free does.
Private Function CallsMayRaise(State As EmitState, ByVal First As Long, ByVal Finish As Long, ByVal AfterCall As Boolean, ByRef Frees As String) As Boolean
  Dim Line As Long
  Dim Position As Long
  Dim Paren As Long
  Dim Callee As String

  For Line = First To (Finish - 1)
    Position = InStr(State.Lines(Line), "call ")
    Do While (Position > 0)
      Paren = InStr(Position, State.Lines(Line), "(")
      If (Paren = 0) Then Exit Do
      Callee = Mid$(State.Lines(Line), (Position + 5), (Paren - Position - 5))
      Callee = Mid$(Callee, (InStrRev(Callee, " ") + 1))
      If (Left$(Callee, 6) = "@llvm.") Then
        'LLVM's own: never.
      ElseIf ((Callee = "@ube.string.free") Or (Callee = "@ube.errtext.drop")) Then
        Callee = Mid$(State.Lines(Line), (InStrRev(State.Lines(Line), "ptr @") + 4))
        Callee = Left$(Callee, (InStr(Callee & ")", ")") - 1))
        If (InStr(Frees, " " & Callee & ".frame ") = 0) Then Frees = Frees & Callee & ".frame "
      ElseIf ((Left$(Callee, 11) = "@ube.array.") Or (Left$(Callee, 10) = "@ube.text.") Or (Callee = "@ube.divide") Or (Callee = "@ube.divide128") Or(Left$(Callee, 10) = "@ube.heap.") Or (Left$(Callee, 13) = "@ube.library.") Or (Callee = "@ube.obj.addref") Or (Callee = "@ube.obj.release") Or (Left$(Callee, 13) = "@ube.seterror") Or (Callee = "@ube.lasterror.record") Or (Callee = "@ube.raised.record")) Then
        'Never sets it, or puts it back as it was (@ube.seterror and @ube.seterror.record set Err, not the
        'raising flag; @ube.lasterror.record copies Err; @ube.raised.record clears the flag).
      ElseIf IsProcedureName(Callee) Then
        If AfterCall Then
          If (InStr(Frees, " " & Callee & ".frame ") = 0) Then Frees = Frees & Callee & ".frame "
        End If
      Else
        CallsMayRaise = True
        Exit Function
      End If
      Position = InStr(Paren, State.Lines(Line), "call ")
    Loop
  Next Line
End Function

'Tells whether an IR name is a procedure's (ProcedureName: @m<unit>.p<node>, or a late caller's @m<unit>.l.p<node>).
Private Function IsProcedureName(ByVal Name As String) As Boolean
  Dim Position As Long

  If (Left$(Name, 2) <> "@m") Then Exit Function
  Position = 3
  If Not IsDigitsAt(Name, Position) Then Exit Function
  If (Mid$(Name, Position, 3) = ".l.") Then Position = (Position + 2)
  If (Mid$(Name, Position, 2) <> ".p") Then Exit Function
  Position = (Position + 2)
  If Not IsDigitsAt(Name, Position) Then Exit Function
  IsProcedureName = (Position > Len(Name))
End Function

'Tells whether one or more digits start at Position in Text, and moves Position past them.
Private Function IsDigitsAt(ByVal Text As String, ByRef Position As Long) As Boolean
  Do While (Position <= Len(Text))
    If ((Mid$(Text, Position, 1) < "0") Or (Mid$(Text, Position, 1) > "9")) Then Exit Do
    Position = (Position + 1)
    IsDigitsAt = True
  Loop
End Function

'Returns the bytes LLVM may add to the allocas of a procedure of Lines lines of IR (saved registers, spills,
'the return address and the room for its calls' arguments), which UBE's count of its frame leaves out.
Private Function StackSlack(ByVal Lines As Long) As Long
  If (Lines > STACK_COVERED) Then Lines = STACK_COVERED
  StackSlack = (STACK_SLACK + (Lines \ STACK_SLACK_LINES))
End Function

'Works out each procedure's .frame and which calls check the stack (owner, 2026-12-14: one check may cover a
'procedure's whole depth), and writes their constants into the modules' IR. The calls noted (StackEdge) make
'a graph; its strongly connected parts (Tarjan's method, without recursion) are the cycles of calls. Each
'part is done after all those it calls, and a procedure's .frame is its own allocas plus the deepest of its
'calls that go unchecked: a call of a procedure outside its part whose depth (the room, the callee's
'StackSlack and .frame) is at most STACK_COVERED. Every other call keeps its check, so every cycle has one,
'and a check covers all the calls below it that have none. StringFree is called without a check, in the spare
'below the limit (EmitFree), so its calls go unchecked only up to LIBRARY_STACK. A call of a procedure not
'noted here keeps its check.
Private Sub StackDepths(States() As EmitState, ByVal Count As Long)
  Dim Names() As String
  Dim Own() As Long
  Dim Slack() As Long
  Dim Limit() As Long
  Dim Depth() As Long
  Dim Part() As Long
  Dim Number() As Long
  Dim Low() As Long
  Dim OnStack() As Boolean
  Dim Stack() As Long
  Dim CallNode() As Long
  Dim CallNext() As Long
  Dim Keys() As Long
  Dim Callers() As Long
  Dim Callees() As Long
  Dim Rooms() As Long
  Dim Made() As Boolean
  Dim First() As Long
  Dim Order() As Long
  Dim Total As Long
  Dim Edges As Long
  Dim Size As Long
  Dim Index As Long
  Dim Item As Long
  Dim Edge As Long
  Dim Counter As Long
  Dim Parts As Long
  Dim Top As Long
  Dim Bottom As Long
  Dim CallTop As Long
  Dim Start As Long
  Dim Member As Long
  Dim Callee As Long
  Dim Cost As Long
  Dim Position As Long
  Dim Raises() As Boolean
  Dim Frees() As String
  Dim Touches() As Boolean
  Dim Changed As Boolean

  For Index = 1 To Count
    Total = (Total + States(Index).DepthCount)
    Edges = (Edges + States(Index).EdgeCount)
  Next Index
  If (Total = 0) Then
    For Index = 1 To Count
      For Item = 1 To States(Index).TouchCount
        AddLine States(Index), States(Index).TouchNames(Item) & " = internal constant i1 true"
      Next Item
    Next Index
    Exit Sub
  End If
  'The procedures, numbered from 1 in the modules' order, in a table by name (open addressing, at most half full).
  ReDim Names(1 To Total) As String
  ReDim Own(1 To Total) As Long
  ReDim Slack(1 To Total) As Long
  ReDim Limit(1 To Total) As Long
  Size = 64
  Do While (Size < (Total * 2&))
    Size = (Size * 2&)
  Loop
  ReDim Keys(0 To (Size - 1)) As Long
  Total = 0
  For Index = 1 To Count
    For Item = 1 To States(Index).DepthCount
      Total = (Total + 1)
      Names(Total) = States(Index).DepthNames(Item)
      Own(Total) = States(Index).DepthOwn(Item)
      Slack(Total) = States(Index).DepthSlack(Item)
      Limit(Total) = STACK_COVERED
      Start = (HashOf(Names(Total)) And (Size - 1))
      Do While (Keys(Start) <> 0)
        Start = ((Start + 1) And (Size - 1))
      Loop
      Keys(Start) = Total
    Next Item
  Next Index
  For Index = 1 To Count
    If (Len(States(Index).FreeName) > 0) Then
      Member = DepthNumber(Names, Keys, Size, States(Index).FreeName & ".frame")
      If (Member <> 0) Then Limit(Member) = LIBRARY_STACK
    End If
  Next Index
  'The calls, by caller (First(p) to First(p + 1) - 1 in Order); a callee not noted is 0.
  ReDim Callers(1 To (Edges + 1)) As Long
  ReDim Callees(1 To (Edges + 1)) As Long
  ReDim Rooms(1 To (Edges + 1)) As Long
  ReDim Made(1 To (Edges + 1)) As Boolean
  ReDim First(1 To (Total + 1)) As Long
  ReDim Order(1 To (Edges + 1)) As Long
  Edge = 0
  For Index = 1 To Count
    For Item = 1 To States(Index).EdgeCount
      Edge = (Edge + 1)
      Callers(Edge) = DepthNumber(Names, Keys, Size, States(Index).EdgeCallers(Item))
      Callees(Edge) = DepthNumber(Names, Keys, Size, States(Index).EdgeCallees(Item))
      Rooms(Edge) = States(Index).EdgeRooms(Item)
      Made(Edge) = True
      If (Callers(Edge) <> 0) Then First(Callers(Edge)) = (First(Callers(Edge)) + 1)
    Next Item
  Next Index
  'First(p) counts p's calls; it becomes where they start, then each call is placed.
  Start = 1
  For Member = 1 To Total
    Item = First(Member)
    First(Member) = Start
    Start = (Start + Item)
  Next Member
  First(Total + 1) = Start
  ReDim CallNext(1 To (Total + 1)) As Long
  For Member = 1 To Total
    CallNext(Member) = First(Member)
  Next Member
  For Edge = 1 To Edges
    If (Callers(Edge) <> 0) Then
      Order(CallNext(Callers(Edge))) = Edge
      CallNext(Callers(Edge)) = (CallNext(Callers(Edge)) + 1)
    End If
  Next Edge
  'Tarjan's method: a part is complete when its first procedure is done, after every part it calls.
  ReDim Depth(1 To Total) As Long
  ReDim Part(1 To Total) As Long
  ReDim Number(1 To Total) As Long
  ReDim Low(1 To Total) As Long
  ReDim OnStack(1 To Total) As Boolean
  ReDim Stack(1 To Total) As Long
  ReDim CallNode(1 To Total) As Long
  ReDim CallNext(1 To Total) As Long
  For Start = 1 To Total
    If (Number(Start) = 0) Then
      Counter = (Counter + 1)
      Number(Start) = Counter
      Low(Start) = Counter
      Top = (Top + 1)
      Stack(Top) = Start
      OnStack(Start) = True
      CallTop = 1
      CallNode(1) = Start
      CallNext(1) = First(Start)
      Do While (CallTop > 0)
        Member = CallNode(CallTop)
        If (CallNext(CallTop) < First(Member + 1)) Then
          Callee = Callees(Order(CallNext(CallTop)))
          CallNext(CallTop) = (CallNext(CallTop) + 1)
          If (Callee <> 0) Then
            If (Number(Callee) = 0) Then
              Counter = (Counter + 1)
              Number(Callee) = Counter
              Low(Callee) = Counter
              Top = (Top + 1)
              Stack(Top) = Callee
              OnStack(Callee) = True
              CallTop = (CallTop + 1)
              CallNode(CallTop) = Callee
              CallNext(CallTop) = First(Callee)
            ElseIf OnStack(Callee) Then
              If (Number(Callee) < Low(Member)) Then Low(Member) = Number(Callee)
            End If
          End If
        Else
          If (Low(Member) = Number(Member)) Then
            'A part: the procedures on the stack down to Member.
            Parts = (Parts + 1)
            Bottom = Top
            Do While (Stack(Bottom) <> Member)
              Bottom = (Bottom - 1)
            Loop
            For Item = Bottom To Top
              Part(Stack(Item)) = Parts
              OnStack(Stack(Item)) = False
            Next Item
            For Item = Bottom To Top
              Index = Stack(Item)
              Depth(Index) = Own(Index)
              For Position = First(Index) To (First(Index + 1) - 1)
                Edge = Order(Position)
                Callee = Callees(Edge)
                If (Callee <> 0) Then
                  If (Part(Callee) <> Parts) Then
                    Cost = (Rooms(Edge) + Slack(Callee) + Depth(Callee))
                    If (Cost <= Limit(Index)) Then
                      Made(Edge) = False
                      If ((Own(Index) + Cost) > Depth(Index)) Then Depth(Index) = (Own(Index) + Cost)
                    End If
                  End If
                End If
              Next Position
            Next Item
            Top = (Bottom - 1)
          End If
          CallTop = (CallTop - 1)
          If (CallTop > 0) Then
            If (Low(Member) < Low(CallNode(CallTop))) Then Low(CallNode(CallTop)) = Low(Member)
          End If
        End If
      Loop
    End If
  Next Start
  'Which procedures may return with the raising flag set: those that may themselves, and those that call one
  'that may without a check after it (DepthFrees), until nothing changes; a procedure not noted may.
  ReDim Raises(1 To Total) As Boolean
  ReDim Frees(1 To Total) As String
  Member = 0
  For Index = 1 To Count
    For Item = 1 To States(Index).DepthCount
      Member = (Member + 1)
      Raises(Member) = States(Index).DepthRaises(Item)
      Frees(Member) = States(Index).DepthFrees(Item)
    Next Item
  Next Index
  Do
    Changed = False
    For Member = 1 To Total
      If Not Raises(Member) Then
        If AnyRaises(Names, Keys, Size, Raises, Frees(Member)) Then
          Raises(Member) = True
          Changed = True
        End If
      End If
    Next Member
  Loop While Changed
  'Which procedures may change an array's block (0.0.288): those whose own IR may, and those that call one that may,
  'until nothing changes; a procedure not noted may.
  ReDim Touches(1 To Total) As Boolean
  Member = 0
  For Index = 1 To Count
    For Item = 1 To States(Index).DepthCount
      Member = (Member + 1)
      Touches(Member) = States(Index).DepthTouches(Item)
      Frees(Member) = States(Index).DepthCalls(Item)
      If (Frees(Member) = DLL_CALLS) Then
        Frees(Member) = " "
        Touches(Member) = (CallbackNames <> " ")
      End If
    Next Item
  Next Index
  Do
    Changed = False
    For Member = 1 To Total
      If Not Touches(Member) Then
        If AnyRaises(Names, Keys, Size, Touches, Frees(Member)) Then
          Touches(Member) = True
          Changed = True
        End If
      End If
    Next Member
  Loop While Changed
  'The constants, each in the module of its procedure.
  Total = 0
  Edge = 0
  For Index = 1 To Count
    For Item = 1 To States(Index).DepthCount
      Total = (Total + 1)
      If (States(Index).DepthWrite(Item) > 0) Then AddLine States(Index), Names(Total) & " = internal constant i64 " & CStr(Depth(Total))
      If (States(Index).DepthWrite(Item) = 2) Then AddLine States(Index), "@ube.main.frame = constant i64 " & CStr(Depth(Total))
    Next Item
    For Item = 1 To States(Index).EdgeCount
      Edge = (Edge + 1)
      If Made(Edge) Then
        AddLine States(Index), States(Index).EdgeNames(Item) & " = internal constant i1 true"
      Else
        AddLine States(Index), States(Index).EdgeNames(Item) & " = internal constant i1 false"
      End If
    Next Item
    For Item = 1 To States(Index).RaiseCount
      If AnyRaises(Names, Keys, Size, Raises, States(Index).RaiseCallees(Item)) Then
        AddLine States(Index), States(Index).RaiseNames(Item) & " = internal constant i1 true"
      Else
        AddLine States(Index), States(Index).RaiseNames(Item) & " = internal constant i1 false"
      End If
    Next Item
    For Item = 1 To States(Index).TouchCount
      If AnyRaises(Names, Keys, Size, Touches, States(Index).TouchCallees(Item)) Then
        AddLine States(Index), States(Index).TouchNames(Item) & " = internal constant i1 true"
      Else
        AddLine States(Index), States(Index).TouchNames(Item) & " = internal constant i1 false"
      End If
    Next Item
  Next Index
End Sub

'Tells whether one of the procedures in List (" @a.frame @b.frame ", StackDepths' names) may return with the
'raising flag set (Raises), or is not in the table.
Private Function AnyRaises(Names() As String, Keys() As Long, ByVal Size As Long, Raises() As Boolean, ByVal List As String) As Boolean
  Dim Start As Long
  Dim Finish As Long
  Dim Member As Long

  Start = 2
  Do While (Start <= Len(List))
    Finish = InStr(Start, List, " ")
    If (Finish = 0) Then Finish = (Len(List) + 1)
    If (Finish > Start) Then
      Member = DepthNumber(Names, Keys, Size, Mid$(List, Start, (Finish - Start)))
      If (Member = 0) Then
        AnyRaises = True
        Exit Function
      End If
      If Raises(Member) Then
        AnyRaises = True
        Exit Function
      End If
    End If
    Start = (Finish + 1)
  Loop
End Function

'Returns the number of the procedure whose .frame is named Name in StackDepths' table, else 0.
Private Function DepthNumber(Names() As String, Keys() As Long, ByVal Size As Long, ByVal Name As String) As Long
  Dim Slot As Long

  Slot = (HashOf(Name) And (Size - 1))
  Do While (Keys(Slot) <> 0)
    If (StrComp(Names(Keys(Slot)), Name, vbBinaryCompare) = 0) Then
      DepthNumber = Keys(Slot)
      Exit Function
    End If
    Slot = ((Slot + 1) And (Size - 1))
  Loop
End Function

'Writes the check after a call (Name: the call's %t name): a callee that left by Err.Raise makes the
'statement fail here (Prefix.raised). Callees (" @a.frame @b.frame ", from a procedure being written): the
'.frame names of the procedures that alone may have set the flag since the last check; the check is made only
'when one of them may (its constant, RaiseEdge), and LLVM leaves out the others. Leaves the block after the
'call open.
Private Sub EmitRaisedCheck(State As EmitState, ByVal Name As String, ByVal Prefix As String, ByVal Callees As String)
  AddLine State, "  " & Name & ".raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  " & Name & ".raising = load i8, ptr " & Name & ".raisingp"
  If ((State.Procedure <> 0) And (Len(Callees) > 0)) Then
    AddLine State, "  " & Name & ".set = icmp ne i8 " & Name & ".raising, 0"
    AddLine State, "  " & Name & ".may = load i1, ptr " & RaiseEdge(State, Callees)
    AddLine State, "  " & Name & ".raised = and i1 " & Name & ".may, " & Name & ".set"
  Else
    AddLine State, "  " & Name & ".raised = icmp ne i8 " & Name & ".raising, 0"
  End If
  AddLine State, "  br i1 " & Name & ".raised, label %" & Prefix & ".raised, label %" & Mid$(Name, 2) & ".back"
  AddLine State, Mid$(Name, 2) & ".back:"
  If State.RecordsErrors Then
    If Not CalleesRecorded(State, Callees) Then
      If (InStr(State.Unrecorded, " " & Prefix & " ") = 0) Then State.Unrecorded = State.Unrecorded & Prefix & " "
    End If
  End If
End Sub

'Tells whether LastError has taken every error that the callees of a raised check (Callees: " @a.frame ... ",
'from EmitRaisedCheck; "" when any routine may have raised) can raise: only the program's own procedures
'(@m<unit>.p<node>.frame with unit before the library's), which record an Err.Raise where it is raised. A
'library procedure, a late caller (@m<unit>.l.p...: it may reach the library's classes) or an unknown routine
'raises errors that LastError takes in the raised exit.
Private Function CalleesRecorded(State As EmitState, ByVal Callees As String) As Boolean
  Dim Position As Long
  Dim Module As Long
  Dim Digits As Long

  Position = 1
  Do
    Do While (Mid$(Callees, Position, 1) = " ")
      Position = (Position + 1)
    Loop
    If (Position > Len(Callees)) Then Exit Do
    If (Mid$(Callees, Position, 2) <> "@m") Then Exit Function
    Position = (Position + 2)
    Module = 0
    Digits = 0
    Do While ((Mid$(Callees, Position, 1) >= "0") And (Mid$(Callees, Position, 1) <= "9"))
      Module = ((Module * 10) + (Asc(Mid$(Callees, Position, 1)) - 48))
      Digits = (Digits + 1)
      Position = (Position + 1)
    Loop
    If (Digits = 0) Then Exit Function
    If (Mid$(Callees, Position, 2) <> ".p") Then Exit Function
    If ((State.FirstLibrary > 0) And (Module >= State.FirstLibrary)) Then Exit Function
    CalleesRecorded = True
    Position = InStr(Position, Callees, " ")
    If (Position = 0) Then Exit Do
  Loop
End Function

'Writes a call of one of the library's String routines (Name: lower case, such as "stringcopy",
'std-lib\Strings.bas) as part of the statement whose exits are named Prefix, with the stack check and the
'check for Err.Raise of any call. The stack check makes room for the routine's own calls too (LIBRARY_STACK):
'without it, one of them could fail its check deep inside, where the routine sees only no memory and reports
'error 7 instead of 28 (found 2026-12-09). Arguments are its IR arguments ("i64 %a, i64 %b"). Returns the IR value it
'gives, in the routine's own type (i64 for a String or a LongLong, i32 for a Long). The checks made sure the
'library has them (RequireStrings).
Private Function EmitStringCall(Unit As SourceUnit, State As EmitState, ByVal Name As String, ByVal Arguments As String, ByVal Prefix As String) As String
  EmitStringCall = EmitLibraryCall(Unit, State, "strings", Name, Arguments, Prefix)
End Function

'Writes a call of a routine (Name, lower case) of a library module (ModuleName, lower case, such as "dates"), as
'EmitStringCall does, and returns the IR value it gives.
Private Function EmitLibraryCall(Unit As SourceUnit, State As EmitState, ByVal ModuleName As String, ByVal Name As String, ByVal Arguments As String, ByVal Prefix As String) As String
  Dim Procedure As Long
  Dim Temp As String

  Procedure = FindLibraryProcedure(Unit, ModuleName, Name)
  Temp = NewTemp(State)
  EmitStackCheck Unit, State, Procedure, Temp, Prefix, LIBRARY_STACK
  If (ReturnType(Unit, Procedure) = "void") Then
    'A Sub gives nothing (Temp still names the call's checks).
    AddLine State, "  notail call void " & CalledName(Unit, State, Procedure, False) & "(ptr %ctx, " & Arguments & ")"
  Else
    AddLine State, "  " & Temp & " = notail call " & ReturnType(Unit, Procedure) & " " & CalledName(Unit, State, Procedure, False) & "(ptr %ctx, " & Arguments & ")"
  End If
  EmitLibraryCall = Temp
  EmitRaisedCheck State, Temp, Prefix, " " & FrameName(Unit, Procedure) & " "
End Function

'Makes a slot for a temporary String (Name: %c<node>, maybe with .l or .r), and adds it to the slots of the
'expression being written (freed by its error exits). Its alloca is in the entry block; it is emptied at the
'start of the statement being written (StatementLine), or in the entry block outside a statement. A slot is
'empty again after every use and every error exit, so emptying it where its statement starts changes nothing
'but LLVM's time. A slot used again from another statement is emptied in the entry block too, as before.
Private Sub AddTempSlot(State As EmitState, ByVal Name As String)
  If (InStr(State.SlotsMade, " " & Name & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Name & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Name & " = alloca i64"
    AddFrame State, 16
    If (State.StatementLine <> 0) Then
      If (Len(State.StatementInits) > 0) Then State.StatementInits = State.StatementInits & vbLf
      State.StatementInits = State.StatementInits & "  store i64 0, ptr " & Name
    Else
      State.EntryAllocas = State.EntryAllocas & vbLf & "  store i64 0, ptr " & Name
    End If
    State.SlotStatements = State.SlotStatements & Name & "@" & CStr(State.StatementLine) & " "
  ElseIf (InStr(State.SlotStatements, " " & Name & "@" & CStr(State.StatementLine) & " ") = 0) Then
    If (InStr(State.SlotStatements, " " & Name & "@0 ") = 0) Then
      State.EntryAllocas = State.EntryAllocas & vbLf & "  store i64 0, ptr " & Name
      State.SlotStatements = State.SlotStatements & Name & "@0 "
    End If
  End If
  State.TempSlots = State.TempSlots & " " & Name
End Sub

'Notes the label line of the statement that starts (the last line written), for the stores that empty its
'temporary slots (AddTempSlot); the statement before gets its stores first. They go into the label's own line,
'so the count of lines, which StackSlack reads, stays as it was.
Private Sub StartStatementInits(State As EmitState)
  FlushStatementInits State
  State.StatementLine = (State.Count - 1)
End Sub

'Writes the stores that empty the slots of the statement just written after its label, and ends the
'statement: slots made after this, outside a statement, are emptied in the entry block.
Private Sub FlushStatementInits(State As EmitState)
  If ((State.StatementLine <> 0) And (Len(State.StatementInits) > 0)) Then
    State.Lines(State.StatementLine) = State.Lines(State.StatementLine) & vbLf & State.StatementInits
  End If
  State.StatementLine = 0
  State.StatementInits = ""
End Sub

'Frees the temporary String in a slot (none when it is 0) and empties the slot, without the checks of a
'statement (EmitFree). The Text of a call's own Variant (%v<node>.t) is freed only when the Variant holds no
'Long128, whose high bits are there (VARIANT_LONG128); those stay.
Private Sub EmitReleaseTemp(State As EmitState, ByVal Name As String)
  Dim Temp As String

  Temp = NewTemp(State)
  AddLine State, "  " & Temp & " = load i64, ptr " & Name
  If ((Left$(Name, 2) = "%v") And (Right$(Name, 2) = ".t")) Then
    AddLine State, "  " & Temp & ".kind = load i16, ptr " & Left$(Name, (Len(Name) - 2))
    AddLine State, "  " & Temp & ".wide = icmp eq i16 " & Temp & ".kind, " & CStr(VARIANT_LONG128)
    AddLine State, "  " & Temp & ".text = select i1 " & Temp & ".wide, i64 0, i64 " & Temp
    AddLine State, "  " & Temp & ".kept = select i1 " & Temp & ".wide, i64 " & Temp & ", i64 0"
    EmitFree State, Temp & ".text"
    AddLine State, "  store i64 " & Temp & ".kept, ptr " & Name
    Exit Sub
  End If
  EmitFree State, Temp
  AddLine State, "  store i64 0, ptr " & Name
End Sub

'Writes a call of the library's StringFree (State.FreeName, set before) for a String (Value: its i64) where no
'statement's checks follow: on an exit, at a procedure's end, for the String a variable had. Freeing must not
'fail, also at the stack's limit, where StringFree's own calls would fail their stack check (error 28,
'leaving the memory and the raising flag behind; found 2026-12-09 with a String in each of 800000 calls). So
'for the call the limit is lowered by LIBRARY_STACK bytes, into the spare kept below it (modBuild), and then
'put back.
Private Sub EmitFree(State As EmitState, ByVal Value As String)
  AddLine State, "  notail call void @ube.string.free(ptr %ctx, i64 " & Value & ", ptr " & State.FreeName & ")"
End Sub

'Returns the value of a String variable or element that is read (Node; Loaded: the i64 read from it): as it
'is, or, when a call may change it before its value is used (READ_COPIED), a copy of its own in the node's
'temporary slot (%c<node>), freed like any new String.
Private Function EmitStringRead(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Loaded As String, ByVal Prefix As String) As String
  Dim Slot As String

  If Not IsNewString(Unit, Node) Then
    EmitStringRead = Loaded
    Exit Function
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Slot = "%c" & CStr(Node)
  AddTempSlot State, Slot
  EmitStringRead = EmitStringCall(Unit, State, "stringcopy", "i64 " & Loaded, Prefix)
  AddLine State, "  store i64 " & EmitStringRead & ", ptr " & Slot
End Function

'Returns a number stored into a variable of type TypeCode from a String (Node: the String's expression node,
'worked out; CONVERT_TO_NUMBER): the library reads it (StringToWhole, StringToBoolean for a Boolean, which raise
'error 13 or 6), its temporary String is freed, and the value is carried as TypeCode's whole numbers are
'(CarryOfType: 64 bits, StringToLong128 a Long128's 128 bits) for the store's own range check. A Single, Double or
'Date is read as one (StringToSingle, StringToDouble, Dates.StringToDate) and stays a float or double.
Private Function EmitStringAsNumber(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal TypeCode As Long, ByVal Prefix As String) As String
  Dim Value As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  If IsFloatType(TypeCode) Then
    If (TypeCode = TYPE_SINGLE) Then
      Value = EmitStringCall(Unit, State, "stringtosingle", "i64 " & State.Values(Node), Prefix)
    ElseIf (TypeCode = TYPE_DATE) Then
      Value = EmitLibraryCall(Unit, State, "dates", "stringtodate", "i64 " & State.Values(Node), Prefix)
    Else
      Value = EmitStringCall(Unit, State, "stringtodouble", "i64 " & State.Values(Node), Prefix)
    End If
    ReleaseNodeTemp Unit, State, Node
    EmitStringAsNumber = Value
    Exit Function
  End If
  If (TypeCode = TYPE_BOOLEAN) Then
    Value = EmitStringCall(Unit, State, "stringtoboolean", "i64 " & State.Values(Node), Prefix)
    AddLine State, "  " & Value & ".wide = sext i32 " & Value & " to i64"
    Value = Value & ".wide"
  ElseIf (TypeCode = TYPE_CURRENCY) Then
    'Its whole number of 1/10000ths.
    Value = EmitStringCall(Unit, State, "stringtocurrency", "i64 " & State.Values(Node), Prefix)
  ElseIf (TypeCode = TYPE_LONG128) Then
    Value = EmitStringCall(Unit, State, "stringtolong128", "i64 " & State.Values(Node), Prefix)
  Else
    Value = EmitStringCall(Unit, State, "stringtowhole", "i64 " & State.Values(Node), Prefix)
  End If
  ReleaseNodeTemp Unit, State, Node
  EmitStringAsNumber = Value
End Function

'Tells whether a number node's value becomes text as it is (EmitFloatAsString): a Single, Double, Currency or
'Long128.
Private Function IsKeptAsText(Unit As SourceUnit, ByVal Node As Long) As Boolean
  IsKeptAsText = (IsFloatType(Unit.Nodes(Node).Numeric) Or (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Or (Unit.Nodes(Node).Numeric = TYPE_LONG128))
End Function

'Returns a new String made of a Single, Double, Currency or Long128 (Node: its expression node, worked out, kept
'as it is: the checks set its Wanted to its Numeric): the library's StringFromSingle, StringFromDouble,
'StringFromCurrency (VB6's CStr, always with a point) or StringFromLong128, or Dates.StringFromDate (an ISO
'date, LANGUAGE.md).
Private Function EmitFloatAsString(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String) As String
  Dim Name As String

  If (Unit.Nodes(Node).Numeric = TYPE_LONG128) Then
    EmitFloatAsString = EmitStringCall(Unit, State, "stringfromlong128", "i128 " & State.Values(Node), Prefix)
  ElseIf (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Then
    EmitFloatAsString = EmitStringCall(Unit, State, "stringfromcurrency", "i64 " & State.Values(Node), Prefix)
  ElseIf (Unit.Nodes(Node).Numeric = TYPE_SINGLE) Then
    EmitFloatAsString = EmitStringCall(Unit, State, "stringfromsingle", "float " & State.Values(Node), Prefix)
  ElseIf (Unit.Nodes(Node).Numeric = TYPE_DATE) Then
    EmitFloatAsString = EmitLibraryCall(Unit, State, "dates", "stringfromdate", "double " & State.Values(Node), Prefix)
  Else
    EmitFloatAsString = EmitStringCall(Unit, State, "stringfromdouble", "double " & State.Values(Node), Prefix)
  End If
End Function

'Returns a new String made of a number stored into a String (Node: the number's expression node, worked out;
'CONVERT_TO_STRING): its decimal digits (StringFromWhole; beyond a LongLong error 6), a Single's or Double's
'text (EmitFloatAsString), or "True" or "False" for a Boolean (IsBoolean; a copy of the module's constant). It
'is kept in Slot (a temporary slot) until the store takes it.
Private Function EmitNumberAsString(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal IsBoolean As Boolean, ByVal Slot As String, ByVal Prefix As String) As String
  Dim Name As String
  Dim Value As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Name = NewTemp(State)
  AddTempSlot State, Slot
  If IsBoolean Then
    AddLine State, "  " & Name & ".t = getelementptr i8, ptr " & BooleanStringName(Unit, True) & ", i64 8"
    AddLine State, "  " & Name & ".f = getelementptr i8, ptr " & BooleanStringName(Unit, False) & ", i64 8"
    AddLine State, "  " & Name & ".true = icmp ne " & CarryOf(Unit, Node) & " " & State.Values(Node) & ", 0"
    AddLine State, "  " & Name & ".p = select i1 " & Name & ".true, ptr " & Name & ".t, ptr " & Name & ".f"
    AddLine State, "  " & Name & " = ptrtoint ptr " & Name & ".p to i64"
    Value = EmitStringCall(Unit, State, "stringcopy", "i64 " & Name, Prefix)
  ElseIf IsKeptAsText(Unit, Node) Then
    Value = EmitFloatAsString(Unit, State, Node, Prefix)
  Else
    AddLine State, "  br i1 " & EmitFitsTest(State, Name, State.Values(Node), CarryOf(Unit, Node), TYPE_LONGLONG) & ", label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".ok:"
    EmitCutTo State, Name & ".n", State.Values(Node), CarryOf(Unit, Node), 64
    Value = EmitStringCall(Unit, State, "stringfromwhole", "i64 " & Name & ".n", Prefix)
  End If
  AddLine State, "  store i64 " & Value & ", ptr " & Slot
  EmitNumberAsString = Value
End Function

'Returns the String a store takes (Value: the value's top node, worked out; Holder: the statement or argument
'whose Size says a number or a Boolean becomes a String): a String of its own. A number or a Boolean becomes a
'new String (any store converts, owner 2026-12-09); a joined String or a string function's is new already and
'is taken out of its slot; any other String is copied (it may be the target's own value: S = S).
Private Function OwnedString(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Value As Long, ByVal Prefix As String) As String
  If ((Unit.Nodes(Holder).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Holder).Size = CONVERT_BOOLEAN_TO_STRING)) Then
    OwnedString = EmitNumberAsString(Unit, State, Value, (Unit.Nodes(Holder).Size = CONVERT_BOOLEAN_TO_STRING), "%c" & CStr(Value) & ".s", Prefix)
    AddLine State, "  store i64 0, ptr %c" & CStr(Value) & ".s"
  ElseIf IsNewString(Unit, Value) Then
    OwnedString = State.Values(Value)
    AddLine State, "  store i64 0, ptr %c" & CStr(Value)
  Else
    OwnedString = EmitStringCall(Unit, State, "stringcopy", "i64 " & State.Values(Value), Prefix)
  End If
End Function

'Frees the temporary String of an expression node when it made one (IsNewString), once its value is used.
Private Sub ReleaseNodeTemp(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  If IsNewString(Unit, Node) Then EmitReleaseTemp State, "%c" & CStr(Node)
End Sub

'Writes a call of one of UBE's string functions (NODE_STRING_FUNCTION): its library routine
'(std-lib\Strings.bas) gets the Strings as they are and the numbers as LongLongs (one that does not fit is
'error 6; Mid$ without a length gets the largest LongLong; text read as a number, MarkTextRead, is one), and a number
'where it takes a String as its text (EmitNumberAsString, freed after the call), and raises the function's errors itself. The new
'String goes into a temporary slot (%c<node>); a number (AscW, StrComp, InStr, CLng) is widened. StrComp's
'third argument when it is a constant 0 (vbBinaryCompare) is left out, as InStr's fourth, InStrRev's fourth and
'Replace's sixth; any other value makes the checks choose the _COMPARE form, which passes it as a LongLong; InStr
'without a start gets 1, InStrRev without one -1, Replace without a start 1 and without a count -1. CLng of a number calls
'nothing: the number must fit a Long (else error 6). Err.Description is EmitErrText's. Hex$ and Oct$ get the bits
'a negative number shows (HexBits). Join gets the place of its array (the address of the
'place that holds the address of the array's block). The arguments' temporary Strings are freed then.
Private Sub EmitStringFunction(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Argument As Long
  Dim Value As String
  Dim Arguments As String
  Dim Slot As String
  Dim Result As String
  Dim Position As Long
  Dim Saved As String

  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_CLNG_NUMBER) Then
    State.Values(Node) = EmitLongCheck(Unit, State, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild, Prefix)
    Exit Sub
  End If
  'A Mid$ whose one character AscW reads makes no String: the AscW reads it (EmitCharacterRead).
  If IsCharacterRead(Unit, Node) Then Exit Sub
  If IsCharacterWrite(Unit, Node) Then
    EmitCharacterCode Unit, State, Node, Prefix
    Exit Sub
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_ASCW) Then
    If IsCharacterRead(Unit, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild) Then
      EmitCharacterRead Unit, State, Node, Prefix
      Exit Sub
    End If
  End If
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_ERR_SOURCE) Or (Unit.Nodes(Node).Extra = STRING_FUNCTION_ERR_HELP_FILE)) Then
    EmitErrSourceText Unit, State, Node, Prefix
    Exit Sub
  End If
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_ERR_TEXT) Or (Unit.Nodes(Node).Extra = STRING_FUNCTION_LAST_ERROR_TEXT)) Then
    EmitErrText Unit, State, Node, Prefix
    Exit Sub
  End If
  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_CSTR) Then
    'CStr of a Single, Double or Currency: its text (EmitFloatAsString).
    Argument = Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild
    If IsKeptAsText(Unit, Argument) Then
      Slot = "%c" & CStr(Node)
      AddTempSlot State, Slot
      State.Values(Node) = EmitFloatAsString(Unit, State, Argument, Prefix)
      AddLine State, "  store i64 " & State.Values(Node) & ", ptr " & Slot
      Exit Sub
    End If
  End If
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_HEX) Or (Unit.Nodes(Node).Extra = STRING_FUNCTION_OCT)) Then
    'Hex$ and Oct$ of a Long128: the library's own routines take all 128 bits (a negative one shows 128).
    Argument = Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild
    If (Unit.Nodes(Argument).Numeric = TYPE_LONG128) Then
      Slot = "%c" & CStr(Node)
      AddTempSlot State, Slot
      If (Unit.Nodes(Node).Extra = STRING_FUNCTION_HEX) Then Value = "stringhexlong128" Else Value = "stringoctlong128"
      State.Values(Node) = EmitStringCall(Unit, State, Value, "i128 " & State.Values(Argument), Prefix)
      AddLine State, "  store i64 " & State.Values(Node) & ", ptr " & Slot
      Exit Sub
    End If
  End If
  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_INSTR) Then Arguments = "i64 1"
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Position = (Position + 1)
    If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_STRCOMP) And (Position = 3)) Then Exit Do
    If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_INSTR_START) And (Position = 4)) Then Exit Do
    If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_INSTRREV) And (Position = 4)) Then Exit Do
    If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_REPLACE) And (Position = 6)) Then Exit Do
    Value = State.Values(Unit.Nodes(Argument).FirstChild)
    If (Len(Arguments) > 0) Then Arguments = Arguments & ", "
    If (Unit.Nodes(Argument).FirstChild = 0) Then
      'Left out (the checks' CheckStringLeftOut): VB6's default, Replace's Start 1, else -1 (InStrRev's Start,
      'Replace's Count).
      If (((Unit.Nodes(Node).Extra = STRING_FUNCTION_REPLACE) Or (Unit.Nodes(Node).Extra = STRING_FUNCTION_REPLACE_COMPARE)) And (Position = 4)) Then
        Arguments = Arguments & "i64 1"
      Else
        Arguments = Arguments & "i64 -1"
      End If
    ElseIf (Unit.Nodes(Argument).Flags = ARGUMENT_ARRAY) Then
      'Join's array: the address of its place (EmitMemoryArgument).
      Arguments = Arguments & "i64 " & State.Values(Argument)
    ElseIf ((Unit.Nodes(Argument).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING)) Then
      'A number where a String is taken: its text, freed after the call (MarkArgumentToString).
      Arguments = Arguments & "i64 " & EmitNumberAsString(Unit, State, Unit.Nodes(Argument).FirstChild, (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING), _
        "%c" & CStr(Unit.Nodes(Argument).FirstChild) & ".s", Prefix)
    ElseIf (IsStringValue(Unit, Unit.Nodes(Argument).FirstChild) And (Unit.Nodes(Unit.Nodes(Argument).FirstChild).TextRead = 0)) Then
      Arguments = Arguments & "i64 " & Value
    Else
      Arguments = Arguments & "i64 " & EmitLongLongValue(Unit, State, Unit.Nodes(Argument).FirstChild, Prefix)
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_MID) And (CountChildren(Unit, Node) = 2)) Then Arguments = Arguments & ", i64 " & TypeLargest(TYPE_LONGLONG)
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_INSTRREV) And (Position = 2)) Then Arguments = Arguments & ", i64 -1"
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_REPLACE) And (Position = 3)) Then Arguments = Arguments & ", i64 1"
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_REPLACE) And (Position <= 4)) Then Arguments = Arguments & ", i64 -1"
  If ((Unit.Nodes(Node).Extra = STRING_FUNCTION_HEX) Or (Unit.Nodes(Node).Extra = STRING_FUNCTION_OCT)) Then Arguments = Arguments & ", i64 " & CStr(HexBits(Unit, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild))
  If StringFunctionGivesNumber(Unit.Nodes(Node).Extra) Then
    Result = EmitStringCall(Unit, State, FoldName(StringFunctionRoutine(Unit.Nodes(Node).Extra)), Arguments, Prefix)
    State.Values(Node) = WidenedResult(State, Result, ReturnType(Unit, FindLibraryProcedure(Unit, "strings", FoldName(StringFunctionRoutine(Unit.Nodes(Node).Extra)))))
  ElseIf (StringFunctionModule(Unit.Nodes(Node).Extra) = "Variants") Then
    'Join of a Variant array: the routine uses On Error, which clears Err; the program's Err is kept.
    Slot = "%c" & CStr(Node)
    AddTempSlot State, Slot
    Saved = EmitSaveError(State)
    State.Values(Node) = EmitLibraryCall(Unit, State, "variants", FoldName(StringFunctionRoutine(Unit.Nodes(Node).Extra)), Arguments, Prefix)
    EmitRestoreError State, Saved
    AddLine State, "  store i64 " & State.Values(Node) & ", ptr " & Slot
  Else
    Slot = "%c" & CStr(Node)
    AddTempSlot State, Slot
    State.Values(Node) = EmitStringCall(Unit, State, FoldName(StringFunctionRoutine(Unit.Nodes(Node).Extra)), Arguments, Prefix)
    AddLine State, "  store i64 " & State.Values(Node) & ", ptr " & Slot
  End If
  'The arguments are used: their temporary Strings go.
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    If ((Unit.Nodes(Argument).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Argument).Size = CONVERT_BOOLEAN_TO_STRING)) Then
      EmitReleaseTemp State, "%c" & CStr(Unit.Nodes(Argument).FirstChild) & ".s"
    Else
      ReleaseNodeTemp Unit, State, Unit.Nodes(Argument).FirstChild
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Sub

'Tells whether a node is a Mid$ that only gives AscW its first character (the checks set its Link to the AscW,
'MarkCharacterRead). Its String is not made then: the AscW reads the character (EmitCharacterRead).
Private Function IsCharacterRead(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_STRING_FUNCTION) Then Exit Function
  If (Unit.Nodes(Node).Extra <> STRING_FUNCTION_MID) Then Exit Function
  IsCharacterRead = (Unit.Nodes(Node).Link <> 0)
End Function

'Writes AscW (Node) of a Mid$ that IsCharacterRead: the library's StringAscWAt reads the character of the
'Mid$'s String at its start, with VB6's error 5 when the start is below 1 or past the end. The Mid$'s
'arguments' temporary Strings are freed then.
Private Sub EmitCharacterRead(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Part As Long
  Dim Text As Long
  Dim Start As Long
  Dim Result As String

  Part = Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild
  Text = Unit.Nodes(Unit.Nodes(Part).FirstChild).FirstChild
  Start = Unit.Nodes(Unit.Nodes(Unit.Nodes(Part).FirstChild).NextSibling).FirstChild
  Result = EmitStringCall(Unit, State, "stringascwat", "i64 " & State.Values(Text) & ", i64 " & EmitLongLongValue(Unit, State, Start, Prefix), Prefix)
  State.Values(Node) = WidenedResult(State, Result, ReturnType(Unit, FindLibraryProcedure(Unit, "strings", "stringascwat")))
  ReleaseNodeTemp Unit, State, Text
  ReleaseNodeTemp Unit, State, Start
End Sub

'Tells whether a node is a ChrW$ whose character the Mid$ statement writes (Mid$(S, Start[, Length]) =
'ChrW$(Code); the checks set its Link to the statement, CheckMidStatement). Its String is not made then: the
'statement writes the character (EmitMidStatement).
Private Function IsCharacterWrite(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_STRING_FUNCTION) Then Exit Function
  If (Unit.Nodes(Node).Extra <> STRING_FUNCTION_CHRW) Then Exit Function
  IsCharacterWrite = (Unit.Nodes(Node).Link <> 0)
End Function

'Writes a ChrW$ that IsCharacterWrite where ChrW$ would be worked out: its code must fit a LongLong (else error
'6) and be -32768 to 65535 (else error 5), as for ChrW$ (StringChrW). Its value is the code as an i64.
Private Sub EmitCharacterCode(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Code As String
  Dim Name As String

  Code = EmitLongLongValue(Unit, State, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild, Prefix)
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".low = icmp slt i64 " & Code & ", -32768"
  AddLine State, "  " & Name & ".high = icmp sgt i64 " & Code & ", 65535"
  AddLine State, "  " & Name & ".bad = or i1 " & Name & ".low, " & Name & ".high"
  AddLine State, "  br i1 " & Name & ".bad, label %" & Prefix & ".memory, label " & Name & ".code"
  AddLine State, Mid$(Name, 2) & ".code:"
  State.Values(Node) = Code
End Sub

'Returns how many bits Hex$ and Oct$ show of a negative number (Node: its argument's top node, checked): its declared
'type's for a variable, an element, a member or a Function's value (VB6), else 64, a LongLong's, also for a
'constant (owner, 2026-12-10, LANGUAGE.md). The library's Abs, Fix, Int and Round of a whole number give its
'argument's (VB6's type of them; since 0.0.284, T45 item 4).
Private Function HexBits(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim TypeCode As Long

  HexBits = 64
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER
      If ((Unit.Nodes(Node).Member = 0) And (Unit.Nodes(Node).Link <> 0)) Then
        If (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_CONST) Then Exit Function
      End If
      If IsWholeKeepingFunction(Unit, Node) Then
        HexBits = HexBits(Unit, Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild)
        Exit Function
      End If
      TypeCode = ReferenceType(Unit, Node)
      Select Case TypeCode
        Case TYPE_BYTE, TYPE_INTEGER, TYPE_LONG, TYPE_LONGLONG, TYPE_BOOLEAN, TYPE_LONGPTR
          HexBits = TypeBits(TypeCode)
      End Select
    Case NODE_STRING_FUNCTION
      'StrComp gives an Integer (VB6, measured 2026-12-22: Hex$(StrComp("b", "c")) is "FFFF").
      If IsStrCompFunction(Unit.Nodes(Node).Extra) Then HexBits = 16
  End Select
End Function

'Tells whether a call node (checked) calls the library's Abs, Fix, Int or Round of a whole number (Math's own,
'not the version for another type FloatVersion chose), which VB6 types as its argument.
Private Function IsWholeKeepingFunction(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Found As Long

  If (Unit.Nodes(Node).Kind <> NODE_CALL) Then Exit Function
  If (Unit.Nodes(Node).Member <> 0) Then Exit Function
  Found = Unit.Nodes(Node).Link
  If (Found = 0) Then Exit Function
  If (Unit.Nodes(Node).FirstChild = 0) Then Exit Function
  IsWholeKeepingFunction = ((Found = FindLibraryProcedure(Unit, "math", "abs")) Or (Found = FindLibraryProcedure(Unit, "math", "fix")) Or _
    (Found = FindLibraryProcedure(Unit, "math", "int")) Or (Found = FindLibraryProcedure(Unit, "math", "round")))
End Function

'Tells whether a checked expression node gives a String (its IR value is the address of the characters, an
'i64), not a number.
Private Function IsStringValue(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Select Case Unit.Nodes(Node).Kind
    Case NODE_STRING, NODE_CONCAT
      IsStringValue = True
    Case NODE_STRING_FUNCTION
      IsStringValue = IsNewString(Unit, Node)
    Case NODE_NAME, NODE_CALL, NODE_INDEX, NODE_MEMBER, NODE_VARIANT_OPERATION
      If (VariantReadType(Unit, Node) <> 0) Then
        'A Variant read as a String (or as text for &).
        IsStringValue = IsNewString(Unit, Node)
      Else
        IsStringValue = (ReferenceType(Unit, Node) = TYPE_STRING)
      End If
  End Select
End Function

'Writes the nodes of a Mid$ statement (Statement: Flags its first node, Index its NODE_MID_TARGET, Extra its
'value's top) as EmitExpression does. Where the String is an element of the array a call gives
'(Mid$(F(N)(I), Start) = X), VB6 works out the indexes, calls F, works out the value, finds the element (error
'9), then works out Start and Length (measured 2026-12-13), so the nodes go in that order.
Private Sub EmitMidExpression(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim First As Long
  Dim Target As Long
  Dim Value As Long
  Dim Element As Long
  Dim Inner As Long

  First = Unit.Nodes(Statement).Flags
  Target = Unit.Nodes(Statement).Index
  Value = Unit.Nodes(Statement).Extra
  Element = Unit.Nodes(Unit.Nodes(Target).FirstChild).FirstChild
  If (Unit.Nodes(Element).Kind = NODE_INDEX) Then
    If (Unit.Nodes(Element).Extra <> 0) Then
      If (ArrayCallValue(Unit, Unit.Nodes(Element).Extra) <> 0) Then Inner = Unit.Nodes(Element).Extra
    End If
  End If
  If ((Inner < First) Or (Element > Target) Or (Target > Value)) Then
    EmitExpression Unit, State, First, Value, Prefix
    Exit Sub
  End If
  EmitExpressionPart Unit, State, (Inner + 1), (Element - 1), Value, Prefix
  EmitExpressionPart Unit, State, First, Inner, Value, Prefix
  EmitExpressionPart Unit, State, (Target + 1), Value, Value, Prefix
  EmitExpressionPart Unit, State, Element, Target, Value, Prefix
End Sub

'Writes the Mid$ statement, Mid$(S, Start[, Length]) = Value, as the statement whose block is Prefix: the
'library's StringPut changes S's characters where they are (a String's characters are its own: storing one
'always copies) and raises VB6's errors itself. Start and Length must fit a LongLong (else error 6); Length
'left out is the largest LongLong. The value's temporary String is freed then.
Private Sub EmitMidStatement(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Target As Long
  Dim Value As Long
  Dim Argument As Long
  Dim Arguments As String
  Dim Address As String
  Dim Element As Long
  Dim Place As String
  Dim Again As String
  Dim Saved As String
  Dim Linked As Long
  Dim VariantPlace As String
  Dim Link As String
  Dim Done As String
  Dim Routine As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Target = Unit.Nodes(Statement).Index
  Value = Unit.Nodes(Statement).Extra
  EmitMidExpression Unit, State, Statement, Prefix
  Argument = Unit.Nodes(Unit.Nodes(Target).FirstChild).NextSibling
  Do While (Argument <> 0)
    Arguments = Arguments & ", i64 " & EmitLongLongValue(Unit, State, Unit.Nodes(Argument).FirstChild, Prefix)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If (CountChildren(Unit, Target) = 2) Then Arguments = Arguments & ", i64 " & TypeLargest(TYPE_LONGLONG)
  If ((Unit.Nodes(Statement).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Statement).Size = CONVERT_BOOLEAN_TO_STRING)) Then
    'A number put in: its text (CheckMidStatement), freed after.
    Arguments = Arguments & ", i64 " & EmitNumberAsString(Unit, State, Value, (Unit.Nodes(Statement).Size = CONVERT_BOOLEAN_TO_STRING), "%c" & CStr(Value) & ".s", Prefix)
  Else
    Arguments = Arguments & ", i64 " & State.Values(Value)
  End If
  'The String it changes is read now, after the other arguments and the value (one may have replaced it): its
  'argument gave its address ("ptr <address>", CheckMidTarget).
  Address = NewTemp(State)
  Element = Unit.Nodes(Unit.Nodes(Target).FirstChild).FirstChild
  Place = State.Values(Unit.Nodes(Target).FirstChild)
  If (Unit.Nodes(Element).Kind = NODE_VARIANT_OPERATION) Then
    'An element of the array a Variant holds (VARIANT_ITEM_TEXT): its String, found now (EmitVariantItemText).
    Place = "ptr " & EmitVariantItemText(Unit, State, Element, Prefix)
  Else
    'An element of a dynamic array (or a member of one) is found again: the value may have given new bounds to
    'the array.
    Again = RefindTarget(Unit, State, Element, Prefix)
    If (Len(Again) > 0) Then Place = "ptr " & Again
  End If
  If (Unit.Nodes(Unit.Nodes(Target).FirstChild).Size = MID_TARGET_VARIANT) Then
    'A Variant becomes its text first (Null: error 94, unchanged; VB6), the routine keeping the program's Err;
    'then its Text (at 16) is the String that changes. A ByRef Variant parameter that holds a variable passed
    'itself must hold a String's (VariantMidLinked), which gets the changed text after (EmitLinkedStore). An
    'element of a ParamArray of the program's own (ParamArrayTarget) is made text whatever its variable is; after,
    'the text goes on into a String or Variant variable, and any other keeps its value (VB6, measured 2026-12-15:
    'no error; VariantMidHeld, VariantMidDone).
    Linked = LinkedTarget(Unit, Element)
    If (Linked <> 0) Then Link = "%k" & CStr(Linked)
    If (ParamArrayTarget(Unit, Element) <> 0) Then
      Link = EmitParamArrayLink(Unit, State, ParamArrayTarget(Unit, Element), Mid$(Place, 5))
      Done = "variantmiddone"
    End If
    Saved = EmitSaveError(State)
    If (Len(Link) > 0) Then
      AddLine State, "  " & Address & ".link = ptrtoint ptr " & Link & " to i64"
      If (Len(Done) > 0) Then Routine = "variantmidheld" Else Routine = "variantmidlinked"
      Call EmitLibraryCall(Unit, State, "variants", Routine, Place & ", i64 " & Address & ".link", Prefix)
    Else
      Call EmitLibraryCall(Unit, State, "variants", "variantmaketext", Place, Prefix)
    End If
    EmitRestoreError State, Saved
    VariantPlace = Mid$(Place, 5)
    AddLine State, "  " & Address & ".text = getelementptr i8, " & Place & ", i64 16"
    Place = "ptr " & Address & ".text"
  End If
  AddLine State, "  " & Address & " = load i64, " & Place
  Arguments = "i64 " & Address & Arguments
  If IsCharacterWrite(Unit, Value) Then
    'The value is ChrW$'s code (EmitCharacterCode): the character is written without a String of its own.
    Call EmitStringCall(Unit, State, "stringputunit", Arguments, Prefix)
  ElseIf ((Unit.Nodes(Statement).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Statement).Size = CONVERT_BOOLEAN_TO_STRING)) Then
    Call EmitStringCall(Unit, State, "stringput", Arguments, Prefix)
    EmitReleaseTemp State, "%c" & CStr(Value) & ".s"
  Else
    Call EmitStringCall(Unit, State, "stringput", Arguments, Prefix)
    ReleaseNodeTemp Unit, State, Value
  End If
  If (Len(Done) > 0) Then
    EmitLinkedCall Unit, State, Link, VariantPlace, Done, Prefix
  ElseIf (Len(Link) > 0) Then
    EmitLinkedStore Unit, State, Link, VariantPlace, Prefix
  End If
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the finding of the String the Mid statement changes in an element of the array a Variant holds
'(Element: a NODE_VARIANT_OPERATION with Extra VARIANT_ITEM_TEXT, its indexes worked out), after the other
'arguments and the value (VB6's order): the Variant (EmitVariantItemHolder), then the library's VariantItemText,
'which makes a Variant element text (VB6) and raises 13, 9 or 94 (the program's Err kept otherwise). Returns
'the String's address.
Private Function EmitVariantItemText(Unit As SourceUnit, State As EmitState, ByVal Element As Long, ByVal Prefix As String) As String
  Dim Base As String
  Dim Saved As String
  Dim Name As String
  Dim Count As Long
  Dim Argument As Long

  Base = EmitVariantItemHolder(Unit, State, Element, Saved, Prefix)
  Argument = Unit.Nodes(Element).FirstChild
  Do While (Argument <> 0)
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Name = NewTemp(State)
  EmitStackCheck Unit, State, Unit.Nodes(Element).Link, Name, Prefix, LIBRARY_STACK
  AddLine State, "  " & Name & ".text = notail call i64 " & CalledName(Unit, State, Unit.Nodes(Element).Link, False) & "(ptr %ctx, ptr " & Base & ", i64 " & _
    State.Values(Element) & ", " & IRType(TYPE_LONG) & " " & CStr(Count) & ")"
  EmitRaisedCheck State, Name, Prefix, ""
  EmitRestoreError State, Saved
  AddLine State, "  " & Name & ".p = inttoptr i64 " & Name & ".text to ptr"
  EmitVariantItemText = Name & ".p"
End Function

'Returns the IR name of a node's whole number as an i64: one carried in 64 bits as it is, a Long128 checked to
'fit a LongLong first (else the statement fails with error 6, its overflow exit).
Private Function EmitLongLongValue(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String) As String
  Dim Name As String

  If (CarryOf(Unit, Node) = "i64") Then
    EmitLongLongValue = State.Values(Node)
    Exit Function
  End If
  Name = NewTemp(State)
  AddLine State, "  br i1 " & EmitFitsTest(State, Name, State.Values(Node), "i128", TYPE_LONGLONG) & ", label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".overflow"
  AddLine State, Mid$(Name, 2) & ".ok:"
  AddLine State, "  " & Name & " = trunc i128 " & State.Values(Node) & " to i64"
  EmitLongLongValue = Name
End Function

'Writes the check that a node's whole number fits a Long (else the statement fails with error 6, its overflow
'exit) and returns it carried in 64 bits.
Private Function EmitLongCheck(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  br i1 " & EmitFitsTest(State, Name, State.Values(Node), CarryOf(Unit, Node), TYPE_LONG) & ", label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".overflow"
  AddLine State, Mid$(Name, 2) & ".ok:"
  If (CarryOf(Unit, Node) = "i64") Then
    EmitLongCheck = State.Values(Node)
  Else
    EmitCutTo State, Name, State.Values(Node), "i128", 64
    EmitLongCheck = Name
  End If
End Function

'Returns how many children a node has.
Private Function CountChildren(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Child As Long

  Child = Unit.Nodes(Node).FirstChild
  Do While (Child <> 0)
    CountChildren = (CountChildren + 1)
    Child = Unit.Nodes(Child).NextSibling
  Loop
End Function

'Writes A & B (also + of two Strings): each side as a String (a whole number in decimal, a Single or Double as
'CStr writes it, a Boolean as True or False, VB6), joined into a new temporary String; the temporary Strings of
'the sides are freed then. A whole number that does not fit a LongLong is error 6.
Private Sub EmitConcat(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Sides(0 To 1) As String
  Dim Child As Long
  Dim Kind As Long
  Dim Side As Long
  Dim Name As String
  Dim Slot As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  For Side = 0 To 1
    If (Side = 0) Then
      Child = Unit.Nodes(Node).FirstChild
      Kind = (Unit.Nodes(Node).Flags Mod 4)
      Slot = "%c" & CStr(Node) & ".l"
    Else
      Child = Unit.Nodes(Node).LastChild
      Kind = (Unit.Nodes(Node).Flags \ 4)
      Slot = "%c" & CStr(Node) & ".r"
    End If
    Name = NewTemp(State)
    If (Kind = VALUE_STRING) Then
      Sides(Side) = State.Values(Child)
    ElseIf (Kind = VALUE_BOOLEAN) Then
      AddLine State, "  " & Name & ".t = getelementptr i8, ptr " & BooleanStringName(Unit, True) & ", i64 8"
      AddLine State, "  " & Name & ".f = getelementptr i8, ptr " & BooleanStringName(Unit, False) & ", i64 8"
      AddLine State, "  " & Name & ".true = icmp ne " & CarryOf(Unit, Child) & " " & State.Values(Child) & ", 0"
      AddLine State, "  " & Name & ".p = select i1 " & Name & ".true, ptr " & Name & ".t, ptr " & Name & ".f"
      AddLine State, "  " & Name & " = ptrtoint ptr " & Name & ".p to i64"
      Sides(Side) = Name
    ElseIf IsKeptAsText(Unit, Child) Then
      AddTempSlot State, Slot
      Sides(Side) = EmitFloatAsString(Unit, State, Child, Prefix)
      AddLine State, "  store i64 " & Sides(Side) & ", ptr " & Slot
    Else
      AddTempSlot State, Slot
      Sides(Side) = EmitStringCall(Unit, State, "stringfromwhole", "i64 " & EmitLongLongValue(Unit, State, Child, Prefix), Prefix)
      AddLine State, "  store i64 " & Sides(Side) & ", ptr " & Slot
    End If
  Next Side
  Slot = "%c" & CStr(Node)
  AddTempSlot State, Slot
  State.Values(Node) = EmitStringCall(Unit, State, "stringjoin", "i64 " & Sides(0) & ", i64 " & Sides(1), Prefix)
  AddLine State, "  store i64 " & State.Values(Node) & ", ptr " & Slot
  'The sides are used: their temporary Strings go.
  If ((Unit.Nodes(Node).Flags Mod 4) = VALUE_NUMBER) Then EmitReleaseTemp State, Slot & ".l"
  If ((Unit.Nodes(Node).Flags \ 4) = VALUE_NUMBER) Then EmitReleaseTemp State, Slot & ".r"
  ReleaseNodeTemp Unit, State, Unit.Nodes(Node).FirstChild
  ReleaseNodeTemp Unit, State, Unit.Nodes(Node).LastChild
End Sub

'Writes a comparison of two Strings (the library's StringCompare); its value is True (-1) or False (0). The
'temporary Strings of the sides are freed then.
Private Sub EmitStringCompare(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Order As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Order = EmitStringCall(Unit, State, "stringcompare", "i64 " & State.Values(Unit.Nodes(Node).FirstChild) & ", i64 " & _
    State.Values(Unit.Nodes(Node).LastChild), Prefix)
  ReleaseNodeTemp Unit, State, Unit.Nodes(Node).FirstChild
  ReleaseNodeTemp Unit, State, Unit.Nodes(Node).LastChild
  AddLine State, "  " & Order & ".is = icmp " & PredicateOf(Unit.Nodes(Node).Flags) & " i32 " & Order & ", 0"
  AddLine State, "  " & Order & ".wide = sext i1 " & Order & ".is to " & OwnCarry(Unit, Node)
  State.Values(Node) = Order & ".wide"
End Sub

'Returns the IR name of the module's constant "True" or "False" (EmitStringConstants), for & of a Boolean.
Private Function BooleanStringName(Unit As SourceUnit, ByVal Value As Boolean) As String
  If Value Then BooleanStringName = "@m" & CStr(Unit.Index) & ".true" Else BooleanStringName = "@m" & CStr(Unit.Index) & ".false"
End Function

'Gives back the characters of a procedure's own Strings as it ends (IsLocalString, the copies its Select
'Cases on Strings keep, the Strings of its records and of the records its calls of Functions returned:
'LocalRecordType, State.ResultPlaces), without the checks of a statement (EmitFree). When the procedure is
'left by Err.Raise (Leaving), the raising flag is kept aside meanwhile, so the calls inside StringFree do not
'take the raise as theirs.
Private Sub EmitFreeStrings(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Leaving As Boolean)
  Dim Node As Long
  Dim Temp As String
  Dim Flag As String
  Dim Slot As String
  Dim TypeNode As Long
  Dim Start As Long
  Dim Finish As Long
  Dim Place As String

  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    Slot = ""
    TypeNode = 0
    If IsKeptArray(Unit, Node, Leaving) Then
      'The Function's array goes to the caller with its Strings.
    ElseIf IsLocalString(Unit, Node, Procedure, Leaving) Then
      Slot = VariableName(Unit, Node)
    ElseIf IsStringSelect(Unit, Node) Then
      'The copy a Select Case on Strings keeps (EmitSelectString).
      Slot = SelectSlot(Node)
    Else
      'A record that holds objects ends with the object variables (EmitReleaseObjects).
      TypeNode = LocalRecordType(Unit, Node)
      If (TypeNode <> 0) Then
        If Not RecordHasObjects(Unit, TypeNode) Then Slot = VariableName(Unit, Node)
      End If
    End If
    If (Len(Slot) > 0) Then
      If (Len(Flag) = 0) Then Flag = StartFreeing(Unit, State, Leaving)
      If ((Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Or (TypeNode <> 0)) Then
        EmitFreeLocalRecords Unit, State, Node, TypeNode, Slot
      ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
        EmitFreeArrayStrings State, Slot, (Unit.Nodes(Node).Size \ 8)
      Else
        Temp = NewTemp(State)
        AddLine State, "  " & Temp & " = load i64, ptr " & Slot
        EmitFree State, Temp
      End If
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
  Start = 2
  Do While (Start <= Len(State.ResultPlaces))
    Finish = InStr(Start, State.ResultPlaces, " ")
    If (Finish = 0) Then Exit Do
    Place = Mid$(State.ResultPlaces, Start, (Finish - Start))
    Start = (Finish + 1)
    TypeNode = CLng(Mid$(Place, (InStr(Place, ":") + 1)))
    If Not RecordHasObjects(Unit, TypeNode) Then
      If (Len(Flag) = 0) Then Flag = StartFreeing(Unit, State, Leaving)
      EmitFreeRecords Unit, State, TypeNode, Left$(Place, (InStr(Place, ":") - 1)), 1
    End If
  Loop
  If (Leaving And (Len(Flag) > 0)) Then AddLine State, "  store i8 " & Flag & ", ptr " & Flag & ".p"
End Sub

'Gives back what a procedure's own dynamic array, record or array of records holds as the procedure ends
'(Node: its Dim; TypeNode: its records' Type, or 0; Slot: its place): the elements of a dynamic array (its
'block goes back after, EmitFreeDynamicArrays), or the Strings, arrays and objects of each record.
Private Sub EmitFreeLocalRecords(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal TypeNode As Long, ByVal Slot As String)
  If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
    EmitReleaseDynamicElements Unit, State, Node, Slot
  ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
    EmitFreeRecords Unit, State, TypeNode, Slot, (Unit.Nodes(Node).Size \ Unit.Nodes(TypeNode).Size)
  Else
    EmitFreeRecords Unit, State, TypeNode, Slot, 1
  End If
End Sub

'Gives back what the elements of a dynamic array of a procedure hold (DimNode: its Dim; Slot: its place) as the
'procedure ends, when it has a block (EmitReleaseElements); the block goes back after (EmitFreeDynamicArrays).
Private Sub EmitReleaseDynamicElements(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Slot As String)
  Dim Temp As String

  Temp = NewTemp(State)
  AddLine State, "  " & Temp & ".block = load ptr, ptr " & Slot
  AddLine State, "  " & Temp & ".has = icmp ne ptr " & Temp & ".block, null"
  AddLine State, "  br i1 " & Temp & ".has, label %" & Mid$(Temp, 2) & ".release, label %" & Mid$(Temp, 2) & ".after"
  AddLine State, Mid$(Temp, 2) & ".release:"
  AddLine State, "  " & Temp & ".totalp = getelementptr i8, ptr " & Temp & ".block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Temp & ".total = load i64, ptr " & Temp & ".totalp"
  AddLine State, "  " & Temp & ".datap = getelementptr i8, ptr " & Temp & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Temp & ".data = load ptr, ptr " & Temp & ".datap"
  EmitReleaseElements Unit, State, DimNode, Temp & ".data", "0", Temp & ".total", False
  AddLine State, "  br label %" & Mid$(Temp, 2) & ".after"
  AddLine State, Mid$(Temp, 2) & ".after:"
End Sub

'Starts freeing a procedure's Strings as it ends (EmitFreeStrings): finds StringFree and, when the procedure
'is left by Err.Raise (Leaving), keeps the raising flag aside and clears it. Returns the flag's %t name (also
'when not Leaving, only to say it started).
Private Function StartFreeing(Unit As SourceUnit, State As EmitState, ByVal Leaving As Boolean) As String
  Dim Flag As String

  'A program without Strings has no StringFree (its records may hold only arrays of numbers).
  If (FindLibraryProcedure(Unit, "strings", "stringfree") <> 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Flag = NewTemp(State)
  If Leaving Then
    AddLine State, "  " & Flag & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
    AddLine State, "  " & Flag & " = load i8, ptr " & Flag & ".p"
    AddLine State, "  store i8 0, ptr " & Flag & ".p"
  End If
  StartFreeing = Flag
End Function

'Returns the Type of a node of a procedure when it is a record of the procedure's own that holds Strings (a
'local record or array of them, also a With's place for a Function's record), else 0. A ByRef parameter is
'the caller's, a Function's record is its caller's (EmitCall).
Private Function LocalRecordType(Unit As SourceUnit, ByVal Node As Long) As Long
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Flags <> TYPE_RECORD) Then Exit Function
  If ((Unit.Nodes(Node).Link = PARAMETER_BYREF) Or (Unit.Nodes(Node).Link = PLACE_ADDRESS) Or (Unit.Nodes(Node).Link = VARIABLE_STATIC)) Then Exit Function
  If IsRecordValue(Unit, Node) Then Exit Function
  If RecordNeedsRoutines(Unit, Unit.Nodes(Node).Record) Then LocalRecordType = Unit.Nodes(Node).Record
End Function

'Gives back the characters of every String of a String array (Base: the address of its first element; Count
'elements of 8 bytes), in a loop that skips the empty ones (EmitFree).
Private Sub EmitFreeArrayStrings(State As EmitState, ByVal Base As String, ByVal Count As Long)
  Dim Name As String
  Dim Label As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  br label %" & Label & ".start"
  AddLine State, Label & ".start:"
  AddLine State, "  br label %" & Label & ".loop"
  AddLine State, Label & ".loop:"
  AddLine State, "  " & Name & ".i = phi i64 [ 0, %" & Label & ".start ], [ " & Name & ".next, %" & Label & ".step ]"
  AddLine State, "  " & Name & ".p = getelementptr i64, ptr " & Base & ", i64 " & Name & ".i"
  AddLine State, "  " & Name & ".s = load i64, ptr " & Name & ".p"
  AddLine State, "  " & Name & ".set = icmp ne i64 " & Name & ".s, 0"
  AddLine State, "  br i1 " & Name & ".set, label %" & Label & ".free, label %" & Label & ".step"
  AddLine State, Label & ".free:"
  EmitFree State, Name & ".s"
  AddLine State, "  br label %" & Label & ".step"
  AddLine State, Label & ".step:"
  AddLine State, "  " & Name & ".next = add i64 " & Name & ".i, 1"
  AddLine State, "  " & Name & ".more = icmp ult i64 " & Name & ".next, " & CStr(Count)
  AddLine State, "  br i1 " & Name & ".more, label %" & Label & ".loop, label %" & Label & ".done"
  AddLine State, Label & ".done:"
End Sub

'Starts a loop over Count elements (EmitLoopEnd closes it): returns its %t name, whose ".i" is the element's
'number, from 0.
Private Function EmitLoopStart(State As EmitState) As String
  Dim Name As String
  Dim Label As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  br label %" & Label & ".start"
  AddLine State, Label & ".start:"
  AddLine State, "  br label %" & Label & ".loop"
  AddLine State, Label & ".loop:"
  AddLine State, "  " & Name & ".i = phi i64 [ 0, %" & Label & ".start ], [ " & Name & ".next, %" & Label & ".step ]"
  EmitLoopStart = Name
End Function

'Ends a loop started by EmitLoopStart (Name) over Count elements (a number, or an i64 IR value of at least 1).
Private Sub EmitLoopEnd(State As EmitState, ByVal Name As String, ByVal Count As String)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  br label %" & Label & ".step"
  AddLine State, Label & ".step:"
  AddLine State, "  " & Name & ".next = add i64 " & Name & ".i, 1"
  AddLine State, "  " & Name & ".more = icmp ult i64 " & Name & ".next, " & Count
  AddLine State, "  br i1 " & Name & ".more, label %" & Label & ".loop, label %" & Label & ".done"
  AddLine State, Label & ".done:"
End Sub

'Returns the IR name of a routine of a record that holds Strings or arrays (TypeNode; Which: "free", "copy",
'"merge", "adopt", "discard", "fits", "stage", "lock", "unlock";
'all but the first two for a Declare, EmitCall)
'and notes the Type, so its routines are written after the module's procedures (EmitRecordRoutines). They call
'the library's StringCopy and StringFree, and take its StringTakeUnits: noted now (ReferStringRoutines, Refer),
'while called procedures are still being written.
Private Function RecordRoutine(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Which As String) As String
  If (InStr(State.RecordTypes, " " & CStr(TypeNode) & " ") = 0) Then
    State.RecordTypes = State.RecordTypes & CStr(TypeNode) & " "
    ReferStringRoutines Unit, State
  End If
  If ((Which = "merge") Or (Which = "adopt") Or (Which = "discard") Or (Which = "fits") Or (Which = "stage") Or (Which = "lock") Or (Which = "unlock")) Then
    If (InStr(State.TakeTypes, " " & CStr(TypeNode) & " ") = 0) Then
      State.TakeTypes = State.TakeTypes & CStr(TypeNode) & " "
      If RecordHasStrings(Unit, TypeNode) Then
        Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringtakeunits")
        Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringfromunits")
      End If
    End If
  End If
  RecordRoutine = "@m" & CStr(Unit.Index) & ".r" & CStr(TypeNode) & "." & Which
End Function

'Returns the IR name of a routine for a Declare's array parameter (Parameter: its Dim; Which: "merge", "fits", "stage",
'"lock" or "unlock"; EmitCall) and notes the parameter with the records' (TakeTypes), so its routines are written
'with theirs (EmitRecordRoutines, EmitDeclareRoutines); with Strings in its elements, the library's StringTakeUnits
'and StringFromUnits are noted too (0.0.270).
Private Function ArrayParameterRoutine(Unit As SourceUnit, State As EmitState, ByVal Parameter As Long, ByVal Which As String) As String
  Dim Strings As Boolean

  If (InStr(State.TakeTypes, " " & CStr(Parameter) & " ") = 0) Then
    State.TakeTypes = State.TakeTypes & CStr(Parameter) & " "
    If (Unit.Nodes(Parameter).Flags = TYPE_STRING) Then
      Strings = True
    ElseIf (Unit.Nodes(Parameter).Flags = TYPE_RECORD) Then
      Strings = RecordHasStrings(Unit, Unit.Nodes(Parameter).Record)
    End If
    If Strings Then
      Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringtakeunits")
      Refer Unit, State, FindLibraryProcedure(Unit, "strings", "stringfromunits")
    End If
  End If
  ArrayParameterRoutine = DeclareRoutineBase(Unit, Parameter) & "." & Which
End Function

'Writes the routines of the records that hold Strings which the module uses (RecordRoutine), two for each
'Type, both (ptr %ctx, ptr <record>):
'- free gives back every String of the record and empties it. Like EmitFree, it lowers the stack limit into
'  the spare below it meanwhile, so freeing never fails.
'- copy replaces every String of the record by a copy of its own (after the record's bytes were copied from
'  another, EmitRecordCopy). When a copy fails (Err.Raise in StringCopy, error 7), that String and all after it
'  are left empty, so no String is shared or lost; the raise stays for the caller's check. The caller checks
'  the stack for StringCopy first.
'A record a Declare gets (EmitCall) has more (EmitDeclareRoutines): merge and adopt, which make UBE's own what a DLL
'put in it, stage, and with dynamic arrays fits, lock and unlock.
Private Sub EmitRecordRoutines(Unit As SourceUnit, State As EmitState)
  Dim Start As Long
  Dim TakeStart As Long
  Dim Finish As Long
  Dim TypeNode As Long
  Dim Name As String

  'Writing them may note more (the records of an array a routine walks), so both lists are worked off until
  'neither grows: free and copy first, then the routines for a Declare.
  Start = 2
  TakeStart = 2
  Do
    If (Start <= Len(State.RecordTypes)) Then
      Finish = InStr(Start, State.RecordTypes, " ")
      If (Finish = 0) Then Exit Do
      TypeNode = CLng(Mid$(State.RecordTypes, Start, (Finish - Start)))
      Start = (Finish + 1)
      EmitFreeCopyRoutines Unit, State, TypeNode
    ElseIf (TakeStart <= Len(State.TakeTypes)) Then
      Finish = InStr(TakeStart, State.TakeTypes, " ")
      If (Finish = 0) Then Exit Do
      TypeNode = CLng(Mid$(State.TakeTypes, TakeStart, (Finish - TakeStart)))
      TakeStart = (Finish + 1)
      EmitDeclareRoutines Unit, State, TypeNode
    Else
      Exit Do
    End If
  Loop
End Sub

'Writes a record's (TypeNode) free and copy routines (EmitRecordRoutines).
Private Sub EmitFreeCopyRoutines(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long)
  Dim Name As String

  Name = "@m" & CStr(Unit.Index) & ".r" & CStr(TypeNode)
  AddLine State, ""
  AddLine State, "define internal void " & Name & ".free(ptr %ctx, ptr %r) {"
  AddLine State, "entry:"
  AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  %limit = load i64, ptr %limitp"
  AddLine State, "  %lower = sub i64 %limit, " & CStr(LIBRARY_STACK)
  AddLine State, "  store i64 %lower, ptr %limitp"
  EmitRecordWalk Unit, State, TypeNode, "%r", False
  AddLine State, "  store i64 %limit, ptr %limitp"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void " & Name & ".copy(ptr %ctx, ptr %r) {"
  AddLine State, "entry:"
  AddLine State, "  %failed = alloca i8"
  AddLine State, "  store i8 0, ptr %failed"
  EmitRecordWalk Unit, State, TypeNode, "%r", True
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes a record's (TypeNode) routines for a Declare (EmitRecordRoutines), or an array parameter's (TypeNode its Dim;
'0.0.270). The DLL gets a stage, the call's own copy of what it is given (0.0.288, EmitCall); %r is the program's
'own record or array variable, %d the stage, %s the start (the stage as it was made), %tx the call's store:
'- merge (ptr %ctx, ptr %r, ptr %d, ptr %s, ptr %tx), after the call: what the DLL changed in the stage goes into %r;
'  the rest of %r keeps what the program left there (EmitRecordTakeWalk);
'- adopt (ptr %ctx, ptr %r): the record's bytes came from a DLL (an element of an array it handed over);
'- i1 stage (ptr %r, ptr %d, ptr %s, ptr %tx), with Strings or dynamic arrays, before the call: each String in the stage
'  a copy of the call's own, each array whose elements hold Strings or records a stage of its own;
'and with dynamic arrays, for before the call: i1 fits (ptr %r), lock (ptr %r), unlock (ptr %r), and for a record
'discard (ptr %ctx, ptr %r, ptr %s, ptr %tx) when the DLL replaced the array it is in: its arrays unlocked.
Private Sub EmitDeclareRoutines(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long)
  Dim Name As String
  Dim Size As String

  Name = DeclareRoutineBase(Unit, TypeNode)
  'The raising flag is kept aside (%kept) while StringTakeUnits and the others run, so that one's error does
  'not stop the next; it is put back, with any raised meanwhile, at the end.
  EmitTakeRoutine Unit, State, TypeNode, Name & ".merge(ptr %ctx, ptr %r, ptr %d, ptr %s, ptr %tx)", "%d", "%s", "merge"
  EmitTakeRoutine Unit, State, TypeNode, Name & ".adopt(ptr %ctx, ptr %r)", "", "", "adopt"
  If ((Unit.Nodes(TypeNode).Kind = NODE_DIM) Or RecordHasArrays(Unit, TypeNode) Or RecordHasStrings(Unit, TypeNode)) Then
    EmitCheckRoutine Unit, State, TypeNode, Name & ".stage(ptr %r, ptr %d, ptr %s, ptr %tx)", "%d", "%s", "stage"
  End If
  If ((Unit.Nodes(TypeNode).Kind = NODE_DIM) Or RecordHasArrays(Unit, TypeNode)) Then
    EmitCheckRoutine Unit, State, TypeNode, Name & ".fits(ptr %r)", "", "", "fits"
    EmitWalkRoutine Unit, State, TypeNode, Name & ".lock(ptr %r)", "", "", "lock"
    EmitWalkRoutine Unit, State, TypeNode, Name & ".unlock(ptr %r)", "", "", "unlock"
    If (Unit.Nodes(TypeNode).Kind <> NODE_DIM) Then EmitTakeRoutine Unit, State, TypeNode, Name & ".discard(ptr %ctx, ptr %r, ptr %s, ptr %tx)", "", "%s", "discard"
  End If
End Sub

'Writes a Declare routine that gives i1 (Header: its name and parameters; fits or stage, EmitDeclareRoutines): true
'when every array's bounds fit, or every stage was made.
Private Sub EmitCheckRoutine(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Header As String, ByVal DBase As String, ByVal SBase As String, ByVal Mode As String)
  AddLine State, ""
  AddLine State, "define internal i1 " & Header & " {"
  AddLine State, "entry:"
  AddLine State, "  %ok = alloca i1"
  AddLine State, "  %out = alloca ptr"
  AddLine State, "  store i1 true, ptr %ok"
  EmitDeclareWalk Unit, State, TypeNode, "%r", DBase, SBase, Mode
  AddLine State, "  %okend = load i1, ptr %ok"
  AddLine State, "  ret i1 %okend"
  AddLine State, "}"
End Sub

'Writes a Declare routine that gives nothing and calls no library (lock, unlock; EmitDeclareRoutines).
Private Sub EmitWalkRoutine(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Header As String, ByVal DBase As String, ByVal SBase As String, ByVal Mode As String)
  AddLine State, ""
  AddLine State, "define internal void " & Header & " {"
  AddLine State, "entry:"
  EmitDeclareWalk Unit, State, TypeNode, "%r", DBase, SBase, Mode
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Returns the start of the IR names of the routines for a Declare (EmitDeclareRoutines) of a record (TypeNode, a
'Type: @m<u>.r<node>) or of an array parameter (its Dim: @m<u>.a<node>; 0.0.270).
Private Function DeclareRoutineBase(Unit As SourceUnit, ByVal Node As Long) As String
  If (Unit.Nodes(Node).Kind = NODE_DIM) Then
    DeclareRoutineBase = "@m" & CStr(Unit.Index) & ".a" & CStr(Node)
  Else
    DeclareRoutineBase = "@m" & CStr(Unit.Index) & ".r" & CStr(Node)
  End If
End Function

'Writes a Declare routine's work (Mode) on what is at Base (DBase, SBase: the stage and the start, or ""): a
'record's (Node a Type: EmitRecordTakeWalk) or an array parameter's variable (Node its Dim: EmitTakeOne, the array
'as a record's array member is; 0.0.270).
Private Sub EmitDeclareWalk(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Base As String, ByVal DBase As String, ByVal SBase As String, ByVal Mode As String)
  If (Unit.Nodes(Node).Kind = NODE_DIM) Then
    EmitTakeOne Unit, State, Node, Base, DBase, SBase, Mode
  Else
    EmitRecordTakeWalk Unit, State, Node, Base, DBase, SBase, Mode
  End If
End Sub

'Writes a record's merge or adopt routine (Header: its name and parameters; DBase, SBase: the stage and the start,
'or ""; EmitDeclareRoutines). %dll gets a DLL's array, %slot holds what a stage's array variable holds while the
'library's array routines work on it.
Private Sub EmitTakeRoutine(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Header As String, ByVal DBase As String, ByVal SBase As String, ByVal Mode As String)
  AddLine State, ""
  AddLine State, "define internal void " & Header & " {"
  AddLine State, "entry:"
  AddLine State, "  %kept = alloca i8"
  AddLine State, "  %dll = alloca ptr"
  AddLine State, "  %slot = alloca ptr"
  AddLine State, "  %flagp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %flag0 = load i8, ptr %flagp"
  AddLine State, "  store i8 %flag0, ptr %kept"
  AddLine State, "  store i8 0, ptr %flagp"
  EmitDeclareWalk Unit, State, TypeNode, "%r", DBase, SBase, Mode
  AddLine State, "  %keptend = load i8, ptr %kept"
  AddLine State, "  store i8 %keptend, ptr %flagp"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Returns Name when Given is not empty, else "" (a place of the stage or the start, which only some routines have).
Private Function WhenGiven(ByVal Given As String, ByVal Name As String) As String
  If (Len(Given) > 0) Then WhenGiven = Name
End Function

'Writes, inside a record's routine for a Declare (EmitDeclareRoutines; Mode its kind), its work on the record
'(TypeNode) at Base; DBase and SBase are the stage the DLL got and the start, the stage as it was made (0.0.288):
'- stage, before the call: each String in the stage becomes a copy of the call's own (@ube.text.stage, also in a
'  Variant: @ube.text.stagevariant), each dynamic array whose elements hold Strings or records with Strings or arrays
'  gets a stage of its own (EmitDeclareArray), into DBase and SBase (anding the success into %ok).
'- merge, after the call: each String, number or Variant, slot by slot: where the stage differs from the start (a
'  String's address or the characters of the copy the DLL got), the DLL changed it and that goes into the place,
'  whatever the program did meanwhile (the DLL's result, as VB6's copy back gives it; agent's decision, 2026-12-20):
'  a String as a copy of the text it points at, the String the place holds freed (the library's StringTakeUnits);
'  numbers as they are (@ube.stage.bytes); a Variant as a whole (@ube.stage.variant). Every other place keeps what
'  the program left in it: its own String, or what a callback assigned during the call (the owner's decision,
'  2026-12-20: the assignment the program wrote takes effect). A failed copy (error 7) leaves that String as it was
'  and raises, the others are still merged. Each dynamic array: EmitDeclareArray.
'- adopt (no DBase): the record's bytes came from a DLL (an element of an array it put in another record): each
'  String becomes a copy of the UTF-16 text it points at (the library's StringFromUnits), each dynamic array UBE's
'  copy of the DLL's SAFEARRAY there, adopted in turn; a Variant Empty, its bytes being OLE's.
'- fits ands whether each dynamic array's bounds fit a SAFEARRAY into %ok; lock and unlock each array (also in the
'  records of arrays).
'- discard: the blocks the call locked unlocked, without merging (EmitDeclareArray).
'A Variant goes as its bytes with its String a copy of the call's own, and nothing in it is made UBE's but that String
'(the owner's choice, 2026-12-19, "Simple meaning"; 0.0.269). The checks refuse objects in such a record.
Private Sub EmitRecordTakeWalk(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Base As String, ByVal DBase As String, ByVal SBase As String, ByVal Mode As String)
  Dim Member As Long
  Dim Place As String
  Dim DPlace As String
  Dim SPlace As String
  Dim Loop1 As String
  Dim Element As String
  Dim Stride As Long
  Dim Walks As Boolean
  Dim Takes As Boolean
  Dim Texts As Boolean
  Dim Offset As String

  Takes = ((Mode = "merge") Or (Mode = "adopt"))
  Texts = (Takes Or (Mode = "stage"))
  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    If (Unit.Nodes(Member).Kind = NODE_DIM) Then
      Walks = False
      If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
        Walks = True
      ElseIf (Unit.Nodes(Member).Flags = TYPE_STRING) Then
        Walks = Texts
        Stride = 8
      ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
        If IsVariantRecord(Unit, Unit.Nodes(Member).Record) Then
          'A Variant: its String staged, it merged as a whole (EmitTakeOne); one from a DLL's array is Empty.
          Walks = Texts
        Else
          Walks = RecordHasArrays(Unit, Unit.Nodes(Member).Record)
          If Texts Then Walks = (Walks Or RecordHasStrings(Unit, Unit.Nodes(Member).Record))
        End If
        Stride = Unit.Nodes(Unit.Nodes(Member).Record).Size
      End If
      If (Walks Or (Mode = "merge")) Then
        Offset = CStr(Unit.Nodes(Member).Offset)
        Place = NewTemp(State)
        AddLine State, "  " & Place & " = getelementptr i8, ptr " & Base & ", i64 " & Offset
        DPlace = ""
        SPlace = ""
        If (Len(DBase) > 0) Then
          AddLine State, "  " & Place & ".d = getelementptr i8, ptr " & DBase & ", i64 " & Offset
          DPlace = Place & ".d"
        End If
        If (Len(SBase) > 0) Then
          AddLine State, "  " & Place & ".s = getelementptr i8, ptr " & SBase & ", i64 " & Offset
          SPlace = Place & ".s"
        End If
        If Not Walks Then
          'Numbers, a Variant's bytes, records of them: copied when the DLL changed them.
          AddLine State, "  call void @ube.stage.bytes(ptr " & Place & ", ptr " & DPlace & ", ptr " & SPlace & ", i64 " & CStr(MemberBytes(Unit, Member)) & ")"
        ElseIf ((Unit.Nodes(Member).Bounds <> 0) And (Unit.Nodes(Member).Bounds <> DYNAMIC_BOUNDS)) Then
          Loop1 = EmitLoopStart(State)
          Element = NewTemp(State)
          AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(Stride)
          AddLine State, "  " & Element & " = getelementptr i8, ptr " & Place & ", i64 " & Element & ".at"
          If (Len(DPlace) > 0) Then AddLine State, "  " & Element & ".d = getelementptr i8, ptr " & DPlace & ", i64 " & Element & ".at"
          If (Len(SPlace) > 0) Then AddLine State, "  " & Element & ".s = getelementptr i8, ptr " & SPlace & ", i64 " & Element & ".at"
          EmitTakeOne Unit, State, Member, Element, WhenGiven(DPlace, Element & ".d"), WhenGiven(SPlace, Element & ".s"), Mode
          EmitLoopEnd State, Loop1, CStr(Unit.Nodes(Member).Size \ Stride)
        Else
          EmitTakeOne Unit, State, Member, Place, DPlace, SPlace, Mode
        End If
      End If
    End If
    Member = Unit.Nodes(Member).NextSibling
  Loop
End Sub

'Returns the bytes a member of a record takes (as LayoutType in modCheck lays them out).
Private Function MemberBytes(Unit As SourceUnit, ByVal Member As Long) As Long
  If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
    MemberBytes = 8
  ElseIf (Unit.Nodes(Member).Bounds <> 0) Then
    MemberBytes = Unit.Nodes(Member).Size
  ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    MemberBytes = Unit.Nodes(Unit.Nodes(Member).Record).Size
  Else
    MemberBytes = (TypeBits(Unit.Nodes(Member).Flags) \ 8)
  End If
End Function

'Writes the work of EmitRecordTakeWalk (Mode) on one member or element at Place (DPlace, SPlace: its stage's and
'start's, or ""): a dynamic array (EmitDeclareArray), a record (walked), or a String (EmitElementWork).
Private Sub EmitTakeOne(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal DPlace As String, ByVal SPlace As String, ByVal Mode As String)
  If (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
    EmitDeclareArray Unit, State, Member, Place, DPlace, SPlace, Mode
  ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    If IsVariantRecord(Unit, Unit.Nodes(Member).Record) Then
      EmitVariantWork Unit, State, Place, DPlace, SPlace, Mode
      Exit Sub
    End If
    EmitRecordTakeWalk Unit, State, Unit.Nodes(Member).Record, Place, DPlace, SPlace, Mode
  Else
    EmitElementWork Unit, State, Member, Place, DPlace, SPlace, Mode
  End If
End Sub

'Writes the work of EmitRecordTakeWalk (Mode) on a Variant at Place (DPlace, SPlace: its stage's and start's): adopt
'makes the DLL's bytes Empty; stage gives its String a copy of the call's own (@ube.text.stagevariant); merge takes
'the DLL's change as a whole (@ube.stage.variant), its error 7 joining %kept.
Private Sub EmitVariantWork(Unit As SourceUnit, State As EmitState, ByVal Place As String, ByVal DPlace As String, ByVal SPlace As String, ByVal Mode As String)
  Dim Name As String

  Name = NewTemp(State)
  Select Case Mode
    Case "adopt"
      AddLine State, "  store [24 x i8] zeroinitializer, ptr " & Place
    Case "stage"
      UsesVariantStage = True
      AddLine State, "  " & Name & ".ok = call i1 @ube.text.stagevariant(ptr %tx, ptr " & DPlace & ", ptr " & SPlace & ", ptr " & ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")"
      EmitAndOk State, Name & ".ok"
    Case "merge"
      AddLine State, "  call void @ube.stage.variant(ptr %ctx, ptr " & Place & ", ptr " & DPlace & ", ptr " & SPlace & ", ptr %tx, ptr " & _
        ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ", ptr " & _
        ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringtakeunits"), False) & ")"
      AddLine State, "  " & Name & ".raised = load i8, ptr %flagp"
      AddLine State, "  " & Name & ".kept = load i8, ptr %kept"
      AddLine State, "  " & Name & ".both = or i8 " & Name & ".kept, " & Name & ".raised"
      AddLine State, "  store i8 " & Name & ".both, ptr %kept"
      AddLine State, "  store i8 0, ptr %flagp"
  End Select
End Sub

'Writes the work of EmitRecordTakeWalk (Mode) on a dynamic array member (Member) at Place, the program's array
'variable; DPlace and SPlace are the stage's and the start's (0.0.288). An array whose elements hold Strings or
'Variants or records with Strings or arrays (ElementsNeedRelease) gets a stage of its own (@ube.stage.make), so the DLL never
'writes into the program's elements; one of numbers is shared, the stage holding the program's block. Each block of
'the program's is locked during the call (lock: @ube.array.hold; fits checks its bounds first).
'merge: the block the call locked (orig) is known from the stage or the start; Erase and ReDim of it give error 10,
'but a record copied over the record holding it takes it out of the place (VB6, measured: no error), and an array
'empty during the call may get one (ReDim). When the stage still holds what it was made with: if the place still
'holds orig, orig is unlocked and each element merged with its stage and start; else the program's new array stays
'and orig is dropped (freed by the one that unlocks it last). The stage is given back. When the DLL put another
'array there (or none), its change wins: a new array of the program's is given back first, then the DLL's array is
'taken over as UBE's (@ube.array.taken), the stage and orig's elements and block freed; an array of another
'element size is error 13, a block still locked by another error 10, no memory error 7: orig stays, its elements
'merged; an array of Variants is not taken (EmitDeclareVariantArray: error 13, the elements merged). discard (the DLL replaced the array of records this one is in): the stage given back, orig unlocked or
'dropped. adopt: the place holds a DLL's SAFEARRAY (or null), made UBE's.
Private Sub EmitDeclareArray(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal DPlace As String, ByVal SPlace As String, ByVal Mode As String)
  Dim Name As String
  Dim Label As String
  Dim Elements As Boolean
  Dim Inner As Boolean
  Dim Size As String
  Dim Texts As Boolean
  Dim Variants As Boolean

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then Variants = IsVariantRecord(Unit, Unit.Nodes(Member).Record)
  If (Variants And (Mode = "adopt")) Then
    EmitDeclareVariantArray Unit, State, Member, Name, Place
    Exit Sub
  End If
  Elements = ElementsNeedRelease(Unit, Member)
  If (Unit.Nodes(Member).Flags = TYPE_RECORD) And Not Variants Then Inner = RecordHasArrays(Unit, Unit.Nodes(Member).Record)
  'Elements whose Strings (also in their records and Variants) get copies of the call's own, or whose records' arrays
  'stages.
  If ((Unit.Nodes(Member).Flags = TYPE_STRING) Or Variants) Then
    Texts = True
    Elements = True
  ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    Texts = (Inner Or RecordHasStrings(Unit, Unit.Nodes(Member).Record))
  End If
  Size = CStr(ElementBytes(Unit, Member))
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
  Select Case Mode
    Case "fits"
      AddLine State, "  " & Name & ".fits = call i1 @ube.array.fits(ptr " & Name & ".block)"
      EmitAndOk State, Name & ".fits"
      If Inner Then EmitEachElement Unit, State, Member, Name & ".block", "", "", Mode
    Case "lock"
      AddLine State, "  call void @ube.array.hold(ptr " & Name & ".block)"
      If Inner Then EmitEachElement Unit, State, Member, Name & ".block", "", "", Mode
    Case "unlock"
      AddLine State, "  call void @ube.array.unhold(ptr " & Name & ".block)"
      If Inner Then EmitEachElement Unit, State, Member, Name & ".block", "", "", Mode
    Case "stage"
      If Elements Then
        AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".block, null"
        AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".make, label %" & Label & ".next"
        AddLine State, Label & ".make:"
        AddLine State, "  " & Name & ".made = call i1 @ube.stage.make(ptr %tx, ptr " & Name & ".block, ptr %out)"
        EmitAndOk State, Name & ".made"
        AddLine State, "  br i1 " & Name & ".made, label %" & Label & ".fill, label %" & Label & ".next"
        AddLine State, Label & ".fill:"
        AddLine State, "  " & Name & ".stage = load ptr, ptr %out"
        AddLine State, "  store ptr " & Name & ".stage, ptr " & DPlace
        AddLine State, "  store ptr " & Name & ".stage, ptr " & SPlace
        If Texts Then
          EmitStageRegions State, Name, Name & ".stage", Size
          EmitEachElement Unit, State, Member, Name & ".block", Name & ".dr", Name & ".sr", Mode
        End If
        AddLine State, "  br label %" & Label & ".next"
        AddLine State, Label & ".next:"
      End If
    Case "merge", "discard"
      'Name.orig is the block the call locked (the stage keeps it at BLOCK_WAITING; a shared one is the start), Name.block
      'what the place holds now: another when a callback copied a record over the one holding the array (which only
      'takes a locked array out of its place), or gave an array that was empty during the call its own (ReDim).
      AddLine State, "  " & Name & ".stage = load ptr, ptr " & SPlace
      If Elements Then
        AddLine State, "  " & Name & ".staged0 = icmp ne ptr " & Name & ".stage, null"
        AddLine State, "  br i1 " & Name & ".staged0, label %" & Label & ".origin, label %" & Label & ".noorigin"
        AddLine State, Label & ".origin:"
        AddLine State, "  " & Name & ".ownp = getelementptr i8, ptr " & Name & ".stage, i64 " & CStr(BLOCK_WAITING)
        AddLine State, "  " & Name & ".own = load ptr, ptr " & Name & ".ownp"
        AddLine State, "  br label %" & Label & ".origdone"
        AddLine State, Label & ".noorigin:"
        AddLine State, "  br label %" & Label & ".origdone"
        AddLine State, Label & ".origdone:"
        AddLine State, "  " & Name & ".orig = phi ptr [ " & Name & ".own, %" & Label & ".origin ], [ null, %" & Label & ".noorigin ]"
      Else
        AddLine State, "  " & Name & ".orig = getelementptr i8, ptr " & Name & ".stage, i64 0"
      End If
      AddLine State, "  " & Name & ".replaced = icmp ne ptr " & Name & ".block, " & Name & ".orig"
      If (Mode = "discard") Then
        'The DLL replaced the array of records this one is in: the stage is given back, and the block the call
        'locked unlocked (given back by the last one when it is out of its place).
        If Elements Then EmitStageDrop Unit, State, Member, Name & "v", Name & ".stage", Name & ".orig", Size, Inner
        AddLine State, "  br i1 " & Name & ".replaced, label %" & Label & ".dropped, label %" & Label & ".held"
        AddLine State, Label & ".dropped:"
        EmitOrigDrop Unit, State, Member, Name, Elements
        AddLine State, "  br label %" & Label & ".next"
        AddLine State, Label & ".held:"
        AddLine State, "  call void @ube.array.unhold(ptr " & Name & ".orig)"
        AddLine State, "  br label %" & Label & ".next"
        AddLine State, Label & ".next:"
        Exit Sub
      End If
      AddLine State, "  " & Name & ".dllp = load ptr, ptr " & DPlace
      AddLine State, "  " & Name & ".unchanged = icmp eq ptr " & Name & ".dllp, " & Name & ".stage"
      AddLine State, "  br i1 " & Name & ".unchanged, label %" & Label & ".same, label %" & Label & ".changed"
      AddLine State, Label & ".same:"
      AddLine State, "  br i1 " & Name & ".replaced, label %" & Label & ".dropped, label %" & Label & ".kept0"
      'The program replaced the array during the call and the DLL left it: the program's stays (as any assignment of a
      'callback, the owner's decision, 2026-12-20); the stage and the block the call locked are given back, the block
      'only by the one that unlocks it last.
      AddLine State, Label & ".dropped:"
      If Elements Then EmitStageDrop Unit, State, Member, Name & "y", Name & ".stage", Name & ".orig", Size, Inner
      EmitOrigDrop Unit, State, Member, Name, Elements
      AddLine State, "  br label %" & Label & ".next"
      'Each element merged with its stage and start, then the stage given back.
      AddLine State, Label & ".kept0:"
      AddLine State, "  call void @ube.array.unhold(ptr " & Name & ".orig)"
      If Elements Then EmitStageMerge Unit, State, Member, Name & "u", Name & ".stage", Name & ".orig", Size
      AddLine State, "  br label %" & Label & ".next"
      'The DLL changed the array: its change wins. An array the program put in the place meanwhile is given back
      'first and the call's block put back, so the place holds what the call started with.
      AddLine State, Label & ".changed:"
      AddLine State, "  br i1 " & Name & ".replaced, label %" & Label & ".putback, label %" & Label & ".changed2"
      AddLine State, Label & ".putback:"
      EmitBlockRelease Unit, State, Member, Name & "z", Name & ".block", Elements, False
      AddLine State, "  store ptr " & Name & ".orig, ptr " & Place
      AddLine State, "  br label %" & Label & ".changed2"
      AddLine State, Label & ".changed2:"
      If Variants Then
        'UBE takes no array of Variants from a DLL (0.0.269): the elements merged with the stage as when the DLL left
        'the array, the DLL's array given back (@ube.array.keep, which unlocks the call's block), error 13.
        EmitStageMerge Unit, State, Member, Name & "t", Name & ".stage", Name & ".orig", Size
        AddLine State, "  store ptr " & Name & ".dllp, ptr %slot"
        AddLine State, "  " & Name & ".result = call i32 @ube.array.keep(ptr %slot, ptr " & Name & ".orig)"
        AddLine State, "  " & Name & ".failed = icmp ne i32 " & Name & ".result, 0"
        AddLine State, "  br i1 " & Name & ".failed, label %" & Label & ".raise, label %" & Label & ".next"
        AddLine State, Label & ".raise:"
        EmitDeclareArrayError State, Name
      ElseIf Elements Then
        'The DLL's array taken over (@ube.array.taken unlocks the call's block).
        AddLine State, "  store ptr " & Name & ".dllp, ptr %slot"
        AddLine State, "  store ptr null, ptr %dll"
        AddLine State, "  " & Name & ".result = call i32 @ube.array.taken(ptr %slot, ptr " & Name & ".orig, i64 " & Size & ", ptr %dll, ptr %tx)"
        AddLine State, "  switch i32 " & Name & ".result, label %" & Label & ".fail [ i32 0, label %" & Label & ".kept i32 1, label %" & Label & ".replaced2 i32 2, label %" & Label & ".emptied ]"
        'Replaced: the new elements made UBE's, the DLL's array given back; then the stage (and the stages and locks
        'of its records' arrays), and the old elements and block.
        AddLine State, Label & ".replaced2:"
        AddLine State, "  " & Name & ".new = load ptr, ptr %slot"
        EmitEachElement Unit, State, Member, Name & ".new", "", "", "adopt"
        AddLine State, "  " & Name & ".dll = load ptr, ptr %dll"
        AddLine State, "  call void @ube.library.destroyarray(ptr " & Name & ".dll)"
        AddLine State, "  br label %" & Label & ".emptied"
        AddLine State, Label & ".emptied:"
        EmitStageDrop Unit, State, Member, Name & "x", Name & ".stage", Name & ".orig", Size, Inner
        EmitBlockRelease Unit, State, Member, Name & "w", Name & ".orig", True, True
        AddLine State, "  " & Name & ".now = load ptr, ptr %slot"
        AddLine State, "  store ptr " & Name & ".now, ptr " & Place
        AddLine State, "  br label %" & Label & ".next"
        'Kept (the DLL put the program's own block there, or an error): the program's array stays, its elements merged
        'with the stage as when the DLL left the array.
        AddLine State, Label & ".kept:"
        EmitStageMerge Unit, State, Member, Name & "t", Name & ".stage", Name & ".orig", Size
        AddLine State, "  br label %" & Label & ".next"
        AddLine State, Label & ".fail:"
        EmitStageMerge Unit, State, Member, Name & "s", Name & ".stage", Name & ".orig", Size
        EmitDeclareArrayError State, Name
      Else
        AddLine State, "  store ptr " & Name & ".dllp, ptr %slot"
        AddLine State, "  " & Name & ".result = call i32 @ube.array.taken(ptr %slot, ptr " & Name & ".orig, i64 " & Size & ", ptr null, ptr %tx)"
        AddLine State, "  " & Name & ".now = load ptr, ptr %slot"
        AddLine State, "  store ptr " & Name & ".now, ptr " & Place
        AddLine State, "  " & Name & ".failed = icmp ne i32 " & Name & ".result, 0"
        AddLine State, "  br i1 " & Name & ".failed, label %" & Label & ".raise, label %" & Label & ".next"
        AddLine State, Label & ".raise:"
        EmitDeclareArrayError State, Name
      End If
      AddLine State, Label & ".next:"
    Case "adopt"
      'The place holds a DLL's SAFEARRAY (or null), made UBE's. An error joins %kept.
      If Not Elements Then
        AddLine State, "  " & Name & ".result = call i32 @ube.array.taken(ptr " & Place & ", ptr null, i64 " & Size & ", ptr null, ptr null)"
        AddLine State, "  " & Name & ".failed = icmp ne i32 " & Name & ".result, 0"
        AddLine State, "  br i1 " & Name & ".failed, label %" & Label & ".raise, label %" & Label & ".next"
      Else
        AddLine State, "  store ptr null, ptr %dll"
        AddLine State, "  " & Name & ".result = call i32 @ube.array.taken(ptr " & Place & ", ptr null, i64 " & Size & ", ptr %dll, ptr null)"
        AddLine State, "  switch i32 " & Name & ".result, label %" & Label & ".raise [ i32 0, label %" & Label & ".next i32 1, label %" & Label & ".replaced i32 2, label %" & Label & ".next ]"
        AddLine State, Label & ".replaced:"
        AddLine State, "  " & Name & ".new = load ptr, ptr " & Place
        EmitEachElement Unit, State, Member, Name & ".new", "", "", "adopt"
        AddLine State, "  " & Name & ".dll = load ptr, ptr %dll"
        AddLine State, "  call void @ube.library.destroyarray(ptr " & Name & ".dll)"
        AddLine State, "  br label %" & Label & ".next"
      End If
      AddLine State, Label & ".raise:"
      EmitDeclareArrayError State, Name
      AddLine State, Label & ".next:"
  End Select
End Sub

'Writes the merge of an array's elements with its stage (Stage, null: none; it stays in the call's store) and start, for
'EmitDeclareArray (Name: a new temporary; Orig the program's block the stage was made from).
Private Sub EmitStageMerge(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Name As String, ByVal Stage As String, ByVal Orig As String, ByVal Size As String)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Stage & ", null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".walk, label %" & Label & ".walked"
  AddLine State, Label & ".walk:"
  EmitStageRegions State, Name, Stage, Size
  EmitEachElement Unit, State, Member, Orig, Name & ".dr", Name & ".sr", "merge"
  AddLine State, "  br label %" & Label & ".walked"
  AddLine State, Label & ".walked:"
End Sub

'Writes what leaves an array's stage (Stage, null: none; Orig the program's block it was made from) without
'merging it, for EmitDeclareArray (Name: a new temporary): the arrays in its records (Inner) are discarded, the
'blocks the call locked unlocked (the stage stays in the call's store).
Private Sub EmitStageDrop(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Name As String, ByVal Stage As String, ByVal Orig As String, ByVal Size As String, ByVal Inner As Boolean)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Stage & ", null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".drop, label %" & Label & ".dropped"
  AddLine State, Label & ".drop:"
  If Inner Then
    EmitStageRegions State, Name, Stage, Size
    EmitEachElement Unit, State, Member, Orig, "", Name & ".sr", "discard"
  End If
  AddLine State, "  br label %" & Label & ".dropped"
  AddLine State, Label & ".dropped:"
End Sub

'Writes, for an array a call locked that the program took out of its place during the call (EmitDeclareArray; Name:
'its temporaries, Name.orig the block, null for none), its unlock; the one that unlocks it last gives it back with
'what its elements hold (Elements; @ube.array.drop), the block itself once the call's store is given back.
Private Sub EmitOrigDrop(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Name As String, ByVal Elements As Boolean)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".hasorig = icmp ne ptr " & Name & ".orig, null"
  AddLine State, "  br i1 " & Name & ".hasorig, label %" & Label & ".droporig, label %" & Label & ".origgone"
  AddLine State, Label & ".droporig:"
  AddLine State, "  " & Name & ".last = call i1 @ube.array.drop(ptr " & Name & ".orig)"
  AddLine State, "  br i1 " & Name & ".last, label %" & Label & ".freeorig, label %" & Label & ".origgone"
  AddLine State, Label & ".freeorig:"
  If Elements Then EmitEachElement Unit, State, Member, Name & ".orig", "", "", "release"
  AddLine State, "  call void @ube.text.defer(ptr %tx, ptr " & Name & ".orig)"
  AddLine State, "  br label %" & Label & ".origgone"
  AddLine State, Label & ".origgone:"
End Sub

'Writes the giving back of an array's block (Block, null: none) with what its elements hold (Elements), the block
'itself at once or, when the DLL may have seen it (Later), when the call's store is given back (@ube.text.defer), for
'EmitDeclareArray (Name: a new temporary).
Private Sub EmitBlockRelease(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Name As String, ByVal Block As String, ByVal Elements As Boolean, ByVal Later As Boolean)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Block & ", null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".free, label %" & Label & ".freed"
  AddLine State, Label & ".free:"
  If Elements Then EmitEachElement Unit, State, Member, Block, "", "", "release"
  If Later Then
    AddLine State, "  call void @ube.text.defer(ptr %tx, ptr " & Block & ")"
  Else
    AddLine State, "  call void @ube.array.free(ptr " & Block & ")"
  End If
  AddLine State, "  br label %" & Label & ".freed"
  AddLine State, Label & ".freed:"
End Sub

'Writes the addresses of the two element regions of a stage (Stage, @ube.stage.make): Name.sr the start's (kept 8
'bytes after BLOCK_WAITING), Name.dr the stage's, just before it (ElementSize bytes for each element).
Private Sub EmitStageRegions(State As EmitState, ByVal Name As String, ByVal Stage As String, ByVal ElementSize As String)
  AddLine State, "  " & Name & ".srp = getelementptr i8, ptr " & Stage & ", i64 " & CStr(BLOCK_WAITING + 8)
  AddLine State, "  " & Name & ".sr = load ptr, ptr " & Name & ".srp"
  AddLine State, "  " & Name & ".totp = getelementptr i8, ptr " & Stage & ", i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Name & ".tot = load i64, ptr " & Name & ".totp"
  AddLine State, "  " & Name & ".bytes = mul i64 " & Name & ".tot, " & ElementSize
  AddLine State, "  " & Name & ".back = sub i64 0, " & Name & ".bytes"
  AddLine State, "  " & Name & ".dr = getelementptr i8, ptr " & Name & ".sr, i64 " & Name & ".back"
End Sub

'Writes the error (Name.result) of an array routine in a Declare's routine, joined to %kept, and a branch to
'Name's next label.
Private Sub EmitDeclareArrayError(State As EmitState, ByVal Name As String)
  If State.RecordsErrors Then
    AddLine State, "  call void @ube.seterror.record(ptr %ctx, i32 " & Name & ".result)"
  Else
    AddLine State, "  call void @ube.seterror(ptr %ctx, i32 " & Name & ".result)"
  End If
  AddLine State, "  store i8 1, ptr %kept"
  AddLine State, "  br label %" & Mid$(Name, 2) & ".next"
End Sub

'Writes the adopt of a dynamic Variant array in a record a DLL made (Place; Name: a new temporary): UBE takes no array
'of Variants from a DLL (0.0.269): the DLL's array is given back and the member left empty, error 13 joining %kept.
'(A Variant array a Declare gets is staged as any other array of texts, EmitDeclareArray.)
Private Sub EmitDeclareVariantArray(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Name As String, ByVal Place As String)
  Dim Label As String

  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".result = call i32 @ube.array.keep(ptr " & Place & ", ptr null)"
  AddLine State, "  " & Name & ".failed = icmp ne i32 " & Name & ".result, 0"
  AddLine State, "  br i1 " & Name & ".failed, label %" & Label & ".raise, label %" & Label & ".next"
  AddLine State, Label & ".raise:"
  EmitDeclareArrayError State, Name
  AddLine State, Label & ".next:"
End Sub

'Writes %ok = %ok and Value (a fits or stage routine).
Private Sub EmitAndOk(State As EmitState, ByVal Value As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".ok = load i1, ptr %ok"
  AddLine State, "  " & Name & ".both = and i1 " & Name & ".ok, " & Value
  AddLine State, "  store i1 " & Name & ".both, ptr %ok"
End Sub

'Writes Mode's work (EmitElementWork) on every element of the dynamic array (Member) whose block is Block (null:
'none); DRegion and SRegion (or ""): the elements of its stage and start, in the same order.
Private Sub EmitEachElement(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Block As String, ByVal DRegion As String, ByVal SRegion As String, ByVal Mode As String)
  Dim Name As String
  Dim Label As String
  Dim Loop1 As String
  Dim Element As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Block & ", null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".count, label %" & Label & ".walked"
  AddLine State, Label & ".count:"
  AddLine State, "  " & Name & ".totalp = getelementptr i8, ptr " & Block & ", i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Name & ".total = load i64, ptr " & Name & ".totalp"
  AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Block & ", i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
  AddLine State, "  " & Name & ".any = icmp ne i64 " & Name & ".total, 0"
  AddLine State, "  br i1 " & Name & ".any, label %" & Label & ".elements, label %" & Label & ".walked"
  AddLine State, Label & ".elements:"
  Loop1 = EmitLoopStart(State)
  Element = NewTemp(State)
  AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(ElementBytes(Unit, Member))
  AddLine State, "  " & Element & " = getelementptr i8, ptr " & Name & ".data, i64 " & Element & ".at"
  If (Len(DRegion) > 0) Then AddLine State, "  " & Element & ".d = getelementptr i8, ptr " & DRegion & ", i64 " & Element & ".at"
  If (Len(SRegion) > 0) Then AddLine State, "  " & Element & ".s = getelementptr i8, ptr " & SRegion & ", i64 " & Element & ".at"
  EmitElementWork Unit, State, Member, Element, WhenGiven(DRegion, Element & ".d"), WhenGiven(SRegion, Element & ".s"), Mode
  EmitLoopEnd State, Loop1, Name & ".total"
  AddLine State, "  br label %" & Label & ".walked"
  AddLine State, Label & ".walked:"
End Sub

'Writes Mode's work on one String or record (Member: a String or a record, or an array of them; Place its address,
'DPlace and SPlace its stage's and start's): merge, adopt or release (give it back; a record by its free routine),
'stage (a String's copy of the call's own), and for a record fits, stage, lock, unlock or discard by the record's
'routine. What the library raises joins %kept.
Private Sub EmitElementWork(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal DPlace As String, ByVal SPlace As String, ByVal Mode As String)
  Dim Name As String
  Dim Label As String
  Dim Record As Long

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    Record = Unit.Nodes(Member).Record
    If IsVariantRecord(Unit, Record) Then
      'A Variant element: its String staged, merged as a whole (EmitVariantWork); nothing to fit, lock or discard.
      Select Case Mode
        Case "stage", "merge", "adopt"
          EmitVariantWork Unit, State, Place, DPlace, SPlace, Mode
          Exit Sub
        Case "fits", "lock", "unlock", "discard"
          Exit Sub
      End Select
    End If
    Select Case Mode
      Case "fits"
        AddLine State, "  " & Name & ".r = call i1 " & RecordRoutine(Unit, State, Record, Mode) & "(ptr " & Place & ")"
        EmitAndOk State, Name & ".r"
        Exit Sub
      Case "stage"
        AddLine State, "  " & Name & ".r = call i1 " & RecordRoutine(Unit, State, Record, Mode) & "(ptr " & Place & ", ptr " & DPlace & ", ptr " & SPlace & ", ptr %tx)"
        EmitAndOk State, Name & ".r"
        Exit Sub
      Case "lock", "unlock"
        AddLine State, "  call void " & RecordRoutine(Unit, State, Record, Mode) & "(ptr " & Place & ")"
        Exit Sub
      Case "discard"
        AddLine State, "  notail call void " & RecordRoutine(Unit, State, Record, "discard") & "(ptr %ctx, ptr " & Place & ", ptr " & SPlace & ", ptr %tx)"
        Exit Sub
      Case "merge"
        AddLine State, "  notail call void " & RecordRoutine(Unit, State, Record, "merge") & "(ptr %ctx, ptr " & Place & ", ptr " & DPlace & ", ptr " & SPlace & ", ptr %tx)"
      Case "adopt"
        AddLine State, "  notail call void " & RecordRoutine(Unit, State, Record, "adopt") & "(ptr %ctx, ptr " & Place & ")"
      Case Else
        AddLine State, "  notail call void " & RecordRoutine(Unit, State, Record, "free") & "(ptr %ctx, ptr " & Place & ")"
        Exit Sub
    End Select
  Else
    Select Case Mode
      Case "stage"
        'A copy of the call's own in the stage and the start (@ube.text.stage).
        AddLine State, "  " & Name & ".ok = call i1 @ube.text.stage(ptr %tx, ptr " & DPlace & ", ptr " & SPlace & ")"
        EmitAndOk State, Name & ".ok"
        Exit Sub
      Case "merge"
        'The stage's text taken when the DLL changed it (its address, or the characters of the copy it got;
        '@ube.merge.text with the library's StringTakeUnits).
        AddLine State, "  call void @ube.merge.text(ptr %ctx, ptr " & Place & ", ptr " & DPlace & ", ptr " & SPlace & ", ptr %tx, ptr " & _
          ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringtakeunits"), False) & ", ptr " & _
          ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")"
      Case "adopt"
        'The DLL's text (0: none) copied: a String of UBE's own; 0 when the copy fails.
        AddLine State, "  " & Name & ".text = load i64, ptr " & Place
        AddLine State, "  " & Name & ".own = call i64 " & ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringfromunits"), False) & "(ptr %ctx, i64 " & Name & ".text)"
        AddLine State, "  store i64 " & Name & ".own, ptr " & Place
      Case Else
        AddLine State, "  " & Name & ".s = load i64, ptr " & Place
        AddLine State, "  store i64 0, ptr " & Place
        AddLine State, "  " & Name & ".set = icmp ne i64 " & Name & ".s, 0"
        AddLine State, "  br i1 " & Name & ".set, label %" & Label & ".free, label %" & Label & ".freed"
        AddLine State, Label & ".free:"
        AddLine State, "  call void " & ProcedureName(Unit, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & "(ptr %ctx, i64 " & Name & ".s)"
        AddLine State, "  br label %" & Label & ".freed"
        AddLine State, Label & ".freed:"
        Exit Sub
    End Select
  End If
  AddLine State, "  " & Name & ".raised = load i8, ptr %flagp"
  AddLine State, "  " & Name & ".kept = load i8, ptr %kept"
  AddLine State, "  " & Name & ".both = or i8 " & Name & ".kept, " & Name & ".raised"
  AddLine State, "  store i8 " & Name & ".both, ptr %kept"
  AddLine State, "  store i8 0, ptr %flagp"
End Sub

'Returns the IR name of the entry the system calls for a procedure that AddressOf names (Procedure: its node
'here, or its copy under a NODE_FOREIGN; T42): named after the procedure in its own module, so it has one
'address wherever it is named. The first module that names it notes it, and writes it after its procedures
'(EmitCallbackEntries); the procedure is noted as called now (Refer), while called procedures are still written.
Private Function CallbackEntry(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long) As String
  CallbackEntry = CallbackName(Unit, Procedure)
  If (InStr(CallbackNames, " " & CallbackEntry & " ") = 0) Then
    CallbackNames = CallbackNames & CallbackEntry & " "
    State.Callbacks = State.Callbacks & CStr(Procedure) & " "
    Refer Unit, State, Procedure
  End If
End Function

'Returns the IR name of a procedure's entry for the system (CallbackEntry).
Private Function CallbackName(Unit As SourceUnit, ByVal Procedure As Long) As String
  CallbackName = "@" & ModulePrefix(Unit, Procedure) & ".cb" & CStr(NumberInModule(Unit, Procedure))
End Function

'Writes the entries the system calls for the procedures AddressOf names in the module (CallbackEntry; T42). An
'entry takes the parameters as the system passes them (no context: Windows x64's convention, or System V's on
'Linux, as the target says), finds the context of the thread it runs on (@ube.thread.context, the target's: the
'main thread's, or one of the thread's own, made the first time with its own stack limit, Err and PerThread
'variables, all empty, and kept until the thread ends; T42 part 2, T43) and calls the procedure with it. A
'thread other than the main one counts in @ube.threads.running while it runs. A result narrower than 32 bits is
'widened to 32 (a C BOOL or int reads eax whole; Byte without a sign). Before the call:
'- without memory for a new thread's context the entry gives 0 (or nothing) and runs nothing;
'- the procedure's frame must fit above the thread's stack limit, else the call is not made, Err and LastError
'  get error 28 (out of stack space), and the entry gives 0.
'After the call, an Err.Raise that left the procedure ends there (it was recorded where it was raised): the
'raising flag is cleared, as a statement's raised exit does, and the error stays in Err and LastError.
Private Sub EmitCallbackEntries(Unit As SourceUnit, State As EmitState)
  Dim Start As Long
  Dim Finish As Long
  Dim Procedure As Long
  Dim Name As String
  Dim Node As Long
  Dim Parameters As String
  Dim Arguments As String
  Dim Returns As String
  Dim Given As String
  Dim Zero As String
  Dim TypeCode As Long

  Start = 2
  Do While (Start <= Len(State.Callbacks))
    Finish = InStr(Start, State.Callbacks, " ")
    If (Finish = 0) Then Exit Do
    Procedure = CLng(Mid$(State.Callbacks, Start, (Finish - Start)))
    Start = (Finish + 1)
    Name = CallbackName(Unit, Procedure)
    Parameters = ""
    Arguments = ""
    Node = Unit.Nodes(Procedure).FirstChild
    Do While (Node <> 0)
      If IsParameter(Unit, Node) Then
        If (Len(Parameters) > 0) Then Parameters = Parameters & ", "
        Parameters = Parameters & ParameterType(Unit, Node) & " %a" & CStr(Node)
        Arguments = Arguments & ", " & ParameterType(Unit, Node) & " %a" & CStr(Node)
      End If
      Node = Unit.Nodes(Node).NextSibling
    Loop
    Returns = ReturnType(Unit, Procedure)
    Given = Returns
    TypeCode = 0
    If (Returns <> "void") Then
      TypeCode = Unit.Nodes(Unit.Nodes(Procedure).Link).Flags
      If ((Returns = "i8") Or (Returns = "i16")) Then Given = "i32"
    End If
    If ((Given = "float") Or (Given = "double")) Then Zero = "0.0" Else Zero = "0"
    AddLine State, ""
    AddLine State, "define internal " & Given & " " & Name & "(" & Parameters & ") noinline {"
    AddLine State, "entry:"
    AddLine State, "  %ctx = call ptr @ube.thread.context()"
    AddLine State, "  %none = icmp eq ptr %ctx, null"
    AddLine State, "  br i1 %none, label %refused, label %found"
    AddLine State, "found:"
    'A thread other than the main one counts while it runs the program's code (@ube.threads.running).
    AddLine State, "  %mainctx = load ptr, ptr @ube.main.ctx"
    AddLine State, "  %other = icmp ne ptr %ctx, %mainctx"
    AddLine State, "  %count = zext i1 %other to i64"
    AddLine State, "  call void @ube.thread.enter(i64 %count)"
    AddLine State, "  %sp = call ptr @llvm.frameaddress.p0(i32 0)"
    AddLine State, "  %at = ptrtoint ptr %sp to i64"
    AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
    AddLine State, "  %limit = load i64, ptr %limitp"
    AddLine State, "  %frame = load i64, ptr " & FrameName(Unit, Procedure)
    AddLine State, "  %need = add i64 %limit, %frame"
    AddLine State, "  %deep = icmp ult i64 %at, %need"
    AddLine State, "  br i1 %deep, label %stack, label %run"
    AddLine State, "stack:"
    EmitSetError State, ERROR_OUT_OF_STACK
    AddLine State, "  %outstack = atomicrmw sub ptr @ube.threads.running, i64 %count seq_cst"
    AddLine State, "  br label %refused"
    AddLine State, "refused:"
    If (Given = "void") Then AddLine State, "  ret void" Else AddLine State, "  ret " & Given & " " & Zero
    AddLine State, "run:"
    If (Returns = "void") Then
      AddLine State, "  notail call void " & ProcedureName(Unit, Procedure, TokenIs(Unit, Unit.Nodes(Procedure).Extra, "main")) & "(ptr %ctx" & Arguments & ")"
    Else
      AddLine State, "  %value = notail call " & Returns & " " & ProcedureName(Unit, Procedure, TokenIs(Unit, Unit.Nodes(Procedure).Extra, "main")) & "(ptr %ctx" & Arguments & ")"
    End If
    AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
    AddLine State, "  store i8 0, ptr %raisingp"
    AddLine State, "  %out = atomicrmw sub ptr @ube.threads.running, i64 %count seq_cst"
    If (Returns = "void") Then
      AddLine State, "  ret void"
    ElseIf (Given <> Returns) Then
      If TypeIsSigned(TypeCode) Then
        AddLine State, "  %wide = sext " & Returns & " %value to i32"
      Else
        AddLine State, "  %wide = zext " & Returns & " %value to i32"
      End If
      AddLine State, "  ret i32 %wide"
    Else
      AddLine State, "  ret " & Returns & " %value"
    End If
    AddLine State, "}"
  Loop
End Sub

'Writes, inside a record routine (EmitRecordRoutines), the work on every String of a record (TypeNode) at
'Base: its String members, the elements of its String arrays, and those of the records and arrays of records
'it holds, one after the other in loops. IsCopy: copy each (EmitStringCopyInPlace), else free it. A Variant that
'holds a Long128 has its high bits where Text is, no String (VARIANT_LONG128): a copy keeps them as they are,
'a free makes the Variant Empty.
Private Sub EmitRecordWalk(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Base As String, ByVal IsCopy As Boolean)
  Dim Member As Long
  Dim Place As String
  Dim Element As String
  Dim Loop1 As String
  Dim Stride As Long
  Dim Holds As Boolean
  Dim Wide As String

  If IsVariantRecord(Unit, TypeNode) Then
    EmitVariantObjectWalk State, Base, IsCopy
    Wide = NewTemp(State)
    AddLine State, "  " & Wide & ".kind = load i16, ptr " & Base
    AddLine State, "  " & Wide & ".isarray = icmp uge i16 " & Wide & ".kind, " & CStr(VARIANT_ARRAY)
    AddLine State, "  br i1 " & Wide & ".isarray, label %" & Mid$(Wide, 2) & ".array, label %" & Mid$(Wide, 2) & ".scalar"
    AddLine State, Mid$(Wide, 2) & ".array:"
    If IsCopy Then
      'Its own copy of the array (Text is 0), or Empty when a copy before it failed.
      AddLine State, "  call void @ube.variant.dup(ptr %ctx, ptr " & Base & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), False) & ", ptr %failed)"
    Else
      'With the program's own stack limit meanwhile, for a Class_Terminate of an object in it.
      AddLine State, "  store i64 %limit, ptr %limitp"
      AddLine State, "  call void @ube.variant.clear(ptr %ctx, ptr " & Base & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & ")"
      AddLine State, "  store i64 %lower, ptr %limitp"
    End If
    AddLine State, "  br label %" & Mid$(Wide, 2) & ".done"
    AddLine State, Mid$(Wide, 2) & ".scalar:"
    AddLine State, "  " & Wide & ".wide = icmp eq i16 " & Wide & ".kind, " & CStr(VARIANT_LONG128)
    AddLine State, "  br i1 " & Wide & ".wide, label %" & Mid$(Wide, 2) & ".long128, label %" & Mid$(Wide, 2) & ".text"
    AddLine State, Mid$(Wide, 2) & ".long128:"
    If Not IsCopy Then
      AddLine State, "  " & Wide & ".numberp = getelementptr i8, ptr " & Base & ", i64 8"
      AddLine State, "  " & Wide & ".textp = getelementptr i8, ptr " & Base & ", i64 16"
      AddLine State, "  store i16 0, ptr " & Base
      AddLine State, "  store i64 0, ptr " & Wide & ".numberp"
      AddLine State, "  store i64 0, ptr " & Wide & ".textp"
    End If
    AddLine State, "  br label %" & Mid$(Wide, 2) & ".done"
    AddLine State, Mid$(Wide, 2) & ".text:"
  End If
  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    Holds = False
    If (Unit.Nodes(Member).Kind <> NODE_DIM) Then
      'Not a member.
    ElseIf (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS) Then
      Place = NewTemp(State)
      AddLine State, "  " & Place & " = getelementptr i8, ptr " & Base & ", i64 " & CStr(Unit.Nodes(Member).Offset)
      EmitDynamicMemberWalk Unit, State, Member, Place, IsCopy
    ElseIf (Unit.Nodes(Member).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Member).Flags = TYPE_STRING) Or (Unit.Nodes(Member).Flags = TYPE_OBJECT)) Then
        Holds = True
        Stride = 8
      ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
        Holds = RecordNeedsRoutines(Unit, Unit.Nodes(Member).Record)
        Stride = Unit.Nodes(Unit.Nodes(Member).Record).Size
      End If
    End If
    If Holds Then
      Place = NewTemp(State)
      AddLine State, "  " & Place & " = getelementptr i8, ptr " & Base & ", i64 " & CStr(Unit.Nodes(Member).Offset)
      If (Unit.Nodes(Member).Bounds <> 0) Then
        Loop1 = EmitLoopStart(State)
        Element = NewTemp(State)
        AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(Stride)
        AddLine State, "  " & Element & " = getelementptr i8, ptr " & Place & ", i64 " & Element & ".at"
        EmitStringOrRecord Unit, State, Member, Element, IsCopy
        EmitLoopEnd State, Loop1, CStr(Unit.Nodes(Member).Size \ Stride)
      Else
        EmitStringOrRecord Unit, State, Member, Place, IsCopy
      End If
    End If
    Member = Unit.Nodes(Member).NextSibling
  Loop
  If (Len(Wide) > 0) Then
    AddLine State, "  br label %" & Mid$(Wide, 2) & ".done"
    AddLine State, Mid$(Wide, 2) & ".done:"
  End If
End Sub

'Writes, inside a record routine (EmitRecordWalk), the work on the object a Variant at Base may hold (Kind 9,
'its address in Number; std-lib\Variants.bas): a copy gets one more reference to it (which cannot fail); a free
'makes the Variant Empty, then lets go of the reference (with the program's own stack limit meanwhile, for a
'Class_Terminate that runs, as EmitStringOrRecord does).
Private Sub EmitVariantObjectWalk(State As EmitState, ByVal Base As String, ByVal IsCopy As Boolean)
  Dim Name As String
  Dim Label As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".kind = load i16, ptr " & Base
  AddLine State, "  " & Name & ".isobject = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
  AddLine State, "  br i1 " & Name & ".isobject, label %" & Label & ".object, label %" & Label & ".done"
  AddLine State, Label & ".object:"
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Base & ", i64 8"
  AddLine State, "  " & Name & ".o = load i64, ptr " & Name & ".numberp"
  If IsCopy Then
    AddLine State, "  call void @ube.obj.addref(i64 " & Name & ".o)"
  Else
    AddLine State, "  store i16 0, ptr " & Base
    AddLine State, "  store i64 0, ptr " & Name & ".numberp"
    AddLine State, "  store i64 %limit, ptr %limitp"
    AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".o)"
    AddLine State, "  store i64 %lower, ptr %limitp"
  End If
  AddLine State, "  br label %" & Label & ".done"
  AddLine State, Label & ".done:"
End Sub

'Writes, inside a record routine (EmitRecordWalk), the work on a dynamic array in the record (Member: its Dim;
'Place: the address of its place). Free: the place is emptied, and its block given back after the Strings and
'records in it, unless the block is locked (an element of it is passed ByRef or a With is on one): then it is
'left to that, so its elements stay valid (VB6 gives no error either, measured 2026-12-09). Copy: the place
'holds the other record's block (its bytes were copied); it gets a copy of its own (@ube.array.clone) whose
'Strings and records are copied in turn. Without memory the place is emptied, error 7 is raised and the rest
'of the record is emptied (%failed), as for a String that cannot be copied.
Private Sub EmitDynamicMemberWalk(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal IsCopy As Boolean)
  Dim Name As String
  Dim Label As String
  Dim Loop1 As String
  Dim Element As String
  Dim Block As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".block, null"
  If IsCopy Then
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".check, label %" & Label & ".done"
    AddLine State, Label & ".check:"
    AddLine State, "  " & Name & ".f = load i8, ptr %failed"
    AddLine State, "  " & Name & ".isf = icmp ne i8 " & Name & ".f, 0"
    AddLine State, "  br i1 " & Name & ".isf, label %" & Label & ".none, label %" & Label & ".clone"
    AddLine State, Label & ".clone:"
    AddLine State, "  " & Name & ".new = call ptr @ube.array.clone(ptr " & Name & ".block)"
    AddLine State, "  " & Name & ".got = icmp ne ptr " & Name & ".new, null"
    AddLine State, "  br i1 " & Name & ".got, label %" & Label & ".copied, label %" & Label & ".fail"
    AddLine State, Label & ".fail:"
    AddLine State, "  store i8 1, ptr %failed"
    EmitCallFailure State, ERROR_OUT_OF_MEMORY
    AddLine State, "  br label %" & Label & ".none"
    AddLine State, Label & ".none:"
    AddLine State, "  store ptr null, ptr " & Place
    AddLine State, "  br label %" & Label & ".done"
    AddLine State, Label & ".copied:"
    AddLine State, "  store ptr " & Name & ".new, ptr " & Place
    Block = Name & ".new"
  Else
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".take, label %" & Label & ".done"
    AddLine State, Label & ".take:"
    AddLine State, "  store ptr null, ptr " & Place
    AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_LOCKS)
    AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
    AddLine State, "  " & Name & ".locked = icmp ne i32 " & Name & ".locks, 0"
    AddLine State, "  br i1 " & Name & ".locked, label %" & Label & ".done, label %" & Label & ".release"
    AddLine State, Label & ".release:"
    Block = Name & ".block"
  End If
  If ElementsNeedRelease(Unit, Member) Then
    'Each element: a String or a record (EmitStringOrRecord); a block of UBE's library may have none (Split).
    AddLine State, "  " & Name & ".totalp = getelementptr i8, ptr " & Block & ", i64 " & CStr(BLOCK_TOTAL)
    AddLine State, "  " & Name & ".total = load i64, ptr " & Name & ".totalp"
    AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Block & ", i64 " & CStr(BLOCK_DATA)
    AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
    AddLine State, "  " & Name & ".any = icmp ne i64 " & Name & ".total, 0"
    AddLine State, "  br i1 " & Name & ".any, label %" & Label & ".elements, label %" & Label & ".walked"
    AddLine State, Label & ".elements:"
    Loop1 = EmitLoopStart(State)
    Element = NewTemp(State)
    AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(ElementBytes(Unit, Member))
    AddLine State, "  " & Element & " = getelementptr i8, ptr " & Name & ".data, i64 " & Element & ".at"
    EmitStringOrRecord Unit, State, Member, Element, IsCopy
    EmitLoopEnd State, Loop1, Name & ".total"
    AddLine State, "  br label %" & Label & ".walked"
    AddLine State, Label & ".walked:"
  End If
  If Not IsCopy Then AddLine State, "  call void @ube.array.free(ptr " & Name & ".block)"
  AddLine State, "  br label %" & Label & ".done"
  AddLine State, Label & ".done:"
End Sub

'Writes the work of a record or array routine on one String, object or record (Member: its Dim; Place: its
'address).
Private Sub EmitStringOrRecord(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal IsCopy As Boolean)
  Dim Name As String
  Dim Label As String

  If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    EmitRecordWalk Unit, State, Unit.Nodes(Member).Record, Place, IsCopy
    Exit Sub
  End If
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  If (Unit.Nodes(Member).Flags = TYPE_OBJECT) Then
    AddLine State, "  " & Name & ".o = load i64, ptr " & Place
    If IsCopy Then
      'The copy holds the same object: one more reference, which cannot fail.
      AddLine State, "  call void @ube.obj.addref(i64 " & Name & ".o)"
    Else
      'One reference less, the place made Nothing first. Only a free routine frees (EmitRecordRoutines): it
      'lowers the stack limit, which is the program's own again meanwhile, for a Class_Terminate that runs.
      AddLine State, "  store i64 0, ptr " & Place
      AddLine State, "  store i64 %limit, ptr %limitp"
      AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".o)"
      AddLine State, "  store i64 %lower, ptr %limitp"
    End If
    Exit Sub
  End If
  If IsCopy Then
    AddLine State, "  " & Name & ".f = load i8, ptr %failed"
    AddLine State, "  " & Name & ".isf = icmp ne i8 " & Name & ".f, 0"
    AddLine State, "  br i1 " & Name & ".isf, label %" & Label & ".zero, label %" & Label & ".read"
    AddLine State, Label & ".zero:"
    AddLine State, "  store i64 0, ptr " & Place
    AddLine State, "  br label %" & Label & ".done"
    AddLine State, Label & ".read:"
    AddLine State, "  " & Name & ".s = load i64, ptr " & Place
    AddLine State, "  " & Name & ".set = icmp ne i64 " & Name & ".s, 0"
    AddLine State, "  br i1 " & Name & ".set, label %" & Label & ".copy, label %" & Label & ".done"
    AddLine State, Label & ".copy:"
    AddLine State, "  " & Name & ".n = notail call i64 " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), False) & "(ptr %ctx, i64 " & Name & ".s)"
    AddLine State, "  " & Name & ".rp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
    AddLine State, "  " & Name & ".r = load i8, ptr " & Name & ".rp"
    AddLine State, "  " & Name & ".bad = icmp ne i8 " & Name & ".r, 0"
    AddLine State, "  br i1 " & Name & ".bad, label %" & Label & ".fail, label %" & Label & ".good"
    AddLine State, Label & ".fail:"
    AddLine State, "  store i8 1, ptr %failed"
    AddLine State, "  store i64 0, ptr " & Place
    AddLine State, "  br label %" & Label & ".done"
    AddLine State, Label & ".good:"
    AddLine State, "  store i64 " & Name & ".n, ptr " & Place
    AddLine State, "  br label %" & Label & ".done"
  Else
    AddLine State, "  " & Name & ".s = load i64, ptr " & Place
    AddLine State, "  " & Name & ".set = icmp ne i64 " & Name & ".s, 0"
    AddLine State, "  br i1 " & Name & ".set, label %" & Label & ".free, label %" & Label & ".done"
    AddLine State, Label & ".free:"
    AddLine State, "  notail call void " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False) & "(ptr %ctx, i64 " & Name & ".s)"
    AddLine State, "  store i64 0, ptr " & Place
    AddLine State, "  br label %" & Label & ".done"
  End If
  AddLine State, Label & ".done:"
End Sub

'Writes the copy of a whole record (TypeNode) from Value to Target, both addresses, as part of the statement
'whose exits are named Prefix. Without Strings its bytes are copied (it may be the same record: memmove). With
'Strings, the stack is checked for StringCopy first; then, unless it is the same record, the Target's Strings
'are freed, the bytes copied and each String copied (RecordRoutine); a copy that fails (error 7) leaves the
'rest empty and fails the statement.
Private Sub EmitRecordCopy(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Target As String, ByVal Value As String, ByVal Prefix As String)
  Dim Name As String
  Dim Label As String

  If Not RecordNeedsRoutines(Unit, TypeNode) Then
    AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr " & Target & ", ptr " & Value & ", i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
    Exit Sub
  End If
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  'StringCopy is the deepest the copy calls; a record with only arrays of numbers calls no library.
  If RecordHasStrings(Unit, TypeNode) Then EmitStackCheck Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), Name, Prefix, LIBRARY_STACK
  AddLine State, "  " & Name & ".same = icmp eq ptr " & Target & ", " & Value
  AddLine State, "  br i1 " & Name & ".same, label %" & Label & ".kept, label %" & Label & ".copy"
  AddLine State, Label & ".copy:"
  'A Variant whose own array is locked keeps its value: error 10 (as EmitVariantPut).
  If IsVariantRecord(Unit, TypeNode) Then
    AddLine State, "  " & Name & ".oldkind = load i16, ptr " & Target
    AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Target & ", i64 8"
    AddLine State, "  " & Name & ".oldnumber = load i64, ptr " & Name & ".numberp"
    AddLine State, "  " & Name & ".heldarray = icmp uge i16 " & Name & ".oldkind, " & CStr(VARIANT_ARRAY)
    AddLine State, "  " & Name & ".ownarray = icmp ult i16 " & Name & ".oldkind, " & CStr(VARIANT_BYREF)
    AddLine State, "  " & Name & ".ownheld = and i1 " & Name & ".heldarray, " & Name & ".ownarray"
    AddLine State, "  " & Name & ".hasblock = icmp ne i64 " & Name & ".oldnumber, 0"
    AddLine State, "  " & Name & ".guarded = and i1 " & Name & ".ownheld, " & Name & ".hasblock"
    AddLine State, "  br i1 " & Name & ".guarded, label %" & Label & ".guard, label %" & Label & ".free"
    AddLine State, Label & ".guard:"
    AddLine State, "  " & Name & ".blockp = inttoptr i64 " & Name & ".oldnumber to ptr"
    AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".blockp, i64 " & CStr(BLOCK_LOCKS)
    AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
    AddLine State, "  " & Name & ".inuse = icmp ne i32 " & Name & ".locks, 0"
    AddLine State, "  br i1 " & Name & ".inuse, label %" & Label & ".refused, label %" & Label & ".free"
    AddLine State, Label & ".refused:"
    EmitSetError State, ERROR_LOCKED
    AddLine State, "  br label %" & Prefix & ".raised"
    AddLine State, Label & ".free:"
  End If
  AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Target & ")"
  AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr " & Target & ", ptr " & Value & ", i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
  AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "copy") & "(ptr %ctx, ptr " & Target & ")"
  AddLine State, "  br label %" & Label & ".kept"
  AddLine State, Label & ".kept:"
  EmitRaisedCheck State, Name, Prefix, ""
End Sub

'Writes the freeing of the Strings of a record or an array of records (TypeNode) at Base, Count records of its
'size (1 for a record), as a procedure ends (EmitFreeStrings).
Private Sub EmitFreeRecords(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Base As String, ByVal Count As Long)
  Dim Loop1 As String
  Dim Element As String

  If (Count = 1) Then
    AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Base & ")"
    Exit Sub
  End If
  Loop1 = EmitLoopStart(State)
  Element = NewTemp(State)
  AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(Unit.Nodes(TypeNode).Size)
  AddLine State, "  " & Element & " = getelementptr i8, ptr " & Base & ", i64 " & Element & ".at"
  AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Element & ")"
  EmitLoopEnd State, Loop1, CStr(Count)
End Sub

'Tells whether a node of a procedure is a String the procedure owns, freed as it ends: a local String
'variable or array, a ByVal String parameter (the caller passed a copy of its own), and the Function's String value
'only when it is left by Err.Raise (Leaving; else the value goes to the caller). A ByRef parameter is the
'caller's.
Private Function IsLocalString(Unit As SourceUnit, ByVal Node As Long, ByVal Procedure As Long, ByVal Leaving As Boolean) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(Node).Flags <> TYPE_STRING) Then Exit Function
  If ((Unit.Nodes(Node).Link = PARAMETER_BYREF) Or (Unit.Nodes(Node).Link = VARIABLE_STATIC)) Then Exit Function
  If (Node = Unit.Nodes(Procedure).Link) Then
    IsLocalString = Leaving
  Else
    IsLocalString = True
  End If
End Function

'Writes a With statement whose block is Prefix: sets up its place (CheckWith) and marks the block as set. An
'object gets a reference of its own (New's and a Function's come with one), and the object the place had (none
'unless a jump left the block) loses its reference; a record's address is stored (an array's element locks its
'array until End With); a Function's record or a Variant is copied. A run-time error leaves the block unset, so
'its dots fail (VB6, measured).
Private Sub EmitWith(Unit As SourceUnit, State As EmitState, ByVal WithNode As Long, ByVal Prefix As String)
  Dim Place As Long
  Dim Top As Long
  Dim Locked As Long
  Dim Name As String

  Top = Unit.Nodes(WithNode).Extra
  Place = Unit.Nodes(WithNode).FirstChild
  If (Unit.Nodes(Place).Flags = TYPE_OBJECT) Then
    If IsOwnedObject(Unit, Top) Then State.OwnedTop = Top
  End If
  EmitExpression Unit, State, Unit.Nodes(WithNode).Flags, Top, Prefix
  State.OwnedTop = 0
  If (Unit.Nodes(Place).Flags = TYPE_OBJECT) Then
    If Not IsOwnedObject(Unit, Top) Then AddLine State, "  call void @ube.obj.addref(i64 " & State.Values(Top) & ")"
    Name = NewTemp(State)
    AddLine State, "  " & Name & ".old = load i64, ptr " & VariableName(Unit, Place)
    AddLine State, "  store i64 " & State.Values(Top) & ", ptr " & VariableName(Unit, Place)
    AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
  ElseIf (Unit.Nodes(Place).Link = PLACE_ADDRESS) Then
    AddLine State, "  store ptr " & State.Values(Top) & ", ptr " & VariableName(Unit, Place)
    Locked = WithLock(Unit, WithNode)
    If (Locked <> 0) Then
      'An element of a dynamic array: the array is locked until End With (a lock left by a jump out goes first).
      Name = NewTemp(State)
      AddLine State, "  call void @ube.array.unlock(ptr %lkw" & CStr(WithNode) & ")"
      AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, Locked)
      EmitLock State, "%lkw" & CStr(WithNode), Name & ".block", False, IsPrivateArray(Unit, Locked)
    End If
  Else
    EmitRecordCopy Unit, State, Unit.Nodes(Place).Record, VariableName(Unit, Place), State.Values(Top), Prefix
  End If
  AddLine State, "  store i8 1, ptr %w" & CStr(WithNode)
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes End With (WithNode): the block is no longer set (VB6, measured: a jump back into it fails at the dots);
'the array an element's With locked is unlocked; the place's object or copy is let go of, so an object that
'only the With held ends here (VB6, measured: With New C ... End With).
Private Sub EmitWithEnd(Unit As SourceUnit, State As EmitState, ByVal WithNode As Long)
  Dim Place As Long
  Dim Name As String

  AddLine State, "  store i8 0, ptr %w" & CStr(WithNode)
  If (WithLock(Unit, WithNode) <> 0) Then AddLine State, "  call void @ube.array.unlock(ptr %lkw" & CStr(WithNode) & ")"
  Place = Unit.Nodes(WithNode).FirstChild
  If (Unit.Nodes(Place).Flags = TYPE_OBJECT) Then
    Name = NewTemp(State)
    AddLine State, "  " & Name & ".old = load i64, ptr " & VariableName(Unit, Place)
    AddLine State, "  store i64 0, ptr " & VariableName(Unit, Place)
    AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
  ElseIf ((Unit.Nodes(Place).Flags = TYPE_RECORD) And (Unit.Nodes(Place).Link <> PLACE_ADDRESS)) Then
    If RecordNeedsRoutines(Unit, Unit.Nodes(Place).Record) Then EmitFreeRecords Unit, State, Unit.Nodes(Place).Record, VariableName(Unit, Place), 1
  End If
End Sub

'Tells whether a node is the place of a With (its first child, a NODE_DIM; CheckWith).
Private Function IsWithPlace(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim WithNode As Long

  If (Unit.Nodes(Node).Kind <> NODE_DIM) Then Exit Function
  WithNode = Unit.Nodes(Node).Parent
  If (WithNode = 0) Then Exit Function
  If (Unit.Nodes(WithNode).Kind <> NODE_WITH) Then Exit Function
  IsWithPlace = (Unit.Nodes(WithNode).FirstChild = Node)
End Function

'Writes the check before a name that starts with a dot is used (Node: its first token the With's hidden name,
'or a name that is the With's place itself: a Variant's, read as the object of .Inner.X): its With block must
'be set, else the statement whose exits are named Prefix fails with error 91 (VB6, measured: a With entered
'by a jump, or whose value failed, 2026-12-15).
Private Sub EmitWithCheck(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim WithNode As Long

  If (Unit.Nodes(Node).Qualifier <> 0) Then
    If (Unit.Tokens(Unit.Nodes(Node).Qualifier).Length <> 0) Then Exit Sub
    WithNode = Unit.Tokens(Unit.Nodes(Node).Qualifier).WithNode
  ElseIf (Unit.Nodes(Node).Kind = NODE_NAME) Then
    If (Unit.Nodes(Node).Link = 0) Then Exit Sub
    If Not IsWithPlace(Unit, Unit.Nodes(Node).Link) Then Exit Sub
    WithNode = Unit.Nodes(Unit.Nodes(Node).Link).Parent
  Else
    Exit Sub
  End If
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = load i8, ptr %w" & CStr(WithNode)
  AddLine State, "  " & Name & ".set = icmp ne i8 " & Name & ", 0"
  AddLine State, "  br i1 " & Name & ".set, label %" & Mid$(Name, 2) & ".with, label %" & Prefix & ".unset"
  AddLine State, Mid$(Name, 2) & ".with:"
End Sub

'Writes a call statement whose block is Label: its arguments, then the call; any value of a Function is not
'used (a String Function's String is freed). A run-time error in an argument skips the call.
Private Sub EmitCallStatement(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Label As String)
  'A Function's array that is not used goes back with the statement, as a temporary (EmitArrayTemp).
  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra, Label
  ReleaseNodeTemp Unit, State, Unit.Nodes(Statement).Extra
  AddLine State, "  br label %" & Label & ".end"
  EmitErrorExits State, Label, Label & ".end"
  AddLine State, Label & ".end:"
End Sub

'Writes the statements of a procedure in the order of the source. Each statement gets its own block sN, with
'its exits named after it. Ifs are entered and left in this loop through the nodes' parents: no recursion,
'however deeply Ifs are nested. The block that is open when it returns continues after the last statement.
Private Sub EmitStatements(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long)
  Dim Node As Long
  Dim Value As String
  Dim Container As Long
  Dim IfNode As Long
  Dim Number As Long
  Dim Label As String
  Dim LoopEnd As String

  Container = Procedure
  Node = Unit.Nodes(Procedure).FirstChild
  Do
    If (Node = 0) Then
      'What follows (a loop's next round, the next branch's or Case's test, an End With) is no statement of
      'its own: its slots are emptied in the entry block.
      FlushStatementInits State
      If (Container = Procedure) Then Exit Do
      'The block's last statement is done: its temporary objects end.
      EmitObjectTempsDone State
      If (Unit.Nodes(Container).Kind = NODE_LOOP) Then
        'The loop's statements are done: round again (a For adds its step first).
        Label = State.Values(Container)
        If (Unit.Nodes(Container).Flags = LOOP_FOR) Then
          EmitForNext Unit, State, Container, Label
        Else
          AddLine State, "  br label %" & Label & ".head"
        End If
        AddLine State, Label & ".end:"
        Node = Unit.Nodes(Container).NextSibling
        Container = Unit.Nodes(Container).Parent
      ElseIf (Unit.Nodes(Container).Kind = NODE_WITH) Then
        EmitWithEnd Unit, State, Container
        Node = Unit.Nodes(Container).NextSibling
        Container = Unit.Nodes(Container).Parent
      ElseIf (Unit.Nodes(Container).Kind = NODE_CASE) Then
        'The statements of the Case Container are done: start the next Case, or leave the Select Case.
        IfNode = Unit.Nodes(Container).Parent
        Label = State.Values(IfNode)
        AddLine State, "  br label %" & Label & ".end"
        If (Unit.Nodes(Container).NextSibling <> 0) Then
          Container = Unit.Nodes(Container).NextSibling
          Node = EmitCaseStart(Unit, State, Container, Label)
        Else
          AddLine State, Label & ".end:"
          Container = Unit.Nodes(IfNode).Parent
          Node = Unit.Nodes(IfNode).NextSibling
        End If
      Else
        'The statements of the branch Container are done: start the If's next branch, or leave the If.
        IfNode = Unit.Nodes(Container).Parent
        Label = State.Values(IfNode)
        AddLine State, "  br label %" & Label & ".end"
        If (Unit.Nodes(Container).NextSibling <> 0) Then
          Container = Unit.Nodes(Container).NextSibling
          EmitBranchStart Unit, State, Container, Label
          Node = Unit.Nodes(Container).FirstChild
        Else
          AddLine State, Label & ".end:"
          Container = Unit.Nodes(IfNode).Parent
          Node = Unit.Nodes(IfNode).NextSibling
        End If
      End If
    Else
      Number = (Number + 1)
      Label = "s" & CStr(Number)
      'The statement before is done: its temporary objects end (VB6, measured 2026-12-12).
      EmitObjectTempsDone State
      AddLine State, "  br label %" & Label
      AddLine State, Label & ":"
      StartStatementInits State
      State.RetryLabel = Label
      Select Case Unit.Nodes(Node).Kind
        Case NODE_ASSIGNMENT
          EmitAssignment Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_SET
          EmitSet Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_IF
          State.Values(Node) = Label
          Container = Unit.Nodes(Node).FirstChild
          AddLine State, "  br label %" & Label & ".b" & CStr(Container)
          EmitBranchStart Unit, State, Container, Label
          Node = Unit.Nodes(Container).FirstChild
        Case NODE_LOOP
          State.Values(Node) = Label
          Container = Node
          If (Unit.Nodes(Node).Flags = LOOP_FOR) Then
            Node = EmitForStart(Unit, State, Node, Label)
          Else
            AddLine State, "  br label %" & Label & ".head"
            AddLine State, Label & ".head:"
            Node = Unit.Nodes(Node).FirstChild
          End If
        Case NODE_SELECT
          'The value is worked out once; a run-time error in it means no Case can match, so it goes to
          'Case Else, or past the block when there is none (LANGUAGE.md).
          State.Values(Node) = Label
          LoopEnd = Label & ".end"
          If (Unit.Nodes(Node).LastChild <> 0) Then
            If (Unit.Nodes(Unit.Nodes(Node).LastChild).Flags = 1) Then LoopEnd = Label & ".c" & CStr(Unit.Nodes(Node).LastChild)
          End If
          If (Unit.Nodes(Node).Size = 1) Then
            EmitSelectString Unit, State, Node, Label & ".value", LoopEnd
          ElseIf (Unit.Nodes(Node).Size = 2) Then
            EmitSelectVariant Unit, State, Node, Label & ".value", LoopEnd
          Else
            Value = EmitValue(Unit, State, Node, Label & ".value", LoopEnd)
            'Kept in memory: Resume Next may go to a Case item from outside the Select Case.
            State.EntryAllocas = State.EntryAllocas & vbLf & "  %" & Label & ".selected = alloca " & SelectKind(Unit, Node)
            AddFrame State, 16
            AddLine State, "  store " & SelectKind(Unit, Node) & " " & Value & ", ptr %" & Label & ".selected"
          End If
          If (Unit.Nodes(Node).FirstChild = 0) Then
            AddLine State, "  br label %" & Label & ".end"
            AddLine State, Label & ".end:"
            Node = Unit.Nodes(Node).NextSibling
          Else
            Container = Unit.Nodes(Node).FirstChild
            AddLine State, "  br label %" & Label & ".c" & CStr(Container)
            Node = EmitCaseStart(Unit, State, Container, Label)
          End If
        Case NODE_WHILE_TEST
          LoopEnd = State.Values(Unit.Nodes(Node).Parent) & ".end"
          EmitCondition Unit, State, Node, Label, Label & ".go", LoopEnd, LoopEnd
          AddLine State, Label & ".go:"
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_UNTIL_TEST
          LoopEnd = State.Values(Unit.Nodes(Node).Parent) & ".end"
          EmitCondition Unit, State, Node, Label, LoopEnd, Label & ".go", LoopEnd
          AddLine State, Label & ".go:"
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_CALL_STATEMENT
          EmitCallStatement Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_WITH
          EmitWith Unit, State, Node, Label
          Container = Node
          Node = Unit.Nodes(Node).FirstChild
        Case NODE_ERR_SET
          EmitErrSet Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ERR_RAISE
          EmitErrRaise Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ERR_TEXT_SET
          EmitErrTextSet Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_REDIM
          EmitReDim Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ERASE
          EmitErase Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_BYTES_SET
          EmitBytesSet Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ARRAY_SET
          EmitArraySet Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ARRAY_TAKE
          EmitArrayTake Unit, State, Node, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ERR_CLEAR
          'Only Err.Clear clears LastDllError too (VB6, measured 2026-12-09).
          EmitClearError State
          Value = NewTemp(State)
          AddLine State, "  " & Value & " = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_DLL_ERROR)
          AddLine State, "  store i32 0, ptr " & Value
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_ON_ERROR
          EmitOnError State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Link
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_RESUME
          EmitResume State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Link, Label
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_LABEL
          AddLine State, "  br label %L" & CStr(Node)
          AddLine State, "L" & CStr(Node) & ":"
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_GOTO
          AddLine State, "  br label %L" & CStr(Unit.Nodes(Node).Link)
          AddLine State, Label & ".after:"
          Node = Unit.Nodes(Node).NextSibling
        Case NODE_EXIT
          If (Unit.Nodes(Node).Link = Procedure) Then
            AddLine State, "  br label %return"
          Else
            AddLine State, "  br label %" & State.Values(Unit.Nodes(Node).Link) & ".end"
          End If
          AddLine State, Label & ".after:"
          Node = Unit.Nodes(Node).NextSibling
        Case Else
          Node = Unit.Nodes(Node).NextSibling
      End Select
    End If
  Loop
End Sub

'Starts a Case of the Select Case whose block is Label: tries its items in order, and goes on to the Case's
'statements at the first that matches, or to the next Case (or past the Select Case) when none does. A
'run-time error in an item counts as False: the next item is tried. A range (low To high) works out both ends,
'the high one also when the low one does not match (VB6, measured 2026-12-20; until 0.0.281 it was skipped). A low
'end that fails with an error is a failed item: the high one is not worked out.
'Returns the Case's first statement.
Private Function EmitCaseStart(Unit As SourceUnit, State As EmitState, ByVal CaseNode As Long, ByVal Label As String) As Long
  Dim Name As String
  Dim NextCase As String
  Dim Value As String
  Dim Item As Long
  Dim After As Long
  Dim ItemName As String
  Dim NoMatch As String
  Dim Bound As String
  Dim Test As String
  Dim Kind As String
  Dim Compare As String
  Dim Low As String

  Name = Label & ".c" & CStr(CaseNode)
  If (Unit.Nodes(CaseNode).NextSibling <> 0) Then
    NextCase = Label & ".c" & CStr(Unit.Nodes(CaseNode).NextSibling)
  Else
    NextCase = Label & ".end"
  End If
  AddLine State, Name & ":"
  Item = Unit.Nodes(CaseNode).FirstChild
  If IsCaseItem(Unit, Item) Then AddLine State, "  br label %" & Label & ".i" & CStr(Item)
  Do While IsCaseItem(Unit, Item)
    After = Unit.Nodes(Item).NextSibling
    If (Unit.Nodes(Item).Kind = NODE_CASE_LOW) Then After = Unit.Nodes(After).NextSibling
    If IsCaseItem(Unit, After) Then NoMatch = Label & ".i" & CStr(After) Else NoMatch = NextCase
    ItemName = Label & ".i" & CStr(Item)
    AddLine State, ItemName & ":"
    State.RetryLabel = ItemName
    Value = NewTemp(State)
    If IsStringSelect(Unit, Unit.Nodes(CaseNode).Parent) Then
      'Strings: the library compares them (EmitCaseOrder); the same tests on the order.
      AddLine State, "  " & Value & " = load i64, ptr " & SelectSlot(Unit.Nodes(CaseNode).Parent)
      Bound = EmitCaseOrder(Unit, State, Item, Value, ItemName, NoMatch)
      Test = NewTemp(State)
      If (Unit.Nodes(Item).Kind = NODE_CASE_LOW) Then
        AddLine State, "  " & Test & " = icmp sge i32 " & Bound & ", 0"
        AddLine State, "  br label %" & ItemName & ".high"
        AddLine State, ItemName & ".high:"
        Low = Test
        Bound = EmitCaseOrder(Unit, State, Unit.Nodes(Item).NextSibling, Value, ItemName & ".h", NoMatch)
        Test = NewTemp(State)
        AddLine State, "  " & Test & ".high = icmp sle i32 " & Bound & ", 0"
        AddLine State, "  " & Test & " = and i1 " & Low & ", " & Test & ".high"
      Else
        AddLine State, "  " & Test & " = icmp " & PredicateOf(Unit.Nodes(Item).Link) & " i32 " & Bound & ", 0"
      End If
    ElseIf (Unit.Nodes(Unit.Nodes(CaseNode).Parent).Size = 2) Then
      'A Variant: the library compares (EmitCaseVariant); only True matches, Null does not.
      If (Unit.Nodes(Item).Kind = NODE_CASE_LOW) Then
        Low = EmitCaseVariant(Unit, State, Item, COMPARE_GREATER_OR_EQUAL, ItemName, NoMatch)
        AddLine State, "  br label %" & ItemName & ".high"
        AddLine State, ItemName & ".high:"
        Bound = EmitCaseVariant(Unit, State, Unit.Nodes(Item).NextSibling, COMPARE_LESS_OR_EQUAL, ItemName & ".h", NoMatch)
        Test = NewTemp(State)
        AddLine State, "  " & Test & " = and i1 " & Low & ", " & Bound
      Else
        Test = EmitCaseVariant(Unit, State, Item, Unit.Nodes(Item).Link, ItemName, NoMatch)
      End If
    Else
      'Numbers: whole numbers (CarryOf), or Singles or Doubles (the items are made the Select's type: modCheck).
      Kind = SelectKind(Unit, Unit.Nodes(CaseNode).Parent)
      AddLine State, "  " & Value & " = load " & Kind & ", ptr %" & Label & ".selected"
      Bound = EmitValue(Unit, State, Item, ItemName, NoMatch)
      Test = NewTemp(State)
      If (Unit.Nodes(Item).Kind = NODE_CASE_LOW) Then
        EmitCaseTest Unit, State, Test, Kind, Value, Item, Bound, COMPARE_GREATER_OR_EQUAL
        AddLine State, "  br label %" & ItemName & ".high"
        AddLine State, ItemName & ".high:"
        Low = Test
        Bound = EmitValue(Unit, State, Unit.Nodes(Item).NextSibling, ItemName & ".h", NoMatch)
        Test = NewTemp(State)
        EmitCaseTest Unit, State, Test & ".high", Kind, Value, Unit.Nodes(Item).NextSibling, Bound, COMPARE_LESS_OR_EQUAL
        AddLine State, "  " & Test & " = and i1 " & Low & ", " & Test & ".high"
      Else
        EmitCaseTest Unit, State, Test, Kind, Value, Item, Bound, Unit.Nodes(Item).Link
      End If
    End If
    AddLine State, "  br i1 " & Test & ", label %" & Name & ".then, label %" & NoMatch
    Item = After
  Loop
  If (Unit.Nodes(CaseNode).Flags = 1) Then AddLine State, "  br label %" & Name & ".then"
  AddLine State, Name & ".then:"
  EmitCaseStart = Item
End Function

'Works out the String of a Select Case on Strings (Node: its NODE_SELECT; Size 1) as the statement whose
'exits are named Prefix (an error goes to ErrorLabel), and keeps a copy of its own in the Select Case's slot
'(SelectSlot), so the Case items compare with the String as it was, whatever they change (VB6, measured
'2026-12-09). The copy the slot had before is freed then; the last one at the procedure's end
'(EmitFreeStrings), so leaving the block by GoTo, Exit or an error frees nothing too early or twice.
Private Sub EmitSelectString(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String, ByVal ErrorLabel As String)
  Dim Top As Long
  Dim Value As String
  Dim Old As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  EmitExpression Unit, State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Extra, Prefix
  Top = Unit.Nodes(Node).Extra
  If IsNewString(Unit, Top) Then
    'New already: taken out of its slot.
    Value = State.Values(Top)
    AddLine State, "  store i64 0, ptr %c" & CStr(Top)
  Else
    Value = EmitStringCall(Unit, State, "stringcopy", "i64 " & State.Values(Top), Prefix)
  End If
  Old = NewTemp(State)
  AddLine State, "  " & Old & " = load i64, ptr " & SelectSlot(Node)
  AddLine State, "  store i64 " & Value & ", ptr " & SelectSlot(Node)
  EmitFree State, Old
  AddLine State, "  br label %" & Prefix & ".ok"
  EmitErrorExits State, Prefix, ErrorLabel
  AddLine State, Prefix & ".ok:"
End Sub

'Works out the Variant of a Select Case on a Variant (Node: its NODE_SELECT; Size 2) as the statement whose
'exits are named Prefix (an error goes to ErrorLabel) and keeps a copy of its own in the Select Case's slot
'(SelectSlot, a Variant freed as the procedure ends), so the Case items compare with it as it was. A Variant
'that holds an object has no value to compare: error 438, or 91 for Nothing (VB6: 438, measured 2026-12-12;
'Resume Next goes on in its Case Else then, as the error exit does here).
Private Sub EmitSelectVariant(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String, ByVal ErrorLabel As String)
  Dim TypeNode As Long

  TypeNode = MakeVariantPlace(Unit, State, SelectSlot(Node))
  EmitExpression Unit, State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Extra, Prefix
  EmitRefuseObject State, State.Values(Unit.Nodes(Node).Extra), Prefix
  EmitRecordCopy Unit, State, TypeNode, SelectSlot(Node), State.Values(Unit.Nodes(Node).Extra), Prefix
  AddLine State, "  br label %" & Prefix & ".ok"
  EmitErrorExits State, Prefix, ErrorLabel
  AddLine State, Prefix & ".ok:"
End Sub

'Works out a Case item of a Select Case on a Variant (Item: its node) as the statement whose exits are named
'Prefix (an error goes to ErrorLabel: the next item), and compares the Select's Variant with it as Comparison
'(a COMPARE_ value) through the library's VariantArithmetic, as VB6's = < > do (a typed item by VB6's rules
'for a typed side, VariantCompare); the result is read as a condition (VariantIsTrue: Null is False). The item
'is passed as a Variant: itself (Size 1), else one of its own with its VarType (Length). Returns the IR name
'of the i1 that says whether it matches.
Private Function EmitCaseVariant(Unit As SourceUnit, State As EmitState, ByVal Item As Long, ByVal Comparison As Long, ByVal Prefix As String, ByVal ErrorLabel As String) As String
  Dim Top As Long
  Dim Procedure As Long
  Dim Record As String
  Dim Place As String
  Dim Operation As Long
  Dim Saved As String
  Dim Name As String
  Dim Truth As String
  Dim TypeNode As Long

  Top = Unit.Nodes(Item).Extra
  EmitExpression Unit, State, Unit.Nodes(Item).Flags, Top, Prefix
  Operation = (100 + Comparison)
  If (Unit.Nodes(Item).Size = 1) Then
    Place = State.Values(Top)
  Else
    Place = VariantArgumentPlace(Unit, State, Top)
    EmitVariantStoreKind Unit, State, Item, Unit.Nodes(Item).Length, Top, Place, True, Prefix
    Operation = (Operation + 20)
  End If
  Procedure = FindLibraryProcedure(Unit, "variants", "variantarithmetic")
  Record = "%r" & CStr(Item)
  TypeNode = MakeVariantPlace(Unit, State, Record)
  AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Record & ")"
  Saved = EmitSaveError(State)
  Name = NewTemp(State)
  EmitStackCheck Unit, State, Procedure, Name, Prefix, LIBRARY_STACK
  AddLine State, "  notail call void " & CalledName(Unit, State, Procedure, False) & "(ptr %ctx, ptr " & Record & ", " & IRType(TYPE_LONG) & " " & _
    CStr(Operation) & ", ptr " & SelectSlot(Unit.Nodes(Unit.Nodes(Item).Parent).Parent) & ", ptr " & Place & ")"
  If (Unit.Nodes(Item).Size <> 1) Then EmitReleaseTemp State, Place & ".t"
  EmitRaisedCheck State, Name, Prefix, ""
  Truth = EmitLibraryCall(Unit, State, "variants", "variantistrue", "ptr " & Record, Prefix)
  EmitRestoreError State, Saved
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = icmp ne " & ReturnType(Unit, FindLibraryProcedure(Unit, "variants", "variantistrue")) & " " & Truth & ", 0"
  AddLine State, "  br label %" & Prefix & ".ok"
  EmitErrorExits State, Prefix, ErrorLabel
  AddLine State, Prefix & ".ok:"
  EmitCaseVariant = Name
End Function

'Makes a Variant of a procedure's own (Record: its IR name; once), empty at its start and freed as it ends
'(State.ResultPlaces, EmitFreeStrings). Returns the Variant's Type (the library's VariantData).
Private Function MakeVariantPlace(Unit As SourceUnit, State As EmitState, ByVal Record As String) As Long
  Dim TypeNode As Long

  TypeNode = Unit.Nodes(Unit.Nodes(FindLibraryProcedure(Unit, "variants", "variantarithmetic")).Link).Record
  If (InStr(State.SlotsMade, " " & Record & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Record & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Record & " = alloca " & RecordIRType(Unit, TypeNode) & ", align 8" & vbLf & _
      "  call void @llvm.memset.p0.i64(ptr " & Record & ", i8 0, i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
    AddFrame State, Unit.Nodes(TypeNode).Size
    If (InStr(State.ResultPlaces, " " & Record & ":") = 0) Then State.ResultPlaces = State.ResultPlaces & Record & ":" & CStr(TypeNode) & " "
  End If
  MakeVariantPlace = TypeNode
End Function

'Returns the IR name of the slot of a Select Case on Strings (Node: its NODE_SELECT) that holds its String,
'made at the procedure's start (EmitProcedure).
Private Function SelectSlot(ByVal Node As Long) As String
  SelectSlot = "%sel" & CStr(Node)
End Function

'Tells whether a node of a procedure is a Select Case on Strings, which has a slot (SelectSlot).
Private Function IsStringSelect(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind = NODE_SELECT) Then IsStringSelect = (Unit.Nodes(Node).Size = 1)
End Function

'Works out a Case item of a Select Case on Strings (Item: its node) as the statement whose exits are named
'Prefix (an error goes to ErrorLabel: the next item) and compares the String in Selected with it (the
'library's StringCompare). A number or Boolean item (its Size CONVERT_TO_STRING or CONVERT_BOOLEAN_TO_STRING,
'modCheck) is made its text first (EmitNumberAsString). Returns the IR name of the order (i32: below, at or above
'0). The item's temporary String is freed then.
Private Function EmitCaseOrder(Unit As SourceUnit, State As EmitState, ByVal Item As Long, ByVal Selected As String, ByVal Prefix As String, ByVal ErrorLabel As String) As String
  Dim Top As Long
  Dim Text As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Top = Unit.Nodes(Item).Extra
  EmitExpression Unit, State, Unit.Nodes(Item).Flags, Top, Prefix
  If ((Unit.Nodes(Item).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Item).Size = CONVERT_BOOLEAN_TO_STRING)) Then
    Text = EmitNumberAsString(Unit, State, Top, (Unit.Nodes(Item).Size = CONVERT_BOOLEAN_TO_STRING), "%c" & CStr(Top) & ".s", Prefix)
    EmitCaseOrder = EmitStringCall(Unit, State, "stringcompare", "i64 " & Selected & ", i64 " & Text, Prefix)
    EmitReleaseTemp State, "%c" & CStr(Top) & ".s"
  Else
    EmitCaseOrder = EmitStringCall(Unit, State, "stringcompare", "i64 " & Selected & ", i64 " & State.Values(Top), Prefix)
    ReleaseNodeTemp Unit, State, Top
  End If
  AddLine State, "  br label %" & Prefix & ".ok"
  EmitErrorExits State, Prefix, ErrorLabel
  AddLine State, Prefix & ".ok:"
End Function

'Returns the IR type a Select Case on numbers (Node: its NODE_SELECT) keeps its value in: float or double for
'a Single or Double, else the carry of its whole number (CarryOf).
Private Function SelectKind(Unit As SourceUnit, ByVal Node As Long) As String
  If IsFloatType(Unit.Nodes(Unit.Nodes(Node).Extra).Numeric) Then
    SelectKind = IRType(Unit.Nodes(Unit.Nodes(Node).Extra).Numeric)
  Else
    SelectKind = CarryOf(Unit, Unit.Nodes(Node).Extra)
  End If
End Function

'Writes the comparison (Test, an i1) of a Select Case's value (Value, kept as Kind) with a Case item's bound
'(Item: its node, worked out; Bound: its value) as Comparison (a COMPARE_ value). Whole numbers are compared in the
'wider of their two carries.
Private Sub EmitCaseTest(Unit As SourceUnit, State As EmitState, ByVal Test As String, ByVal Kind As String, ByVal Value As String, ByVal Item As Long, ByVal Bound As String, ByVal Comparison As Long)
  Dim Common As String

  If (Left$(Kind, 1) <> "i") Then
    AddLine State, "  " & Test & " = fcmp " & FloatPredicateOf(Comparison) & " " & Kind & " " & Value & ", " & Bound
    Exit Sub
  End If
  Common = Kind
  If (CarryBits(CarryOf(Unit, Unit.Nodes(Item).Extra)) > CarryBits(Common)) Then Common = CarryOf(Unit, Unit.Nodes(Item).Extra)
  Value = CarriedAs(State, Value, Kind, Common)
  Bound = CarriedAs(State, Bound, CarryOf(Unit, Unit.Nodes(Item).Extra), Common)
  AddLine State, "  " & Test & " = icmp " & PredicateOf(Comparison) & " " & Common & " " & Value & ", " & Bound
End Sub

'Returns the LLVM predicate of a COMPARE_ value for a Select Case kept as Kind (SelectKind).
Private Function CasePredicate(ByVal Kind As String, ByVal Comparison As Long) As String
  If (Left$(Kind, 1) = "i") Then
    CasePredicate = PredicateOf(Comparison)
  Else
    CasePredicate = FloatPredicateOf(Comparison)
  End If
End Function

'Tells whether a node is an item of a Case (0 is none).
Private Function IsCaseItem(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Node = 0) Then Exit Function
  Select Case Unit.Nodes(Node).Kind
    Case NODE_CASE_VALUE, NODE_CASE_LOW, NODE_CASE_HIGH
      IsCaseItem = True
  End Select
End Function

'Starts a branch of the If whose block is Label. For If and ElseIf it works out the condition: any value but
'0 goes on to the branch's statements, 0 to the next branch (or past the If). A run-time error in the
'condition counts as False (LANGUAGE.md).
Private Sub EmitBranchStart(Unit As SourceUnit, State As EmitState, ByVal Branch As Long, ByVal Label As String)
  Dim Name As String
  Dim FalseLabel As String

  Name = Label & ".b" & CStr(Branch)
  AddLine State, Name & ":"
  State.RetryLabel = Name
  If (Unit.Nodes(Branch).Flags = 0) Then Exit Sub
  If (Unit.Nodes(Branch).NextSibling <> 0) Then
    FalseLabel = Label & ".b" & CStr(Unit.Nodes(Branch).NextSibling)
  Else
    FalseLabel = Label & ".end"
  End If
  EmitCondition Unit, State, Branch, Name, Name & ".then", FalseLabel, FalseLabel
  AddLine State, Name & ".then:"
End Sub

'Works out the condition of Node (its first node in Flags, its top node in Extra) and jumps to TrueLabel
'for any value but 0, else to FalseLabel. A run-time error in it jumps to ErrorLabel: FalseLabel for an If,
'past the whole loop for a loop (LANGUAGE.md). Prefix names its overflow exit. Leaves no block open: the
'caller places one of the labels next.
Private Sub EmitCondition(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String, ByVal TrueLabel As String, ByVal FalseLabel As String, ByVal ErrorLabel As String)
  Dim Test As String
  Dim Pending As String

  EmitExpression Unit, State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Extra, Prefix
  Test = NewTemp(State)
  AddLine State, "  " & Test & " = icmp ne " & CarryOf(Unit, Unit.Nodes(Node).Extra) & " " & State.Values(Unit.Nodes(Node).Extra) & ", 0"
  'The condition is worked out: its temporary objects end before either way goes on (and on its error exits).
  Pending = State.ObjectTemps
  EmitObjectTempsDone State
  State.ObjectTemps = Pending
  AddLine State, "  br i1 " & Test & ", label %" & TrueLabel & ", label %" & FalseLabel
  EmitErrorExits State, Prefix, ErrorLabel
End Sub

'Writes the run-time error exits of an expression whose blocks are named Prefix: Prefix.overflow stores
'error 6, Prefix.zero error 11 (division by zero), Prefix.stack error 28 (out of stack space), Prefix.unset
'error 91 (a With entered by a jump), Prefix.memory error 5 (a Peek or Poke at a bad address) and Prefix.raised
'goes on after a callee that left by Err.Raise (its number is stored already); then all
'jump to Target (through the handler, when the procedure has one: EmitErrorJump). The ones nothing jumps to
'are left out of the module's IR at the end (DropUnusedExits): most statements can fail in only one or two
'ways, and seven exits each made the IR of a long procedure big and slow to compile.
Private Sub EmitErrorExits(State As EmitState, ByVal Prefix As String, ByVal Target As String)
  Dim Site As Long
  Dim Slots As String
  Dim Objects As String
  Dim Variants As String
  Dim Starts(0 To 7) As Long
  Dim Kinds(0 To 6) As String
  Dim Index As Long

  'The temporary Strings the expression had made so far are freed on every exit (a slot not reached is 0),
  'and the arrays it locked are unlocked (a slot not locked or unlocked already is null).
  Slots = State.TempSlots & State.LockSlots
  State.TempSlots = ""
  State.LockSlots = ""
  Variants = State.VariantTemps
  State.VariantTemps = ""
  'Its temporary objects end too (the slots stay noted: the next statement lets go of what is left).
  Objects = State.ObjectTemps
  Site = NewSite(State, Target)
  Starts(0) = State.Count
  AddLine State, Prefix & ".overflow:"
  EmitSetError State, ERROR_OVERFLOW
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(1) = State.Count
  AddLine State, Prefix & ".zero:"
  EmitSetError State, ERROR_DIVISION_BY_ZERO
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(2) = State.Count
  AddLine State, Prefix & ".stack:"
  EmitSetError State, ERROR_OUT_OF_STACK
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(3) = State.Count
  AddLine State, Prefix & ".unset:"
  EmitSetError State, ERROR_WITH_NOT_SET
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(4) = State.Count
  AddLine State, Prefix & ".memory:"
  EmitSetError State, ERROR_BAD_ADDRESS
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(5) = State.Count
  AddLine State, Prefix & ".bounds:"
  EmitSetError State, ERROR_SUBSCRIPT
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  'A callee left by Err.Raise: its number is in Err already; the raise ends here. In the program's own modules,
  'when a callee may be the library's (Unrecorded), one call ends it and LastError takes it: the library's error
  'reaches the program here. The program's own procedures recorded theirs where they raised it; recording in
  'every raised exit made the compiler 2.7% bigger (measured 2026-12-16).
  Starts(6) = State.Count
  AddLine State, Prefix & ".raised:"
  If (InStr(State.Unrecorded, " " & Prefix & " ") > 0) Then
    State.Unrecorded = Replace(State.Unrecorded, " " & Prefix & " ", " ")
    AddLine State, "  call void @ube.raised.record(ptr %ctx)"
  Else
    AddLine State, "  %" & Prefix & ".raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
    AddLine State, "  store i8 0, ptr %" & Prefix & ".raisingp"
  End If
  EmitReleaseTemps State, Slots
  EmitReleaseVariantObjects State, Variants
  EmitReleaseObjectSlots State, Objects
  EmitErrorJump State, Site, Target
  Starts(7) = State.Count
  Kinds(0) = ".overflow"
  Kinds(1) = ".zero"
  Kinds(2) = ".stack"
  Kinds(3) = ".unset"
  Kinds(4) = ".memory"
  Kinds(5) = ".bounds"
  Kinds(6) = ".raised"
  For Index = 0 To 6
    AddExit State, Prefix & Kinds(Index), Starts(Index), Starts(Index + 1)
  Next Index
End Sub

'Lets go of the objects the Variants of calls' own hold (Places: " %v5 %v9 ...") on an error exit.
Private Sub EmitReleaseVariantObjects(State As EmitState, ByVal Places As String)
  Dim Start As Long
  Dim Finish As Long

  Start = 2
  Do While (Start <= Len(Places))
    Finish = InStr(Start, Places, " ")
    If (Finish = 0) Then Finish = (Len(Places) + 1)
    EmitReleaseVariantObject State, Mid$(Places, Start, (Finish - Start))
    Start = (Finish + 1)
  Loop
End Sub

'Notes an error exit's block: its label and its lines, from First up to before Finish.
Private Sub AddExit(State As EmitState, ByVal Label As String, ByVal First As Long, ByVal Finish As Long)
  If (State.ExitCount = 0) Then
    ReDim State.ExitLabels(0 To 63) As String
    ReDim State.ExitFirst(0 To 63) As Long
    ReDim State.ExitEnd(0 To 63) As Long
  ElseIf (State.ExitCount > UBound(State.ExitLabels)) Then
    ReDim Preserve State.ExitLabels(0 To (State.ExitCount * 2&)) As String
    ReDim Preserve State.ExitFirst(0 To (State.ExitCount * 2&)) As Long
    ReDim Preserve State.ExitEnd(0 To (State.ExitCount * 2&)) As Long
  End If
  State.ExitLabels(State.ExitCount) = Label
  State.ExitFirst(State.ExitCount) = First
  State.ExitEnd(State.ExitCount) = Finish
  State.ExitCount = (State.ExitCount + 1)
End Sub

'Leaves out the error exits (AddExit) that no line from First on jumps to ("label %<exit>"): their blocks
'only set an error and jump on, so nothing else needs them. Called after each procedure, with First its
'first line: a label is the procedure's own, and another procedure may have one of the same name. The
'exits' labels go into a table (open addressing, at most half full), then each label a line jumps to is
'looked up in it; every exit of that label counts as used.
Private Sub DropUnusedExits(State As EmitState, ByVal First As Long)
  Dim Keys() As String
  Dim Exits() As Long
  Dim Used() As Boolean
  Dim Dropped() As Boolean
  Dim Size As Long
  Dim Slot As Long
  Dim Index As Long
  Dim Line As Long
  Dim Kept As Long
  Dim Position As Long
  Dim Finish As Long
  Dim Label As String

  If (State.ExitCount = 0) Then Exit Sub
  Size = 64
  Do While (Size < (State.ExitCount * 2&))
    Size = (Size * 2&)
  Loop
  ReDim Keys(0 To (Size - 1)) As String
  ReDim Exits(0 To (Size - 1)) As Long
  ReDim Used(0 To (State.ExitCount - 1)) As Boolean
  For Index = 0 To (State.ExitCount - 1)
    Slot = (HashOf(State.ExitLabels(Index)) And (Size - 1))
    Do While (Len(Keys(Slot)) > 0)
      Slot = ((Slot + 1) And (Size - 1))
    Loop
    Keys(Slot) = State.ExitLabels(Index)
    Exits(Slot) = Index
  Next Index
  'Every jump: a label ends at a comma, a space, a "]" or the end of the line (a switch's cases are lines
  'of one entry, joined by line feeds).
  For Line = First To (State.Count - 1)
    Position = InStr(1, State.Lines(Line), "label %")
    Do While (Position > 0)
      Position = (Position + 7)
      Finish = LabelEnd(State.Lines(Line), Position)
      Label = Mid$(State.Lines(Line), Position, (Finish - Position))
      Slot = (HashOf(Label) And (Size - 1))
      Do While (Len(Keys(Slot)) > 0)
        If (StrComp(Keys(Slot), Label, vbBinaryCompare) = 0) Then Used(Exits(Slot)) = True
        Slot = ((Slot + 1) And (Size - 1))
      Loop
      Position = InStr(Finish, State.Lines(Line), "label %")
    Loop
  Next Line
  'The lines of the exits not used go; the others move up.
  ReDim Dropped(0 To ((State.Count - First) - 1)) As Boolean
  For Index = 0 To (State.ExitCount - 1)
    If Not Used(Index) Then
      For Line = State.ExitFirst(Index) To (State.ExitEnd(Index) - 1)
        Dropped(Line - First) = True
      Next Line
    End If
  Next Index
  Kept = First
  For Line = First To (State.Count - 1)
    If Not Dropped(Line - First) Then
      If (Kept < Line) Then State.Lines(Kept) = State.Lines(Line)
      Kept = (Kept + 1)
    End If
  Next Line
  For Line = Kept To (State.Count - 1)
    State.Lines(Line) = ""
  Next Line
  State.Count = Kept
  State.ExitCount = 0
End Sub

'Returns where a label that starts at Position in Text ends: the first comma, space, "]" or line feed after
'it, or the end of the text (one past its last character).
Private Function LabelEnd(ByVal Text As String, ByVal Position As Long) As Long
  Dim Found As Long

  LabelEnd = (Len(Text) + 1)
  Found = InStr(Position, Text, ",")
  If ((Found > 0) And (Found < LabelEnd)) Then LabelEnd = Found
  Found = InStr(Position, Text, " ")
  If ((Found > 0) And (Found < LabelEnd)) Then LabelEnd = Found
  Found = InStr(Position, Text, "]")
  If ((Found > 0) And (Found < LabelEnd)) Then LabelEnd = Found
  Found = InStr(Position, Text, vbLf)
  If ((Found > 0) And (Found < LabelEnd)) Then LabelEnd = Found
End Function

'Frees the temporary Strings in a list of slots (" %c5 %c9.l ..."), and unlocks the arrays of lock slots
'(%lk<node>) in it, on an error exit.
Private Sub EmitReleaseTemps(State As EmitState, ByVal Slots As String)
  Dim Start As Long
  Dim Finish As Long

  Start = 2
  Do While (Start <= Len(Slots))
    Finish = InStr(Start, Slots, " ")
    If (Finish = 0) Then Finish = (Len(Slots) + 1)
    If (Mid$(Slots, Start, 3) = "%lk") Then
      AddLine State, "  call void @ube.array.unlock(ptr " & Mid$(Slots, Start, (Finish - Start)) & ")"
    ElseIf (Mid$(Slots, Start, 3) = "%lv") Then
      'The array a Variant holds, locked for an element passed itself (EmitLinkedArgument).
      AddLine State, "  call void @ube.vararray.unlock(ptr %ctx, ptr " & Mid$(Slots, Start, (Finish - Start)) & ", ptr " & State.FreeName & ")"
    Else
      EmitReleaseTemp State, Mid$(Slots, Start, (Finish - Start))
    End If
    Start = (Finish + 1)
  Loop
End Sub

'Writes a run-time error: its number goes into the context (Err), and WasError's flag is set; a description
'of the program's own ends, so the error has its standard text. It is a call of @ube.seterror (EmitShared), not
'the stores themselves: with the stores in every error exit, LLVM's DSE walked from each of them once a chain
'of procedures was inlined into one, and stack-chain-long took 27 s (measured 2026-12-15, T34 b3). In the
'program's own modules it is @ube.seterror.record, which LastError takes the error in too: a call of its own
'in every error exit made the compiler 15% bigger (2026-12-16, T39).
Private Sub EmitSetError(State As EmitState, ByVal Number As Long)
  If State.RecordsErrors Then
    AddLine State, "  call void @ube.seterror.record(ptr %ctx, i32 " & CStr(Number) & ")"
  Else
    AddLine State, "  call void @ube.seterror(ptr %ctx, i32 " & CStr(Number) & ")"
  End If
End Sub

'Returns how many calls of @ube.seterror or @ube.seterror.record the lines from First on have (EmitSetError
'writes one line where it wrote five before).
Private Function SetErrorCalls(State As EmitState, ByVal First As Long) As Long
  Dim Line As Long

  For Line = First To (State.Count - 1)
    If (InStr(State.Lines(Line), "@ube.seterror") > 0) Then SetErrorCalls = (SetErrorCalls + 1)
  Next Line
End Function

'Returns the lines from First on that recording LastError added: Err.Raise's call of @ube.lasterror.record is
'a line of its own; the raised exit's @ube.raised.record is one line for two, so it counts -1.
Private Function RecordCalls(State As EmitState, ByVal First As Long) As Long
  Dim Line As Long

  For Line = First To (State.Count - 1)
    If (InStr(State.Lines(Line), "@ube.lasterror.record(") > 0) Then RecordCalls = (RecordCalls + 1)
    If (InStr(State.Lines(Line), "@ube.raised.record(") > 0) Then RecordCalls = (RecordCalls - 1)
  Next Line
End Function

'Writes LastError's routines (T39, LANGUAGE.md). Err owns its description; LastError points at it, and owns a
'text only when Err let go of it (CONTEXT_LAST_OWNS_TEXT), so nothing is ever copied and recording cannot fail.
'@ube.lasterror.record(ctx), on the way to every error of the program's own (never inlined, cold): LastError
'takes Err's number and description; the text it had, when that was its own, waits to be freed
'(CONTEXT_LAST_WAITING). It calls nothing: a call of StringFree there (through a pointer, which LLVM knows
'nothing of) made every error exit look as if it could change any memory, and the compiler 5% bigger
'(measured 2026-12-16). @ube.errtext.drop(ctx, text, free) is how Err lets go of a description (a new one
'stored, or what Class_Terminate leaves): it frees the waiting text with StringFree (free) first; then, when
'the text is LastError's, LastError keeps it as its own, else it is freed. LastError takes a text as its own
'only here, so at most one text ever waits.
Private Sub EmitLastErrorRoutines(State As EmitState)
  AddLine State, ""
  AddLine State, "define internal void @ube.lasterror.record(ptr %ctx) noinline cold nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %number = load i32, ptr %ctx"
  AddLine State, "  %numberp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_NUMBER)
  AddLine State, "  store i32 %number, ptr %numberp"
  AddLine State, "  %hasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  %has = load i8, ptr %hasp"
  AddLine State, "  %own = icmp ne i8 %has, 0"
  AddLine State, "  %textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_TEXT)
  AddLine State, "  %text = load i64, ptr %textp"
  AddLine State, "  %new = select i1 %own, i64 %text, i64 0"
  AddLine State, "  %lasthas = zext i1 %own to i8"
  AddLine State, "  %lasthasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_HAS_TEXT)
  AddLine State, "  store i8 %lasthas, ptr %lasthasp"
  AddLine State, "  %lasttextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_TEXT)
  AddLine State, "  %old = load i64, ptr %lasttextp"
  AddLine State, "  %ownsp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_OWNS_TEXT)
  AddLine State, "  %owns = load i8, ptr %ownsp"
  AddLine State, "  store i64 %new, ptr %lasttextp"
  AddLine State, "  store i8 0, ptr %ownsp"
  AddLine State, "  %owned = icmp ne i8 %owns, 0"
  AddLine State, "  %other = icmp ne i64 %old, %new"
  AddLine State, "  %drop = and i1 %owned, %other"
  AddLine State, "  %waitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_WAITING)
  AddLine State, "  %waiting = load i64, ptr %waitp"
  AddLine State, "  %wait = select i1 %drop, i64 %old, i64 %waiting"
  AddLine State, "  store i64 %wait, ptr %waitp"
  AddLine State, "  ret void"
  AddLine State, "}"
  AddLine State, ""
  AddLine State, "define internal void @ube.errtext.drop(ptr %ctx, i64 %text, ptr %free) {"
  AddLine State, "entry:"
  AddLine State, "  %waitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_WAITING)
  AddLine State, "  %waiting = load i64, ptr %waitp"
  AddLine State, "  store i64 0, ptr %waitp"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %waiting, ptr %free)"
  AddLine State, "  %lasttextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_TEXT)
  AddLine State, "  %last = load i64, ptr %lasttextp"
  AddLine State, "  %same = icmp eq i64 %text, %last"
  AddLine State, "  %some = icmp ne i64 %text, 0"
  AddLine State, "  %take = and i1 %same, %some"
  AddLine State, "  br i1 %take, label %keep, label %let"
  AddLine State, "keep:"
  AddLine State, "  %ownsp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_OWNS_TEXT)
  AddLine State, "  store i8 1, ptr %ownsp"
  AddLine State, "  ret void"
  AddLine State, "let:"
  AddLine State, "  call void @ube.string.free(ptr %ctx, i64 %text, ptr %free)"
  AddLine State, "  ret void"
  AddLine State, "}"
  'EmitSetError's in the program's own modules: the error stored, then taken by LastError.
  AddLine State, ""
  AddLine State, "define internal void @ube.seterror.record(ptr %ctx, i32 %number) noinline cold nounwind {"
  AddLine State, "entry:"
  AddLine State, "  call void @ube.seterror(ptr %ctx, i32 %number)"
  AddLine State, "  call void @ube.lasterror.record(ptr %ctx)"
  AddLine State, "  ret void"
  AddLine State, "}"
  'The raised exit's in the program's own modules: the raise ends, and LastError takes the error.
  AddLine State, ""
  AddLine State, "define internal void @ube.raised.record(ptr %ctx) noinline cold nounwind {"
  AddLine State, "entry:"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  store i8 0, ptr %raisingp"
  AddLine State, "  call void @ube.lasterror.record(ptr %ctx)"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes @ube.seterror(ctx, number) for EmitSetError: Err's number, WasError's flag set, no description of the
'program's own, the program's name as the source, no help (EmitRunTimeSource). Never inlined, and cold: it is
'called only on the way to an error.
Private Sub EmitSetErrorRoutine(State As EmitState)
  AddLine State, ""
  AddLine State, "define internal void @ube.seterror(ptr %ctx, i32 %number) noinline cold nounwind {"
  AddLine State, "entry:"
  AddLine State, "  store i32 %number, ptr %ctx"
  AddLine State, "  %flag = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  store i8 1, ptr %flag"
  AddLine State, "  %text = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  store i8 0, ptr %text"
  EmitRunTimeSource State, "%"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes what a run-time error does to Err's source and help (VB6, measured 2026-12-18: it replaces what the
'program gave): the source is the program's name, the help file "" and the help context 0 (owner, 2026-12-18).
'The Strings stay where they are until a new one replaces them. Name: the start of the IR names used.
Private Sub EmitRunTimeSource(State As EmitState, ByVal Name As String)
  AddLine State, "  " & Name & "srckindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
  AddLine State, "  store i8 " & CStr(ERR_SOURCE_PROGRAM) & ", ptr " & Name & "srckindp"
  AddLine State, "  " & Name & "hashelpp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
  AddLine State, "  store i8 0, ptr " & Name & "hashelpp"
  AddLine State, "  " & Name & "helpctxp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
  AddLine State, "  store i32 0, ptr " & Name & "helpctxp"
End Sub

'Writes the save of the program's Err (its number, WasError's flag, whether it has a description of its own)
'before a call of a library routine that uses On Error itself, which clears Err (the Variant routines,
'std-lib\Variants.bas). Returns the name of the saved values, for EmitRestoreError after the call succeeded:
'VB6's own conversions leave Err as it is. A failed call puts its own error in Err.
Private Function EmitSaveError(State As EmitState) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".errnumber = load i32, ptr %ctx"
  AddLine State, "  " & Name & ".errwasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  " & Name & ".errwas = load i8, ptr " & Name & ".errwasp"
  AddLine State, "  " & Name & ".errtextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  " & Name & ".errtext = load i8, ptr " & Name & ".errtextp"
  'The source's kind, whether there is a help file, and the help context (the Strings stay where they are).
  AddLine State, "  " & Name & ".srckindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
  AddLine State, "  " & Name & ".srckind = load i8, ptr " & Name & ".srckindp"
  AddLine State, "  " & Name & ".hashelpp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
  AddLine State, "  " & Name & ".hashelp = load i8, ptr " & Name & ".hashelpp"
  AddLine State, "  " & Name & ".helpctxp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
  AddLine State, "  " & Name & ".helpctx = load i32, ptr " & Name & ".helpctxp"
  EmitSaveError = Name
End Function

'Writes the restore of the program's Err that EmitSaveError saved (Name).
Private Sub EmitRestoreError(State As EmitState, ByVal Name As String)
  AddLine State, "  store i32 " & Name & ".errnumber, ptr %ctx"
  AddLine State, "  store i8 " & Name & ".errwas, ptr " & Name & ".errwasp"
  AddLine State, "  store i8 " & Name & ".errtext, ptr " & Name & ".errtextp"
  AddLine State, "  store i8 " & Name & ".srckind, ptr " & Name & ".srckindp"
  AddLine State, "  store i8 " & Name & ".hashelp, ptr " & Name & ".hashelpp"
  AddLine State, "  store i32 " & Name & ".helpctx, ptr " & Name & ".helpctxp"
End Sub

'Writes the restore of the program's Err that EmitSaveError saved (Name) unless the call just made raised an
'error (the raising flag at FlagPlace is set; its error stays in Err), without a branch: for the library calls
'after a call while its flag is kept aside (EmitCall).
Private Sub EmitRestoreErrorUnless(State As EmitState, ByVal Name As String, ByVal FlagPlace As String)
  AddLine State, "  " & Name & ".raisedflag = load i8, ptr " & FlagPlace
  AddLine State, "  " & Name & ".keep = icmp ne i8 " & Name & ".raisedflag, 0"
  EmitRestoreField State, Name, "errnumber", "i32", "%ctx"
  EmitRestoreField State, Name, "errwas", "i8", Name & ".errwasp"
  EmitRestoreField State, Name, "errtext", "i8", Name & ".errtextp"
  EmitRestoreField State, Name, "srckind", "i8", Name & ".srckindp"
  EmitRestoreField State, Name, "hashelp", "i8", Name & ".hashelpp"
  EmitRestoreField State, Name, "helpctx", "i32", Name & ".helpctxp"
End Sub

'Writes one field of EmitRestoreErrorUnless: its saved value (Name.Field, FieldType) goes back to Place unless
'Name.keep says the call's own error stays.
Private Sub EmitRestoreField(State As EmitState, ByVal Name As String, ByVal Field As String, ByVal FieldType As String, ByVal Place As String)
  AddLine State, "  " & Name & "." & Field & ".now = load " & FieldType & ", ptr " & Place
  AddLine State, "  " & Name & "." & Field & ".back = select i1 " & Name & ".keep, " & FieldType & " " & Name & "." & Field & ".now, " & FieldType & " " & Name & "." & Field
  AddLine State, "  store " & FieldType & " " & Name & "." & Field & ".back, ptr " & Place
End Sub

'Clears Err, WasError's flag, a description of the program's own, the source and the help (Err.Clear, On
'Error, Resume; VB6, measured 2026-12-18). The Strings of the source and help file stay until a new one replaces
'them or the thread ends.
Private Sub EmitClearError(State As EmitState)
  Dim Flag As String

  Flag = NewTemp(State)
  AddLine State, "  store i32 0, ptr %ctx"
  AddLine State, "  " & Flag & " = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  store i8 0, ptr " & Flag
  AddLine State, "  " & Flag & ".text = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  store i8 0, ptr " & Flag & ".text"
  AddLine State, "  " & Flag & ".srckindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
  AddLine State, "  store i8 " & CStr(ERR_SOURCE_NONE) & ", ptr " & Flag & ".srckindp"
  AddLine State, "  " & Flag & ".hashelpp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
  AddLine State, "  store i8 0, ptr " & Flag & ".hashelpp"
  AddLine State, "  " & Flag & ".helpctxp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
  AddLine State, "  store i32 0, ptr " & Flag & ".helpctxp"
End Sub

'Keeps a description of the program's own only while Err's number stays the same (owner, 2026-12-10: kept
'until the number changes, LANGUAGE.md): written before Err's number becomes Number (an i32 IR value).
Private Sub EmitKeepErrText(State As EmitState, ByVal Number As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".old = load i32, ptr %ctx"
  AddLine State, "  " & Name & ".same = icmp eq i32 " & Name & ".old, " & Number
  AddLine State, "  " & Name & ".hasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  " & Name & ".has = load i8, ptr " & Name & ".hasp"
  AddLine State, "  " & Name & ".keep = select i1 " & Name & ".same, i8 " & Name & ".has, i8 0"
  AddLine State, "  store i8 " & Name & ".keep, ptr " & Name & ".hasp"
End Sub

'Stores a description of the program's own (Value: its top node, worked out; Holder: the node whose Size
'says a number becomes a String): a copy of its own goes into the context, the one there before is freed,
'and Err.Description gives it until Err's number changes.
Private Sub EmitErrTextStore(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Value As Long, ByVal Prefix As String)
  Dim Text As String
  Dim Name As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Text = OwnedString(Unit, State, Holder, Value, Prefix)
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_TEXT)
  AddLine State, "  " & Name & ".old = load i64, ptr " & Name & ".textp"
  AddLine State, "  store i64 " & Text & ", ptr " & Name & ".textp"
  AddLine State, "  " & Name & ".hasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  store i8 1, ptr " & Name & ".hasp"
  'The text before may be LastError's, which then keeps it (@ube.errtext.drop).
  AddLine State, "  notail call void @ube.errtext.drop(ptr %ctx, i64 " & Name & ".old, ptr " & State.FreeName & ")"
End Sub

'Stores a source or help file the program gives (Value: its top node, worked out; Holder: the node whose Size
'says a number becomes a String) at Place in the context (CONTEXT_ERR_SOURCE, CONTEXT_ERR_HELP_FILE): a copy of
'its own goes there, and the String there before is freed. The caller sets the kind or flag.
Private Sub EmitErrStringStore(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Value As Long, ByVal Place As Long, ByVal Prefix As String)
  Dim Text As String
  Dim Name As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Text = OwnedString(Unit, State, Holder, Value, Prefix)
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".textp = getelementptr i8, ptr %ctx, i64 " & CStr(Place)
  AddLine State, "  " & Name & ".old = load i64, ptr " & Name & ".textp"
  AddLine State, "  store i64 " & Text & ", ptr " & Name & ".textp"
  AddLine State, "  notail call void @ube.string.free(ptr %ctx, i64 " & Name & ".old, ptr " & State.FreeName & ")"
End Sub

'Writes Err.Description, Err.Source or Err.HelpFile = <value> (NODE_ERR_TEXT_SET; Link: its ERR_MEMBER_ value)
'as the statement whose block is Prefix. A source given so stays for later errors as one Err.Raise gives does.
Private Sub EmitErrTextSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Name As String

  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra, Prefix
  Select Case Unit.Nodes(Statement).Link
    Case ERR_MEMBER_SOURCE
      EmitErrStringStore Unit, State, Statement, Unit.Nodes(Statement).Extra, CONTEXT_ERR_SOURCE, Prefix
      Name = NewTemp(State)
      AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
      AddLine State, "  store i8 " & CStr(ERR_SOURCE_OWN) & ", ptr " & Name & ".kindp"
    Case ERR_MEMBER_HELP_FILE
      EmitErrStringStore Unit, State, Statement, Unit.Nodes(Statement).Extra, CONTEXT_ERR_HELP_FILE, Prefix
      Name = NewTemp(State)
      AddLine State, "  " & Name & ".hasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
      AddLine State, "  store i8 1, ptr " & Name & ".hasp"
    Case Else
      EmitErrTextStore Unit, State, Statement, Unit.Nodes(Statement).Extra, Prefix
  End Select
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes Err.Description as a value (Node: its NODE_STRING_FUNCTION): a copy of the program's own description
'while there is one (CONTEXT_ERR_HAS_TEXT), else the standard text of Err's number (the library's
'StringErrorText). The new String goes into the node's temporary slot (%c<node>). LastError.Description
'(STRING_FUNCTION_LAST_ERROR_TEXT) is the same, from LastError's places in the context.
Private Sub EmitErrText(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Own As String
  Dim Standard As String
  Dim Slot As String
  Dim HasPlace As Long
  Dim TextPlace As Long
  Dim NumberPlace As Long

  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_LAST_ERROR_TEXT) Then
    HasPlace = CONTEXT_LAST_HAS_TEXT
    TextPlace = CONTEXT_LAST_TEXT
    NumberPlace = CONTEXT_LAST_NUMBER
  Else
    HasPlace = CONTEXT_ERR_HAS_TEXT
    TextPlace = CONTEXT_ERR_TEXT
    NumberPlace = 0
  End If
  Slot = "%c" & CStr(Node)
  AddTempSlot State, Slot
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".hasp = getelementptr i8, ptr %ctx, i64 " & CStr(HasPlace)
  AddLine State, "  " & Name & ".has = load i8, ptr " & Name & ".hasp"
  AddLine State, "  " & Name & ".own = icmp ne i8 " & Name & ".has, 0"
  AddLine State, "  br i1 " & Name & ".own, label %" & Mid$(Name, 2) & ".mine, label %" & Mid$(Name, 2) & ".standard"
  AddLine State, Mid$(Name, 2) & ".mine:"
  AddLine State, "  " & Name & ".textp = getelementptr i8, ptr %ctx, i64 " & CStr(TextPlace)
  AddLine State, "  " & Name & ".text = load i64, ptr " & Name & ".textp"
  Own = EmitStringCall(Unit, State, "stringcopy", "i64 " & Name & ".text", Prefix)
  AddLine State, "  br label %" & Mid$(Name, 2) & ".done"
  AddLine State, Mid$(Name, 2) & ".standard:"
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr %ctx, i64 " & CStr(NumberPlace)
  AddLine State, "  " & Name & ".number = load i32, ptr " & Name & ".numberp"
  AddLine State, "  " & Name & ".wide = sext i32 " & Name & ".number to i64"
  Standard = EmitStringCall(Unit, State, "stringerrortext", "i64 " & Name & ".wide", Prefix)
  AddLine State, "  br label %" & Mid$(Name, 2) & ".done"
  'Each call ends in its own block (EmitRaisedCheck: <call>.back).
  AddLine State, Mid$(Name, 2) & ".done:"
  AddLine State, "  " & Name & " = phi i64 [ " & Own & ", %" & Mid$(Own, 2) & ".back ], [ " & Standard & ", %" & Mid$(Standard, 2) & ".back ]"
  AddLine State, "  store i64 " & Name & ", ptr " & Slot
  State.Values(Node) = Name
End Sub

'Writes Err.Source or Err.HelpFile as a value (Node: its NODE_STRING_FUNCTION): a copy of the source or help
'file the program gave, the program's name for a source it did not give, else "". The new String goes into
'the node's temporary slot (%c<node>).
Private Sub EmitErrSourceText(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Text As String
  Dim Slot As String

  Slot = "%c" & CStr(Node)
  AddTempSlot State, Slot
  Name = NewTemp(State)
  If (Unit.Nodes(Node).Extra = STRING_FUNCTION_ERR_SOURCE) Then
    AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE_KIND)
    AddLine State, "  " & Name & ".kind = load i8, ptr " & Name & ".kindp"
    AddLine State, "  " & Name & ".textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_SOURCE)
    AddLine State, "  " & Name & ".text = load i64, ptr " & Name & ".textp"
    AddLine State, "  " & Name & ".own = icmp eq i8 " & Name & ".kind, " & CStr(ERR_SOURCE_OWN)
    AddLine State, "  " & Name & ".mine = select i1 " & Name & ".own, i64 " & Name & ".text, i64 0"
    Text = Name & ".mine"
    If (Len(ProgramName) > 0) Then
      AddLine State, "  " & Name & ".namep = getelementptr i8, ptr @ube.program.name, i64 8"
      AddLine State, "  " & Name & ".name = ptrtoint ptr " & Name & ".namep to i64"
      AddLine State, "  " & Name & ".named = icmp eq i8 " & Name & ".kind, " & CStr(ERR_SOURCE_PROGRAM)
      AddLine State, "  " & Name & ".from = select i1 " & Name & ".named, i64 " & Name & ".name, i64 " & Name & ".mine"
      Text = Name & ".from"
    End If
  Else
    AddLine State, "  " & Name & ".hasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_HELP_FILE)
    AddLine State, "  " & Name & ".has = load i8, ptr " & Name & ".hasp"
    AddLine State, "  " & Name & ".textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_FILE)
    AddLine State, "  " & Name & ".text = load i64, ptr " & Name & ".textp"
    AddLine State, "  " & Name & ".own = icmp ne i8 " & Name & ".has, 0"
    AddLine State, "  " & Name & ".mine = select i1 " & Name & ".own, i64 " & Name & ".text, i64 0"
    Text = Name & ".mine"
  End If
  Text = EmitStringCall(Unit, State, "stringcopy", "i64 " & Text, Prefix)
  AddLine State, "  store i64 " & Text & ", ptr " & Slot
  State.Values(Node) = Text
End Sub

'Writes Err = <value> (also Err.Number =) as the statement whose block is Prefix: the value must fit a Long
'(else error 6, which Err then holds). Setting it to 0 clears WasError too; another number is no error, so
'WasError stays as it is. With Link ERR_MEMBER_HELP_CONTEXT it is Err.HelpContext = <value>, which changes only
'the help context.
Private Sub EmitErrSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As String
  Dim Name As String

  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra, Prefix
  Value = State.Values(Unit.Nodes(Statement).Extra)
  Name = NewTemp(State)
  AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, CarryOf(Unit, Unit.Nodes(Statement).Extra), TYPE_LONG) & ", label %" & Prefix & ".store, label %" & Prefix & ".overflow"
  AddLine State, Prefix & ".store:"
  EmitCutTo State, Name & ".value", Value, CarryOf(Unit, Unit.Nodes(Statement).Extra), 32
  If (Unit.Nodes(Statement).Link = ERR_MEMBER_HELP_CONTEXT) Then
    AddLine State, "  " & Name & ".contextp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
    AddLine State, "  store i32 " & Name & ".value, ptr " & Name & ".contextp"
    AddLine State, "  br label %" & Prefix & ".end"
    EmitErrorExits State, Prefix, Prefix & ".end"
    AddLine State, Prefix & ".end:"
    Exit Sub
  End If
  EmitKeepErrText State, Name & ".value"
  AddLine State, "  store i32 " & Name & ".value, ptr %ctx"
  AddLine State, "  " & Name & ".flagp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  " & Name & ".flag = load i8, ptr " & Name & ".flagp"
  AddLine State, "  " & Name & ".zero = icmp eq i32 " & Name & ".value, 0"
  AddLine State, "  " & Name & ".newflag = select i1 " & Name & ".zero, i8 0, i8 " & Name & ".flag"
  AddLine State, "  store i8 " & Name & ".newflag, ptr " & Name & ".flagp"
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Works out the reference to the array of a ReDim or Erase (Statement) that an element gives (its Index, X(2).Arr:
'the nodes after the statement's), before its bounds, as VB6 does (measured 2026-12-13: an index outside is
'error 9, a Function in it is called once); its value is the array's place (ArrayPlace). Nothing for another.
Private Sub EmitHeldArray(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  If (Unit.Nodes(Statement).Index = 0) Then Exit Sub
  EmitExpression Unit, State, (Statement + 1), Unit.Nodes(Statement).Index, Prefix
End Sub

'Finds again, after a ReDim's bounds (Statement), the element its array is in (EmitHeldArray; RefindTarget), from
'the indexes worked out before: a bound may have erased or given new bounds to the array of that element (VB6,
'measured 2026-12-15: ReDim H(2).A(F()) where F erases H or ReDims it smaller is error 9; larger, the array
'goes into the new H(2)). Nothing for another ReDim.
Private Sub RefindHeldArray(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  If (Unit.Nodes(Statement).Index = 0) Then Exit Sub
  Call RefindTarget(Unit, State, Unit.Nodes(Statement).Index, Prefix)
End Sub

'Writes one array of a ReDim as the statement whose block is Prefix: works out its bounds (each must fit a
'LongLong, else error 6) into the statement's limits, then @ube.array.redim gives the array its new elements
'(EmitArrayRoutines), or the statement ends with error 9 or 7.
Private Sub EmitReDim(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim DimNode As Long
  Dim Count As Long
  Dim Limits As String
  Dim Keeps As String
  Dim Slots As String
  Dim Old As String
  Dim Place As String
  Dim AllowsNone As String

  If (Unit.Nodes(Statement).Size >= VARIANT_ARRAY) Then
    EmitReDimVariant Unit, State, Statement, Prefix
    Exit Sub
  End If
  If (Unit.Nodes(Statement).Size = ARRAY_COPY) Then
    EmitArrayCopy Unit, State, Statement, Prefix
    Exit Sub
  End If
  DimNode = ArrayOf(Unit, Statement)
  EmitWithCheck Unit, State, Statement, Prefix
  EmitHeldArray Unit, State, Statement, Prefix
  Count = EmitReDimLimits(Unit, State, Statement, Prefix)
  RefindHeldArray Unit, State, Statement, Prefix
  Limits = "%" & Prefix & ".limits"
  If (Unit.Nodes(Statement).Flags = 1) Then Keeps = "true" Else Keeps = "false"
  Place = ArrayPlace(Unit, State, Statement)
  If ElementsNeedRelease(Unit, DimNode) Then
    'The old block comes back here, so its Strings are given back first.
    Old = "%" & Prefix & ".old"
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Old & " = alloca ptr"
    AddFrame State, 16
    AddLine State, "  store ptr null, ptr " & Old
  Else
    Old = "null"
  End If
  'UBE's library may make an array without elements (ReDim A(0 To -1)), as VB6's Split gives one; a program's
  'ReDim gives error 9 there, as in VB6.
  If ((Unit.FirstLibrary <> 0) And (Unit.Index >= Unit.FirstLibrary)) Then AllowsNone = "true" Else AllowsNone = "false"
  AddLine State, "  %" & Prefix & ".result = call i32 @ube.array.redim(ptr " & Place & ", ptr " & Limits & ", i64 " & _
    CStr(Count \ 2) & ", i64 " & CStr(ElementBytes(Unit, DimNode)) & ", i1 " & Keeps & ", ptr " & Old & ", i1 " & AllowsNone & ")"
  If (Old <> "null") Then EmitReleaseOld Unit, State, DimNode, Old, Place, (Unit.Nodes(Statement).Flags = 1)
  AddLine State, "  switch i32 %" & Prefix & ".result, label %" & Prefix & ".end [i32 7, label %" & Prefix & ".nomemory i32 9, label %" & _
    Prefix & ".bounds i32 10, label %" & Prefix & ".locked]"
  Slots = State.TempSlots
  AddLine State, Prefix & ".nomemory:"
  EmitSetError State, ERROR_OUT_OF_MEMORY
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".locked:"
  EmitSetError State, ERROR_LOCKED
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Works out the bounds of a ReDim (Statement) into its limits (%Prefix.limits: the lower and upper bound of each
'dimension, i64s): each must fit a LongLong, else error 6 (Prefix.overflow). Returns how many there are.
Private Function EmitReDimLimits(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String) As Long
  Dim Bound As Long
  Dim Count As Long
  Dim Value As String
  Dim Name As String
  Dim Limits As String
  Dim Carry As String

  Bound = Unit.Nodes(Statement).Bounds
  Do While (Bound <> 0)
    Count = (Count + 1)
    Bound = Unit.Nodes(Bound).NextSibling
  Loop
  Limits = "%" & Prefix & ".limits"
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Limits & " = alloca [" & CStr(Count) & " x i64]"
  AddFrame State, (Count * 8)
  Count = 0
  Bound = Unit.Nodes(Statement).Bounds
  Do While (Bound <> 0)
    Name = "%" & Prefix & ".b" & CStr(Count)
    Carry = "i64"
    If (Unit.Nodes(Bound).Extra <> 0) Then
      EmitExpression Unit, State, (Bound + 1), Unit.Nodes(Bound).Extra, Prefix
      Value = State.Values(Unit.Nodes(Bound).Extra)
      Carry = CarryOf(Unit, Unit.Nodes(Bound).Extra)
      AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, Carry, TYPE_LONGLONG) & ", label %" & Mid$(Name, 2) & ".in, label %" & Prefix & ".overflow"
      AddLine State, Mid$(Name, 2) & ".in:"
    ElseIf (Len(Unit.Nodes(Bound).Value) > 0) Then
      'A lower bound left out: 0, or 1 after Option Base 1.
      Value = WholeToDecimal(Unit.Nodes(Bound).Value)
    Else
      Value = "0"
    End If
    EmitCutTo State, Name, Value, Carry, 64
    AddLine State, "  " & Name & ".p = getelementptr i64, ptr " & Limits & ", i64 " & CStr(Count)
    AddLine State, "  store i64 " & Name & ", ptr " & Name & ".p"
    Count = (Count + 1)
    Bound = Unit.Nodes(Bound).NextSibling
  Loop
  EmitReDimLimits = Count
End Function

'Writes ReDim of a Variant (Statement: its NODE_REDIM, Size VARIANT_ARRAY plus the VarType after As, if any) as
'the statement whose block is Prefix: the bounds are worked out (EmitReDimLimits), then @ube.vararray.redim
'(EmitVariantArrayRoutines) gives the Variant its array, or the statement ends with error 7, 9, 10 or 13 and
'the Variant keeps its value (VB6, measured 2026-12-14; 9 for an upper bound below the lower one, where VB6
'gives 7 and empties it: owner, 2026-12-14).
Private Sub EmitReDimVariant(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Count As String
  Dim Keeps As String
  Dim Place As String
  Dim Slots As String

  EmitWithCheck Unit, State, Statement, Prefix
  EmitHeldArray Unit, State, Statement, Prefix
  Count = CStr(EmitReDimLimits(Unit, State, Statement, Prefix) \ 2)
  RefindHeldArray Unit, State, Statement, Prefix
  If (Unit.Nodes(Statement).Flags = 1) Then Keeps = "true" Else Keeps = "false"
  If (Unit.Nodes(Statement).Index <> 0) Then
    'The Variant in a record an element gives (ReDim H(2).V(3)): where the reference's value says.
    Place = State.Values(Unit.Nodes(Statement).Index)
  Else
    Place = VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset)
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  AddLine State, "  %" & Prefix & ".result = call i32 @ube.vararray.redim(ptr %ctx, ptr " & Place & ", ptr %" & Prefix & ".limits, i64 " & Count & _
    ", i1 " & Keeps & ", i16 " & CStr(Unit.Nodes(Statement).Size - VARIANT_ARRAY) & ", ptr " & State.FreeName & ")"
  AddLine State, "  switch i32 %" & Prefix & ".result, label %" & Prefix & ".end [i32 7, label %" & Prefix & ".nomemory i32 9, label %" & _
    Prefix & ".bounds i32 10, label %" & Prefix & ".locked i32 13, label %" & Prefix & ".mismatch]"
  Slots = State.TempSlots
  AddLine State, Prefix & ".nomemory:"
  EmitSetError State, ERROR_OUT_OF_MEMORY
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".locked:"
  EmitSetError State, ERROR_LOCKED
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".mismatch:"
  EmitSetError State, ERROR_TYPE_MISMATCH
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes <dynamic array> = <array> (NODE_ARRAY_SET) as the statement whose block is Prefix: the target gets a
'copy of the value's block (its copy routine, ArrayCopyRoutine: the elements, their Strings and records too),
'then its old elements are given back; from a value without elements it has none either (VB6, measured
'2026-12-10). The target locked (an element passed ByRef): error 10; a fixed array's block (passed to the
'array parameter that is the target): error 13 (VB6). Without memory: error 7, and the target keeps what
'was copied (the Strings that failed are empty).
Private Sub EmitArraySet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim First As Long
  Dim Value As Long
  Dim Target As Long
  Dim Source As Long
  Dim From As String
  Dim Place As String
  Dim Name As String
  Dim Label As String
  Dim Old As String
  Dim Slot As String
  Dim Slots As String

  Value = Unit.Nodes(Statement).Extra
  Target = ArrayOf(Unit, Statement)
  If (Unit.Nodes(Statement).Size >= VARIANT_ARRAY) Then
    'From a Variant (Size: the VarType it must hold): the elements are as the target's.
    Source = Target
  Else
    Source = ArrayOf(Unit, Value)
  End If
  EmitWithCheck Unit, State, Statement, Prefix
  If (Unit.Nodes(Statement).Size < VARIANT_ARRAY) Then EmitWithCheck Unit, State, Value, Prefix
  'A target or value in a record that an element gives (T(1).V = A, A = T(1).V) is worked out first, the
  'target before the value (its nodes come first); its value is the array's place (ArrayPlace).
  First = Unit.Nodes(Statement).Flags
  If (Unit.Nodes(Statement).Index <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Statement).Index).Kind = NODE_MEMBER) Then
      EmitExpression Unit, State, First, Unit.Nodes(Statement).Index, Prefix
      First = (Unit.Nodes(Statement).Index + 1)
    End If
  End If
  If (Unit.Nodes(Statement).Size >= VARIANT_ARRAY) Then
    'The Variant's array, at its Number: error 13 when it holds none of the target's type, the target kept.
    EmitExpression Unit, State, First, Value, Prefix
    Name = NewTemp(State)
    AddLine State, "  " & Name & ".kind = load i16, ptr " & State.Values(Value)
    'A caller's array passed itself (VARIANT_BYREF): its place is at the Variant's Number.
    AddLine State, "  " & Name & ".byref = icmp eq i16 " & Name & ".kind, " & CStr(Unit.Nodes(Statement).Size + VARIANT_BYREF)
    AddLine State, "  " & Name & ".own = icmp eq i16 " & Name & ".kind, " & CStr(Unit.Nodes(Statement).Size)
    AddLine State, "  " & Name & ".matches = or i1 " & Name & ".own, " & Name & ".byref"
    AddLine State, "  br i1 " & Name & ".matches, label %" & Mid$(Name, 2) & ".same, label %" & Prefix & ".mismatch"
    AddLine State, Mid$(Name, 2) & ".same:"
    From = Name & ".from"
    AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & State.Values(Value) & ", i64 8"
    AddLine State, "  " & Name & ".placebits = load i64, ptr " & Name & ".numberp"
    AddLine State, "  " & Name & ".linked = inttoptr i64 " & Name & ".placebits to ptr"
    AddLine State, "  " & From & " = select i1 " & Name & ".byref, ptr " & Name & ".linked, ptr " & Name & ".numberp"
    If ((Unit.Nodes(Target).Flags = TYPE_OBJECT) And (Unit.Nodes(Target).Record <> 0)) Then EmitElementsClassCheck Unit, State, From, Unit.Nodes(Target).Record, Prefix
  ElseIf (Unit.Nodes(Source).Bounds = DYNAMIC_BOUNDS) Then
    If (Unit.Nodes(Value).Kind = NODE_MEMBER) Then EmitExpression Unit, State, First, Value, Prefix
    From = ArrayPlace(Unit, State, Value)
  Else
    If (Unit.Nodes(Value).Kind = NODE_MEMBER) Then EmitExpression Unit, State, First, Value, Prefix
    From = EmitArrayPlaceOf(Unit, State, Value, Statement)
  End If
  Place = ArrayPlace(Unit, State, Statement)
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  Old = "%" & Prefix & ".old"
  Slot = "%" & Prefix & ".new"
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Old & " = alloca ptr" & vbLf & "  " & Slot & " = alloca ptr"
  AddFrame State, 16
  AddFrame State, 16
  AddLine State, "  " & Name & ".old = load ptr, ptr " & Place
  AddLine State, "  store ptr " & Name & ".old, ptr " & Old
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".old, null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".guard, label %" & Label & ".copy"
  AddLine State, Label & ".guard:"
  AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
  AddLine State, "  " & Name & ".locked = icmp ne i32 " & Name & ".locks, 0"
  AddLine State, "  br i1 " & Name & ".locked, label %" & Prefix & ".locked, label %" & Label & ".fixed"
  AddLine State, Label & ".fixed:"
  AddLine State, "  " & Name & ".flagsp = getelementptr i8, ptr " & Name & ".old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  " & Name & ".flags = load i64, ptr " & Name & ".flagsp"
  AddLine State, "  " & Name & ".isfixed = icmp ne i64 " & Name & ".flags, 0"
  AddLine State, "  br i1 " & Name & ".isfixed, label %" & Prefix & ".mismatch, label %" & Label & ".copy"
  AddLine State, Label & ".copy:"
  'StringCopy is the deepest the copy calls (objects only get a reference more).
  If (ElementsNeedRelease(Unit, Source) And (Unit.Nodes(Source).Flags <> TYPE_OBJECT)) Then EmitStackCheck Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), Name, Prefix, LIBRARY_STACK
  AddLine State, "  " & Name & ".from = load ptr, ptr " & From
  AddLine State, "  store ptr " & Name & ".from, ptr " & Slot
  AddLine State, "  notail call void " & ArrayCopyRoutine(Unit, State, Source) & "(ptr %ctx, ptr " & Slot & ")"
  AddLine State, "  " & Name & ".new = load ptr, ptr " & Slot
  AddLine State, "  store ptr " & Name & ".new, ptr " & Place
  'The old elements go (B = B too: the copy is made first).
  If ElementsNeedRelease(Unit, Target) Then
    EmitReleaseOld Unit, State, Target, Old, Place, False
  Else
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".free, label %" & Label & ".after"
    AddLine State, Label & ".free:"
    AddLine State, "  call void @ube.array.free(ptr " & Name & ".old)"
    AddLine State, "  br label %" & Label & ".after"
    AddLine State, Label & ".after:"
  End If
  EmitRaisedCheck State, Name, Prefix, ""
  AddLine State, "  br label %" & Prefix & ".end"
  Slots = State.TempSlots
  AddLine State, Prefix & ".locked:"
  EmitSetError State, ERROR_LOCKED
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".mismatch:"
  EmitSetError State, ERROR_TYPE_MISMATCH
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the check that every object in an array of objects (Place: where the address of its block is, null for
'none) is of the class ClassNode (a NODE_CLASS) or Nothing, before the array is copied into an array of that
'class (L = V, where V holds an Object() array made from another class's array). Another class is error 13
'(Prefix.mismatch), so nothing is copied. VB6 copies it and then reads a Bar's memory as a Foo's (measured
'2026-12-14: garbage); in UBE that could crash, so UBE refuses it.
Private Sub EmitElementsClassCheck(Unit As SourceUnit, State As EmitState, ByVal Place As String, ByVal ClassNode As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Label As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  ReferClass State, Unit.Nodes(ClassNode).Flags
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
  AddLine State, "  " & Name & ".none = icmp eq ptr " & Name & ".block, null"
  AddLine State, "  br i1 " & Name & ".none, label %" & Label & ".done, label %" & Label & ".start"
  AddLine State, Label & ".start:"
  AddLine State, "  " & Name & ".countp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Name & ".count = load i64, ptr " & Name & ".countp"
  AddLine State, "  " & Name & ".itemsp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".items = load ptr, ptr " & Name & ".itemsp"
  AddLine State, "  " & Name & ".class = getelementptr i8, ptr @m" & CStr(Unit.Nodes(ClassNode).Flags) & ".table, i64 8"
  AddLine State, "  br label %" & Label & ".test"
  AddLine State, Label & ".test:"
  AddLine State, "  " & Name & ".i = phi i64 [ 0, %" & Label & ".start ], [ " & Name & ".next, %" & Label & ".step ]"
  AddLine State, "  " & Name & ".more = icmp ult i64 " & Name & ".i, " & Name & ".count"
  AddLine State, "  br i1 " & Name & ".more, label %" & Label & ".look, label %" & Label & ".done"
  AddLine State, Label & ".look:"
  AddLine State, "  " & Name & ".p = getelementptr i64, ptr " & Name & ".items, i64 " & Name & ".i"
  AddLine State, "  " & Name & ".object = load ptr, ptr " & Name & ".p"
  AddLine State, "  " & Name & ".nothing = icmp eq ptr " & Name & ".object, null"
  AddLine State, "  br i1 " & Name & ".nothing, label %" & Label & ".step, label %" & Label & ".some"
  AddLine State, Label & ".some:"
  AddLine State, "  " & Name & ".table = load ptr, ptr " & Name & ".object"
  AddLine State, "  " & Name & ".same = icmp eq ptr " & Name & ".table, " & Name & ".class"
  AddLine State, "  br i1 " & Name & ".same, label %" & Label & ".step, label %" & Prefix & ".mismatch"
  AddLine State, Label & ".step:"
  AddLine State, "  " & Name & ".next = add i64 " & Name & ".i, 1"
  AddLine State, "  br label %" & Label & ".test"
  AddLine State, Label & ".done:"
End Sub

'Writes <dynamic array> = <call of a Function that returns an array> (NODE_ARRAY_TAKE) as the statement whose
'block is Prefix: the call is made, then the target takes the block it gives (no copy) and its old elements
'are given back. A call that fails (Err.Raise) leaves the target as it was (VB6, measured 2026-12-13). The
'target locked (an element passed ByRef): error 10; a fixed array's block (passed to the array parameter that
'is the target): error 13; the block the call gave goes back then.
Private Sub EmitArrayTake(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim First As Long
  Dim Value As Long
  Dim Target As Long
  Dim Place As String
  Dim Name As String
  Dim Label As String
  Dim Old As String
  Dim Slot As String
  Dim Slots As String

  Value = Unit.Nodes(Statement).Extra
  Target = ArrayOf(Unit, Statement)
  EmitWithCheck Unit, State, Statement, Prefix
  'A target in a record that an element gives (T(1).V = F()) is worked out first; its value is the array's
  'place (ArrayPlace).
  First = Unit.Nodes(Statement).Flags
  If (Unit.Nodes(Statement).Index <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Statement).Index).Kind = NODE_MEMBER) Then
      EmitExpression Unit, State, First, Unit.Nodes(Statement).Index, Prefix
      First = (Unit.Nodes(Statement).Index + 1)
    End If
  End If
  EmitExpression Unit, State, First, Value, Prefix
  Place = ArrayPlace(Unit, State, Statement)
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  Old = "%" & Prefix & ".old"
  Slot = "%" & Prefix & ".new"
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Old & " = alloca ptr" & vbLf & "  " & Slot & " = alloca ptr"
  AddFrame State, 16
  AddFrame State, 16
  'The block leaves the call's temporary slot (EmitArrayTemp): it is the target's now, or goes back below.
  AddLine State, "  " & Name & ".given = load ptr, ptr " & State.Values(Value)
  AddLine State, "  store ptr null, ptr " & State.Values(Value)
  AddLine State, "  store ptr " & Name & ".given, ptr " & Slot
  AddLine State, "  " & Name & ".old = load ptr, ptr " & Place
  AddLine State, "  store ptr " & Name & ".old, ptr " & Old
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".old, null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".guard, label %" & Label & ".take"
  AddLine State, Label & ".guard:"
  AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".old, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
  AddLine State, "  " & Name & ".locked = icmp ne i32 " & Name & ".locks, 0"
  AddLine State, "  br i1 " & Name & ".locked, label %" & Prefix & ".takelocked, label %" & Label & ".fixed"
  AddLine State, Label & ".fixed:"
  AddLine State, "  " & Name & ".flagsp = getelementptr i8, ptr " & Name & ".old, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  " & Name & ".flags = load i64, ptr " & Name & ".flagsp"
  AddLine State, "  " & Name & ".isfixed = icmp ne i64 " & Name & ".flags, 0"
  AddLine State, "  br i1 " & Name & ".isfixed, label %" & Prefix & ".takemismatch, label %" & Label & ".take"
  AddLine State, Label & ".take:"
  AddLine State, "  store ptr " & Name & ".given, ptr " & Place
  'The old elements go.
  If ElementsNeedRelease(Unit, Target) Then
    EmitReleaseOld Unit, State, Target, Old, Place, False
  Else
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".free, label %" & Label & ".after"
    AddLine State, Label & ".free:"
    AddLine State, "  call void @ube.array.free(ptr " & Name & ".old)"
    AddLine State, "  br label %" & Label & ".after"
    AddLine State, Label & ".after:"
  End If
  AddLine State, "  br label %" & Prefix & ".end"
  Slots = State.TempSlots
  AddLine State, Prefix & ".takelocked:"
  EmitSetError State, ERROR_LOCKED
  EmitReleaseBlockAt Unit, State, Target, Slot
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".takemismatch:"
  EmitSetError State, ERROR_TYPE_MISMATCH
  EmitReleaseBlockAt Unit, State, Target, Slot
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Gives back the dynamic array's block in the slot Slot (null for none; DimNode: the Dim of an array of its
'type), with what its elements hold (EmitReleaseOld), and empties the slot.
Private Sub EmitReleaseBlockAt(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Slot As String)
  Dim Name As String
  Dim Label As String

  If ElementsNeedRelease(Unit, DimNode) Then
    EmitReleaseOld Unit, State, DimNode, Slot, "", False
  Else
    Name = NewTemp(State)
    Label = Mid$(Name, 2)
    AddLine State, "  " & Name & ".block = load ptr, ptr " & Slot
    AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".block, null"
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".free, label %" & Label & ".after"
    AddLine State, Label & ".free:"
    AddLine State, "  call void @ube.array.free(ptr " & Name & ".block)"
    AddLine State, "  br label %" & Label & ".after"
    AddLine State, Label & ".after:"
  End If
  AddLine State, "  store ptr null, ptr " & Slot
End Sub

'Returns the IR name of the copy routine of an array (Copied: its Dim or member) and notes the array, so the
'routine is written after the module's procedures (EmitArrayCopyRoutines); the library routines it may call
'are noted now (ReferStringRoutines).
Private Function ArrayCopyRoutine(Unit As SourceUnit, State As EmitState, ByVal Copied As Long) As String
  If (InStr(State.ArrayCopies, " " & CStr(Copied) & " ") = 0) Then
    State.ArrayCopies = State.ArrayCopies & CStr(Copied) & " "
    ReferStringRoutines Unit, State
  End If
  ArrayCopyRoutine = "@m" & CStr(Unit.Index) & ".a" & CStr(Copied) & ".copy"
End Function

'Writes the copy routines of the arrays the module copies whole (ArrayCopyRoutine), each (ptr %ctx, ptr
'<place>): the place holds the block to copy, or null; it gets a copy of its own, whose Strings and records are
'copied in turn (EmitDynamicMemberWalk, as for a dynamic array in a record). Without memory the place is
'emptied, or the Strings that failed are left empty, and error 7 is raised for the caller's check.
Private Sub EmitArrayCopyRoutines(Unit As SourceUnit, State As EmitState)
  Dim Start As Long
  Dim Finish As Long
  Dim Copied As Long

  Start = 2
  Do While (Start <= Len(State.ArrayCopies))
    Finish = InStr(Start, State.ArrayCopies, " ")
    If (Finish = 0) Then Exit Do
    Copied = CLng(Mid$(State.ArrayCopies, Start, (Finish - Start)))
    Start = (Finish + 1)
    AddLine State, ""
    AddLine State, "define internal void " & ArrayCopyRoutine(Unit, State, Copied) & "(ptr %ctx, ptr %p) {"
    AddLine State, "entry:"
    AddLine State, "  %failed = alloca i8"
    AddLine State, "  store i8 0, ptr %failed"
    EmitDynamicMemberWalk Unit, State, Copied, "%p", True
    AddLine State, "  ret void"
    AddLine State, "}"
  Loop
End Sub

'Returns the IR name of the release routine of the arrays a Function gives (Value: the Function's value, its
'Dim) and notes it, so the routine is written after the module's procedures (EmitArrayTempRoutines); the
'library routines it may call are noted now (ReferStringRoutines).
Private Function ArrayTempRoutine(Unit As SourceUnit, State As EmitState, ByVal Value As Long) As String
  If (InStr(State.ArrayTemps, " " & CStr(Value) & " ") = 0) Then
    State.ArrayTemps = State.ArrayTemps & CStr(Value) & " "
    ReferStringRoutines Unit, State
  End If
  ArrayTempRoutine = "@m" & CStr(Unit.Index) & ".a" & CStr(Value) & ".release"
End Function

'Writes the release routines of the arrays that wait in temporary slots (ArrayTempRoutine), each (ptr %ctx,
'ptr <slot>): the slot's block, if any, goes back with what its elements hold (EmitReleaseBlockAt), and the
'slot is emptied.
Private Sub EmitArrayTempRoutines(Unit As SourceUnit, State As EmitState)
  Dim Start As Long
  Dim Finish As Long
  Dim Value As Long

  Start = 2
  Do While (Start <= Len(State.ArrayTemps))
    Finish = InStr(Start, State.ArrayTemps, " ")
    If (Finish = 0) Then Exit Do
    Value = CLng(Mid$(State.ArrayTemps, Start, (Finish - Start)))
    Start = (Finish + 1)
    AddLine State, ""
    AddLine State, "define internal void " & ArrayTempRoutine(Unit, State, Value) & "(ptr %ctx, ptr %slot) {"
    AddLine State, "entry:"
    EmitReleaseBlockAt Unit, State, Value, "%slot"
    AddLine State, "  ret void"
    AddLine State, "}"
  Loop
End Sub

'Puts the array a call of a Function that returns one gave (Node: the call, its value the block's address, null
'for none) into the call's temporary slot (%a<node>, made once, empty at the procedure's start), whose address
'becomes the call's value: the place of the array that its element, LBound, UBound, an array parameter or
'A = F() (which empties the slot) reads. What the slot had goes back first. The slot is noted as a temporary
'object ("a<routine>=<slot>", EmitReleaseObjectSlots): it goes back with the statement, on its error exits and
'as the procedure ends (VB6, measured 2026-12-13: Items()(2).Name ends the objects before the next line).
Private Sub EmitArrayTemp(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Slot As String
  Dim Noted As String

  Slot = "%a" & CStr(Node)
  Noted = "a" & ArrayTempRoutine(Unit, State, ArrayCallValue(Unit, Node)) & "=" & Slot
  If (InStr(State.SlotsMade, " " & Slot & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Slot & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Slot & " = alloca ptr" & vbLf & "  store ptr null, ptr " & Slot
    AddFrame State, 16
    State.ObjectSlots = State.ObjectSlots & " " & Noted
  End If
  If (InStr(State.ObjectTemps & " ", " " & Noted & " ") = 0) Then State.ObjectTemps = State.ObjectTemps & " " & Noted
  AddLine State, "  call void " & ArrayTempRoutine(Unit, State, ArrayCallValue(Unit, Node)) & "(ptr %ctx, ptr " & Slot & ")"
  AddLine State, "  store ptr " & State.Values(Node) & ", ptr " & Slot
  State.Values(Node) = Slot
End Sub

'Writes <dynamic Byte array> = <String> (NODE_BYTES_SET) as the statement whose block is Prefix: the String is
'worked out, then @ube.array.bytes (EmitArrayRoutines) gives the array its bytes as elements, or the statement
'ends with error 7 or 10. A temporary String is freed.
Private Sub EmitBytesSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As String
  Dim Place As String
  Dim Slots As String

  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  EmitWithCheck Unit, State, Statement, Prefix
  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Unit.Nodes(Statement).Extra, Prefix
  Value = State.Values(Unit.Nodes(Statement).Extra)
  Place = ArrayPlace(Unit, State, Statement)
  AddLine State, "  %" & Prefix & ".result = call i32 @ube.array.bytes(ptr " & Place & ", i64 " & Value & ")"
  ReleaseNodeTemp Unit, State, Unit.Nodes(Statement).Extra
  AddLine State, "  switch i32 %" & Prefix & ".result, label %" & Prefix & ".end [i32 7, label %" & Prefix & ".nomemory i32 10, label %" & _
    Prefix & ".locked]"
  Slots = State.TempSlots
  AddLine State, Prefix & ".nomemory:"
  EmitSetError State, ERROR_OUT_OF_MEMORY
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".locked:"
  EmitSetError State, ERROR_LOCKED
  EmitReleaseTemps State, Slots
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes a ReDim or Erase that reaches a member through an object bound late (Statement: Size ARRAY_COPY; ReDim VV.V(2),
'ReDim A(1).V(2), Erase O.V) as the statement whose block is Prefix. VB6 works out a ReDim's bounds, reads the member
'and changes only that copy, which it drops (measured 2026-12-21). UBE does the same up to the read, so the errors are
'VB6's (6 for a bound, 91 for Nothing, 424 when there is no object, 438 when it has no such member, 13 when what Erase
'reads holds no array), then fails where VB6 would do nothing, with error 10, "This array is fixed or temporarily
'locked": the statement could change only a copy, never the object's member (owner's decision, 2026-12-21, that such a
'statement must raise an error; the number is the agent's decision: VB6's error for a ReDim or Erase that may not
'change the array it names).
Private Sub EmitArrayCopy(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim First As Long
  Dim Top As Long
  Dim Name As String

  EmitWithCheck Unit, State, Statement, Prefix
  If (Unit.Nodes(Statement).Kind = NODE_REDIM) Then Call EmitReDimLimits(Unit, State, Statement, Prefix)
  Top = Unit.Nodes(Statement).Index
  If (Unit.Nodes(Statement).Qualifier <> 0) Then
    'Written with dots (ReDim VV.V(2)): its value's nodes were added by the checks, from its Length (ArrayCopyValue).
    First = Unit.Nodes(Statement).Length
  Else
    'After an element or a call (ReDim A(1).V(2)): right after the statement's node (ParseArrayName).
    First = (Statement + 1)
  End If
  EmitExpression Unit, State, First, Top, Prefix
  Name = NewTemp(State)
  If (Unit.Nodes(Statement).Kind = NODE_ERASE) Then
    AddLine State, "  " & Name & ".kind = load i16, ptr " & State.Values(Top)
    AddLine State, "  " & Name & ".isarray = icmp uge i16 " & Name & ".kind, " & CStr(VARIANT_ARRAY)
  End If
  ReleaseNodeTemp Unit, State, Top
  If (Unit.Nodes(Statement).Kind = NODE_ERASE) Then
    AddLine State, "  br i1 " & Name & ".isarray, label %" & Prefix & ".copy, label %" & Prefix & ".notarray"
    AddLine State, Prefix & ".notarray:"
    EmitSetError State, ERROR_TYPE_MISMATCH
    EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  Else
    AddLine State, "  br label %" & Prefix & ".copy"
  End If
  AddLine State, Prefix & ".copy:"
  EmitSetError State, ERROR_LOCKED
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes one array of an Erase as the statement whose block is Prefix: a dynamic array's elements are given
'back (error 10 while it is locked), a fixed array's set to 0.
Private Sub EmitErase(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim DimNode As Long
  Dim Old As String
  Dim Place As String

  If (Unit.Nodes(Statement).Size = ERASE_VARIANT) Then
    EmitEraseVariant Unit, State, Statement, Prefix
    Exit Sub
  End If
  If (Unit.Nodes(Statement).Size = ARRAY_COPY) Then
    EmitArrayCopy Unit, State, Statement, Prefix
    Exit Sub
  End If
  DimNode = ArrayOf(Unit, Statement)
  EmitWithCheck Unit, State, Statement, Prefix
  EmitHeldArray Unit, State, Statement, Prefix
  Place = ArrayPlace(Unit, State, Statement)
  If (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then
    If ElementsNeedRelease(Unit, DimNode) Then
      Old = "%" & Prefix & ".old"
      State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Old & " = alloca ptr"
      AddFrame State, 16
      AddLine State, "  store ptr null, ptr " & Old
    Else
      Old = "null"
    End If
    AddLine State, "  %" & Prefix & ".result = call i32 @ube.array.erase(ptr " & Place & ", ptr " & Old & ")"
    If (Old <> "null") Then EmitReleaseOld Unit, State, DimNode, Old, Place, False
    AddLine State, "  %" & Prefix & ".failed = icmp ne i32 %" & Prefix & ".result, 0"
    AddLine State, "  br i1 %" & Prefix & ".failed, label %" & Prefix & ".locked, label %" & Prefix & ".end"
    AddLine State, Prefix & ".locked:"
    EmitSetError State, ERROR_LOCKED
    EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  Else
    If ((Unit.Nodes(DimNode).Flags = TYPE_STRING) Or (Unit.Nodes(DimNode).Flags = TYPE_OBJECT)) Then
      'A fixed array of Strings or objects: each is given back and made empty or Nothing, in order (VB6,
      'measured 2026-12-09 and 2026-12-12).
      EmitReleaseElements Unit, State, DimNode, Place, "0", CStr(Unit.Nodes(DimNode).Size \ 8), True
    ElseIf ElementsNeedRelease(Unit, DimNode) Then
      'A fixed array of records with Strings: their Strings are given back, then every member is set to 0 (VB6,
      'measured 2026-12-09).
      EmitFreeRecords Unit, State, Unit.Nodes(DimNode).Record, Place, (Unit.Nodes(DimNode).Size \ ElementBytes(Unit, DimNode))
      AddLine State, "  call void @llvm.memset.p0.i64(ptr " & Place & ", i8 0, i64 " & CStr(Unit.Nodes(DimNode).Size) & ", i1 false)"
    Else
      AddLine State, "  call void @llvm.memset.p0.i64(ptr " & Place & ", i8 0, i64 " & CStr(Unit.Nodes(DimNode).Size) & ", i1 false)"
    End If
    AddLine State, "  br label %" & Prefix & ".end"
  End If
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes Erase of a Variant (Statement: its NODE_ERASE, Size ERASE_VARIANT; a variable or one in a record) as the
'statement whose block is Prefix: the array it holds is given back with its elements and its VarType stays, with no
'elements (VB6, measured 2026-12-14 and 2026-12-21); a Variant that holds no array raises error 13 and keeps its value.
Private Sub EmitEraseVariant(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Place As String
  Dim Name As String

  EmitWithCheck Unit, State, Statement, Prefix
  EmitHeldArray Unit, State, Statement, Prefix
  If (Unit.Nodes(Statement).Index <> 0) Then
    'The Variant in a record an element gives (Erase H(2).V): where the reference's value says.
    Place = State.Values(Unit.Nodes(Statement).Index)
  Else
    Place = VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset)
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".kind = load i16, ptr " & Place
  AddLine State, "  " & Name & ".isarray = icmp uge i16 " & Name & ".kind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  br i1 " & Name & ".isarray, label %" & Mid$(Name, 2) & ".array, label %" & Prefix & ".notarray"
  AddLine State, Mid$(Name, 2) & ".array:"
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Place & ", i64 8"
  AddLine State, "  " & Name & ".block = load i64, ptr " & Name & ".numberp"
  'A caller's array passed itself (VARIANT_BYREF) is erased as the array itself: a dynamic one gives its
  'elements back, a fixed one's are set to 0 (VB6, measured 2026-12-14); a locked one is error 10.
  AddLine State, "  " & Name & ".byref = icmp uge i16 " & Name & ".kind, " & CStr(VARIANT_BYREF)
  AddLine State, "  br i1 " & Name & ".byref, label %" & Mid$(Name, 2) & ".linked, label %" & Mid$(Name, 2) & ".own"
  AddLine State, Mid$(Name, 2) & ".linked:"
  AddLine State, "  " & Name & ".place = inttoptr i64 " & Name & ".block to ptr"
  AddLine State, "  " & Name & ".element = and i16 " & Name & ".kind, " & CStr(VARIANT_ARRAY - 1)
  AddLine State, "  " & Name & ".result = call i32 @ube.vararray.eraselinked(ptr %ctx, ptr " & Name & ".place, i16 " & Name & ".element, ptr " & State.FreeName & ")"
  AddLine State, "  " & Name & ".erased = icmp eq i32 " & Name & ".result, 0"
  AddLine State, "  br i1 " & Name & ".erased, label %" & Prefix & ".end, label %" & Prefix & ".locked"
  AddLine State, Mid$(Name, 2) & ".own:"
  'Locked (an element passed itself, EmitLinkedArgument): error 10 and the array kept (VB6, measured 2026-12-15).
  AddLine State, "  " & Name & ".has = icmp ne i64 " & Name & ".block, 0"
  AddLine State, "  br i1 " & Name & ".has, label %" & Mid$(Name, 2) & ".guard, label %" & Mid$(Name, 2) & ".free"
  AddLine State, Mid$(Name, 2) & ".guard:"
  AddLine State, "  " & Name & ".blockp = inttoptr i64 " & Name & ".block to ptr"
  AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".blockp, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
  AddLine State, "  " & Name & ".inuse = icmp ne i32 " & Name & ".locks, 0"
  AddLine State, "  br i1 " & Name & ".inuse, label %" & Prefix & ".locked, label %" & Mid$(Name, 2) & ".free"
  AddLine State, Mid$(Name, 2) & ".free:"
  AddLine State, "  store i64 0, ptr " & Name & ".numberp"
  AddLine State, "  call void @ube.vararray.drop(ptr %ctx, i64 " & Name & ".block, i16 " & Name & ".kind, ptr " & State.FreeName & ")"
  AddLine State, "  br label %" & Prefix & ".end"
  AddLine State, Prefix & ".notarray:"
  EmitSetError State, ERROR_TYPE_MISMATCH
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  AddLine State, Prefix & ".locked:"
  EmitSetError State, ERROR_LOCKED
  EmitErrorJump State, NewSite(State, Prefix & ".end"), Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Gives back what ReDim or Erase of an array (DimNode: its Dim) whose elements need it (ElementsNeedRelease)
'left in the slot Old (EmitArrayRoutines): the block it took from the array, or null. What its elements hold
'is given back (EmitReleaseElements; objects end in the order of their elements, VB6, measured 2026-12-12):
'with Preserve only beyond the elements the new block took over, else all of it; then the block, unless it is
'a fixed array's (Erase: its elements are set to 0 instead). Place is the array's place.
Private Sub EmitReleaseOld(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Old As String, ByVal Place As String, ByVal Keeps As Boolean)
  Dim Name As String
  Dim Label As String
  Dim Start As String

  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Old
  AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".block, null"
  AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".release, label %" & Label & ".after"
  AddLine State, Label & ".release:"
  AddLine State, "  " & Name & ".totalp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Name & ".total = load i64, ptr " & Name & ".totalp"
  AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
  If Keeps Then
    'ReDim Preserve gave back the old block only after it took over as many elements as both have.
    AddLine State, "  " & Name & ".new = load ptr, ptr " & Place
    AddLine State, "  " & Name & ".newtotalp = getelementptr i8, ptr " & Name & ".new, i64 " & CStr(BLOCK_TOTAL)
    AddLine State, "  " & Name & ".newtotal = load i64, ptr " & Name & ".newtotalp"
    AddLine State, "  " & Name & ".fewer = icmp ult i64 " & Name & ".newtotal, " & Name & ".total"
    AddLine State, "  " & Name & ".start = select i1 " & Name & ".fewer, i64 " & Name & ".newtotal, i64 " & Name & ".total"
    Start = Name & ".start"
  Else
    Start = "0"
  End If
  EmitReleaseElements Unit, State, DimNode, Name & ".data", Start, Name & ".total", False
  AddLine State, "  " & Name & ".flagsp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_FLAGS)
  AddLine State, "  " & Name & ".flags = load i64, ptr " & Name & ".flagsp"
  AddLine State, "  " & Name & ".fixed = icmp ne i64 " & Name & ".flags, 0"
  AddLine State, "  br i1 " & Name & ".fixed, label %" & Label & ".zero, label %" & Label & ".free"
  AddLine State, Label & ".zero:"
  AddLine State, "  " & Name & ".sizep = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_SIZE)
  AddLine State, "  " & Name & ".size = load i64, ptr " & Name & ".sizep"
  AddLine State, "  " & Name & ".bytes = mul i64 " & Name & ".total, " & Name & ".size"
  AddLine State, "  call void @llvm.memset.p0.i64(ptr " & Name & ".data, i8 0, i64 " & Name & ".bytes, i1 false)"
  AddLine State, "  br label %" & Label & ".after"
  AddLine State, Label & ".free:"
  AddLine State, "  call void @ube.array.free(ptr " & Name & ".block)"
  AddLine State, "  br label %" & Label & ".after"
  AddLine State, Label & ".after:"
End Sub

'Gives back what the elements Start to Count - 1 (i64 IR values) of an array (DimNode: its Dim; ElementsNeedRelease)
'hold, its elements starting at Base, in a loop, in order: of Strings, the characters, skipping the empty ones
'(EmitFree), with Clear each one made empty too; of objects, a reference each, the element made Nothing first
'(a Class_Terminate that runs sees it so); of records, through their Type's free routine (RecordRoutine), which
'empties them. The library's StringFree is found here when not yet known.
Private Sub EmitReleaseElements(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Base As String, ByVal Start As String, ByVal Count As String, ByVal Clear As Boolean)
  Dim Name As String
  Dim Label As String
  Dim TypeNode As Long

  TypeNode = ElementRecord(Unit, DimNode)
  If (Unit.Nodes(DimNode).Flags = TYPE_STRING) Then
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  End If
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  br label %" & Label & ".start"
  AddLine State, Label & ".start:"
  AddLine State, "  " & Name & ".any = icmp ult i64 " & Start & ", " & Count
  AddLine State, "  br i1 " & Name & ".any, label %" & Label & ".loop, label %" & Label & ".done"
  AddLine State, Label & ".loop:"
  AddLine State, "  " & Name & ".i = phi i64 [ " & Start & ", %" & Label & ".start ], [ " & Name & ".next, %" & Label & ".step ]"
  If (TypeNode <> 0) Then
    AddLine State, "  " & Name & ".at = mul i64 " & Name & ".i, " & CStr(Unit.Nodes(TypeNode).Size)
    AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & Base & ", i64 " & Name & ".at"
    AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Name & ".p)"
    AddLine State, "  br label %" & Label & ".step"
  Else
    AddLine State, "  " & Name & ".p = getelementptr i64, ptr " & Base & ", i64 " & Name & ".i"
    AddLine State, "  " & Name & ".s = load i64, ptr " & Name & ".p"
    AddLine State, "  " & Name & ".set = icmp ne i64 " & Name & ".s, 0"
    AddLine State, "  br i1 " & Name & ".set, label %" & Label & ".free, label %" & Label & ".step"
    AddLine State, Label & ".free:"
    If (Unit.Nodes(DimNode).Flags = TYPE_OBJECT) Then
      AddLine State, "  store i64 0, ptr " & Name & ".p"
      AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".s)"
    Else
      EmitFree State, Name & ".s"
      If Clear Then AddLine State, "  store i64 0, ptr " & Name & ".p"
    End If
    AddLine State, "  br label %" & Label & ".step"
  End If
  AddLine State, Label & ".step:"
  AddLine State, "  " & Name & ".next = add i64 " & Name & ".i, 1"
  AddLine State, "  " & Name & ".more = icmp ult i64 " & Name & ".next, " & Count
  AddLine State, "  br i1 " & Name & ".more, label %" & Label & ".loop, label %" & Label & ".done"
  AddLine State, Label & ".done:"
End Sub

'Writes <target> = <expression> as the statement whose block is Prefix: works out the expression, checks
'that it fits in the target's type and stores it. Any run-time error abandons the statement. The target is a
'variable (also the value of a Function).
Private Sub EmitAssignment(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As String
  Dim Fits As String
  Dim TargetType As Long
  Dim Target As String
  Dim Carry As String

  If (Unit.Nodes(Statement).Index <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Statement).Index).Kind = NODE_MID_TARGET) Then
      EmitMidStatement Unit, State, Statement, Prefix
      Exit Sub
    End If
    If (Unit.Nodes(Unit.Nodes(Statement).Index).Kind = NODE_VARIANT_OPERATION) Then
      'An element of the array a Variant holds (V(1) = 5).
      EmitVariantItemSet Unit, State, Statement, False, Prefix
      Exit Sub
    End If
  End If
  TargetType = ReferenceType(Unit, Statement)
  EmitWithCheck Unit, State, Statement, Prefix
  'A field of an As New variable's object (X.Name = F()): X's object is made before the value (VB6, measured
  '2026-12-12).
  If (IsClassMember(Unit, Unit.Nodes(Statement).Member) And (Unit.Nodes(Statement).Index = 0)) Then
    EmitMadeAtUse Unit, State, ObjectPlaceDim(Unit, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), _
      VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), 0, "", Prefix
  End If
  State.StoreTarget = Unit.Nodes(Statement).Index
  Call EmitStoreExpression(Unit, State, Statement, False, Prefix)
  State.StoreTarget = 0
  'A field of an object: its place after the value, which may have let go of the object (EmitObjectPlace).
  EmitObjectPlace Unit, State, Statement, Prefix
  Target = ReferenceAddress(Unit, State, Statement)
  Value = State.Values(Unit.Nodes(Statement).Extra)
  If (Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT) Then
    'A number, Boolean or String (or Empty, Null) stored into a Variant.
    EmitVariantStore Unit, State, Statement, Unit.Nodes(Statement).Extra, Target, False, Prefix
    EmitTargetStored Unit, State, Statement, Target, Prefix
    AddLine State, "  br label %" & Prefix & ".end"
    EmitErrorExits State, Prefix, Prefix & ".end"
    AddLine State, Prefix & ".end:"
    Exit Sub
  ElseIf (TargetType = TYPE_RECORD) Then
    'A whole record is copied byte for byte (it may be the same one), its Strings each (EmitRecordCopy). A
    'Variant that holds an object has no value to copy without Set (VB6: error 438, measured 2026-12-12).
    If IsVariantRecord(Unit, ReferenceRecord(Unit, Statement)) Then EmitRefuseObject State, Value, Prefix
    Target = StoreAddress(Unit, State, Statement, Target, Prefix)
    EmitRecordCopy Unit, State, ReferenceRecord(Unit, Statement), Target, Value, Prefix
    EmitTargetStored Unit, State, Statement, Target, Prefix
    AddLine State, "  br label %" & Prefix & ".end"
    EmitErrorExits State, Prefix, Prefix & ".end"
    AddLine State, Prefix & ".end:"
    Exit Sub
  ElseIf (TargetType = TYPE_STRING) Then
    'A String gets a copy of its own (it may be its own value: S = S); then the one it had is freed. A joined
    'String or a string function's is new already: it is taken out of its slot instead.
    Fits = OwnedString(Unit, State, Statement, Unit.Nodes(Statement).Extra, Prefix)
    Target = StoreAddress(Unit, State, Statement, Target, Prefix)
    AddLine State, "  " & Fits & ".old = load i64, ptr " & Target
    AddLine State, "  store i64 " & Fits & ", ptr " & Target
    'Freeing cannot fail, so the statement is done once the copy is stored (EmitFree).
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
    EmitFree State, Fits & ".old"
    AddLine State, "  br label %" & Prefix & ".end"
    EmitErrorExits State, Prefix, Prefix & ".end"
    AddLine State, Prefix & ".end:"
    Exit Sub
  End If
  If (Unit.Nodes(Statement).Size = CONVERT_TO_NUMBER) Then
    'A String is read as a number (any store converts, owner 2026-12-09).
    Value = EmitStringAsNumber(Unit, State, Unit.Nodes(Statement).Extra, TargetType, Prefix)
  End If
  If IsFloatType(TargetType) Then
    'A Single or Double: the value is one already (its Wanted, EmitConvert).
    Target = StoreAddress(Unit, State, Statement, Target, Prefix)
    AddLine State, "  store " & IRType(TargetType) & " " & Value & ", ptr " & Target
    AddLine State, "  br label %" & Prefix & ".end"
    EmitErrorExits State, Prefix, Prefix & ".end"
    AddLine State, Prefix & ".end:"
    Exit Sub
  End If
  Fits = NewTemp(State)
  'The value's carry (CarryOf): a String read as a number is carried as the target's type is.
  If (Unit.Nodes(Statement).Size = CONVERT_TO_NUMBER) Then Carry = CarryOfType(TargetType) Else Carry = CarryOf(Unit, Unit.Nodes(Statement).Extra)
  If (TargetType = TYPE_BOOLEAN) Then
    'Any value but 0 becomes True (-1), as in VB6 (measured); nothing can overflow.
    AddLine State, "  " & Fits & ".true = icmp ne " & Carry & " " & Value & ", 0"
    AddLine State, "  " & Fits & ".value = select i1 " & Fits & ".true, i16 -1, i16 0"
  Else
    AddLine State, "  br i1 " & EmitFitsTest(State, Fits, Value, Carry, TargetType) & ", label %" & Prefix & ".store, label %" & Prefix & ".overflow"
    AddLine State, Prefix & ".store:"
    EmitNarrow State, Fits & ".value", Value, Carry, TargetType
  End If
  Target = StoreAddress(Unit, State, Statement, Target, Prefix)
  AddLine State, "  store " & IRType(TargetType) & " " & Fits & ".value, ptr " & Target
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the store of a value (Value: its top node, worked out; no Variant) into a Variant (Target: its address,
'before StoreAddress; Holder: the statement marked CONVERT_TO_VARIANT, whose Length is the VarType the value
'gets). A Variant is the library's VariantData (std-lib\Variants.bas): its Kind (the VarType, 2 bytes) at 0, its
'Number at 8 (a whole number, a Boolean's -1 or 0, a Currency's 1/10000ths, a Single's, Double's or Date's bits
'as a Double) and its Text at 16 (a String's, else 0). A whole number that does not fit its VarType gets the
'next larger one (Byte, Integer, Long, LongLong; VB6 widens too); beyond a LongLong it is error 6. The String
'the Variant had is freed once the new value is in.
Private Sub EmitVariantStore(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Value As Long, ByVal Target As String, ByVal IsPlaced As Boolean, ByVal Prefix As String)
  EmitVariantStoreKind Unit, State, Holder, Unit.Nodes(Holder).Length, Value, Target, IsPlaced, Prefix
End Sub

'Writes the store of a value into a Variant as EmitVariantStore does, with the VarType it gets given (Kind).
Private Sub EmitVariantStoreKind(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Kind As Long, ByVal Value As Long, ByVal Target As String, ByVal IsPlaced As Boolean, ByVal Prefix As String)
  Dim Name As String
  Dim KindValue As String
  Dim Number As String
  Dim Text As String
  Dim Given As String

  If (Kind >= VARIANT_ARRAY) Then
    EmitVariantArrayStore Unit, State, Holder, Kind, Value, Target, IsPlaced, Prefix
    Exit Sub
  End If
  Given = State.Values(Value)
  Name = NewTemp(State)
  KindValue = CStr(Kind)
  Number = "0"
  Text = "0"
  Select Case Kind
    Case VARIANT_EMPTY, VARIANT_NULL
      'Nothing but the kind.
    Case VARIANT_OBJECT
      'An object (0 for Nothing) with a reference of its own.
      AddLine State, "  call void @ube.obj.addref(i64 " & Given & ")"
      Number = Given
    Case VARIANT_STRING
      Text = OwnedString(Unit, State, Holder, Value, Prefix)
    Case VARIANT_SINGLE
      AddLine State, "  " & Name & ".double = fpext float " & Given & " to double"
      AddLine State, "  " & Name & ".bits = bitcast double " & Name & ".double to i64"
      Number = Name & ".bits"
    Case VARIANT_DOUBLE, VARIANT_DATE
      AddLine State, "  " & Name & ".bits = bitcast double " & Given & " to i64"
      Number = Name & ".bits"
    Case VARIANT_CURRENCY, VARIANT_ERROR
      'A Currency's 1/10000ths; an error value's number (448 for a left-out Optional Variant).
      EmitCutTo State, Name & ".bits", Given, CarryOf(Unit, Value), 64
      Number = Name & ".bits"
    Case VARIANT_BOOLEAN
      AddLine State, "  " & Name & ".true = icmp ne " & CarryOf(Unit, Value) & " " & Given & ", 0"
      AddLine State, "  " & Name & ".bits = select i1 " & Name & ".true, i64 -1, i64 0"
      Number = Name & ".bits"
    Case VARIANT_LONG128
      'Its low 64 bits in Number, its high 64 bits where a String's Text is.
      Given = CarriedAs(State, Given, CarryOf(Unit, Value), "i128")
      AddLine State, "  " & Name & ".bits = trunc i128 " & Given & " to i64"
      AddLine State, "  " & Name & ".top = lshr i128 " & Given & ", 64"
      AddLine State, "  " & Name & ".highbits = trunc i128 " & Name & ".top to i64"
      Number = Name & ".bits"
      Text = Name & ".highbits"
    Case Else
      AddLine State, "  br i1 " & EmitFitsTest(State, Name, Given, CarryOf(Unit, Value), TYPE_LONGLONG) & ", label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".overflow"
      AddLine State, Mid$(Name, 2) & ".ok:"
      EmitCutTo State, Name & ".bits", Given, CarryOf(Unit, Value), 64
      Number = Name & ".bits"
      KindValue = CStr(VARIANT_LONGLONG)
      If (Kind <> VARIANT_LONGLONG) Then
        KindValue = EmitWiderKind(State, Name & ".l", Number, TYPE_LONG, VARIANT_LONG, KindValue)
        If (Kind <> VARIANT_LONG) Then
          KindValue = EmitWiderKind(State, Name & ".i", Number, TYPE_INTEGER, VARIANT_INTEGER, KindValue)
          If (Kind = VARIANT_BYTE) Then KindValue = EmitWiderKind(State, Name & ".b", Number, TYPE_BYTE, VARIANT_BYTE, KindValue)
        End If
      End If
  End Select
  If Not IsPlaced Then Target = StoreAddress(Unit, State, Holder, Target, Prefix)
  EmitVariantPut Unit, State, Name, Target, KindValue, Number, Text, Prefix
End Sub

'Writes the store of an array into a Variant (Kind: VARIANT_ARRAY plus its elements' VarType; Value: a whole
'array, or a call of a Function that gives one, worked out; Target, IsPlaced, Holder as for EmitVariantStore).
'The array a call gave is taken from its temporary slot (EmitArrayTemp) as it is; any other is copied, the
'copy with copies of its Strings, references to its objects and copies of its Variants (@ube.vararray.copy;
'a fixed array's block of its own first, EmitArrayPlaceOf). The Variant gets it even when a String could not be
'copied (that one empty, error 7 raised after the store), so nothing is lost.
Private Sub EmitVariantArrayStore(Unit As SourceUnit, State As EmitState, ByVal Holder As Long, ByVal Kind As Long, ByVal Value As Long, ByVal Target As String, ByVal IsPlaced As Boolean, ByVal Prefix As String)
  Dim Name As String
  Dim Place As String
  Dim Copy As String
  Dim Number As String
  Dim Element As Long

  Name = NewTemp(State)
  If (ArrayCallValue(Unit, Value) <> 0) Then
    AddLine State, "  " & Name & ".block = load ptr, ptr " & State.Values(Value)
    AddLine State, "  store ptr null, ptr " & State.Values(Value)
    AddLine State, "  " & Name & ".bits = ptrtoint ptr " & Name & ".block to i64"
    Number = Name & ".bits"
  Else
    If (Unit.Nodes(ArrayOf(Unit, Value)).Bounds = DYNAMIC_BOUNDS) Then
      Place = ArrayPlace(Unit, State, Value)
    Else
      Place = EmitArrayPlaceOf(Unit, State, Value, Holder)
    End If
    Element = (Kind - VARIANT_ARRAY)
    'A ParamArray's elements hold their variables' values again first (VB6: W = P reads the variables).
    If IsLinkedParamArray(Unit, ArrayOf(Unit, Value)) Then EmitParamArrayReadAll Unit, State, Place, Prefix
    'StringCopy is the deepest the copy calls (objects only get a reference more).
    If ((Element = VARIANT_STRING) Or (Element = VARIANT_VARIANT)) Then EmitStackCheck Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), Name, Prefix, LIBRARY_STACK
    Copy = "%" & Mid$(Name, 2) & ".v"
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Copy & " = alloca [3 x i64], align 8" & vbLf & "  " & Copy & ".failed = alloca i8"
    AddFrame State, 32
    AddFrame State, 16
    AddLine State, "  " & Name & ".from = load ptr, ptr " & Place
    AddLine State, "  " & Name & ".frombits = ptrtoint ptr " & Name & ".from to i64"
    AddLine State, "  store i16 " & CStr(Kind) & ", ptr " & Copy
    AddLine State, "  " & Name & ".vnumberp = getelementptr i8, ptr " & Copy & ", i64 8"
    AddLine State, "  store i64 " & Name & ".frombits, ptr " & Name & ".vnumberp"
    AddLine State, "  " & Name & ".vtextp = getelementptr i8, ptr " & Copy & ", i64 16"
    AddLine State, "  store i64 0, ptr " & Name & ".vtextp"
    AddLine State, "  store i8 0, ptr " & Copy & ".failed"
    AddLine State, "  call void @ube.vararray.copy(ptr %ctx, ptr " & Copy & ", ptr " & CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), False) & _
      ", ptr " & Copy & ".failed)"
    AddLine State, "  " & Name & ".copied = load i64, ptr " & Name & ".vnumberp"
    Number = Name & ".copied"
  End If
  If Not IsPlaced Then Target = StoreAddress(Unit, State, Holder, Target, Prefix)
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  EmitVariantPut Unit, State, Name, Target, CStr(Kind), Number, "0", Prefix
  If (Len(Copy) > 0) Then EmitRaisedCheck State, Name & "r", Prefix, ""
End Sub

'Puts a new value into a Variant (Target: its address; Name names the IR values): its kind (KindValue, an
'i16), Number and Text (i64 values, taken over as they are); then the String it had is freed and the object it
'had loses its reference. A Long128's high bits where Text is are no String (VARIANT_LONG128): not freed.
'A Variant whose own array is locked (one of its elements passed itself, EmitLinkedArgument) keeps its value:
'error 10, the new value given back, and the statement ends (Prefix.raised; VB6, measured 2026-12-15).
Private Sub EmitVariantPut(Unit As SourceUnit, State As EmitState, ByVal Name As String, ByVal Target As String, ByVal KindValue As String, ByVal Number As String, ByVal Text As String, ByVal Prefix As String)
  AddLine State, "  " & Name & ".textp = getelementptr i8, ptr " & Target & ", i64 16"
  AddLine State, "  " & Name & ".oldtext = load i64, ptr " & Name & ".textp"
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Target & ", i64 8"
  EmitVariantOldObject State, Name, Target
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  AddLine State, "  " & Name & ".heldarray = icmp uge i16 " & Name & ".oldkind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  " & Name & ".ownarray = icmp ult i16 " & Name & ".oldkind, " & CStr(VARIANT_BYREF)
  AddLine State, "  " & Name & ".ownheld = and i1 " & Name & ".heldarray, " & Name & ".ownarray"
  AddLine State, "  " & Name & ".hasblock = icmp ne i64 " & Name & ".oldnumber, 0"
  AddLine State, "  " & Name & ".guarded = and i1 " & Name & ".ownheld, " & Name & ".hasblock"
  AddLine State, "  br i1 " & Name & ".guarded, label %" & Mid$(Name, 2) & ".guard, label %" & Mid$(Name, 2) & ".put"
  AddLine State, Mid$(Name, 2) & ".guard:"
  AddLine State, "  " & Name & ".blockp = inttoptr i64 " & Name & ".oldnumber to ptr"
  AddLine State, "  " & Name & ".locksp = getelementptr i8, ptr " & Name & ".blockp, i64 " & CStr(BLOCK_LOCKS)
  AddLine State, "  " & Name & ".locks = load i32, ptr " & Name & ".locksp"
  AddLine State, "  " & Name & ".inuse = icmp ne i32 " & Name & ".locks, 0"
  AddLine State, "  br i1 " & Name & ".inuse, label %" & Mid$(Name, 2) & ".refused, label %" & Mid$(Name, 2) & ".put"
  AddLine State, Mid$(Name, 2) & ".refused:"
  AddLine State, "  call void @ube.variant.discard(ptr %ctx, i16 " & KindValue & ", i64 " & Number & ", i64 " & Text & ", ptr " & State.FreeName & ")"
  EmitSetError State, ERROR_LOCKED
  AddLine State, "  br label %" & Prefix & ".raised"
  AddLine State, Mid$(Name, 2) & ".put:"
  AddLine State, "  " & Name & ".waswide = icmp eq i16 " & Name & ".oldkind, " & CStr(VARIANT_LONG128)
  AddLine State, "  " & Name & ".old = select i1 " & Name & ".waswide, i64 0, i64 " & Name & ".oldtext"
  AddLine State, "  store i16 " & KindValue & ", ptr " & Target
  AddLine State, "  store i64 " & Number & ", ptr " & Name & ".numberp"
  AddLine State, "  store i64 " & Text & ", ptr " & Name & ".textp"
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  EmitFree State, Name & ".old"
  EmitVariantOldObjectDone State, Name
  'The array it held (VARIANT_ARRAY) is given back with what its elements hold (nothing for none).
  AddLine State, "  " & Name & ".wasarray = icmp uge i16 " & Name & ".oldkind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  " & Name & ".oldarray = select i1 " & Name & ".wasarray, i64 " & Name & ".oldnumber, i64 0"
  AddLine State, "  call void @ube.vararray.drop(ptr %ctx, i64 " & Name & ".oldarray, i16 " & Name & ".oldkind, ptr " & State.FreeName & ")"
End Sub

'Reads, before a store into a Variant (Target; Name.numberp its Number's address), the object it holds (Kind
'9): Name.oldobject, else 0 (EmitVariantOldObjectDone lets go of it once the new value is in).
Private Sub EmitVariantOldObject(State As EmitState, ByVal Name As String, ByVal Target As String)
  AddLine State, "  " & Name & ".oldkind = load i16, ptr " & Target
  AddLine State, "  " & Name & ".oldnumber = load i64, ptr " & Name & ".numberp"
  AddLine State, "  " & Name & ".wasobject = icmp eq i16 " & Name & ".oldkind, " & CStr(VARIANT_OBJECT)
  AddLine State, "  " & Name & ".oldobject = select i1 " & Name & ".wasobject, i64 " & Name & ".oldnumber, i64 0"
End Sub

'Lets go of the object a Variant held before a store (EmitVariantOldObject; nothing for 0): it ends now when
'that was its last reference (VB6, measured 2026-12-12: V = 5 ends the object V held).
Private Sub EmitVariantOldObjectDone(State As EmitState, ByVal Name As String)
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".oldobject)"
End Sub

'Returns the IR value of a Variant's kind (as i16) that is Kind when a whole number (Given, an i64) fits the
'type TypeCode, else Otherwise (VariantStore). Name names the IR values it makes.
Private Function EmitWiderKind(State As EmitState, ByVal Name As String, ByVal Given As String, ByVal TypeCode As Long, ByVal Kind As Long, ByVal Otherwise As String) As String
  AddLine State, "  " & Name & ".low = icmp sge i64 " & Given & ", " & TypeSmallest(TypeCode)
  AddLine State, "  " & Name & ".high = icmp sle i64 " & Given & ", " & TypeLargest(TypeCode)
  AddLine State, "  " & Name & ".fits = and i1 " & Name & ".low, " & Name & ".high"
  AddLine State, "  " & Name & ".kind = select i1 " & Name & ".fits, i16 " & CStr(Kind) & ", i16 " & Otherwise
  EmitWiderKind = Name & ".kind"
End Function

'Works out the expression nodes First to Top in a loop (children come before their parent) and sets each
'node's IR value. An overflow jumps to the statement's overflow exit, Prefix & ".overflow".
Private Sub EmitExpression(Unit As SourceUnit, State As EmitState, ByVal First As Long, ByVal Top As Long, ByVal Prefix As String)
  EmitExpressionPart Unit, State, First, Top, Top, Prefix
End Sub

'Writes the nodes of a store (Statement: an assignment or a Set; Flags: its first node, Index: its target,
'Extra: its value's top) as EmitExpression does. Where the target is an element of the array a call gives
'(F(N)(I) = X), VB6 works out the indexes, then the value, then calls F, then converts the indexes and finds
'the element (error 9), then converts the value (error 13 after error 9; measured 2026-12-13), so the nodes
'go in that order (the call's own nodes come first in the statement), their conversions held back
'(HeldNodes). With LeaveTarget the element is left for the caller (EmitStoredTarget), which keeps a Set's
'object in its slot first; returns that target then, else 0.
Private Function EmitStoreExpression(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal LeaveTarget As Boolean, ByVal Prefix As String) As Long
  Dim First As Long
  Dim Target As Long
  Dim Value As Long
  Dim Inner As Long
  Dim Index As Long

  First = Unit.Nodes(Statement).Flags
  Target = Unit.Nodes(Statement).Index
  Value = Unit.Nodes(Statement).Extra
  If (Target <> 0) Then
    If (Unit.Nodes(Target).Kind = NODE_INDEX) Then
      If (Unit.Nodes(Target).Extra <> 0) Then
        If (ArrayCallValue(Unit, Unit.Nodes(Target).Extra) <> 0) Then Inner = Unit.Nodes(Target).Extra
      End If
    End If
  End If
  If ((Inner = 0) And Not LeaveTarget) Then
    If IsValueFirstStore(Unit, Statement) Then
      'A Variant element or member (VA(I) = X, T(I).V = X, MakeQ().V = X): VB6 works out the value first, then
      'the target's indexes and calls (measured 2026-12-18; owner, 2026-12-18: like VB6). An index outside the
      'bounds is error 9 after the value.
      EmitExpressionPart Unit, State, (Target + 1), Value, Value, Prefix
      EmitExpressionPart Unit, State, First, Target, Value, Prefix
      Exit Function
    End If
  End If
  If ((Inner < First) Or (Target > Value)) Then
    EmitExpression Unit, State, First, Value, Prefix
    Exit Function
  End If
  'The indexes are arguments (NODE_ARGUMENT) whose child is the index's top.
  State.HeldNodes = " " & CStr(Value) & " "
  Index = Unit.Nodes(Target).FirstChild
  Do While (Index <> 0)
    State.HeldNodes = State.HeldNodes & CStr(Unit.Nodes(Index).FirstChild) & " "
    Index = Unit.Nodes(Index).NextSibling
  Loop
  EmitExpressionPart Unit, State, (Inner + 1), (Target - 1), Value, Prefix
  EmitExpressionPart Unit, State, (Target + 1), Value, Value, Prefix
  State.HeldNodes = ""
  EmitExpressionPart Unit, State, First, Inner, Value, Prefix
  'Each index converted, and its argument given the converted value again.
  Index = Unit.Nodes(Target).FirstChild
  Do While (Index <> 0)
    EmitNodeConversion Unit, State, Unit.Nodes(Index).FirstChild, Value, Prefix
    EmitExpressionPart Unit, State, Index, Index, Value, Prefix
    Index = Unit.Nodes(Index).NextSibling
  Loop
  If LeaveTarget Then
    EmitNodeConversion Unit, State, Value, Value, Prefix
    EmitStoreExpression = Target
    Exit Function
  End If
  EmitStoredTarget Unit, State, Target, Value, Prefix
  EmitNodeConversion Unit, State, Value, Value, Prefix
End Function

'Tells whether a store (Statement: an assignment, not a Set) works out its value before its target: a Variant
'that is an array's element or a record's member, with indexes or a call to work out (VA(I) = X, R.VA(I) = X,
'T(I).V = X, MakeQ.V = X; VB6, measured 2026-12-18). Not a field of an object (HA(I).V = X) nor an element of
'the array a Variant holds (VH(I) = X), which VB6 works out after their target, as any other store.
Private Function IsValueFirstStore(Unit As SourceUnit, ByVal Statement As Long) As Boolean
  Dim Target As Long

  Target = Unit.Nodes(Statement).Index
  If (Target = 0) Then Exit Function
  If ((Unit.Nodes(Target).Kind <> NODE_INDEX) And (Unit.Nodes(Target).Kind <> NODE_MEMBER)) Then Exit Function
  If (Unit.Nodes(Target).Holder <> 0) Then Exit Function
  If IsClassMember(Unit, Unit.Nodes(Statement).Member) Then Exit Function
  If IsClassMember(Unit, Unit.Nodes(Target).Member) Then Exit Function
  If ((Unit.Nodes(Statement).Flags > Target) Or (Target >= Unit.Nodes(Statement).Extra)) Then Exit Function
  If (ReferenceType(Unit, Statement) <> TYPE_RECORD) Then Exit Function
  IsValueFirstStore = IsVariantRecord(Unit, ReferenceRecord(Unit, Statement))
End Function

'Finds the element of the array a call gives that a store's value goes into (Target: the NODE_INDEX, its
'indexes and the call worked out; Top: the value's top): error 9 when an index is outside the bounds.
Private Sub EmitStoredTarget(Unit As SourceUnit, State As EmitState, ByVal Target As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Saved As Long

  'Found now, not when the value is stored (EmitIndex): the array is the call's, which the value cannot change.
  Saved = State.StoreTarget
  State.StoreTarget = 0
  EmitExpressionPart Unit, State, Target, Target, Top, Prefix
  State.StoreTarget = Saved
End Sub

'Works out the expression nodes First to Last of an expression whose top node is Top, as EmitExpression.
Private Sub EmitExpressionPart(Unit As SourceUnit, State As EmitState, ByVal First As Long, ByVal Last As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Node As Long
  Dim Operation As String

  For Node = First To Last
    Select Case Unit.Nodes(Node).Kind
      Case NODE_NEGATE, NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY, NODE_DIVIDE, NODE_INT_DIVIDE, NODE_MOD, NODE_POWER, NODE_COMPARE, NODE_NOT, NODE_AND, _
        NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        'A String operand is read as a number now that both operands are worked out (ReadTextOperands).
        EmitTextOperands Unit, State, Node, Top, Prefix
    End Select
    Select Case Unit.Nodes(Node).Kind
      Case NODE_NUMBER
        State.Values(Node) = NumberValue(Unit, Node)
      Case NODE_FLOAT
        If IsCurrencyText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
          'A Currency: its whole number of 1/10000ths.
          Call CurrencyValue(TokenText(Unit, Unit.Nodes(Node).Token), Operation)
        ElseIf IsDateText(TokenText(Unit, Unit.Nodes(Node).Token)) Then
          'A Date: its bits, as LLVM writes a Double.
          Call DateLiteralValue(TokenText(Unit, Unit.Nodes(Node).Token), Operation)
        Else
          'Its bits, as LLVM writes a Double (a Single's too: its value is exact in a Double).
          Call FloatBits(TokenText(Unit, Unit.Nodes(Node).Token), Operation)
        End If
        State.Values(Node) = Operation
      Case NODE_NAME
        If (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_CONST) Then
          If IsFloatType(Unit.Nodes(Unit.Nodes(Node).Link).Flags) Then
            'A Single or Double: its bits, as LLVM writes a Double (FloatBits).
            State.Values(Node) = Unit.Nodes(Unit.Nodes(Node).Link).Value
          ElseIf (Unit.Nodes(Unit.Nodes(Node).Link).Flags <> TYPE_STRING) Then
            State.Values(Node) = WholeToDecimal(Unit.Nodes(Unit.Nodes(Node).Link).Value)
          ElseIf (Unit.Nodes(Unit.Nodes(Node).Link).Length = 1) Then
            'vbNullString, or a constant made from it alone: the null String, 0 (T45 item 8, 0.0.287).
            State.Values(Node) = "0"
          ElseIf (Len(Unit.Nodes(Unit.Nodes(Node).Link).Value) = 1) Then
            'A constant "": the empty text.
            State.Values(Node) = EmitEmptyText(State)
          Else
            'The address of its characters in its constant (WriteStringData).
            WriteStringData Unit, State, Unit.Nodes(Node).Link
            Operation = NewTemp(State)
            AddLine State, "  " & Operation & ".p = getelementptr i8, ptr " & StringConstantName(Unit, Unit.Nodes(Node).Link) & ", i64 8"
            AddLine State, "  " & Operation & " = ptrtoint ptr " & Operation & ".p to i64"
            State.Values(Node) = Operation
          End If
        ElseIf (Unit.Nodes(Unit.Nodes(Node).Link).Kind = NODE_DIM) Then
          EmitWithCheck Unit, State, Node, Prefix
          EmitObjectPlace Unit, State, Node, Prefix
          'An As New object variable, field or member gets its object here, also when it is passed itself.
          If ((ReferenceType(Unit, Node) = TYPE_OBJECT) And (Unit.Nodes(ReferencePlaceDim(Unit, Node)).Bounds = 0)) Then
            'A field of another object (X.Inner): that object is kept while the field's object is made.
            If IsClassMember(Unit, Unit.Nodes(Node).Member) Then
              EmitMadeAtUse Unit, State, ReferencePlaceDim(Unit, Node), ReferenceAddress(Unit, State, Node), 0, State.Places(Node) & ".object", Prefix
            Else
              EmitMadeAtUse Unit, State, ReferencePlaceDim(Unit, Node), ReferenceAddress(Unit, State, Node), 0, "", Prefix
            End If
          End If
          If IsPassedByReference(Unit, Node, Top) Then
            'Its argument passes the address.
          ElseIf (ReferenceType(Unit, Node) = TYPE_RECORD) Then
            'A whole record: its value is its address. A ByRef Variant parameter reads the variable it may
            'have been given itself first (EmitLinkedRead).
            State.Values(Node) = ReferenceAddress(Unit, State, Node)
            If (LinkedTarget(Unit, Node) <> 0) Then EmitLinkedRead Unit, State, "%k" & CStr(LinkedTarget(Unit, Node)), State.Values(Node), Prefix
          ElseIf (ReferenceType(Unit, Node) = TYPE_STRING) Then
            'A String: the address of its characters (an i64), not widened.
            Operation = NewTemp(State)
            AddLine State, "  " & Operation & " = load i64, ptr " & ReferenceAddress(Unit, State, Node)
            State.Values(Node) = EmitStringRead(Unit, State, Node, Operation, Prefix)
          ElseIf (ReferenceType(Unit, Node) = TYPE_OBJECT) Then
            'An object: its address (an i64), read without a reference of its own.
            Operation = NewTemp(State)
            AddLine State, "  " & Operation & " = load i64, ptr " & ReferenceAddress(Unit, State, Node)
            State.Values(Node) = Operation
          Else
            EmitLoad Unit, State, Node
          End If
        Else
          State.Values(Node) = EmitCall(Unit, State, Node, Unit.Nodes(Node).Link, Prefix)
          If (ArrayCallValue(Unit, Node) <> 0) Then EmitArrayTemp Unit, State, Node
        End If
      Case NODE_CALL
        State.Values(Node) = EmitCall(Unit, State, Node, Unit.Nodes(Node).Link, Prefix)
        If (ArrayCallValue(Unit, Node) <> 0) Then EmitArrayTemp Unit, State, Node
      Case NODE_MEMBER
        'A member after an object is a field of it, or goes with the call after it (EmitCall).
        If (Unit.Nodes(Node).Holder <> 0) Then EmitKeepHolder Unit, State, Node
        If (Unit.Nodes(Node).Holder = 0) Then
          EmitCallMember Unit, State, Node, Top, Prefix
        ElseIf IsHeldField(Unit, Node) Then
          EmitHeldField Unit, State, Node, Top, Prefix
        End If
      Case NODE_NEW
        'A new object of the class (its Class_Initialize may fail the statement); its reference is the Set's, or
        'a temporary's.
        Operation = NewTemp(State)
        ReferClass State, Unit.Nodes(Unit.Nodes(Node).Record).Flags
        AddLine State, "  " & Operation & " = notail call i64 @m" & CStr(Unit.Nodes(Unit.Nodes(Node).Record).Flags) & ".new(ptr %ctx)"
        If (Node <> State.OwnedTop) Then EmitObjectTemp State, "%o" & CStr(Node), Operation
        State.Values(Node) = Operation
        EmitRaisedCheck State, Operation, Prefix, ""
      Case NODE_NOTHING
        State.Values(Node) = "0"
      Case NODE_ME
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & " = ptrtoint ptr %me to i64"
        State.Values(Node) = Operation
      Case NODE_IS
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & ".same = icmp eq i64 " & State.Values(Unit.Nodes(Node).FirstChild) & ", " & State.Values(Unit.Nodes(Node).LastChild)
        AddLine State, "  " & Operation & " = select i1 " & Operation & ".same, i64 -1, i64 0"
        State.Values(Node) = Operation
      Case NODE_TYPEOF
        EmitTypeOf Unit, State, Node, Prefix
      Case NODE_ARGUMENT
        'An argument left out for an Optional parameter: its default's name, made after it (FillDefault).
        If (Unit.Nodes(Node).FirstChild > Node) Then EmitExpression Unit, State, Unit.Nodes(Node).FirstChild, Unit.Nodes(Node).FirstChild, Prefix
        If (Unit.Nodes(Node).Link = 0) Then
          EmitMemoryArgument Unit, State, Node, Prefix
        Else
          EmitArgument Unit, State, Node, Prefix
        End If
      Case NODE_ASM
        EmitAsm Unit, State, Node
      Case NODE_VARPTR
        If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Flags = ARGUMENT_TEMPORARY) Then
          EmitTemporaryAddress Unit, State, Node, Prefix
        Else
          Operation = NewTemp(State)
          AddLine State, "  " & Operation & " = ptrtoint " & State.Values(Unit.Nodes(Node).FirstChild) & " to i64"
          State.Values(Node) = Operation
        End If
      Case NODE_ADDRESS_OF
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & " = ptrtoint ptr " & CallbackEntry(Unit, State, Unit.Nodes(Node).Link) & " to i64"
        State.Values(Node) = Operation
      Case NODE_STRPTR
        'The String variable holds the address of its characters (0 for the null String). An argument passed as a
        'value is vbNullString or a constant made from it alone, 0 as in VB6, or "" or a constant that is "", the empty
        'text (the checks allow no other; T45 item 8).
        If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Flags = ARGUMENT_TEMPORARY) Then
          EmitTemporaryAddress Unit, State, Node, Prefix
        ElseIf (Unit.Nodes(Unit.Nodes(Node).FirstChild).Flags <> ARGUMENT_BY_REFERENCE) Then
          State.Values(Node) = EmitEmptyText(State)
          If (Unit.Nodes(Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild).Kind = NODE_NAME) Then
            If (Unit.Nodes(Unit.Nodes(Unit.Nodes(Unit.Nodes(Node).FirstChild).FirstChild).Link).Length = 1) Then State.Values(Node) = "0"
          End If
        Else
          Operation = NewTemp(State)
          AddLine State, "  " & Operation & " = load i64, " & State.Values(Unit.Nodes(Node).FirstChild)
          State.Values(Node) = Operation
        End If
      Case NODE_PEEK, NODE_POKE
        EmitMemoryAccess Unit, State, Node, Prefix
      Case NODE_LOCK
        EmitLibraryLock Unit, State, Node
      Case NODE_INDEX
        EmitIndex Unit, State, Node, Top, Prefix
      Case NODE_ARRAY_BOUND
        EmitArrayBound Unit, State, Node, Prefix
      Case NODE_NEGATE
        If IsFloatType(Unit.Nodes(Node).Numeric) Then
          Operation = NewTemp(State)
          AddLine State, "  " & Operation & " = fneg " & IRType(Unit.Nodes(Node).Numeric) & " " & State.Values(Unit.Nodes(Node).FirstChild)
          State.Values(Node) = Operation
          If (Unit.Nodes(Node).Numeric = TYPE_DATE) Then EmitDateFits State, Operation, Prefix
        Else
          Operation = NegatedNumber(Unit, State, Node)
          If (Len(Operation) > 0) Then
            State.Values(Node) = Operation
          Else
            EmitChecked State, Node, "ssub", "0", ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, OwnCarry(Unit, Node)), (Unit.Nodes(Node).Numeric = TYPE_LONG128), Prefix
            If (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Then EmitCurrencyFits State, State.Values(Node), Prefix
          End If
        End If
      Case NODE_DIVIDE
        EmitFloatDivide Unit, State, Node, Prefix
      Case NODE_POWER
        EmitPower Unit, State, Node, Prefix
      Case NODE_ADD, NODE_SUBTRACT, NODE_MULTIPLY
        Select Case Unit.Nodes(Node).Kind
          Case NODE_ADD
            Operation = "sadd"
          Case NODE_SUBTRACT
            Operation = "ssub"
          Case Else
            Operation = "smul"
        End Select
        If IsFloatType(Unit.Nodes(Node).Numeric) Then
          EmitFloatArithmetic Unit, State, Node, "f" & Mid$(Operation, 2), Prefix
          If (Unit.Nodes(Node).Numeric = TYPE_DATE) Then EmitDateFits State, State.Values(Node), Prefix
        ElseIf ((Unit.Nodes(Node).Numeric = TYPE_CURRENCY) And (Operation = "smul")) Then
          EmitCurrencyMultiply Unit, State, Node, Prefix
        Else
          EmitChecked State, Node, Operation, ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, OwnCarry(Unit, Node)), _
            ValueAs(Unit, State, Unit.Nodes(Node).LastChild, OwnCarry(Unit, Node)), (Unit.Nodes(Node).Numeric = TYPE_LONG128), Prefix
          If (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Then EmitCurrencyFits State, State.Values(Node), Prefix
        End If
      Case NODE_INT_DIVIDE, NODE_MOD
        EmitDivision Unit, State, Node, Prefix
      Case NODE_BOOLEAN
        State.Values(Node) = CStr(Unit.Nodes(Node).Flags)
      Case NODE_STRING
        'The address of its characters in its constant (WriteStringData); "" is the empty text (EmitEmptyText).
        If (Unit.Tokens(Unit.Nodes(Node).Token).Length > 2) Then
          WriteStringData Unit, State, Node
          Operation = NewTemp(State)
          AddLine State, "  " & Operation & ".p = getelementptr i8, ptr " & StringConstantName(Unit, Node) & ", i64 8"
          AddLine State, "  " & Operation & " = ptrtoint ptr " & Operation & ".p to i64"
          State.Values(Node) = Operation
        Else
          State.Values(Node) = EmitEmptyText(State)
        End If
      Case NODE_LEN
        If (Unit.Nodes(Node).Size = -1) Then
          'Len of a String: the number of its characters, read when the program runs (LenB: twice that).
          If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
          Operation = EmitStringCall(Unit, State, "stringlength", "i64 " & State.Values(Unit.Nodes(Node).FirstChild), Prefix)
          ReleaseNodeTemp Unit, State, Unit.Nodes(Node).FirstChild
          If (Unit.Nodes(Node).Flags = 1) Then
            AddLine State, "  " & Operation & ".bytes = shl i64 " & Operation & ", 1"
            Operation = Operation & ".bytes"
          End If
          State.Values(Node) = Operation
        Else
          'Worked out by the checks; its variable's nodes are NODE_UNUSED and write nothing.
          State.Values(Node) = CStr(Unit.Nodes(Node).Size)
        End If
      Case NODE_ERR
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & " = load i32, ptr %ctx"
        AddLine State, "  " & Operation & ".wide = sext i32 " & Operation & " to i64"
        State.Values(Node) = Operation & ".wide"
      Case NODE_LAST_ERROR
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_NUMBER)
        AddLine State, "  " & Operation & " = load i32, ptr " & Operation & ".p"
        AddLine State, "  " & Operation & ".wide = sext i32 " & Operation & " to i64"
        State.Values(Node) = Operation & ".wide"
      Case NODE_LAST_DLL_ERROR
        'Err.LastDllError, or Err.HelpContext (Extra: its place).
        Operation = NewTemp(State)
        If (Unit.Nodes(Node).Extra = CONTEXT_ERR_HELP_CONTEXT) Then
          AddLine State, "  " & Operation & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HELP_CONTEXT)
        Else
          AddLine State, "  " & Operation & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_LAST_DLL_ERROR)
        End If
        AddLine State, "  " & Operation & " = load i32, ptr " & Operation & ".p"
        AddLine State, "  " & Operation & ".wide = sext i32 " & Operation & " to i64"
        State.Values(Node) = Operation & ".wide"
      Case NODE_WAS_ERROR
        'True (-1) once per error: reading it clears the flag.
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & ".p = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
        AddLine State, "  " & Operation & " = load i8, ptr " & Operation & ".p"
        AddLine State, "  store i8 0, ptr " & Operation & ".p"
        AddLine State, "  " & Operation & ".set = icmp ne i8 " & Operation & ", 0"
        AddLine State, "  " & Operation & ".value = select i1 " & Operation & ".set, i64 -1, i64 0"
        State.Values(Node) = Operation & ".value"
      Case NODE_COMPARE
        If (Unit.Nodes(Node).Size = 1) Then
          EmitStringCompare Unit, State, Node, Prefix
        Else
          EmitCompare Unit, State, Node
        End If
      Case NODE_CONCAT
        EmitConcat Unit, State, Node, Prefix
      Case NODE_STRING_FUNCTION
        EmitStringFunction Unit, State, Node, Prefix
      Case NODE_NOT, NODE_AND, NODE_OR, NODE_XOR, NODE_EQV, NODE_IMP
        EmitLogic Unit, State, Node
      Case NODE_VARIANT_OPERATION
        EmitVariantOperation Unit, State, Node, Prefix
    End Select
    'A String where a number is needed is read where it stands (MarkTextRead), before its conversion.
    If (Unit.Nodes(Node).TextRead < 0) Then EmitTextRead Unit, State, Node, Prefix
    If (Len(State.HeldNodes) = 0) Then
      EmitNodeConversion Unit, State, Node, Top, Prefix
    ElseIf (InStr(State.HeldNodes, " " & CStr(Node) & " ") = 0) Then
      EmitNodeConversion Unit, State, Node, Top, Prefix
    End If
  Next Node
End Sub

'Makes a node's value (worked out) the kind its user needs (EmitValueConversion), but a String its operator reads as
'a number, which the operator converts (EmitTextOperands; Top: the expression's top node).
Private Sub EmitNodeConversion(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  If (Unit.Nodes(Node).TextRead > 0) Then Exit Sub
  EmitValueConversion Unit, State, Node, Top, Prefix
End Sub

'Reads a String that stands where a number is needed (Node, worked out; its TextRead minus the type, MarkTextRead)
'as that number where it stands: a Date by Dates.StringToDateOrDays, anything else as a store reads it
'(EmitStringAsNumber), each raising error 13 for text that is no such value and 6 for a number too large (the
'statement fails). A String of its own is freed. Its user's conversion follows (EmitNodeConversion).
Private Sub EmitTextRead(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  If (Unit.Nodes(Node).TextRead = -TYPE_DATE) Then
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
    State.Values(Node) = EmitLibraryCall(Unit, State, "dates", "stringtodateordays", "i64 " & State.Values(Node), Prefix)
    ReleaseNodeTemp Unit, State, Node
  Else
    State.Values(Node) = EmitStringAsNumber(Unit, State, Node, -Unit.Nodes(Node).TextRead, Prefix)
  End If
End Sub

'Reads the String operands of an operator (Node; its operands worked out) that the checks marked (TextRead,
'ReadTextOperands) as numbers: as a Double (Strings.StringToDouble), a Currency (StringToCurrency), a Boolean
'(StringToBoolean) or a Date (Dates.StringToDateOrDays), each raising error 13 for text that is no such value (the statement fails). Then each
'is made the kind the operator needs (EmitValueConversion). VB6 reads them at the operator, after both operands are
'worked out (measured 2026-12-20: in "abc" + F(), F runs before error 13). A String of the operator's own is freed.
Private Sub EmitTextOperands(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Operand As Long
  Dim Turn As Long

  For Turn = 1 To 2
    If (Turn = 1) Then Operand = Unit.Nodes(Node).FirstChild Else Operand = Unit.Nodes(Node).LastChild
    If ((Operand <> 0) And (Operand < Node) And Not ((Turn = 2) And (Operand = Unit.Nodes(Node).FirstChild))) Then
      If (Unit.Nodes(Operand).TextRead = TYPE_DATE) Then
        If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
        State.Values(Operand) = EmitLibraryCall(Unit, State, "dates", "stringtodateordays", "i64 " & State.Values(Operand), Prefix)
        ReleaseNodeTemp Unit, State, Operand
        EmitValueConversion Unit, State, Operand, Top, Prefix
      ElseIf (Unit.Nodes(Operand).TextRead > 0) Then
        State.Values(Operand) = EmitStringAsNumber(Unit, State, Operand, Unit.Nodes(Operand).TextRead, Prefix)
        EmitValueConversion Unit, State, Operand, Top, Prefix
      End If
    End If
  Next Turn
End Sub

'Makes a node's value (worked out) the kind its user needs: a Variant read as its type (error 13 when it does
'not convert), a number of the kind wanted, a Boolean stored into a Byte as 255 (a node passed ByRef itself has
'no value; Top: the expression's top node).
Private Sub EmitValueConversion(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Operation As String

  If (VariantReadType(Unit, Node) > 0) Then
    If (Len(State.Values(Node)) > 0) Then EmitVariantRead Unit, State, Node, Prefix
  End If
  If (IsFloatType(Unit.Nodes(Node).Numeric) Or IsFloatType(Unit.Nodes(Node).Wanted) Or (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Or _
      (Unit.Nodes(Node).Wanted = TYPE_CURRENCY)) Then
    If (Unit.Nodes(Node).Numeric <> Unit.Nodes(Node).Wanted) Then
      If (Len(State.Values(Node)) > 0) Then
        If Not IsPassedByReference(Unit, Node, Top) Then EmitConvert Unit, State, Node, Prefix
      End If
    End If
  ElseIf (Unit.Nodes(Node).Wanted = WANTED_BYTE_OF_BOOLEAN) Then
    'A Boolean stored into a Byte: 255 for any value but 0 (VB6).
    If (Len(State.Values(Node)) > 0) Then
      If Not IsPassedByReference(Unit, Node, Top) Then
        Operation = NewTemp(State)
        AddLine State, "  " & Operation & ".set = icmp ne " & OwnCarry(Unit, Node) & " " & State.Values(Node) & ", 0"
        AddLine State, "  " & Operation & " = select i1 " & Operation & ".set, i64 255, i64 0"
        State.Values(Node) = Operation
      End If
    End If
  ElseIf ((Unit.Nodes(Node).Wanted = TYPE_LONG128) And (Unit.Nodes(Node).Numeric <> TYPE_LONG128)) Then
    'A whole number a Long128 is wanted of: its 64 bits sign-extended (CarryOf).
    If (Len(State.Values(Node)) > 0) Then
      If Not IsPassedByReference(Unit, Node, Top) Then State.Values(Node) = CarriedAs(State, State.Values(Node), "i64", "i128")
    End If
  End If
End Sub

'Writes an operator with a Variant operand (NODE_VARIANT_OPERATION): a call of the library's VariantArithmetic
'(std-lib\Variants.bas) with the operator and the two operands as Variants (negation: the one twice). A Variant
'operand is passed itself; another is stored into a Variant of its own first (%v<operand>, its String freed
'after the call). The result goes to a place of the node's own (%r<node>), as a Function's Variant does
'(EmitCall); the node's value is its address.
Private Sub EmitVariantOperation(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Procedure As Long
  Dim TypeNode As Long
  Dim Record As String
  Dim Name As String
  Dim LeftPlace As String
  Dim RightPlace As String
  Dim Saved As String
  Dim Places As String
  Dim Argument As Long
  Dim Count As Long
  Dim Operation As Long

  If ((Unit.Nodes(Node).Extra = VARIANT_ITEM_STORE) Or (Unit.Nodes(Node).Extra = VARIANT_ITEM_PLACE) Or (Unit.Nodes(Node).Extra = VARIANT_ITEM_LINK) Or _
      (Unit.Nodes(Node).Extra = VARIANT_ITEM_TEXT)) Then
    'A store's target or a step on its way (V(1)(2) = 5): its indexes now, before the value (VB6); the element
    'is found once the value is worked out (EmitVariantItemSet). Its value is the list of indexes.
    State.Values(Node) = EmitVariantItemIndexes(Unit, State, Node, Count, Prefix)
    Exit Sub
  End If
  Procedure = Unit.Nodes(Node).Link
  TypeNode = Unit.Nodes(Unit.Nodes(Procedure).Link).Record
  Record = "%r" & CStr(Node)
  If (InStr(State.SlotsMade, " " & Record & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Record & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Record & " = alloca " & RecordIRType(Unit, TypeNode) & ", align 8" & vbLf & _
      "  call void @llvm.memset.p0.i64(ptr " & Record & ", i8 0, i64 " & CStr(Unit.Nodes(TypeNode).Size) & ", i1 false)"
    AddFrame State, Unit.Nodes(TypeNode).Size
    If (InStr(State.ResultPlaces, " " & Record & ":") = 0) Then State.ResultPlaces = State.ResultPlaces & Record & ":" & CStr(TypeNode) & " "
  End If
  'Its String from before is freed now, the last as the procedure ends (EmitFreeStrings).
  AddLine State, "  notail call void " & RecordRoutine(Unit, State, TypeNode, "free") & "(ptr %ctx, ptr " & Record & ")"
  If (Unit.Nodes(Node).Extra = VARIANT_ITEM) Then
    EmitVariantItem Unit, State, Node, Record, Prefix
    State.Values(Node) = Record
    Exit Sub
  End If
  If (Unit.Nodes(Node).Extra >= 1000) Then
    'A string function given a Variant (VariantFunction): each argument as a Variant, four in all.
    Argument = Unit.Nodes(Node).FirstChild
    Do While (Argument <> 0)
      Places = Places & ", ptr " & VariantOperandPlace(Unit, State, Node, Unit.Nodes(Argument).FirstChild, Unit.Nodes(Argument).Length, Prefix)
      If (Len(LeftPlace) = 0) Then LeftPlace = Places
      Count = (Count + 1)
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    Do While (Count < 4)
      'A missing one: the first again (the routine does not read it).
      Places = Places & LeftPlace
      Count = (Count + 1)
    Loop
    Operation = (Unit.Nodes(Node).Extra - 1000)
  Else
    LeftPlace = VariantOperandPlace(Unit, State, Node, Unit.Nodes(Node).FirstChild, Unit.Nodes(Node).Offset, Prefix)
    If IsOneOperand(Unit.Nodes(Node).Extra) Then
      RightPlace = LeftPlace
    Else
      RightPlace = VariantOperandPlace(Unit, State, Node, Unit.Nodes(Node).LastChild, Unit.Nodes(Node).Index, Prefix)
    End If
    Places = ", ptr " & LeftPlace & ", ptr " & RightPlace
    Operation = Unit.Nodes(Node).Extra
  End If
  Saved = EmitSaveError(State)
  Name = NewTemp(State)
  EmitStackCheck Unit, State, Procedure, Name, Prefix, LIBRARY_STACK
  AddLine State, "  notail call void " & CalledName(Unit, State, Procedure, False) & "(ptr %ctx, ptr " & Record & ", " & IRType(TYPE_LONG) & " " & _
    CStr(Operation) & Places & ")"
  If (Unit.Nodes(Node).Extra >= 1000) Then
    Argument = Unit.Nodes(Node).FirstChild
    Do While (Argument <> 0)
      If (Unit.Nodes(Argument).Length <> 0) Then EmitReleaseTemp State, "%v" & CStr(Unit.Nodes(Argument).FirstChild) & ".t"
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
  Else
    If (Unit.Nodes(Node).Offset <> 0) Then EmitReleaseTemp State, "%v" & CStr(Unit.Nodes(Node).FirstChild) & ".t"
    If (Unit.Nodes(Node).Index <> 0) Then EmitReleaseTemp State, "%v" & CStr(Unit.Nodes(Node).LastChild) & ".t"
  End If
  EmitRaisedCheck State, Name, Prefix, ""
  EmitRestoreError State, Saved
  State.Values(Node) = Record
End Sub

'Writes the read of an element of the array a Variant holds (Node: a NODE_VARIANT_OPERATION whose Extra is
'VARIANT_ITEM, its indexes worked out; Record: the Variant it gives, emptied): the indexes go into a list of
'LongLongs of its own (%ix<node>, the first index first; one beyond 64 bits is error 9, Prefix.bounds, as for a
'typed array), passed with the Variant (its variable's place, or the value of the node that gives it, Holder)
'to the library's VariantItem (std-lib\Variants.bas), which finds the element and copies it into Record.
Private Sub EmitVariantItem(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Record As String, ByVal Prefix As String)
  Dim Source As Long
  Dim Place As String
  Dim List As String
  Dim Count As Long
  Dim Name As String
  Dim Saved As String

  Source = Unit.Nodes(Node).Holder
  If (Unit.Nodes(Node).Bounds <> 0) Then
    'An object's Variant field (X.V(1), Make().V(1)).
    Place = EmitFieldVariantPlace(Unit, State, Node, Prefix)
  ElseIf (Unit.Nodes(Source).Kind = NODE_DIM) Then
    'The Variant variable, or a record's Variant member at Offset in it (R.V(1)).
    Place = VariablePlace(Unit, State, Source, Unit.Nodes(Node).Offset)
  Else
    Place = State.Values(Source)
  End If
  List = EmitVariantItemIndexes(Unit, State, Node, Count, Prefix)
  Name = NewTemp(State)
  Saved = EmitSaveError(State)
  EmitStackCheck Unit, State, Unit.Nodes(Node).Link, Name, Prefix, LIBRARY_STACK
  AddLine State, "  notail call void " & CalledName(Unit, State, Unit.Nodes(Node).Link, False) & "(ptr %ctx, ptr " & Record & ", ptr " & Place & ", i64 " & _
    List & ", " & IRType(TYPE_LONG) & " " & CStr(Count) & ")"
  EmitRaisedCheck State, Name, Prefix, ""
  EmitRestoreError State, Saved
End Sub

'Writes the place of the Variant field of an object whose array an element is in (Node: a NODE_VARIANT_OPERATION
'whose Holder is the variable that holds the object, at Offset in it, or the node that gives it, and whose Bounds
'is the field; X.V(1), Make().V(1)), when it is needed: after the indexes, and for a store after the value
'(VB6's order, measured 2026-12-15; EmitHeldObject). Nothing is error 91 (an As New variable gets its object
'first). The object gets a reference of its own until the statement ends (EmitObjectTemp), so it stays while
'the library works on its field. Returns the address.
Private Function EmitFieldVariantPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String) As String
  Dim Name As String

  Name = NewTemp(State)
  EmitHeldObject Unit, State, Unit.Nodes(Node).Holder, Unit.Nodes(Node).Offset, False, Name & ".object", Prefix
  EmitObjectTemp State, "%o" & CStr(Node), Name & ".object"
  AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & Name & ".object.p, i64 " & CStr(Unit.Nodes(Unit.Nodes(Node).Bounds).Offset)
  EmitFieldVariantPlace = Name & ".p"
End Function

'Writes a store into an element of the array a Variant holds (Statement: an assignment or a Set whose target,
'Index, is a NODE_VARIANT_OPERATION with Extra VARIANT_ITEM_STORE; IsSet for a Set) as the statement whose block
'is Prefix, in VB6's order (measured 2026-12-14): the indexes (their lists, EmitVariantOperation), then the value,
'then the element. The value goes as a Variant: a Variant itself, any other in a Variant of the statement's own
'(%v<statement>, VariantArgumentPlace; a Set's object with a reference of its own). The Variant that holds the
'array is found after the value, which may have changed it: its variable, an element of a typed array found
'again (RefindTarget), or the value of the node that gives it; each element on the way (V(1) in V(1)(2) = 5)
'gives its own Variant (VariantItemPlace). The library's VariantItemStore then checks the bounds and stores the
'value converted to the element's type (std-lib\Variants.bas). The statement's own Variant is emptied after it.
Private Sub EmitVariantItemSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal IsSet As Boolean, ByVal Prefix As String)
  Dim Target As Long
  Dim Value As Long
  Dim Count As Long
  Dim Argument As Long
  Dim Base As String
  Dim Item As String
  Dim Own As String
  Dim NewValue As String
  Dim Name As String
  Dim Saved As String
  Dim SetFlag As Long
  Dim Owned As Boolean

  Target = Unit.Nodes(Statement).Index
  Value = Unit.Nodes(Statement).Extra
  EmitWithCheck Unit, State, Statement, Prefix
  If IsSet Then
    Owned = IsOwnedObject(Unit, Value)
    If Owned Then State.OwnedTop = Value
  End If
  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Value, Prefix
  State.OwnedTop = 0
  If (Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT) Then
    Own = VariantArgumentPlace(Unit, State, Statement)
    Item = Own
    If IsSet Then
      'The object, with a reference of its own that the Variant gives back after the store.
      NewValue = State.Values(Value)
      If Not Owned Then AddLine State, "  call void @ube.obj.addref(i64 " & NewValue & ")"
      Name = NewTemp(State)
      AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Own & ", i64 8"
      AddLine State, "  store i16 " & CStr(VARIANT_OBJECT) & ", ptr " & Own
      AddLine State, "  store i64 " & NewValue & ", ptr " & Name & ".numberp"
    Else
      EmitVariantStoreKind Unit, State, Statement, Unit.Nodes(Statement).Length, Value, Own, True, Prefix
    End If
  Else
    'A Variant: passed itself (the library copies it).
    Item = State.Values(Value)
  End If
  Base = EmitVariantItemHolder(Unit, State, Target, Saved, Prefix)
  Count = 0
  Argument = Unit.Nodes(Target).FirstChild
  Do While (Argument <> 0)
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  Name = NewTemp(State)
  EmitStackCheck Unit, State, Unit.Nodes(Target).Link, Name, Prefix, LIBRARY_STACK
  If IsSet Then SetFlag = 1
  AddLine State, "  notail call void " & CalledName(Unit, State, Unit.Nodes(Target).Link, False) & "(ptr %ctx, ptr " & Base & ", i64 " & _
    State.Values(Target) & ", " & IRType(TYPE_LONG) & " " & CStr(Count) & ", ptr " & Item & ", " & IRType(TYPE_LONG) & " " & CStr(SetFlag) & ")"
  If (Len(Own) > 0) Then
    'The statement's own Variant is emptied: its object or array let go of, its String freed.
    EmitReleaseVariantObject State, Own
    EmitReleaseTemp State, Own & ".t"
  End If
  EmitRaisedCheck State, Name, Prefix, ""
  EmitRestoreError State, Saved
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the finding of the Variant whose array holds the element a store or the Mid statement changes (Target:
'a NODE_VARIANT_OPERATION, its indexes worked out), when the value is ready: its variable, a record's Variant
'member, the Variant field of an object (EmitFieldVariantPlace), an element of a typed array found again
'(RefindTarget) or the value of the node that gives it; then each element of a Variant on the way (V(1) in
'V(1)(2) = 5) gives its own Variant (VariantItemPlace), innermost first. Saved gets the program's Err, saved
'before the library is called (EmitSaveError; the caller restores it). Returns the Variant's address.
Private Function EmitVariantItemHolder(Unit As SourceUnit, State As EmitState, ByVal Target As Long, Saved As String, ByVal Prefix As String) As String
  Dim Source As Long
  Dim Chain As String
  Dim ChainStep As Long
  Dim Start As Long
  Dim Finish As Long
  Dim Count As Long
  Dim Argument As Long
  Dim Base As String
  Dim Name As String

  'The Variant whose array holds the element, after the elements of Variants on the way (innermost first).
  ChainStep = Target
  Source = Unit.Nodes(Target).Holder
  Do While (Unit.Nodes(Source).Kind = NODE_VARIANT_OPERATION)
    If (Unit.Nodes(Source).Extra <> VARIANT_ITEM_PLACE) Then Exit Do
    Chain = CStr(Source) & " " & Chain
    ChainStep = Source
    Source = Unit.Nodes(Source).Holder
  Loop
  If (Unit.Nodes(ChainStep).Bounds <> 0) Then
    'The Variant field of the object a variable holds or a node gives (X.V(1) = 5, Make().V(1) = 5), read now:
    'the value may have let go of the object.
    Base = EmitFieldVariantPlace(Unit, State, ChainStep, Prefix)
  ElseIf (Unit.Nodes(Source).Kind = NODE_DIM) Then
    'The variable, or a record's Variant member at the Offset of the step after it (R.V(1) = 5).
    Base = VariablePlace(Unit, State, Source, Unit.Nodes(ChainStep).Offset)
  Else
    If ((Unit.Nodes(Source).Kind = NODE_INDEX) Or (Unit.Nodes(Source).Kind = NODE_MEMBER)) Then Base = RefindTarget(Unit, State, Source, Prefix)
    If (Len(Base) = 0) Then Base = State.Values(Source)
  End If
  Saved = EmitSaveError(State)
  Start = 1
  Do While (Start <= Len(Chain))
    Finish = InStr(Start, Chain, " ")
    ChainStep = CLng(Mid$(Chain, Start, (Finish - Start)))
    Count = 0
    Argument = Unit.Nodes(ChainStep).FirstChild
    Do While (Argument <> 0)
      Count = (Count + 1)
      Argument = Unit.Nodes(Argument).NextSibling
    Loop
    Name = NewTemp(State)
    EmitStackCheck Unit, State, Unit.Nodes(ChainStep).Link, Name, Prefix, LIBRARY_STACK
    AddLine State, "  " & Name & ".element = notail call i64 " & CalledName(Unit, State, Unit.Nodes(ChainStep).Link, False) & "(ptr %ctx, ptr " & Base & ", i64 " & _
      State.Values(ChainStep) & ", " & IRType(TYPE_LONG) & " " & CStr(Count) & ")"
    EmitRaisedCheck State, Name, Prefix, ""
    AddLine State, "  " & Name & ".holder = inttoptr i64 " & Name & ".element to ptr"
    Base = Name & ".holder"
    Start = (Finish + 1)
  Loop
  EmitVariantItemHolder = Base
End Function

'Writes the indexes of an element of the array a Variant holds (Node: a NODE_VARIANT_OPERATION whose Extra is
'VARIANT_ITEM, VARIANT_ITEM_STORE or VARIANT_ITEM_PLACE, its indexes worked out) into a list of LongLongs of its
'own (%ix<node>, the first index first; one beyond 64 bits is error 9, Prefix.bounds, as for a typed array).
'Returns the list's address as an i64; Count becomes the number of indexes.
Private Function EmitVariantItemIndexes(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByRef Count As Long, ByVal Prefix As String) As String
  Dim List As String
  Dim Argument As Long
  Dim Name As String
  Dim Part As String

  Count = 0
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  List = "%ix" & CStr(Node)
  If (InStr(State.SlotsMade, " " & List & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & List & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & List & " = alloca [" & CStr(Count) & " x i64], align 8"
    AddFrame State, (((Count * 8) + 15) \ 16) * 16
  End If
  Name = NewTemp(State)
  Count = 0
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Part = Name & ".i" & CStr(Count)
    AddLine State, "  br i1 " & EmitFitsTest(State, Part, State.Values(Argument), CarryOf(Unit, Argument), TYPE_LONGLONG) & ", label %" & Mid$(Part, 2) & ".ok, label %" & Prefix & ".bounds"
    AddLine State, Mid$(Part, 2) & ".ok:"
    EmitCutTo State, Part & ".value", State.Values(Argument), CarryOf(Unit, Argument), 64
    AddLine State, "  " & Part & ".p = getelementptr i64, ptr " & List & ", i64 " & CStr(Count)
    AddLine State, "  store i64 " & Part & ".value, ptr " & Part & ".p"
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  AddLine State, "  " & Name & ".list = ptrtoint ptr " & List & " to i64"
  EmitVariantItemIndexes = Name & ".list"
End Function

'Returns the address of the Variant an operand of a Variant operation (Node) is passed as: a Variant's own
'(Kind 0), else one of its own that its value is stored into with the VarType Kind (VariantArgumentPlace).
Private Function VariantOperandPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Operand As Long, ByVal Kind As Long, ByVal Prefix As String) As String
  Dim Place As String

  If (Kind = 0) Then
    VariantOperandPlace = State.Values(Operand)
    Exit Function
  End If
  Place = VariantArgumentPlace(Unit, State, Operand)
  EmitVariantStoreKind Unit, State, Node, Kind, Operand, Place, True, Prefix
  VariantOperandPlace = Place
End Function

'Writes the read of a Variant's value (Node: its name, element, members or Function call, whose value is the
'Variant's address) as what the checks said (VariantReadType), through the library routine that converts it
'(std-lib\Variants.bas, VariantReadRoutine). Its value becomes the routine's: a String in a temporary slot
'(%c<node>, freed where it is used), any other widened as a loaded value is.
Private Sub EmitVariantRead(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Procedure As Long
  Dim Name As String
  Dim Saved As String

  Procedure = FindLibraryProcedure(Unit, "variants", VariantReadRoutine(VariantReadType(Unit, Node)))
  If IsNewString(Unit, Node) Then
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
    AddTempSlot State, "%c" & CStr(Node)
  End If
  Saved = EmitSaveError(State)
  Name = EmitLibraryCall(Unit, State, "variants", VariantReadRoutine(VariantReadType(Unit, Node)), "ptr " & State.Values(Node), Prefix)
  EmitRestoreError State, Saved
  If IsNewString(Unit, Node) Then
    AddLine State, "  store i64 " & Name & ", ptr %c" & CStr(Node)
    State.Values(Node) = Name
  ElseIf ((VariantReadType(Unit, Node) = READ_VARIANT_OBJECT) Or (VariantReadType(Unit, Node) = READ_VARIANT_TYPEOF)) Then
    'An object: an i64, as an object variable's.
    State.Values(Node) = Name
  Else
    State.Values(Node) = Widened(State, Name, Unit.Nodes(Unit.Nodes(Procedure).Link).Flags)
  End If
End Sub

'Tells whether the variable of a name node is passed ByRef itself, so it is not read: its argument is then
'the next node (up to Top, the top of the expression) and passes its address.
Private Function IsPassedByReference(Unit As SourceUnit, ByVal Node As Long, ByVal Top As Long) As Boolean
  If (Node < Top) Then
    If (Unit.Nodes(Node + 1).Kind = NODE_ARGUMENT) Then
      If (Unit.Nodes(Node + 1).FirstChild = Node) Then
        Select Case Unit.Nodes(Node + 1).Flags
          Case ARGUMENT_BY_REFERENCE, ARGUMENT_ARRAY, ARGUMENT_LINKED
            IsPassedByReference = True
        End Select
      End If
    End If
  End If
End Function

'Writes a comparison; its value is True (-1) or False (0), as in VB6.
Private Sub EmitCompare(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Name As String
  Dim Common As String

  Name = NewTemp(State)
  If IsFloatType(Unit.Nodes(Unit.Nodes(Node).FirstChild).Wanted) Then
    'Singles or Doubles (SetNumeric): never NaN, so ordered predicates.
    AddLine State, "  " & Name & " = fcmp " & FloatPredicateOf(Unit.Nodes(Node).Flags) & " " & IRType(Unit.Nodes(Unit.Nodes(Node).FirstChild).Wanted) & " " & _
      State.Values(Unit.Nodes(Node).FirstChild) & ", " & State.Values(Unit.Nodes(Node).LastChild)
    AddLine State, "  " & Name & ".wide = sext i1 " & Name & " to " & OwnCarry(Unit, Node)
    State.Values(Node) = Name & ".wide"
    Exit Sub
  End If
  'Whole numbers in the wider of the two carries.
  Common = CarryOf(Unit, Unit.Nodes(Node).FirstChild)
  If (CarryBits(CarryOf(Unit, Unit.Nodes(Node).LastChild)) > CarryBits(Common)) Then Common = CarryOf(Unit, Unit.Nodes(Node).LastChild)
  AddLine State, "  " & Name & " = icmp " & PredicateOf(Unit.Nodes(Node).Flags) & " " & Common & " " & ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, Common) & ", " & _
    ValueAs(Unit, State, Unit.Nodes(Node).LastChild, Common)
  AddLine State, "  " & Name & ".wide = sext i1 " & Name & " to " & OwnCarry(Unit, Node)
  State.Values(Node) = Name & ".wide"
End Sub

'Returns the LLVM fcmp predicate of a COMPARE_ value (ordered: false when either is not a number).
Private Function FloatPredicateOf(ByVal Comparison As Long) As String
  Select Case Comparison
    Case COMPARE_EQUAL
      FloatPredicateOf = "oeq"
    Case COMPARE_NOT_EQUAL
      FloatPredicateOf = "one"
    Case COMPARE_LESS
      FloatPredicateOf = "olt"
    Case COMPARE_GREATER
      FloatPredicateOf = "ogt"
    Case COMPARE_LESS_OR_EQUAL
      FloatPredicateOf = "ole"
    Case Else
      FloatPredicateOf = "oge"
  End Select
End Function

'Returns the LLVM icmp predicate of a COMPARE_ value (signed whole numbers).
Private Function PredicateOf(ByVal Comparison As Long) As String
  Select Case Comparison
    Case COMPARE_EQUAL
      PredicateOf = "eq"
    Case COMPARE_NOT_EQUAL
      PredicateOf = "ne"
    Case COMPARE_LESS
      PredicateOf = "slt"
    Case COMPARE_GREATER
      PredicateOf = "sgt"
    Case COMPARE_LESS_OR_EQUAL
      PredicateOf = "sle"
    Case Else
      PredicateOf = "sge"
  End Select
End Function

'Writes Not, And, Or, Xor, Eqv or Imp: bitwise on the whole value, as in VB6 (True is -1, so they work on
'Booleans too). Both sides are always worked out.
Private Sub EmitLogic(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Name As String
  Dim LeftValue As String
  Dim RightValue As String
  Dim Carry As String

  Carry = OwnCarry(Unit, Node)
  LeftValue = ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, Carry)
  If (Unit.Nodes(Node).Kind <> NODE_NOT) Then RightValue = ValueAs(Unit, State, Unit.Nodes(Node).LastChild, Carry)
  Name = NewTemp(State)
  Select Case Unit.Nodes(Node).Kind
    Case NODE_NOT
      AddLine State, "  " & Name & " = xor " & Carry & " " & LeftValue & ", -1"
    Case NODE_AND
      AddLine State, "  " & Name & " = and " & Carry & " " & LeftValue & ", " & RightValue
    Case NODE_OR
      AddLine State, "  " & Name & " = or " & Carry & " " & LeftValue & ", " & RightValue
    Case NODE_XOR
      AddLine State, "  " & Name & " = xor " & Carry & " " & LeftValue & ", " & RightValue
    Case NODE_EQV
      AddLine State, "  " & Name & ".different = xor " & Carry & " " & LeftValue & ", " & RightValue
      AddLine State, "  " & Name & " = xor " & Carry & " " & Name & ".different, -1"
    Case NODE_IMP
      AddLine State, "  " & Name & ".not = xor " & Carry & " " & LeftValue & ", -1"
      AddLine State, "  " & Name & " = or " & Carry & " " & Name & ".not, " & RightValue
  End Select
  State.Values(Node) = Name
End Sub

'Returns the value of a minus sign before a whole number written in the source, as one constant: so
'-9223372036854775808 is the smallest LongLong though its number alone does not fit 64 bits (it is a Long128),
'and -170141183460469231731687303715884105728 the smallest Long128. Returns "" when
'the negated node is no such number or its negation does not fit 64 bits (-&H8000000000000000, error 6 when
'the program runs).
Private Function NegatedNumber(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  Dim Value As String
  Dim Limit As Long

  If (Unit.Nodes(Unit.Nodes(Node).FirstChild).Kind <> NODE_NUMBER) Then Exit Function
  If (Unit.Nodes(Node).Numeric = TYPE_CURRENCY) Then Exit Function
  Value = State.Values(Unit.Nodes(Node).FirstChild)
  'A Long128 number (one beyond the largest LongLong) up to a Long128's limits, any other a LongLong's.
  If (Unit.Nodes(Node).Numeric = TYPE_LONG128) Then Limit = TYPE_LONG128 Else Limit = TYPE_LONGLONG
  If (Value = "0") Then
    NegatedNumber = "0"
  ElseIf (Left$(Value, 1) = "-") Then
    If DecimalAtMost(Mid$(Value, 2), TypeLargest(Limit)) Then NegatedNumber = Mid$(Value, 2)
  ElseIf DecimalAtMost(Value, TypeSmallestMagnitude(Limit)) Then
    NegatedNumber = "-" & Value
  End If
End Function

'Writes one whole-number operation (sadd, ssub or smul) with an overflow check and sets the node's IR value to
'its result. Whole numbers fit 64 bits on the way too (owner, 2026-12-14: "accept 64bit as the limit"), so the
'operation is done in 64 bits and a result beyond them is error 6 (the statement's overflow exit). The values
'are i64, and so is the result (CarryOf). With a Long128 (Wide; owner, 2026-12-14: "we introduce a new 128bit
'integer") they are i128 and the operation is done in 128 bits, error 6 beyond them.
Private Sub EmitChecked(State As EmitState, ByVal Node As Long, ByVal Operation As String, ByVal LeftValue As String, ByVal RightValue As String, ByVal Wide As Boolean, ByVal Prefix As String)
  Dim Name As String

  Name = NewTemp(State)
  If Wide Then
    AddLine State, "  " & Name & ".pair = call {i128, i1} @llvm." & Operation & ".with.overflow.i128(i128 " & LeftValue & ", i128 " & RightValue & ")"
    AddLine State, "  " & Name & " = extractvalue {i128, i1} " & Name & ".pair, 0"
    AddLine State, "  " & Name & ".overflow = extractvalue {i128, i1} " & Name & ".pair, 1"
    AddLine State, "  br i1 " & Name & ".overflow, label %" & Prefix & ".overflow, label %" & Mid$(Name, 2) & ".fine"
    AddLine State, Mid$(Name, 2) & ".fine:"
    State.Values(Node) = Name
    Exit Sub
  End If
  AddLine State, "  " & Name & ".pair = call {i64, i1} @llvm." & Operation & ".with.overflow.i64(i64 " & LeftValue & ", i64 " & RightValue & ")"
  AddLine State, "  " & Name & " = extractvalue {i64, i1} " & Name & ".pair, 0"
  AddLine State, "  " & Name & ".overflow = extractvalue {i64, i1} " & Name & ".pair, 1"
  AddLine State, "  br i1 " & Name & ".overflow, label %" & Prefix & ".overflow, label %" & Mid$(Name, 2) & ".fine"
  AddLine State, Mid$(Name, 2) & ".fine:"
  State.Values(Node) = Name
End Sub

'Writes an argument: its value, worked out just before, is made the type of its parameter. A value that does
'not fit is error 6 (VB6, measured): the call is not made and the arguments after it are not worked out. For
'a Boolean parameter any value but 0 is True. Sets the node's value to "<type> <value>", ready for the call.
'For a ByRef parameter the address is passed: the variable's own (ARGUMENT_BY_REFERENCE), or else that of a
'copy made for this argument (%c<node>, allocated once at the start of the procedure).
'An argument of a DLL's procedure that has a parameter of its own (As Any, or written ByVal; modCheck:
'CheckDeclareArgument) is written for that one; a value passed ByVal where the DLL's procedure takes an address
'(ByVal 0&, ByVal VarPtr(X), ByVal S for ByRef As Any) goes as that address.
Private Sub EmitArgument(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Own As String
  Dim Parameter As Long

  EmitArgumentValue Unit, State, Node, Prefix
  'A ByVal String's place (IsDeclareStringByPlace): EmitCall gives its copy's address.
  If IsDeclareStringByPlace(Unit, Node) Then Exit Sub
  Parameter = Unit.Nodes(Node).Link
  If ((Parameter = 0) Or (Unit.Nodes(Node).Holder <> Parameter)) Then Exit Sub
  If (Unit.Nodes(Parameter).Link <> PARAMETER_BYVAL) Then Exit Sub
  If (Unit.Nodes(Unit.Nodes(Parameter).Holder).Link <> PARAMETER_BYREF) Then Exit Sub
  Own = NewTemp(State)
  AddLine State, "  " & Own & " = inttoptr " & State.Values(Node) & " to ptr"
  State.Values(Node) = "ptr " & Own
End Sub

'Writes an argument's value for its parameter (EmitArgument).
Private Sub EmitArgumentValue(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Value As String
  Dim TypeCode As Long
  Dim Copy As String
  Dim Carry As String

  If (Unit.Nodes(Node).Flags = ARGUMENT_LINKED) Then
    EmitLinkedArgument Unit, State, Node, Prefix
    Exit Sub
  End If
  If ((Unit.Nodes(Node).Size = CONVERT_TO_VARIANT) Or (Unit.Nodes(Node).Size = CONVERT_VARIANT_COPY)) Then
    'A Variant of the call's own: a copy of a Variant, or the value stored into it (freed after the call,
    'EmitStringArgumentsDone); for a ParamArray, its element of the array the call makes.
    If IsParamArrayArgument(Unit, Node) Then Copy = ParamArrayElementPlace(Unit, State, Node) Else Copy = VariantArgumentPlace(Unit, State, Node)
    If (Unit.Nodes(Node).Size = CONVERT_VARIANT_COPY) Then
      EmitRecordCopy Unit, State, Unit.Nodes(Unit.Nodes(Node).Link).Record, Copy, State.Values(Unit.Nodes(Node).FirstChild), Prefix
    Else
      EmitVariantStore Unit, State, Node, Unit.Nodes(Node).FirstChild, Copy, True, Prefix
    End If
    State.Values(Node) = "ptr " & Copy
    Exit Sub
  End If
  If (Unit.Nodes(Node).Flags = ARGUMENT_BY_REFERENCE) Then
    State.Values(Node) = "ptr " & ReferenceAddress(Unit, State, Unit.Nodes(Node).FirstChild)
    'A variable As Object passed itself for a class: its object must be of that class (VB6, measured 2026-12-12).
    If (Unit.Nodes(Unit.Nodes(Node).Link).Flags = TYPE_OBJECT) Then
      If NeedsClassCheck(Unit, Unit.Nodes(Node).FirstChild, Unit.Nodes(Unit.Nodes(Node).Link).Record) Then
        Name = NewTemp(State)
        AddLine State, "  " & Name & " = load i64, " & State.Values(Node)
        EmitClassCheck Unit, State, Name, Unit.Nodes(Unit.Nodes(Node).Link).Record, False, Prefix
      End If
    End If
    'A ByRef Variant parameter passed on to the library (which reads it) reads its variable first; one passed
    'on to the program's own procedure goes with its link (ArgumentLink), and that procedure reads it.
    If (LinkedTarget(Unit, Unit.Nodes(Node).FirstChild) <> 0) Then
      If Not IsLinkedParameter(Unit, Unit.Nodes(Node).Link) Then EmitLinkedRead Unit, State, "%k" & CStr(LinkedTarget(Unit, Unit.Nodes(Node).FirstChild)), Mid$(State.Values(Node), 5), Prefix
    End If
    'An element of this procedure's ParamArray passed on to the program's own procedure goes with its link
    '(ArgumentLink): a store there reaches the variable the element's caller passed (VB6, measured 2026-12-15).
    If ((ParamArrayTarget(Unit, Unit.Nodes(Node).FirstChild) <> 0) And IsLinkedParameter(Unit, Unit.Nodes(Node).Link)) Then
      Name = EmitParamArrayLink(Unit, State, ParamArrayTarget(Unit, Unit.Nodes(Node).FirstChild), Mid$(State.Values(Node), 5))
      AddLine State, "  %pl" & CStr(Node) & " = getelementptr i8, ptr " & Name & ", i64 0"
    End If
    If LocksArray(Unit, Node) Then
      Name = NewTemp(State)
      AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, LockedArray(Unit, Unit.Nodes(Node).FirstChild))
      EmitLock State, "%lk" & CStr(Node), Name & ".block", True, IsPrivateArray(Unit, Unit.Nodes(Node).FirstChild)
    End If
    Exit Sub
  End If
  If (Unit.Nodes(Node).Flags = ARGUMENT_ARRAY) Then
    State.Values(Node) = "ptr " & EmitArrayPlace(Unit, State, Node)
    'An array in a record that an element of a dynamic array gives (P(1).Items): that array is locked during the
    'call, so the place stays (a ReDim or Erase of it is error 10; 0.0.288).
    If LocksArray(Unit, Node) Then
      Name = NewTemp(State)
      AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, LockedArray(Unit, Unit.Nodes(Node).FirstChild))
      EmitLock State, "%lk" & CStr(Node), Name & ".block", True, IsPrivateArray(Unit, Unit.Nodes(Node).FirstChild)
    End If
    Exit Sub
  End If
  If (Unit.Nodes(Unit.Nodes(Node).Link).Flags = TYPE_RECORD) Then
    'A record that is no variable of its own (a Function's, or members after one): its address.
    State.Values(Node) = "ptr " & State.Values(Unit.Nodes(Node).FirstChild)
    Exit Sub
  End If
  If (Unit.Nodes(Unit.Nodes(Node).Link).Flags = TYPE_STRING) Then
    'A String of its own in a temporary slot (ArgumentSlot): a new String as it is, else a copy. A ByVal
    'parameter gets the String, a ByRef one the slot's address (EmitStringArgumentsDone).
    Copy = ArgumentSlot(Unit, Node)
    If IsDeclareString(Unit, Node) Then
      'A DLL never gets a String of the program's (0.0.288): a variable, an element or a member goes by its place
      '(IsDeclareStringByPlace, EmitCall), anything else as a new String, a copy made for the call when the value is
      'one that is there already ((S), an object's field, a Variant's text); it is freed after the call
      '(EmitStringArgumentsDone).
      If ((Unit.Nodes(Node).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Node).Size = CONVERT_BOOLEAN_TO_STRING)) Then
        Value = EmitNumberAsString(Unit, State, Unit.Nodes(Node).FirstChild, (Unit.Nodes(Node).Size = CONVERT_BOOLEAN_TO_STRING), Copy, Prefix)
      ElseIf IsNewString(Unit, Unit.Nodes(Node).FirstChild) Then
        Value = State.Values(Unit.Nodes(Node).FirstChild)
      Else
        If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
        AddTempSlot State, Copy
        Value = EmitStringCall(Unit, State, "stringcopy", "i64 " & State.Values(Unit.Nodes(Node).FirstChild), Prefix)
        AddLine State, "  store i64 " & Value & ", ptr " & Copy
      End If
      'The shared empty text goes as an empty text of the call's own (T45 item 8, 0.0.287).
      Value = EmitOwnEmptyText(State, Value)
      State.Values(Node) = "i64 " & Value
      Exit Sub
    End If
    If ((Unit.Nodes(Node).Size = CONVERT_TO_STRING) Or (Unit.Nodes(Node).Size = CONVERT_BOOLEAN_TO_STRING)) Then
      'A number or a Boolean for a ByVal String becomes a new String (owner 2026-12-09).
      Value = EmitNumberAsString(Unit, State, Unit.Nodes(Node).FirstChild, (Unit.Nodes(Node).Size = CONVERT_BOOLEAN_TO_STRING), Copy, Prefix)
    ElseIf IsNewString(Unit, Unit.Nodes(Node).FirstChild) Then
      Value = State.Values(Unit.Nodes(Node).FirstChild)
    Else
      If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
      AddTempSlot State, Copy
      Value = EmitStringCall(Unit, State, "stringcopy", "i64 " & State.Values(Unit.Nodes(Node).FirstChild), Prefix)
      AddLine State, "  store i64 " & Value & ", ptr " & Copy
    End If
    If (Unit.Nodes(Unit.Nodes(Node).Link).Link = PARAMETER_BYREF) Then
      State.Values(Node) = "ptr " & Copy
    Else
      State.Values(Node) = "i64 " & Value
    End If
    Exit Sub
  End If
  Value = State.Values(Unit.Nodes(Node).FirstChild)
  TypeCode = Unit.Nodes(Unit.Nodes(Node).Link).Flags
  If (TypeCode = TYPE_OBJECT) Then
    'An object: a ByVal parameter takes a reference of its own (EmitProcedure); a ByRef one gets the address of
    'a copy with a reference of its own (a temporary, %o<node>), which the callee may change. A Variant's
    'object must be of the parameter's class.
    If NeedsClassCheck(Unit, Unit.Nodes(Node).FirstChild, Unit.Nodes(Unit.Nodes(Node).Link).Record) Then EmitClassCheck Unit, State, Value, Unit.Nodes(Unit.Nodes(Node).Link).Record, False, Prefix
    If (Unit.Nodes(Unit.Nodes(Node).Link).Link = PARAMETER_BYREF) Then
      AddLine State, "  call void @ube.obj.addref(i64 " & Value & ")"
      EmitObjectTemp State, "%o" & CStr(Node), Value
      State.Values(Node) = "ptr %o" & CStr(Node)
    Else
      State.Values(Node) = "i64 " & Value
    End If
    Exit Sub
  End If
  'A String for a ByVal number parameter is read as a number (owner 2026-12-09).
  'The value's carry (CarryOf): a String read as a number is carried as the parameter's type is.
  If (Unit.Nodes(Node).Size = CONVERT_TO_NUMBER) Then
    Value = EmitStringAsNumber(Unit, State, Unit.Nodes(Node).FirstChild, TypeCode, Prefix)
    Carry = CarryOfType(TypeCode)
  Else
    Carry = CarryOf(Unit, Unit.Nodes(Node).FirstChild)
  End If
  Name = NewTemp(State)
  If IsFloatType(TypeCode) Then
    'A Single or Double: the value is one already (its Wanted, EmitConvert).
    Name = Value
  ElseIf (TypeCode = TYPE_BOOLEAN) Then
    AddLine State, "  " & Name & ".true = icmp ne " & Carry & " " & Value & ", 0"
    AddLine State, "  " & Name & " = select i1 " & Name & ".true, i16 -1, i16 0"
  Else
    AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, Carry, TypeCode) & ", label %" & Mid$(Name, 2) & ".pass, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".pass:"
    EmitNarrow State, Name, Value, Carry, TypeCode
  End If
  If (Unit.Nodes(Unit.Nodes(Node).Link).Link = PARAMETER_BYREF) Then
    Copy = "%c" & CStr(Node)
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Copy & " = alloca " & IRType(TypeCode)
    AddFrame State, 16
    AddLine State, "  store " & IRType(TypeCode) & " " & Name & ", ptr " & Copy
    State.Values(Node) = "ptr " & Copy
  Else
    State.Values(Node) = IRType(TypeCode) & " " & Name
  End If
End Sub

'Returns the place of the Variant an argument (Node) gets of its own (%v<node>, 24 bytes, empty at the start of
'the procedure). The place of its String (%v<node>.t) is freed by the statement's error exits, and after the
'call (EmitStringArgumentsDone).
Private Function VariantArgumentPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  Dim Place As String

  Place = "%v" & CStr(Node)
  If (InStr(State.SlotsMade, " " & Place & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Place & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Place & " = alloca [3 x i64], align 8" & vbLf & _
      "  call void @llvm.memset.p0.i64(ptr " & Place & ", i8 0, i64 24, i1 false)" & vbLf & _
      "  " & Place & ".t = getelementptr i8, ptr " & Place & ", i64 16"
    AddFrame State, 32
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  State.TempSlots = State.TempSlots & " " & Place & ".t"
  State.VariantTemps = State.VariantTemps & " " & Place
  VariantArgumentPlace = Place
End Function

'Writes an argument that is a variable of a type passed itself to a ByRef Variant parameter (ARGUMENT_LINKED;
'VB6): its link (%ln<node>, 24 bytes allocated once at the start: the variable's address, its VarType (Length)
'and, for an object, its class's table as an object's first place holds it (@m<c>.table + 8, EmitClassCheck),
'else null), then the call's own Variant (VariantArgumentPlace) gets the variable's value through the library's
'VariantLoadLinked (std-lib\Variants.bas). The callee gets the link besides the Variant (CallArguments), and a
'store into the Variant reaches the variable (EmitLinkedStore); an object goes back when the call returns
'(EmitLinkedObjectsBack). An element of a dynamic array locks the array meanwhile (LocksArray).
'A typed array (Length VARIANT_ARRAY + its type) is passed by reference, as VB6's VT_BYREF: the Variant's kind
'gets VARIANT_BYREF and its Number the address of the array's place (a fixed array's block is made in the
'frame, EmitArrayPlaceOf). An element of a Variant's array (Length LINKED_ITEM) goes through the library's
'VariantItemLink, which locks that array until @ube.vararray.unlock (slot %lv<node>) and gives the element.
Private Sub EmitLinkedArgument(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Copy As String
  Dim Link As String
  Dim Top As Long
  Dim ClassNode As Long
  Dim ClassTable As String
  Dim Saved As String
  Dim Slot As String
  Dim Count As Long
  Dim Routine As String

  Top = Unit.Nodes(Node).FirstChild
  'For a ParamArray, the element of the array the call makes, with its link in the array's table (EmitLinkSlot).
  If IsParamArrayArgument(Unit, Node) Then Copy = ParamArrayElementPlace(Unit, State, Node) Else Copy = VariantArgumentPlace(Unit, State, Node)
  Link = "%ln" & CStr(Node)
  If (InStr(State.SlotsMade, " " & Link & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Link & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Link & " = alloca [3 x i64], align 8"
    AddFrame State, 32
  End If
  Name = NewTemp(State)
  If (Unit.Nodes(Node).Length = LINKED_ITEM) Then
    'An element of the array a Variant variable holds (VARIANT_ITEM_LINK, its indexes worked out): the library's
    'VariantItemLink locks the array (its block in %lv<node>, unlocked after the call, EmitLinkedItemsDone) and
    'gives the address the parameter gets: a Variant element's own, or the call's Variant holding a typed
    'element's value, with the link to the element.
    Slot = "%lv" & CStr(Node)
    If (InStr(State.SlotsMade, " " & Slot & " ") = 0) Then
      State.SlotsMade = State.SlotsMade & Slot & " "
      State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Slot & " = alloca ptr" & vbLf & "  store ptr null, ptr " & Slot
      AddFrame State, 16
    End If
    If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
    State.LockSlots = State.LockSlots & " " & Slot
    Count = 0
    ClassNode = Unit.Nodes(Top).FirstChild
    Do While (ClassNode <> 0)
      Count = (Count + 1)
      ClassNode = Unit.Nodes(ClassNode).NextSibling
    Loop
    AddLine State, "  " & Name & ".link = ptrtoint ptr " & Link & " to i64"
    AddLine State, "  " & Name & ".slot = ptrtoint ptr " & Slot & " to i64"
    'For a ParamArray its element is always Copy: a Variant element's value is copied in, linked to it
    '(VariantItemHeld).
    If IsParamArrayArgument(Unit, Node) Then Routine = "variantitemheld" Else Routine = "variantitemlink"
    Saved = EmitSaveError(State)
    ClassTable = EmitLibraryCall(Unit, State, "variants", Routine, "ptr " & VariablePlace(Unit, State, Unit.Nodes(Top).Holder, Unit.Nodes(Top).Offset) & _
      ", i64 " & State.Values(Top) & ", " & IRType(TYPE_LONG) & " " & CStr(Count) & ", ptr " & Copy & ", i64 " & Name & ".link, i64 " & Name & ".slot", Prefix)
    EmitRestoreError State, Saved
    AddLine State, "  " & Name & ".at = inttoptr i64 " & ClassTable & " to ptr"
    State.Values(Node) = "ptr " & Name & ".at"
    EmitLinkSlot Unit, State, Node, Link
    Exit Sub
  End If
  If (Unit.Nodes(Node).Length = LINKED_VARIANT) Then
    EmitLinkedVariantArgument Unit, State, Node, Copy, Prefix
    Exit Sub
  End If
  If (Unit.Nodes(Node).Length >= VARIANT_ARRAY) Then
    'A whole array: the link and the Variant hold its place (a fixed array's is a block made for the call,
    'EmitArrayPlaceOf), and the Variant owns nothing (VARIANT_BYREF): the callee works on the array itself.
    If (Unit.Nodes(ArrayOf(Unit, Top)).Bounds = DYNAMIC_BOUNDS) Then
      Saved = ArrayPlace(Unit, State, Top)
    Else
      Saved = EmitArrayPlaceOf(Unit, State, Top, Node)
    End If
    AddLine State, "  store ptr " & Saved & ", ptr " & Link
    AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr " & Link & ", i64 8"
    AddLine State, "  store i64 " & CStr(Unit.Nodes(Node).Length) & ", ptr " & Name & ".kindp"
    AddLine State, "  " & Name & ".classp = getelementptr i8, ptr " & Link & ", i64 16"
    AddLine State, "  store ptr null, ptr " & Name & ".classp"
    AddLine State, "  store i16 " & CStr(Unit.Nodes(Node).Length + VARIANT_BYREF) & ", ptr " & Copy
    AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Copy & ", i64 8"
    AddLine State, "  store ptr " & Saved & ", ptr " & Name & ".numberp"
    State.Values(Node) = "ptr " & Copy
    EmitLinkSlot Unit, State, Node, Link
    Exit Sub
  End If
  AddLine State, "  store ptr " & ReferenceAddress(Unit, State, Top) & ", ptr " & Link
  AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr " & Link & ", i64 8"
  AddLine State, "  store i64 " & CStr(Unit.Nodes(Node).Length) & ", ptr " & Name & ".kindp"
  ClassTable = "null"
  If (Unit.Nodes(Node).Length = VARIANT_OBJECT) Then
    ClassNode = ReferenceRecord(Unit, Top)
    If (ClassNode <> 0) Then
      ReferClass State, Unit.Nodes(ClassNode).Flags
      AddLine State, "  " & Name & ".class = getelementptr i8, ptr @m" & CStr(Unit.Nodes(ClassNode).Flags) & ".table, i64 8"
      ClassTable = Name & ".class"
    End If
  End If
  AddLine State, "  " & Name & ".classp = getelementptr i8, ptr " & Link & ", i64 16"
  AddLine State, "  store ptr " & ClassTable & ", ptr " & Name & ".classp"
  If LocksArray(Unit, Node) Then
    AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, LockedArray(Unit, Top))
    EmitLock State, "%lk" & CStr(Node), Name & ".block", True, IsPrivateArray(Unit, Top)
  End If
  AddLine State, "  " & Name & ".link = ptrtoint ptr " & Link & " to i64"
  Saved = EmitSaveError(State)
  Call EmitLibraryCall(Unit, State, "variants", "variantloadlinked", "ptr " & Copy & ", i64 " & Name & ".link", Prefix)
  EmitRestoreError State, Saved
  State.Values(Node) = "ptr " & Copy
  EmitLinkSlot Unit, State, Node, Link
End Sub

'Writes the link of an argument for a ParamArray (Node; Link: the link, an IR ptr) into its place in the table of
'links of the array the call makes (ParamArrayPlace), so the callee reaches the variable through it. Nothing for
'an argument of any other parameter.
Private Sub EmitLinkSlot(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Link As String)
  Dim Name As String
  Dim Block As String

  If Not IsParamArrayArgument(Unit, Node) Then Exit Sub
  Block = ParamArrayPlace(Unit, State, Unit.Nodes(Node).Index)
  Block = Left$(Block, (Len(Block) - Len(".place")))
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".slot = getelementptr ptr, ptr " & Block & ".k, i64 " & CStr(Unit.Nodes(Node).Offset)
  AddLine State, "  store ptr " & Link & ", ptr " & Name & ".slot"
End Sub

'Writes a Variant passed itself to a ParamArray (Node: ARGUMENT_LINKED, Length LINKED_VARIANT; Copy: its element
'of the array the call makes). The element holds a copy of the Variant's value, linked to the Variant: its link
'(%ln<node>) holds the Variant's address and LINKED_VARIANT, and the library's VariantLoadLinked fills the element
'(an array the Variant holds is reached through its place, as VB6's VT_BYREF; anything else copied). A Variant
'that has a link of its own goes on with it (VariantPassLink): a ByRef Variant parameter of this procedure given
'a variable itself (%k<parameter>), or an element of its ParamArray (EmitParamArrayLink), so the store reaches
'that variable, converted to its type. An element of a dynamic array is locked during the call, as for any
'element passed itself (LocksArray).
Private Sub EmitLinkedVariantArgument(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Copy As String, ByVal Prefix As String)
  Dim Name As String
  Dim Link As String
  Dim Top As Long
  Dim Address As String
  Dim Existing As String
  Dim Saved As String
  Dim Chosen As String

  Top = Unit.Nodes(Node).FirstChild
  Link = "%ln" & CStr(Node)
  If (InStr(State.SlotsMade, " " & Link & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Link & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Link & " = alloca [3 x i64], align 8"
    AddFrame State, 32
  End If
  Name = NewTemp(State)
  Address = ReferenceAddress(Unit, State, Top)
  AddLine State, "  store ptr " & Address & ", ptr " & Link
  AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr " & Link & ", i64 8"
  AddLine State, "  store i64 " & CStr(LINKED_VARIANT) & ", ptr " & Name & ".kindp"
  AddLine State, "  " & Name & ".classp = getelementptr i8, ptr " & Link & ", i64 16"
  AddLine State, "  store ptr null, ptr " & Name & ".classp"
  If LocksArray(Unit, Node) Then
    AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, LockedArray(Unit, Top))
    EmitLock State, "%lk" & CStr(Node), Name & ".block", True, IsPrivateArray(Unit, Top)
  End If
  Existing = "null"
  If (LinkedTarget(Unit, Top) <> 0) Then
    Existing = "%k" & CStr(LinkedTarget(Unit, Top))
  ElseIf (ParamArrayTarget(Unit, Top) <> 0) Then
    Existing = EmitParamArrayLink(Unit, State, ParamArrayTarget(Unit, Top), Address)
  End If
  Saved = EmitSaveError(State)
  AddLine State, "  " & Name & ".own = ptrtoint ptr " & Link & " to i64"
  If (Existing = "null") Then
    Chosen = Name & ".own"
  Else
    AddLine State, "  " & Name & ".existing = ptrtoint ptr " & Existing & " to i64"
    Chosen = EmitLibraryCall(Unit, State, "variants", "variantpasslink", "i64 " & Name & ".existing, i64 " & Name & ".own", Prefix)
  End If
  Call EmitLibraryCall(Unit, State, "variants", "variantloadlinked", "ptr " & Copy & ", i64 " & Chosen, Prefix)
  EmitRestoreError State, Saved
  AddLine State, "  " & Name & ".chosen = inttoptr i64 " & Chosen & " to ptr"
  State.Values(Node) = "ptr " & Copy
  EmitLinkSlot Unit, State, Node, Name & ".chosen"
End Sub

'Returns the ParamArray (its Dim) when a node is one of its elements itself, P(1), or an assignment's or Set's
'target that is one, and the ParamArray is one of the program's own procedures (IsLinkedParamArray), whose
'elements have links; else 0.
Private Function ParamArrayTarget(Unit As SourceUnit, ByVal Node As Long) As Long
  Dim Element As Long

  Element = Node
  If ((Unit.Nodes(Node).Kind = NODE_ASSIGNMENT) Or (Unit.Nodes(Node).Kind = NODE_SET)) Then Element = Unit.Nodes(Node).Index
  If (Element = 0) Then Exit Function
  If (Unit.Nodes(Element).Kind <> NODE_INDEX) Then Exit Function
  If (Unit.Nodes(Element).Member <> 0) Then Exit Function
  If IsLinkedParamArray(Unit, ArrayOf(Unit, Element)) Then ParamArrayTarget = ArrayOf(Unit, Element)
End Function

'Writes the reading of every element of a ParamArray (Place: its place) that has a link (EmitParamArrayLink) from
'its variable again (VariantReadLinked), before the whole array is read, keeping the program's Err.
Private Sub EmitParamArrayReadAll(Unit As SourceUnit, State As EmitState, ByVal Place As String, ByVal Prefix As String)
  Dim Name As String
  Dim Saved As String

  Name = NewTemp(State)
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Name & ".i = alloca i64"
  AddFrame State, 16
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
  AddLine State, "  " & Name & ".countp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_TOTAL)
  AddLine State, "  " & Name & ".count = load i64, ptr " & Name & ".countp"
  AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
  AddLine State, "  " & Name & ".linksp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_PARAM_LINKS)
  AddLine State, "  " & Name & ".links = load ptr, ptr " & Name & ".linksp"
  AddLine State, "  store i64 0, ptr " & Name & ".i"
  AddLine State, "  br label %" & Mid$(Name, 2) & ".loop"
  AddLine State, Mid$(Name, 2) & ".loop:"
  AddLine State, "  " & Name & ".at = load i64, ptr " & Name & ".i"
  AddLine State, "  " & Name & ".more = icmp ult i64 " & Name & ".at, " & Name & ".count"
  AddLine State, "  br i1 " & Name & ".more, label %" & Mid$(Name, 2) & ".body, label %" & Mid$(Name, 2) & ".done"
  AddLine State, Mid$(Name, 2) & ".body:"
  AddLine State, "  " & Name & ".next = add i64 " & Name & ".at, 1"
  AddLine State, "  store i64 " & Name & ".next, ptr " & Name & ".i"
  AddLine State, "  " & Name & ".linkp = getelementptr ptr, ptr " & Name & ".links, i64 " & Name & ".at"
  AddLine State, "  " & Name & ".link = load ptr, ptr " & Name & ".linkp"
  AddLine State, "  " & Name & ".linked = icmp ne ptr " & Name & ".link, null"
  AddLine State, "  br i1 " & Name & ".linked, label %" & Mid$(Name, 2) & ".read, label %" & Mid$(Name, 2) & ".loop"
  AddLine State, Mid$(Name, 2) & ".read:"
  AddLine State, "  " & Name & ".bytes = mul i64 " & Name & ".at, 24"
  AddLine State, "  " & Name & ".element = getelementptr i8, ptr " & Name & ".data, i64 " & Name & ".bytes"
  AddLine State, "  " & Name & ".linkbits = ptrtoint ptr " & Name & ".link to i64"
  Saved = EmitSaveError(State)
  Call EmitLibraryCall(Unit, State, "variants", "variantreadlinked", "ptr " & Name & ".element, i64 " & Name & ".linkbits", Prefix)
  EmitRestoreError State, Saved
  AddLine State, "  br label %" & Mid$(Name, 2) & ".loop"
  AddLine State, Mid$(Name, 2) & ".done:"
End Sub

'Writes the reading of the link of a ParamArray's element (DimNode: the ParamArray; Address: the element's
'address, an IR ptr) from the table its caller made (ParamArrayPlace): its place there is the element's number.
'Returns it, an IR ptr: null unless the caller passed a variable itself there.
Private Function EmitParamArrayLink(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Address As String) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".block = load ptr, ptr " & VariableName(Unit, DimNode)
  AddLine State, "  " & Name & ".linksp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_PARAM_LINKS)
  AddLine State, "  " & Name & ".links = load ptr, ptr " & Name & ".linksp"
  AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
  AddLine State, "  " & Name & ".from = ptrtoint ptr " & Name & ".data to i64"
  AddLine State, "  " & Name & ".to = ptrtoint ptr " & Address & " to i64"
  AddLine State, "  " & Name & ".bytes = sub i64 " & Name & ".to, " & Name & ".from"
  AddLine State, "  " & Name & ".at = udiv i64 " & Name & ".bytes, 24"
  AddLine State, "  " & Name & ".linkp = getelementptr ptr, ptr " & Name & ".links, i64 " & Name & ".at"
  AddLine State, "  " & Name & ".link = load ptr, ptr " & Name & ".linkp"
  EmitParamArrayLink = Name & ".link"
End Function

'Returns the link that goes with an argument for a ByRef Variant parameter of the program's own procedure
'(IsLinkedParameter), as an IR value: its own for a variable passed itself (ARGUMENT_LINKED), the procedure's
'own parameter's when that parameter is passed on itself (it may hold such a variable: the next procedure
'reaches it too, VB6), an element of its ParamArray's (%pl<argument>, EmitArgument), else null.
Private Function ArgumentLink(Unit As SourceUnit, ByVal Argument As Long) As String
  Dim Top As Long

  ArgumentLink = "null"
  If (Unit.Nodes(Argument).Flags = ARGUMENT_LINKED) Then
    ArgumentLink = "%ln" & CStr(Argument)
  ElseIf (Unit.Nodes(Argument).Flags = ARGUMENT_BY_REFERENCE) Then
    Top = Unit.Nodes(Argument).FirstChild
    If (LinkedTarget(Unit, Top) <> 0) Then ArgumentLink = "%k" & CStr(Unit.Nodes(Top).Link)
    If (ParamArrayTarget(Unit, Top) <> 0) Then ArgumentLink = "%pl" & CStr(Argument)
  End If
End Function

'Returns the parameter (its Dim) when a name, an assignment's or a Set's target (Node) is the whole of a ByRef
'Variant parameter of the procedure being written that has a link (IsLinkedParameter), else 0.
Private Function LinkedTarget(Unit As SourceUnit, ByVal Node As Long) As Long
  Select Case Unit.Nodes(Node).Kind
    Case NODE_ASSIGNMENT, NODE_SET
      If (Unit.Nodes(Node).Index <> 0) Then Exit Function
    Case NODE_NAME
    Case Else
      Exit Function
  End Select
  If ((Unit.Nodes(Node).Member <> 0) Or (Unit.Nodes(Node).Offset <> 0)) Then Exit Function
  If IsLinkedParameter(Unit, Unit.Nodes(Node).Link) Then LinkedTarget = Unit.Nodes(Node).Link
End Function

'Writes what follows a store into a Variant that may hold a variable passed itself (Link: its link, an IR ptr,
'null for none; Target: the Variant's address): a ByRef Variant parameter's (%k<parameter>) or a ParamArray's
'element's (EmitParamArrayLink). With a link, the library's VariantStoreLinked stores the value into the variable,
'converted to its type; its errors (13, 6, 94) fail the statement, and the program's Err is kept otherwise.
Private Sub EmitLinkedStore(Unit As SourceUnit, State As EmitState, ByVal Link As String, ByVal Target As String, ByVal Prefix As String)
  EmitLinkedCall Unit, State, Link, Target, "variantstorelinked", Prefix
End Sub

'Writes what comes before a read of a Variant that may hold a variable passed itself (Link, Target as for
'EmitLinkedStore): with a link, the library's VariantReadLinked reads the variable into it again (the procedure
'may have changed the variable by its own name; VB6 reads the variable), keeping the program's Err.
Private Sub EmitLinkedRead(Unit As SourceUnit, State As EmitState, ByVal Link As String, ByVal Target As String, ByVal Prefix As String)
  EmitLinkedCall Unit, State, Link, Target, "variantreadlinked", Prefix
End Sub

'Writes a call of a routine of the library's Variants (Routine) with a Variant (Target) and its link (Link, an IR
'ptr), when the link is not null, keeping the program's Err; the routine's error fails the statement.
Private Sub EmitLinkedCall(Unit As SourceUnit, State As EmitState, ByVal Link As String, ByVal Target As String, ByVal Routine As String, ByVal Prefix As String)
  Dim Name As String
  Dim Saved As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".linked = icmp ne ptr " & Link & ", null"
  AddLine State, "  br i1 " & Name & ".linked, label %" & Mid$(Name, 2) & ".link, label %" & Mid$(Name, 2) & ".done"
  AddLine State, Mid$(Name, 2) & ".link:"
  AddLine State, "  " & Name & ".at = ptrtoint ptr " & Link & " to i64"
  Saved = EmitSaveError(State)
  Call EmitLibraryCall(Unit, State, "variants", Routine, "ptr " & Target & ", i64 " & Name & ".at", Prefix)
  EmitRestoreError State, Saved
  AddLine State, "  br label %" & Mid$(Name, 2) & ".done"
  AddLine State, Mid$(Name, 2) & ".done:"
End Sub

'Writes what follows a store into a Variant (Statement: the assignment or Set; Target: the Variant's address,
'when it is the whole of a ByRef Variant parameter) that may hold a variable passed itself: the whole of a ByRef
'Variant parameter (LinkedTarget) or an element of a ParamArray (ParamArrayTarget; its address found again,
'StoreAddress). The store goes on into the variable (EmitLinkedStore).
Private Sub EmitTargetStored(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Target As String, ByVal Prefix As String)
  Dim Address As String

  If (LinkedTarget(Unit, Statement) <> 0) Then
    EmitLinkedStore Unit, State, "%k" & CStr(LinkedTarget(Unit, Statement)), Target, Prefix
  ElseIf (ParamArrayTarget(Unit, Statement) <> 0) Then
    Address = ReferenceAddress(Unit, State, Statement)
    EmitLinkedStore Unit, State, EmitParamArrayLink(Unit, State, ParamArrayTarget(Unit, Statement), Address), Address, Prefix
  End If
End Sub

'Writes what follows a call for its object variables passed themselves to Variant parameters (ARGUMENT_LINKED,
'VarType 9): each takes the object its call's Variant holds then, which the store checked to be of its class
'(VariantStoreLinked); its old object loses a reference, so it ends now when that was the last (VB6, measured
'2026-12-12: the old object ends as the call returns, not at the Set).
Private Sub EmitLinkedObjectsBack(Unit As SourceUnit, State As EmitState, ByVal CallNode As Long)
  Dim Argument As Long
  Dim Name As String
  Dim Place As String

  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If (Unit.Nodes(Argument).Kind = NODE_ARGUMENT) Then
      If ((Unit.Nodes(Argument).Flags = ARGUMENT_LINKED) And (Unit.Nodes(Argument).Length = VARIANT_OBJECT)) Then
        Name = NewTemp(State)
        Place = "%v" & CStr(Argument)
        AddLine State, "  " & Name & ".kind = load i16, ptr " & Place
        AddLine State, "  " & Name & ".object = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
        AddLine State, "  br i1 " & Name & ".object, label %" & Mid$(Name, 2) & ".back, label %" & Mid$(Name, 2) & ".kept"
        AddLine State, Mid$(Name, 2) & ".back:"
        AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Place & ", i64 8"
        AddLine State, "  " & Name & ".new = load i64, ptr " & Name & ".numberp"
        AddLine State, "  " & Name & ".target = load ptr, ptr %ln" & CStr(Argument)
        AddLine State, "  " & Name & ".old = load i64, ptr " & Name & ".target"
        AddLine State, "  call void @ube.obj.addref(i64 " & Name & ".new)"
        AddLine State, "  store i64 " & Name & ".new, ptr " & Name & ".target"
        AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
        AddLine State, "  br label %" & Mid$(Name, 2) & ".kept"
        AddLine State, Mid$(Name, 2) & ".kept:"
      ElseIf ((Unit.Nodes(Argument).Flags = ARGUMENT_LINKED) And (Unit.Nodes(Argument).Length = LINKED_ITEM)) Then
        'An element of the array a Variant holds (EmitLinkedArgument): an object element (its link's VarType 9)
        'takes the object the call's Variant holds, as an object variable does; then the array is unlocked,
        'and given back now when it was let go of meanwhile (@ube.vararray.unlock).
        Name = NewTemp(State)
        Place = "%v" & CStr(Argument)
        AddLine State, "  " & Name & ".kindp = getelementptr i8, ptr %ln" & CStr(Argument) & ", i64 8"
        AddLine State, "  " & Name & ".linkkind = load i64, ptr " & Name & ".kindp"
        AddLine State, "  " & Name & ".kind = load i16, ptr " & Place
        AddLine State, "  " & Name & ".isobject = icmp eq i64 " & Name & ".linkkind, " & CStr(VARIANT_OBJECT)
        AddLine State, "  " & Name & ".holds = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
        AddLine State, "  " & Name & ".object = and i1 " & Name & ".isobject, " & Name & ".holds"
        AddLine State, "  br i1 " & Name & ".object, label %" & Mid$(Name, 2) & ".back, label %" & Mid$(Name, 2) & ".kept"
        AddLine State, Mid$(Name, 2) & ".back:"
        AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Place & ", i64 8"
        AddLine State, "  " & Name & ".new = load i64, ptr " & Name & ".numberp"
        AddLine State, "  " & Name & ".target = load ptr, ptr %ln" & CStr(Argument)
        AddLine State, "  " & Name & ".old = load i64, ptr " & Name & ".target"
        AddLine State, "  call void @ube.obj.addref(i64 " & Name & ".new)"
        AddLine State, "  store i64 " & Name & ".new, ptr " & Name & ".target"
        AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
        AddLine State, "  br label %" & Mid$(Name, 2) & ".kept"
        AddLine State, Mid$(Name, 2) & ".kept:"
        AddLine State, "  call void @ube.vararray.unlock(ptr %ctx, ptr %lv" & CStr(Argument) & ", ptr " & State.FreeName & ")"
      End If
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
End Sub

'Lets go of the object a Variant of a call's own (Place: %v<node>) holds, after the call or on a statement's
'error exit: when its Kind is 9 or an array's (VARIANT_ARRAY) it is emptied first (Kind 0, Number 0), so nothing
'is given back twice; for any other kind nothing changes (an object of 0 is given back as nothing). Its String
'is freed with the call's other temporaries (Place.t; an array's Text is 0).
Private Sub EmitReleaseVariantObject(State As EmitState, ByVal Place As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".kind = load i16, ptr " & Place
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Place & ", i64 8"
  AddLine State, "  " & Name & ".number = load i64, ptr " & Name & ".numberp"
  AddLine State, "  " & Name & ".isobject = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
  AddLine State, "  " & Name & ".isarray = icmp uge i16 " & Name & ".kind, " & CStr(VARIANT_ARRAY)
  AddLine State, "  " & Name & ".held = or i1 " & Name & ".isobject, " & Name & ".isarray"
  AddLine State, "  " & Name & ".object = select i1 " & Name & ".isobject, i64 " & Name & ".number, i64 0"
  AddLine State, "  " & Name & ".array = select i1 " & Name & ".isarray, i64 " & Name & ".number, i64 0"
  AddLine State, "  " & Name & ".newkind = select i1 " & Name & ".held, i16 0, i16 " & Name & ".kind"
  AddLine State, "  " & Name & ".newnumber = select i1 " & Name & ".held, i64 0, i64 " & Name & ".number"
  AddLine State, "  store i16 " & Name & ".newkind, ptr " & Place
  AddLine State, "  store i64 " & Name & ".newnumber, ptr " & Name & ".numberp"
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".object)"
  AddLine State, "  call void @ube.vararray.drop(ptr %ctx, i64 " & Name & ".array, i16 " & Name & ".kind, ptr " & State.FreeName & ")"
End Sub

'Tells whether a node is an argument for a ParamArray (its parameter's Length is PASSED_AS_ARGUMENTS).
Private Function IsParamArrayArgument(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_ARGUMENT) Then Exit Function
  If (Unit.Nodes(Node).Link = 0) Then Exit Function
  IsParamArrayArgument = (Unit.Nodes(Unit.Nodes(Node).Link).Length = PASSED_AS_ARGUMENTS)
End Function

'Tells whether a procedure's last parameter is a ParamArray.
Private Function TakesParamArray(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  Dim Node As Long
  Dim Last As Long

  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    If IsParameter(Unit, Node) Then Last = Node
    Node = Unit.Nodes(Node).NextSibling
  Loop
  If (Last = 0) Then Exit Function
  TakesParamArray = (Unit.Nodes(Last).Length = PASSED_AS_ARGUMENTS)
End Function

'Returns the place passed to a ParamArray by a call (CallNode): it holds the address of an array block the call
'makes in the caller's frame (%pa<call>), as EmitArrayPlaceOf makes one for a fixed array: one dimension from 0
'(VB6, also under Option Base 1), as many Variants as the call has arguments for it (none gives UBound -1),
'flags 1 (its elements stay where they are). The elements (%pa<call>.e) are empty at the start of the
'procedure; each argument is stored into its own (ParamArrayElementPlace) and its String freed after the call,
'so the array is ready again for the next time the call runs. After the block's 64 bytes comes the address of a
'table of links (%pa<call>.k), one for each element, null unless its argument is a variable passed itself
'(EmitLinkedArgument): a ParamArray's elements are its caller's variables (VB6, measured 2026-12-15), so the
'callee reads and stores them through their links (EmitParamArrayLink). A copy of the array (B = A) has none.
Private Function ParamArrayPlace(Unit As SourceUnit, State As EmitState, ByVal CallNode As Long) As String
  Dim Block As String
  Dim Count As Long
  Dim Argument As Long

  Block = "%pa" & CStr(CallNode)
  ParamArrayPlace = Block & ".place"
  If (InStr(State.SlotsMade, " " & Block & " ") <> 0) Then Exit Function
  State.SlotsMade = State.SlotsMade & Block & " "
  Argument = Unit.Nodes(CallNode).FirstChild
  Do While (Argument <> 0)
    If IsParamArrayArgument(Unit, Argument) Then Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'The block (BLOCK_LOCKS): one dimension, so 64 bytes before its SAFEARRAY part (32 bytes), then the links.
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Block & ".s = alloca [13 x i64], align 16" & vbLf & _
    "  call void @llvm.memset.p0.i64(ptr " & Block & ".s, i8 0, i64 104, i1 false)" & vbLf & _
    "  " & Block & " = getelementptr i8, ptr " & Block & ".s, i64 " & CStr(BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE) & vbLf & _
    "  " & Block & ".e = alloca [" & CStr(Count) & " x [3 x i64]], align 8" & vbLf & _
    "  call void @llvm.memset.p0.i64(ptr " & Block & ".e, i8 0, i64 " & CStr(24 * Count) & ", i1 false)" & vbLf & _
    "  " & Block & ".k = alloca [" & CStr(Count) & " x ptr], align 8" & vbLf & _
    "  call void @llvm.memset.p0.i64(ptr " & Block & ".k, i8 0, i64 " & CStr(8 * Count) & ", i1 false)" & _
    BlockFieldText(Block, BLOCK_PARAM_LINKS, "ptr", Block & ".k") & vbLf & _
    "  " & Block & ".place = alloca ptr" & vbLf & _
    "  store ptr " & Block & ", ptr " & Block & ".place" & _
    BlockFieldText(Block, 0, "i16", "1") & _
    BlockFieldText(Block, 4, "i32", "24") & _
    BlockFieldText(Block, BLOCK_DATA, "ptr", Block & ".e") & _
    BlockFieldText(Block, BLOCK_SAFE_BOUNDS, "i32", CStr(Count)) & _
    BlockFieldText(Block, BLOCK_TOTAL, "i64", CStr(Count)) & _
    BlockFieldText(Block, BLOCK_SIZE, "i64", "24") & _
    BlockFieldText(Block, BLOCK_FLAGS, "i64", "1") & _
    BlockFieldText(Block, BLOCK_LEAD, "i64", CStr(BLOCK_LEAD_FIXED + BLOCK_BOUND_SIZE)) & _
    BlockFieldText(Block, (BLOCK_BOUNDS + 8), "i64", CStr(Count))
  AddFrame State, (104 + (32 * Count) + 16)
End Function

'Returns the place of the element an argument for a ParamArray (Node; Index = its call, Offset = its place in
'the array) is stored into: a Variant of the call's array (ParamArrayPlace), with its String's place
'(%v<node>.t) freed after the call and by the statement's error exits, as VariantArgumentPlace's.
Private Function ParamArrayElementPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  Dim Block As String
  Dim Place As String

  Block = ParamArrayPlace(Unit, State, Unit.Nodes(Node).Index)
  Block = Left$(Block, (Len(Block) - Len(".place")))
  Place = "%v" & CStr(Node)
  If (InStr(State.SlotsMade, " " & Place & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Place & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Place & " = getelementptr i8, ptr " & Block & ".e, i64 " & CStr(24 * Unit.Nodes(Node).Offset) & vbLf & _
      "  " & Place & ".t = getelementptr i8, ptr " & Place & ", i64 16"
  End If
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  State.TempSlots = State.TempSlots & " " & Place & ".t"
  State.VariantTemps = State.VariantTemps & " " & Place
  ParamArrayElementPlace = Place
End Function

'Returns the place of the array passed to an array parameter (Argument: ARGUMENT_ARRAY), which holds the
'address of its block: a dynamic array's variable (an array parameter's is the caller's place); for a fixed
'array a block of the call's own, made here (EmitArrayRoutines: flags 1, its elements where they are), and a
'place that holds its address.
Private Function EmitArrayPlace(Unit As SourceUnit, State As EmitState, ByVal Argument As Long) As String
  EmitArrayPlace = EmitArrayPlaceOf(Unit, State, Unit.Nodes(Argument).FirstChild, Argument)
End Function

'Returns the place of an array (NameNode: its name) as EmitArrayPlace does; a fixed array's block is named after
'the node Owner (%fx<Owner>).
Private Function EmitArrayPlaceOf(Unit As SourceUnit, State As EmitState, ByVal NameNode As Long, ByVal Owner As Long) As String
  Dim Variable As Long
  Dim Block As String
  Dim Place As String
  Dim Bound As Long
  Dim Dims As Long
  Dim Size As Long
  Dim Index As Long
  Dim Overflow As Boolean
  Dim Count As String
  Dim Elements As String
  Dim Lead As Long

  'The array: a variable, or an array in a record (its name's Member).
  Variable = ArrayOf(Unit, NameNode)
  Elements = ArrayPlace(Unit, State, NameNode)
  If (Unit.Nodes(Variable).Bounds = DYNAMIC_BOUNDS) Then
    EmitArrayPlaceOf = Elements
    Exit Function
  End If
  Bound = Unit.Nodes(Variable).Bounds
  Do While (Bound <> 0)
    Dims = (Dims + 1)
    Bound = Unit.Nodes(Unit.Nodes(Bound).NextSibling).NextSibling
  Loop
  Size = ElementBytes(Unit, Variable)
  Block = "%fx" & CStr(Owner)
  Place = Block & ".place"
  'The block (BLOCK_LOCKS) before the SAFEARRAY part (lead), that part, all 0 at the start of the procedure.
  Lead = (BLOCK_LEAD_FIXED + (BLOCK_BOUND_SIZE * Dims))
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Block & ".s = alloca [" & CStr(9 + (3 * Dims)) & " x i64], align 16" & _
    vbLf & "  call void @llvm.memset.p0.i64(ptr " & Block & ".s, i8 0, i64 " & CStr(72 + (24 * Dims)) & ", i1 false)" & _
    vbLf & "  " & Block & " = getelementptr i8, ptr " & Block & ".s, i64 " & CStr(Lead) & _
    vbLf & "  " & Place & " = alloca ptr"
  AddFrame State, (72 + (24 * Dims))
  AddFrame State, 16
  EmitBlockItem State, Block, 0, "i16", CStr(Dims)
  EmitBlockItem State, Block, 4, "i32", CStr(Size)
  EmitBlockItem State, Block, BLOCK_DATA, "ptr", Elements
  EmitBlockItem State, Block, BLOCK_TOTAL, "i64", CStr(Unit.Nodes(Variable).Size \ Size)
  EmitBlockItem State, Block, BLOCK_SIZE, "i64", CStr(Size)
  EmitBlockItem State, Block, BLOCK_FLAGS, "i64", "1"
  EmitBlockItem State, Block, BLOCK_LEAD, "i64", CStr(Lead)
  Bound = Unit.Nodes(Variable).Bounds
  Index = 0
  Do While (Bound <> 0)
    Count = WholeSubtract(Unit.Nodes(Unit.Nodes(Bound).NextSibling).Value, Unit.Nodes(Bound).Value, Overflow)
    'True is -1: the count is upper - lower + 1.
    Count = WholeSubtract(Count, WholeFromBoolean(True), Overflow)
    EmitBlockItem State, Block, (BLOCK_BOUNDS + (BLOCK_BOUND_STEP * Index)), "i64", WholeToDecimal(Unit.Nodes(Bound).Value)
    EmitBlockItem State, Block, ((BLOCK_BOUNDS + 8) + (BLOCK_BOUND_STEP * Index)), "i64", WholeToDecimal(Count)
    'The SAFEARRAY's 32 bits of them, the last dimension first.
    EmitBlockItem State, Block, (BLOCK_SAFE_BOUNDS + (8 * ((Dims - 1) - Index))), "i32", WholeToDecimal(Count)
    EmitBlockItem State, Block, ((BLOCK_SAFE_BOUNDS + 4) + (8 * ((Dims - 1) - Index))), "i32", WholeToDecimal(Unit.Nodes(Bound).Value)
    Index = (Index + 1)
    Bound = Unit.Nodes(Unit.Nodes(Bound).NextSibling).NextSibling
  Loop
  AddLine State, "  store ptr " & Block & ", ptr " & Place
  EmitArrayPlaceOf = Place
End Function

'Stores a field (Value of the IR type FieldType; a constant, or a 32-bit field's whole number, cut to its 32 bits) at
'Offset from a block made for a call (EmitArrayPlace).
Private Sub EmitBlockItem(State As EmitState, ByVal Block As String, ByVal Offset As Long, ByVal FieldType As String, ByVal Value As String)
  AddLine State, Mid$(BlockFieldText(Block, Offset, FieldType, Value), 2)
End Sub

'Returns the IR lines (each after a vbLf) that store a field of a block made for a call (EmitBlockItem): Value of
'the IR type FieldType at Offset from Block; an i32's Value may be any 64-bit whole number, cut to its 32 bits. The
'names are Block's, after the offset (".f" and the offset + 1000).
Private Function BlockFieldText(ByVal Block As String, ByVal Offset As Long, ByVal FieldType As String, ByVal Value As String) As String
  Dim Field As String

  Field = Block & ".f" & CStr(Offset + 1000)
  BlockFieldText = vbLf & "  " & Field & " = getelementptr i8, ptr " & Block & ", i64 " & CStr(Offset)
  If (FieldType = "i32") Then
    BlockFieldText = BlockFieldText & vbLf & "  " & Field & ".v = trunc i64 " & Value & " to i32" & _
      vbLf & "  store i32 " & Field & ".v, ptr " & Field
  Else
    BlockFieldText = BlockFieldText & vbLf & "  store " & FieldType & " " & Value & ", ptr " & Field
  End If
End Function

'Writes an Asm block (T40, NODE_ASM; LANGUAGE.md) as LLVM's inline assembly in Intel's form (modAsm's AsmBlockText
'makes its text). Each variable it names is an operand (*m), one for each variable however often it is named: a
'variable that stays where it is for the whole call (the module's, @, or one in the procedure's frame, %v) is used
'where it is; one reached through an address (a ByRef parameter, a class's field, a large local, a With's record, a
'field of another object) is copied into the frame before the block and back after it, because the block may
'change every register (Uses, SaveAll), so none can hold that address. A member (R.B) is its variable's operand
'moved to it. A constant is its value. The block changes what a call changes (T44): the target's volatile
'registers (AsmVolatile), and those it names after Uses, or with SaveAll every register but rsp and rbp; the flags
'and memory always. The procedure keeps its frame pointer, has no red zone and is never inlined (EmitProcedure), so
'a push in the block leaves the operands where they are.
Private Sub EmitAsm(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Argument As Long
  Dim Top As Long
  Dim Found As Long
  Dim Count As Long
  Dim Index As Long
  Dim Firsts() As Long
  Dim Lasts() As Long
  Dim Texts() As String
  Dim IsPlace() As Boolean
  Dim SizeWords() As String
  Dim Offsets() As Long
  Dim Keys As String
  Dim Key As String
  Dim Operands As String
  Dim Constraints As String
  Dim OperandCount As Long
  Dim Address As String
  Dim Copy As String
  Dim Bytes As Long
  Dim CopiesBack As String
  Dim Number As Long
  Dim Mark As Long
  Dim Register As Long
  Dim Saved As String

  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  If (Count = 0) Then Index = 1 Else Index = Count
  ReDim Firsts(1 To Index) As Long
  ReDim Lasts(1 To Index) As Long
  ReDim Texts(1 To Index) As String
  ReDim IsPlace(1 To Index) As Boolean
  ReDim SizeWords(1 To Index) As String
  ReDim Offsets(1 To Index) As Long
  Index = 0
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Index = (Index + 1)
    Top = Unit.Nodes(Argument).FirstChild
    Found = Unit.Nodes(Top).Link
    Firsts(Index) = Unit.Nodes(Argument).Token
    Lasts(Index) = Unit.Nodes(Top).Token
    If (Unit.Nodes(Found).Kind = NODE_CONST) Then
      Texts(Index) = WholeToDecimal(Unit.Nodes(Found).Value)
    Else
      IsPlace(Index) = True
      SizeWords(Index) = AsmSizeWord(ReferenceType(Unit, Top))
      If IsClassMember(Unit, Unit.Nodes(Top).Member) Then
        'A field of another object (X.Count): a copy of its own.
        Key = "|n" & CStr(Top) & "|"
        Address = Mid$(State.Values(Argument), 5)
        Bytes = PlaceBytes(Unit, Unit.Nodes(Top).Member)
      Else
        Key = "|d" & CStr(Found) & "|"
        Offsets(Index) = Unit.Nodes(Top).Offset
        Bytes = PlaceBytes(Unit, Found)
        Address = ""
      End If
      Mark = InStr(Keys, Key)
      If (Mark > 0) Then
        Mark = (Mark + Len(Key))
        Number = CLng(Mid$(Keys, Mark, (InStr(Mark, Keys, ";") - Mark)))
      Else
        If (Len(Address) = 0) Then Address = VariablePlace(Unit, State, Found, 0)
        If Not IsFixedPlace(Unit, Found, Address) Then
          Copy = "%asm" & CStr(Node) & "." & CStr(OperandCount)
          State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Copy & " = alloca [" & CStr(Bytes) & " x i8], align 16"
          AddFrame State, Bytes
          AddLine State, "  call void @llvm.memmove.p0.p0.i64(ptr " & Copy & ", ptr " & Address & ", i64 " & CStr(Bytes) & ", i1 false)"
          CopiesBack = CopiesBack & "  call void @llvm.memmove.p0.p0.i64(ptr " & Address & ", ptr " & Copy & ", i64 " & CStr(Bytes) & ", i1 false)" & vbLf
          Address = Copy
        End If
        Number = OperandCount
        OperandCount = (OperandCount + 1)
        Operands = Operands & ", ptr elementtype([" & CStr(Bytes) & " x i8]) " & Address
        Constraints = Constraints & "*m,"
        Keys = Keys & Key & CStr(Number) & ";"
      End If
      Texts(Index) = "$" & CStr(Number)
    End If
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  'What the block changes (T44): the target's volatile registers and those it names after Uses, or with SaveAll every
  'register but rsp and rbp (the frame).
  Saved = AsmSavedRegisters(Unit, Unit.Nodes(Node).Token, AsmVolatile)
  If (Saved = "*") Then
    Constraints = Constraints & "~{rax},~{rcx},~{rdx},~{rbx},~{rsi},~{rdi},~{r8},~{r9},~{r10},~{r11},~{r12},~{r13},~{r14},~{r15},"
    For Register = 0 To 15
      Constraints = Constraints & "~{xmm" & CStr(Register) & "},"
    Next Register
  Else
    Constraints = Constraints & AsmVolatile & Saved
  End If
  Constraints = Constraints & "~{flags},~{dirflag},~{fpsr},~{memory}"
  AddLine State, "  call void asm sideeffect inteldialect """ & AsmBlockText(Unit, Unit.Nodes(Node).Token, Firsts, Lasts, Texts, IsPlace, SizeWords, Offsets, Count) & _
    """, """ & Constraints & """(" & Mid$(Operands, 3) & ")"
  If (Len(CopiesBack) > 0) Then AddLine State, Left$(CopiesBack, (Len(CopiesBack) - 1))
  State.HasAsm = True
End Sub

'Tells whether a variable's place (Address, from VariablePlace) stays where it is while its procedure runs, so an
'Asm block can use it where it is (EmitAsm): the module's (@), or the frame's own (%v, not a large local's memory
'from the system).
Private Function IsFixedPlace(Unit As SourceUnit, ByVal DimNode As Long, ByVal Address As String) As Boolean
  If (Left$(Address, 1) = "@") Then
    IsFixedPlace = True
  ElseIf (Address = ("%v" & CStr(DimNode))) Then
    IsFixedPlace = Not IsLargeLocal(Unit, DimNode)
  End If
End Function

'Returns the bytes of a variable or member that is no array (its Dim): a record's size, else its type's.
Private Function PlaceBytes(Unit As SourceUnit, ByVal DimNode As Long) As Long
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    PlaceBytes = Unit.Nodes(Unit.Nodes(DimNode).Record).Size
  Else
    PlaceBytes = (TypeBits(Unit.Nodes(DimNode).Flags) \ 8)
  End If
  If (PlaceBytes < 1) Then PlaceBytes = 16
End Function

'Writes an argument of VarPtr, StrPtr, a Peek, a Poke or Join's array (it has no parameter): VarPtr's and
'StrPtr's pass the address of its variable ("ptr <address>"); an address must fit a LongPtr (else error 6: the statement ends before the next
'argument is worked out) and becomes an i64; a Poke's value stays as it is, its Poke checks it.
Private Sub EmitMemoryArgument(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Value As String

  Value = State.Values(Unit.Nodes(Node).FirstChild)
  Select Case Unit.Nodes(Node).Flags
    Case ARGUMENT_BY_REFERENCE
      State.Values(Node) = "ptr " & ReferenceAddress(Unit, State, Unit.Nodes(Node).FirstChild)
    Case ARGUMENT_ADDRESS
      Name = NewTemp(State)
      AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, CarryOf(Unit, Unit.Nodes(Node).FirstChild), TYPE_LONGPTR) & ", label %" & Mid$(Name, 2) & ".pass, label %" & Prefix & ".overflow"
      AddLine State, Mid$(Name, 2) & ".pass:"
      EmitCutTo State, Name, Value, CarryOf(Unit, Unit.Nodes(Node).FirstChild), 64
      State.Values(Node) = Name
    Case ARGUMENT_ARRAY
      'Join's array: the address of the place that holds its block's address, as an i64 (EmitArrayPlace).
      Name = NewTemp(State)
      AddLine State, "  " & Name & " = ptrtoint ptr " & EmitArrayPlace(Unit, State, Node) & " to i64"
      State.Values(Node) = Name
    Case Else
      State.Values(Node) = Value
  End Select
End Sub

'Writes a Peek (reads its type at the address and widens it to 128 bits; Byte has no sign) or a Poke (the
'value must fit its type, else error 6; then it is written). The host's routines @ube.memory.read<bits> and
'@ube.memory.write<bits> (i64 address, i64 value, ptr ok) do the work: when there is no memory at the address,
'or it cannot be written, they store 0 at ok and return, and the statement ends with error 5 (Prefix.memory).
Private Sub EmitMemoryAccess(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Ok As String
  Dim TypeCode As Long
  Dim Bits As String
  Dim Value As String
  Dim Widen As String
  Dim Carry As String

  TypeCode = Unit.Nodes(Node).Extra
  Bits = CStr(TypeBits(TypeCode))
  Name = NewTemp(State)
  If (Unit.FirstLibrary <> 0) Then
    If (Unit.Index >= Unit.FirstLibrary) Then
      EmitLibraryMemoryAccess Unit, State, Node, Name, Prefix
      Exit Sub
    End If
  End If
  State.UsesMemory = True
  Ok = "%m" & CStr(Node)
  State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Ok & " = alloca i8"
  AddFrame State, 16
  If (Unit.Nodes(Node).Kind = NODE_POKE) Then
    Value = State.Values(Unit.Nodes(Node).LastChild)
    Carry = CarryOf(Unit, Unit.Nodes(Unit.Nodes(Node).LastChild).FirstChild)
    AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, Carry, TypeCode) & ", label %" & Mid$(Name, 2) & ".write, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".write:"
    EmitCutTo State, Name & ".value", Value, Carry, 64
    AddLine State, "  store i8 1, ptr " & Ok
    AddLine State, "  " & Name & " = call i64 @ube.memory.write" & Bits & "(i64 " & State.Values(Unit.Nodes(Node).FirstChild) & ", i64 " & Name & ".value, ptr " & Ok & ")"
  Else
    AddLine State, "  store i8 1, ptr " & Ok
    AddLine State, "  " & Name & " = call i64 @ube.memory.read" & Bits & "(i64 " & State.Values(Unit.Nodes(Node).FirstChild) & ", i64 0, ptr " & Ok & ")"
  End If
  AddLine State, "  " & Name & ".ok = load i8, ptr " & Ok
  AddLine State, "  " & Name & ".good = icmp ne i8 " & Name & ".ok, 0"
  AddLine State, "  br i1 " & Name & ".good, label %" & Mid$(Name, 2) & ".done, label %" & Prefix & ".memory"
  AddLine State, Mid$(Name, 2) & ".done:"
  If (Unit.Nodes(Node).Kind = NODE_POKE) Then Exit Sub
  If TypeIsSigned(TypeCode) Then Widen = "sext" Else Widen = "zext"
  If (TypeBits(TypeCode) = 64) Then
    State.Values(Node) = Name
  Else
    AddLine State, "  " & Name & ".value = trunc i64 " & Name & " to i" & Bits
    AddLine State, "  " & Name & ".wide = " & Widen & " i" & Bits & " " & Name & ".value to i64"
    State.Values(Node) = Name & ".wide"
  End If
End Sub

'Writes a Peek or Poke of UBE's library (its own code, which reads and writes only its own Strings and
'arrays) as a plain load or store, without the fault handling of EmitMemoryAccess: as fast as the system's
'memory routines the library called before, and a program that uses no Peek or Poke itself needs no fault
'handler. A Poke's value must still fit its type (else error 6).
Private Sub EmitLibraryMemoryAccess(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Name As String, ByVal Prefix As String)
  Dim TypeCode As Long
  Dim Bits As String
  Dim Value As String
  Dim Carry As String

  TypeCode = Unit.Nodes(Node).Extra
  Bits = CStr(TypeBits(TypeCode))
  AddLine State, "  " & Name & ".p = inttoptr i64 " & State.Values(Unit.Nodes(Node).FirstChild) & " to ptr"
  If (Unit.Nodes(Node).Kind = NODE_POKE) Then
    Value = State.Values(Unit.Nodes(Node).LastChild)
    Carry = CarryOf(Unit, Unit.Nodes(Unit.Nodes(Node).LastChild).FirstChild)
    AddLine State, "  br i1 " & EmitFitsTest(State, Name, Value, Carry, TypeCode) & ", label %" & Mid$(Name, 2) & ".write, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".write:"
    EmitCutTo State, Name & ".value", Value, Carry, TypeBits(TypeCode)
    AddLine State, "  store i" & Bits & " " & Name & ".value, ptr " & Name & ".p, align 1"
    Exit Sub
  End If
  AddLine State, "  " & Name & ".value = load i" & Bits & ", ptr " & Name & ".p, align 1"
  State.Values(Node) = Widened(State, Name & ".value", TypeCode)
End Sub

'Writes the library's LockEnter or LockLeave (NODE_LOCK, T43) as a call of the run time's @ube.lock.enter or
'@ube.lock.leave, which LLVM puts in place: one lock cmpxchg to take a free lock, one store to free it. Neither
'can fail.
Private Sub EmitLibraryLock(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & " = inttoptr i64 " & State.Values(Unit.Nodes(Node).FirstChild) & " to ptr"
  If (Unit.Nodes(Node).Extra = LOCK_ENTER) Then
    AddLine State, "  call void @ube.lock.enter(ptr " & Name & ")"
  Else
    AddLine State, "  call void @ube.lock.leave(ptr " & Name & ")"
  End If
End Sub

'Writes an array's element (NODE_INDEX; its indexes worked out just before, Top: the top node of the
'expression): every index must be inside its dimension's bounds, else the statement ends with error 9
'(Prefix.bounds); the first index runs fastest (VB6, measured). Its value is the element's address when a value
'is stored into it or it is passed itself (ByRef, VarPtr); otherwise the element, widened to 128 bits.
Private Sub EmitIndex(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Name As String
  Dim DimNode As Long
  Dim TypeCode As Long
  Dim Base As String

  DimNode = ArrayOf(Unit, Node)
  TypeCode = Unit.Nodes(DimNode).Flags
  'An array in a record (.V(2)) needs its With block set (error 91).
  EmitWithCheck Unit, State, Node, Prefix
  If (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then
    If (Node = State.StoreTarget) Then
      'A dynamic array's element that a value is stored into is found when the value is ready, so a ReDim
      'in the value cannot leave it in given-back memory (EmitAssignment). Under members it is worked out
      'now and found again then (RefindTarget).
      State.Values(Node) = ""
      Exit Sub
    End If
  End If
  Name = NewTemp(State)
  If (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then
    Base = EmitDynamicElement(Unit, State, Node, DimNode, Name, Prefix)
  Else
    Base = EmitFixedElement(Unit, State, Node, DimNode, Name, Prefix)
  End If
  AddLine State, "  " & Name & ".p = getelementptr " & ElementIRType(Unit, DimNode) & ", ptr " & Base & ", i64 " & Name & ".at"
  'An element of a ParamArray holds its variable's value again first (VB6 reads the variable).
  If (ParamArrayTarget(Unit, Node) <> 0) Then EmitLinkedRead Unit, State, EmitParamArrayLink(Unit, State, DimNode, Name & ".p"), Name & ".p", Prefix
  'An element of an As New array gets its object here, but not where a Set stores into it.
  If (Node <> State.SetTarget) Then EmitMadeAtUse Unit, State, DimNode, Name & ".p", LockedArray(Unit, Node), "", Prefix
  'A record's value is its address, as for a variable.
  If ((Unit.Nodes(Node).Flags = CALL_TARGET) Or (TypeCode = TYPE_RECORD) Or IsPassedByReference(Unit, Node, Top)) Then
    State.Values(Node) = Name & ".p"
    Exit Sub
  End If
  If (TypeCode = TYPE_STRING) Then
    'A String: the address of its characters (an i64), not widened.
    AddLine State, "  " & Name & " = load i64, ptr " & Name & ".p"
    State.Values(Node) = EmitStringRead(Unit, State, Node, Name, Prefix)
    Exit Sub
  End If
  AddLine State, "  " & Name & " = load " & IRType(TypeCode) & ", ptr " & Name & ".p"
  If (TypeCode = TYPE_OBJECT) Then
    'An object: its address (an i64), read without a reference of its own.
    State.Values(Node) = Name
    Exit Sub
  End If
  State.Values(Node) = Widened(State, Name, TypeCode)
End Sub

'Locks the array whose block is Block for an element passed ByRef, keeping it in the lock slot Slot
'(allocated once, null at the start) for the unlock (LocksArray). Since 0.0.288 a lock count changes atomically, as
'other threads may lock the same array, which costs about 4 ns a change; so a call's lock (Decided: its call decides
'it, TouchDecided) is taken only when what runs while it is held may change an array's block (StackDepths: Swap
'A(I), A(J) takes none, nor a DLL's call in a program without AddressOf), and the lock of an array no other
'thread can reach (ThreadOwn: a variable of the procedure, or PerThread) is changed without the atomic, marked in
'the slot (its lowest bit) for @ube.array.unlock.
Private Sub EmitLock(State As EmitState, ByVal Slot As String, ByVal Block As String, ByVal Decided As Boolean, ByVal ThreadOwn As Boolean)
  Dim Flag As String
  Dim Name As String

  If (InStr(State.SlotsMade, " " & Slot & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Slot & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Slot & " = alloca ptr" & vbLf & "  store ptr null, ptr " & Slot
    AddFrame State, 16
  End If
  If Decided Then
    Flag = TouchEdge(State)
    State.LockFlags = State.LockFlags & Slot & "=" & CStr(State.TouchCount) & "@" & CStr(State.Count) & " "
    Name = NewTemp(State)
    AddLine State, "  " & Name & ".lockif = load i1, ptr " & Flag
    Flag = Name & ".lockif"
  Else
    Flag = "true"
  End If
  AddLine State, "  call void @ube.array.lockif(ptr " & Slot & ", ptr " & Block & ", i1 " & Flag & ", i1 " & LCase$(CStr(ThreadOwn)) & ")"
  State.LockSlots = State.LockSlots & " " & Slot
End Sub

'Tells whether the array an element reference (Node) locks is a variable of the procedure being written that no other
'thread can reach (VariableName %v, not Static, not a parameter) or a PerThread one (%pt), whose lock count therefore
'needs no atomic change (EmitLock).
Private Function IsPrivateArray(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Element As Long
  Dim Name As String

  Element = LockedArray(Unit, Node)
  If (Element = 0) Then Exit Function
  If (Unit.Nodes(Element).Kind <> NODE_INDEX) Then Exit Function
  If (Unit.Nodes(Element).Extra <> 0) Then Exit Function
  If (Unit.Nodes(Element).Member <> 0) Then Exit Function
  If (ArrayCallValue(Unit, Element) <> 0) Then Exit Function
  If (Unit.Nodes(Element).Link = 0) Then Exit Function
  Name = VariableName(Unit, Unit.Nodes(Element).Link)
  IsPrivateArray = ((Left$(Name, 2) = "%v") Or (Left$(Name, 3) = "%pt"))
End Function

'Works out where the element of a dynamic array that a value is stored into is (Element: the assignment's
'target, a NODE_INDEX whose indexes are worked out), when the value is ready (EmitIndex). Returns its address.
Private Function EmitStoredElement(Unit As SourceUnit, State As EmitState, ByVal Element As Long, ByVal Prefix As String) As String
  Dim Name As String
  Dim DimNode As Long
  Dim Base As String

  DimNode = ArrayOf(Unit, Element)
  Name = NewTemp(State)
  Base = EmitDynamicElement(Unit, State, Element, DimNode, Name, Prefix)
  AddLine State, "  " & Name & ".p = getelementptr " & ElementIRType(Unit, DimNode) & ", ptr " & Base & ", i64 " & Name & ".at"
  EmitStoredElement = Name & ".p"
End Function

'Works out again, when the value is ready, where a target that lies in an element of a dynamic array or in an
'object is (Top: its top node, a NODE_INDEX or NODE_MEMBER, all of it worked out before but a field of an
'object, EmitHeldField): from the innermost such part (an element, EmitStoredElement; a field, its object read
'again, EmitHeldFieldPlace) through the members and elements of record arrays after it, as EmitCallMember and
'EmitIndex did. Returns the address, or "" when neither is in it.
Private Function RefindTarget(Unit As SourceUnit, State As EmitState, ByVal Top As Long, ByVal Prefix As String) As String
  Dim Part As Long
  Dim Found As Long
  Dim Chain As String
  Dim Start As Long
  Dim Finish As Long
  Dim Name As String
  Dim Base As String
  Dim Started As Boolean

  Part = Top
  Do While (Part <> 0)
    'The target's own parts; a field that gives the object before them (X.Other in X.Other.Name = 5) is a value.
    If ((Unit.Nodes(Part).Kind = NODE_MEMBER) And (Unit.Nodes(Part).Holder <> 0) And (Unit.Nodes(Part).Flags <> CALL_TARGET)) Then Exit Do
    If (Unit.Nodes(Part).Kind = NODE_INDEX) Then
      If (Unit.Nodes(ArrayOf(Unit, Part)).Bounds = DYNAMIC_BOUNDS) Then Found = Part
      Chain = CStr(Part) & " " & Chain
      Part = Unit.Nodes(Part).Extra
    ElseIf (Unit.Nodes(Part).Kind = NODE_MEMBER) Then
      If (IsHeldField(Unit, Part) Or IsRecordObjectField(Unit, Part)) Then Found = Part
      Chain = CStr(Part) & " " & Chain
      Part = Unit.Nodes(Part).FirstChild
    Else
      Part = 0
    End If
  Loop
  If (Found = 0) Then Exit Function
  'From the innermost part outwards.
  Start = 1
  Do While (Start <= Len(Chain))
    Finish = InStr(Start, Chain, " ")
    Part = CLng(Mid$(Chain, Start, (Finish - Start)))
    Start = (Finish + 1)
    If ((Part = Found) And (Unit.Nodes(Part).Kind = NODE_INDEX)) Then
      Started = True
      State.Values(Part) = EmitStoredElement(Unit, State, Part, Prefix)
    ElseIf (((Part = Found) Or Started) And IsHeldField(Unit, Part)) Then
      Started = True
      Name = NewTemp(State)
      EmitHeldFieldPlace Unit, State, Part, Name, Prefix
      State.Values(Part) = Name & ".p"
    ElseIf (((Part = Found) Or Started) And IsRecordObjectField(Unit, Part)) Then
      Started = True
      Name = NewTemp(State)
      EmitRecordObjectFieldPlace Unit, State, Part, Name, Prefix
      State.Values(Part) = Name & ".p"
    ElseIf Started Then
      Name = NewTemp(State)
      If (Unit.Nodes(Part).Kind = NODE_MEMBER) Then
        AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & State.Values(Unit.Nodes(Part).FirstChild) & ", i64 " & CStr(Unit.Nodes(Part).Offset)
      ElseIf (Unit.Nodes(ArrayOf(Unit, Part)).Bounds = DYNAMIC_BOUNDS) Then
        Base = EmitDynamicElement(Unit, State, Part, ArrayOf(Unit, Part), Name, Prefix)
        AddLine State, "  " & Name & ".p = getelementptr " & ElementIRType(Unit, ArrayOf(Unit, Part)) & ", ptr " & Base & ", i64 " & Name & ".at"
      Else
        Base = EmitFixedElement(Unit, State, Part, ArrayOf(Unit, Part), Name, Prefix)
        AddLine State, "  " & Name & ".p = getelementptr " & ElementIRType(Unit, ArrayOf(Unit, Part)) & ", ptr " & Base & ", i64 " & Name & ".at"
      End If
      State.Values(Part) = Name & ".p"
    End If
  Loop
  RefindTarget = State.Values(Top)
End Function

'Returns where an assignment (Statement) stores its value, when the value is ready: Target, the address worked
'out with the target, unless an element of a dynamic array is in it; then that is found now (EmitIndex).
Private Function StoreAddress(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Target As String, ByVal Prefix As String) As String
  Dim Again As String

  StoreAddress = Target
  If (Unit.Nodes(Statement).Index = 0) Then Exit Function
  'Also when the target's own element was left to now (Target = ""): an array it is in may have moved too.
  Again = RefindTarget(Unit, State, Unit.Nodes(Statement).Index, Prefix)
  If (Len(Again) > 0) Then StoreAddress = Again
End Function

'Works out where an element of an array with fixed bounds is (for EmitIndex, whose temporary is Name): every
'index must be inside its dimension's bounds, else the statement ends with error 9 (Prefix.bounds). Sets
'Name.at to the element's number and returns the address the array starts at.
Private Function EmitFixedElement(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal DimNode As Long, ByVal Name As String, ByVal Prefix As String) As String
  Dim Argument As Long
  Dim Lower As Long
  Dim Upper As Long
  Dim Dimension As Long
  Dim Stride As String
  Dim Sum As String
  Dim Part As String
  Dim LowerValue As String
  Dim Overflow As Boolean
  Dim Carry As String

  Stride = WholeFromDecimal("1", Overflow)
  Sum = "0"
  Argument = Unit.Nodes(Node).FirstChild
  Lower = Unit.Nodes(DimNode).Bounds
  Do While (Argument <> 0)
    Dimension = (Dimension + 1)
    Upper = Unit.Nodes(Lower).NextSibling
    Part = Name & ".d" & CStr(Dimension)
    LowerValue = WholeToDecimal(Unit.Nodes(Lower).Value)
    Carry = CarryOf(Unit, Argument)
    AddLine State, "  " & Part & ".low = icmp sge " & Carry & " " & State.Values(Argument) & ", " & LowerValue
    AddLine State, "  " & Part & ".high = icmp sle " & Carry & " " & State.Values(Argument) & ", " & WholeToDecimal(Unit.Nodes(Upper).Value)
    AddLine State, "  " & Part & ".in = and i1 " & Part & ".low, " & Part & ".high"
    AddLine State, "  br i1 " & Part & ".in, label %" & Mid$(Part, 2) & ".ok, label %" & Prefix & ".bounds"
    AddLine State, Mid$(Part, 2) & ".ok:"
    'Inside the bounds, every step stays far below 2^63 (an array has at most 2 GB): worked out in 64 bits.
    EmitCutTo State, Part & ".index", State.Values(Argument), Carry, 64
    AddLine State, "  " & Part & ".from = sub i64 " & Part & ".index, " & LowerValue
    AddLine State, "  " & Part & ".part = mul i64 " & Part & ".from, " & WholeToDecimal(Stride)
    AddLine State, "  " & Part & ".sum = add i64 " & Sum & ", " & Part & ".part"
    Sum = Part & ".sum"
    Stride = WholeMultiply(Stride, WholeSubtract(WholeSubtract(Unit.Nodes(Upper).Value, Unit.Nodes(Lower).Value, Overflow), WholeFromBoolean(True), Overflow), Overflow)
    Argument = Unit.Nodes(Argument).NextSibling
    Lower = Unit.Nodes(Upper).NextSibling
  Loop
  EmitCutTo State, Name & ".at", Sum, "i64", 64
  'Where the array starts: its variable; in a record, its place in the variable, or in the record that
  'members of an element or of a Function's record give (worked out already).
  If (Unit.Nodes(Node).Extra <> 0) Then
    EmitFixedElement = State.Values(Unit.Nodes(Node).Extra)
  ElseIf (Unit.Nodes(Node).Member <> 0) Then
    EmitFixedElement = NameAddress(Unit, State, Node)
  Else
    EmitFixedElement = VariableName(Unit, DimNode)
  End If
End Function

'Works out where an element of a dynamic array is (for EmitIndex, whose temporary is Name): the array must have
'elements and as many dimensions as there are indexes, and every index must be inside its dimension, else the
'statement ends with error 9 (Prefix.bounds). Sets Name.at to the element's number and returns the address
'of the elements.
Private Function EmitDynamicElement(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal DimNode As Long, ByVal Name As String, ByVal Prefix As String) As String
  Dim Argument As Long
  Dim Count As Long
  Dim Dimension As Long
  Dim Part As String
  Dim Stride As String
  Dim Sum As String

  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Count = (Count + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, Node)
  AddLine State, "  " & Name & ".set = icmp ne ptr " & Name & ".block, null"
  AddLine State, "  br i1 " & Name & ".set, label %" & Mid$(Name, 2) & ".isset, label %" & Prefix & ".bounds"
  AddLine State, Mid$(Name, 2) & ".isset:"
  AddLine State, "  " & Name & ".dims.16 = load i16, ptr " & Name & ".block"
  AddLine State, "  " & Name & ".dims = zext i16 " & Name & ".dims.16 to i64"
  AddLine State, "  " & Name & ".same = icmp eq i64 " & Name & ".dims, " & CStr(Count)
  AddLine State, "  br i1 " & Name & ".same, label %" & Mid$(Name, 2) & ".shape, label %" & Prefix & ".bounds"
  AddLine State, Mid$(Name, 2) & ".shape:"
  Stride = "1"
  Sum = "0"
  Argument = Unit.Nodes(Node).FirstChild
  Do While (Argument <> 0)
    Part = Name & ".d" & CStr(Dimension + 1)
    AddLine State, "  " & Part & ".lowp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_BOUNDS + (BLOCK_BOUND_STEP * Dimension))
    AddLine State, "  " & Part & ".first = load i64, ptr " & Part & ".lowp"
    AddLine State, "  " & Part & ".countp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr((BLOCK_BOUNDS + 8) + (BLOCK_BOUND_STEP * Dimension))
    AddLine State, "  " & Part & ".count = load i64, ptr " & Part & ".countp"
    'In 64 bits: the index fits them (a Long128 is checked), is not below the first, and its distance from the
    'first is below the count (compared without a sign).
    If (CarryOf(Unit, Argument) = "i128") Then
      AddLine State, "  " & Part & ".index = trunc i128 " & State.Values(Argument) & " to i64"
      AddLine State, "  " & Part & ".back = sext i64 " & Part & ".index to i128"
      AddLine State, "  " & Part & ".fits = icmp eq i128 " & Part & ".back, " & State.Values(Argument)
    Else
      AddLine State, "  " & Part & ".index = bitcast i64 " & State.Values(Argument) & " to i64"
      AddLine State, "  " & Part & ".fits = icmp eq i1 true, true"
    End If
    AddLine State, "  " & Part & ".above = icmp sge i64 " & Part & ".index, " & Part & ".first"
    AddLine State, "  " & Part & ".off = sub i64 " & Part & ".index, " & Part & ".first"
    AddLine State, "  " & Part & ".below = icmp ult i64 " & Part & ".off, " & Part & ".count"
    AddLine State, "  " & Part & ".inside = and i1 " & Part & ".above, " & Part & ".below"
    AddLine State, "  " & Part & ".in = and i1 " & Part & ".fits, " & Part & ".inside"
    AddLine State, "  br i1 " & Part & ".in, label %" & Mid$(Part, 2) & ".ok, label %" & Prefix & ".bounds"
    AddLine State, Mid$(Part, 2) & ".ok:"
    'Inside the bounds the element's number and the strides stay below an array's size: 64 bits.
    AddLine State, "  " & Part & ".part = mul i64 " & Part & ".off, " & Stride
    AddLine State, "  " & Part & ".sum = add i64 " & Sum & ", " & Part & ".part"
    AddLine State, "  " & Part & ".stride = mul i64 " & Stride & ", " & Part & ".count"
    Sum = Part & ".sum"
    Stride = Part & ".stride"
    Dimension = (Dimension + 1)
    Argument = Unit.Nodes(Argument).NextSibling
  Loop
  EmitCutTo State, Name & ".at", Sum, "i64", 64
  AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
  AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
  EmitDynamicElement = Name & ".data"
End Function

'Writes LBound or UBound of a dynamic array (EmitArrayBound): the array must have elements and the dimension
'asked for (1 when none is given), else error 9 (Prefix.bounds).
Private Sub EmitDynamicBound(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal DimNode As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Wanted As String
  Dim Place As String
  Dim Top As Long
  Dim Carry As String

  'The array's place: its variable's, or in a record (CheckArrayBound's Index: a name, or a member worked out),
  'or the temporary slot of the call of a Function that gave it (worked out).
  Top = Unit.Nodes(Node).Index
  If (Top = 0) Then
    Place = VariableName(Unit, DimNode)
  ElseIf (ArrayCallValue(Unit, Top) <> 0) Then
    Place = State.Values(Top)
  ElseIf (Unit.Nodes(Top).Kind = NODE_MEMBER) Then
    Place = State.Values(Top)
  Else
    EmitWithCheck Unit, State, Top, Prefix
    Place = NameAddress(Unit, State, Top)
  End If
  Name = NewTemp(State)
  Carry = "i64"
  If (Unit.Nodes(Node).LastChild = Unit.Nodes(Node).FirstChild) Then
    Wanted = "1"
  Else
    Wanted = State.Values(Unit.Nodes(Node).LastChild)
    Carry = CarryOf(Unit, Unit.Nodes(Node).LastChild)
  End If
  AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
  AddLine State, "  " & Name & ".set = icmp ne ptr " & Name & ".block, null"
  AddLine State, "  br i1 " & Name & ".set, label %" & Mid$(Name, 2) & ".isset, label %" & Prefix & ".bounds"
  AddLine State, Mid$(Name, 2) & ".isset:"
  AddLine State, "  " & Name & ".dims.16 = load i16, ptr " & Name & ".block"
  AddLine State, "  " & Name & ".dims = zext i16 " & Name & ".dims.16 to i64"
  AddLine State, "  " & Name & ".low = icmp sge " & Carry & " " & Wanted & ", 1"
  AddLine State, "  " & Name & ".high = icmp sle " & Carry & " " & Wanted & ", " & CarriedAs(State, Name & ".dims", "i64", Carry)
  AddLine State, "  " & Name & ".in = and i1 " & Name & ".low, " & Name & ".high"
  AddLine State, "  br i1 " & Name & ".in, label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".bounds"
  AddLine State, Mid$(Name, 2) & ".ok:"
  'Dimension d's lower bound is at BLOCK_BOUNDS + BLOCK_BOUND_STEP * (d - 1), its number of elements 8 bytes on.
  EmitCutTo State, Name & ".at", Wanted, Carry, 64
  AddLine State, "  " & Name & ".off = mul i64 " & Name & ".at, " & CStr(BLOCK_BOUND_STEP)
  AddLine State, "  " & Name & ".off2 = add i64 " & Name & ".off, " & CStr(BLOCK_BOUNDS - BLOCK_BOUND_STEP)
  AddLine State, "  " & Name & ".lowp = getelementptr i8, ptr " & Name & ".block, i64 " & Name & ".off2"
  AddLine State, "  " & Name & ".first = load i64, ptr " & Name & ".lowp"
  If (Unit.Nodes(Node).Flags = 1) Then
    'The last element's index fits 64 bits (it was given as one); the sum may wrap on the way, the result not.
    AddLine State, "  " & Name & ".countp = getelementptr i8, ptr " & Name & ".lowp, i64 8"
    AddLine State, "  " & Name & ".count = load i64, ptr " & Name & ".countp"
    AddLine State, "  " & Name & ".end = add i64 " & Name & ".first, " & Name & ".count"
    AddLine State, "  " & Name & ".last = sub i64 " & Name & ".end, 1"
    State.Values(Node) = Name & ".last"
  Else
    State.Values(Node) = Name & ".first"
  End If
End Sub

'Writes LBound, UBound or IsArray (NODE_ARRAY_BOUND): the bound is known when the program is compiled; with a dimension
'worked out when it runs, that dimension's bound is chosen, and a dimension the array does not have is error 9
'(Prefix.bounds).
Private Sub EmitArrayBound(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim DimNode As Long
  Dim Bound As Long
  Dim Dimension As Long
  Dim Wanted As String
  Dim Result As String
  Dim Carry As String

  If (Unit.Nodes(Node).Flags = 2) Then
    'IsArray of a whole array: True (the array a Function gives is worked out before, as its argument).
    State.Values(Node) = "-1"
    Exit Sub
  End If
  DimNode = Unit.Nodes(Node).Extra
  If (Unit.Nodes(DimNode).Bounds = DYNAMIC_BOUNDS) Then
    EmitDynamicBound Unit, State, Node, DimNode, Prefix
    Exit Sub
  End If
  Bound = Unit.Nodes(DimNode).Bounds
  If (Unit.Nodes(Node).Flags = 1) Then Bound = Unit.Nodes(Bound).NextSibling
  If (Unit.Nodes(Node).LastChild = Unit.Nodes(Node).FirstChild) Then
    State.Values(Node) = WholeToDecimal(Unit.Nodes(Bound).Value)
    Exit Sub
  End If
  Name = NewTemp(State)
  Wanted = State.Values(Unit.Nodes(Node).LastChild)
  Carry = CarryOf(Unit, Unit.Nodes(Node).LastChild)
  Result = "0"
  Do While (Bound <> 0)
    Dimension = (Dimension + 1)
    AddLine State, "  " & Name & ".is" & CStr(Dimension) & " = icmp eq " & Carry & " " & Wanted & ", " & CStr(Dimension)
    AddLine State, "  " & Name & ".v" & CStr(Dimension) & " = select i1 " & Name & ".is" & CStr(Dimension) & ", i64 " & _
      WholeToDecimal(Unit.Nodes(Bound).Value) & ", i64 " & Result
    Result = Name & ".v" & CStr(Dimension)
    Bound = Unit.Nodes(Bound).NextSibling
    If (Bound <> 0) Then Bound = Unit.Nodes(Bound).NextSibling
  Loop
  AddLine State, "  " & Name & ".low = icmp sge " & Carry & " " & Wanted & ", 1"
  AddLine State, "  " & Name & ".high = icmp sle " & Carry & " " & Wanted & ", " & CStr(Dimension)
  AddLine State, "  " & Name & ".in = and i1 " & Name & ".low, " & Name & ".high"
  AddLine State, "  br i1 " & Name & ".in, label %" & Mid$(Name, 2) & ".ok, label %" & Prefix & ".bounds"
  AddLine State, Mid$(Name, 2) & ".ok:"
  State.Values(Node) = Result
End Sub

'Writes + - or * of Singles or Doubles (Operation: fadd, fsub or fmul; the node's Numeric says which type).
'A result too large for its type is error 6 (VB6).
Private Sub EmitFloatArithmetic(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Operation As String, ByVal Prefix As String)
  Dim Name As String
  Dim Kind As String

  Kind = IRType(Unit.Nodes(Node).Numeric)
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = " & Operation & " " & Kind & " " & State.Values(Unit.Nodes(Node).FirstChild) & ", " & State.Values(Unit.Nodes(Node).LastChild)
  EmitFiniteCheck State, Name, Kind, Prefix
  State.Values(Node) = Name
End Sub

'Writes a / b of Singles or Doubles: b = 0 is error 11, and 0 / 0 error 6 (VB6, measured 2026-12-10); a result
'too large for its type is error 6.
Private Sub EmitFloatDivide(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Kind As String
  Dim Divisor As String

  Kind = IRType(Unit.Nodes(Node).Numeric)
  Name = NewTemp(State)
  Divisor = State.Values(Unit.Nodes(Node).LastChild)
  AddLine State, "  " & Name & ".byzero = fcmp oeq " & Kind & " " & Divisor & ", 0.0"
  AddLine State, "  br i1 " & Name & ".byzero, label %" & Mid$(Name, 2) & ".zero, label %" & Mid$(Name, 2) & ".divide"
  AddLine State, Mid$(Name, 2) & ".zero:"
  AddLine State, "  " & Name & ".nothing = fcmp oeq " & Kind & " " & State.Values(Unit.Nodes(Node).FirstChild) & ", 0.0"
  AddLine State, "  br i1 " & Name & ".nothing, label %" & Prefix & ".overflow, label %" & Prefix & ".zero"
  AddLine State, Mid$(Name, 2) & ".divide:"
  AddLine State, "  " & Name & " = fdiv " & Kind & " " & State.Values(Unit.Nodes(Node).FirstChild) & ", " & Divisor
  EmitFiniteCheck State, Name, Kind, Prefix
  State.Values(Node) = Name
End Sub

'Writes a ^ b (two Doubles; the checks made them so): a call of the library's Power (std-lib\Math.bas), which
'raises the errors of VB6's ^ itself (5 and 6).
Private Sub EmitPower(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Procedure As Long
  Dim Temp As String

  Procedure = FindLibraryProcedure(Unit, "math", "power")
  Temp = NewTemp(State)
  EmitStackCheck Unit, State, Procedure, Temp, Prefix, LIBRARY_STACK
  AddLine State, "  " & Temp & " = notail call double " & CalledName(Unit, State, Procedure, False) & "(ptr %ctx, double " & _
    State.Values(Unit.Nodes(Node).FirstChild) & ", double " & State.Values(Unit.Nodes(Node).LastChild) & ")"
  EmitRaisedCheck State, Temp, Prefix, ""
  State.Values(Node) = Temp
End Sub

'Goes on when a Single or Double (Value, of IR type Kind: float or double) is finite; an infinite one, or one
'that is not a number, is error 6 (jumps to the statement's overflow exit).
Private Sub EmitFiniteCheck(State As EmitState, ByVal Value As String, ByVal Kind As String, ByVal Prefix As String)
  Dim Suffix As String

  If (Kind = "float") Then Suffix = "f32" Else Suffix = "f64"
  AddLine State, "  " & Value & ".size = call " & Kind & " @llvm.fabs." & Suffix & "(" & Kind & " " & Value & ")"
  AddLine State, "  " & Value & ".infinite = fcmp ueq " & Kind & " " & Value & ".size, 0x7FF0000000000000"
  AddLine State, "  br i1 " & Value & ".infinite, label %" & Prefix & ".overflow, label %" & Mid$(Value, 2) & ".finite"
  AddLine State, Mid$(Value, 2) & ".finite:"
End Sub

'Converts the value of an expression node from the kind of number it gives (Numeric) to the kind its user needs
'(Wanted, modUnit), and makes that its value. A whole number becomes a Single or Double through 64 bits (error 6
'when it does not fit a LongLong); a Single becomes a Double; a Double becomes a Single (error 6 when it is too
'large for one; VB6 stores infinity); a Single or Double becomes -1 or 0 for a Boolean (0 only for 0), or a
'whole number rounded half to even, as VB6 rounds (error 6 when that does not fit a LongLong). A Long128 converts
'both ways through @ube.long128.todouble and .fromdouble (error 6 beyond a Long128), never through LLVM's 128-bit
'conversions: LLVM makes those calls of a C library, which programs do not have. Rounding adds and takes
'away 2^52, which the processor rounds half to even (roundeven is a library call on older processors too). A Date
'converts as the Double it is; a value becomes a Date as a Double, and error 6 when that is not a date.
Private Sub EmitConvert(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Value As String
  Dim Numeric As Long
  Dim Wanted As Long
  Dim Target As Long

  Numeric = Unit.Nodes(Node).Numeric
  Wanted = Unit.Nodes(Node).Wanted
  Value = State.Values(Node)
  Name = NewTemp(State)
  'A Date is a Double; one is made of a Double and then checked against the range of dates.
  If (Numeric = TYPE_DATE) Then Numeric = TYPE_DOUBLE
  Target = Wanted
  If (Target = TYPE_DATE) Then Target = TYPE_DOUBLE
  If (Numeric = Target) Then
    Name = Value
  ElseIf ((Numeric = TYPE_CURRENCY) Or (Target = TYPE_CURRENCY)) Then
    EmitCurrencyConvert State, Name, Value, OwnCarry(Unit, Node), Numeric, Target, Prefix
  ElseIf (Numeric = TYPE_LONG128) Then
    If (Target = TYPE_SINGLE) Then
      AddLine State, "  " & Name & ".double = call double @ube.long128.todouble(i128 " & Value & ")"
      AddLine State, "  " & Name & " = fptrunc double " & Name & ".double to float"
    Else
      AddLine State, "  " & Name & " = call double @ube.long128.todouble(i128 " & Value & ")"
    End If
  ElseIf Not IsFloatType(Numeric) Then
    'A whole number other than a Long128: carried in 64 bits, so it fits a LongLong.
    AddLine State, "  " & Name & " = sitofp i64 " & Value & " to " & IRType(Target)
  ElseIf (Target = TYPE_DOUBLE) Then
    AddLine State, "  " & Name & " = fpext float " & Value & " to double"
  ElseIf (Target = TYPE_SINGLE) Then
    AddLine State, "  " & Name & " = fptrunc double " & Value & " to float"
    EmitFiniteCheck State, Name, "float", Prefix
  ElseIf (Target = TYPE_BOOLEAN) Then
    AddLine State, "  " & Name & ".true = fcmp une " & IRType(Numeric) & " " & Value & ", 0.0"
    AddLine State, "  " & Name & " = select i1 " & Name & ".true, i64 -1, i64 0"
  Else
    If (Numeric = TYPE_SINGLE) Then
      AddLine State, "  " & Name & ".double = fpext float " & Value & " to double"
      Value = Name & ".double"
    End If
    'At 2^52 and above a Double is whole already.
    AddLine State, "  " & Name & ".size = call double @llvm.fabs.f64(double " & Value & ")"
    AddLine State, "  " & Name & ".large = fcmp oge double " & Name & ".size, 0x4330000000000000"
    AddLine State, "  " & Name & ".up = fadd double " & Name & ".size, 0x4330000000000000"
    AddLine State, "  " & Name & ".even = fsub double " & Name & ".up, 0x4330000000000000"
    AddLine State, "  " & Name & ".signed = call double @llvm.copysign.f64(double " & Name & ".even, double " & Value & ")"
    AddLine State, "  " & Name & ".rounded = select i1 " & Name & ".large, double " & Value & ", double " & Name & ".signed"
    If (Target = TYPE_LONG128) Then
      'From -2^127 to below 2^127 (not a number fails both).
      AddLine State, "  " & Name & ".low = fcmp oge double " & Name & ".rounded, 0xC7E0000000000000"
      AddLine State, "  " & Name & ".high = fcmp olt double " & Name & ".rounded, 0x47E0000000000000"
    Else
      'From -2^63 to below 2^63 (not a number fails both).
      AddLine State, "  " & Name & ".low = fcmp oge double " & Name & ".rounded, 0xC3E0000000000000"
      AddLine State, "  " & Name & ".high = fcmp olt double " & Name & ".rounded, 0x43E0000000000000"
    End If
    AddLine State, "  " & Name & ".fits = and i1 " & Name & ".low, " & Name & ".high"
    AddLine State, "  br i1 " & Name & ".fits, label %" & Mid$(Name, 2) & ".convert, label %" & Prefix & ".overflow"
    AddLine State, Mid$(Name, 2) & ".convert:"
    If (Target = TYPE_LONG128) Then
      AddLine State, "  " & Name & " = call i128 @ube.long128.fromdouble(double " & Name & ".rounded)"
    Else
      AddLine State, "  " & Name & " = fptosi double " & Name & ".rounded to i64"
    End If
  End If
  If (Wanted = TYPE_DATE) Then EmitDateFits State, Name, Prefix
  State.Values(Node) = Name
End Sub

'Writes EmitConvert's conversions to and from a Currency (an i64 holding its whole number of 1/10000ths), making
'Name of Value (a whole number carried as Carry): a whole number becomes 10000 times itself (error 6 beyond
'922337203685477); a Single or Double its exact value rounded half to even to 1/10000ths (error 6 when that does
'not fit, also for infinity; VB6, measured 2026-12-11: 0.00015 is 0.0001, the Double just below the half); a
'Currency becomes a whole number rounded half to even (2.5 is 2; a Long128 sign-extended), a Double or Single
'its value divided by 10000 (exact up to 2^53/10000), or -1 or 0 for a Boolean.
Private Sub EmitCurrencyConvert(State As EmitState, ByVal Name As String, ByVal Value As String, ByVal Carry As String, ByVal Numeric As Long, ByVal Wanted As Long, ByVal Prefix As String)
  If (Wanted = TYPE_CURRENCY) Then
    If IsFloatType(Numeric) Then
      If (Numeric = TYPE_SINGLE) Then
        AddLine State, "  " & Name & ".double = fpext float " & Value & " to double"
        Value = Name & ".double"
      End If
      AddLine State, "  " & Name & ".pair = call {i64, i1} @ube.currency.fromdouble(double " & Value & ")"
      AddLine State, "  " & Name & ".overflow = extractvalue {i64, i1} " & Name & ".pair, 1"
      AddLine State, "  br i1 " & Name & ".overflow, label %" & Prefix & ".overflow, label %" & Mid$(Name, 2) & ".fine"
      AddLine State, Mid$(Name, 2) & ".fine:"
      AddLine State, "  " & Name & " = extractvalue {i64, i1} " & Name & ".pair, 0"
    Else
      AddLine State, "  " & Name & ".low = icmp sge " & Carry & " " & Value & ", -922337203685477"
      AddLine State, "  " & Name & ".high = icmp sle " & Carry & " " & Value & ", 922337203685477"
      AddLine State, "  " & Name & ".fits = and i1 " & Name & ".low, " & Name & ".high"
      AddLine State, "  br i1 " & Name & ".fits, label %" & Mid$(Name, 2) & ".convert, label %" & Prefix & ".overflow"
      AddLine State, Mid$(Name, 2) & ".convert:"
      EmitCutTo State, Name & ".whole", Value, Carry, 64
      AddLine State, "  " & Name & " = mul i64 " & Name & ".whole, 10000"
    End If
    Exit Sub
  End If
  AddLine State, "  " & Name & ".raw = bitcast i64 " & Value & " to i64"
  If IsFloatType(Wanted) Then
    AddLine State, "  " & Name & ".units = sitofp i64 " & Name & ".raw to double"
    If (Wanted = TYPE_SINGLE) Then
      AddLine State, "  " & Name & ".double = fdiv double " & Name & ".units, 10000.0"
      AddLine State, "  " & Name & " = fptrunc double " & Name & ".double to float"
    Else
      AddLine State, "  " & Name & " = fdiv double " & Name & ".units, 10000.0"
    End If
  ElseIf (Wanted = TYPE_BOOLEAN) Then
    AddLine State, "  " & Name & ".true = icmp ne i64 " & Name & ".raw, 0"
    AddLine State, "  " & Name & " = select i1 " & Name & ".true, i64 -1, i64 0"
  ElseIf (Wanted = TYPE_LONG128) Then
    AddLine State, "  " & Name & ".whole = call i64 @ube.currency.round(i64 " & Name & ".raw)"
    AddLine State, "  " & Name & " = sext i64 " & Name & ".whole to i128"
  Else
    AddLine State, "  " & Name & " = call i64 @ube.currency.round(i64 " & Name & ".raw)"
  End If
End Sub

'Checks that a Currency just worked out (Value, an i64) fits a Currency; error 6 otherwise (jumps to the
'statement's overflow exit). Its 64 bits are a Currency's range, so the test is true (EmitFitsTest).
Private Sub EmitCurrencyFits(State As EmitState, ByVal Value As String, ByVal Prefix As String)
  AddLine State, "  br i1 " & EmitFitsTest(State, Value, Value, "i64", TYPE_CURRENCY) & ", label %" & Mid$(Value, 2) & ".currency, label %" & Prefix & ".overflow"
  AddLine State, Mid$(Value, 2) & ".currency:"
End Sub

'Checks that a Date just worked out (Value, a double) is a date: above -657435 (the year 100) and below 2958466
'(after the year 9999); error 6 otherwise (jumps to the statement's overflow exit; VB6, measured 2026-12-11).
Private Sub EmitDateFits(State As EmitState, ByVal Value As String, ByVal Prefix As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".low = fcmp ogt double " & Value & ", -657435.0"
  AddLine State, "  " & Name & ".high = fcmp olt double " & Value & ", 2958466.0"
  AddLine State, "  " & Name & ".fits = and i1 " & Name & ".low, " & Name & ".high"
  AddLine State, "  br i1 " & Name & ".fits, label %" & Mid$(Name, 2) & ".date, label %" & Prefix & ".overflow"
  AddLine State, Mid$(Name, 2) & ".date:"
End Sub

'Writes the product of two Currencies (each an i64): @ube.currency.multiply works it out exactly (in 128 bits)
'and rounds it half to even to 1/10000ths (VB6, measured 2026-12-11: 1.0001 * 1.0001 is 1.0002); one too large is
'error 6.
Private Sub EmitCurrencyMultiply(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim LeftValue As String
  Dim RightValue As String

  LeftValue = ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, "i128")
  RightValue = ValueAs(Unit, State, Unit.Nodes(Node).LastChild, "i128")
  Name = NewTemp(State)
  AddLine State, "  " & Name & ".pair = call {i64, i1} @ube.currency.multiply(i128 " & LeftValue & ", i128 " & RightValue & ")"
  AddLine State, "  " & Name & ".overflow = extractvalue {i64, i1} " & Name & ".pair, 1"
  AddLine State, "  br i1 " & Name & ".overflow, label %" & Prefix & ".overflow, label %" & Mid$(Name, 2) & ".fine"
  AddLine State, Mid$(Name, 2) & ".fine:"
  AddLine State, "  " & Name & " = extractvalue {i64, i1} " & Name & ".pair, 0"
  State.Values(Node) = Name
End Sub

'Writes a \ or Mod: division by 0 jumps to the statement's exit Prefix.zero (error 11), a quotient that does
'not fit 64 bits (128 for a Long128) to Prefix.overflow (error 6). The work is done by UBE's own routines
'@ube.divide and @ube.divide128, so no C library is needed; a divisor written out as a number other than 0 and -1
'(X Mod 7) gets the processor's division in place, the very instructions @ube.divide runs for it, so LLVM works
'out constant values through it early (a call it can only see into later, which made long procedures slow:
'measured 2026-12-16, 2000 X Mod 7 tests 15.3 s -> 1.7 s in clang). Sets the node's IR value to the quotient
'(\) or the remainder (Mod).
Private Sub EmitDivision(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Dividend As String
  Dim Divisor As String
  Dim Routine As String
  Dim Carry As String
  Dim Result As String

  Carry = OwnCarry(Unit, Node)
  Result = "{" & Carry & ", " & Carry & ", i1}"
  Name = NewTemp(State)
  Dividend = ValueAs(Unit, State, Unit.Nodes(Node).FirstChild, Carry)
  Divisor = ValueAs(Unit, State, Unit.Nodes(Node).LastChild, Carry)
  AddLine State, "  " & Name & ".byzero = icmp eq " & Carry & " " & Divisor & ", 0"
  AddLine State, "  br i1 " & Name & ".byzero, label %" & Prefix & ".zero, label %" & Mid$(Name, 2) & ".divide"
  AddLine State, Mid$(Name, 2) & ".divide:"
  If ((Carry = "i64") And IsPlainDivisor(Divisor)) Then
    'Neither 0 nor -1: the quotient always fits, so there is no overflow to check.
    If (Unit.Nodes(Node).Kind = NODE_MOD) Then
      AddLine State, "  " & Name & " = srem i64 " & Dividend & ", " & Divisor
    Else
      AddLine State, "  " & Name & " = sdiv i64 " & Dividend & ", " & Divisor
    End If
    State.Values(Node) = Name
    Exit Sub
  End If
  State.UsesDivide = True
  If (Carry = "i128") Then Routine = "@ube.divide128" Else Routine = "@ube.divide"
  AddLine State, "  " & Name & ".all = call " & Result & " " & Routine & "(" & Carry & " " & Dividend & ", " & Carry & " " & Divisor & ")"
  If (Unit.Nodes(Node).Kind = NODE_MOD) Then
    'The remainder always fits, also for the smallest value Mod -1 (0).
    AddLine State, "  " & Name & " = extractvalue " & Result & " " & Name & ".all, 1"
  Else
    AddLine State, "  " & Name & " = extractvalue " & Result & " " & Name & ".all, 0"
    AddLine State, "  " & Name & ".overflow = extractvalue " & Result & " " & Name & ".all, 2"
    AddLine State, "  br i1 " & Name & ".overflow, label %" & Prefix & ".overflow, label %" & Mid$(Name, 2) & ".fine"
    AddLine State, Mid$(Name, 2) & ".fine:"
  End If
  State.Values(Node) = Name
End Sub

'Tells whether a divisor's IR value is a whole number written out (a constant), other than 0 and -1, of at
'most 18 digits (so it fits 64 bits): one that cannot fail and that the processor's 64-bit division takes.
Private Function IsPlainDivisor(ByVal Value As String) As Boolean
  Dim Index As Long
  Dim Start As Long
  Dim Character As String
  Dim Significant As Long

  Start = 1
  If (Left$(Value, 1) = "-") Then Start = 2
  If (Len(Value) < Start) Then Exit Function
  For Index = Start To Len(Value)
    Character = Mid$(Value, Index, 1)
    If ((Character < "0") Or (Character > "9")) Then Exit Function
    If ((Significant = 0) And (Character <> "0")) Then Significant = Index
  Next Index
  'Significant: where the digits after any leading zeros start; 0 when the value is 0.
  If (Significant = 0) Then Exit Function
  If ((Len(Value) - Significant) > 17) Then Exit Function
  If ((Start = 2) And (Mid$(Value, Significant) = "1")) Then Exit Function
  IsPlainDivisor = True
End Function

'Writes @ube.divide(a, b), which returns a \ b (cut toward 0), a Mod b (with the sign of a) and whether the
'quotient overflows: only the smallest LongLong \ -1, as whole numbers fit 64 bits on the way too (owner,
'2026-12-14: "accept 64bit as the limit"). b is never 0. The values are i64; the work is the processor's 64-bit
'division.
Private Sub EmitDivideRoutine(State As EmitState)
  Const RESULT As String = "{i64, i64, i1}"

  AddLine State, ""
  AddLine State, "define internal " & RESULT & " @ube.divide(i64 %a, i64 %b) {"
  AddLine State, "entry:"
  AddLine State, "  %byminusone = icmp eq i64 %b, -1"
  AddLine State, "  br i1 %byminusone, label %negate, label %divide"
  AddLine State, "negate:"
  AddLine State, "  %negated = call {i64, i1} @llvm.ssub.with.overflow.i64(i64 0, i64 %a)"
  AddLine State, "  %negated.value = extractvalue {i64, i1} %negated, 0"
  AddLine State, "  %negated.overflow = extractvalue {i64, i1} %negated, 1"
  AddLine State, "  %negated.1 = insertvalue " & RESULT & " undef, i64 %negated.value, 0"
  AddLine State, "  %negated.2 = insertvalue " & RESULT & " %negated.1, i64 0, 1"
  AddLine State, "  %negated.3 = insertvalue " & RESULT & " %negated.2, i1 %negated.overflow, 2"
  AddLine State, "  ret " & RESULT & " %negated.3"
  AddLine State, "divide:"
  AddLine State, "  %q = sdiv i64 %a, %b"
  AddLine State, "  %r = srem i64 %a, %b"
  AddLine State, "  %all.1 = insertvalue " & RESULT & " undef, i64 %q, 0"
  AddLine State, "  %all.2 = insertvalue " & RESULT & " %all.1, i64 %r, 1"
  AddLine State, "  %all.3 = insertvalue " & RESULT & " %all.2, i1 false, 2"
  AddLine State, "  ret " & RESULT & " %all.3"
  AddLine State, "}"
End Sub

'Writes @ube.divide128(a, b), the \ and Mod of a Long128: a \ b (cut toward 0), a Mod b (with the sign of a)
'and whether the quotient overflows (only the smallest Long128 \ -1). b is never 0. Values that fit 64 bits use
'the processor's division; larger ones work on the sizes, signed afterwards (LLVM's own 128-bit division is a call
'of a C library, which programs do not have): a dividend below the divisor gives 0, a divisor below 2^32 four
'64-bit divisions of the dividend's 32-bit limbs, a larger one a long division from the dividend's highest bit
'(0.0.272: 128 steps took about 450 ns, which made Decimal arithmetic slow).
Private Sub EmitDivide128Routine(State As EmitState)
  Const RESULT As String = "{i128, i128, i1}"

  AddLine State, ""
  AddLine State, "define internal " & RESULT & " @ube.divide128(i128 %a, i128 %b) {"
  AddLine State, "entry:"
  AddLine State, "  %byminusone = icmp eq i128 %b, -1"
  AddLine State, "  br i1 %byminusone, label %negate, label %choose"
  AddLine State, "negate:"
  AddLine State, "  %negated = call {i128, i1} @llvm.ssub.with.overflow.i128(i128 0, i128 %a)"
  AddLine State, "  %negated.value = extractvalue {i128, i1} %negated, 0"
  AddLine State, "  %negated.overflow = extractvalue {i128, i1} %negated, 1"
  AddLine State, "  %negated.1 = insertvalue " & RESULT & " undef, i128 %negated.value, 0"
  AddLine State, "  %negated.2 = insertvalue " & RESULT & " %negated.1, i128 0, 1"
  AddLine State, "  %negated.3 = insertvalue " & RESULT & " %negated.2, i1 %negated.overflow, 2"
  AddLine State, "  ret " & RESULT & " %negated.3"
  AddLine State, "choose:"
  AddLine State, "  %a.small = trunc i128 %a to i64"
  AddLine State, "  %a.back = sext i64 %a.small to i128"
  AddLine State, "  %a.fits = icmp eq i128 %a.back, %a"
  AddLine State, "  %b.small = trunc i128 %b to i64"
  AddLine State, "  %b.back = sext i64 %b.small to i128"
  AddLine State, "  %b.fits = icmp eq i128 %b.back, %b"
  AddLine State, "  %both.fit = and i1 %a.fits, %b.fits"
  AddLine State, "  br i1 %both.fit, label %fast, label %slow"
  AddLine State, "fast:"
  AddLine State, "  %fast.q = sdiv i64 %a.small, %b.small"
  AddLine State, "  %fast.r = srem i64 %a.small, %b.small"
  AddLine State, "  %fast.qw = sext i64 %fast.q to i128"
  AddLine State, "  %fast.rw = sext i64 %fast.r to i128"
  AddLine State, "  %fast.1 = insertvalue " & RESULT & " undef, i128 %fast.qw, 0"
  AddLine State, "  %fast.2 = insertvalue " & RESULT & " %fast.1, i128 %fast.rw, 1"
  AddLine State, "  %fast.3 = insertvalue " & RESULT & " %fast.2, i1 false, 2"
  AddLine State, "  ret " & RESULT & " %fast.3"
  AddLine State, "slow:"
  AddLine State, "  %a.negative = icmp slt i128 %a, 0"
  AddLine State, "  %b.negative = icmp slt i128 %b, 0"
  AddLine State, "  %a.minus = sub i128 0, %a"
  AddLine State, "  %b.minus = sub i128 0, %b"
  AddLine State, "  %a.size = select i1 %a.negative, i128 %a.minus, i128 %a"
  AddLine State, "  %b.size = select i1 %b.negative, i128 %b.minus, i128 %b"
  'A dividend smaller than the divisor: quotient 0, remainder the dividend.
  AddLine State, "  %smaller = icmp ult i128 %a.size, %b.size"
  AddLine State, "  br i1 %smaller, label %signs, label %wide"
  AddLine State, "wide:"
  AddLine State, "  %b.narrow = icmp ult i128 %b.size, 4294967296"
  AddLine State, "  br i1 %b.narrow, label %limbs, label %long"
  'A divisor below 2^32 (10^9, 10, ...): the dividend's four 32-bit limbs in turn, each a division of 64 bits.
  AddLine State, "limbs:"
  AddLine State, "  %d = trunc i128 %b.size to i64"
  AddLine State, "  %l3.s = lshr i128 %a.size, 96"
  AddLine State, "  %l3 = trunc i128 %l3.s to i64"
  AddLine State, "  %l2.s = lshr i128 %a.size, 64"
  AddLine State, "  %l2.t = trunc i128 %l2.s to i64"
  AddLine State, "  %l2 = and i64 %l2.t, 4294967295"
  AddLine State, "  %l1.s = lshr i128 %a.size, 32"
  AddLine State, "  %l1.t = trunc i128 %l1.s to i64"
  AddLine State, "  %l1 = and i64 %l1.t, 4294967295"
  AddLine State, "  %l0.t = trunc i128 %a.size to i64"
  AddLine State, "  %l0 = and i64 %l0.t, 4294967295"
  AddLine State, "  %q3 = udiv i64 %l3, %d"
  AddLine State, "  %r3 = urem i64 %l3, %d"
  AddLine State, "  %c2.h = shl i64 %r3, 32"
  AddLine State, "  %c2 = or i64 %c2.h, %l2"
  AddLine State, "  %q2 = udiv i64 %c2, %d"
  AddLine State, "  %r2 = urem i64 %c2, %d"
  AddLine State, "  %c1.h = shl i64 %r2, 32"
  AddLine State, "  %c1 = or i64 %c1.h, %l1"
  AddLine State, "  %q1 = udiv i64 %c1, %d"
  AddLine State, "  %r1 = urem i64 %c1, %d"
  AddLine State, "  %c0.h = shl i64 %r1, 32"
  AddLine State, "  %c0 = or i64 %c0.h, %l0"
  AddLine State, "  %q0 = udiv i64 %c0, %d"
  AddLine State, "  %r0 = urem i64 %c0, %d"
  AddLine State, "  %q3.w = zext i64 %q3 to i128"
  AddLine State, "  %q3.p = shl i128 %q3.w, 96"
  AddLine State, "  %q2.w = zext i64 %q2 to i128"
  AddLine State, "  %q2.p = shl i128 %q2.w, 64"
  AddLine State, "  %q1.w = zext i64 %q1 to i128"
  AddLine State, "  %q1.p = shl i128 %q1.w, 32"
  AddLine State, "  %q0.w = zext i64 %q0 to i128"
  AddLine State, "  %q.32 = or i128 %q3.p, %q2.p"
  AddLine State, "  %q.10 = or i128 %q1.p, %q0.w"
  AddLine State, "  %q.limbs = or i128 %q.32, %q.10"
  AddLine State, "  %r.limbs = zext i64 %r0 to i128"
  AddLine State, "  br label %signs"
  'A larger divisor: a long division on the sizes, from the dividend's highest bit that is set.
  AddLine State, "long:"
  AddLine State, "  %lz = call i128 @llvm.ctlz.i128(i128 %a.size, i1 true)"
  AddLine State, "  %lz.32 = trunc i128 %lz to i32"
  AddLine State, "  %start = sub i32 127, %lz.32"
  AddLine State, "  br label %step"
  AddLine State, "step:"
  AddLine State, "  %bit = phi i32 [%start, %long], [%bit.next, %step]"
  AddLine State, "  %q = phi i128 [0, %long], [%q.next, %step]"
  AddLine State, "  %r = phi i128 [0, %long], [%r.next, %step]"
  AddLine State, "  %bit.wide = zext i32 %bit to i128"
  AddLine State, "  %a.shifted = lshr i128 %a.size, %bit.wide"
  AddLine State, "  %a.bit = and i128 %a.shifted, 1"
  AddLine State, "  %r.shifted = shl i128 %r, 1"
  AddLine State, "  %r.with = or i128 %r.shifted, %a.bit"
  AddLine State, "  %r.enough = icmp uge i128 %r.with, %b.size"
  AddLine State, "  %r.less = sub i128 %r.with, %b.size"
  AddLine State, "  %r.next = select i1 %r.enough, i128 %r.less, i128 %r.with"
  AddLine State, "  %q.one = zext i1 %r.enough to i128"
  AddLine State, "  %q.bit = shl i128 %q.one, %bit.wide"
  AddLine State, "  %q.next = or i128 %q, %q.bit"
  AddLine State, "  %bit.next = sub i32 %bit, 1"
  AddLine State, "  %bit.done = icmp eq i32 %bit, 0"
  AddLine State, "  br i1 %bit.done, label %signs, label %step"
  AddLine State, "signs:"
  AddLine State, "  %q.all = phi i128 [0, %slow], [%q.limbs, %limbs], [%q.next, %step]"
  AddLine State, "  %r.all = phi i128 [%a.size, %slow], [%r.limbs, %limbs], [%r.next, %step]"
  AddLine State, "  %q.flip = xor i1 %a.negative, %b.negative"
  AddLine State, "  %q.minus = sub i128 0, %q.all"
  AddLine State, "  %q.signed = select i1 %q.flip, i128 %q.minus, i128 %q.all"
  AddLine State, "  %r.minus = sub i128 0, %r.all"
  AddLine State, "  %r.signed = select i1 %a.negative, i128 %r.minus, i128 %r.all"
  AddLine State, "  %slow.1 = insertvalue " & RESULT & " undef, i128 %q.signed, 0"
  AddLine State, "  %slow.2 = insertvalue " & RESULT & " %slow.1, i128 %r.signed, 1"
  AddLine State, "  %slow.3 = insertvalue " & RESULT & " %slow.2, i1 false, 2"
  AddLine State, "  ret " & RESULT & " %slow.3"
  AddLine State, "}"
End Sub

'Loads the variable a name node refers to and widens it to 128 bits (Byte has no sign).
Private Sub EmitLoad(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Name As String
  Dim TypeCode As Long

  If (Unit.Nodes(Node).Member = 0) Then
    State.Values(Node) = LoadVariable(Unit, State, Unit.Nodes(Node).Link)
    Exit Sub
  End If
  'A member of a record.
  TypeCode = ReferenceType(Unit, Node)
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = load " & IRType(TypeCode) & ", ptr " & ReferenceAddress(Unit, State, Node)
  State.Values(Node) = Widened(State, Name, TypeCode)
End Sub

'Writes the members after a call (Make(7).A.L): the place in the record the call returned. A record member's
'value is its address; any other is loaded and widened to 128 bits.
Private Sub EmitCallMember(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Name As String

  Name = NewTemp(State)
  If IsRecordObjectField(Unit, Node) Then
    'As a target it is found when the value is ready (RefindTarget), as a field after an element is.
    If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
      State.Values(Node) = ""
      Exit Sub
    End If
    EmitRecordObjectFieldPlace Unit, State, Node, Name, Prefix
  Else
    AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & State.Values(Unit.Nodes(Node).FirstChild) & ", i64 " & CStr(Unit.Nodes(Node).Offset)
  End If
  EmitMemberValue Unit, State, Node, Top, Name, Prefix
End Sub

'Tells whether a node is a field of the object a record member holds, after an element or a call
'(R(1).First.Name, MakePair().First.Name): a NODE_MEMBER without a Holder whose Member is a field's copy, Offset
'the object's place in the record (CheckCallMembers).
Private Function IsRecordObjectField(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_MEMBER) Then Exit Function
  If (Unit.Nodes(Node).Holder <> 0) Then Exit Function
  IsRecordObjectField = IsClassMember(Unit, Unit.Nodes(Node).Member)
End Function

'Writes the place of a field of the object a record member holds (Node: IsRecordObjectField) as Name.p: the
'object is read from its place in the record (the value of the element or call before it, at Offset); Nothing
'fails the statement with error 91 (VB6: Object variable not set).
Private Sub EmitRecordObjectFieldPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Name As String, ByVal Prefix As String)
  AddLine State, "  " & Name & ".ref = getelementptr i8, ptr " & State.Values(Unit.Nodes(Node).FirstChild) & ", i64 " & CStr(Unit.Nodes(Node).Offset)
  'An As New member of the record gets its object here.
  EmitMadeAtUse Unit, State, RecordObjectMember(Unit, ValueRecord(Unit, Unit.Nodes(Node).FirstChild), Unit.Nodes(Node).Offset), Name & ".ref", _
    LockedArray(Unit, Unit.Nodes(Node).FirstChild), "", Prefix
  AddLine State, "  " & Name & ".object = load i64, ptr " & Name & ".ref"
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ".object, 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Prefix & ".unset, label %" & Mid$(Name, 2) & ".set"
  AddLine State, Mid$(Name, 2) & ".set:"
  AddLine State, "  " & Name & ".base = inttoptr i64 " & Name & ".object to ptr"
  AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & Name & ".base, i64 " & CStr(Unit.Nodes(Unit.Nodes(Node).Member).Offset)
End Sub

'Gives a member (Node: a NODE_MEMBER whose Member is its Dim or field copy) whose place is Name.p its value in
'State.Values: a record, an array (whose element follows), a target of an assignment and a member passed
'itself (ByRef, VarPtr) give the place; a String the address of its characters, an object its address (i64s,
'not widened, the object without a reference of its own); a number its value, widened.
Private Sub EmitMemberValue(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Name As String, ByVal Prefix As String)
  Dim TypeCode As Long

  TypeCode = Unit.Nodes(Unit.Nodes(Node).Member).Flags
  'An As New member or field gets its object here, but not where a Set stores into it.
  If ((TypeCode = TYPE_OBJECT) And (Node <> State.SetTarget)) Then
    If (IsHeldField(Unit, Node) Or IsRecordObjectField(Unit, Node)) Then
      'A field of an object (Name.object): the object is kept while the field's object is made.
      EmitMadeAtUse Unit, State, Unit.Nodes(Node).Member, Name & ".p", 0, Name & ".object", Prefix
    Else
      EmitMadeAtUse Unit, State, Unit.Nodes(Node).Member, Name & ".p", LockedArray(Unit, Node), "", Prefix
    End If
  End If
  If ((TypeCode = TYPE_RECORD) Or (Unit.Nodes(Unit.Nodes(Node).Member).Bounds <> 0) Or (Unit.Nodes(Node).Flags = CALL_TARGET) Or _
      IsPassedByReference(Unit, Node, Top)) Then
    State.Values(Node) = Name & ".p"
    Exit Sub
  End If
  If ((TypeCode = TYPE_STRING) Or (TypeCode = TYPE_OBJECT)) Then
    AddLine State, "  " & Name & " = load i64, ptr " & Name & ".p"
    If (TypeCode = TYPE_STRING) Then State.Values(Node) = EmitStringRead(Unit, State, Node, Name, Prefix) Else State.Values(Node) = Name
    Exit Sub
  End If
  AddLine State, "  " & Name & " = load " & IRType(TypeCode) & ", ptr " & Name & ".p"
  State.Values(Node) = Widened(State, Name, TypeCode)
End Sub

'Tells whether a node is a field of the object an expression gives (A(1).Name, Make().Name): a NODE_MEMBER
'with a Holder whose Member is the field's copy (CheckHeldMember).
Private Function IsHeldField(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If (Unit.Nodes(Node).Kind <> NODE_MEMBER) Then Exit Function
  If ((Unit.Nodes(Node).Holder = 0) Or (Unit.Nodes(Node).Member = 0)) Then Exit Function
  IsHeldField = (Unit.Nodes(Unit.Nodes(Node).Member).Kind = NODE_DIM)
End Function

'Writes a field of the object an expression gives (Node: IsHeldField) as a value (EmitMemberValue). As the
'target of an assignment or Set it is found only when the value is ready (RefindTarget), as a variable's
'field is (EmitObjectPlace): the value may let go of the object.
Private Sub EmitHeldField(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Top As Long, ByVal Prefix As String)
  Dim Name As String

  If (Unit.Nodes(Node).Flags = CALL_TARGET) Then
    State.Values(Node) = ""
    Exit Sub
  End If
  Name = NewTemp(State)
  EmitHeldFieldPlace Unit, State, Node, Name, Prefix
  EmitMemberValue Unit, State, Node, Top, Name, Prefix
End Sub

'Writes the place of a field of the object an expression gives (Node: IsHeldField) as Name.p: the object is
'the Holder's value, or read from its place when the Holder is part of an assignment's target; Nothing fails the
'statement with error 91 (VB6: Object variable not set).
Private Sub EmitHeldFieldPlace(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Name As String, ByVal Prefix As String)
  Dim Holder As Long

  Holder = Unit.Nodes(Node).Holder
  If (Unit.Nodes(Holder).Flags = CALL_TARGET) Then
    EmitMadeAtUse Unit, State, ReferencePlaceDim(Unit, Holder), State.Values(Holder), LockedArray(Unit, Holder), "", Prefix
    AddLine State, "  " & Name & ".object = load i64, ptr " & State.Values(Holder)
  Else
    AddLine State, "  " & Name & ".object = add i64 " & State.Values(Holder) & ", 0"
  End If
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ".object, 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Prefix & ".unset, label %" & Mid$(Name, 2) & ".set"
  AddLine State, Mid$(Name, 2) & ".set:"
  AddLine State, "  " & Name & ".base = inttoptr i64 " & Name & ".object to ptr"
  AddLine State, "  " & Name & ".p = getelementptr i8, ptr " & Name & ".base, i64 " & CStr(Unit.Nodes(Unit.Nodes(Node).Member).Offset)
End Sub

'Loads the variable of a Dim node, widened to 128 bits; returns the IR value.
Private Function LoadVariable(Unit As SourceUnit, State As EmitState, ByVal Declaration As Long) As String
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & " = load " & IRType(Unit.Nodes(Declaration).Flags) & ", ptr " & VariableName(Unit, Declaration)
  LoadVariable = Widened(State, Name, Unit.Nodes(Declaration).Flags)
End Function

'Writes the start of a For loop as the statement whose block is Label: works out the start, end and step
'(once, in that order), stores the start in the counter, and enters the loop's head, which goes on while
'the counter has not passed the end. A run-time error in any of the three, or one of them that does not fit
'the counter's type, skips the whole loop and leaves the counter as it was (LANGUAGE.md). Returns the loop's
'first statement.
Private Function EmitForStart(Unit As SourceUnit, State As EmitState, ByVal LoopNode As Long, ByVal Label As String) As Long
  Dim StartNode As Long
  Dim EndNode As Long
  Dim StepNode As Long
  Dim Declaration As Long
  Dim Counter As String
  Dim StartValue As String
  Dim EndValue As String
  Dim StepValue As String
  Dim One As String
  Dim Carry As String

  Declaration = Unit.Nodes(LoopNode).Link
  StartNode = Unit.Nodes(LoopNode).FirstChild
  EndNode = Unit.Nodes(StartNode).NextSibling
  StepNode = Unit.Nodes(EndNode).NextSibling
  If (StepNode <> 0) Then
    If (Unit.Nodes(StepNode).Kind <> NODE_FOR_VALUE) Then StepNode = 0
  End If
  If IsFloatType(Unit.Nodes(Declaration).Flags) Then
    EmitForStart = EmitFloatForStart(Unit, State, Declaration, StartNode, EndNode, StepNode, Label)
    Exit Function
  End If
  'The end and the step live in memory of the procedure, so a GoTo into the loop finds them: the last ones
  'when the loop ran before (VB6, measured 2026-12-09), else end 0 and step 1 (VB6: whatever is in memory). A
  'Currency counter counts in 1/10000ths, so its step 1 is 10000. They are kept in the counter's carry
  '(CarryOfType), each checked to fit the counter's type first.
  If (Unit.Nodes(Declaration).Flags = TYPE_CURRENCY) Then One = "10000" Else One = "1"
  Carry = CarryOfType(Unit.Nodes(Declaration).Flags)
  AddFrame State, 32
  State.EntryAllocas = State.EntryAllocas & vbLf & "  %" & Label & ".endp = alloca " & Carry & vbLf & "  store " & Carry & " 0, ptr %" & Label & ".endp" & _
    vbLf & "  %" & Label & ".stepp = alloca " & Carry & vbLf & "  store " & Carry & " " & One & ", ptr %" & Label & ".stepp"
  StartValue = EmitValue(Unit, State, StartNode, Label & ".start", Label & ".end")
  EndValue = EmitValue(Unit, State, EndNode, Label & ".limit", Label & ".end")
  If (StepNode <> 0) Then
    StepValue = EmitValue(Unit, State, StepNode, Label & ".step", Label & ".end")
    EmitForStart = Unit.Nodes(StepNode).NextSibling
  Else
    StepValue = One
    EmitForStart = Unit.Nodes(EndNode).NextSibling
  End If
  EndValue = EmitCheckFits(State, EndValue, CarryOf(Unit, Unit.Nodes(EndNode).Extra), Carry, Unit.Nodes(Declaration).Flags, Label & ".limitfits", Label & ".end")
  If (StepNode <> 0) Then StepValue = EmitCheckFits(State, StepValue, CarryOf(Unit, Unit.Nodes(StepNode).Extra), Carry, Unit.Nodes(Declaration).Flags, Label & ".stepfits", Label & ".end")
  EmitStore Unit, State, StartValue, CarryOf(Unit, Unit.Nodes(StartNode).Extra), Declaration, Label & ".first", Label & ".end"
  AddLine State, "  store " & Carry & " " & EndValue & ", ptr %" & Label & ".endp"
  AddLine State, "  store " & Carry & " " & StepValue & ", ptr %" & Label & ".stepp"
  AddLine State, "  br label %" & Label & ".head"
  AddLine State, Label & ".head:"
  Counter = LoadVariable(Unit, State, Declaration)
  AddLine State, "  %" & Label & ".limitv = load " & Carry & ", ptr %" & Label & ".endp"
  AddLine State, "  %" & Label & ".stepv = load " & Carry & ", ptr %" & Label & ".stepp"
  AddLine State, "  %" & Label & ".up = icmp sge " & Carry & " %" & Label & ".stepv, 0"
  AddLine State, "  %" & Label & ".below = icmp sle " & Carry & " " & Counter & ", %" & Label & ".limitv"
  AddLine State, "  %" & Label & ".above = icmp sge " & Carry & " " & Counter & ", %" & Label & ".limitv"
  AddLine State, "  %" & Label & ".go = select i1 %" & Label & ".up, i1 %" & Label & ".below, i1 %" & Label & ".above"
  AddLine State, "  br i1 %" & Label & ".go, label %" & Label & ".body, label %" & Label & ".end"
  AddLine State, Label & ".body:"
End Function

'Writes the start of a For loop whose counter (its Dim: Declaration) is a Single or Double, as EmitForStart does
'for a whole number: start, end and step are already of the counter's type (their Wanted), and one too large
'for it is error 6 that skips the loop (VB6 stores infinity). The counter goes on while it has not passed the
'end, compared in its own type (VB6, measured 2026-12-10: a Single counter from 0.1 To 0.3 Step 0.1 runs 3
'times). Returns the loop's first statement.
Private Function EmitFloatForStart(Unit As SourceUnit, State As EmitState, ByVal Declaration As Long, ByVal StartNode As Long, _
    ByVal EndNode As Long, ByVal StepNode As Long, ByVal Label As String) As Long
  Dim Kind As String
  Dim Counter As String
  Dim StartValue As String
  Dim EndValue As String
  Dim StepValue As String

  Kind = IRType(Unit.Nodes(Declaration).Flags)
  AddFrame State, 16
  State.EntryAllocas = State.EntryAllocas & vbLf & "  %" & Label & ".endp = alloca " & Kind & vbLf & "  store " & Kind & " 0.0, ptr %" & Label & ".endp" & _
    vbLf & "  %" & Label & ".stepp = alloca " & Kind & vbLf & "  store " & Kind & " 1.0, ptr %" & Label & ".stepp"
  StartValue = EmitValue(Unit, State, StartNode, Label & ".start", Label & ".end")
  EndValue = EmitValue(Unit, State, EndNode, Label & ".limit", Label & ".end")
  If (StepNode <> 0) Then
    StepValue = EmitValue(Unit, State, StepNode, Label & ".step", Label & ".end")
    EmitFloatForStart = Unit.Nodes(StepNode).NextSibling
  Else
    StepValue = "1.0"
    EmitFloatForStart = Unit.Nodes(EndNode).NextSibling
  End If
  AddLine State, "  store " & Kind & " " & StartValue & ", ptr " & VariableName(Unit, Declaration)
  AddLine State, "  store " & Kind & " " & EndValue & ", ptr %" & Label & ".endp"
  AddLine State, "  store " & Kind & " " & StepValue & ", ptr %" & Label & ".stepp"
  AddLine State, "  br label %" & Label & ".head"
  AddLine State, Label & ".head:"
  Counter = LoadVariable(Unit, State, Declaration)
  AddLine State, "  %" & Label & ".limitv = load " & Kind & ", ptr %" & Label & ".endp"
  AddLine State, "  %" & Label & ".stepv = load " & Kind & ", ptr %" & Label & ".stepp"
  AddLine State, "  %" & Label & ".up = fcmp oge " & Kind & " %" & Label & ".stepv, 0.0"
  AddLine State, "  %" & Label & ".below = fcmp ole " & Kind & " " & Counter & ", %" & Label & ".limitv"
  AddLine State, "  %" & Label & ".above = fcmp oge " & Kind & " " & Counter & ", %" & Label & ".limitv"
  AddLine State, "  %" & Label & ".go = select i1 %" & Label & ".up, i1 %" & Label & ".below, i1 %" & Label & ".above"
  AddLine State, "  br i1 %" & Label & ".go, label %" & Label & ".body, label %" & Label & ".end"
  AddLine State, Label & ".body:"
End Function

'Writes the Next of a For loop: adds the step to the counter and goes back to the head. A counter that
'would not fit its type is error 6 and leaves the loop; the counter keeps its last value (as in VB6 for a
'whole number; VB6 stores infinity in a Single or Double, UBE keeps the last value as any store does).
Private Sub EmitForNext(Unit As SourceUnit, State As EmitState, ByVal LoopNode As Long, ByVal Label As String)
  Dim Counter As String
  Dim Kind As String
  Dim Carry As String

  AddLine State, "  br label %" & Label & ".nextstart"
  AddLine State, Label & ".nextstart:"
  State.RetryLabel = Label & ".nextstart"
  Counter = LoadVariable(Unit, State, Unit.Nodes(LoopNode).Link)
  If IsFloatType(Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags) Then
    Kind = IRType(Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags)
    AddLine State, "  %" & Label & ".nextstep = load " & Kind & ", ptr %" & Label & ".stepp"
    AddLine State, "  %" & Label & ".next = fadd " & Kind & " " & Counter & ", %" & Label & ".nextstep"
    EmitFiniteCheck State, "%" & Label & ".next", Kind, Label & ".count"
    AddLine State, "  store " & Kind & " %" & Label & ".next, ptr " & VariableName(Unit, Unit.Nodes(LoopNode).Link)
    AddLine State, "  br label %" & Label & ".head"
    AddLine State, Label & ".count.overflow:"
    EmitSetError State, ERROR_OVERFLOW
    EmitErrorJump State, NewSite(State, Label & ".end"), Label & ".end"
    Exit Sub
  End If
  Carry = CarryOfType(Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags)
  AddLine State, "  %" & Label & ".nextstep = load " & Carry & ", ptr %" & Label & ".stepp"
  If (CarryBits(Carry) = TypeBits(Unit.Nodes(Unit.Nodes(LoopNode).Link).Flags)) Then
    'A LongLong, Currency or Long128 fills its carry, so the overflow of the add itself is error 6 (EmitStore's
    'overflow exit); a narrower counter and step cannot overflow it.
    AddLine State, "  %" & Label & ".nextpair = call {" & Carry & ", i1} @llvm.sadd.with.overflow." & Carry & "(" & Carry & " " & Counter & ", " & Carry & " %" & Label & ".nextstep)"
    AddLine State, "  %" & Label & ".next = extractvalue {" & Carry & ", i1} %" & Label & ".nextpair, 0"
    AddLine State, "  %" & Label & ".nextover = extractvalue {" & Carry & ", i1} %" & Label & ".nextpair, 1"
    AddLine State, "  br i1 %" & Label & ".nextover, label %" & Label & ".count.overflow, label %" & Label & ".nextfine"
    AddLine State, Label & ".nextfine:"
  Else
    AddLine State, "  %" & Label & ".next = add " & Carry & " " & Counter & ", %" & Label & ".nextstep"
  End If
  EmitStore Unit, State, "%" & Label & ".next", Carry, Unit.Nodes(LoopNode).Link, Label & ".count", Label & ".end"
  AddLine State, "  br label %" & Label & ".head"
End Sub

'Works out the expression of Node (its first node in Flags, its top node in Extra) and returns its IR
'value. A run-time error in it jumps to ErrorLabel; Prefix names its exits. Leaves the block open.
Private Function EmitValue(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String, ByVal ErrorLabel As String) As String
  EmitExpression Unit, State, Unit.Nodes(Node).Flags, Unit.Nodes(Node).Extra, Prefix
  EmitValue = State.Values(Unit.Nodes(Node).Extra)
  AddLine State, "  br label %" & Prefix & ".ok"
  EmitErrorExits State, Prefix, ErrorLabel
  AddLine State, Prefix & ".ok:"
End Function

'Stores a whole number (Value, carried as Carry) in the variable of a Dim node when it fits the variable's type;
'otherwise stores error 6 and jumps to ErrorLabel. Prefix names its blocks. Leaves the block after the store
'open.
Private Sub EmitStore(Unit As SourceUnit, State As EmitState, ByVal Value As String, ByVal Carry As String, ByVal Declaration As Long, ByVal Prefix As String, ByVal ErrorLabel As String)
  Dim TypeCode As Long

  TypeCode = Unit.Nodes(Declaration).Flags
  Value = EmitCheckFits(State, Value, Carry, Carry, TypeCode, Prefix, ErrorLabel)
  EmitNarrow State, "%" & Prefix & ".value", Value, Carry, TypeCode
  AddLine State, "  store " & IRType(TypeCode) & " %" & Prefix & ".value, ptr " & VariableName(Unit, Declaration)
End Sub

'Goes on when a whole number (Value, carried as From) fits a type; otherwise stores error 6 and jumps to
'ErrorLabel. Prefix names its blocks. Leaves the block where it fits open and returns the value carried as Carry
'(EmitCutTo).
Private Function EmitCheckFits(State As EmitState, ByVal Value As String, ByVal From As String, ByVal Carry As String, ByVal TypeCode As Long, ByVal Prefix As String, ByVal ErrorLabel As String) As String
  AddLine State, "  br i1 " & EmitFitsTest(State, "%" & Prefix, Value, From, TypeCode) & ", label %" & Prefix & ".store, label %" & Prefix & ".overflow"
  AddLine State, Prefix & ".overflow:"
  EmitSetError State, ERROR_OVERFLOW
  EmitErrorJump State, NewSite(State, ErrorLabel), ErrorLabel
  AddLine State, Prefix & ".store:"
  If (From = Carry) Then
    EmitCheckFits = Value
  Else
    EmitCutTo State, "%" & Prefix & ".carried", Value, From, CarryBits(Carry)
    EmitCheckFits = "%" & Prefix & ".carried"
  End If
End Function

'Returns the IR name of a variable's memory, made from the number of its Dim node, so any name works: %v for
'a variable of a procedure, @m<unit>.g for one of a module (this one or another), @m<unit>.k for a Static one
'of a procedure, %f for a field of a class (a Static one of its procedures too), %a for a ByRef parameter (the
'address passed to it).
Private Function VariableName(Unit As SourceUnit, ByVal Declaration As Long) As String
  Dim Parent As Long

  Parent = Unit.Nodes(Declaration).Parent
  If ((Unit.Nodes(Declaration).Link = PARAMETER_BYREF) Or IsRecordValue(Unit, Declaration)) Then
    VariableName = "%a" & CStr(Declaration)
  ElseIf (Unit.IsClass And ((Parent = Unit.Root) Or (Unit.Nodes(Declaration).Link = VARIABLE_STATIC))) Then
    'A field of a class, or a Static variable of its procedures: in the object, Me (EmitFieldPlaces).
    VariableName = "%f" & CStr(Declaration)
  ElseIf (Unit.Nodes(Declaration).PerThread <> 0) Then
    'A PerThread variable (T43): in the thread's context (PerThreadPlaces).
    VariableName = "%pt" & CStr(Declaration)
  ElseIf ((Parent = Unit.Root) Or (Unit.Nodes(Parent).Kind = NODE_FOREIGN)) Then
    VariableName = "@" & ModulePrefix(Unit, Declaration) & ".g" & CStr(NumberInModule(Unit, Declaration))
  ElseIf (Unit.Nodes(Declaration).Link = VARIABLE_STATIC) Then
    VariableName = "@m" & CStr(Unit.Index) & ".k" & CStr(Declaration)
  Else
    VariableName = "%v" & CStr(Declaration)
  End If
End Function

'Objects (LANGUAGE.md, T19.12). An object is a block from @ube.heap.allocate laid out as a COM object (owner,
'2026-12-12: "COM-shaped now"): at 0 the address of its class's table (a COM vtable: QueryInterface, AddRef,
'Release, reserved so far; the class's own entry, @m<c>.meta, is the word before it), at 8 its reference count
'(i64), at 16 and 24 its neighbours in the list of all objects, the one made after it and the one made before
'(for the program's end),
'then its fields from OBJECT_HEADER on (modCheck's LayoutClass). A variable holds its address as an i64, 0 for Nothing.
'The routines that all classes share are in EmitShared (@ube.obj.*).

'Tells whether a procedure belongs to a class (it gets the object, %me, after %ctx).
Private Function IsClassProcedure(Unit As SourceUnit, ByVal Procedure As Long) As Boolean
  If Not Unit.IsClass Then Exit Function
  IsClassProcedure = (Unit.Nodes(Procedure).Parent = Unit.Root)
End Function

'Writes the places of the fields of the object a class's procedure works on (%f<node>, in %me), the Static
'variables of its procedures too (NextClassField).
Private Sub EmitFieldPlaces(Unit As SourceUnit, State As EmitState)
  Dim Node As Long

  Node = NextClassField(Unit, 0)
  Do While (Node <> 0)
    AddLine State, "  %f" & CStr(Node) & " = getelementptr i8, ptr %me, i64 " & CStr(Unit.Nodes(Node).Offset)
    Node = NextClassField(Unit, Node)
  Loop
End Sub

'Lets go of the objects a procedure holds as it ends: first those in the records its calls of Functions
'returned (State.ResultPlaces, in the order of the calls), then its object variables, arrays, ByVal parameters
'and records that hold objects (with their Strings) in the order they are declared, an array's in the order of
'its elements, a record's in the order of its members (VB6, measured 2026-12-12; VB6 itself orders records by
'their size, LANGUAGE.md); an object whose last reference that was ends (@ube.obj.release). A Function's
'object goes to its caller, unless it is Leaving: left by Err.Raise (release keeps Err and the raising flag,
'StartFreeing keeps it around a record's Strings).
Private Sub EmitReleaseObjects(Unit As SourceUnit, State As EmitState, ByVal Procedure As Long, ByVal Leaving As Boolean)
  Dim Node As Long
  Dim Temp As String
  Dim Flag As String
  Dim TypeNode As Long
  Dim Start As Long
  Dim Finish As Long
  Dim Place As String

  Start = 2
  Do While (Start <= Len(State.ResultPlaces))
    Finish = InStr(Start, State.ResultPlaces, " ")
    If (Finish = 0) Then Exit Do
    Place = Mid$(State.ResultPlaces, Start, (Finish - Start))
    Start = (Finish + 1)
    TypeNode = CLng(Mid$(Place, (InStr(Place, ":") + 1)))
    If RecordHasObjects(Unit, TypeNode) Then
      If (Len(Flag) = 0) Then Flag = StartFreeing(Unit, State, Leaving)
      EmitFreeRecords Unit, State, TypeNode, Left$(Place, (InStr(Place, ":") - 1)), 1
    End If
  Loop
  Node = Unit.Nodes(Procedure).FirstChild
  Do While (Node <> 0)
    TypeNode = 0
    If (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If Not IsKeptArray(Unit, Node, Leaving) Then TypeNode = LocalRecordType(Unit, Node)
    End If
    If (TypeNode <> 0) Then
      If RecordHasObjects(Unit, TypeNode) Then
        If (Len(Flag) = 0) Then Flag = StartFreeing(Unit, State, Leaving)
        EmitFreeLocalRecords Unit, State, Node, TypeNode, VariableName(Unit, Node)
      End If
    ElseIf (Unit.Nodes(Node).Kind = NODE_DIM) Then
      If ((Unit.Nodes(Node).Flags = TYPE_OBJECT) And (Unit.Nodes(Node).Link <> VARIABLE_STATIC) And _
          (Unit.Nodes(Node).Link <> PARAMETER_BYREF) And (Leaving Or (Node <> Unit.Nodes(Procedure).Link))) Then
        If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
          'Its block goes back after (EmitFreeDynamicArrays).
          EmitReleaseDynamicElements Unit, State, Node, VariableName(Unit, Node)
        ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
          EmitReleaseElements Unit, State, Node, VariableName(Unit, Node), "0", CStr(Unit.Nodes(Node).Size \ 8), True
        Else
          Temp = NewTemp(State)
          AddLine State, "  " & Temp & " = load i64, ptr " & VariableName(Unit, Node)
          AddLine State, "  store i64 0, ptr " & VariableName(Unit, Node)
          AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Temp & ")"
        End If
      End If
    End If
    Node = NextInSource(Unit, Node, Procedure)
  Loop
  If (Leaving And (Len(Flag) > 0)) Then AddLine State, "  store i8 " & Flag & ", ptr " & Flag & ".p"
End Sub

'Gives back the temporary objects in the slots Slots (each with a space before it): each slot's object loses
'its reference (none when it is 0) and the slot is emptied first, so nothing is given back twice. A slot
'written with a "v" first is the Variant a Function returned (%r<call>): the object it holds, if any.
Private Sub EmitReleaseObjectSlots(State As EmitState, ByVal Slots As String)
  Dim Start As Long
  Dim Finish As Long
  Dim Slot As String
  Dim Temp As String

  Start = 2
  Do While (Start <= Len(Slots))
    Finish = InStr(Start, Slots, " ")
    If (Finish = 0) Then Finish = (Len(Slots) + 1)
    Slot = Mid$(Slots, Start, (Finish - Start))
    If (Left$(Slot, 1) = "v") Then
      EmitReleaseVariantObject State, Mid$(Slot, 2)
    ElseIf (Left$(Slot, 1) = "a") Then
      'A Function's array (EmitArrayTemp): "a<release routine>=<slot>".
      AddLine State, "  call void " & Mid$(Slot, 2, (InStr(Slot, "=") - 2)) & "(ptr %ctx, ptr " & Mid$(Slot, (InStr(Slot, "=") + 1)) & ")"
    Else
      Temp = NewTemp(State)
      AddLine State, "  " & Temp & " = load i64, ptr " & Slot
      AddLine State, "  store i64 0, ptr " & Slot
      AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Temp & ")"
    End If
    Start = (Finish + 1)
  Loop
End Sub

'Gives back the temporary objects of the statements written since the last time (State.ObjectTemps), where
'the next statement starts or a block is left.
Private Sub EmitObjectTempsDone(State As EmitState)
  If (Len(State.ObjectTemps) = 0) Then Exit Sub
  EmitReleaseObjectSlots State, State.ObjectTemps
  State.ObjectTemps = ""
End Sub

'Puts a new reference (Value, an i64: an object or 0) into the temporary object slot of a node (%o<node>,
'made once, empty at the procedure's start): what the slot had loses its reference first. The slot is noted
'for the next EmitObjectTempsDone and the procedure's end.
Private Sub EmitObjectTemp(State As EmitState, ByVal Slot As String, ByVal Value As String)
  Dim Temp As String

  If (InStr(State.SlotsMade, " " & Slot & " ") = 0) Then
    State.SlotsMade = State.SlotsMade & Slot & " "
    State.EntryAllocas = State.EntryAllocas & vbLf & "  " & Slot & " = alloca i64" & vbLf & "  store i64 0, ptr " & Slot
    AddFrame State, 16
    State.ObjectSlots = State.ObjectSlots & " " & Slot
  End If
  If (InStr(State.ObjectTemps & " ", " " & Slot & " ") = 0) Then State.ObjectTemps = State.ObjectTemps & " " & Slot
  Temp = NewTemp(State)
  AddLine State, "  " & Temp & " = load i64, ptr " & Slot
  AddLine State, "  store i64 " & Value & ", ptr " & Slot
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Temp & ")"
End Sub

'Keeps the object a member is reached through (Node: a NODE_MEMBER with a Holder) while what comes after it is
'worked out, when the member is the target of a store (X.Other.Name = F()), a procedure called with arguments
'(X.Other.Twice(F())) or an object a chain goes on from (X.Other.Other.Name): a reference of its own in the
'member's temporary object slot, given back after the statement (EmitObjectTemp), as VB6 keeps each object of a
'chain to the statement's end (measured 2026-12-12). An object of its own (a Function's), Me and an element
'that is part of the target (worked out again later, RefindTarget) need none.
Private Sub EmitKeepHolder(Unit As SourceUnit, State As EmitState, ByVal Node As Long)
  Dim Holder As Long
  Dim Member As Long

  If ((Unit.Nodes(Node).Flags <> CALL_TARGET) And (Unit.Nodes(Node).Index = 0)) Then
    Member = Unit.Nodes(Node).Member
    If (Member = 0) Then Exit Sub
    If (Unit.Nodes(Member).Kind <> NODE_DIM) Then Exit Sub
    If ((Unit.Nodes(Member).Flags <> TYPE_OBJECT) Or (Unit.Nodes(Member).Bounds <> 0)) Then Exit Sub
  End If
  Holder = Unit.Nodes(Node).Holder
  If (Unit.Nodes(Holder).Flags = CALL_TARGET) Then Exit Sub
  If (Unit.Nodes(Holder).Kind = NODE_ME) Then Exit Sub
  If IsOwnedObject(Unit, Holder) Then Exit Sub
  AddLine State, "  call void @ube.obj.addref(i64 " & State.Values(Holder) & ")"
  EmitObjectTemp State, "%o" & CStr(Node), State.Values(Holder)
End Sub

'Tells whether an expression node gives a new reference of its own (owned): New, or a call of a Function that
'returns an object. Other objects (a variable's, a field's, Me, Nothing) are only read.
Private Function IsOwnedObject(Unit As SourceUnit, ByVal Node As Long) As Boolean
  Dim Found As Long

  Select Case Unit.Nodes(Node).Kind
    Case NODE_NEW
      IsOwnedObject = True
    Case NODE_CALL, NODE_NAME
      If (Unit.Nodes(Node).Member <> 0) Then Exit Function
      Found = Unit.Nodes(Node).Link
      If (Found = 0) Then Exit Function
      If (Unit.Nodes(Found).Kind <> NODE_FUNCTION) Then Exit Function
      If (Unit.Nodes(Found).Link = 0) Then Exit Function
      IsOwnedObject = (Unit.Nodes(Unit.Nodes(Found).Link).Flags = TYPE_OBJECT)
  End Select
End Function

'Writes Set <variable> = <object> (Statement: a NODE_SET, checked): the new reference first (New makes the
'object, an object variable's object gets one more reference), then it is stored and the object the variable
'had loses its reference, so it ends then when that was its last (VB6, measured: the new object is made
'before the old one ends). New fails when the object's Class_Initialize raises an error: then the variable
'keeps what it had.
Private Sub EmitSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As Long
  Dim Name As String
  Dim NewValue As String
  Dim Target As String

  If (Unit.Nodes(Statement).Index <> 0) Then
    If (Unit.Nodes(Unit.Nodes(Statement).Index).Kind = NODE_VARIANT_OPERATION) Then
      'An element of the array a Variant holds (Set V(0) = X).
      EmitVariantItemSet Unit, State, Statement, True, Prefix
      Exit Sub
    End If
  End If
  If (Unit.Nodes(Statement).Size = CONVERT_TO_VARIANT) Then
    EmitVariantSet Unit, State, Statement, Prefix
    Exit Sub
  End If
  If (Unit.Nodes(Statement).Index <> 0) Then
    EmitElementSet Unit, State, Statement, Prefix
    Exit Sub
  End If
  Value = Unit.Nodes(Statement).Extra
  'A field of an As New variable's object (Set X.Other = New C): X's object is made before the value (VB6,
  'measured 2026-12-12).
  If IsClassMember(Unit, Unit.Nodes(Statement).Member) Then
    EmitMadeAtUse Unit, State, ObjectPlaceDim(Unit, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), _
      VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), 0, "", Prefix
  End If
  'The value: New's object or a Function's comes with the reference the variable takes; any other object
  'gets one more. A Variant's object must be of the variable's class.
  If IsOwnedObject(Unit, Value) Then State.OwnedTop = Value
  EmitExpression Unit, State, Unit.Nodes(Statement).Flags, Value, Prefix
  State.OwnedTop = 0
  Name = NewTemp(State)
  NewValue = State.Values(Value)
  If NeedsClassCheck(Unit, Value, SetTargetClass(Unit, Statement)) Then EmitClassCheck Unit, State, NewValue, SetTargetClass(Unit, Statement), IsOwnedObject(Unit, Value), Prefix
  If Not IsOwnedObject(Unit, Value) Then AddLine State, "  call void @ube.obj.addref(i64 " & NewValue & ")"
  'A field of an object (Set X.Other = ...): the object is found after the value is made, whose
  'Class_Initialize may have let go of it. When it is Nothing (error 91), the new reference is given back.
  If IsClassMember(Unit, Unit.Nodes(Statement).Member) Then
    EmitMadeAtUse Unit, State, ObjectPlaceDim(Unit, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), _
      VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset), 0, "", Prefix
    AddLine State, "  " & Name & ".holder = load i64, ptr " & VariablePlace(Unit, State, Unit.Nodes(Statement).Link, Unit.Nodes(Statement).Offset)
    AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ".holder, 0"
    AddLine State, "  br i1 " & Name & ".none, label %" & Mid$(Name, 2) & ".unset, label %" & Mid$(Name, 2) & ".held"
    AddLine State, Mid$(Name, 2) & ".unset:"
    AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & NewValue & ")"
    AddLine State, "  br label %" & Prefix & ".unset"
    AddLine State, Mid$(Name, 2) & ".held:"
  End If
  EmitObjectPlace Unit, State, Statement, Prefix
  Target = NameAddress(Unit, State, Statement)
  AddLine State, "  " & Name & ".old = load i64, ptr " & Target
  AddLine State, "  store i64 " & NewValue & ", ptr " & Target
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes Set <element> = <object> (Statement: a NODE_SET whose Index is the target, an element or a field after
'one): the indexes and the element first, so an index outside the bounds is error 9 before the value is made
'(VB6, measured 2026-12-12; an element of the array a call gives is found after the value and the call,
'EmitStoreExpression); then the value, with a reference of its own kept in the statement's slot
'(%o<statement>, EmitObjectTemp) while the target is found again (RefindTarget: the value may have changed a
'dynamic array, error 9, or let go of the field's object, error 91), so a failure gives it back; then the
'target takes that reference and its old object loses one.
Private Sub EmitElementSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As Long
  Dim Name As String
  Dim NewValue As String
  Dim Target As String
  Dim Slot As String
  Dim Stored As Long

  Value = Unit.Nodes(Statement).Extra
  If IsOwnedObject(Unit, Value) Then State.OwnedTop = Value
  State.SetTarget = Unit.Nodes(Statement).Index
  Stored = EmitStoreExpression(Unit, State, Statement, True, Prefix)
  State.OwnedTop = 0
  NewValue = State.Values(Value)
  If NeedsClassCheck(Unit, Value, SetTargetClass(Unit, Statement)) Then EmitClassCheck Unit, State, NewValue, SetTargetClass(Unit, Statement), IsOwnedObject(Unit, Value), Prefix
  If Not IsOwnedObject(Unit, Value) Then AddLine State, "  call void @ube.obj.addref(i64 " & NewValue & ")"
  Slot = "%o" & CStr(Statement)
  EmitObjectTemp State, Slot, NewValue
  'An element of the array a call gives is found now (EmitStoreExpression), its failure giving the object back.
  If (Stored <> 0) Then EmitStoredTarget Unit, State, Stored, Value, Prefix
  Target = StoreAddress(Unit, State, Statement, ReferenceAddress(Unit, State, Statement), Prefix)
  State.SetTarget = 0
  Name = NewTemp(State)
  AddLine State, "  store i64 0, ptr " & Slot
  AddLine State, "  " & Name & ".old = load i64, ptr " & Target
  AddLine State, "  store i64 " & NewValue & ", ptr " & Target
  AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Name & ".old)"
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the check that a Variant (Place: its address) whose value is copied without Set holds no object: an
'object is error 438 (VB6: Object doesn't support this property or method; the program's classes have no
'default member), Nothing error 91 (VB6: Object variable not set; both measured 2026-12-12), raised as a
'callee's error, so the statement fails.
Private Sub EmitRefuseObject(State As EmitState, ByVal Place As String, ByVal Prefix As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".kind = load i16, ptr " & Place
  AddLine State, "  " & Name & ".object = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
  AddLine State, "  br i1 " & Name & ".object, label %" & Mid$(Name, 2) & ".refused, label %" & Mid$(Name, 2) & ".value"
  AddLine State, Mid$(Name, 2) & ".refused:"
  AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Place & ", i64 8"
  AddLine State, "  " & Name & ".number = load i64, ptr " & Name & ".numberp"
  AddLine State, "  " & Name & ".nothing = icmp eq i64 " & Name & ".number, 0"
  AddLine State, "  br i1 " & Name & ".nothing, label %" & Mid$(Name, 2) & ".unset, label %" & Mid$(Name, 2) & ".held"
  AddLine State, Mid$(Name, 2) & ".unset:"
  EmitCallFailure State, ERROR_NOTHING
  AddLine State, "  br label %" & Prefix & ".raised"
  AddLine State, Mid$(Name, 2) & ".held:"
  EmitCallFailure State, ERROR_NO_SUCH_MEMBER
  AddLine State, "  br label %" & Prefix & ".raised"
  AddLine State, Mid$(Name, 2) & ".value:"
End Sub

'Writes Set <Variant> = <object> (Statement: a NODE_SET marked CONVERT_TO_VARIANT; the target a variable, an
'element, a record's member or a Function's value): the value with a reference of its own, kept in the
'statement's slot (%o<statement>) while the target is found (a failure gives it back), then the Variant takes
'it: VarType 9, its Number the object (0 for Nothing, which stays VarType 9, as in VB6); the String or object it
'had is let go of.
Private Sub EmitVariantSet(Unit As SourceUnit, State As EmitState, ByVal Statement As Long, ByVal Prefix As String)
  Dim Value As Long
  Dim Name As String
  Dim NewValue As String
  Dim Target As String
  Dim Slot As String
  Dim Stored As Long

  Value = Unit.Nodes(Statement).Extra
  If IsOwnedObject(Unit, Value) Then State.OwnedTop = Value
  Stored = EmitStoreExpression(Unit, State, Statement, True, Prefix)
  State.OwnedTop = 0
  NewValue = State.Values(Value)
  If Not IsOwnedObject(Unit, Value) Then AddLine State, "  call void @ube.obj.addref(i64 " & NewValue & ")"
  Slot = "%o" & CStr(Statement)
  EmitObjectTemp State, Slot, NewValue
  'An element of the array a call gives is found now (EmitStoreExpression), its failure giving the object back.
  If (Stored <> 0) Then EmitStoredTarget Unit, State, Stored, Value, Prefix
  EmitObjectPlace Unit, State, Statement, Prefix
  Target = StoreAddress(Unit, State, Statement, ReferenceAddress(Unit, State, Statement), Prefix)
  AddLine State, "  store i64 0, ptr " & Slot
  Name = NewTemp(State)
  If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
  EmitVariantPut Unit, State, Name, Target, CStr(VARIANT_OBJECT), NewValue, "0", Prefix
  EmitTargetStored Unit, State, Statement, Target, Prefix
  AddLine State, "  br label %" & Prefix & ".end"
  EmitErrorExits State, Prefix, Prefix & ".end"
  AddLine State, Prefix & ".end:"
End Sub

'Writes the making of the object of an As New place (DimNode: the Dim that declares the place, a variable, field,
'record member or array of objects; Address: the place) where it is used: while it holds Nothing, a new object
'of its class is made and stored there (VB6: As New makes it where it is first used, and again after Set ... =
'Nothing, measured 2026-12-12). Its Class_Initialize may fail the statement; then the place keeps Nothing (VB6).
'Nothing for a place that is not As New. Class_Initialize runs any code, so the place must outlive it: when it is
'in an element of a dynamic array (LockNode: that element, LockedArray; else 0) the array is locked meanwhile (a
'ReDim or Erase of it is error 10, as for an element passed ByRef); when it is a field of an object (KeepObject:
'that object, an i64; else "") the object gets a reference of its own to the statement's end (EmitObjectTemp).
Private Sub EmitMadeAtUse(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Address As String, ByVal LockNode As Long, _
    ByVal KeepObject As String, ByVal Prefix As String)
  Dim Name As String
  Dim Label As String

  If Not IsMadeAtUse(Unit, DimNode) Then Exit Sub
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  " & Name & ".held = load i64, ptr " & Address
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Name & ".held, 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Label & ".make, label %" & Label & ".made"
  AddLine State, Label & ".make:"
  If (Len(KeepObject) > 0) Then
    AddLine State, "  call void @ube.obj.addref(i64 " & KeepObject & ")"
    EmitObjectTemp State, Name & ".keep", KeepObject
  End If
  If (LockNode <> 0) Then
    AddLine State, "  " & Name & ".block = load ptr, ptr " & ArrayPlace(Unit, State, LockNode)
    'Named %lk..., as every lock slot, so an error exit unlocks it (EmitReleaseTemps).
    EmitLock State, "%lk" & Mid$(Name, 2), Name & ".block", False, IsPrivateArray(Unit, LockNode)
  End If
  ReferClass State, Unit.Nodes(Unit.Nodes(DimNode).Record).Flags
  AddLine State, "  " & Name & " = notail call i64 @m" & CStr(Unit.Nodes(Unit.Nodes(DimNode).Record).Flags) & ".new(ptr %ctx)"
  EmitRaisedCheck State, Name, Prefix, ""
  If (LockNode <> 0) Then AddLine State, "  call void @ube.array.unlock(ptr %lk" & Mid$(Name, 2) & ")"
  AddLine State, "  store i64 " & Name & ", ptr " & Address
  AddLine State, "  br label %" & Label & ".made"
  AddLine State, Label & ".made:"
End Sub

'Tells whether a Dim (a variable, field, record member or array of objects; 0 or any other node: no) is declared
'As New <class>, so its objects are made where they are used (EmitMadeAtUse).
Private Function IsMadeAtUse(Unit As SourceUnit, ByVal DimNode As Long) As Boolean
  If (DimNode = 0) Then Exit Function
  If (Unit.Nodes(DimNode).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(DimNode).Flags <> TYPE_OBJECT) Then Exit Function
  IsMadeAtUse = (Unit.Nodes(DimNode).MadeAtUse <> 0)
End Function

'Returns the Dim of the object place at Offset in a variable (DimNode): the variable itself when it is an object
'(Offset 0), else the member of its record (of a record in it, and so on) that is an object at that place; 0 when
'there is none.
Private Function ObjectPlaceDim(Unit As SourceUnit, ByVal DimNode As Long, ByVal Offset As Long) As Long
  If (Unit.Nodes(DimNode).Kind <> NODE_DIM) Then Exit Function
  If (Unit.Nodes(DimNode).Flags = TYPE_OBJECT) Then
    If ((Offset = 0) And (Unit.Nodes(DimNode).Bounds = 0)) Then ObjectPlaceDim = DimNode
    Exit Function
  End If
  If ((Unit.Nodes(DimNode).Flags <> TYPE_RECORD) Or (Unit.Nodes(DimNode).Bounds <> 0)) Then Exit Function
  ObjectPlaceDim = RecordObjectMember(Unit, Unit.Nodes(DimNode).Record, Offset)
End Function

'Returns the member of a record type (TypeNode) that is an object at Offset in the record, also one of a record
'member (in its own record, and so on), or 0 when there is none.
Private Function RecordObjectMember(Unit As SourceUnit, ByVal TypeNode As Long, ByVal Offset As Long) As Long
  Dim Member As Long
  Dim Found As Long

  Do
    If (TypeNode = 0) Then Exit Function
    'The members are laid out in order: the last one that starts at or before Offset holds it.
    Found = 0
    Member = Unit.Nodes(TypeNode).FirstChild
    Do While (Member <> 0)
      If (Unit.Nodes(Member).Kind = NODE_DIM) Then
        If (Unit.Nodes(Member).Offset <= Offset) Then Found = Member
      End If
      Member = Unit.Nodes(Member).NextSibling
    Loop
    If (Found = 0) Then Exit Function
    If (Unit.Nodes(Found).Bounds <> 0) Then Exit Function
    Offset = (Offset - Unit.Nodes(Found).Offset)
    If (Unit.Nodes(Found).Flags = TYPE_OBJECT) Then
      If (Offset = 0) Then RecordObjectMember = Found
      Exit Function
    End If
    If (Unit.Nodes(Found).Flags <> TYPE_RECORD) Then Exit Function
    TypeNode = Unit.Nodes(Found).Record
  Loop
End Function

'Returns the record type (a NODE_TYPE) of the value of a checked element, members or call that gives a record
'(the place a member after it is in), or 0.
Private Function ValueRecord(Unit As SourceUnit, ByVal Node As Long) As Long
  Select Case Unit.Nodes(Node).Kind
    Case NODE_INDEX
      ValueRecord = Unit.Nodes(ArrayOf(Unit, Node)).Record
    Case NODE_MEMBER
      If (Unit.Nodes(Node).Member <> 0) Then ValueRecord = Unit.Nodes(Unit.Nodes(Node).Member).Record
    Case Else
      ValueRecord = ReferenceRecord(Unit, Node)
  End Select
End Function

'Returns the Dim that declares the place a checked reference (an element, members, or a name) reads an object
'from: an element's array, a member's Dim or field copy, a name's member or variable; 0 for any other node.
Private Function ReferencePlaceDim(Unit As SourceUnit, ByVal Node As Long) As Long
  Select Case Unit.Nodes(Node).Kind
    Case NODE_INDEX
      ReferencePlaceDim = ArrayOf(Unit, Node)
    Case NODE_CALL
      'An element that is part of a store's target (CALL_TARGET).
      If (Unit.Nodes(Node).Flags = CALL_TARGET) Then ReferencePlaceDim = ArrayOf(Unit, Node)
    Case NODE_MEMBER
      ReferencePlaceDim = Unit.Nodes(Node).Member
    Case NODE_NAME
      If (Unit.Nodes(Node).Member <> 0) Then ReferencePlaceDim = Unit.Nodes(Node).Member Else ReferencePlaceDim = Unit.Nodes(Node).Link
  End Select
End Function

'Writes TypeOf <object> Is <class> (Node, its object worked out: an i64): True when the object's table is the
'class's (@m<c>.table + 8), for Object when there is an object. Nothing fails the statement with error 91 (VB6,
'measured 2026-12-12); a Variant's Nothing raised it already (VariantTypeOfObject), and its 0 is any other value,
'which gives False.
Private Sub EmitTypeOf(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Prefix As String)
  Dim Name As String
  Dim Value As String
  Dim Label As String
  Dim ClassNode As Long

  Value = State.Values(Unit.Nodes(Node).FirstChild)
  ClassNode = Unit.Nodes(Node).Record
  Name = NewTemp(State)
  Label = Mid$(Name, 2)
  AddLine State, "  br label %" & Label & ".test"
  AddLine State, Label & ".test:"
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Value & ", 0"
  If (VariantReadType(Unit, Unit.Nodes(Node).FirstChild) = READ_VARIANT_TYPEOF) Then
    AddLine State, "  br i1 " & Name & ".none, label %" & Label & ".done, label %" & Label & ".some"
  Else
    AddLine State, "  br i1 " & Name & ".none, label %" & Prefix & ".unset, label %" & Label & ".some"
  End If
  AddLine State, Label & ".some:"
  If (ClassNode = 0) Then
    AddLine State, "  " & Name & ".same = add i1 1, 0"
  Else
    AddLine State, "  " & Name & ".object = inttoptr i64 " & Value & " to ptr"
    ReferClass State, Unit.Nodes(ClassNode).Flags
    AddLine State, "  " & Name & ".table = load ptr, ptr " & Name & ".object"
    AddLine State, "  " & Name & ".class = getelementptr i8, ptr @m" & CStr(Unit.Nodes(ClassNode).Flags) & ".table, i64 8"
    AddLine State, "  " & Name & ".same = icmp eq ptr " & Name & ".table, " & Name & ".class"
  End If
  AddLine State, "  br label %" & Label & ".done"
  AddLine State, Label & ".done:"
  If (VariantReadType(Unit, Unit.Nodes(Node).FirstChild) = READ_VARIANT_TYPEOF) Then
    AddLine State, "  " & Name & ".is = phi i1 [ false, %" & Label & ".test ], [ " & Name & ".same, %" & Label & ".some ]"
  Else
    AddLine State, "  " & Name & ".is = add i1 " & Name & ".same, 0"
  End If
  AddLine State, "  " & Name & " = select i1 " & Name & ".is, i64 -1, i64 0"
  State.Values(Node) = Name
End Sub

'Returns the NODE_CLASS of what a checked Set (Statement) stores into: its member's or field's class, else
'its variable's or array's.
Private Function SetTargetClass(Unit As SourceUnit, ByVal Statement As Long) As Long
  If (Unit.Nodes(Statement).Member <> 0) Then
    SetTargetClass = Unit.Nodes(Unit.Nodes(Statement).Member).Record
  Else
    SetTargetClass = Unit.Nodes(Unit.Nodes(Statement).Link).Record
  End If
End Function

'Writes the check that an object whose class is not known before (NeedsClassCheck: a Variant's, or one As
'Object; Value, an i64: 0 for Nothing, which fits) is of the class ClassNode (a NODE_CLASS): its table must be
'that class's (@m<c>.table + 8), else error 13 (VB6: Type mismatch, measured 2026-12-12), raised as a callee's
'error, so the statement fails. An object that comes with a reference of its own (Owned: New's or a Function's)
'gives it back first, so it ends then when that was its last (VB6, measured).
Private Sub EmitClassCheck(Unit As SourceUnit, State As EmitState, ByVal Value As String, ByVal ClassNode As Long, ByVal Owned As Boolean, ByVal Prefix As String)
  Dim Name As String

  Name = NewTemp(State)
  AddLine State, "  " & Name & ".none = icmp eq i64 " & Value & ", 0"
  AddLine State, "  br i1 " & Name & ".none, label %" & Mid$(Name, 2) & ".fits, label %" & Mid$(Name, 2) & ".some"
  AddLine State, Mid$(Name, 2) & ".some:"
  AddLine State, "  " & Name & ".object = inttoptr i64 " & Value & " to ptr"
  ReferClass State, Unit.Nodes(ClassNode).Flags
  AddLine State, "  " & Name & ".table = load ptr, ptr " & Name & ".object"
  AddLine State, "  " & Name & ".class = getelementptr i8, ptr @m" & CStr(Unit.Nodes(ClassNode).Flags) & ".table, i64 8"
  AddLine State, "  " & Name & ".same = icmp eq ptr " & Name & ".table, " & Name & ".class"
  AddLine State, "  br i1 " & Name & ".same, label %" & Mid$(Name, 2) & ".fits, label %" & Mid$(Name, 2) & ".wrong"
  AddLine State, Mid$(Name, 2) & ".wrong:"
  If Owned Then AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Value & ")"
  EmitCallFailure State, ERROR_TYPE_MISMATCH
  AddLine State, "  br label %" & Prefix & ".raised"
  AddLine State, Mid$(Name, 2) & ".fits:"
End Sub

'Writes a class's table of late binding (@m<c>.late, the sixth field of its entry): for each Public member (its
'folded name) and each way it can be reached (LATE_VALUE to LATE_SET; modLate: LateEntry) one entry of 64 bytes,
'{ name (folded UTF-16), its length, the request, the stub that calls the member's hidden procedure (null when
'it cannot be reached so), the error then, the fewest and most arguments, the error for more }, and an entry of
'zeros at the end. Each stub (EmitLateStub) is written with it.
Private Sub EmitLateTable(Unit As SourceUnit, State As EmitState)
  Dim Names() As String
  Dim Count As Long
  Dim Index As Long
  Dim Request As Long
  Dim Wrapper As Long
  Dim Failure As Long
  Dim Required As Long
  Dim Total As Long
  Dim TooMany As Long
  Dim Number As Long
  Dim Entries As String
  Dim Stub As String
  Dim Prefix As String

  Prefix = "@m" & CStr(Unit.Index)
  Count = LateNames(Unit, Names)
  For Index = 1 To Count
    AddLine State, Prefix & ".late.n" & CStr(Index) & " = private unnamed_addr constant [" & CStr(Len(Names(Index)) + 1) & " x i16] [" & _
      NameCharacters(Names(Index)) & "], align 2"
    For Request = LATE_VALUE To LATE_SET
      If LateEntry(Unit, Names(Index), Request, Wrapper, Failure, Required, Total, TooMany) Then
        Number = (Number + 1)
        If (Wrapper <> 0) Then
          Stub = Prefix & ".late.s" & CStr(Number)
          EmitLateStub Unit, State, Stub, Wrapper, Total
          Stub = "ptr " & Stub
        Else
          Stub = "ptr null"
        End If
        Entries = Entries & LATE_ENTRY_TYPE & " { ptr " & Prefix & ".late.n" & CStr(Index) & ", i64 " & CStr(Len(Names(Index))) & ", i64 " & CStr(Request) & _
          ", " & Stub & ", i64 " & CStr(Failure) & ", i64 " & CStr(Required) & ", i64 " & CStr(Total) & ", i64 " & CStr(TooMany) & " }, "
      End If
    Next Request
  Next Index
  AddLine State, Prefix & ".late = internal constant [" & CStr(Number + 1) & " x " & LATE_ENTRY_TYPE & "] [" & Entries & LATE_ENTRY_TYPE & " zeroinitializer]"
End Sub

'Tells whether a unit calls members late (it has hidden procedures of late binding for its calls: EmitLateCallers).
Private Function HasLateCalls(Unit As SourceUnit) As Boolean
  Dim Group As Long

  Group = FirstAddedNode(Unit)
  Do While (Group <> 0)
    If IsLateGroup(Unit, Group) Then
      HasLateCalls = (Unit.Nodes(Group).FirstChild <> 0)
      Exit Function
    End If
    Group = Unit.Nodes(Group).NextSibling
  Loop
End Function

'Tells whether a procedure of a class is one of its hidden procedures of late binding (modLate: UBE_Late...).
Private Function IsLateHelper(Unit As SourceUnit, ByVal Node As Long) As Boolean
  If Not Unit.IsClass Then Exit Function
  If ((Unit.Nodes(Node).Kind <> NODE_SUB) And (Unit.Nodes(Node).Kind <> NODE_FUNCTION)) Then Exit Function
  IsLateHelper = (Left$(TokenFolded(Unit, Unit.Nodes(Node).Extra), 8) = "ube_late")
End Function

'Writes the stub (Name) through which @ube.late.call reaches a class's hidden procedure of late binding (Wrapper,
'modLate; Total: the most arguments it takes): it takes the arguments as pairs of a Variant's address and its
'link ({a, k}, Count of them), gives the hidden procedure a Variant of zeros and no link for each left out at
'the end, and calls it with the count after checking that its frame fits the stack (else error 28).
Private Sub EmitLateStub(Unit As SourceUnit, State As EmitState, ByVal Name As String, ByVal Wrapper As Long, ByVal Total As Long)
  Dim Position As Long
  Dim Arguments As String
  Dim Text As String
  Dim Saved As String

  AddLine State, ""
  AddLine State, "define internal void " & Name & "(ptr %ctx, ptr %me, ptr %result, ptr %pairs, i64 %count) {"
  AddLine State, "entry:"
  If (Total > 0) Then
    AddLine State, "  %blank = alloca [" & CStr(Total * 24) & " x i8], align 8"
    AddLine State, "  call void @llvm.memset.p0.i64(ptr %blank, i8 0, i64 " & CStr(Total * 24) & ", i1 false)"
    AddLine State, "  br label %arg1"
  Else
    AddLine State, "  br label %check"
  End If
  For Position = 1 To Total
    Text = CStr(Position)
    AddLine State, "arg" & Text & ":"
    AddLine State, "  %has" & Text & " = icmp ugt i64 %count, " & CStr(Position - 1)
    AddLine State, "  br i1 %has" & Text & ", label %given" & Text & ", label %missing" & Text
    AddLine State, "given" & Text & ":"
    AddLine State, "  %ap" & Text & " = getelementptr ptr, ptr %pairs, i64 " & CStr((Position - 1) * 2)
    AddLine State, "  %ag" & Text & " = load ptr, ptr %ap" & Text
    AddLine State, "  %kp" & Text & " = getelementptr ptr, ptr %pairs, i64 " & CStr(((Position - 1) * 2) + 1)
    AddLine State, "  %kg" & Text & " = load ptr, ptr %kp" & Text
    AddLine State, "  br label %got" & Text
    AddLine State, "missing" & Text & ":"
    AddLine State, "  %am" & Text & " = getelementptr i8, ptr %blank, i64 " & CStr((Position - 1) * 24)
    AddLine State, "  br label %got" & Text
    AddLine State, "got" & Text & ":"
    AddLine State, "  %a" & Text & " = phi ptr [ %ag" & Text & ", %given" & Text & " ], [ %am" & Text & ", %missing" & Text & " ]"
    AddLine State, "  %k" & Text & " = phi ptr [ %kg" & Text & ", %given" & Text & " ], [ null, %missing" & Text & " ]"
    If (Position < Total) Then AddLine State, "  br label %arg" & CStr(Position + 1) Else AddLine State, "  br label %check"
    Arguments = Arguments & ", ptr %a" & Text & ", ptr %k" & Text
  Next Position
  AddLine State, "check:"
  AddLine State, "  %sp = call ptr @llvm.frameaddress.p0(i32 0)"
  AddLine State, "  %at = ptrtoint ptr %sp to i64"
  AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
  AddLine State, "  %limit = load i64, ptr %limitp"
  AddLine State, "  %frame = load i64, ptr " & FrameName(Unit, Wrapper)
  AddLine State, "  %need = add i64 %limit, %frame"
  AddLine State, "  %deep = icmp ult i64 %at, %need"
  AddLine State, "  br i1 %deep, label %stack, label %call"
  AddLine State, "stack:"
  EmitCallFailure State, ERROR_OUT_OF_STACK
  AddLine State, "  ret void"
  AddLine State, "call:"
  AddLine State, "  %given = trunc i64 %count to i32"
  'The hidden procedure's On Error clears Err; the caller's is kept when the member succeeds and leaves no
  'error of its own in Err, as with any call (VB6, measured 2026-12-12: a late call in the argument of Report
  'kept the error before it). An error the member's statements left (UBE's silent rule) stays.
  Saved = EmitSaveError(State)
  AddLine State, "  notail call void " & ProcedureName(Unit, Wrapper, False) & "(ptr %ctx, ptr %me, ptr %result, i32 %given" & Arguments & ")"
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  %raising = load i8, ptr %raisingp"
  AddLine State, "  %raised = icmp ne i8 %raising, 0"
  AddLine State, "  br i1 %raised, label %done, label %succeeded"
  AddLine State, "succeeded:"
  AddLine State, "  %left = load i32, ptr %ctx"
  AddLine State, "  %clean = icmp eq i32 %left, 0"
  AddLine State, "  br i1 %clean, label %restore, label %done"
  AddLine State, "restore:"
  EmitRestoreError State, Saved
  AddLine State, "  ret void"
  AddLine State, "done:"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Writes, for each member a module reaches by late binding (LateMember; its unit's LateGroup), the procedure its
'calls go to (@m<u>.l.p<node>, with a frame constant as any procedure's): it takes the object (%me), for a
'value or call the place of the Variant it gives, and each argument as a Variant's address and link, and asks
'@ube.late.call to find the member by name in the object's class and call it. A Let or Set gives its Variant
'(always Empty) to a place of its own.
Private Sub EmitLateCallers(Unit As SourceUnit, State As EmitState)
  Dim Group As Long
  Dim Node As Long
  Dim Parameter As Long
  Dim Count As Long
  Dim Parameters As String
  Dim Name As String
  Dim Folded As String
  Dim Result As String

  Group = FirstAddedNode(Unit)
  Do While (Group <> 0)
    If IsLateGroup(Unit, Group) Then Exit Do
    Group = Unit.Nodes(Group).NextSibling
  Loop
  If (Group = 0) Then Exit Sub
  Node = Unit.Nodes(Group).FirstChild
  Do While (Node <> 0)
    Name = ProcedureName(Unit, Node, False)
    Folded = TokenFolded(Unit, Unit.Nodes(Node).Extra)
    Parameters = ""
    Count = 0
    Parameter = Unit.Nodes(Node).FirstChild
    Do While (Parameter <> 0)
      If IsParameter(Unit, Parameter) Then
        Count = (Count + 1)
        Parameters = Parameters & ", ptr %a" & CStr(Count) & ", ptr %k" & CStr(Count)
      End If
      Parameter = Unit.Nodes(Parameter).NextSibling
    Loop
    AddLine State, ""
    If (Unit.Nodes(Node).Kind = NODE_FUNCTION) Then
      AddLine State, "define internal void " & Name & "(ptr %ctx, ptr %me, ptr %result" & Parameters & ") {"
      AddLine State, "entry:"
      Result = "%result"
    Else
      AddLine State, "define internal void " & Name & "(ptr %ctx, ptr %me" & Parameters & ") {"
      AddLine State, "entry:"
      AddLine State, "  %empty = alloca [24 x i8], align 8"
      AddLine State, "  call void @llvm.memset.p0.i64(ptr %empty, i8 0, i64 24, i1 false)"
      Result = "%empty"
    End If
    If (Count > 0) Then
      AddLine State, "  %pairs = alloca [" & CStr(Count * 2) & " x ptr], align 8"
      For Parameter = 1 To Count
        AddLine State, "  %ap" & CStr(Parameter) & " = getelementptr ptr, ptr %pairs, i64 " & CStr((Parameter - 1) * 2)
        AddLine State, "  store ptr %a" & CStr(Parameter) & ", ptr %ap" & CStr(Parameter)
        AddLine State, "  %kp" & CStr(Parameter) & " = getelementptr ptr, ptr %pairs, i64 " & CStr(((Parameter - 1) * 2) + 1)
        AddLine State, "  store ptr %k" & CStr(Parameter) & ", ptr %kp" & CStr(Parameter)
      Next Parameter
    End If
    AddLine State, "  %object = ptrtoint ptr %me to i64"
    If (Count > 0) Then Parameters = "ptr %pairs" Else Parameters = "ptr null"
    AddLine State, "  call void @ube.late.call(ptr %ctx, i64 %object, ptr " & Name & ".name, i64 " & CStr(Len(Folded)) & ", i64 " & CStr(LateRequest(Unit, Node)) & ", " & _
      Parameters & ", i64 " & CStr(Count) & ", ptr " & Result & ")"
    AddLine State, "  ret void"
    AddLine State, "}"
    AddLine State, Name & ".name = private unnamed_addr constant [" & CStr(Len(Folded) + 1) & " x i16] [" & NameCharacters(Folded) & "], align 2"
    'Its own frame, @ube.late.call's and the stub's (with a Variant for each argument left out) are small.
    'Written after StackDepths, so its callers keep their checks.
    AddLine State, FrameName(Unit, Node) & " = internal constant i64 1024"
    Node = Unit.Nodes(Node).NextSibling
  Loop
End Sub

'Writes @ube.late.call(ctx, object, name, length, request, pairs, count, result), which every call of late
'binding goes through (EmitLateCallers): it looks the folded name and the request up in the table of the
'object's class (EmitLateTable) and calls its stub with the arguments; else it fails as VB6 does (measured
'2026-12-12): no such Public member 438, a member that cannot be reached so the entry's error (438, 450, 451),
'fewer arguments than it needs 449, more than it takes the entry's (450, or 451 for a property or field). The
'error is raised as a callee's, so the caller's statement fails.
Private Sub EmitLateRoutine(State As EmitState)
  AddLine State, ""
  AddLine State, "define internal void @ube.late.call(ptr %ctx, i64 %object, ptr %name, i64 %len, i64 %request, ptr %pairs, i64 %count, ptr %result) {"
  AddLine State, "start:"
  AddLine State, "  %p = inttoptr i64 %object to ptr"
  AddLine State, "  %vtable = load ptr, ptr %p"
  AddLine State, "  %metap = getelementptr i8, ptr %vtable, i64 -8"
  AddLine State, "  %meta = load ptr, ptr %metap"
  AddLine State, "  %tablep = getelementptr i8, ptr %meta, i64 40"
  AddLine State, "  %table = load ptr, ptr %tablep"
  AddLine State, "  br label %next"
  AddLine State, "next:"
  AddLine State, "  %e = phi ptr [ %table, %start ], [ %following, %skip ]"
  AddLine State, "  %ename = load ptr, ptr %e"
  AddLine State, "  %end = icmp eq ptr %ename, null"
  AddLine State, "  br i1 %end, label %missing, label %check"
  AddLine State, "check:"
  AddLine State, "  %elenp = getelementptr i8, ptr %e, i64 8"
  AddLine State, "  %elen = load i64, ptr %elenp"
  AddLine State, "  %ereqp = getelementptr i8, ptr %e, i64 16"
  AddLine State, "  %ereq = load i64, ptr %ereqp"
  AddLine State, "  %samelen = icmp eq i64 %elen, %len"
  AddLine State, "  %samereq = icmp eq i64 %ereq, %request"
  AddLine State, "  %both = and i1 %samelen, %samereq"
  AddLine State, "  br i1 %both, label %compare, label %skip"
  AddLine State, "compare:"
  AddLine State, "  %i = phi i64 [ 0, %check ], [ %i1, %char ]"
  AddLine State, "  %done = icmp eq i64 %i, %len"
  AddLine State, "  br i1 %done, label %found, label %char"
  AddLine State, "char:"
  AddLine State, "  %acp = getelementptr i16, ptr %ename, i64 %i"
  AddLine State, "  %ac = load i16, ptr %acp"
  AddLine State, "  %bcp = getelementptr i16, ptr %name, i64 %i"
  AddLine State, "  %bc = load i16, ptr %bcp"
  AddLine State, "  %eq = icmp eq i16 %ac, %bc"
  AddLine State, "  %i1 = add i64 %i, 1"
  AddLine State, "  br i1 %eq, label %compare, label %skip"
  AddLine State, "skip:"
  AddLine State, "  %following = getelementptr i8, ptr %e, i64 64"
  AddLine State, "  br label %next"
  AddLine State, "found:"
  AddLine State, "  %stubp = getelementptr i8, ptr %e, i64 24"
  AddLine State, "  %stub = load ptr, ptr %stubp"
  AddLine State, "  %nostub = icmp eq ptr %stub, null"
  AddLine State, "  br i1 %nostub, label %refused, label %counts"
  AddLine State, "refused:"
  AddLine State, "  %errp = getelementptr i8, ptr %e, i64 32"
  AddLine State, "  %err = load i64, ptr %errp"
  AddLine State, "  br label %fail"
  AddLine State, "counts:"
  AddLine State, "  %reqdp = getelementptr i8, ptr %e, i64 40"
  AddLine State, "  %reqd = load i64, ptr %reqdp"
  AddLine State, "  %totp = getelementptr i8, ptr %e, i64 48"
  AddLine State, "  %tot = load i64, ptr %totp"
  AddLine State, "  %manyp = getelementptr i8, ptr %e, i64 56"
  AddLine State, "  %many = load i64, ptr %manyp"
  AddLine State, "  %few = icmp slt i64 %count, %reqd"
  AddLine State, "  br i1 %few, label %toofew, label %checkmany"
  AddLine State, "toofew:"
  AddLine State, "  br label %fail"
  AddLine State, "checkmany:"
  AddLine State, "  %over = icmp sgt i64 %count, %tot"
  AddLine State, "  br i1 %over, label %toomany, label %call"
  AddLine State, "toomany:"
  AddLine State, "  br label %fail"
  AddLine State, "call:"
  AddLine State, "  notail call void %stub(ptr %ctx, ptr %p, ptr %result, ptr %pairs, i64 %count)"
  AddLine State, "  ret void"
  AddLine State, "missing:"
  AddLine State, "  br label %fail"
  AddLine State, "fail:"
  AddLine State, "  %number = phi i64 [ 438, %missing ], [ %err, %refused ], [ 449, %toofew ], [ %many, %toomany ]"
  AddLine State, "  %number32 = trunc i64 %number to i32"
  AddLine State, "  store i32 %number32, ptr %ctx"
  AddLine State, "  %wasp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_WAS_ERROR)
  AddLine State, "  store i8 1, ptr %wasp"
  AddLine State, "  %textp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_ERR_HAS_TEXT)
  AddLine State, "  store i8 0, ptr %textp"
  EmitRunTimeSource State, "%fail."
  AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
  AddLine State, "  store i8 1, ptr %raisingp"
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Returns the characters of a name (a module's) as the elements of an IR array of i16 that ends in a 0.
Private Function NameCharacters(ByVal Name As String) As String
  Dim Index As Long
  Dim Text As String

  For Index = 1 To Len(Name)
    Text = Text & "i16 " & CStr(AscW(Mid$(Name, Index, 1)) And 65535) & ", "
  Next Index
  NameCharacters = Text & "i16 0"
End Function

'Writes what a class needs besides its procedures (Unit.IsClass): its entry (@m<c>.meta: its name (a String's
'characters, @m<c>.name), size, Class_Terminate or null, and the routine that empties its fields) and table
'(@m<c>.table, the entry's address first, then the COM vtable the object points to), the routine that makes an
'object (@m<c>.new) and the one that empties its fields (@m<c>.fields).
Private Sub EmitClassRoutines(Unit As SourceUnit, State As EmitState)
  Dim Prefix As String
  Dim Node As Long
  Dim Initialize As Long
  Dim Terminate As String
  Dim TerminateFrame As String
  Dim TerminateFree As String
  Dim TerminateCopy As String
  Dim Temp As String

  State.ClassWritten = True
  Prefix = "@m" & CStr(Unit.Index)
  Terminate = "null"
  TerminateFrame = "null"
  TerminateFree = "null"
  TerminateCopy = "null"
  Node = Unit.Nodes(Unit.Root).FirstChild
  Do While (Node <> 0)
    If ((Unit.Nodes(Node).Kind = NODE_SUB) Or (Unit.Nodes(Node).Kind = NODE_FUNCTION)) Then
      If TokenIs(Unit, Unit.Nodes(Node).Extra, "class_initialize") Then Initialize = Node
      If TokenIs(Unit, Unit.Nodes(Node).Extra, "class_terminate") Then
        Terminate = ProcedureName(Unit, Node, False)
        TerminateFrame = FrameName(Unit, Node)
        If ((FindLibraryProcedure(Unit, "strings", "stringfree") <> 0) And (FindLibraryProcedure(Unit, "strings", "stringcopy") <> 0)) Then
          TerminateFree = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
          TerminateCopy = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringcopy"), False)
        End If
      End If
    End If
    Node = Unit.Nodes(Node).NextSibling
  Loop
  AddLine State, ""
  'The class's name as a String's constant (its length, then its characters and a 0), for TypeName.
  AddLine State, Prefix & ".name = private unnamed_addr constant <{ i64, [" & CStr(Len(Unit.ModuleName) + 1) & " x i16] }> <{ i64 " & _
    CStr(Len(Unit.ModuleName)) & ", [" & CStr(Len(Unit.ModuleName) + 1) & " x i16] [" & NameCharacters(Unit.ModuleName) & "] }>, align 8"
  AddLine State, Prefix & ".meta = internal constant { ptr, i64, ptr, ptr, ptr, ptr, ptr, ptr, ptr } { ptr getelementptr (i8, ptr " & Prefix & ".name, i64 8), i64 " & _
    CStr(Unit.Nodes(Unit.Root).Size) & ", ptr " & Terminate & ", ptr " & Prefix & ".fields, ptr " & TerminateFrame & ", ptr " & Prefix & ".late, ptr " & _
    Prefix & ".visit, ptr " & TerminateFree & ", ptr " & TerminateCopy & " }"
  If State.LateBinding Then
    EmitLateTable Unit, State
  Else
    AddLine State, Prefix & ".late = internal constant [1 x " & LATE_ENTRY_TYPE & "] [" & LATE_ENTRY_TYPE & " zeroinitializer]"
  End If
  AddLine State, Prefix & ".table = internal constant { ptr, ptr, ptr, ptr } { ptr " & Prefix & ".meta, ptr null, ptr null, ptr null }"
  'New: the object, all 0, with one reference (the variable's), in the list; then its Class_Initialize. When
  'that raises an error, or there is no memory or stack for it, the object is given back without its
  'Class_Terminate (VB6, measured) and the error goes to the caller (0, with the raising flag).
  AddLine State, ""
  AddLine State, "define internal i64 " & Prefix & ".new(ptr %ctx) {"
  AddLine State, "entry:"
  'A collection first, when as many objects are alive as @ube.gc.next says (EmitCollectorRoutines).
  AddLine State, "  %live = load atomic i64, ptr @ube.obj.live monotonic, align 8"
  AddLine State, "  %due = load atomic i64, ptr @ube.gc.next monotonic, align 8"
  AddLine State, "  %collect = icmp uge i64 %live, %due"
  AddLine State, "  br i1 %collect, label %collecting, label %allocate"
  AddLine State, "collecting:"
  AddLine State, "  call void @ube.gc.collect(ptr %ctx)"
  AddLine State, "  br label %allocate"
  AddLine State, "allocate:"
  AddLine State, "  %p = call ptr @ube.heap.allocate(i64 " & CStr(Unit.Nodes(Unit.Root).Size) & ")"
  AddLine State, "  %none = icmp eq ptr %p, null"
  AddLine State, "  br i1 %none, label %nomemory, label %made"
  AddLine State, "nomemory:"
  EmitCallFailure State, ERROR_OUT_OF_MEMORY
  AddLine State, "  ret i64 0"
  AddLine State, "made:"
  AddLine State, "  %vtable = getelementptr i8, ptr " & Prefix & ".table, i64 8"
  AddLine State, "  store ptr %vtable, ptr %p"
  AddLine State, "  %countp = getelementptr i8, ptr %p, i64 8"
  AddLine State, "  store i64 1, ptr %countp"
  AddLine State, "  call void @ube.obj.link(ptr %p)"
  If (Initialize <> 0) Then
    AddLine State, "  %sp = call ptr @llvm.frameaddress.p0(i32 0)"
    AddLine State, "  %at = ptrtoint ptr %sp to i64"
    AddLine State, "  %limitp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_STACK_LIMIT)
    AddLine State, "  %limit = load i64, ptr %limitp"
    AddLine State, "  %frame = load i64, ptr " & FrameName(Unit, Initialize)
    AddLine State, "  %need = add i64 %limit, %frame"
    AddLine State, "  %deep = icmp ult i64 %at, %need"
    AddLine State, "  br i1 %deep, label %stack, label %initialize"
    AddLine State, "stack:"
    EmitCallFailure State, ERROR_OUT_OF_STACK
    AddLine State, "  br label %failed"
    AddLine State, "initialize:"
    AddLine State, "  notail call void " & ProcedureName(Unit, Initialize, False) & "(ptr %ctx, ptr %p)"
    AddLine State, "  %raisingp = getelementptr i8, ptr %ctx, i64 " & CStr(CONTEXT_RAISING)
    AddLine State, "  %raising = load i8, ptr %raisingp"
    AddLine State, "  %raised = icmp ne i8 %raising, 0"
    AddLine State, "  br i1 %raised, label %failed, label %done"
    'Only New's own reference goes: an object that Class_Initialize stored elsewhere (Me) lives on there, and
    'never runs its Class_Terminate (VB6, measured 2026-12-13: @ube.obj.markfailed).
    AddLine State, "failed:"
    AddLine State, "  %held = atomicrmw sub ptr %countp, i64 1 seq_cst"
    AddLine State, "  %alone = icmp eq i64 %held, 1"
    AddLine State, "  br i1 %alone, label %gone, label %kept"
    AddLine State, "gone:"
    AddLine State, "  call void @ube.obj.unlink(ptr %p)"
    AddLine State, "  call void @ube.obj.end(ptr %ctx, ptr %p, i1 false)"
    AddLine State, "  ret i64 0"
    AddLine State, "kept:"
    AddLine State, "  %marked = call i1 @ube.obj.markfailed(ptr %p)"
    AddLine State, "  ret i64 0"
    AddLine State, "done:"
  End If
  AddLine State, "  %value = ptrtoint ptr %p to i64"
  AddLine State, "  ret i64 %value"
  AddLine State, "}"
  'Its fields, in the order they are declared, then the Static variables of its procedures in the order of the
  'source (VB6, measured 2026-12-12 and 2026-12-13): their Strings are given back, their objects lose a
  'reference; an array's elements in their order, then a dynamic array's block; a record's members (also a
  'Variant's) through its Type's free routine.
  AddLine State, ""
  AddLine State, "define internal void " & Prefix & ".fields(ptr %ctx, ptr %me) {"
  AddLine State, "entry:"
  EmitFieldPlaces Unit, State
  Node = NextClassField(Unit, 0)
  Do While (Node <> 0)
    If (Unit.Nodes(Node).Bounds = DYNAMIC_BOUNDS) Then
      If ElementsNeedRelease(Unit, Node) Then EmitReleaseDynamicElements Unit, State, Node, "%f" & CStr(Node)
      AddLine State, "  call i32 @ube.array.erase(ptr %f" & CStr(Node) & ", ptr null)"
    ElseIf (Unit.Nodes(Node).Bounds <> 0) Then
      If ElementsNeedRelease(Unit, Node) Then EmitReleaseElements Unit, State, Node, "%f" & CStr(Node), "0", CStr(Unit.Nodes(Node).Size \ ElementBytes(Unit, Node)), False
    ElseIf (Unit.Nodes(Node).Flags = TYPE_RECORD) Then
      If RecordNeedsRoutines(Unit, Unit.Nodes(Node).Record) Then EmitFreeRecords Unit, State, Unit.Nodes(Node).Record, "%f" & CStr(Node), 1
    ElseIf (Unit.Nodes(Node).Flags = TYPE_STRING) Then
      If (Len(State.FreeName) = 0) Then State.FreeName = CalledName(Unit, State, FindLibraryProcedure(Unit, "strings", "stringfree"), False)
      Temp = NewTemp(State)
      AddLine State, "  " & Temp & " = load i64, ptr %f" & CStr(Node)
      EmitFree State, Temp
    ElseIf (Unit.Nodes(Node).Flags = TYPE_OBJECT) Then
      Temp = NewTemp(State)
      AddLine State, "  " & Temp & " = load i64, ptr %f" & CStr(Node)
      AddLine State, "  call void @ube.obj.release(ptr %ctx, i64 " & Temp & ")"
    End If
    Node = NextClassField(Unit, Node)
  Loop
  AddLine State, "  ret void"
  AddLine State, "}"
  EmitVisitRoutine Unit, State
End Sub

'Writes a class's visit routine (@m<c>.visit(object, mode), EmitCollectorRoutines): every object its fields
'hold (the Static variables of its procedures too), also in Variants, records and arrays (fixed and dynamic) of
'them, goes to @ube.gc.child with the mode.
Private Sub EmitVisitRoutine(Unit As SourceUnit, State As EmitState)
  Dim Node As Long

  AddLine State, ""
  AddLine State, "define internal void @m" & CStr(Unit.Index) & ".visit(ptr %me, i64 %mode) {"
  AddLine State, "entry:"
  Node = NextClassField(Unit, 0)
  Do While (Node <> 0)
    If CanHoldObject(Unit, Node, 0) Then
      AddLine State, "  %f" & CStr(Node) & " = getelementptr i8, ptr %me, i64 " & CStr(Unit.Nodes(Node).Offset)
      EmitVisitPlace Unit, State, Node, "%f" & CStr(Node), True
    End If
    Node = NextClassField(Unit, Node)
  Loop
  AddLine State, "  ret void"
  AddLine State, "}"
End Sub

'Tells whether a field or a record's member (Member: its Dim) can hold an object: an object, a Variant, or a
'record (or array) with one in it, Depth records down (a Type cannot hold itself; the search ends at 1000).
Private Function CanHoldObject(Unit As SourceUnit, ByVal Member As Long, ByVal Depth As Long) As Boolean
  Dim Inner As Long

  If (Depth > 1000) Then Exit Function
  If (Unit.Nodes(Member).Flags = TYPE_OBJECT) Then
    CanHoldObject = True
  ElseIf (Unit.Nodes(Member).Flags = TYPE_RECORD) Then
    If IsVariantRecord(Unit, Unit.Nodes(Member).Record) Then
      CanHoldObject = True
      Exit Function
    End If
    Inner = Unit.Nodes(Unit.Nodes(Member).Record).FirstChild
    Do While (Inner <> 0)
      If (Unit.Nodes(Inner).Kind = NODE_DIM) Then
        If CanHoldObject(Unit, Inner, (Depth + 1)) Then
          CanHoldObject = True
          Exit Function
        End If
      End If
      Inner = Unit.Nodes(Inner).NextSibling
    Loop
  End If
End Function

'Writes the visit (EmitVisitRoutine) of what a field or member holds (Member: its Dim; Place: its address):
'Whole, the field or member itself (all elements of an array, a dynamic one's from its block); else one element
'or a plain field: its object, or the objects of its record.
Private Sub EmitVisitPlace(Unit As SourceUnit, State As EmitState, ByVal Member As Long, ByVal Place As String, ByVal Whole As Boolean)
  Dim Name As String
  Dim Label As String
  Dim Loop1 As String
  Dim Element As String
  Dim Stride As Long

  If (Unit.Nodes(Member).Flags = TYPE_RECORD) Then Stride = Unit.Nodes(Unit.Nodes(Member).Record).Size Else Stride = 8
  If (Whole And (Unit.Nodes(Member).Bounds = DYNAMIC_BOUNDS)) Then
    'A dynamic array: its block (null before ReDim) has the number of elements at 8 and their address at 32.
    Name = NewTemp(State)
    Label = Mid$(Name, 2)
    AddLine State, "  " & Name & ".block = load ptr, ptr " & Place
    AddLine State, "  " & Name & ".has = icmp ne ptr " & Name & ".block, null"
    AddLine State, "  br i1 " & Name & ".has, label %" & Label & ".count, label %" & Label & ".after"
    AddLine State, Label & ".count:"
    AddLine State, "  " & Name & ".totalp = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_TOTAL)
    AddLine State, "  " & Name & ".total = load i64, ptr " & Name & ".totalp"
    AddLine State, "  " & Name & ".datap = getelementptr i8, ptr " & Name & ".block, i64 " & CStr(BLOCK_DATA)
    AddLine State, "  " & Name & ".data = load ptr, ptr " & Name & ".datap"
    AddLine State, "  " & Name & ".any = icmp ne i64 " & Name & ".total, 0"
    AddLine State, "  br i1 " & Name & ".any, label %" & Label & ".elements, label %" & Label & ".after"
    AddLine State, Label & ".elements:"
    Loop1 = EmitLoopStart(State)
    Element = NewTemp(State)
    AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(Stride)
    AddLine State, "  " & Element & " = getelementptr i8, ptr " & Name & ".data, i64 " & Element & ".at"
    EmitVisitPlace Unit, State, Member, Element, False
    EmitLoopEnd State, Loop1, Name & ".total"
    AddLine State, "  br label %" & Label & ".after"
    AddLine State, Label & ".after:"
  ElseIf (Whole And (Unit.Nodes(Member).Bounds <> 0)) Then
    Loop1 = EmitLoopStart(State)
    Element = NewTemp(State)
    AddLine State, "  " & Element & ".at = mul i64 " & Loop1 & ".i, " & CStr(Stride)
    AddLine State, "  " & Element & " = getelementptr i8, ptr " & Place & ", i64 " & Element & ".at"
    EmitVisitPlace Unit, State, Member, Element, False
    EmitLoopEnd State, Loop1, CStr(Unit.Nodes(Member).Size \ Stride)
  ElseIf (Unit.Nodes(Member).Flags = TYPE_OBJECT) Then
    Name = NewTemp(State)
    AddLine State, "  " & Name & " = load i64, ptr " & Place
    AddLine State, "  call void @ube.gc.child(i64 " & Name & ", i64 %mode)"
  Else
    EmitVisitRecord Unit, State, Unit.Nodes(Member).Record, Place
  End If
End Sub

'Writes the visit of the objects a record (TypeNode) at Base holds: a Variant's object (VarType 9), or its
'members' (EmitVisitPlace).
Private Sub EmitVisitRecord(Unit As SourceUnit, State As EmitState, ByVal TypeNode As Long, ByVal Base As String)
  Dim Member As Long
  Dim Name As String
  Dim Label As String

  If IsVariantRecord(Unit, TypeNode) Then
    Name = NewTemp(State)
    Label = Mid$(Name, 2)
    AddLine State, "  " & Name & ".kind = load i16, ptr " & Base
    AddLine State, "  " & Name & ".isobject = icmp eq i16 " & Name & ".kind, " & CStr(VARIANT_OBJECT)
    AddLine State, "  br i1 " & Name & ".isobject, label %" & Label & ".object, label %" & Label & ".done"
    AddLine State, Label & ".object:"
    AddLine State, "  " & Name & ".numberp = getelementptr i8, ptr " & Base & ", i64 8"
    AddLine State, "  " & Name & ".o = load i64, ptr " & Name & ".numberp"
    AddLine State, "  call void @ube.gc.child(i64 " & Name & ".o, i64 %mode)"
    AddLine State, "  br label %" & Label & ".done"
    AddLine State, Label & ".done:"
    Exit Sub
  End If
  Member = Unit.Nodes(TypeNode).FirstChild
  Do While (Member <> 0)
    If (Unit.Nodes(Member).Kind = NODE_DIM) Then
      If CanHoldObject(Unit, Member, 0) Then
        Name = NewTemp(State)
        AddLine State, "  " & Name & " = getelementptr i8, ptr " & Base & ", i64 " & CStr(Unit.Nodes(Member).Offset)
        EmitVisitPlace Unit, State, Member, Name, True
      End If
    End If
    Member = Unit.Nodes(Member).NextSibling
  Loop
End Sub

'Returns the IR that ends the program's objects after Main and its own (@ube.program.end, called by the
'start-up code): every object still there ends newest first, also one that another still holds, whatever
'module variable or array holds it (VB6, measured 2026-12-12: an object made after the one holding it ends
'before it), through @ube.obj.leftovers; that includes objects that hold each other. Then what EmitProgram noted
'(ProgramEndCalls): the files' buffers are written out, after the objects, which may still write to them.
Public Function EmitProgramEnd() As String
  EmitProgramEnd = "define void @ube.program.end(ptr %ctx) {" & vbLf & "entry:" & vbLf & "  call void @ube.obj.leftovers(ptr %ctx)" & vbLf & _
    ProgramEndCalls & "  ret void" & vbLf & "}" & vbLf
End Function

'Returns the IR type of an array: its elements in a row (Size bytes in all).
Private Function ArrayIRType(Unit As SourceUnit, ByVal DimNode As Long) As String
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    ArrayIRType = "[" & CStr(Unit.Nodes(DimNode).Size \ Unit.Nodes(Unit.Nodes(DimNode).Record).Size) & " x " & RecordIRType(Unit, Unit.Nodes(DimNode).Record) & "]"
  Else
    ArrayIRType = "[" & CStr(Unit.Nodes(DimNode).Size \ (TypeBits(Unit.Nodes(DimNode).Flags) \ 8)) & " x " & IRType(Unit.Nodes(DimNode).Flags) & "]"
  End If
End Function

'Returns the IR type of one element of an array.
Private Function ElementIRType(Unit As SourceUnit, ByVal DimNode As Long) As String
  If (Unit.Nodes(DimNode).Flags = TYPE_RECORD) Then
    ElementIRType = RecordIRType(Unit, Unit.Nodes(DimNode).Record)
  Else
    ElementIRType = IRType(Unit.Nodes(DimNode).Flags)
  End If
End Function

'Returns the IR type of a record: its bytes (members are reached by their offsets).
Private Function RecordIRType(Unit As SourceUnit, ByVal TypeNode As Long) As String
  RecordIRType = "[" & CStr(Unit.Nodes(TypeNode).Size) & " x i8]"
End Function

'Returns the address of what a checked name or assignment target refers to: its variable's, moved to its
'member when it has one (NameAddress); an array's element's, worked out already (EmitIndex).
Private Function ReferenceAddress(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  If ((Unit.Nodes(Node).Kind = NODE_INDEX) Or (Unit.Nodes(Node).Kind = NODE_MEMBER)) Then
    ReferenceAddress = State.Values(Node)
    Exit Function
  ElseIf ((Unit.Nodes(Node).Kind = NODE_ASSIGNMENT) Or (Unit.Nodes(Node).Kind = NODE_SET)) Then
    If (Unit.Nodes(Node).Index <> 0) Then
      ReferenceAddress = State.Values(Unit.Nodes(Node).Index)
      Exit Function
    End If
  End If
  ReferenceAddress = NameAddress(Unit, State, Node)
End Function

'Returns the address of a node's variable (Link), moved by Offset to its member: of a name, an assignment's
'target, or an element of an array in a record (where the array starts).
Private Function NameAddress(Unit As SourceUnit, State As EmitState, ByVal Node As Long) As String
  If IsClassMember(Unit, Unit.Nodes(Node).Member) Then
    'A field of an object: its place was worked out where the statement reads or stores it (EmitObjectPlace).
    NameAddress = State.Places(Node)
    Exit Function
  End If
  NameAddress = VariablePlace(Unit, State, Unit.Nodes(Node).Link, Unit.Nodes(Node).Offset)
End Function

'Returns the address of a variable (DimNode) moved by Offset bytes (to a member of a record).
Private Function VariablePlace(Unit As SourceUnit, State As EmitState, ByVal DimNode As Long, ByVal Offset As Long) As String
  Dim Name As String
  Dim Base As String

  Base = VariableName(Unit, DimNode)
  If (Unit.Nodes(DimNode).Link = PLACE_ADDRESS) Then
    'The place of a With on a record that is used itself holds the record's address.
    Name = NewTemp(State)
    AddLine State, "  " & Name & ".base = load ptr, ptr " & Base
    Base = Name & ".base"
  End If
  If (Offset = 0) Then
    VariablePlace = Base
    Exit Function
  End If
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = getelementptr i8, ptr " & Base & ", i64 " & CStr(Offset)
  VariablePlace = Name
End Function

'Returns the IR type of a type: iN for a whole number (a String's address too), float and double for Single and
'Double.
Private Function IRType(ByVal TypeCode As Long) As String
  If (TypeCode = TYPE_SINGLE) Then
    IRType = "float"
  ElseIf (TypeCode = TYPE_DOUBLE) Or (TypeCode = TYPE_DATE) Then
    IRType = "double"
  Else
    IRType = "i" & CStr(TypeBits(TypeCode))
  End If
End Function

'Returns the IR constant 0 of a type.
Private Function ZeroOf(ByVal TypeCode As Long) As String
  If IsFloatType(TypeCode) Then ZeroOf = "0.0" Else ZeroOf = "0"
End Function

'Returns a value of a type just loaded (Name) as an expression gives it: a whole number carried in 64 bits (Byte
'has no sign), a Long128, Single or Double as it is (CarryOf).
Private Function Widened(State As EmitState, ByVal Name As String, ByVal TypeCode As Long) As String
  If (IsFloatType(TypeCode) Or (TypeCode = TYPE_LONG128) Or (TypeBits(TypeCode) = 64)) Then
    Widened = Name
    Exit Function
  End If
  If TypeIsSigned(TypeCode) Then
    AddLine State, "  " & Name & ".wide = sext " & IRType(TypeCode) & " " & Name & " to i64"
  Else
    AddLine State, "  " & Name & ".wide = zext " & IRType(TypeCode) & " " & Name & " to i64"
  End If
  Widened = Name & ".wide"
End Function

'Returns a whole number a routine gave (Name, of the IR type Given: i64 or narrower, signed) carried in 64 bits.
Private Function WidenedResult(State As EmitState, ByVal Name As String, ByVal Given As String) As String
  If (Given = "i64") Then
    WidenedResult = Name
    Exit Function
  End If
  AddLine State, "  " & Name & ".wide = sext " & Given & " " & Name & " to i64"
  WidenedResult = Name & ".wide"
End Function

'Returns the IR type the whole number of an expression node is carried in once EmitNodeConversion has made it
'the kind its user wants: i128 for a Long128 (the Wanted it is converted to, else its Numeric), else i64. Until
'0.0.208 every whole number was carried in 128 bits, which made LLVM's InstCombine about four times slower (T34
'b6, measured 2026-12-16).
Private Function CarryOf(Unit As SourceUnit, ByVal Node As Long) As String
  Dim Numeric As Long
  Dim Wanted As Long

  If (Unit.Nodes(Node).Kind = NODE_ARGUMENT) Then
    'An argument with no parameter (an index, a dimension, a Poke's value: EmitMemoryArgument) passes its
    'expression's value on; an address is made an i64. One with a parameter is made its type (EmitArgument).
    If ((Unit.Nodes(Node).Link = 0) And (Unit.Nodes(Node).Flags <> ARGUMENT_ADDRESS) And (Unit.Nodes(Node).Flags <> ARGUMENT_BY_REFERENCE) And (Unit.Nodes(Node).Flags <> ARGUMENT_ARRAY)) Then
      CarryOf = CarryOf(Unit, Unit.Nodes(Node).FirstChild)
    Else
      CarryOf = "i64"
    End If
    Exit Function
  End If
  Numeric = Unit.Nodes(Node).Numeric
  Wanted = Unit.Nodes(Node).Wanted
  CarryOf = "i64"
  If ((IsFloatType(Numeric) Or IsFloatType(Wanted) Or (Numeric = TYPE_CURRENCY) Or (Wanted = TYPE_CURRENCY)) And (Numeric <> Wanted)) Then
    'Converted (EmitConvert): to what is wanted, a whole number when nothing is.
    If (Wanted = TYPE_LONG128) Then CarryOf = "i128"
  ElseIf (Wanted = TYPE_LONG128) Or ((Wanted <> WANTED_BYTE_OF_BOOLEAN) And (Numeric = TYPE_LONG128)) Then
    CarryOf = "i128"
  End If
End Function

'Returns the IR type an expression node makes its whole number in, before EmitNodeConversion makes it the kind its
'user wants (CarryOf): i128 for a Long128 (its Numeric), else i64.
Private Function OwnCarry(Unit As SourceUnit, ByVal Node As Long) As String
  If (Unit.Nodes(Node).Numeric = TYPE_LONG128) Then OwnCarry = "i128" Else OwnCarry = "i64"
End Function

'Returns the IR type a whole number of a type is carried in: i128 for a Long128, else i64.
Private Function CarryOfType(ByVal TypeCode As Long) As String
  If (TypeCode = TYPE_LONG128) Then CarryOfType = "i128" Else CarryOfType = "i64"
End Function

'Returns the number of bits of a carry (i64 or i128).
Private Function CarryBits(ByVal Carry As String) As Long
  CarryBits = CLng(Mid$(Carry, 2))
End Function

'Returns a node's whole number carried as Carry: an i64 sign-extended to i128 when Carry is i128 and the node's
'own is not. Never narrows: a node carried in 128 bits is checked by its user before it is cut (EmitFitsTest).
Private Function ValueAs(Unit As SourceUnit, State As EmitState, ByVal Node As Long, ByVal Carry As String) As String
  ValueAs = CarriedAs(State, State.Values(Node), CarryOf(Unit, Node), Carry)
End Function

'Returns a whole number (Value, carried as From) carried as Carry: sign-extended from i64 to i128, or the same.
Private Function CarriedAs(State As EmitState, ByVal Value As String, ByVal From As String, ByVal Carry As String) As String
  Dim Name As String

  If ((From = Carry) Or (CarryBits(From) > CarryBits(Carry))) Then
    CarriedAs = Value
    Exit Function
  End If
  Name = NewTemp(State)
  AddLine State, "  " & Name & " = sext " & From & " " & Value & " to " & Carry
  CarriedAs = Name
End Function

'Writes the test whether a whole number (Value, carried as Carry) fits a whole-number type and returns the IR i1
'of it: Name.fits, or true when every value of the carry fits the type.
Private Function EmitFitsTest(State As EmitState, ByVal Name As String, ByVal Value As String, ByVal Carry As String, ByVal TypeCode As Long) As String
  If (CarryBits(Carry) <= TypeBits(TypeCode)) Then
    EmitFitsTest = "true"
    Exit Function
  End If
  AddLine State, "  " & Name & ".low = icmp sge " & Carry & " " & Value & ", " & TypeSmallest(TypeCode)
  AddLine State, "  " & Name & ".high = icmp sle " & Carry & " " & Value & ", " & TypeLargest(TypeCode)
  AddLine State, "  " & Name & ".fits = and i1 " & Name & ".low, " & Name & ".high"
  EmitFitsTest = Name & ".fits"
End Function

'Writes Name, a whole number (Value, carried as Carry, already checked to fit) made Bits bits: cut, sign-extended
'(an i64 for a Long128), or the same (LLVM has no trunc to the same size).
Private Sub EmitCutTo(State As EmitState, ByVal Name As String, ByVal Value As String, ByVal Carry As String, ByVal Bits As Long)
  If (CarryBits(Carry) = Bits) Then
    AddLine State, "  " & Name & " = bitcast " & Carry & " " & Value & " to " & Carry
  ElseIf (CarryBits(Carry) < Bits) Then
    AddLine State, "  " & Name & " = sext " & Carry & " " & Value & " to i" & CStr(Bits)
  Else
    AddLine State, "  " & Name & " = trunc " & Carry & " " & Value & " to i" & CStr(Bits)
  End If
End Sub

'Writes Name, a whole number (Value, carried as Carry, already checked to fit) made the IR type of a
'whole-number type (EmitCutTo).
Private Sub EmitNarrow(State As EmitState, ByVal Name As String, ByVal Value As String, ByVal Carry As String, ByVal TypeCode As Long)
  EmitCutTo State, Name, Value, Carry, TypeBits(TypeCode)
End Sub

'Returns a new %t name for an IR value.
Private Function NewTemp(State As EmitState) As String
  State.Temp = (State.Temp + 1)
  NewTemp = "%t" & CStr(State.Temp)
End Function

'Adds a line to the IR, making room as needed.
Private Sub AddLine(State As EmitState, ByVal Text As String)
  If (State.Count > UBound(State.Lines)) Then ReDim Preserve State.Lines(0 To (State.Count * 2&)) As String
  State.Lines(State.Count) = Text
  State.Count = (State.Count + 1)
End Sub

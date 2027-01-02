VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CodeGen"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Writes the LLVM code of one module. One CodeGen per module; it only reads the Compilation.
'
' Every UBE procedure is  i32 @"Module.Name"(ptr %tb, <parameters>, [ptr %result]).
' The i32 is the status: 0 no error, 1 an error is pending in the thread block %tb, 2 End is running.
' After every call the status is checked; a failure goes to the statement's error block, which frees
' the statement's temporary strings and goes on to the procedure's error dispatch (On Error) or to
' its fail block, which frees every local and returns the status.
Option Explicit

Private c As Compilation
Private m As SourceModule
Private mIdx As Long
Private d As Diagnostics

Private mOut As TextBuilder        ' the whole module
Private mFuncs As TextBuilder      ' extra functions (CallNew entries)
Private mConsts As TextBuilder     ' string constants
Private mCallbacks As String ' "|symbol|" of every AddressOf thunk written into this module
Private mDeclared As String        ' |symbol| of every declaration already written
Private mImports As String         ' lib|entry lines of the Declares used
Private mStrCount As Long
Private Const LONG_TEXT As Long = 64
Private mLongTexts() As String          ' the texts of LONG_TEXT characters or more that have a constant, and its name
Private mLongNames() As String
Private mLongCount As Long
Private mTmp As Long
Private mLabel As Long
Private mThunks As Long
Private mLate As String            ' "name|" of every member the module calls by name (compiler/DESIGN.md "Late binding"); "." default members, "#" For Each, "*" any; Driver adds "@"
Private mItemHold As String        ' the last VariantItem: its place for what an object gives
Private mInCopy As String          ' the last VariantHolder: an i1, "what it found is inside a temporary" ("" never)
Private mGiven As String           ' an adapter being written: the slots whose contents its call hands over
Private mNeedObjHelpers As Boolean ' the module uses @ube.addref, @ube.release, @ube.ident
Private mNeedPart As Boolean       ' and @ube.part

' ---- the procedure being written
Private mBody As TextBuilder
Private mAlloca As TextBuilder
Private mInit As TextBuilder
Private mOpen As Boolean           ' the current block has no terminator yet
Private mProc As Long              ' its node
Private mIsFunction As Boolean
Private mResultType As Long
Private mHasHandler As Boolean
Private mProcFailed As Boolean

Private mLName() As String
Private mLType() As Long
Private mLSlot() As String
Private mLOwned() As Boolean       ' a String the procedure must free (local, ByVal parameter)
Private mLConst() As Long          ' node of a local Const, else 0
Private mLNew() As Boolean          ' Dim x As New Class: made on first use
Private mLRef() As Boolean          ' a ByRef Variant parameter, or a ParamArray (its elements): may be a reference (MayRef)
Private mByCopy As Boolean          ' the next ArgValue is the value of a Property Let or Set: always a copy (as VB6)
Private mBorrow As Boolean          ' the next ArgValue may lend what a variable holds: nothing worked out later changes it
Private mLShared() As Boolean       ' a Static local: other threads (and other calls) see it too
Private mLDecl() As Long           ' the ND_DIM of a local array (its bounds when fixed), else 0
Private mLCount As Long

Private mStmt As Long              ' number of the current statement
Private mStmtCount As Long
Private mNextTarget() As String    ' per statement: where On Error Resume Next goes on
Private mStmtErr As String         ' error block of the current statement
Private mLine As String            ' the last line number written before this place in the procedure (Erl), else 0
Private mStmtLine As String        ' the same where the current statement started
Private mHasLines As Boolean       ' the procedure has line numbers
Private mTemps() As String         ' temporary string slots of the current statement
Private mTempKind() As Long         ' per temporary of the statement: SK_STRING, SK_OBJECT, SK_ARRAY or SK_LOCK
Private mSlotKind() As Long         ' per temporary slot of the procedure (by number): its SK_ kind
Private mGoSubCount As Long         ' the GoSub statements of the procedure so far
Private mTests As String                ' the comparisons that are only tested: "|node|node|" (MarkTests)
Private mSetValue As Long               ' the value expression of the last Set statement (VariantArg)
Private mChosen() As String     ' GenIIf: the Variants it made of numbers in this statement (their addresses),
Private mChosenValue() As String ' the number each holds, of type mChosenType, and the types of its two choices
Private mChosenType() As Long
Private mChosenOf() As Long
Private mChosenCount As Long
Private mExplicit As Long       ' 1 while a conversion function (CInt ...) reads a Variant argument, else 0
Private mFixBack As String          ' the call being made: "address,length,slot|" per String * n given ByRef
' Storage of a Type or String * n larger than HEAP_LOCAL is on the heap, not the stack (AllocUdt): made
' when the procedure starts, before anything else, and freed on both ways out.
Private Const HEAP_LOCAL As Long = 65536
Private Const SMALL_LOCAL As Long = 256
Private mRaises As Long            ' how many CallAtHome has written in this module
Private mObjects As String         ' its arguments that may be or hold objects of other programs: number:kind:type;... (NoteObject)
Private mFrameBytes As Long         ' the storage in the frame so far: beyond HEAP_LOCAL only what is smaller than SMALL_LOCAL goes there
Private Const TA_ARGS As Long = 32     ' the first argument in CallNew's block, 24 bytes each (Runtime.ThreadArgs)
Private Const TR_RESULT As Long = 32   ' the result in a thread's record (Runtime.ThreadStart)
Private mHeapCount As Long
Private mHeapName() As String       ' the storage's address (an SSA value of the entry block)
Private mHeapSize() As Long
Private mGoSubList As String        ' the slot of the procedure's GoSub return points ("": none yet)
Private mGoSubSite As String        ' the slot Return puts the number of the GoSub to go back to in
Private mTempCount As Long
Private mTempSlots As Long

Private mUserLabels As String      ' |name| of the labels of the procedure
Private mHandlerLabels() As String ' label names used by On Error GoTo, by id
Private mHandlerCount As Long

' kinds of slots that are freed (temporaries, locals)
Private Const SK_STRING As Long = 0
Private Const SK_OBJECT As Long = 1
Private Const SK_ARRAY As Long = 2
Private Const SK_LOCK As Long = 3      ' an array descriptor locked by a ByRef element argument
Private Const SK_PLAIN As Long = 4     ' a pointer that is not freed (a With's address of a Type)
Private Const SK_GOSUB As Long = 5     ' the call's GoSub return points (Runtime.GoSubPush)
Private Const SK_VARIANT As Long = 6   ' the 24 bytes of a Variant (not a pointer)
Private Const SK_DECL As Long = 8      ' what a call of a Declare has converted (std-lib's Declares)
Private Const SK_SYNC As Long = 9      ' an object whose lock is held (SyncLock)
Private Const SK_UNLOCKED As Long = 10 ' a lock that the statement has given back already; only its error block still looks (ReleaseLocks)
Private Const SK_UDT As Long = 16      ' + the index of a user-defined type: storage of that type (not a pointer)

Private mHere As Boolean           ' the call being made is of a Declare that this program answers itself (IsVbRuntime)
Private mWide As Boolean           ' the call being made is of a Declare Unicode: texts look there as they do here
' An argument of a call of a Declare, worked out but not yet in the form the other side has (GetDeclArg, HandOver)
Private Type DeclArg
    Kind As Long        ' DA_
    Value As String     ' DA_PLAIN: the operand with its LLVM type (i64 %t5); else a pointer, see DA_
    Units As Long       ' DA_TEXT: -1, or how many characters are at Value
    Back As String      ' DA_TEXT: the address of the variable the text goes back to (none: "")
    Fixed As Long       ' DA_TEXT: the n of that variable when it is a String * n
    Ty As Long          ' DA_PLACE, DA_BYVALUE: the type at Value
End Type
Private Const DA_PLAIN As Long = 0
Private Const DA_TEXT As Long = 1       ' a ByVal String: Value is the String, or with Units the address of its characters
Private Const DA_PLACE As Long = 2      ' the address of a value that looks different on the other side: Value is its address here
Private Const DA_BYVALUE As Long = 3    ' a Type passed by value, as C passes a struct: Value is its address

Private Const EVENT_BYTES As Long = 120  ' what Carry.EventComes writes: 8 * (EVENT_TOP + 1) there
Private Const TB_OWN As Long = 160      ' where the PerThread variables start in the thread block: Runtime's TB_SIZE
Private Const TB_LIMIT As Long = 112    ' the lowest address the thread's stack may reach, and the one for Class_Terminate near it (Runtime)
Private Const TB_LOWEST As Long = 120
Private Const TB_FREEING As Long = 152  ' 2: the next object is freed though the stack is low (Runtime.ObjLater)
Private Const TERMINATE_ROOM As Long = 65536   ' the stack that is kept for each Class_Terminate

' With blocks of the procedure (compiler/DESIGN.md "With"), by number
Private mWithNode() As Long        ' its ND_WITH
Private mWithTy() As Long          ' the type its .Name sees: a class or a Type
Private mWithObj() As String       ' an object: the procedure slot that holds it (owned)
Private mWithPtr() As String       ' a Type: the slot that holds its address (null when not set)
Private mWithStore() As String     ' a Type that was a value: its storage (a procedure slot), else ""
Private mWithLocks() As String     ' the array lock slots it holds, "|" between them
Private mWithCount As Long
' For Each loops and SyncLock blocks of the procedure (compiler/DESIGN.md "For Each", "SyncLock"), by number
Private mEachNode() As Long        ' its ND_FOREACH
Private mEachHeld() As String      ' the slots it holds: "kind:slot|" (the locks and its own copy of the array)
Private mEachCount As Long
Private mEachSync() As String      ' of a SyncLock, which is held as a For Each is: "the slot with the object locked|the one while an error's handler runs"
Private mEachFirst() As Long       ' and its first and last statement
Private mEachLast() As Long
Private mHasAsm As Boolean         ' the procedure has an Asm block
Private mResumeLabels As String    ' labels a Resume goes to: "|a|b|"
Private mHasGoSub As Boolean

Private mWithPath As String        ' the With and For Each blocks around the statement being made: ".n.m." (numbers)
' A record of a variable for the debugger (DebugTalk DV_).
' What the Immediate window can use of std-lib besides DebugEval's own functions: Module.Procedure, or Class
Private Const DEBUG_CONSOLE As String = "App Collection"
Private Const DEBUG_FORMS As String = "Screen Clipboard StdFont StdPicture VBGlobal.Load VBGlobal.Unload VBGlobal.Forms VBGlobal.LoadPicture FormData.LoadElement " & _
    "Interaction.DoEvents Interaction.Beep Desktop.MsgBox Desktop.InputBox"
Private Const EDIT_ROOM As Long = 4194304        ' with -edit the debugger's map has so much more, for the lines of changed procedures (PatchMaker.MAP_ROOM)
Private Const DEBUG_ENTRY As String = "{ ptr, ptr, i64, i64, ptr, i64, i64, ptr, ptr, i64, i64, i64 }"
Private Const FIELD_ENTRY As String = "{ ptr, ptr, i64, i64, i64, ptr, i64, i64, ptr }"
Private mFieldTables As Boolean    ' this module has the tables of WriteFieldTables
Private mLateOwner As Long           ' LateAdapter: the module of the procedure, or -1
Private mLateUse() As String       ' GenerateLate: per procedure, what LateUse gave for it
Private mRefusals As String        ' GenerateLate: "|number|" of every Refusal that is written
Private mCollectPath As String     ' the same while CollectLabels walks
Private mJumps As String           ' CollectLabels: every jump to a label, "label=path of the jump|"
Private mEntered As String         ' the blocks that a jump from outside them goes into, "|n|m|"
Private mJumpedOut As String       ' the blocks that a GoTo, GoSub or Resume leaves
Private mHasHandlerLabel As Boolean ' the procedure has an On Error GoTo label
Private mEachFlag() As String      ' of a For Each that is entered so: the slot that says whether it runs
Private mLoopDo As Boolean         ' the innermost loop is a Do or While
Private mInTest As Boolean         ' the test of such a loop, or of an If in it, is being made
Private mVersion As Boolean        ' the procedure is another version of the library's (Compilation.MakeVersions)
Private mAsked As Boolean          ' it calls the functions that are written in the Immediate window (DebugEval.BuiltIn): they are the program's calls
Private mShare As Boolean          ' the program has threads, and this is a module of its own
Private mLabelPath As String       ' per label: "|name=path" (CollectLabels)

Private mExitFor() As String
Private mExitForCount As Long
Private mExitDo() As String
Private mExitDoCount As Long

Private mClassGen As ClassGen
Private mThreadVarsDone As Boolean
' ---- the debugger (compiler/DESIGN.md "The debugger")
Private mDbg As Boolean            ' the procedure being written has the debugger's support
Private mDbgLine As Long           ' the line of the next statement,
Private mDbgCol As Long            ' its column,
Private mDbgStop As Boolean        ' and it is one to stop at
Private mDbgSeen As Long           ' the line of the last one
Private mDbgList As TextBuilder    ' the table of the procedure's statements,
Private mDbgGo As TextBuilder      ' where Set Next Statement may go,
Private mDbgBlocks As String       ' its With and SyncLock blocks: { the one around it, 1 or 2 }
Private mDbgBlock As Long
Private mDbgBlockCount As Long
Private mDbgWithSlot() As String   ' the hidden variables for its With blocks (DebugWith)
Private mDbgWithEntry() As String
Private mDbgKeep As TextBuilder     ' with -edit, what a changed version of the procedure needs of this one: lines "slot|number of the statement|kind" (DebugKeep),
Private mDbgNames As String         ' its handlers and the statements of its GoSubs
Private mDbgJoin As Boolean         ' the next statement is an End If or End Select
Private mDbgOut As String           ' the next statement leaves a block at an Else or Case: "line of that:line where the block ends"
Private mDbgWithCount As Long
Private mDbgLines As TextBuilder   ' all lines of the module that one can stop at
Private mDbgProcs As String        ' the tables of its procedures, with -edit
Private mDbgProcCount As Long
Private mDbgLineCount As Long
Private mDbgDone As Boolean
Private mAtNode As Long            ' the statement being made (BareRefuse)
Private mWantKind() As Long        ' what the code made since ForgetWants refers to (Compilation.Take)
Private mWantAt() As Long
Private mWantCount As Long
Private mSeenProc() As Boolean     ' noted before
Private mSeenSlot() As Boolean
Private mSeenModule() As Boolean
Private mSeenClass() As Boolean
Private mSeenNamed() As Boolean
Private Const WANT_PROC As Long = 1, WANT_CLASS As Long = 2, WANT_MODULE As Long = 3, WANT_SLOT As Long = 4, WANT_NAMED As Long = 5, WANT_COM As Long = 6

' ================================================================ what is used (compiler/DESIGN.md "Only what is used")

Private Sub Want(ByVal Kind As Long, ByVal At As Long)
    If mWantCount = 0 Then
        ReDim mWantKind(0 To 63): ReDim mWantAt(0 To 63)
    ElseIf mWantCount > UBound(mWantAt) Then
        ReDim Preserve mWantKind(0 To 2 * mWantCount + 1): ReDim Preserve mWantAt(0 To 2 * mWantCount + 1)
    End If
    mWantKind(mWantCount) = Kind: mWantAt(mWantCount) = At
    mWantCount = mWantCount + 1
End Sub

Private Sub StartSeen()
    ReDim mSeenProc(0 To c.ProcCount): ReDim mSeenSlot(0 To c.SlotTotal)
    ReDim mSeenModule(0 To c.ModuleCount): ReDim mSeenClass(0 To c.ModuleCount): ReDim mSeenNamed(0 To c.ModuleCount)
    mWantCount = 0
End Sub

Private Sub WantProc(ByVal Pi As Long)
    If mSeenProc(Pi) Then Exit Sub
    mSeenProc(Pi) = True
    Want WANT_PROC, Pi
End Sub

' Class K is made: there can be objects of it.
Friend Sub WantClass(ByVal K As Long)
    If mSeenClass(K) Then Exit Sub
    mSeenClass(K) = True
    Want WANT_CLASS, K
End Sub

' Hands what was noted over to the compilation (between the rounds, on one thread).
' Its links to others: it is not needed any more (Finish does this too).
Public Sub LetGo()
    Set mClassGen = Nothing
    Set c = Nothing
End Sub

Public Sub GiveWants()
    Dim k As Long
    For k = 0 To mWantCount - 1
        c.Take mWantKind(k), mWantAt(k)
    Next
    mWantCount = 0
End Sub

' ================================================================ module

' A module is made in steps: Start, then Work for each round in which something of it is wanted, then Finish gives its text.
Public Sub Start(ByVal Comp As Compilation, ByVal ModuleIndex As Long, ByVal Diag As Diagnostics)
    Dim n As Long
    Set c = Comp
    mIdx = ModuleIndex
    ' (in a bare program an interrupt may change a variable at any time, as another thread may elsewhere)
    mShare = (c.HasThreads Or c.Bare) And Not c.Module(ModuleIndex).IsLibrary
    Set m = Comp.Module(ModuleIndex)
    Set d = Diag
    Set mOut = New TextBuilder
    Set mFuncs = New TextBuilder
    Set mConsts = New TextBuilder
    mDeclared = "|"
    mCallbacks = "|"
    If c.TargetLinux Then
        mOut.AppendLine "target triple = ""x86_64-pc-linux-gnu"""
    Else
        mOut.AppendLine "target triple = ""x86_64-pc-windows-msvc"""
    End If
    mOut.AppendLine FunctionAttributes()
    StartSeen
    ' module variables (a patch finds them all, and LLVM must not know what is written to them: compiler/DESIGN.md "Changing code in break mode")
    Dim isOpen As Boolean
    isOpen = c.Edits
    n = m.A(m.RootNode)
    Do While n <> 0
        If m.Kind(n) = ND_DIM And m.Text2(n) <> "const" And Not m.IsClass And (m.Flags(n) And DF_PERTHREAD) = 0 Then
            Dim linkage As String
            If (m.Flags(n) And DF_PUBLIC) <> 0 Or isOpen Then linkage = "" Else linkage = "internal "
            If c.Bare Then CheckBareVar n
            If IsBareArray(m, n) Then
                mOut.AppendLine SymRef(c.EditSymbol(m, m.SymbolName & "." & m.Text(n))) & " = " & linkage & "global " & BareStorage(m, n, False)
            ElseIf IsInline(m.TypeId(n)) Then
                ' a user-defined type or String * n: the variable is its storage
                mOut.AppendLine SymRef(c.EditSymbol(m, m.SymbolName & "." & m.Text(n))) & " = " & linkage & "global " & _
                    StorageType(m.TypeId(n)) & " zeroinitializer, align " & c.StoreAlign(m.TypeId(n))
            Else
                mOut.AppendLine SymRef(c.EditSymbol(m, m.SymbolName & "." & m.Text(n))) & " = " & linkage & "global " & _
                    IrType(m.TypeId(n)) & " " & ZeroOf(m.TypeId(n)) & ", align " & VarAlign(m.TypeId(n))
            End If
            mDeclared = mDeclared & m.SymbolName & "." & LCase$(m.Text(n)) & "|"
        End If
        If c.Bare And m.Kind(n) = ND_DIM And (m.Flags(n) And DF_PERTHREAD) <> 0 Then d.Add m.FileName, m.NodeLine(n), m.Text(n) & " is PerThread, but a bare program has no threads"
        n = m.NextNode(n)
    Loop
    ' the Static locals of a standard module's procedures (Compilation "Static locals"), the object of a predeclared class
    Dim sv As Long
    If isOpen Then linkage = "" Else linkage = "internal "
    For sv = 0 To c.VarCount - 1
        If c.VarModule(sv) = mIdx And c.VarIsStatic(sv) Then
            n = c.VarNode(sv)
            If (m.Flags(n) And DF_PERTHREAD) <> 0 Then
                ' (in the thread's block)
            ElseIf c.VarIsSelf(sv) Then
                mOut.AppendLine SymRef(c.VarSymbol(sv)) & " = global ptr null, align 8"
            ElseIf IsBareArray(m, n) Then
                mOut.AppendLine SymRef(c.VarSymbol(sv)) & " = " & linkage & "global " & BareStorage(m, n, False)
            ElseIf IsInline(m.TypeId(n)) Then
                mOut.AppendLine SymRef(c.VarSymbol(sv)) & " = " & linkage & "global " & _
                    StorageType(m.TypeId(n)) & " zeroinitializer, align " & c.StoreAlign(m.TypeId(n))
            Else
                mOut.AppendLine SymRef(c.VarSymbol(sv)) & " = " & linkage & "global " & _
                    IrType(m.TypeId(n)) & " " & ZeroOf(m.TypeId(n)) & ", align " & VarAlign(m.TypeId(n))
            End If
        End If
    Next
    n = m.A(m.RootNode)
    Do While n <> 0
        ' module variables and fields with bounds: constant ones
        If m.Kind(n) = ND_DIM And m.Text2(n) <> "const" Then
            If c.IsArrayType(m.TypeId(n)) And m.B(n) <> 0 Then CheckFixedBounds n
        End If
        n = m.NextNode(n)
    Loop
End Sub

' Makes what is pending of this module.
Public Sub Work()
    Dim p As Long
    p = c.FirstPending(mIdx)
    Do While p >= 0
        If Not c.CheckOnly Or Not m.IsLibrary Or c.CheckLibrary Then
            GenProc c.ProcNode(p), p
        ElseIf m.IsCopied(c.ProcNode(p)) And Not c.IsVersion(p) Then
            GenProc c.ProcNode(p), p
        End If
        p = c.NextPending(p)
    Loop
    If c.CheckOnly And m.IsLibrary And Not c.CheckLibrary Then Exit Sub
    If c.ClassPending(mIdx) Then
        Set mClassGen = New ClassGen
        mFuncs.Append mClassGen.Generate(Me, c, mIdx, d)
    End If
    If Not mThreadVarsDone Then
        mThreadVarsDone = True
        If HasThreadVars(mIdx) Then WriteThreadVars
    End If
    If c.DebugBuild And Not mDbgDone Then
        mDbgDone = True
        If c.Debugged(mIdx) Then WriteDebugModule
    End If
End Sub

' The module's text, when nothing more is wanted.
Public Function Finish() As String
    If Not mClassGen Is Nothing Then
        mFuncs.Append mClassGen.OwnVtable()
        Set mClassGen = Nothing
    ElseIf c.ClassOnlyNamed(mIdx) Then
        ' (the class's own members compare with it, and there are no objects of it: it is with the class names)
        mOut.AppendLine SymRef(m.SymbolName & ".$ci") & " = external constant i8"
    End If
    If Not mThreadVarsDone Then If HasThreadVars(mIdx) Then WriteThreadVars
    If mDbgDone Then If c.Debugged(mIdx) Then WriteDebugLines
    mOut.Append mFuncs.ToText()
    mOut.Append mConsts.ToText()
    If mNeedObjHelpers Then mOut.Append ObjHelpers()
    If mNeedPart Then WritePartHelper
    Finish = mOut.ToText()
End Function

Private Function HasThreadVars(ByVal M As Long) As Boolean
    Dim i As Long
    For i = 0 To c.VarCount - 1
        If c.VarModule(i) = M Then
            If (c.Module(M).Flags(c.VarNode(i)) And DF_PERTHREAD) <> 0 Then HasThreadVars = True: Exit Function
        End If
    Next
End Function

' Module.$threadvars: a thread ends; what the module's PerThread variables hold of it is freed (GenerateEntry calls it).
Private Sub WriteThreadVars()
    Dim i As Long, slot As String, ty As Long, turn As Long
    Set mBody = New TextBuilder
    Set mAlloca = New TextBuilder
    mOpen = True
    ' (first the objects, whose Class_Terminate may read the other variables)
    For turn = 1 To 2
        For i = 0 To c.VarCount - 1
            ty = TY_NONE
            If c.VarModule(i) = mIdx Then
                If (m.Flags(c.VarNode(i)) And DF_PERTHREAD) <> 0 Then ty = m.TypeId(c.VarNode(i))
            End If
            If ty <> TY_NONE Then If IsObj(ty) <> (turn = 1) Then ty = TY_NONE
            If ty <> TY_NONE Then
                If Owns(ty) Or c.IsUdtType(ty) Then
                    slot = ModuleVarRef(i)
                    FreeSlot slot, SlotKindOf(ty)
                End If
            End If
        Next
    Next
    mOut.AppendLine "define void " & SymRef(m.SymbolName & ".$threadvars") & "(ptr %tb) #0 {"
    mOut.AppendLine "entry:"
    mOut.Append mAlloca.ToText()
    mOut.Append mBody.ToText()
    mOut.AppendLine "  ret void"
    mOut.AppendLine "}"
End Sub

' ---------------------------------------------------------------- shared with ClassGen

Friend Function IrTypeOf(ByVal Ty As Long) As String
    IrTypeOf = IrType(Ty)
End Function

Friend Function StrConstant(ByVal Value As String) As String
    StrConstant = StringConst(Value)
End Function

' The symbol of std-lib's Runtime.Name, declared in this module (once).
Friend Function RuntimeSymbol(ByVal Name As String) As String
    Dim pi As Long
    pi = c.FindRuntime("Runtime", Name)
    If pi < 0 Then pi = c.FindRuntime("Variants", Name)
    If pi < 0 Then pi = c.FindRuntime("ObjectLocks", Name)
    If pi < 0 Then pi = c.FindRuntime("Kept", Name)
    If pi < 0 Then c.Lacks "Runtime." & Name
    NeedDeclare pi
    RuntimeSymbol = SymRef(c.ProcSymbol(pi))
End Function

' The thunk (see AddressOf) of procedure Pi of a standard module.
Friend Function ThunkOf(ByVal Pi As Long) As String
    NeedThunk Pi, c.ProcSymbol(Pi) & ".$cb"
    ThunkOf = SymRef(c.ProcSymbol(Pi) & ".$cb")
End Function

' The function the vtables have for a member of IUnknown or IDispatch: the thunk (see AddressOf) of SysCom.Name.
Friend Function ComSymbol(ByVal Name As String) As String
    Dim pi As Long, sym As String
    pi = c.NeedRuntime("SysCom", Name)
    sym = c.ProcSymbol(pi) & ".$cb"
    ComSymbol = SymRef(sym)
    WantProc c.NeedRuntime("SysCom", "ComFaces")
    If c.ProcModule(pi) = mIdx Then
        NeedThunk pi, sym
    ElseIf InStr(mDeclared, "|" & sym & "|") = 0 Then
        mOut.AppendLine "declare hidden i32 " & SymRef(sym) & "()"
        mDeclared = mDeclared & sym & "|"
    End If
End Function

' The class info of class module Cm, declared in this module when it lives in another one. That alone makes no objects of it (WriteNamedClasses).
Friend Sub NeedClassInfo(ByVal Cm As Long)
    Dim sym As String
    If Not mSeenNamed(Cm) Then mSeenNamed(Cm) = True: Want WANT_NAMED, Cm
    If Cm = mIdx Then Exit Sub
    sym = c.Module(Cm).SymbolName & ".$ci"
    If InStr(mDeclared, "|" & sym & "|") > 0 Then Exit Sub
    mDeclared = mDeclared & sym & "|"
    mOut.AppendLine SymRef(sym) & " = external constant i8"
End Sub

' A procedure of another module that ClassGen calls.
Friend Function ProcRef(ByVal Pi As Long) As String
    NeedDeclare Pi
    ProcRef = SymRef(c.ProcSymbol(Pi))
End Function

' $detach or $fields of the class Cm that this one extends (ClassGen).
Friend Function BaseFunction(ByVal Cm As Long, ByVal Name As String) As String
    BaseFunction = SymRef(c.Module(Cm).SymbolName & Name)
    If InStr(mDeclared, "|" & BaseFunction & "|") > 0 Then Exit Function
    mDeclared = mDeclared & BaseFunction & "|"
    mOut.AppendLine "declare void " & BaseFunction & "(ptr, ptr)"
End Function

Friend Function NewSymbolOf(ByVal K As Long) As String
    NewSymbolOf = NewSymbol(K)
End Function

' The instruction that gives the address of variable k of class K, which came with a patch, in the object %me.
Friend Function PartPlace(ByVal K As Long, ByVal N As Long) As String
    If Not mNeedPart Then NeedDeclare c.NeedRuntime("DebugTalk", "DebugPart"): mNeedPart = True
    PartPlace = "call ptr @ube.part(ptr %tb, ptr %me, i64 " & c.MoreAt(K) & ", ptr " & SymRef(c.PartSymbol(K, N)) & ")"
End Function

Private Sub WritePartHelper()
    Dim pi As Long
    pi = c.NeedRuntime("DebugTalk", "DebugPart")
    mOut.AppendLine "define internal ptr @ube.part(ptr %tb, ptr %me, i64 %at, ptr %part) #0 {"
    mOut.AppendLine "entry:"
    mOut.AppendLine "  %r = alloca i64, align 8"
    mOut.AppendLine "  %p = getelementptr inbounds i8, ptr %me, i64 %at"
    mOut.AppendLine "  %pi = ptrtoint ptr %p to i64"
    mOut.AppendLine "  %di = ptrtoint ptr %part to i64"
    mOut.AppendLine "  %s = call i32 " & SymRef(c.ProcSymbol(pi)) & "(ptr %tb, i64 %pi, i64 %di, ptr %r)"
    mOut.AppendLine "  %a = load i64, ptr %r, align 8"
    mOut.AppendLine "  %v = inttoptr i64 %a to ptr"
    mOut.AppendLine "  ret ptr %v"
    mOut.AppendLine "}"
End Sub

Friend Sub NeedObjHelpers()
    mNeedObjHelpers = True
End Sub

' AddRef, Release and the identity of an object (compiler/DESIGN.md "Objects"). P points at a vtable
' pointer inside the object; the vtable's [-1] is its distance from the object's start, [-2] the class
' info, whose +16 is $destroy. Written into every module that uses them (linkonce_odr: one copy is kept).
Private Function ObjHelpers() As String
    Dim t As TextBuilder, drop As String
    Set t = New TextBuilder
    If c.ComLevel > 0 Then drop = ComSymbol("ComRelease")
    t.AppendLine "$ube.ident = comdat any"
    t.AppendLine "$ube.addref = comdat any"
    t.AppendLine "$ube.release = comdat any"
    t.AppendLine "define linkonce_odr hidden ptr @ube.ident(ptr %p) #0 comdat {"
    t.AppendLine "entry:"
    t.AppendLine "  %z = icmp eq ptr %p, null"
    t.AppendLine "  br i1 %z, label %none, label %go"
    t.AppendLine "none:"
    t.AppendLine "  ret ptr null"
    t.AppendLine "go:"
    t.AppendLine "  %vt = load ptr, ptr %p, align 8"
    If drop <> "" Then
        ' an object of another program has another Release in its vtable
        t.AppendLine "  %rp = getelementptr inbounds i8, ptr %vt, i64 16"
        t.AppendLine "  %rel = load ptr, ptr %rp, align 8"
        t.AppendLine "  %own = icmp eq ptr %rel, " & drop
        t.AppendLine "  br i1 %own, label %mine, label %foreign, !prof !{!""branch_weights"", i32 1000, i32 1}"
        t.AppendLine "foreign:"
        t.AppendLine "  ret ptr %p"
        t.AppendLine "mine:"
    End If
    t.AppendLine "  %offp = getelementptr inbounds i8, ptr %vt, i64 -8"
    t.AppendLine "  %off = load i64, ptr %offp, align 8"
    t.AppendLine "  %neg = sub i64 0, %off"
    t.AppendLine "  %me = getelementptr inbounds i8, ptr %p, i64 %neg"
    t.AppendLine "  ret ptr %me"
    t.AppendLine "}"
    t.AppendLine "define linkonce_odr hidden void @ube.addref(ptr %p) #0 comdat {"
    t.AppendLine "entry:"
    If drop <> "" Then ForeignCount t, drop, 8
    t.AppendLine "  %me = call ptr @ube.ident(ptr %p)"
    t.AppendLine "  %z = icmp eq ptr %me, null"
    t.AppendLine "  br i1 %z, label %done, label %go"
    t.AppendLine "go:"
    t.AppendLine "  %rc = getelementptr inbounds i8, ptr %me, i64 8"
    t.AppendLine "  %o = atomicrmw add ptr %rc, i64 1 monotonic, align 8"
    t.AppendLine "  br label %done"
    t.AppendLine "done:"
    t.AppendLine "  ret void"
    t.AppendLine "}"
    t.AppendLine "define linkonce_odr hidden void @ube.release(ptr %tb, ptr %p) #0 comdat {"
    t.AppendLine "entry:"
    If drop <> "" Then ForeignCount t, drop, 16
    t.AppendLine "  %me = call ptr @ube.ident(ptr %p)"
    t.AppendLine "  %z = icmp eq ptr %me, null"
    t.AppendLine "  br i1 %z, label %done, label %go"
    t.AppendLine "go:"
    t.AppendLine "  %rc = getelementptr inbounds i8, ptr %me, i64 8"
    t.AppendLine "  %o = atomicrmw sub ptr %rc, i64 1 acq_rel, align 8"
    t.AppendLine "  %last = icmp eq i64 %o, 1"
    t.AppendLine "  br i1 %last, label %free, label %done"
    t.AppendLine "free:"
    t.AppendLine "  %vt = load ptr, ptr %me, align 8"
    t.AppendLine "  %cip = getelementptr inbounds i8, ptr %vt, i64 -16"
    t.AppendLine "  %ci = load ptr, ptr %cip, align 8"
    t.AppendLine "  %dp = getelementptr inbounds i8, ptr %ci, i64 16"
    t.AppendLine "  %dfn = load ptr, ptr %dp, align 8"
    t.AppendLine "  call void %dfn(ptr %tb, ptr %me)"
    t.AppendLine "  br label %done"
    t.AppendLine "done:"
    t.AppendLine "  ret void"
    t.AppendLine "}"
    ObjHelpers = t.ToText()
End Function

' %sp.low: less than Room bytes are left above the thread's limit (%sp.limit). The frame's address stands for the stack pointer (every procedure keeps its frame pointer).
Friend Function StackIsLow(ByVal Room As Long, ByVal Mark As String) As String
    StackIsLow = "  %sp.at = call ptr @llvm.frameaddress.p0(i32 0)" & vbLf & _
        "  %sp.want = getelementptr i8, ptr %sp.at, i64 " & -Room & vbLf & _
        "  %sp.lp = getelementptr inbounds i8, ptr %tb, i64 " & TB_LIMIT & vbLf & _
        "  %sp.limit = load ptr, ptr %sp.lp, align 8" & Mark & vbLf & _
        "  %sp.low = icmp ult ptr %sp.want, %sp.limit"
End Function

' At the start of $destroy: with little stack left Runtime.ObjLater frees the object, later (compiler/DESIGN.md "Out of stack space").
Friend Function LaterWhenLow() As String
    NeedIntrinsic "frameaddress"
    LaterWhenLow = StackIsLow(TERMINATE_ROOM, "") & vbLf & _
        "  br i1 %sp.low, label %sp.few, label %sp.go, !prof !{!""branch_weights"", i32 1, i32 100000}" & vbLf & _
        "sp.few:" & vbLf & _
        "  %sp.fp = getelementptr inbounds i8, ptr %tb, i64 " & TB_FREEING & vbLf & _
        "  %sp.f = load i64, ptr %sp.fp, align 8" & vbLf & _
        "  %sp.told = icmp eq i64 %sp.f, 2" & vbLf & _
        "  br i1 %sp.told, label %sp.yes, label %sp.later" & vbLf & _
        "sp.later:" & vbLf & _
        "  %sp.mi = ptrtoint ptr %me to i64" & vbLf & _
        "  %sp.s = call i32 " & RuntimeSymbol("ObjLater") & "(ptr %tb, i64 %sp.mi)" & vbLf & _
        "  ret void" & vbLf & _
        "sp.yes:" & vbLf & _
        "  store i64 1, ptr %sp.fp, align 8" & vbLf & _
        "  br label %sp.go" & vbLf & _
        "sp.go:"
End Function

' Before a Class_Terminate runs with little stack left the limit is moved down, so that it has TERMINATE_ROOM bytes and more.
Friend Function RoomForTerminate() As String
    NeedIntrinsic "frameaddress"
    RoomForTerminate = StackIsLow(TERMINATE_ROOM, "") & vbLf & _
        "  %sp.gp = getelementptr inbounds i8, ptr %tb, i64 " & TB_LOWEST & vbLf & _
        "  %sp.lowest = load ptr, ptr %sp.gp, align 8" & vbLf & _
        "  %sp.new = select i1 %sp.low, ptr %sp.lowest, ptr %sp.limit" & vbLf & _
        "  store ptr %sp.new, ptr %sp.lp, align 8"
End Function

' Whether the procedure with this text can be called again before it has ended: it calls something that may run code of the program.
' (An object it lets go may run a Class_Terminate, which is checked itself.)
Private Function CallsOut(ByRef Text As String) As Boolean
    Dim i As Long, j As Long, k As Long, w As String
    i = InStr(Text, "call ")
    Do While i > 0
        j = InStr(i, Text, "(")
        If j = 0 Then Exit Function
        k = j
        Do While Mid$(Text, k - 1, 1) <> " "
            k = k - 1
        Loop
        w = Mid$(Text, k, j - k)
        If Left$(w, 6) <> "@llvm." And Left$(w, 5) <> "@ube." And Left$(w, 14) <> "@""std~Runtime." And Left$(w, 15) <> "@""std~MathCore." Then CallsOut = True: Exit Function
        i = InStr(j, Text, "call ")
    Loop
End Function

' The check at the start of a procedure that calls others (compiler/DESIGN.md "Out of stack space"); from "nostack" it goes on when
' the code runs on a stack that is not the thread's own.
Private Function StackCheck() As String
    NeedIntrinsic "frameaddress"
    StackCheck = StackIsLow(0, ", !invariant.load !{}") & vbLf & _
        "  br i1 %sp.low, label %nostack, label %body, !prof !{!""branch_weights"", i32 1, i32 100000}" & vbLf & _
        "nostack:" & vbLf & _
        "  %sp.s = call i32 " & RuntimeSymbol("StackOut") & "(ptr %tb)" & vbLf & _
        "  store i32 %sp.s, ptr %status, align 4" & vbLf & _
        "  %sp.ok = icmp eq i32 %sp.s, 0" & vbLf & _
        "  br i1 %sp.ok, label %body, label %fail"
End Function

' AddRef (at +8 of the vtable) or Release (+16) of an object %p of another program; one of UBE's goes on at "ours".
Private Sub ForeignCount(ByVal t As TextBuilder, ByVal Drop As String, ByVal At As Long)
    t.AppendLine "  %pz = icmp eq ptr %p, null"
    t.AppendLine "  br i1 %pz, label %done, label %some"
    t.AppendLine "some:"
    t.AppendLine "  %fvt = load ptr, ptr %p, align 8"
    t.AppendLine "  %frp = getelementptr inbounds i8, ptr %fvt, i64 16"
    t.AppendLine "  %frel = load ptr, ptr %frp, align 8"
    t.AppendLine "  %fown = icmp eq ptr %frel, " & Drop
    t.AppendLine "  br i1 %fown, label %ours, label %theirs, !prof !{!""branch_weights"", i32 1000, i32 1}"
    t.AppendLine "theirs:"
    t.AppendLine "  %ffp = getelementptr inbounds i8, ptr %fvt, i64 " & At
    t.AppendLine "  %ffn = load ptr, ptr %ffp, align 8"
    t.AppendLine "  %fr = call i32 %ffn(ptr %p)"
    t.AppendLine "  br label %done"
    t.AppendLine "ours:"
End Sub

' The program's classes for CreateObject("Project.Class"): how many, then for each its name in lower case and its $new; also its
' UserControls, with "@" before the name, for Controls.Add; and when it can open property pages, those with "%" before the name, and as "%"
' alone what opens them. For Kept.EntryOf: each class with Persistable = 1 as "=class=CLSID", and in a program that has a PropertyBag each class of a type
' library that it uses as "*CLSID", with its class info.
Private Sub WriteClassNames()
    Dim i As Long, n As Long, list As String, nm As String, all() As String, k As Long, ids As ComServer, bags As Boolean, what As String
    i = c.FindModule("PropertyBag", -1)
    If i >= 0 Then bags = c.ClassWanted(i)
    Set mConsts = New TextBuilder
    For i = 0 To c.ModuleCount - 1
        nm = ""
        If c.InnerOf(i) >= 0 Then
            nm = "@" & LCase$(c.ProjectName & "." & c.Module(c.InnerOf(i)).ModuleName)
        ElseIf c.IsPageClass(i) Then
            If c.HasPages And Not c.Module(i).IsLibrary Then nm = "%" & LCase$(c.Module(i).ModuleName)
        ElseIf c.HasPages And c.Module(i).IsLibrary And c.Module(i).ModuleName = "PageMaker" Then
            nm = "%"
        ElseIf c.CreatesByName And c.Module(i).IsClass And Not c.Module(i).IsLibrary And Not c.Module(i).NotCreatable And Not c.IsControlClass(i) Then
            nm = LCase$(c.ProjectName & "." & c.Module(i).ModuleName)
        ElseIf c.Module(i).ComKind = 5 Then
            ' (an ActiveX control: by both names of its library, and by its CLSID)
            nm = "@" & c.Module(i).ComLib & "." & c.Module(i).ComName
            If c.Module(i).ComHosts Then nm = nm & "|@" & c.Module(i).ComLib & "ctl." & c.Module(i).ComName & "|@" & LCase$(c.Module(i).ComClsid)
        End If
        If c.Module(i).Persists Then
            If c.Module(i).KeptId = "" Then
                If ids Is Nothing Then Set ids = New ComServer
                c.Module(i).KeptId = ids.IdOfClass(c.ProjectName, c.Module(i).ModuleName)
            End If
            nm = nm & IIfS(nm = "", "", "|") & "=" & LCase$(c.Module(i).ModuleName) & "=" & LCase$(c.Module(i).KeptId)
        ElseIf bags And c.Module(i).ComKind = 2 And c.Module(i).ComClsid <> "" Then
            If c.ClassWanted(i) Then nm = "*" & LCase$(c.Module(i).ComClsid)
        End If
        If nm <> "" Then
            all = Split(nm, "|")
            For k = 0 To UBound(all)
                If n > 0 Then list = list & ", "
                If Left$(all(k), 1) = "*" Then
                    NeedClassInfo i
                    what = SymRef(c.Module(i).SymbolName & ".$ci")
                Else
                    what = NewSymbol(i, Left$(all(k), 1) = "=")
                End If
                list = list & "{ ptr, ptr } { ptr " & StringConst(all(k)) & ", ptr " & what & " }"
                n = n + 1
            Next
        End If
    Next
    If n = 0 Then list = "zeroinitializer" Else list = "[" & list & "]"
    mOut.AppendLine "@ube.classes = constant { i64, [" & n & " x { ptr, ptr }] } { i64 " & n & ", [" & n & " x { ptr, ptr }] " & list & " }, align 8"
    WriteNamedClasses
    mOut.Append mConsts.ToText()
End Sub

' The class info of the classes of std-lib of which there are no objects: something to compare with, and a name for messages.
Private Sub WriteNamedClasses()
    Dim i As Long
    For i = 0 To c.ModuleCount - 1
        If c.ClassOnlyNamed(i) Then
            mOut.AppendLine SymRef(c.Module(i).SymbolName & ".$ci") & " = constant { ptr, i64, ptr, ptr, i64, ptr, ptr, ptr } { ptr " & _
                StringConst(Replace(c.Module(i).ModuleName, "@", "")) & ", i64 " & IIfS(i = c.ObjectClass, "-1", CStr(c.ClassSize(i))) & _
                ", ptr null, ptr null, i64 0, ptr null, ptr null, ptr null }, align 8"
        End If
    Next
End Sub

' The members this module calls by name.
Public Property Get LateNames() As String
    LateNames = mLate
End Property

' lib|entry lines of the system functions this module calls.
Public Property Get Imports() As String
    Imports = mImports
End Property

' The attributes of every function. A frame over a page is probed page by page, so that it cannot
' step over the guard page below a stack: on Windows by calling __chkstk (written with the program's
' start), on Linux by code in the function.
Private Function FunctionAttributes() As String
    If c.Bare Then
        ' no red zone: an interrupt writes right below the stack pointer. In a raw file the SSE registers are only for numbers
        ' with fractions (UEFI has switched them on). #2: Main with an Asm block, which becomes part of the start
        FunctionAttributes = "attributes #0 = { nounwind noredzone " & IIfS(c.TargetLinux, "noimplicitfloat ", "") & """no-builtins"" ""no-stack-arg-probe"" }"
        FunctionAttributes = FunctionAttributes & vbLf & Replace(FunctionAttributes, "#0 = { ", "#1 = { noinline ""frame-pointer""=""all"" ") & _
            vbLf & Replace(FunctionAttributes, "#0 = { ", "#2 = { ""frame-pointer""=""all"" ")
        Exit Function
    End If
    If c.TargetLinux Then
        ' (no tables for unwinding: nothing uses them there, and they are a tenth of a program. Windows needs its own to find handlers.)
        FunctionAttributes = "attributes #0 = { nounwind ""probe-stack""=""inline-asm"" ""frame-pointer""=""all"" }"
    Else
        FunctionAttributes = "attributes #0 = { nounwind uwtable ""frame-pointer""=""all"" }"
    End If
    ' (the Immediate window and the watches: every debug build has all of it, and its speed is not the program's)
    If Not m Is Nothing Then
        If m.IsLibrary And m.ModuleName = "DebugEval" Then FunctionAttributes = Replace(FunctionAttributes, "nounwind ", "nounwind minsize optsize ")
    End If
    ' of a procedure with Asm: it may push, and its variables are found through rbp
    FunctionAttributes = FunctionAttributes & vbLf & Replace(FunctionAttributes, "#0 = { ", "#1 = { noinline noredzone ")
End Function

' What the entry gives ProgramStart: argc and argv on Linux (main has them), nothing on Windows.
Private Function StartArgs() As String
    If c.TargetLinux Then
        StartArgs = "i64 %argcw, i64 %argvi"
    Else
        StartArgs = "i64 0, i64 0"
    End If
End Function

' The program's start: calls Main and ends the program through std-lib.
Public Function GenerateEntry(ByVal Comp As Compilation, ByVal MainProc As Long, ByVal Diag As Diagnostics, ByVal Late As Boolean) As String
    Dim t As TextBuilder, mainMod As SourceModule, isFn As Boolean, ready As Long
    Set c = Comp
    Set d = Diag
    Set t = New TextBuilder
    mDeclared = "|"
    mIdx = -1                    ' no module's own
    Set mOut = t
    StartSeen
    If c.TargetLinux Then
        t.AppendLine "target triple = ""x86_64-pc-linux-gnu"""
    Else
        t.AppendLine "target triple = ""x86_64-pc-windows-msvc"""
    End If
    t.AppendLine FunctionAttributes()
    If c.Bare Then BareEntry t, MainProc: GenerateEntry = t.ToText(): Exit Function
    ' clang asks for this name in every Windows object that has floating-point code (the C runtime has it)
    If Not c.TargetLinux Then t.AppendLine "@_fltused = constant i32 39029, align 4"
    If c.IsComponent And Not c.OutOfProcess Then GenerateEntry = ComponentEntry(t, Late): Exit Function
    Set mainMod = c.Module(c.ProcModule(MainProc))
    isFn = (mainMod.Flags(c.ProcNode(MainProc)) And PF_FUNCTION) <> 0
    t.AppendLine DeclareOf(MainProc)
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ProgramStart"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "TlsStart"))
    If c.AsksPrevious Then t.AppendLine DeclareOf(c.NeedRuntime("AppData", "AppStart"))
    If c.ComAtStart Then t.AppendLine DeclareOf(c.NeedRuntime("SysCom", "SysComStart"))
    If c.LooksAtStart Then t.AppendLine DeclareOf(c.NeedRuntime("FarLooks", "LooksReady"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ForeignEnd"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ProgramEnd"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ProgramWait"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ObjTakeNewest"))
    If c.OutOfProcess Then
        ' (the count is a DLL's: SysServe.ServeIdle)
        t.AppendLine "@ube.objects = global i64 0, align 8"
        For ready = 0 To c.ModuleCount - 1
            If c.Module(ready).ComRoot Then Exit For
        Next
        ready = c.FindProcQualified(ready, "@ready", ready)
        ' (without a Main it is started in Main's place)
        If ready = MainProc Then ready = -1 Else t.AppendLine DeclareOf(ready)
    Else
        ready = -1
    End If
    If c.TargetLinux Then
        ' The process starts at _start, as glibc's own start code: the C library is set up by
        ' __libc_start_main, which then calls main with argc and argv.
        t.AppendLine "module asm "".globl _start"""
        t.AppendLine "module asm "".type _start,@function"""
        t.AppendLine "module asm ""_start:"""
        t.AppendLine "module asm ""  xorl %ebp, %ebp"""
        t.AppendLine "module asm ""  movq %rdx, %r9"""
        t.AppendLine "module asm ""  popq %rsi"""
        t.AppendLine "module asm ""  movq %rsp, %rdx"""
        t.AppendLine "module asm ""  andq $-16, %rsp"""
        t.AppendLine "module asm ""  pushq %rax"""
        t.AppendLine "module asm ""  pushq %rsp"""
        t.AppendLine "module asm ""  xorl %r8d, %r8d"""
        t.AppendLine "module asm ""  xorl %ecx, %ecx"""
        t.AppendLine "module asm ""  leaq main(%rip), %rdi"""
        t.AppendLine "module asm ""  call *__libc_start_main@GOTPCREL(%rip)"""
        t.AppendLine "module asm ""  hlt"""
        t.AppendLine "define i32 @main(i32 %argc, ptr %argv) #0 {"
    Else
        AppendStackProbe t
        t.AppendLine "define i32 @UbeEntry() #0 {"
    End If
    t.AppendLine "  %tbslot = alloca i64, align 8"
    If c.TargetLinux Then
        t.AppendLine "  %argcw = sext i32 %argc to i64"
        t.AppendLine "  %argvi = ptrtoint ptr %argv to i64"
    End If
    t.AppendLine "  %code = alloca i32, align 4"
    t.AppendLine "  store i32 0, ptr %code, align 4"
    t.AppendLine "  %s0 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ProgramStart"))) & "(ptr null, " & StartArgs & ", ptr %tbslot)"
    t.AppendLine "  %tbi = load i64, ptr %tbslot, align 8"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    t.AppendLine "  %sl = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "TlsStart"))) & "(ptr %tb, i64 ptrtoint (ptr @ube.threadgone to i64))"
    If c.AsksPrevious Then
        t.AppendLine "  %sp = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("AppData", "AppStart"))) & "(ptr %tb)"
    End If
    If c.ComAtStart Then t.AppendLine "  %sc = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("SysCom", "SysComStart"))) & "(ptr %tb)"
    If c.LooksAtStart Then t.AppendLine "  %lk = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("FarLooks", "LooksReady"))) & "(ptr %tb)"
    If ready >= 0 Then t.AppendLine "  %so = call i32 " & SymRef(c.ProcSymbol(ready)) & "(ptr %tb)"
    If isFn Then
        t.AppendLine "  %s1 = call i32 " & SymRef(c.ProcSymbol(MainProc)) & "(ptr %tb, ptr %code)"
    Else
        t.AppendLine "  %s1 = call i32 " & SymRef(c.ProcSymbol(MainProc)) & "(ptr %tb)"
    End If
    t.AppendLine "  %cv = load i32, ptr %code, align 4"
    ' after a normal end: wait for the threads, then Class_Terminate of every object still alive, newest
    ' first (an error or End in one ends the program there). After End or an error, none runs (as VB6).
    t.AppendLine "  %sw = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ProgramWait"))) & "(ptr %tb, i32 %s1)"
    t.AppendLine "  %objslot = alloca i64, align 8"
    t.AppendLine "  %normal = icmp eq i32 %s1, 0"
    t.AppendLine "  br i1 %normal, label %live, label %finish"
    t.AppendLine "live:"
    t.AppendLine "  store i64 0, ptr %objslot, align 8"
    t.AppendLine "  %st = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ObjTakeNewest"))) & "(ptr %tb, ptr %objslot)"
    t.AppendLine "  %oi = load i64, ptr %objslot, align 8"
    t.AppendLine "  %none = icmp eq i64 %oi, 0"
    t.AppendLine "  br i1 %none, label %finish, label %term"
    t.AppendLine "term:"
    t.AppendLine "  %o = inttoptr i64 %oi to ptr"
    t.AppendLine "  %vt = load ptr, ptr %o, align 8"
    t.AppendLine "  %cip = getelementptr inbounds i8, ptr %vt, i64 -16"
    t.AppendLine "  %ci = load ptr, ptr %cip, align 8"
    t.AppendLine "  %tp = getelementptr inbounds i8, ptr %ci, i64 24"
    t.AppendLine "  %tf = load ptr, ptr %tp, align 8"
    ' held while Class_Terminate runs (it may drop the program's last reference to its own object);
    ' a release to 0 afterwards frees it ($destroy sees the terminated flag and skips Terminate)
    t.AppendLine "  call void @ube.addref(ptr %o)"
    t.AppendLine "  call void %tf(ptr %tb, ptr %o)"
    t.AppendLine "  call void @ube.release(ptr %tb, ptr %o)"
    t.AppendLine "  br label %live"
    t.AppendLine "finish:"
    t.AppendLine "  %s2 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ProgramEnd"))) & _
        "(ptr %tb, i32 %s1, i32 %cv, i32 " & IIfL(isFn, 1, 0) & ")"
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
    EntryRest t, Late
    GenerateEntry = t.ToText()
End Function

' The start of a component: what the system and the programs that load it call (compiler/DESIGN.md "Components"). Every function of the
' DLL first sees to it that the component is ready; the first call does that work, others that come meanwhile wait.
Private Function ComponentEntry(ByVal t As TextBuilder, ByVal Late As Boolean) As String
    Dim mi As Long, k As Long, i As Long, nm() As String, pi As Long, params As String, args As String, blockSym As String, startSym As String
    For mi = 0 To c.ModuleCount - 1
        If c.Module(mi).ComRoot Then Exit For
    Next
    startSym = SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ServerStart")))
    blockSym = SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", IIfS(c.OwnPerThread, "ServerBlock", "CallbackBlock"))))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ServerStart"))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", IIfS(c.OwnPerThread, "ServerBlock", "CallbackBlock")))
    t.AppendLine DeclareOf(c.NeedRuntime("Runtime", "ForeignEnd"))
    If Not c.TargetLinux Then t.AppendLine DeclareOf(c.NeedRuntime("SysWin", "SysHeapGone"))
    t.AppendLine DeclareOf(c.FindProcQualified(mi, "@ready", mi))
    t.AppendLine "@ube.inst = internal global i64 0, align 8"
    t.AppendLine "@ube.state = internal global i32 0, align 4"
    t.AppendLine "@ube.objects = global i64 0, align 8"
    If c.TargetLinux Then
        t.AppendLine "@ube.argc = internal global i64 0, align 8"
        t.AppendLine "@ube.argv = internal global i64 0, align 8"
    Else
        AppendStackProbe t
    End If
    t.AppendLine "define internal void @ube.ready() #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  %tbslot = alloca i64, align 8"
    t.AppendLine "  %s = load atomic i32, ptr @ube.state acquire, align 4"
    t.AppendLine "  %z = icmp eq i32 %s, 2"
    t.AppendLine "  br i1 %z, label %done, label %start"
    t.AppendLine "start:"
    t.AppendLine "  %pair = cmpxchg ptr @ube.state, i32 0, i32 1 acq_rel acquire, align 4"
    t.AppendLine "  %won = extractvalue { i32, i1 } %pair, 1"
    t.AppendLine "  br i1 %won, label %work, label %wait"
    t.AppendLine "wait:"
    t.AppendLine "  call void asm sideeffect ""pause"", """"()"
    t.AppendLine "  %s2 = load atomic i32, ptr @ube.state acquire, align 4"
    t.AppendLine "  %z2 = icmp eq i32 %s2, 2"
    t.AppendLine "  br i1 %z2, label %done, label %wait"
    t.AppendLine "work:"
    t.AppendLine "  %inst = load i64, ptr @ube.inst, align 8"
    t.AppendLine "  store i64 0, ptr %tbslot, align 8"
    If c.TargetLinux Then
        t.AppendLine "  %argc = load i64, ptr @ube.argc, align 8"
        t.AppendLine "  %argv = load i64, ptr @ube.argv, align 8"
    End If
    t.AppendLine "  %s3 = call i32 " & startSym & "(ptr null, i64 %inst, i64 ptrtoint (ptr @ube.threadgone to i64), i64 ptrtoint (ptr @ube.objects to i64), " & _
        IIfS(c.TargetLinux, "i64 %argc, i64 %argv", "i64 0, i64 0") & ", ptr %tbslot)"
    t.AppendLine "  %tbi = load i64, ptr %tbslot, align 8"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    t.AppendLine "  %s4 = call i32 " & SymRef(c.ProcSymbol(c.FindProcQualified(mi, "@ready", mi))) & "(ptr %tb)"
    t.AppendLine "  store atomic i32 2, ptr @ube.state release, align 4"
    t.AppendLine "  br label %done"
    t.AppendLine "done:"
    t.AppendLine "  ret void"
    t.AppendLine "}"
    nm = Split("DllGetClassObject:3 DllCanUnloadNow:0 " & IIfS(c.TargetLinux, "", "DllRegisterServer:0 DllUnregisterServer:0 DllInstall:2 ") & IIfS(c.TargetLinux, "UbeShare:1 ", "") & "UbeClassId:2 UbeLeave:1", " ")
    For k = 0 To UBound(nm)
        pi = c.FindProcQualified(mi, Left$(nm(k), InStr(nm(k), ":") - 1), mi)
        t.AppendLine DeclareOf(pi)
        params = "": args = ""
        For i = 1 To Val(Mid$(nm(k), InStr(nm(k), ":") + 1))
            params = params & IIfS(i > 1, ", ", "") & "i64 %a" & i
            args = args & ", i64 %a" & i
        Next
        nm(k) = Left$(nm(k), InStr(nm(k), ":") - 1)
        ' (on Linux the linker is told which names others see: Driver.BuildLinux)
        t.AppendLine "define " & IIfS(c.TargetLinux, "", IIfS(nm(k) = "UbeLeave", "internal", "dllexport")) & " i32 @" & nm(k) & "(" & params & ") #0 {"
        t.AppendLine "entry:"
        t.AppendLine "  %tbs = alloca i64, align 8"
        t.AppendLine "  %res = alloca i32, align 4"
        t.AppendLine "  store i64 0, ptr %tbs, align 8"
        t.AppendLine "  store i32 0, ptr %res, align 4"
        If nm(k) = "DllCanUnloadNow" Or nm(k) = "UbeLeave" Then
            ' nothing was made yet
            t.AppendLine "  %s = load atomic i32, ptr @ube.state acquire, align 4"
            t.AppendLine "  %z = icmp eq i32 %s, 2"
            t.AppendLine "  br i1 %z, label %go, label %none"
            t.AppendLine "none:"
            t.AppendLine "  ret i32 0"
            t.AppendLine "go:"
        Else
            t.AppendLine "  call void @ube.ready()"
        End If
        t.AppendLine "  %s0 = call i32 " & blockSym & "(ptr null, ptr %tbs)"
        t.AppendLine "  %tbi = load i64, ptr %tbs, align 8"
        t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
        t.AppendLine "  %s1 = call i32 " & SymRef(c.ProcSymbol(pi)) & "(ptr %tb" & args & ", ptr %res)"
        t.AppendLine "  %bad = icmp ne i32 %s1, 0"
        t.AppendLine "  %v = load i32, ptr %res, align 4"
        t.AppendLine "  %r = select i1 %bad, i32 -2147467259, i32 %v"          ' E_FAIL
        t.AppendLine "  ret i32 %r"
        t.AppendLine "}"
    Next
    If c.TargetLinux Then
        ' what the system calls when the library was loaded (with the program's argc and argv), and when a program ends that is not UBE's
        t.AppendLine "define internal void @ube.loaded(i32 %argc, ptr %argv) #0 {"
        t.AppendLine "  %n = sext i32 %argc to i64"
        t.AppendLine "  store i64 %n, ptr @ube.argc, align 8"
        t.AppendLine "  %p = ptrtoint ptr %argv to i64"
        t.AppendLine "  store i64 %p, ptr @ube.argv, align 8"
        t.AppendLine "  store i64 ptrtoint (ptr @ube.state to i64), ptr @ube.inst, align 8"
        t.AppendLine "  ret void"
        t.AppendLine "}"
        t.AppendLine "define internal void @ube.over() #0 {"
        t.AppendLine "  %s = call i32 @UbeLeave(i64 1)"
        t.AppendLine "  ret void"
        t.AppendLine "}"
        t.AppendLine "@ube.first = internal global ptr @ube.loaded, section "".init_array"", align 8"
        t.AppendLine "@ube.last = internal global ptr @ube.over, section "".fini_array"", align 8"
        t.AppendLine "@llvm.used = appending global [2 x ptr] [ptr @ube.first, ptr @ube.last], section ""llvm.metadata"""
        EntryRest t, Late
        ComponentEntry = t.ToText()
        Exit Function
    End If
    t.AppendLine "define i32 @UbeEntry(ptr %inst, i32 %reason, i64 %ending) #0 {"
    t.AppendLine "entry:"
    t.AppendLine "  switch i32 %reason, label %none [ i32 1, label %attach i32 0, label %detach ]"
    t.AppendLine "attach:"
    t.AppendLine "  %ini = ptrtoint ptr %inst to i64"
    t.AppendLine "  store i64 %ini, ptr @ube.inst, align 8"
    t.AppendLine "  ret i32 1"
    t.AppendLine "detach:"
    t.AppendLine "  %s = call i32 @UbeLeave(i64 %ending)"
    t.AppendLine "  %u = icmp eq i64 %ending, 0"
    t.AppendLine "  br i1 %u, label %unload, label %none"
    t.AppendLine "unload:"
    t.AppendLine "  %s2 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("SysWin", "SysHeapGone"))) & "(ptr null)"
    t.AppendLine "  ret i32 1"
    t.AppendLine "none:"
    t.AppendLine "  ret i32 1"
    t.AppendLine "}"
    EntryRest t, Late
    ComponentEntry = t.ToText()
End Function

' What follows the start: things that every program has once.
Private Sub EntryRest(ByVal t As TextBuilder, ByVal Late As Boolean)
    Dim i As Long, k As Long, threadDecls As String, frees() As String
    ' what the PerThread variables of the thread that ends hold (Runtime's ProjectThreadEnd)
    t.AppendLine "define void @ube.threadvars(ptr %tb) #0 {"
    c.ThreadFrees = ""
    For i = 0 To c.ModuleCount - 1
        If HasThreadVars(i) And c.ModuleWanted(i) Then c.ThreadFrees = c.ThreadFrees & "," & SymRef(c.Module(i).SymbolName & ".$threadvars")
    Next
    frees = Split(Mid$(c.ThreadFrees, 2), ",")
    If c.HadThreadFrees <> "" Then
        ' (a program that is changed: it has all of them that it had, also those that nothing needs any more)
        For k = 0 To UBound(frees)
            If InStr(c.HadThreadFrees & ",", "," & frees(k) & ",") = 0 Then Exit For
        Next
        If k > UBound(frees) Then frees = Split(Mid$(c.HadThreadFrees, 2), ",")
    End If
    For k = 0 To UBound(frees)
        t.AppendLine "  call void " & frees(k) & "(ptr %tb)"
        threadDecls = threadDecls & "declare void " & frees(k) & "(ptr)" & vbLf
    Next
    t.AppendLine "  ret void"
    t.AppendLine "}"
    t.Append threadDecls
    ' the thread slot's destructor (Runtime.TlsStart): a thread ends whose slot holds Block
    t.AppendLine "define internal void @ube.threadgone(ptr %tb) #0 {"
    t.AppendLine "  %s = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ForeignEnd"))) & "(ptr %tb)"
    t.AppendLine "  ret void"
    t.AppendLine "}"
    t.Append ObjHelpers()
    WriteClassNames
    If c.DebugBuild Then WriteDebugProgram
    If Not Late Then
        ' nothing is called by name: every class has an empty table (GenerateLate)
        For i = 0 To c.ModuleCount - 1
            If c.ClassWanted(i) Then t.AppendLine SymRef(c.Module(i).SymbolName & ".$late") & " = constant { i64, ptr, ptr } zeroinitializer, align 8"
        Next
        For i = 0 To c.UdtCount - 1
            If Not c.Module(c.UdtModule(i)).IsLibrary Then
                t.AppendLine SymRef("udtn." & c.Module(c.UdtModule(i)).SymbolName & "." & c.UdtName(i)) & " = constant { i64, i64 } { i64 0, i64 " & c.UdtLen(i) & " }, align 8"
            End If
        Next
    End If
End Sub

' The stack probe a frame over a page calls (as Microsoft's, which a program without the C runtime does not have): RAX is the size of the
' frame about to be made; every page of it is touched from the top, so that the guard page below the stack moves down in order. Changes no
' register but the flags.
Private Sub AppendStackProbe(ByVal t As TextBuilder)
    t.AppendLine "module asm "".text"""
    t.AppendLine "module asm "".globl __chkstk"""
    t.AppendLine "module asm "".p2align 4"""
    t.AppendLine "module asm ""__chkstk:"""
    t.AppendLine "module asm ""  pushq %rcx"""
    t.AppendLine "module asm ""  pushq %rax"""
    t.AppendLine "module asm ""  leaq 24(%rsp), %rcx"""
    t.AppendLine "module asm ""ube.chkstk.page:"""
    t.AppendLine "module asm ""  cmpq $4096, %rax"""
    t.AppendLine "module asm ""  jb ube.chkstk.last"""
    t.AppendLine "module asm ""  subq $4096, %rcx"""
    t.AppendLine "module asm ""  testq %rcx, (%rcx)"""
    t.AppendLine "module asm ""  subq $4096, %rax"""
    t.AppendLine "module asm ""  jmp ube.chkstk.page"""
    t.AppendLine "module asm ""ube.chkstk.last:"""
    t.AppendLine "module asm ""  subq %rax, %rcx"""
    t.AppendLine "module asm ""  testq %rcx, (%rcx)"""
    t.AppendLine "module asm ""  popq %rax"""
    t.AppendLine "module asm ""  popq %rcx"""
    t.AppendLine "module asm ""  retq"""
End Sub

Private Function IIfL(ByVal Cond As Boolean, ByVal A As Long, ByVal B As Long) As Long
    If Cond Then IIfL = A Else IIfL = B
End Function

' ================================================================ programs without an operating system
' compiler/DESIGN.md "Programs without an operating system"

' The start of a bare program: Main becomes part of it (the linker puts it first in a raw file), with the arguments the caller gives by
' the C convention. An error at run time does not come back, so no procedure looks at what a call returns.
Private Sub BareEntry(ByVal t As TextBuilder, ByVal MainProc As Long)
    Dim pm As SourceModule, pn As Long, p As Long, k As Long, params As String, args As String, rty As String, calling As String, ok As Boolean
    Set pm = c.Module(c.ProcModule(MainProc))
    pn = c.ProcNode(MainProc)
    t.AppendLine DeclareOf(MainProc)
    p = pm.A(pn)
    Do While p <> 0
        ok = CallbackParamOk(pm, p)
        If ok And c.Efi And (pm.Flags(p) And PM_BYVAL) <> 0 Then ok = (pm.TypeId(p) = TY_LONGLONG)
        If c.Efi And (k > 1 Or Not ok) Then
            d.Add pm.FileName, pm.NodeLine(p), "UEFI gives Main two addresses: Main(ByVal ImageHandle As LongPtr, ByVal SystemTable As LongPtr), or a Type ByRef"
        ElseIf Not ok Then
            d.Add pm.FileName, pm.NodeLine(p), "Main of a bare program takes numbers and Booleans, ByVal or ByRef, and Types without Strings, objects or dynamic arrays"
        End If
        If params <> "" Then params = params & ", "
        rty = IIfS((pm.Flags(p) And PM_BYVAL) <> 0, IrType(pm.TypeId(p)), "ptr")
        params = params & rty & " %a" & k
        args = args & ", " & rty & " %a" & k
        k = k + 1
        p = pm.NextNode(p)
    Loop
    rty = "void"
    calling = "  %s = call i32 " & SymRef(c.ProcSymbol(MainProc)) & "(ptr null" & args
    If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then
        rty = IrType(pm.TypeId(pn))
        ok = IsCallbackNumber(pm.TypeId(pn))
        If c.Efi Then ok = (pm.TypeId(pn) = TY_LONG Or pm.TypeId(pn) = TY_LONGLONG)
        If Not ok Then d.Add pm.FileName, pm.NodeLine(pn), IIfS(c.Efi, "Main of a UEFI program is a Sub or gives a Long or LongLong", "Main of a bare program is a Sub or gives a number or a Boolean")
    End If
    If c.Efi Then
        If k = 0 Then params = "i64 %a0, i64 %a1"
        If k = 1 Then params = params & ", i64 %a1"
        t.AppendLine "@ube.bare.image = internal global i64 0, align 8"
        t.AppendLine "@ube.bare.table = internal global i64 0, align 8"
    End If
    t.AppendLine "define " & IIfS(c.Efi, "i64", rty) & " @UbeStart(" & params & ") #" & IIfL(c.MainHasAsm, 2, 0) & IIfS(c.Efi, " {", " section "".text.ube.first"" {")
    If c.Efi Then
        For k = 0 To 1
            If InStr(params, "ptr %a" & k) > 0 Then t.AppendLine "  %n" & k & " = ptrtoint ptr %a" & k & " to i64"
            t.AppendLine "  store i64 %" & IIfS(InStr(params, "ptr %a" & k) > 0, "n", "a") & k & ", ptr @ube.bare." & IIfS(k = 0, "image", "table") & ", align 8"
        Next
    End If
    If rty = "void" Then
        t.AppendLine calling & ") alwaysinline"
        t.AppendLine IIfS(c.Efi, "  ret i64 0", "  ret void")
    Else
        t.AppendLine "  %res = alloca " & rty & ", align 8"
        t.AppendLine "  store " & rty & " " & ZeroOf(pm.TypeId(pn)) & ", ptr %res, align 8"
        t.AppendLine calling & ", ptr %res) alwaysinline"
        t.AppendLine "  %v = load " & rty & ", ptr %res, align 8"
        If c.Efi And rty = "i32" Then t.AppendLine "  %w = sext i32 %v to i64": t.AppendLine "  ret i64 %w" Else t.AppendLine "  ret " & rty & " %v"
    End If
    t.AppendLine "}"
    If c.Efi Then
        ' the firmware ends the program (EFI_BOOT_SERVICES.Exit): with 0, or with the number of the error as a status of the kind that
        ' is free for programs. Without the firmware's services (after ExitBootServices) the processor stops.
        t.AppendLine "define void @ube.bare.fail(i32 %n) noinline cold noreturn #0 {"
        t.AppendLine "  %w = zext i32 %n to i64"
        t.AppendLine "  %st = or i64 %w, -4611686018427387904"
        t.AppendLine "  call void @ube.bare.leave(i64 %st)"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
        t.AppendLine "define void @ube.bare.end() noinline cold noreturn #0 {"
        t.AppendLine "  call void @ube.bare.leave(i64 0)"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
        t.AppendLine "define internal void @ube.bare.leave(i64 %st) noreturn #0 {"
        t.AppendLine "entry:"
        t.AppendLine "  %t = load i64, ptr @ube.bare.table, align 8"
        t.AppendLine "  %tp = inttoptr i64 %t to ptr"
        t.AppendLine "  %bp = getelementptr i8, ptr %tp, i64 96"
        t.AppendLine "  %b = load ptr, ptr %bp, align 8"
        t.AppendLine "  %z = icmp eq ptr %b, null"
        t.AppendLine "  br i1 %z, label %halt, label %go"
        t.AppendLine "go:"
        t.AppendLine "  %fp = getelementptr i8, ptr %b, i64 216"
        t.AppendLine "  %f = load ptr, ptr %fp, align 8"
        t.AppendLine "  %i = load i64, ptr @ube.bare.image, align 8"
        t.AppendLine "  %r = call i64 %f(i64 %i, i64 %st, i64 0, ptr null)"
        t.AppendLine "  br label %halt"
        t.AppendLine "halt:"
        t.AppendLine "  call void asm sideeffect ""cli\0A1:\0Ahlt\0Ajmp 1b"", ""{ax}""(i64 %st)"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
    Else
        ' the processor stops: the number is in eax, and the place of the error on top of the stack
        t.AppendLine "define void @ube.bare.fail(i32 %n) noinline cold noreturn #0 {"
        t.AppendLine "  call void asm sideeffect ""cli\0A1:\0Ahlt\0Ajmp 1b"", ""{ax}""(i32 %n)"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
        t.AppendLine "define void @ube.bare.end() noinline cold noreturn #0 {"
        t.AppendLine "  call void asm sideeffect ""cli\0A1:\0Ahlt\0Ajmp 1b"", ""{ax}""(i32 0)"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
    End If
End Sub

' The functions that LLVM calls for copies and fills that it does not write out (elsewhere the system's): not part of the link-time
' optimization, and left out when nothing calls them.
Public Function BareMemory(ByVal Efi As Boolean) As String
    Dim t As TextBuilder, nm As String, k As Long, a As String, z As String
    Set t = New TextBuilder
    t.AppendLine "target triple = ""x86_64-pc-" & IIfS(Efi, "windows-msvc", "linux-gnu") & """"
    ' (clang asks for this name in every Windows object that has floating-point code)
    If Efi Then t.AppendLine "@_fltused = constant i32 39029, align 4"
    For k = 0 To 2
        nm = Choose(k + 1, "memcpy", "memmove", "memset")
        If Efi Then a = "movq %rdi, %r9\0Amovq %rsi, %r10\0Amovq %rcx, %rdi\0Amovq %rdx, %rsi\0Amovq %r8, %rdx\0A" Else a = ""
        If Efi Then z = "movq %r9, %rdi\0Amovq %r10, %rsi\0Aretq" Else z = "retq"
        Select Case k
        Case 0: a = a & "movq %rdi, %rax\0Amovq %rdx, %rcx\0Arep movsb\0A" & z
        Case 1: a = a & "movq %rdi, %rax\0Amovq %rdx, %rcx\0Amovq %rdi, %r8\0Asubq %rsi, %r8\0Acmpq %rdx, %r8\0Ajb 1f\0Arep movsb\0A" & z & _
            "\0A1:\0Aleaq -1(%rdi,%rdx), %rdi\0Aleaq -1(%rsi,%rdx), %rsi\0Astd\0Arep movsb\0Acld\0A" & z
        Case 2: a = a & "movq %rdi, %r8\0Amovl %esi, %eax\0Amovq %rdx, %rcx\0Arep stosb\0Amovq %r8, %rax\0A" & z
        End Select
        t.AppendLine "define ptr @" & nm & "(ptr %d, " & IIfS(k = 2, "i32", "ptr") & " %s, i64 %n) naked nounwind noredzone {"
        t.AppendLine "  call void asm sideeffect """ & a & """, """"()"
        t.AppendLine "  unreachable"
        t.AppendLine "}"
    Next
    BareMemory = t.ToText()
End Function

Private Function IsMain(ByVal Node As Long) As Boolean
    IsMain = Not m.IsLibrary And LCase$(m.Text(Node)) = "main"
End Function

' The run-time error Number (an i32 operand): it does not come back.
Private Sub BareFail(ByVal Number As String)
    If mProcFailed Then Exit Sub
    BareLeave "ube.bare.fail", "i32 " & Number
End Sub

Private Sub BareLeave(ByVal Name As String, ByVal Arg As String)
    If InStr(mDeclared, "|" & Name & "|") = 0 Then
        mDeclared = mDeclared & Name & "|"
        mOut.AppendLine "declare void @" & Name & "(" & IIfS(Arg = "", "", "i32") & ") cold noreturn nounwind"
    End If
    Emit "call void @" & Name & "(" & Arg & ") noreturn"
    EmitTerm "unreachable"
End Sub

' A bare program can call Pi: its own procedure, or one of std-lib's that only calculates.
Private Function BareHas(ByVal Pi As Long) As Boolean
    Dim pm As SourceModule, nm As String, list As String
    Set pm = c.Module(c.ProcModule(Pi))
    If c.ProcIsDeclare(Pi) Then Exit Function
    If Not pm.IsLibrary Then BareHas = True: Exit Function
    nm = pm.Text(c.ProcNode(Pi))
    If m.IsLibrary Then BareHas = nm <> "MemAlloc": Exit Function          ' (what those below call)
    Select Case pm.ModuleName
    Case "Runtime"
        list = "CurRound CurMul CurCompare CurFromDouble CurToDouble CurToSingle CurToWhole CurMulDouble CurDiv CurOverDouble DoubleOverCur"
    Case "MathCore"
        list = "TwoTo"
    Case "Long128s"
        list = "L128Mul L128Div L128Mod L128FromDouble L128ToDouble L128FromDecimal L128ToDecimal L128CompareDec"
    Case "Decimals"
        list = "DecAdd DecSub DecMul DecDiv DecCompare DecWhole DecRound DecToDouble DecToUnits"
    Case "Conversion"
        list = "CBool CByte CInt CLng CLngLng CLng128 CLngPtr CSng CCur CDec CDbl CDate"
    End Select
    BareHas = InStr(" " & list & " ", " " & nm & " ") > 0
End Function

' What a programmer calls the thing that std-lib's Pi does for the compiler; "": not known.
Private Function BareWord(ByVal Pi As Long) As String
    Dim nm As String
    nm = c.Module(c.ProcModule(Pi)).Text(c.ProcNode(Pi))
    If nm = "Power" Then
        BareWord = "^ (but for 2 ^ n, 4, 8, 16, 64 and 256 ^ n)"
    ElseIf Left$(nm, 6) = "DecFor" Then
        BareWord = "For with a Decimal"
    ElseIf nm = "RoundFloat" Then
        BareWord = "Round to a number of decimals (of a Single or Double)"
    ElseIf nm = "DecFromDouble" Then
        BareWord = "a Single or Double made a Decimal"
    ElseIf Right$(nm, 8) = "FromText" Or Left$(nm, 5) = "StrTo" Then
        BareWord = "text as a number"
    ElseIf Left$(nm, 3) = "Str" Or Left$(nm, 4) = "Text" Or nm = "DecToStr" Or nm = "L128ToStr" Or nm = "L128ToBits" Then
        BareWord = "a String that is made while the program runs"
    ElseIf Left$(nm, 3) = "Var" Then
        BareWord = "a Variant"
    ElseIf nm = "TimerValue" Then
        BareWord = "Timer"
    ElseIf Left$(nm, 3) = "Arr" Then
        BareWord = "an array without bounds"
    End If
End Function

' The statement being made needs more than the processor. What: the function or object it names, "" when that is not known.
Private Sub BareRefuse(ByVal What As String)
    If What = "" Then
        Select Case m.Kind(mAtNode)
        Case ND_GOSUB, ND_ONGOTO: What = "GoSub"
        Case ND_ONERROR: What = "On Error"
        Case ND_RESUME: What = "Resume"
        Case ND_RAISE: What = "Err.Raise"
        Case ND_REDIM: What = "ReDim"
        Case ND_PRINT, ND_INPUT, ND_GETPUT: What = "a statement for files"
        Case ND_CALLNEW: What = "CallNew"
        Case ND_SYNCLOCK: What = "SyncLock"
        Case Else: What = "this statement"
        End Select
    End If
    Err1 mAtNode, What & " needs memory management or an operating system, which a bare program does not have"
End Sub

' What a bare program cannot hold in a value of type Ty: "" or its description.
Private Function BareFault(ByVal Ty As Long) As String
    If c.IsArrayType(Ty) Then Ty = c.ElemType(Ty)
    If c.IsUdtType(Ty) Then
        If c.UdtHolds(Ty - TY_UDT, 3) Or c.UdtHolds(Ty - TY_UDT, 2) Or c.UdtHolds(Ty - TY_UDT, 4) Then BareFault = "a Type with a String, a Variant, an object or an array without bounds"
    ElseIf Ty = TY_STRING Or Ty = TY_VARIANT Or c.IsFixStr(Ty) Then
        BareFault = AType(Ty)
    ElseIf Ty = TY_NONE Then
    ElseIf IsObj(Ty) Then
        BareFault = "an object"
    End If
End Function

' The variable, parameter or Function Node of type Ty: an error when a bare program cannot have it.
Private Sub BareType(ByVal Node As Long, ByVal Ty As Long, ByVal IsParam As Boolean)
    Dim s As String
    s = BareFaultOf(m, Node, Ty, IsParam)
    If s <> "" Then Err1 Node, s
End Sub

Private Function BareFaultOf(ByVal Cm As SourceModule, ByVal Node As Long, ByVal Ty As Long, ByVal IsParam As Boolean) As String
    Dim s As String
    s = BareFault(Ty)
    If s = "" And c.IsArrayType(Ty) And Not IsParam Then
        If Cm.Kind(Node) <> ND_DIM Then
            s = "an array"
        ElseIf Cm.B(Node) = 0 Then
            s = "an array without bounds"
        End If
    End If
    If s <> "" Then BareFaultOf = Cm.Text(Node) & " is " & s & ", which needs memory management: a bare program has none"
End Function

Private Sub CheckBareVar(ByVal Node As Long)
    Dim s As String
    s = BareFaultOf(m, Node, m.TypeId(Node), False)
    If s = "" And IsBareArray(m, Node) Then If BareBytes(m, Node, False) < 0 Then s = "the array " & m.Text(Node) & " is larger than 2 GB"
    If s <> "" Then d.Add m.FileName, m.NodeLine(Node), s
End Sub

' Node (module Cm) declares an array with bounds, in a bare program: the variable is its elements, one after the other.
Private Function IsBareArray(ByVal Cm As SourceModule, ByVal Node As Long) As Boolean
    If Not c.Bare Then Exit Function
    If c.IsArrayType(Cm.TypeId(Node)) Then IsBareArray = (Cm.B(Node) <> 0)
End Function

' The bytes of its elements; -1: more than 2 GB.
Private Function BareBytes(ByVal Cm As SourceModule, ByVal Node As Long, ByVal Locals As Boolean) As Long
    Dim lo() As String, cn() As String, k As Long, total As Double
    total = ElemSize(c.ElemType(Cm.TypeId(Node)))
    For k = 0 To FixedDims(Cm, Node, lo, cn, Locals) - 1
        total = total * CDbl(cn(k))
    Next
    If total > 2147483647# Then BareBytes = -1 Else If total > 0 Then BareBytes = total Else BareBytes = 1
    If BareBytes < 0 And Locals Then Err1 Node, "the array " & Cm.Text(Node) & " is larger than 2 GB": BareBytes = 1
End Function

Private Function BareAlign(ByVal Ty As Long) As Long
    BareAlign = c.StoreAlign(c.ElemType(Ty))
    If BareAlign < 8 Then BareAlign = 8
End Function

' Its type, first value and alignment for LLVM.
Private Function BareStorage(ByVal Cm As SourceModule, ByVal Node As Long, ByVal Locals As Boolean) As String
    BareStorage = "[" & BareBytes(Cm, Node, Locals) & " x i8] zeroinitializer, align " & BareAlign(Cm.TypeId(Node))
End Function

' The whole array at Data for a procedure that takes any array of its type: a descriptor in the frame, laid out as Runtime's, but with the
' size of all elements at +40. Gives the slot with its address.
Private Function BareDesc(ByVal Data As String, ByVal Ty As Long, ByVal DeclMod As Long, ByVal DeclNode As Long, ByVal Locals As Boolean) As String
    Dim lo() As String, cn() As String, n As Long, k As Long, buf As String
    If mProcFailed Then Exit Function
    n = FixedDims(c.Module(DeclMod), DeclNode, lo, cn, Locals)
    mTmp = mTmp + 1
    buf = "%desc." & mTmp
    BareDesc = "%descp." & mTmp
    mAlloca.AppendLine "  " & buf & " = alloca [" & (56 + 16 * n) & " x i8], align 8"
    mAlloca.AppendLine "  " & BareDesc & " = alloca ptr, align 8"
    BarePut buf, 0, "i64 " & n
    BarePut buf, 8, "i64 3"
    BarePut buf, 16, "i64 0"
    BarePut buf, 24, "i64 " & ElemSize(c.ElemType(Ty))
    BarePut buf, 32, "i64 0"
    BarePut buf, 40, "i64 " & BareBytes(c.Module(DeclMod), DeclNode, Locals)
    BarePut buf, 48, "ptr " & Data
    For k = 0 To n - 1
        BarePut buf, 56 + 16 * k, "i64 " & cn(k)
        BarePut buf, 64 + 16 * k, "i64 " & lo(k)
    Next
    Emit "store ptr " & buf & ", ptr " & BareDesc & ", align 8"
End Function

Private Sub BarePut(ByVal Buf As String, ByVal At As Long, ByVal Value As String)
    Dim p As String
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & Buf & ", i64 " & At
    Emit "store " & Value & ", ptr " & p & ", align 8"
End Sub

Private Function BareGet(ByVal Buf As String, ByVal At As Long, ByVal It As String) As String
    Dim p As String
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & Buf & ", i64 " & At
    BareGet = NewTmp(): Emit BareGet & " = load " & It & ", ptr " & p & ", align 8"
End Function

' LBound or UBound of dimension Dimv (an i64) of the array with the descriptor Dv.
Private Function BareBound(ByVal Dv As String, ByVal Dimv As String, ByVal Upper As Boolean) As String
    Dim k As String, b As String, p As String, lo As String, cn As String, t As String
    k = NewTmp(): Emit k & " = sub i64 " & Dimv & ", 1"
    b = NewTmp(): Emit b & " = icmp uge i64 " & k & ", " & BareGet(Dv, 0, "i64")
    RaiseIf b, 9
    t = NewTmp(): Emit t & " = shl i64 " & k & ", 4"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & Dv & ", i64 " & t
    lo = BareGet(p, 64, "i64")
    If Not Upper Then BareBound = lo: Exit Function
    cn = BareGet(p, 56, "i64")
    t = NewTmp(): Emit t & " = add i64 " & lo & ", " & cn
    BareBound = NewTmp(): Emit BareBound & " = sub i64 " & t & ", 1"
End Function

' Erase: all elements become 0.
Private Sub BareErase(ByVal Slot As String)
    Dim dv As String
    dv = NewTmp(): Emit dv & " = load ptr, ptr " & Slot & ", align 8"
    NeedIntrinsic "memset"
    Emit "call void @llvm.memset.p0.i64(ptr " & BareGet(dv, 48, "ptr") & ", i8 0, i64 " & BareGet(dv, 40, "i64") & ", i1 false)"
End Sub

' VarPtr of a whole array with bounds: the place of its first element.
Private Function BareArrayAt(ByVal Node As Long, ByRef At As String) As Boolean
    Dim ty As Long, w As Long, i As Long, dm As Long, dn As Long, slot As String
    Node = Whole(Node)
    If Not FindArrayVar(Node, ty, w, i, dm, dn) Then Exit Function
    If Not ArrayVarRef(Node, slot, ty, w, dm, dn) Then Exit Function
    slot = LoadPtr(slot)
    At = BareGet(slot, 48, "ptr")
    BareArrayAt = Not mProcFailed
End Function

' Name (MemLong ...) is the compiler's own form for memory at an address: in std-lib, and in a bare program that has nothing of that name.
Private Function LowName(ByVal Name As String) As Boolean
    Dim amb As Boolean
    If m.IsLibrary Then LowName = True: Exit Function
    If Not c.Bare Then Exit Function
    If FindLocal(Name) >= 0 Then Exit Function
    If c.FindVar(Name, mIdx, amb) >= 0 Or amb Then Exit Function
    If c.FindProc(Name, mIdx, amb) >= 0 Or amb Then Exit Function
    LowName = True
End Function

' A bare program's own access to memory at an address is done as written: a device may be there.
Private Function Volatile() As String
    If c.Bare And Not m.IsLibrary Then Volatile = "volatile "
End Function

' An expression with constant texts, worked out now: a & b, Len("abc"), Asc("A").
Private Function BareText(ByVal Node As Long, ByRef Ty As Long, ByRef Result As String) As Boolean
    Dim v As String, vty As Long, pi As Long, nm As String
    If m.IsLibrary Then Exit Function
    If ConstValue(m, Node, v, vty, 0) Then
        If vty = TY_STRING Then Ty = TY_STRING: Result = StringConst(v): BareText = True: Exit Function
    End If
    If m.Kind(Node) <> ND_INDEX Then Exit Function
    If m.B(Node) = 0 Then Exit Function
    pi = LibraryProc(m.A(Node))
    If pi < 0 Then Exit Function
    If c.Module(c.ProcModule(pi)).ModuleName <> "Strings" Then Exit Function
    nm = LCase$(c.Module(c.ProcModule(pi)).Text(c.ProcNode(pi)))
    If nm <> "len" And nm <> "lenb" And nm <> "asc" And nm <> "ascw" Then Exit Function
    If m.NextNode(m.B(Node)) <> 0 Then Exit Function
    If Not ConstValue(m, m.A(m.B(Node)), v, vty, 0) Then Exit Function
    If vty <> TY_STRING Then Exit Function
    If (nm = "asc" Or nm = "ascw") And v = "" Then Exit Function
    Ty = TY_LONG
    Select Case nm
    Case "len": Result = CStr(Len(v))
    Case "lenb": Result = CStr(2 * Len(v))
    Case Else
        ' (Asc of a character beyond ASCII would ask for the system's code page)
        If nm = "asc" And (AscW(v) < 0 Or AscW(v) > 127) Then Exit Function
        Ty = TY_INTEGER
        Result = CStr(AscW(v))
    End Select
    BareText = True
End Function

' ================================================================ helpers

Private Function SymRef(ByVal Symbol As String) As String
    ' (an @ in a name of a library for Linux would be read as its version)
    If c.IsComponent Then If c.TargetLinux Then Symbol = Replace(Symbol, "@", "?_")
    SymRef = "@""" & Symbol & """"
End Function

Private Function IrType(ByVal Ty As Long) As String
    If Ty >= TY_CLASS Or Ty < 0 Then IrType = "ptr": Exit Function     ' an object, an array, a UDT's address
    Select Case Ty
    Case TY_BOOLEAN, TY_INTEGER: IrType = "i16"
    Case TY_BYTE: IrType = "i8"
    Case TY_LONG: IrType = "i32"
    Case TY_LONGLONG: IrType = "i64"
    Case TY_STRING: IrType = "ptr"
    Case TY_DOUBLE, TY_DATE: IrType = "double"
    Case TY_CURRENCY: IrType = "i64"
    Case TY_DECIMAL, TY_LONG128: IrType = "i128"
    Case TY_SINGLE: IrType = "float"
    Case TY_NOTHING, TY_VARIANT: IrType = "ptr"
    Case Else: IrType = "i64"
    End Select
End Function

' The LLVM type of a variable's storage: a user-defined type's bytes, else its value's type.
Private Function StorageType(ByVal Ty As Long) As String
    If IsInline(Ty) Then StorageType = "[" & c.StoreSize(Ty) & " x i8]" Else StorageType = IrType(Ty)
End Function

' A value of type Ty is its storage's address: a user-defined type, a fixed-length String (whose value
' Eval reads as a String, FixedValue).
Private Function IsInline(ByVal Ty As Long) As Boolean
    IsInline = c.IsUdtType(Ty) Or c.IsFixStr(Ty) Or Ty = TY_VARIANT
End Function

Private Function ZeroOf(ByVal Ty As Long) As String
    If Ty >= TY_CLASS Or Ty = TY_NOTHING Or Ty < 0 Then ZeroOf = "null": Exit Function
    Select Case Ty
    Case TY_STRING: ZeroOf = "null"
    Case TY_DOUBLE, TY_SINGLE, TY_DATE: ZeroOf = "0.0"
    Case Else: ZeroOf = "0"
    End Select
End Function

Private Function IsInt(ByVal Ty As Long) As Boolean
    IsInt = (Ty = TY_BYTE Or Ty = TY_INTEGER Or Ty = TY_LONG Or Ty = TY_LONGLONG Or Ty = TY_BOOLEAN)
End Function

' A Single, a Double or a Date, which is a Double.
Private Function IsFloat(ByVal Ty As Long) As Boolean
    IsFloat = (Ty = TY_SINGLE Or Ty = TY_DOUBLE Or Ty = TY_DATE)
End Function

Private Function IsNum(ByVal Ty As Long) As Boolean
    IsNum = IsInt(Ty) Or IsFloat(Ty) Or Ty = TY_CURRENCY Or Ty = TY_DECIMAL Or Ty = TY_LONG128
End Function

' The IR operand of a constant number (Compilation.ConstValue's text): LLVM reads a Single, too, as the
' bits of the Double of its value.
Private Function NumOperand(ByVal Value As String, ByVal Ty As Long) As String
    If IsFloat(Ty) Then
        NumOperand = "0x" & Value
    ElseIf Ty = TY_DECIMAL Then
        NumOperand = DcImage(Value)
    Else
        NumOperand = Value
    End If
End Function

' A type's name with its article.
Private Function AType(ByVal Ty As Long) As String
    AType = TypeName2(Ty)
    If InStr("AEIO", UCase$(Left$(AType, 1))) > 0 Then AType = "an " & AType Else AType = "a " & AType
End Function

Private Function TypeName2(ByVal Ty As Long) As String
    If Ty < 0 Then TypeName2 = TypeName2(c.ElemType(Ty)) & "()": Exit Function
    If c.IsUdtType(Ty) Then TypeName2 = c.UdtName(Ty - TY_UDT): Exit Function
    If c.IsFixStr(Ty) Then TypeName2 = "String * " & c.FixLen(Ty): Exit Function
    If Ty >= TY_CLASS Then TypeName2 = Replace(c.Module(Ty - TY_CLASS).ModuleName, "@", ""): Exit Function
    If Ty = TY_NOTHING Then TypeName2 = "Nothing": Exit Function
    Select Case Ty
    Case TY_BOOLEAN: TypeName2 = "Boolean"
    Case TY_BYTE: TypeName2 = "Byte"
    Case TY_INTEGER: TypeName2 = "Integer"
    Case TY_LONG: TypeName2 = "Long"
    Case TY_LONGLONG: TypeName2 = "LongLong"
    Case TY_LONG128: TypeName2 = "Long128"
    Case TY_STRING: TypeName2 = "String"
    Case TY_DOUBLE: TypeName2 = "Double"
    Case TY_CURRENCY: TypeName2 = "Currency"
    Case TY_DECIMAL: TypeName2 = "Decimal"
    Case TY_DATE: TypeName2 = "Date"
    Case TY_SINGLE: TypeName2 = "Single"
    Case TY_VARIANT: TypeName2 = "Variant"
    Case Else: TypeName2 = "Any"
    End Select
End Function

Private Function NewTmp() As String
    mTmp = mTmp + 1
    NewTmp = "%t" & CStr(mTmp)
End Function

Private Function NewLabel() As String
    mLabel = mLabel + 1
    NewLabel = "L" & CStr(mLabel)
End Function

Private Sub Emit(ByVal Text As String)
    If Not mOpen Then
        ' code after a jump: give it a block of its own, which nothing reaches
        mBody.AppendLine NewLabel() & ":"
        mOpen = True
    End If
    If mShare Then
        mBody.AppendLine "  " & SharedAccess(Text)
    Else
        mBody.AppendLine "  " & Text
    End If
End Sub

' Ends the current block with a jump.
Private Sub EmitBr(ByVal Label As String)
    If mOpen Then mBody.AppendLine "  br label %" & Label
    mOpen = False
End Sub

' The block of the program's label Name: u. and the name, or its place in the list of labels when the name does not fit in LLVM's code.
Private Function LabelBlock(ByVal Name As String) As String
    Dim k As Long, a As Long
    Name = LCase$(Name)
    LabelBlock = "u." & Name
    For k = 1 To Len(Name)
        a = AscW(Mid$(Name, k, 1)) And &HFFFF&
        If k > 200 Or Not ((a >= 97 And a <= 122) Or (a >= 48 And a <= 57) Or a = 95) Then
            LabelBlock = "u.$" & InStr(mUserLabels, "|" & Name & "|")
            Exit Function
        End If
    Next
End Function

' The storage of the local variable Name. LLVM cuts longer names than 1024 characters, so a long one gets its number in the procedure.
Private Function LocalSlot(ByVal Name As String) As String
    If Len(Name) > 200 Then Name = Left$(Name, 200) & "#" & mLCount
    LocalSlot = "%""v." & LCase$(Name) & """"
End Function

' The symbol Slot (@"...") can stand in an instruction as it is.
Private Function AsmSymbol(ByVal Slot As String) As Boolean
    Dim k As Long, a As Long
    For k = 3 To Len(Slot) - 1
        a = AscW(LCase$(Mid$(Slot, k, 1))) And &HFFFF&
        If k = 3 And (a < 97 Or a > 122) And a <> 95 Then Exit Function
        If Not ((a >= 97 And a <= 122) Or (a >= 48 And a <= 57) Or a = 95 Or a = 46) Then Exit Function
    Next
    AsmSymbol = True
End Function

' A load or store of a number or an address in a module variable or a field of the object, in a program with threads: LLVM may not
' keep it in a register from one round of a loop to the next, or put it off, since another thread may read or write it meanwhile.
' On the processor it is the same instruction. In the test of a Do loop the same goes for an element or a member (mInTest).
Private Function SharedAccess(ByVal Text As String) As String
    Dim a As Long, p As Long, q As Long, ty As String
    SharedAccess = Text
    p = InStr(Text, " = load ")
    If p > 0 Then
        a = p + 8
        q = InStr(a, Text, ", ptr ")
        If q = 0 Then Exit Function
        ty = Mid$(Text, a, q - a)
        If Not SharedPlace(Mid$(Text, q + 6, 4)) Then If Not (mInTest And Mid$(Text, q + 6, 2) = "%t" And Mid$(Text, q + 8, 1) >= "0" And Mid$(Text, q + 8, 1) <= "9") Then Exit Function
    ElseIf Left$(Text, 6) = "store " Then
        a = 7
        q = InStrRev(Text, ", ptr ")
        If q = 0 Then Exit Function
        If Not SharedPlace(Mid$(Text, q + 6, 4)) Then Exit Function
        ty = Mid$(Text, a, InStr(a, Text, " ") - a)
    Else
        Exit Function
    End If
    Select Case ty
    Case "i8", "i16", "i32", "i64", "float", "double", "ptr"
    Case Else: Exit Function
    End Select
    p = InStr(q + 6, Text, ", align ")
    If p = 0 Then Exit Function
    If Val(Mid$(Text, p + 8)) < SizeOfIr(ty) Then Exit Function
    SharedAccess = Left$(Text, a - 1) & "atomic " & Mid$(Text, a, p - a) & " monotonic" & Mid$(Text, p)
End Function

Private Function SharedPlace(ByVal Start As String) As Boolean
    SharedPlace = (Left$(Start, 2) = "@""" Or Left$(Start, 3) = "%ft")
End Function

Private Function SizeOfIr(ByVal Ty As String) As Long
    Select Case Ty
    Case "i8": SizeOfIr = 1
    Case "i16": SizeOfIr = 2
    Case "i32", "float": SizeOfIr = 4
    Case Else: SizeOfIr = 8
    End Select
End Function

Private Sub EmitTerm(ByVal Text As String)
    If mOpen Then mBody.AppendLine "  " & Text
    mOpen = False
End Sub

Private Sub StartBlock(ByVal Label As String)
    If mOpen Then mBody.AppendLine "  br label %" & Label
    mBody.AppendLine Label & ":"
    mOpen = True
End Sub

Private Sub Err1(ByVal Node As Long, ByVal Message As String)
    ' the first error of a procedure only: what follows it may come from the code left unmade
    If mProcFailed Then Exit Sub
    d.Add m.FileName, m.NodeLine(Node), Message
    mProcFailed = True
End Sub

' Writes a declaration of a procedure of another module (once).
Private Sub NeedDeclare(ByVal ProcIndex As Long)
    Dim sym As String
    If c.Bare Then If Not BareHas(ProcIndex) Then BareRefuse BareWord(ProcIndex): Exit Sub
    WantProc ProcIndex
    If c.ProcModule(ProcIndex) = mIdx And Not c.ProcIsDeclare(ProcIndex) Then Exit Sub
    If IsLoadedDeclare(ProcIndex) Then
        ' a program's Declare: its address is found at the first call and kept in a slot that every
        ' module using it shares
        sym = DeclSlotName(ProcIndex)
        If InStr(mDeclared, "|" & sym & "|") > 0 Then Exit Sub
        mDeclared = mDeclared & sym & "|"
        mOut.AppendLine "$" & Mid$(sym, 2) & " = comdat any"
        mOut.AppendLine sym & " = linkonce_odr global i64 0, comdat, align 8"
        Exit Sub
    End If
    sym = c.ProcSymbol(ProcIndex)
    If InStr(mDeclared, "|" & sym & "|") > 0 Then Exit Sub
    mDeclared = mDeclared & sym & "|"
    mOut.AppendLine DeclareOf(ProcIndex)
    If c.ProcIsDeclare(ProcIndex) Then
        Dim pm As SourceModule, lib As String
        Set pm = c.Module(c.ProcModule(ProcIndex))
        lib = pm.Text2(c.ProcNode(ProcIndex))
        If Not c.TargetLinux Then lib = LCase$(lib)                   ' (Linux's names of files are exact)
        mImports = mImports & lib & "|" & sym & vbLf
    End If
End Sub

Private Function DeclareOf(ByVal ProcIndex As Long) As String
    Dim pm As SourceModule, pn As Long, p As Long, s As String, ret As String
    WantProc ProcIndex
    Set pm = c.Module(c.ProcModule(ProcIndex))
    pn = c.ProcNode(ProcIndex)
    If c.ProcIsDeclare(ProcIndex) Then
        If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then ret = IrType(pm.TypeId(pn)) Else ret = "void"
        p = pm.A(pn)
        Do While p <> 0
            If s <> "" Then s = s & ", "
            s = s & DeclareParamType(pm, p)
            p = pm.NextNode(p)
        Loop
        If c.TargetLinux Then
            DeclareOf = "declare " & ret & " " & SymRef(c.ProcSymbol(ProcIndex)) & "(" & s & ")"
        Else
            DeclareOf = "declare dllimport " & ret & " " & SymRef(c.ProcSymbol(ProcIndex)) & "(" & s & ")"
        End If
    Else
        s = "ptr"
        If pm.IsClass Then s = "ptr, ptr"   ' %tb, %me
        p = pm.A(pn)
        Do While p <> 0
            If (pm.Flags(p) And PM_BYVAL) <> 0 Then s = s & ", " & IrType(pm.TypeId(p)) Else s = s & ", ptr"
            p = pm.NextNode(p)
        Loop
        If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then s = s & ", ptr"
        DeclareOf = "declare i32 " & SymRef(c.ProcSymbol(ProcIndex)) & "(" & s & ")"
    End If
End Function

' A Declare of a program (not of std-lib): loaded at its first call, as 00-foundations.md "Declare
' statements" says, so a missing library is a run-time error of the call, as in VB6.
Private Function IsLoadedDeclare(ByVal ProcIndex As Long) As Boolean
    If Not c.ProcIsDeclare(ProcIndex) Then Exit Function
    IsLoadedDeclare = Not c.Module(c.ProcModule(ProcIndex)).IsLibrary Or c.Module(c.ProcModule(ProcIndex)).ComKind <> 0 Or IsGtkDeclare(ProcIndex)
End Function

' One of std-lib's for GTK (Lib "~gtk"): loaded at its first call too, by std-lib's own GtkCalls.GtkAddress, which knows what its files are named.
Private Function IsGtkDeclare(ByVal ProcIndex As Long) As Boolean
    With c.Module(c.ProcModule(ProcIndex))
        If .IsLibrary Then IsGtkDeclare = Left$(.Text2(c.ProcNode(ProcIndex)), 1) = "~"
    End With
End Function

' The slot that keeps the address of program Declare ProcIndex.
Private Function DeclSlotName(ByVal ProcIndex As Long) As String
    Dim pm As SourceModule
    Set pm = c.Module(c.ProcModule(ProcIndex))
    DeclSlotName = SymRef("decl." & pm.SymbolName & "." & pm.Text(c.ProcNode(ProcIndex)))
End Function

' The IR type list of a Declare's parameters, for a call through its address.
Private Function DeclareParamList(ByVal pm As SourceModule, ByVal Pn As Long) As String
    Dim p As Long, s As String
    p = pm.A(Pn)
    Do While p <> 0
        If s <> "" Then s = s & ", "
        s = s & DeclareParamType(pm, p)
        p = pm.NextNode(p)
    Loop
    DeclareParamList = s
End Function

Private Function DeclareParamType(ByVal pm As SourceModule, ByVal p As Long) As String
    If (pm.Flags(p) And PM_BYVAL) = 0 Then
        DeclareParamType = "ptr"
    ElseIf pm.Text2(p) = "any" Then
        DeclareParamType = "i64"
    Else
        DeclareParamType = IrType(pm.TypeId(p))
    End If
End Function

' A string constant: a pointer to its first unit, with its length as 8 bytes in front. A long text has one in the module,
' however often it is used.
Private Function StringConst(ByVal Value As String) As String
    Dim i As Long, n As Long, name As String
    n = Len(Value)
    If n >= LONG_TEXT Then
        For i = 1 To mLongCount
            If mLongTexts(i) = Value Then name = mLongNames(i): Exit For
        Next
    End If
    If name <> "" Then StringConst = "getelementptr inbounds (i8, ptr " & name & ", i64 8)": Exit Function
    mStrCount = mStrCount + 1
    name = "@str." & CStr(mStrCount)
    If n >= LONG_TEXT Then
        If mLongCount Mod 50 = 0 Then
            ReDim Preserve mLongTexts(1 To mLongCount + 50)
            ReDim Preserve mLongNames(1 To mLongCount + 50)
        End If
        mLongCount = mLongCount + 1
        mLongTexts(mLongCount) = Value
        mLongNames(mLongCount) = name
    End If
    If n = 0 Then
        mConsts.AppendLine name & " = private unnamed_addr constant <{ i64, i16 }> <{ i64 0, i16 0 }>, align 8"
    Else
        mConsts.Append name & " = private unnamed_addr constant <{ i64, [" & n & " x i16], i16 }> <{ i64 " & _
            CStr(n * 2) & ", [" & n & " x i16] ["
        For i = 1 To n
            If i > 1 Then mConsts.Append ", "
            mConsts.Append "i16 " & CStr(AscW(Mid$(Value, i, 1)) And &HFFFF&)
        Next
        mConsts.AppendLine "], i16 0 }>, align 8"
    End If
    StringConst = "getelementptr inbounds (i8, ptr " & name & ", i64 8)"
End Function

' Piece Number of what the form has in its .frx file, as a constant: the size as a LongLong, then the bytes.
Private Function FrxConst(ByVal Number As Long) As String
    Dim name As String, start As Long, n As Long, k As Long, hexed(0 To 255) As String
    For k = 0 To 255
        hexed(k) = "\" & Right$("0" & Hex$(k), 2)
    Next
    start = m.FormData.DataStart(Number)
    n = m.FormData.DataStart(Number + 1) - start
    mStrCount = mStrCount + 1
    name = "@frx." & CStr(mStrCount)
    mConsts.Append name & " = private unnamed_addr constant <{ i64, [" & n & " x i8] }> <{ i64 " & n & ", [" & n & " x i8] c"""
    For k = start To start + n - 1
        mConsts.Append hexed(m.FormData.DataByte(k))
    Next
    mConsts.AppendLine """ }>, align 8"
    FrxConst = name
End Function

' ================================================================ procedures

' Procedure P, at Node. (P may be another version of the one at Node: Compilation.MakeVersions.)
Private Sub GenProc(ByVal Node As Long, ByVal P As Long)
    Dim s As String, sym As String, linkage As String, i As Long
    mProc = Node
    mVersion = False
    mAsked = c.HasCopies And c.DebugBuild And m.IsLibrary And m.ModuleName = "DebugEval" And m.Text(Node) = "BuiltIn"
    If c.HasCopies Then
        mVersion = c.IsVersion(P)
        If m.CopyNode > 0 Then mShare = (c.HasThreads Or c.Bare) And m.IsCopied(Node)
    End If
    mIsFunction = (m.Flags(Node) And PF_FUNCTION) <> 0
    mResultType = m.TypeId(Node)
    ResetProc
    mHasHandler = HasHandler(m.B(Node))
    If c.DebugBuild Then mDbg = c.Debugged(mIdx) And (m.FirstMade = 0 Or Node < m.FirstMade) And Left$(m.Text(Node), 1) <> "$" And (Not m.IsLibrary Or (m.IsCopied(Node) And Not mVersion))
    CollectLabels m.B(Node)
    If mJumps <> "" Then FindEntered

    sym = c.ProcSymbol(P)
    If (m.Flags(Node) And (PF_PUBLIC Or PF_FRIEND)) <> 0 Or (mDbg And c.Edits) Then linkage = "" Else linkage = "internal "
    If m.IsClass Then
        If c.ClassExtended(mIdx) And (LCase$(m.Text(Node)) = "class_initialize" Or LCase$(m.Text(Node)) = "class_terminate") Then linkage = ""
    End If
    s = "ptr %tb"
    If m.IsClass Then s = s & ", ptr %me"
    p = m.A(Node)
    i = 0
    Do While p <> 0
        GenParam p, i, s
        p = m.NextNode(p)
    Loop
    GenProcBody Node, sym, linkage, s
End Sub

' Nothing of an earlier procedure is left.
Private Sub ResetProc()
    mProcFailed = False
    Set mBody = New TextBuilder
    Set mAlloca = New TextBuilder
    Set mInit = New TextBuilder
    mLCount = 0
    ReDim mLName(0 To 15): ReDim mLType(0 To 15): ReDim mLSlot(0 To 15)
    ReDim mLOwned(0 To 15): ReDim mLConst(0 To 15): ReDim mLNew(0 To 15): ReDim mLDecl(0 To 15)
    ReDim mLShared(0 To 15): ReDim mLRef(0 To 15)
    mByCopy = False
    mStmtCount = 0
    ReDim mNextTarget(0 To 63)
    mTempSlots = 0
    ReDim mSlotKind(0 To 15)
    mUserLabels = "|"
    mHandlerCount = 0
    ReDim mHandlerLabels(0 To 7)
    mExitForCount = 0: ReDim mExitFor(0 To 7)
    mExitDoCount = 0: ReDim mExitDo(0 To 7)
    mWithCount = 0
    ReDim mWithNode(0 To 3): ReDim mWithTy(0 To 3): ReDim mWithObj(0 To 3): ReDim mWithPtr(0 To 3)
    ReDim mWithStore(0 To 3): ReDim mWithLocks(0 To 3)
    mEachCount = 0: ReDim mEachNode(0 To 3): ReDim mEachHeld(0 To 3): ReDim mEachSync(0 To 3): ReDim mEachFirst(0 To 3): ReDim mEachLast(0 To 3): ReDim mEachFlag(0 To 3)
    mHasGoSub = False
    mHasAsm = False
    mResumeLabels = "|"
    mWithPath = "."
    mCollectPath = "."
    mJumps = "": mEntered = "|": mJumpedOut = "|": mHasHandlerLabel = False: mLoopDo = False: mInTest = False
    mLabelPath = "|"
    mGoSubCount = 0
    mFixBack = ""
    mExplicit = 0
    mGoSubList = ""
    mHeapCount = 0: ReDim mHeapName(0 To 3): ReDim mHeapSize(0 To 3)
    mFrameBytes = 0
    mObjects = ""
    mHasHandler = False
    mLine = "0"
    mHasLines = False
    mDbg = False
    mDbgStop = False
    mDbgSeen = 0
    Set mDbgList = New TextBuilder
    Set mDbgGo = New TextBuilder
    mDbgBlocks = "{ i32, i32 } zeroinitializer"
    mDbgBlock = 0
    mDbgBlockCount = 1
    mDbgWithCount = 0
    Set mDbgKeep = New TextBuilder
    mDbgNames = ""
    mDbgOut = ""
    mDbgJoin = False
End Sub

' Parameter p, number i + 1, of the procedure being written; s is the list of the LLVM parameters.
Private Sub GenParam(ByVal p As Long, ByRef i As Long, ByRef s As String)
        Dim nm As String
        nm = m.Text(p)
        If c.Bare Then BareType p, m.TypeId(p), True
        If (m.Flags(p) And PM_BESIDE) <> 0 Then nm = nm & STD_MARK
        i = i + 1
        If c.Carries Then NoteObject UBound(Split(s, ", ")) + 1, m.TypeId(p), IIfL((m.Flags(p) And PM_BYVAL) <> 0, 0, 2)
        If (m.Flags(p) And PM_BYVAL) <> 0 And m.TypeId(p) = TY_VARIANT Then
            ' the caller's temporary itself: what it holds belongs to this procedure, which leaves it Empty
            s = s & ", ptr %p" & i
            AddLocal nm, TY_VARIANT, "%p" & i, True, 0
        ElseIf (m.Flags(p) And PM_BYVAL) <> 0 Then
            s = s & ", " & IrType(m.TypeId(p)) & " %p" & i
            ' a ByVal String or object belongs to the procedure (the caller handed it over)
            AddLocal nm, m.TypeId(p), LocalSlot(nm), Owns(m.TypeId(p)), 0
            mAlloca.AppendLine "  " & mLSlot(mLCount - 1) & " = alloca " & IrType(m.TypeId(p)) & ", align " & VarAlign(m.TypeId(p))
            mInit.AppendLine "  store " & IrType(m.TypeId(p)) & " %p" & i & ", ptr " & mLSlot(mLCount - 1) & ", align 8"
        Else
            s = s & ", ptr %p" & i
            AddLocal nm, m.TypeId(p), "%p" & i, False, 0
            mLRef(mLCount - 1) = (m.TypeId(p) = TY_VARIANT Or (m.Flags(p) And PM_PARAMARRAY) <> 0)
        End If
End Sub

Private Sub GenProcBody(ByVal Node As Long, ByVal sym As String, ByVal linkage As String, ByVal s As String)
    Dim checks As Boolean
    If mIsFunction And c.Bare Then BareType Node, mResultType, False
    If mIsFunction Then
        If c.Carries Then NoteObject UBound(Split(s, ", ")) + 1, mResultType, 4
        s = s & ", ptr %result"
        AddLocal m.Text(Node), mResultType, "%""fn.result""", Owns(mResultType), 0
        If c.IsUdtType(mResultType) Or mResultType = TY_VARIANT Then
            AllocUdt "%""fn.result""", mResultType
        Else
            mAlloca.AppendLine "  %""fn.result"" = alloca " & IrType(mResultType) & ", align " & VarAlign(mResultType)
            mInit.AppendLine "  store " & IrType(mResultType) & " " & ZeroOf(mResultType) & ", ptr %""fn.result"", align 8"
        End If
    End If
    mAlloca.AppendLine "  %status = alloca i32, align 4"
    mInit.AppendLine "  store i32 0, ptr %status, align 4"
    If mHasHandler Then
        mAlloca.AppendLine "  %curstmt = alloca i32, align 4"
        mAlloca.AppendLine "  %errstmt = alloca i32, align 4"
        mAlloca.AppendLine "  %errmode = alloca i32, align 4"
        mAlloca.AppendLine "  %handler = alloca i32, align 4"
        mAlloca.AppendLine "  %inhandler = alloca i32, align 4"
        mInit.AppendLine "  store i32 0, ptr %curstmt, align 4"
        mInit.AppendLine "  store i32 0, ptr %errstmt, align 4"
        mInit.AppendLine "  store i32 0, ptr %errmode, align 4"
        mInit.AppendLine "  store i32 0, ptr %handler, align 4"
        mInit.AppendLine "  store i32 0, ptr %inhandler, align 4"
    End If

    mOpen = True
    mBody.AppendLine "body:"
    If c.LockCheck Then
        If c.DoorOf(mIdx, Node, checks) <> "" Then
            mTmp = mTmp + 1
            Emit "%lkf." & mTmp & " = call i32 " & ProcRef(c.NeedRuntime("Runtime", "LockFree")) & "(ptr %tb, i64 " & PtrToInt(StringConst(m.ModuleName & "." & m.Text(Node))) & ")"
        End If
    End If
    If mDbg Then
        RuntimeCallNoCheck "DebugEnter", "i64 " & PtrToInt("%dbg.frame")
        DebugStop m.NodePlace(Node)
    End If
    GenBlock m.B(Node)
    If mDbg Then DebugStop m.Text3(Node)
    EmitBr "exit"

    ' ---- normal exit
    mBody.AppendLine "exit:"
    mOpen = True
    If mHasHandler Then
        ' leaving the procedure from inside a handler clears Err
        Dim ih As String, lc As String, ln As String
        ih = NewTmp(): lc = NewLabel(): ln = NewLabel()
        Emit ih & " = load i32, ptr %inhandler, align 4"
        Emit NewTmp() & " = icmp ne i32 " & ih & ", 0"
        EmitTerm "br i1 %t" & mTmp & ", label %" & lc & ", label %" & ln
        StartBlock lc
        RuntimeCallNoCheck "ErrClear", ""
        StartBlock ln
    End If
    If mIsFunction Then
        If c.IsUdtType(mResultType) Or mResultType = TY_VARIANT Then
            ' moved into the caller's zeroed temporary
            EmitUdtMove "%result", "%""fn.result""", mResultType
        Else
            Dim rv As String
            rv = NewTmp()
            Emit rv & " = load " & IrType(mResultType) & ", ptr %""fn.result"", align 8"
            Emit "store " & IrType(mResultType) & " " & rv & ", ptr %result, align 8"
            If Owns(mResultType) Then Emit "store ptr null, ptr %""fn.result"", align 8"
        End If
    End If
    FreeLocals
    FreeHeap
    If mDbg Then RuntimeCallNoCheck "DebugLeave", "i64 " & PtrToInt("%dbg.frame") & ", i32 0"
    EmitTerm "ret i32 0"

    ' ---- failure: free everything, return the status. End frees nothing: the program stops at once and
    ' no Class_Terminate runs (as VB6).
    mBody.AppendLine "fail:"
    mOpen = True
    Dim st As String, isEnd As String
    st = NewTmp()
    Emit st & " = load i32, ptr %status, align 4"
    isEnd = NewTmp()
    Emit isEnd & " = icmp eq i32 " & st & ", 2"
    EmitTerm "br i1 " & isEnd & ", label %endnow, label %failfree"
    mBody.AppendLine "failfree:"
    mOpen = True
    FreeLocals
    FreeHeap
    If mDbg Then RuntimeCallNoCheck "DebugLeave", "i64 " & PtrToInt("%dbg.frame") & ", i32 1"
    EmitTerm "ret i32 " & st
    mBody.AppendLine "endnow:"
    mOpen = True
    EmitTerm "ret i32 2"

    If mHasHandler Then GenDispatch
    If mGoSubList <> "" Then GenReturnDispatch
    GenResumeLabels
    If mDbg Then DebugBlocks Node, sym

    If mProcFailed Then Exit Sub
    Dim heapText As String, plain As String, bodyText As String, enter As String, at As Long
    If mHasAsm Then at = 1
    ' (every statement leads to the handler, and Resume from there to every statement: LLVM's optimizer takes time that grows with the
    ' square of their number, 50 seconds for 400 of them)
    If mHasHandler And mStmtCount > 200 Then plain = " noinline optnone"
    ' (a large frame does not become part of its caller's)
    If plain = "" And mFrameBytes > 4096 Then plain = " noinline"
    If mDbg Then plain = " noinline optnone"
    ' (room for a jump to a changed version of it, before its first byte and in it: std-lib's DebugTalk.Patched)
    If mDbg And c.Edits Then plain = plain & " ""patchable-function""=""prologue-short-redirect"" ""patchable-function-prefix""=""16"""
    If c.Bare Then
        If IsMain(Node) Then plain = "": If mHasAsm Then at = 2: c.MainHasAsm = True
    End If
    If mHeapCount > 0 Then heapText = HeapStart()     ' before the function's text: it declares what it calls
    bodyText = mBody.ToText()
    enter = "  br label %body"
    If Not m.IsLibrary And Not c.Bare Then
        If LCase$(m.Text(Node)) = "class_terminate" Then enter = StackCheck() Else If CallsOut(bodyText) Then enter = StackCheck()
    End If
    Dim away As String, carrier As String
    If m.IsLibrary Then If c.Carries Then CarryAway Node, sym, s, away, carrier
    mOut.AppendLine "define " & linkage & "i32 " & SymRef(sym) & "(" & s & ") #" & at & plain & " {"
    mOut.AppendLine "entry:"
    mOut.Append mAlloca.ToText()
    mOut.Append away
    mOut.Append heapText
    mOut.Append mInit.ToText()
    mOut.AppendLine enter
    mOut.Append bodyText
    mOut.AppendLine "}"
    mOut.Append carrier
End Sub

' A member of a window's class (Compilation.DoorOf) that is called on another thread than the object's, or while it has none. Away: at its start, the
' arguments are put into a frame and Carry.CarryHome has Carrier called on that thread, which calls the member with them. S: its parameters.
Private Sub CarryAway(ByVal Node As Long, ByVal Sym As String, ByVal S As String, ByRef Away As String, ByRef Carrier As String)
    Dim p() As String, i As Long, n As Long, ty As String, frame As String, args As String, door As String, needs As Boolean
    Dim w As TextBuilder, t As TextBuilder, home As String, shape As String
    door = c.DoorOf(mIdx, Node, needs)
    If door = "" Then Exit Sub
    p = Split(S, ", ")
    n = UBound(p)
    Set w = New TextBuilder
    Set t = New TextBuilder
    t.AppendLine "define internal i32 " & SymRef(Sym & ".carry") & "(i64 %tbi, i64 %fi) #0 {"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    t.AppendLine "  %f = inttoptr i64 %fi to ptr"
    args = "ptr %tb"
    For i = 1 To n
        frame = frame & IIfS(i > 1, ", ", "") & Left$(p(i), InStr(p(i), " ") - 1)
    Next
    frame = "{ " & frame & " }"
    w.AppendLine "  %cq.f = alloca " & frame & ", align 16"
    w.AppendLine "  %cq.r = alloca i32, align 4"
    ' (the number of the object's thread, and of this one)
    w.AppendLine "  %cq.oa = getelementptr inbounds i8, " & p(1) & ", i64 " & c.HomeAt(mIdx)
    w.AppendLine "  %cq.oi = ptrtoint ptr %cq.oa to i64"
    w.AppendLine "  %cq.g = load atomic i64, ptr %cq.oa monotonic, align 8"
    i = c.FindVarQualified(c.FindModule("Carry", -1), "HomeNumber", mIdx)
    w.AppendLine "  %cq.ta = getelementptr inbounds i8, ptr %tb, i64 " & (TB_OWN + c.VarThreadAt(i))
    w.AppendLine "  %cq.t = load i64, ptr %cq.ta, align 8"
    w.AppendLine "  %cq.e = icmp eq i64 %cq.g, %cq.t"
    w.AppendLine "  br i1 %cq.e, label %cq.here, label %cq.away, !prof !{!""branch_weights"", i32 1000, i32 1}"
    w.AppendLine "cq.away:"
    For i = 1 To n
        ty = Left$(p(i), InStr(p(i), " ") - 1)
        w.AppendLine "  %cq.a" & i & " = getelementptr inbounds " & frame & ", ptr %cq.f, i32 0, i32 " & (i - 1)
        w.AppendLine "  store " & p(i) & ", ptr %cq.a" & i
        t.AppendLine "  %a" & i & " = getelementptr inbounds " & frame & ", ptr %f, i32 0, i32 " & (i - 1)
        t.AppendLine "  %v" & i & " = load " & ty & ", ptr %a" & i
        args = args & ", " & ty & " %v" & i
    Next
    shape = "0"
    home = CrossShape(p)
    If home <> "" Then
        shape = "ptrtoint (ptr " & SymRef(Sym & ".shape") & " to i64)"
        mOut.AppendLine SymRef(Sym & ".shape") & " = internal constant " & home
    End If
    home = "0"
    If needs Then home = "ptrtoint (ptr " & ThunkOf(c.NeedRuntime(Split(door, ".")(0), Split(door, ".")(1))) & " to i64)"
    w.AppendLine "  %cq.fi = ptrtoint ptr %cq.f to i64"
    w.AppendLine "  %cq.s = call i32 " & ProcRef(c.NeedRuntime("Carry", "CarryHome")) & "(ptr %tb, i64 ptrtoint (ptr " & SymRef(Sym & ".carry") & " to i64), i64 %cq.fi, i64 " & _
        home & ", i64 " & shape & ", i64 %cq.oi, ptr %cq.r)"
    w.AppendLine "  %cq.v = load i32, ptr %cq.r, align 4"
    w.AppendLine "  %cq.h = icmp eq i32 %cq.v, -1"
    w.AppendLine "  br i1 %cq.h, label %cq.here, label %cq.done"
    w.AppendLine "cq.done:"
    w.AppendLine "  ret i32 %cq.v"
    w.AppendLine "cq.here:"
    t.AppendLine "  %r = call i32 " & SymRef(Sym) & "(" & args & ")"
    t.AppendLine "  ret i32 %r"
    t.AppendLine "}"
    Away = w.ToText(): Carrier = t.ToText()
End Sub

' Argument Number of a member of the library, of type Ty, may be or hold objects of other programs. Way: 0 by value, 2 by reference, 4 the result. The kinds are Carry's CROSS_ constants.
' (Strings and the program's own objects by value too: they are freed when the member cannot be called.)
Private Sub NoteObject(ByVal Number As Long, ByVal Ty As Long, ByVal Way As Long)
    Dim kind As Long, el As Long
    kind = -1
    If Ty = TY_VARIANT Then
        kind = 1
    ElseIf c.IsClassType(Ty) Then
        If Way = 0 Or Travels(Ty) Then kind = 0
    ElseIf Ty = TY_STRING Then
        If Way = 0 Then kind = 32
    ElseIf c.IsArrayType(Ty) Then
        el = c.ElemType(Ty)
        If Travels(el) Then kind = 8
    ElseIf c.IsUdtType(Ty) Then
        If Travels(Ty) Then kind = 16: If Way = 0 Then Way = 2
    End If
    If kind >= 0 Then mObjects = mObjects & Number & ":" & (kind + Way) & ":" & Ty & ";"
End Sub

' A variable of type Ty can be or hold an object of another program.
Private Function Travels(ByVal Ty As Long) As Boolean
    If Ty = TY_VARIANT Or Ty = ObjectType() Then
        Travels = True
    ElseIf c.IsClassType(Ty) Then
        Travels = (c.Module(Ty - TY_CLASS).ComKind = 2 Or c.Module(Ty - TY_CLASS).ComKind = 3)
    ElseIf c.IsUdtType(Ty) Then
        Travels = c.UdtHolds(Ty - TY_UDT, 3)
    End If
End Function

' Which of the parameters P may be objects of other programs or hold them (mObjects), as SysCross.CrossObjects wants it: a constant of LongLongs with their number, then for each
' its place in the frame, its kind and the info of its class (of a type library) or Type. "": none.
Private Function CrossShape(P() As String) As String
    Dim i As Long, at As Long, size As Long, k As Long, n As Long, ty As String, list As String, note() As String, info As String, id As Long, may As Boolean
    If mObjects <> "" And c.ComLevel = 2 And Not c.TargetLinux Then
        For i = 1 To UBound(P)
            ty = Left$(P(i), InStr(P(i), " ") - 1)
            Select Case ty
            Case "i8", "i1": size = 1
            Case "i16": size = 2
            Case "i32", "float": size = 4
            Case "i128": size = 16
            Case Else: size = 8
            End Select
            at = ((at + size - 1) \ size) * size
            k = InStr(";" & mObjects, ";" & i & ":")
            If k > 0 Then
                note = Split(Mid$(mObjects, k, InStr(k, mObjects, ";") - k), ":")
                id = CLng(note(2))
                info = "0"
                If c.IsUdtType(id) Then
                    info = "ptrtoint (ptr " & UdtInfoSym(id - TY_UDT) & " to i64)"
                ElseIf c.IsClassType(id) And id <> ObjectType() Then
                    If Travels(id) Then NeedClassInfo id - TY_CLASS: info = "ptrtoint (ptr " & SymRef(c.Module(id - TY_CLASS).SymbolName & ".$ci") & " to i64)"
                End If
                If id < 0 Then may = True Else If Travels(id) Then may = True
                list = list & ", i64 " & at & ", i64 " & note(1) & ", i64 " & info
                n = n + 1
            End If
            at = at + size
        Next
    End If
    If may Then CrossShape = "[" & 3 * n + 1 & " x i64] [i64 " & n & list & "], align 8"
End Function

' ================================================================ the debugger (compiler/DESIGN.md "The debugger")
' Only in a debug build, and only in the procedures of the program's own modules.

' The next statement is one to stop at, at Line, "line:column" ("": it is none).
Private Sub DebugAt(ByVal Line As String)
    If Not mDbg Or Line = "" Then Exit Sub
    mDbgLine = Val(Line)
    If m.CopyAt > 0 Then mDbgLine = mDbgLine - m.CopyAt + 1
    mDbgCol = Val(Mid$(Line, InStr(Line, ":") + 1))
    mDbgStop = True
End Sub

Private Sub DebugPlace(ByVal Node As Long)
    mDbgLine = m.NodeLine(Node)
    If m.CopyAt > 0 Then mDbgLine = mDbgLine - m.CopyAt + 1
    mDbgCol = m.NodeCol(Node)
End Sub

' A statement that does nothing, to stop at.
Private Sub DebugStop(ByVal Line As String)
    If Line = "" Then Exit Sub
    DebugAt Line
    BeginStatement
    EndStatement
End Sub

' The statements from here on are in a With (Kind 1) or SyncLock (2) block. Gives the block around it.
Private Function DebugInto(ByVal Kind As Long) As Long
    DebugInto = mDbgBlock
    If Not mDbg Then Exit Function
    mDbgBlocks = mDbgBlocks & ", { i32, i32 } { i32 " & mDbgBlock & ", i32 " & Kind & " }"
    mDbgBlock = mDbgBlockCount
    mDbgBlockCount = mDbgBlockCount + 1
End Function

' The block just entered is a With: a hidden variable ".number" for what .Name means in it. Held: Slot holds the address of the Type or Variant,
' else it is a variable with the object.
Private Sub DebugWith(ByVal Slot As String, ByVal Ty As Long, ByVal Held As Boolean)
    Dim n As Long
    If Not mDbg Then Exit Sub
    n = mDbgWithCount
    mDbgWithCount = n + 1
    ReDim Preserve mDbgWithSlot(0 To n): ReDim Preserve mDbgWithEntry(0 To n)
    mDbgWithSlot(n) = Slot
    mDbgWithEntry(n) = DebugEntry("." & mDbgBlock, Ty, m, 0, "null", 0, IIfL(Held, 128, 0))
End Sub

' With -edit: statement Stmt keeps something in Slot that later statements use. A changed version of the procedure goes on with it when its statement
' there keeps the same kinds in the same order (PatchMaker.WriteOver).
Private Sub DebugKeep(ByVal Stmt As Long, ByVal Slot As String, ByVal Kind As String)
    If Not mDbg Or Not c.Edits Or Slot = "" Then Exit Sub
    mDbgKeep.AppendLine Slot & "|" & Stmt & "|" & Kind
End Sub

' The same for all slots in List, "kind:slot|..." (of a For Each) or "slot|vslot|..." (of a With).
Private Sub DebugKeepAll(ByVal Stmt As Long, ByVal List As String, ByVal Kind As String)
    Dim w() As String, k As Long, p As Long
    w = Split(List, "|")
    For k = 0 To UBound(w)
        p = InStr(w(k), "%")
        If p > 0 Then DebugKeep Stmt, Mid$(w(k), p), Kind & "." & IIfS(Val(w(k)) >= SK_UDT, "t", Left$(w(k), p - 1))
    Next
End Sub

' The type Ty for DebugKeep: not its number, which another type can have in the changed program.
Private Function DebugType(ByVal Ty As Long) As String
    If c.IsArrayType(Ty) Then
        DebugType = "()" & DebugType(c.ElemType(Ty))
    ElseIf c.IsUdtType(Ty) Then
        DebugType = c.Module(c.UdtModule(Ty - TY_UDT)).SymbolName & "." & c.UdtName(Ty - TY_UDT)
    ElseIf c.IsClassType(Ty) Then
        DebugType = c.Module(Ty - TY_CLASS).SymbolName
    ElseIf c.IsFixStr(Ty) Then
        DebugType = "*" & c.FixLen(Ty)
    Else
        DebugType = CStr(Ty)
    End If
End Function

' At the start of a statement: its number goes into the frame, and when the map says so DebugStep is asked.
Private Sub DebugLook()
    Dim p As String, w As String, b As String, z As String, ask As String, go As String, first As Boolean, info As Long, col As Long
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr %dbg.frame, i64 16"
    Emit "store i64 " & mStmt & ", ptr " & p & ", align 8"
    If mDbgStop Then
        info = 1
        first = (mDbgLine <> mDbgSeen)
        If first Then info = 3 Else col = mDbgCol
        mDbgSeen = mDbgLine
        p = NewTmp(): Emit p & " = load ptr, ptr @dbg.program, align 8"
        w = NewTmp(): Emit w & " = load i16, ptr " & p & ", align 2"
        If first Then
            z = NewTmp(): Emit z & " = getelementptr inbounds i8, ptr " & p & ", i64 " & (c.DebugAt(mIdx) + mDbgLine) & IIfS(c.Edits, " ;@", "")
            b = NewTmp(): Emit b & " = load i8, ptr " & z & ", align 1"
            z = NewTmp(): Emit z & " = zext i8 " & b & " to i16"
            b = NewTmp(): Emit b & " = or i16 " & w & ", " & z
            w = b
            If mDbgLines Is Nothing Then Set mDbgLines = New TextBuilder
            If mDbgLineCount > 0 Then mDbgLines.Append ", "
            mDbgLines.Append "i32 " & mDbgLine
            mDbgLineCount = mDbgLineCount + 1
        End If
        z = NewTmp(): Emit z & " = icmp eq i16 " & w & ", 0"
        ask = NewLabel(): go = NewLabel()
        EmitTerm "br i1 " & z & ", label %" & go & ", label %" & ask
        StartBlock ask
        RuntimeCallAt "DebugStep", "i64 " & PtrToInt("%dbg.frame") & ", i64 ptrtoint (ptr @dbg.program to i64)", "%dbg.next"
        p = NewTmp(): Emit p & " = load i32, ptr %dbg.next, align 4"
        z = NewTmp(): Emit z & " = icmp eq i32 " & p & ", 0"
        EmitTerm "br i1 " & z & ", label %" & go & ", label %dbg.jump"
        StartBlock go
        mDbgGo.Append " i32 " & mStmt & ", label %s." & mStmt
    End If
    mDbgStop = False
    If mDbgOut <> "" And c.Edits Then
        mDbgList.Append ", { i32, i32, i32 } { i32 " & DebugOwnLine(Val(mDbgOut)) & ", i32 " & (4 + 256 * mDbgBlock) & ", i32 " & DebugOwnLine(Val(Mid$(mDbgOut, InStr(mDbgOut, ":") + 1))) & " }"
        mDbgOut = ""
        Exit Sub
    End If
    mDbgOut = ""
    If mDbgJoin And c.Edits Then info = info Or 8
    mDbgJoin = False
    mDbgList.Append ", { i32, i32, i32 } { i32 " & mDbgLine & ", i32 " & (info + 256 * mDbgBlock) & ", i32 " & col & " }"
End Sub

Private Function DebugOwnLine(ByVal Line As Long) As Long
    DebugOwnLine = Line
    If m.CopyAt > 0 Then DebugOwnLine = Line - m.CopyAt + 1
End Function

Private Sub RuntimeCallAt(ByVal Name As String, ByVal Args As String, ByVal Slot As String)
    Dim s As String
    s = RuntimeCallRaw(Name, Args, Slot)
End Sub

' Stop (Why 0) or a Debug.Assert that is False (1), with a debugger: it breaks, and the program goes on at the label that is given.
' Without one the code goes on here.
Private Function DebugHalt(ByVal Why As Long) As String
    Dim r As String, old As String
    DebugHalt = NewLabel(): old = NewLabel()
    RuntimeCallAt "DebugHalt", "i64 " & PtrToInt("%dbg.frame") & ", i64 ptrtoint (ptr @dbg.program to i64), i32 " & Why, "%dbg.next"
    r = NewTmp(): Emit r & " = load i32, ptr %dbg.next, align 4"
    EmitTerm "switch i32 " & r & ", label %dbg.jump [ i32 0, label %" & old & " i32 -2, label %" & DebugHalt & " ]"
    StartBlock old
End Function

' The end of a procedure: what its error blocks lead to, the jump to another statement, its frame and its tables.
Private Sub DebugBlocks(ByVal Node As Long, ByVal Sym As String)
    Dim r As String, z As String, k As Long, list As String, n As Long, flags As Long, nm As String, at As Long, e As String, info As String, vars As Long, hidden As Long, keep() As String
    If m.IsClass Then flags = 2
    If mIsFunction Then flags = flags Or 4
    nm = LCase$(m.Text(Node))
    at = InStrRev(nm, "_")
    If m.IsClass And at > 1 Then
        ' a procedure of an event: an error does not leave it
        If InStr("|form|mdiform|usercontrol|propertypage|userdocument|", "|" & Left$(nm, at - 1) & "|") > 0 Then flags = flags Or 1
        k = OwnField(Left$(nm, at - 1))
        If k >= 0 Then If (c.Module(mIdx).Flags(c.FieldNode(mIdx, k)) And (DF_WITHEVENTS Or DF_CONTROL)) <> 0 Then flags = flags Or 1
    End If
    StartBlock "dbg.fault"
    RuntimeCallAt "DebugFault", "i64 " & PtrToInt("%dbg.frame") & ", i64 ptrtoint (ptr @dbg.program to i64), i32 " & LoadStatus(), "%dbg.next"
    r = NewTmp(): Emit r & " = load i32, ptr %dbg.next, align 4"
    z = NewTmp(): Emit z & " = icmp eq i32 " & r & ", 0"
    EmitTerm "br i1 " & z & ", label %" & IIfS(mHasHandler, "onerror", "fail") & ", label %dbg.jump"
    StartBlock "dbg.jump"
    r = NewTmp(): Emit r & " = load i32, ptr %dbg.next, align 4"
    Emit "store i32 0, ptr %status, align 4"
    EmitTerm "switch i32 " & r & ", label %dbg.end [" & mDbgGo.ToText() & IIfS(c.Edits, " i32 -3, label %dbg.over", "") & " i32 -4, label %dbg.off ]"
    ' the debugger gives up what it asked for (DebugTalk.GivesUp): as an error that no handler takes. An event's procedure has nobody to give it to.
    StartBlock "dbg.off"
    Emit "store i32 " & IIfL((flags And 1) <> 0 Or nm = "class_terminate", 0, 1) & ", ptr %status, align 4"
    EmitTerm "br label %fail"
    StartBlock "dbg.end"
    Emit "store i32 2, ptr %status, align 4"
    EmitTerm "br label %endnow"
    If c.Edits Then
        ' its code has changed: the new version goes on in this frame (DebugTalk.GoOver), and what it leaves is let go here
        StartBlock "dbg.over"
        z = NewTmp(): Emit z & " = getelementptr inbounds i8, ptr %dbg.frame, i64 64"
        r = NewTmp(): Emit r & " = load ptr, ptr " & z & ", align 8"
        z = NewTmp(): Emit z & " = load ptr, ptr " & r & ", align 8"
        r = NewTmp(): Emit r & " = call i32 " & z & "(ptr %tb, ptr %dbg.frame, ptr " & IIfS(mIsFunction, "%result", "null") & ")"
        Emit "store i32 " & r & ", ptr %status, align 4"
        EmitTerm "br label %fail"
        vars = 72
    Else
        vars = 64
    End If
    If mProcFailed Then Exit Sub
    info = SymRef("dbg.p." & Sym)
    mAlloca.AppendLine "  %dbg.next = alloca i32, align 4"
    For k = 0 To mLCount - 1
        If InStr(mLName(k), ".") = 0 Then
            If mLConst(k) <> 0 Then
                e = DebugConst(mLConst(k))
            Else
                e = DebugEntry(CasedName(k), mLType(k), m, mLDecl(k), "null", 0, IIfL(mLShared(k), 32, 0) Or IIfL(mLNew(k), 16, 0))
                mInit.AppendLine "  %dbg.a" & n & " = getelementptr inbounds i8, ptr %dbg.frame, i64 " & (vars + 8 * n)
                mInit.AppendLine "  store ptr " & mLSlot(k) & ", ptr %dbg.a" & n & ", align 8"
            End If
            If e <> "" Then
                If n > 0 Then list = list & ", "
                list = list & e
                n = n + 1
            End If
        End If
    Next
    For k = 0 To mDbgWithCount - 1
        mInit.AppendLine "  %dbg.a" & n & " = getelementptr inbounds i8, ptr %dbg.frame, i64 " & (vars + 8 * n)
        mInit.AppendLine "  store ptr " & mDbgWithSlot(k) & ", ptr %dbg.a" & n & ", align 8"
        If n > 0 Then list = list & ", "
        list = list & mDbgWithEntry(k)
        n = n + 1
    Next
    hidden = n
    If c.Edits Then
        If mHasHandler Then
            DebugKeep 0, "%errmode", "errmode"
            DebugKeep 0, "%handler", "handler"
            DebugKeep 0, "%inhandler", "inhandler"
            DebugKeep 0, "%errstmt", "errstmt"
        End If
        DebugKeep 0, mGoSubList, "gosub"
        keep = Split(mDbgKeep.ToText(), vbLf)
        For k = 0 To UBound(keep)
            at = InStr(keep(k), "|")
            If at > 0 Then
                ' (PatchMaker reads the remark)
                mInit.AppendLine "  %dbg.a" & hidden & " = getelementptr inbounds i8, ptr %dbg.frame, i64 " & (vars + 8 * hidden)
                mInit.AppendLine "  store ptr " & Left$(keep(k), at - 1) & ", ptr %dbg.a" & hidden & ", align 8"
                mInit.AppendLine "  ;keep " & hidden & "|" & Replace(Mid$(keep(k), at + 1), vbCr, "")
                hidden = hidden + 1
            End If
        Next
        For k = 1 To mHandlerCount
            mInit.AppendLine "  ;handler " & k & "|" & LCase$(mHandlerLabels(k))
        Next
        mInit.Append mDbgNames
        DebugPut 64, "ptr null"
    End If
    mAlloca.AppendLine "  %dbg.frame = alloca [" & (hidden + vars \ 8) & " x i64], align 16"
    mInit.AppendLine "  store i64 0, ptr %dbg.frame, align 16"
    DebugPut 8, "ptr " & info
    DebugPut 16, "i64 0"
    If m.IsClass Then DebugPut 24, "ptr %me" Else DebugPut 24, "ptr null"
    If mHasHandler Then
        DebugPut 32, "ptr %errmode"
        DebugPut 40, "ptr %inhandler"
    Else
        DebugPut 32, "ptr null"
        DebugPut 40, "ptr null"
    End If
    DebugPut 48, "i64 0"
    DebugPut 56, "i64 0"
    mConsts.AppendLine SymRef("dbg.p." & Sym & ".s") & " = internal constant [" & (mStmtCount + 1) & " x { i32, i32, i32 }] [{ i32, i32, i32 } zeroinitializer" & mDbgList.ToText() & "], align 8"
    mConsts.AppendLine SymRef("dbg.p." & Sym & ".b") & " = internal constant [" & mDbgBlockCount & " x { i32, i32 }] [" & mDbgBlocks & "], align 8"
    mConsts.AppendLine SymRef("dbg.p." & Sym & ".l") & " = internal constant [" & n & " x " & DEBUG_ENTRY & "] " & IIfS(n = 0, "zeroinitializer", "[" & list & "]") & ", align 8"
    mConsts.AppendLine info & " = internal constant { ptr, ptr, i64, ptr, i64, ptr, i64, ptr" & IIfS(c.Edits, ", ptr, ptr, ptr", "") & " } { ptr " & StringConst(Unmarked(m.Text(Node))) & ", ptr " & SymRef("dbg.m." & m.SymbolName) & _
        ", i64 " & mStmtCount & ", ptr " & SymRef("dbg.p." & Sym & ".s") & ", i64 " & n & ", ptr " & SymRef("dbg.p." & Sym & ".l") & ", i64 " & flags & ", ptr " & SymRef("dbg.p." & Sym & ".b") & _
        IIfS(c.Edits, ", ptr " & SymRef("dbg.p." & Sym & ".a") & ", ptr null, ptr null", "") & " }, align 8"
    If c.Edits Then
        ' (where its lines are in the map; DebugTalk.Patched gives it a list in place of that when its lines move)
        mConsts.AppendLine SymRef("dbg.p." & Sym & ".a") & " = internal constant i64 " & c.DebugAt(mIdx) & " ;@"
        If mDbgProcCount > 0 Then mDbgProcs = mDbgProcs & ", "
        mDbgProcs = mDbgProcs & "ptr " & info
        mDbgProcCount = mDbgProcCount + 1
    End If
End Sub

Private Function LoadStatus() As String
    LoadStatus = NewTmp()
    Emit LoadStatus & " = load i32, ptr %status, align 4"
End Function

Private Sub DebugPut(ByVal At As Long, ByVal Value As String)
    mInit.AppendLine "  %dbg.f" & At & " = getelementptr inbounds i8, ptr %dbg.frame, i64 " & At
    mInit.AppendLine "  store " & Value & ", ptr %dbg.f" & At & ", align 8"
End Sub

' The name of local K as it was written.
Private Function CasedName(ByVal K As Long) As String
    Dim p As Long
    CasedName = mLName(K)
    If Right$(CasedName, 1) = STD_MARK Then CasedName = Left$(CasedName, Len(CasedName) - 1)
    If LCase$(m.Text(mProc)) = CasedName Then CasedName = m.Text(mProc): Exit Function
    p = m.A(mProc)
    Do While p <> 0
        If LCase$(m.Text(p)) = CasedName Then CasedName = m.Text(p): Exit Function
        p = m.NextNode(p)
    Loop
    p = m.B(mProc)
    CasedName = CasedIn(p, CasedName)
End Function

Private Function CasedIn(ByVal N As Long, ByVal Name As String) As String
    CasedIn = Name
    Do While N <> 0 And CasedIn = Name
        Select Case m.Kind(N)
        Case ND_DIM: If LCase$(m.Text(N)) = Name Then CasedIn = m.Text(N): Exit Function
        Case ND_WITH, ND_SYNCLOCK, ND_WHILE, ND_DO: CasedIn = CasedIn(m.B(N), Name)
        Case ND_FOR, ND_FOREACH: CasedIn = CasedIn(m.E(N), Name)
        Case ND_IF
            CasedIn = CasedIn(m.B(N), Name)
            If CasedIn = Name Then CasedIn = CasedIn(m.C(N), Name)
        Case ND_SELECT: CasedIn = CasedIn(m.B(N), Name)
        Case ND_CASE: CasedIn = CasedIn(m.B(N), Name)
        End Select
        N = m.NextNode(N)
    Loop
End Function

' A name as it is written: without the mark of what only the project's copies have (SourceModule.MarkCopyNames).
Private Function Unmarked(ByVal Name As String) As String
    Unmarked = Replace(Name, STD_MARK, "")
End Function

' The record of a variable (DEBUG_ENTRY) of type Ty, declared by node Decl of module Cm (0: without bounds of its own); it is at Place + At.
' Flags: 1 At is in the thread's block, 2 a constant, 4 Private, 8 an array whose elements are there themselves, 16 As New (then what makes the object
' stands where else n of a String * n does), 32 Static, 64 a control, 128 the address is not here but there, 256 a variable that a patch brought to a class:
' At is where the object has those, and Place says which (std-lib's DebugTalk.DebugPart).
Private Function DebugEntry(ByVal Name As String, ByVal Ty As Long, ByVal Cm As SourceModule, ByVal Decl As Long, ByVal Place As String, ByVal At As Long, ByVal Flags As Long) As String
    Dim ety As Long, dims As Long, bounds As String, info As String, fixed As Long, maker As String, word As Long, lo() As String, cn() As String, k As Long, t As String, kind As String
    kind = TypeName2(Ty)
    If Left$(kind, 1) = "^" Then kind = Mid$(kind, InStrRev(kind, "^") + 1)      ' (a class of a component)
    ety = Ty: bounds = "null": info = "null"
    If c.IsArrayType(Ty) Then
        ety = c.ElemType(Ty)
        dims = -1
        If Decl <> 0 Then
            If Cm.Kind(Decl) = ND_DIM And Cm.B(Decl) <> 0 Then
                dims = FixedDims(Cm, Decl, lo, cn)
                For k = 0 To dims - 1
                    If k > 0 Then t = t & ", "
                    t = t & "i64 " & lo(k) & ", i64 " & AddSigned(AddSigned(lo(k), cn(k)), "-1")
                Next
                mStrCount = mStrCount + 1
                bounds = "@dbg.bounds." & mStrCount
                mConsts.AppendLine bounds & " = private constant [" & (2 * dims) & " x i64] [" & t & "], align 8"
            End If
        End If
    End If
    If c.IsUdtType(ety) Then
        info = UdtInfoSym(ety - TY_UDT)
    ElseIf c.IsClassType(ety) Then
        NeedClassInfo ety - TY_CLASS
        info = SymRef(c.Module(ety - TY_CLASS).SymbolName & ".$ci")
    ElseIf c.IsFixStr(ety) Then
        fixed = c.FixLen(ety)
    End If
    If fixed > 0 Then
        word = 8
    ElseIf ety = TY_VARIANT Then
        word = 12
    Else
        word = c.VariantWord(ety)
        If word < 0 Then word = 0
    End If
    maker = CStr(fixed)
    If (Flags And 16) <> 0 And c.IsClassType(ety) Then maker = PtrToConst(NewSymbol(ety - TY_CLASS))
    DebugEntry = DEBUG_ENTRY & " { ptr " & StringConst(Unmarked(Name)) & ", ptr " & StringConst(Unmarked(kind)) & ", i64 " & word & ", i64 " & dims & ", ptr " & info & _
        ", i64 " & maker & ", i64 " & c.StoreSize(ety) & ", ptr " & bounds & ", ptr " & Place & ", i64 " & At & ", i64 " & Flags & ", i64 " & ElemKind(ety) & " }"
End Function

Private Function PtrToConst(ByVal Sym As String) As String
    PtrToConst = "ptrtoint (ptr " & Sym & " to i64)"
End Function

' The same for a constant, the ND_DIM Node of the module; "" when it has no value.
Private Function DebugConst(ByVal Node As Long) As String
    Dim value As String, ty As Long, sym As String, word As Long, t As String
    If Not ConstValue(m, Node, value, ty, 0) Then Exit Function
    word = c.VariantWord(ty)
    If word < 0 Or ty = TY_DECIMAL Or ty = TY_LONG128 Then Exit Function
    mStrCount = mStrCount + 1
    sym = "@dbg.c." & mStrCount
    If ty = TY_STRING Then
        t = "ptr " & StringConst(value)
    ElseIf IrType(ty) = "float" Then
        t = "<{ float, i32 }> <{ float " & NumOperand(value, ty) & ", i32 0 }>"
    ElseIf IsFloat(ty) Then
        t = IrType(ty) & " " & NumOperand(value, ty)
    Else
        t = "i64 " & NumOperand(value, ty)
    End If
    mConsts.AppendLine sym & " = internal constant { i64, " & IIfS(Left$(t, 2) = "<{", "<{ float, i32 }>", Left$(t, InStr(t, " ") - 1)) & ", i64 } { i64 " & word & ", " & t & ", i64 0 }, align 8"
    DebugConst = DEBUG_ENTRY & " { ptr " & StringConst(m.Text(Node)) & ", ptr " & StringConst(TypeName2(ty)) & ", i64 " & word & ", i64 0, ptr null, i64 0, i64 8, ptr null, ptr " & _
        sym & ", i64 0, i64 " & (2 + IIfL((m.Flags(Node) And DF_PUBLIC) = 0, 4, 0)) & ", i64 0 }"
End Function

Private Sub AddEntry(ByRef List As String, ByRef Count As Long, ByVal Entry As String)
    If Entry = "" Then Exit Sub
    If Count > 0 Then List = List & ", "
    List = List & Entry
    Count = Count + 1
End Sub

' A table of N records as a constant of its own: its name.
Private Function DebugTable(ByVal Name As String, ByVal N As Long, ByVal Record As String, ByVal List As String) As String
    DebugTable = SymRef(Name)
    mConsts.AppendLine DebugTable & " = internal constant [" & N & " x " & Record & "] " & IIfS(N = 0, "zeroinitializer", "[" & List & "]") & ", align 8"
End Function

' What the debugger knows of the module: its variables, constants, procedures, and the fields of its Types and of the class.
Private Sub WriteDebugModule()
    Dim i As Long, n As Long, k As Long, vars As String, nv As Long, procs As String, np As Long, types As String, nt As Long, list As String, f As Long
    Dim sym As String, flags As Long, use As String, place As String, slot As Long, ci As String, own As String, maker As String, nm As String, ns As Long, statics As String
    sym = "dbg.m." & m.SymbolName
    ci = "null": own = "null": maker = "null"
    If m.IsClass Then
        flags = 1
        If m.FormKind <> "" Then flags = 3
        NeedClassInfo mIdx
        ci = SymRef(m.SymbolName & ".$ci")
        If Not c.IsControlClass(mIdx) And Not c.IsPageClass(mIdx) And Not c.IsDocClass(mIdx) Then maker = NewSymbol(mIdx)
        For k = 0 To c.ClassFieldCount(mIdx) - 1
            n = c.FieldNode(mIdx, k)
            If (m.Flags(n) And DF_STATIC) = 0 Then
                f = IIfL((m.Flags(n) And DF_PUBLIC) = 0, 4, 0) Or IIfL((m.Flags(n) And DF_NEW) <> 0, 16, 0) Or IIfL((m.Flags(n) And DF_CONTROL) <> 0, 64, 0)
                If c.PartSymbol(mIdx, k) <> "" Then
                    AddEntry vars, nv, DebugEntry(m.Text(n), m.TypeId(n), m, n, SymRef(c.PartSymbol(mIdx, k)), c.MoreAt(mIdx), f Or 256)
                Else
                    AddEntry vars, nv, DebugEntry(m.Text(n), m.TypeId(n), m, n, "null", c.FieldOffset(mIdx, k), f)
                End If
            ElseIf c.Edits Then
                AddEntry statics, ns, DebugEntry(c.FieldKey(mIdx, k, True), m.TypeId(n), m, n, "null", c.FieldOffset(mIdx, k), 32 + IIfL((m.Flags(n) And DF_NEW) <> 0, 16, 0))
            End If
        Next
        ' (nothing uses it: PatchMaker sees in it whether a Static local is another now)
        If c.Edits Then use = DebugTable(sym & ".w", ns, DEBUG_ENTRY, statics)
    End If
    For i = 0 To c.VarCount - 1
        If c.VarModule(i) = mIdx Then
            n = c.VarNode(i)
            If c.VarIsSelf(i) Then
                If (m.Flags(n) And DF_PERTHREAD) = 0 Then own = SymRef(c.VarSymbol(i))
            ElseIf Not c.VarIsStatic(i) Then
                If c.VarIsConst(i) Then
                    AddEntry vars, nv, DebugConst(n)
                ElseIf Not m.IsClass Then
                    f = IIfL((m.Flags(n) And DF_PUBLIC) = 0, 4, 0) Or IIfL((m.Flags(n) And DF_NEW) <> 0, 16, 0)
                    If (m.Flags(n) And DF_PERTHREAD) <> 0 Then
                        AddEntry vars, nv, DebugEntry(m.Text(n), m.TypeId(n), m, n, "null", TB_OWN + c.VarThreadAt(i), f Or 1)
                    Else
                        AddEntry vars, nv, DebugEntry(m.Text(n), m.TypeId(n), m, n, SymRef(c.VarSymbol(i)), 0, f)
                    End If
                End If
            End If
        End If
    Next
    For i = 0 To c.ProcCount - 1
        If c.ProcModule(i) = mIdx And Not c.ProcIsDeclare(i) Then
            nm = m.Text(c.ProcNode(i))
            If Left$(nm, 9) = "$declare." Then nm = Mid$(nm, 10): flags = flags Or 4
            If m.IsLibrary Then If Not m.IsCopied(c.ProcNode(i)) Or c.IsVersion(i) Then nm = "$" Else nm = Unmarked(nm)
            If (m.FirstMade = 0 Or c.ProcNode(i) < m.FirstMade Or (flags And 4) <> 0) And Left$(nm, 1) <> "$" Then
                use = LateUse(-1, i)
                If mProcFailed Then Exit Sub
                k = ProcKindOfNode(c.ProcNode(i))
                place = ""
                For slot = PK_PLAIN To PK_SET
                    place = place & ", ptr " & IIfS(slot = k, use, "null")
                Next
                mStrCount = mStrCount + 1
                list = "@dbg.u." & mStrCount
                mConsts.AppendLine list & " = internal constant { ptr, ptr, i64, ptr, ptr, ptr, ptr } { ptr null, ptr null, i64 0" & place & " }, align 8"
                AddEntry procs, np, "{ ptr, i64, i64, ptr } { ptr " & StringConst(nm) & ", i64 " & k & ", i64 " & _
                    IIfL((m.Flags(c.ProcNode(i)) And PF_PUBLIC) = 0, 1, 0) & ", ptr " & list & " }"
            End If
            flags = flags And 3
        End If
    Next
    For i = 0 To c.UdtCount - 1
        If c.UdtModule(i) = mIdx Then
            list = "": f = 0
            For k = 0 To c.UdtMemberCount(i) - 1
                n = c.UdtMemberNode(i, k)
                slot = 0
                If c.IsArrayType(m.TypeId(n)) And m.B(n) <> 0 Then slot = 8
                AddEntry list, f, DebugEntry(m.Text(n), m.TypeId(n), m, n, "null", c.UdtMemberOffset(i, k), slot)
            Next
            AddEntry types, nt, "{ ptr, ptr, i64, ptr } { ptr " & UdtInfoSym(i) & ", ptr " & StringConst(Unmarked(c.UdtName(i))) & ", i64 " & f & ", ptr " & _
                DebugTable(sym & ".f" & i, f, DEBUG_ENTRY, list) & " }"
        End If
    Next
    mConsts.AppendLine SymRef(sym) & " = constant { ptr, ptr, i64, i64, i64, i64, ptr, i64, ptr, i64, ptr, ptr, ptr, ptr, ptr" & IIfS(c.Edits, ", ptr", "") & " } { ptr " & StringConst(m.ModuleName) & ", ptr " & _
        StringConst(IIfS(m.CopyAt > 0, m.CopyFile, m.FileName)) & ", i64 " & c.DebugAt(mIdx) & ", i64 0, i64 " & flags & ", i64 " & nv & ", ptr " & DebugTable(sym & ".v", nv, DEBUG_ENTRY, vars) & ", i64 " & np & _
        ", ptr " & DebugTable(sym & ".p", np, "{ ptr, i64, i64, ptr }", procs) & ", i64 " & nt & ", ptr " & DebugTable(sym & ".t", nt, "{ ptr, ptr, i64, ptr }", types) & _
        ", ptr " & ci & ", ptr " & SymRef(sym & ".n") & ", ptr " & own & ", ptr " & maker & IIfS(c.Edits, ", ptr " & SymRef(sym & ".q"), "") & " }, align 8"
End Sub

' The lines of the module that one can stop at: how many, then they.
Private Sub WriteDebugLines()
    Dim t As String
    If mDbgLineCount > 0 Then t = "[" & mDbgLines.ToText() & "]" Else t = "zeroinitializer"
    mConsts.AppendLine SymRef("dbg.m." & m.SymbolName & ".n") & " = internal constant { i64, [" & mDbgLineCount & " x i32] } { i64 " & mDbgLineCount & _
        ", [" & mDbgLineCount & " x i32] " & t & " }, align 8"
    If c.Edits Then mConsts.AppendLine SymRef("dbg.m." & m.SymbolName & ".q") & " = internal constant { i64, [" & mDbgProcCount & " x ptr] } { i64 " & mDbgProcCount & _
        ", [" & mDbgProcCount & " x ptr] " & IIfS(mDbgProcCount = 0, "zeroinitializer", "[" & mDbgProcs & "]") & " }, align 8"
    mOut.AppendLine "@dbg.program = external global ptr, align 8"
End Sub

' In the file of late binding: what the Immediate window can use of std-lib besides DebugEval's own functions. For each its name, 1 a procedure (its
' record for Late), 2 an object of its own (where it is, what makes it), 3 a class for New (what makes it).
Private Sub WriteDebugGlobals()
    Dim names() As String, w() As String, k As Long, i As Long, n As Long, list As String, mm As Long, pi As Long, use As String, sym As String, slot As Long, place As String
    names = Split(IIfS(c.ConsoleProgram, DEBUG_CONSOLE, DEBUG_CONSOLE & " " & DEBUG_FORMS), " ")
    For k = 0 To UBound(names)
        w = Split(names(k), ".")
        mm = c.FindModule(w(0), -1)
        If mm >= 0 Then
            Set m = c.Module(mm)
            If UBound(w) = 1 Then
                pi = -1
                For slot = PK_PLAIN To PK_GET
                    If pi < 0 Then pi = c.FindProcKind(w(1), mm, slot)
                Next
                If pi >= 0 Then
                    use = LateUse(-1, pi)
                    If mProcFailed Then Exit Sub
                    place = ""
                    For slot = PK_PLAIN To PK_SET
                        place = place & ", ptr " & IIfS(slot = ProcKindOfNode(c.ProcNode(pi)), use, "null")
                    Next
                    mStrCount = mStrCount + 1
                    sym = "@dbg.g." & mStrCount
                    mConsts.AppendLine sym & " = internal constant { ptr, ptr, i64, ptr, ptr, ptr, ptr } { ptr null, ptr null, i64 0" & place & " }, align 8"
                    AddEntry list, n, "{ ptr, i64, ptr, ptr } { ptr " & StringConst(LCase$(w(1))) & ", i64 1, ptr " & sym & ", ptr null }"
                End If
            ElseIf m.IsClass Then
                sym = "null"
                For i = 0 To c.VarCount - 1
                    If c.VarModule(i) = mm Then If c.VarIsSelf(i) Then sym = ModuleVarRef(i): Exit For
                Next
                AddEntry list, n, "{ ptr, i64, ptr, ptr } { ptr " & StringConst(LCase$(w(0))) & ", i64 " & IIfL(sym = "null", 3, 2) & ", ptr " & sym & ", ptr " & NewSymbol(mm) & " }"
            End If
        End If
    Next
    mConsts.AppendLine "@dbg.globals = constant { i64, [" & n & " x { ptr, i64, ptr, ptr }] } { i64 " & n & ", [" & n & " x { ptr, i64, ptr, ptr }] " & IIfS(n = 0, "zeroinitializer", "[" & list & "]") & " }, align 8"
End Sub

' In the entry file: the program's map as it is before a debugger comes, and its modules.
Private Sub WriteDebugProgram()
    Dim i As Long, n As Long, list As String
    For i = 0 To c.ModuleCount - 1
        If c.Debugged(i) And c.ModuleWanted(i) Then
            If n > 0 Then list = list & ", "
            list = list & "ptr " & SymRef("dbg.m." & c.Module(i).SymbolName)
            mOut.AppendLine SymRef("dbg.m." & c.Module(i).SymbolName) & " = external constant i8"
            n = n + 1
        End If
    Next
    mOut.AppendLine "@dbg.first = internal global <{ i8, [" & (c.DebugBytes - 1) & " x i8] }> <{ i8 1, [" & (c.DebugBytes - 1) & " x i8] zeroinitializer }>, align 8"
    mOut.AppendLine "@dbg.modules = internal constant [" & n & " x ptr] " & IIfS(n = 0, "zeroinitializer", "[" & list & "]") & ", align 8"
    Set mConsts = New TextBuilder
    mOut.AppendLine "@dbg.globals = external constant i8"
    mOut.AppendLine "@dbg.program = global { ptr, i64, i64, ptr, ptr, ptr } { ptr @dbg.first, i64 " & (c.DebugBytes + IIfL(c.Edits, EDIT_ROOM, 0)) & ", i64 " & n & ", ptr @dbg.modules, ptr " & StringConst(c.LibraryConstants) & ", ptr @dbg.globals }, align 8"
    mOut.Append mConsts.ToText()
End Sub

' ================================================================ late binding (compiler/DESIGN.md "Late binding")

' The hash of a name in lower case (std-lib's Late.HashOf is the same).
Private Function LateHash(ByVal Name As String) As Long
    Dim h As Long, k As Long
    For k = 1 To Len(Name)
        h = ((h And &HFFFFFF) * 33 + (AscW(Mid$(Name, k, 1)) And &HFFFF&)) And &HFFFFFFF
    Next
    LateHash = h
End Function

' The module calls members named Name (or one of the marks of mLate) at run time.
Private Sub NoteLate(ByVal Name As String)
    If m.IsLibrary Then If Not FromProgram() Then Exit Sub
    If InStr("|" & mLate, "|" & Name & "|") = 0 Then mLate = mLate & Name & "|"
End Sub

' The arguments Args of a call by name: the address of a list with the address of a Variant for each (null: left out), and
' room for one more at its end. A variable is a reference to it, everything else a temporary. The named ones come last;
' Names is the address of the list of their names in lower case, and then as they are written (an i64 operand).
Private Function LateArgs(ByVal Args As Long, ByRef Count As Long, ByRef Names As String, ByRef NameCount As Long) As String
    Dim a As Long, x As Long, k As Long, kind As Long, v As String, vty As Long, ts As String, r As String, p As String, list As String
    Dim written As String
    Count = ChainCount(m, Args)
    NameCount = 0
    Names = "0"
    mTmp = mTmp + 1
    LateArgs = "%late." & mTmp
    mAlloca.AppendLine "  " & LateArgs & " = alloca [" & (Count + 1) & " x ptr], align 8"
    a = Args
    Do While a <> 0
        x = m.A(a)
        If m.Kind(x) = ND_NAMEDARG Then
            If list <> "" Then list = list & ", "
            list = list & "ptr " & StringConst(LCase$(m.Text(x)))
            written = written & ", ptr " & StringConst(m.Text(x))
            NameCount = NameCount + 1
            x = m.A(x)
        ElseIf NameCount > 0 Then
            Err1 x, "an argument without a name cannot follow a named one (as VB6)": Exit Function
        End If
        x = Whole(x)
        If m.Kind(x) = ND_MISSING Then
            r = "null"
        Else
            r = RefArg(x, kind)
            If mProcFailed Then Exit Function
            If kind = 0 Then
                v = Eval(x, vty, ts)
                If mProcFailed Then Exit Function
                r = HoldVariant(v, vty, ts, x)
                If mProcFailed Then Exit Function
            ElseIf kind = 2 Then
                r = RefTo(12, r, "0")
            ElseIf kind = 3 Then
                v = r
                mTmp = mTmp + 1
                r = "%ref." & mTmp
                mAlloca.AppendLine "  " & r & " = alloca [3 x i64], align 16"
                CheckStatus RuntimeCallRaw("VarRefOf", "i64 " & PtrToInt(r) & ", i64 " & PtrToInt(v), "")
            End If
        End If
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & LateArgs & ", i64 " & (8 * k)
        Emit "store ptr " & r & ", ptr " & p & ", align 8"
        k = k + 1
        a = m.NextNode(a)
    Loop
    If NameCount > 0 Then
        mStrCount = mStrCount + 1
        mConsts.AppendLine "@late.names." & mStrCount & " = private unnamed_addr constant [" & (2 * NameCount) & " x ptr] [" & list & written & "], align 8"
        Names = PtrToInt("@late.names." & mStrCount)
    End If
End Function

' Obj.Name(Args) where Obj is an object whose class is known only when the program runs (not Nothing, held). Kind: 1 a
' statement, 3 a value, 4 Let and 8 Set with the value ValueNode. Name "" is the default member. InVariant: Obj is the address of
' a Variant with an object or a Type.
Private Function GenLate(ByVal Obj As String, ByVal Name As String, ByVal Args As Long, ByVal ValueNode As Long, ByVal Kind As Long, _
    ByRef ResTy As Long, ByRef ResTemp As String, Optional ByVal InVariant As Boolean) As String
    Dim list As String, n As Long, names As String, nn As Long, v As String, vty As Long, ts As String, p As String, site As String
    Dim fixSaved As String, written As String, mark As String, lockMark As Long
    lockMark = mTempCount
    fixSaved = mFixBack: mFixBack = ""
    written = Name
    Name = LCase$(Name)
    NoteLate IIfS(Name = "", ".", Name)
    If Name = "add" And Args <> 0 Then If m.NextNode(Args) <> 0 Then NoteProgID m.A(Args)
    ' (the name with the mark finds the project's copy where the class has one, else the same member: WriteLateTable)
    If c.HasCopies Then If c.CopiedName(Name) Then If FromProgram() Then mark = STD_MARK: NoteLate Name & mark
    list = LateArgs(Args, n, names, nn)
    If mProcFailed Then Exit Function
    If ValueNode <> 0 Then
        v = Eval(ValueNode, vty, ts)
        If mProcFailed Then Exit Function
        ' (Late reads an object's value for a Let, unless the property wants the object)
        If Name <> "" Or (Kind And 8) <> 0 Then v = HoldVariant(v, vty, ts, ValueNode) Else v = LetVariant(v, vty, ts, ValueNode)
        If mProcFailed Then Exit Function
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & list & ", i64 " & (8 * n)
        Emit "store ptr " & v & ", ptr " & p & ", align 8"
    End If
    site = LateSite(written, mark)
    ResTemp = NewTempSlot(SK_VARIANT)
    ResTy = TY_VARIANT
    GenLate = ResTemp
    CheckStatus RuntimeCallRaw(IIfS(InVariant, "LateVar", "LateCall"), "i64 " & PtrToInt(Obj) & ", i64 " & PtrToInt(site) & ", i32 " & Kind & ", i64 " & PtrToInt(list) & _
        ", i32 " & n & ", i64 " & names & ", i32 " & nn & ", i64 " & PtrToInt(ResTemp), "")
    FixBack
    ReleaseLocks lockMark
    mFixBack = fixSaved
End Function

' Controls.Add gets the ProgID Node: when it is not known here, any ActiveX control may come and call what it likes by name (Driver.HostNames).
' (Of a constant one the Driver looks whether its file tells what it asks: ComTypes.HostAsks.)
Private Sub NoteProgID(ByVal Node As Long)
    Dim v As String, ty As Long, k As Long
    If Node = 0 Then Exit Sub
    If Not ConstValue(m, Whole(Node), v, ty, 0) Then v = ""
    v = LCase$(v)
    If Left$(v, 3) = "vb." Then Exit Sub
    If v <> "" Then
        k = c.FindClass(Mid$(v, InStr(v, ".") + 1), mIdx)
        If k >= 0 Then If c.IsControlClass(k) Or c.InnerOf(k) >= 0 Then Exit Sub          ' the program's own
    End If
    NoteLate ANY_CONTROL & v
End Sub

' The program calls CallByName: with a text as the name only that member can be meant.
Private Sub NoteByName(ByVal Node As Long)
    Node = Whole(Node)
    If m.Kind(Node) = ND_STR Then NoteLate IIfS(m.Text(Node) = "", ".", LCase$(m.Text(Node))) Else NoteLate "*"
    If m.Kind(Node) = ND_STR Then If LCase$(m.Text(Node)) = "add" Then NoteLate ANY_CONTROL
    If c.HasCopies Then
        If m.Kind(Node) <> ND_STR Then
            NoteLate STD_MARK & "*"
        ElseIf c.CopiedName(LCase$(m.Text(Node))) Then
            NoteLate LCase$(m.Text(Node)) & STD_MARK
        End If
    End If
End Sub

' The tables of Late.bas for every class, with an adapter for each member the program calls by name: Names is "|name|name|"
' (see mLate) of all modules. A class that is not in the program takes its table with it when the linker drops it.
' Part: 0 all of them; with -edit 1 those of the project, 2 those of std-lib: a patch seldom needs the second (Compilation.LateIsHad).
Public Function GenerateLate(ByVal Comp As Compilation, ByVal Names As String, ByVal Diag As Diagnostics, ByVal Part As Long) As String
    Dim i As Long
    Set c = Comp
    Set d = Diag
    Set mOut = New TextBuilder
    Set mFuncs = New TextBuilder
    Set mConsts = New TextBuilder
    mDeclared = "|"
    mCallbacks = "|"
    If c.TargetLinux Then
        mOut.AppendLine "target triple = ""x86_64-pc-linux-gnu"""
    Else
        mOut.AppendLine "target triple = ""x86_64-pc-windows-msvc"""
    End If
    mOut.AppendLine FunctionAttributes()
    mIdx = -1                    ' no module's own: every procedure and class info is declared
    ReDim mLateUse(0 To c.ProcCount)
    mRefusals = "|"
    mFieldTables = True
    StartSeen
    For i = 0 To c.ModuleCount - 1
        If c.ClassWanted(i) And Not c.IsOutside(i) Then
            Set m = c.Module(i)
            If Part = 0 Or m.IsLibrary = (Part = 2) Then WriteLateTable i, Names
        End If
    Next
    If Part < 2 Then
        WriteFieldTables Names
        If c.DebugBuild Then WriteDebugGlobals
    End If
    mOut.Append mFuncs.ToText()
    mOut.Append mConsts.ToText()
    If mNeedObjHelpers Then mOut.Append ObjHelpers()
    GenerateLate = mOut.ToText()
End Function

Private Sub WriteLateTable(ByVal K As Long, ByVal Names As String)
    Dim j As Long, n As Long, i As Long, nm() As String, sym() As String, hash() As Long, uses() As String, dflt As String, itemsOf As String
    Dim w As String, t As String, h As Long, list As String, slot As Long, all As Boolean, others As Boolean, want As Boolean
    ReDim nm(0 To 3 * c.ClassSlotCount(K)): ReDim hash(0 To 3 * c.ClassSlotCount(K))
    ReDim uses(0 To 12 * c.ClassSlotCount(K) + 3)
    dflt = LCase$(c.ClassDefault(K))
    itemsOf = LCase$(c.ClassEnum(K))
    If c.InnerOf(K) >= 0 Then
        ' (the calls that come through to the inner object: Late.Through)
        dflt = "": itemsOf = ""
    End If
    all = InStr(Names, "|*|") > 0
    ' "@": code outside the program may call its objects, and Collections
    others = InStr(Names, "|@|") > 0
    For j = 0 To c.ClassSlotCount(K) - 1
        w = LCase$(c.SlotName(K, j))
        want = (w = dflt Or w = itemsOf Or all Or InStr(Names, "|" & w & "|") > 0)
        If others Then If Not c.SlotOfLibrary(K, j) Or m.ModuleName = "Collection" Then want = True
        If c.SlotFriend(K, j) Then want = False
        If Not c.SlotSeen(K, j, -1) Or c.SlotGone(K, j) <> "" Then want = False
        ' (the controls on a component's document are its own, as its type library says)
        If c.IsComponent And c.IsDocClass(K) And c.SlotField(K, j) >= 0 Then If (m.Flags(c.FieldNode(K, c.SlotField(K, j))) And DF_CONTROL) <> 0 Then want = False
        If want Then
            t = LateUseOnce(K, j)
            PutLate nm, hash, uses, n, w, c.SlotKind(K, j), t
            If mProcFailed Then Exit Sub
            If c.HasCopies Then
                ' the same names with the mark, for the project's calls: the copy, or the member itself where it has none
                t = CopyUse(K, j, t)
                If InStr(Names, "|" & w & STD_MARK & "|") > 0 Or (c.CopiedName(w) And InStr(Names, "|" & STD_MARK & "*|") > 0) Then PutLate nm, hash, uses, n, w & STD_MARK, c.SlotKind(K, j), t
                If w = dflt And (InStr(Names, "|" & STD_MARK & "|") > 0 Or (c.CopiedName("") And InStr(Names, "|" & STD_MARK & "*|") > 0)) Then PutLate nm, hash, uses, n, STD_MARK, c.SlotKind(K, j), t
                If mProcFailed Then Exit Sub
            End If
        End If
    Next
    AddRefusals K, Names, all, nm, hash, uses, n
    ReDim sym(0 To 2)
    sym(0) = "null": sym(1) = "null"
    NeedClassInfo K
    For i = 0 To n - 1
        mStrCount = mStrCount + 1
        t = "@late.m." & mStrCount
        mConsts.AppendLine t & " = internal constant { ptr, ptr, i64, ptr, ptr, ptr, ptr } { ptr " & SymRef(m.SymbolName & ".$ci") & ", ptr " & _
            StringConst(nm(i)) & ", i64 " & hash(i) & LateUseRef(uses(4 * i + PK_PLAIN)) & LateUseRef(uses(4 * i + PK_GET)) & _
            LateUseRef(uses(4 * i + PK_LET)) & LateUseRef(uses(4 * i + PK_SET)) & " }, align 8"
        If list <> "" Then list = list & ", "
        list = list & "ptr " & t
        If nm(i) = dflt Then sym(0) = t
        If nm(i) = itemsOf Then sym(1) = t
    Next
    If n = 0 Then list = "zeroinitializer" Else list = "[" & list & "]"
    mConsts.AppendLine SymRef(m.SymbolName & ".$late") & " = constant { i64, ptr, ptr, [" & n & " x ptr] } { i64 " & n & ", ptr " & sym(0) & _
        ", ptr " & sym(1) & ", [" & n & " x ptr] " & list & " }, align 8"
End Sub

' The properties of the library's class K that have no Let: those of VB6's own objects answer 382 or 383 (one that gives an object passes a Let on to
' that), and those that only the design knows 393 or 394 when they are read; other classes' answer 438.
Private Sub AddRefusals(ByVal K As Long, ByVal Names As String, ByVal All As Boolean, nm() As String, hash() As Long, uses() As String, ByRef n As Long)
    Dim i As Long, w As String, j As Long, r As Long, p() As String, k2 As Long, ty As Long, check As Long, marks As Long, own As Boolean, said As String
    Dim x As Long, pn As Long
    For i = 0 To n - 1
        If uses(4 * i + PK_GET) <> "" And uses(4 * i + PK_LET) = "" And uses(4 * i + PK_SET) = "" And uses(4 * i + PK_PLAIN) = "" Then
            w = Replace(nm(i), STD_MARK, "")
            If w = "" Then w = LCase$(c.ClassDefault(K))
            j = c.FindSlot(K, w, PK_GET)
            If j >= 0 Then
                If c.SlotOfLibrary(K, j) And c.SlotProc(K, j) >= 0 Then
                    r = c.Refuses(K, w)
                    own = (r >= 0)
                    r = IIfL(own, IIfL(r = 2, 382, 383), 438)
                    pn = c.ProcNode(c.SlotProc(K, j))
                    x = TooMany(c.ProcModule(c.SlotProc(K, j)), pn, PK_GET)
                    ty = c.Module(c.ProcModule(c.SlotProc(K, j))).TypeId(pn)
                    check = 0
                    said = IIfS(own, c.SlotName(K, j), "")
                    k2 = Val(c.Module(c.ProcModule(c.SlotProc(K, j))).NoteOf(c.Module(c.ProcModule(c.SlotProc(K, j))).Text(pn), "let"))
                    If k2 <> 0 Then
                        ' (the error of a Let that VB6 has for just this one)
                        r = k2
                        x = IIfL(r = 450, 451, 0)
                        uses(4 * i + PK_SET) = Refusal(r, 0, "", 0)
                    ElseIf c.Module(c.ProcModule(c.SlotProc(K, j))).A(pn) <> 0 Then
                        check = IIfL(own, 2, -1)
                        x = 450
                    ElseIf c.IsClassType(ty) And Not own Then
                        check = -1
                    ElseIf c.IsClassType(ty) Then
                        uses(4 * i + PK_SET) = Refusal(r, 0, said, 385)
                        ' (a picture is a value here)
                        If c.Module(ty - TY_CLASS).ModuleName = "StdPicture" Then check = 3 Else check = -1
                    ElseIf ty = TY_VARIANT And Not own Then
                        check = -1
                    ElseIf ty <> TY_STRING And ty <> TY_VARIANT And own Then
                        check = 1
                    End If
                    If check >= 0 Then uses(4 * i + PK_LET) = Refusal(r, check, said, x)
                End If
            End If
        End If
    Next
    ' (from outside nobody sees what a UserControl of the program inherits)
    If c.IsControlClass(K) Then Exit Sub
    p = Split(c.RefusedNames(K), " ")
    For i = 0 To UBound(p)
        If p(i) = "" Or p(i) = "-" Then r = 0 Else r = c.Refuses(K, LCase$(p(i)))
        If r >= 2 Then
            For marks = 0 To IIfL(c.HasCopies, 1, 0)
                w = LCase$(p(i)) & IIfS(marks = 1, STD_MARK, "")
                If All Or InStr(Names, "|" & w & "|") > 0 Then
                    For k2 = 0 To n - 1
                        If nm(k2) = w Then Exit For
                    Next
                    If k2 = n Then
                        If n >= UBound(nm) Then ReDim Preserve nm(0 To n + 16): ReDim Preserve hash(0 To n + 16): ReDim Preserve uses(0 To 4 * n + 80)
                        PutLate nm, hash, uses, n, w, PK_GET, Refusal(IIfL(r = 2, 393, 394), 0, p(i), 385)
                        PutLate nm, hash, uses, n, w, PK_LET, Refusal(IIfL(r = 2, 382, 383), 1, p(i), 385)
                    End If
                End If
            Next
        End If
    Next
End Sub

' What stands where the use of a member would (LateUse) that is always error Number. Check 1: a value that is no number is error 13 before that; 2: a
' missing index is error 385; 3: a value that is no object is error 13. Name: the property, for the message ("": the general one). TooMany: the error with
' an index too many, 0: the same.
Private Function Refusal(ByVal Number As Long, ByVal Check As Long, ByVal Name As String, ByVal TooMany As Long) As String
    Dim w As String
    w = Number & "." & Check & "." & TooMany & IIfS(Name = "", "", "." & Name)
    Refusal = "@late.no." & w
    If InStr(mRefusals, "|" & w & "|") > 0 Then Exit Function
    mRefusals = mRefusals & w & "|"
    mConsts.AppendLine Refusal & " = internal constant { ptr, i64, i64, i64, ptr } { ptr null, i64 " & Number & ", i64 " & Check & ", i64 " & 8 + 65536 * TooMany & ", ptr " & IIfS(Name = "", "null", StringConst(Name)) & " }, align 8"
End Function

' Use is what the member W is for one kind of call. The table is in the order of the hashes.
Private Sub PutLate(nm() As String, hash() As Long, uses() As String, ByRef n As Long, ByVal W As String, ByVal Kind As Long, ByVal Use As String)
    Dim i As Long, h As Long, slot As Long
    For i = 0 To n - 1
        If nm(i) = W Then Exit For
    Next
    If i = n Then
        h = LateHash(W)
        Do While i > 0
            If hash(i - 1) <= h Then Exit Do
            nm(i) = nm(i - 1): hash(i) = hash(i - 1)
            For slot = 0 To 3: uses(4 * i + slot) = uses(4 * (i - 1) + slot): Next
            i = i - 1
        Loop
        nm(i) = W: hash(i) = h
        For slot = 0 To 3: uses(4 * i + slot) = "": Next
        n = n + 1
    End If
    uses(4 * i + Kind) = Use
End Sub

' LateUse of what the project's calls of slot j reach; Plain, that of the slot itself, when it is that.
Private Function CopyUse(ByVal K As Long, ByVal j As Long, ByVal Plain As String) As String
    Dim pi As Long, keep As SourceModule
    CopyUse = Plain
    pi = c.SlotProc(K, j)
    If pi < 0 Then Exit Function
    If c.CopyFor(pi, False) = pi Then Exit Function
    pi = c.CopyFor(pi, False)
    Set keep = m
    Set m = c.Module(c.ProcModule(pi))
    If mLateUse(pi) = "" Then mLateUse(pi) = LateUse(-1, pi)
    CopyUse = mLateUse(pi)
    Set m = keep
End Function

Private Function LateUseRef(ByVal Sym As String) As String
    If Sym = "" Then LateUseRef = ", ptr null" Else LateUseRef = ", ptr " & Sym
End Function

' LateUse, made once for a member that several classes inherit.
Private Function LateUseOnce(ByVal K As Long, ByVal j As Long) As String
    Dim pi As Long, keep As SourceModule
    pi = c.SlotProc(K, j)
    If pi < 0 Then LateUseOnce = LateUse(K, j): Exit Function
    If mLateUse(pi) = "" Then
        Set keep = m
        Set m = c.Module(c.ProcModule(pi))
        mLateUse(pi) = LateUse(K, j)
        Set m = keep
    End If
    LateUseOnce = mLateUse(pi)
End Function

' The same for procedure Pi of the module, a handler of an event of another program's object: a record of a member with that one use.
Friend Function HandlerRecord(ByVal Pi As Long) As String
    Dim use As String
    use = LateUse(-1, Pi)
    If mProcFailed Then Exit Function
    mStrCount = mStrCount + 1
    HandlerRecord = "@late.m." & mStrCount
    mConsts.AppendLine HandlerRecord & " = internal constant { ptr, ptr, i64, ptr, ptr, ptr, ptr } { ptr null, ptr null, i64 0, ptr " & use & _
        ", ptr null, ptr null, ptr null }, align 8"
End Function

' What Late.bas knows of slot j of class K (the module m): its adapter and its parameters. K below 0: of procedure j.
Private Function LateUse(ByVal K As Long, ByVal j As Long) As String
    Dim kind As Long, pi As Long, fn As String, n As Long, need As Long, flags As Long, p As Long, list As String, pn As Long
    fn = LateAdapter(K, j)
    If mProcFailed Then Exit Function
    If K < 0 Then
        pi = j: kind = ProcKindOfNode(c.ProcNode(j))
    Else
        pi = c.SlotProc(K, j): kind = c.SlotKind(K, j)
    End If
    If pi >= 0 Then
        pn = c.ProcNode(pi)
        If (m.Flags(pn) And PF_FUNCTION) = 0 Then flags = 2
        p = m.A(pn)
        Do While p <> 0
            If m.NextNode(p) = 0 And kind >= PK_LET Then              ' the value
                If kind = PK_LET And (c.IsClassType(m.TypeId(p)) Or (m.TypeId(p) = TY_VARIANT And Not m.IsLibrary)) Then flags = flags Or 16
                Exit Do
            End If
            n = n + 1
            If (m.Flags(p) And PM_PARAMARRAY) <> 0 Then
                flags = flags Or 1
            ElseIf m.Text3(p) <> "optional" Then
                need = n
            End If
            If list <> "" Then list = list & ", "
            list = list & "ptr " & StringConst(LCase$(ArgName(m, p)))
            p = m.NextNode(p)
        Loop
    Else
        flags = 4
    End If
    If m.IsLibrary Then
        flags = flags Or 8
        If pi >= 0 Then
            If c.Refuses(c.ProcModule(pi), "") >= 0 Then
                If kind <> PK_PLAIN Then flags = flags Or 32 Else If (flags And 2) <> 0 Then flags = flags Or 256
            End If
            flags = flags Or 65536 * TooMany(c.ProcModule(pi), pn, kind)
        End If
    End If
    If pi < 0 Then
        pn = c.FieldNode(K, c.SlotField(K, j))
        If (m.Flags(pn) And DF_CONTROL) <> 0 Then flags = flags Or 128
    End If
    If kind = PK_GET Then If c.IsClassType(m.TypeId(pn)) Then flags = flags Or 64
    mStrCount = mStrCount + 1
    If n > 0 Then mConsts.AppendLine "@late.p." & mStrCount & " = internal constant [" & n & " x ptr] [" & list & "], align 8"
    LateUse = "@late.u." & mStrCount
    mConsts.AppendLine LateUse & " = internal constant { ptr, i64, i64, i64, ptr } { ptr " & fn & ", i64 " & n & ", i64 " & need & ", i64 " & flags & _
        ", ptr " & IIfS(n > 0, "@late.p." & mStrCount, "null") & " }, align 8"
End Function

' The error of VB6's own properties when what is Set to them is an object of another class than Ty: 0 the usual one (LateAdapter).
Private Function OwnError(ByVal Ty As Long) As Long
    If Not m.IsLibrary Then Exit Function
    If ProcKindOfNode(mProc) < PK_LET Then Exit Function
    If mLateOwner < 0 Then Exit Function
    If c.Refuses(mLateOwner, "") < 0 Then Exit Function
    Select Case c.Module(Ty - TY_CLASS).ModuleName
    Case "StdPicture": OwnError = 481
    Case "StdDataFormat": OwnError = 425
    End Select
End Function

' What an index too many is for the property at node N of the library's class M (Late.TooMany): Attribute VB_Ext_KEY = "Index", "error" of the property or of
' the class (1: it counts for nothing); 385 for one of VB6's own objects without any, unless what it gives may take the index; 0: that is asked.
Private Function TooMany(ByVal M As Long, ByVal N As Long, ByVal Kind As Long) As Long
    Dim mm As SourceModule, s As String, ty As Long
    Set mm = c.Module(M)
    s = mm.NoteOf(mm.Text(N), "index")
    If s = "" Then s = mm.NoteOf("", "index")
    If s <> "" Then TooMany = CLng(s): Exit Function
    If c.Refuses(M, "") < 0 Or Kind <> PK_GET Or mm.A(N) <> 0 Then Exit Function
    ty = mm.TypeId(N)
    If ty = TY_VARIANT Then Exit Function
    If c.IsClassType(ty) Then If c.Module(ty - TY_CLASS).ModuleName <> "StdPicture" Then Exit Function
    TooMany = 385
End Function

' The adapter of slot j of class K: i32 (thread block, object, list of arguments, result). It gives the member its arguments
' in the types it wants, and puts what the member gives into the Variant at %result (which holds nothing).
Private Function LateAdapter(ByVal K As Long, ByVal j As Long) As String
    Dim pi As Long, pn As Long, p As Long, i As Long, fn As String, args As String, back As String, rty As Long, slot As String, v As String, ts As String
    Dim decl As String, s As String, parts() As String, st As String, heapText As String
    If K < 0 Then pi = j Else pi = c.SlotProc(K, j)
    If pi >= 0 Then pn = c.ProcNode(pi) Else pn = c.FieldNode(K, c.SlotField(K, j))
    If pi >= 0 Then mLateOwner = c.ProcModule(pi) Else mLateOwner = -1
    mProc = pn
    mIsFunction = False
    mResultType = TY_NONE
    ResetProc
    mGiven = ""
    mOpen = True
    mBody.AppendLine "body:"
    mAlloca.AppendLine "  %status = alloca i32, align 4"
    mInit.AppendLine "  store i32 0, ptr %status, align 4"
    BeginStatement
    args = "ptr %tb"
    If m.IsClass Then args = args & ", ptr %me"
    If pi >= 0 Then
        NeedDeclare pi
        fn = SymRef(c.ProcSymbol(pi))
        p = m.A(pn)
        Do While p <> 0
            args = args & ", " & LateParam(p, m.TypeId(p), m.Flags(p), m.Text3(p) = "optional", i, back)
            If mProcFailed Then Exit Function
            i = i + 1
            p = m.NextNode(p)
        Loop
        If (m.Flags(pn) And PF_FUNCTION) <> 0 Then rty = m.TypeId(pn)
    Else
        ' a Public variable: its Get, Let or Set
        rty = m.TypeId(pn)
        decl = "(ptr, ptr, " & IIfS(c.SlotKind(K, j) = PK_GET, "ptr", IrType(rty)) & ")"
        Select Case c.SlotKind(K, j)
        Case PK_GET: fn = SymRef(m.SymbolName & ".get." & c.FieldText(K, c.SlotField(K, j)))
        Case PK_LET: fn = SymRef(m.SymbolName & ".let." & c.FieldText(K, c.SlotField(K, j)))
        Case PK_SET: fn = SymRef(m.SymbolName & ".set." & c.FieldText(K, c.SlotField(K, j)))
        End Select
        mOut.AppendLine "declare i32 " & fn & decl
        If c.SlotKind(K, j) <> PK_GET Then
            args = args & ", " & LateParam(pn, rty, PM_BYVAL, False, 0, back)
            If mProcFailed Then Exit Function
            rty = TY_NONE
        End If
    End If
    If rty = TY_VARIANT Then
        slot = "%result"
    ElseIf rty <> TY_NONE Then
        If c.VariantWord(rty) < 0 Then RaiseIf "true", 458
        If Owns(rty) Then
            slot = NewTempSlot(SlotKindOf(rty))
        Else
            slot = "%res"
            mAlloca.AppendLine "  %res = alloca " & IrType(rty) & ", align 8"
            Emit "store " & IrType(rty) & " " & ZeroOf(rty) & ", ptr %res, align 8"
        End If
    End If
    If slot <> "" Then args = args & ", ptr " & slot
    parts = Split(mGiven, "|")
    For i = 0 To UBound(parts)
        If parts(i) <> "" Then Emit "store ptr null, ptr " & parts(i) & ", align 8"
    Next
    s = NewTmp(): Emit s & " = call i32 " & fn & "(" & args & ")"
    CheckStatus s
    parts = Split(back, "|")
    For i = 0 To UBound(parts)
        If parts(i) <> "" Then
            ' (the numbers of the addresses are worked out again: an Optional argument made its own on one way only)
            v = PtrToInt(Mid$(parts(i), InStrRev(parts(i), "~") + 1))
            CheckStatus RuntimeCallRaw("LateBack", "i64 " & PtrToInt(Left$(parts(i), InStr(parts(i), "~") - 1)) & ", " & _
                Mid$(parts(i), InStr(parts(i), "~") + 1, InStrRev(parts(i), "~") - InStr(parts(i), "~") - 1) & ", i64 " & v, "")
        End If
    Next
    If rty <> TY_NONE And rty <> TY_VARIANT Then
        If c.VariantWord(rty) >= 0 Then
            If c.IsUdtType(rty) Then
                v = slot
            Else
                v = NewTmp(): Emit v & " = load " & IrType(rty) & ", ptr " & slot & ", align 8"
            End If
            If Owns(rty) Then ts = slot
            v = HoldVariant(v, rty, ts, pn)
            If mProcFailed Then Exit Function
            EmitUdtMove "%result", v, TY_VARIANT
        End If
    End If
    FreeTemps
    EndStatement
    EmitBr "exit"
    StartBlock "exit"
    FreeHeap
    EmitTerm "ret i32 0"
    StartBlock "fail"
    FreeHeap
    st = NewTmp(): Emit st & " = load i32, ptr %status, align 4"
    EmitTerm "ret i32 " & st
    StartBlock "endnow"
    EmitTerm "ret i32 2"
    If mHeapCount > 0 Then heapText = HeapStart()
    mThunks = mThunks + 1
    LateAdapter = "@late.a." & mThunks
    mFuncs.AppendLine "define internal i32 " & LateAdapter & "(ptr %tb, ptr %me, ptr %args, ptr %result) #0 {"
    mFuncs.AppendLine "entry:"
    mFuncs.Append mAlloca.ToText()
    mFuncs.Append heapText
    mFuncs.Append mInit.ToText()
    mFuncs.AppendLine "  br label %body"
    mFuncs.Append mBody.ToText()
    mFuncs.AppendLine "}"
End Function

' Argument number Index of an adapter for the parameter P (a node of the module) of type Ty, as it goes into the call. Back:
' the arguments of a LateBack after the call are added to it.
Private Function LateParam(ByVal P As Long, ByVal Ty As Long, ByVal Flags As Long, ByVal IsOptional As Boolean, ByVal Index As Long, ByRef Back As String) As String
    Dim a As String, q As String, it As String, hold As String, z As String, lNone As String, lGiven As String, lDone As String
    Dim v As String, t As Long, ts As String
    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr %args, i64 " & (8 * Index)
    a = NewTmp(): Emit a & " = load ptr, ptr " & q & ", align 8"
    If (Flags And PM_PARAMARRAY) <> 0 Then LateParam = "ptr " & a: Exit Function
    it = "ptr"
    If (Flags And PM_BYVAL) <> 0 Then it = IrType(Ty)
    If Not IsOptional Then LateParam = it & " " & LateValue(P, Ty, Flags, a, Back): Exit Function
    hold = "%opt." & Index
    mAlloca.AppendLine "  " & hold & " = alloca " & it & ", align 16"
    z = NewTmp(): Emit z & " = icmp eq ptr " & a & ", null"
    lNone = NewLabel(): lGiven = NewLabel(): lDone = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & lNone & ", label %" & lGiven
    StartBlock lNone
    v = DefaultArg(m, P, t, ts)
    If mProcFailed Then Exit Function
    If ts <> "" Then mGiven = mGiven & ts & "|"
    Emit "store " & it & " " & v & ", ptr " & hold & ", align 16"
    EmitBr lDone
    StartBlock lGiven
    v = LateValue(P, Ty, Flags, a, Back)
    If mProcFailed Then Exit Function
    Emit "store " & it & " " & v & ", ptr " & hold & ", align 16"
    EmitBr lDone
    StartBlock lDone
    v = NewTmp(): Emit v & " = load " & it & ", ptr " & hold & ", align 16"
    LateParam = it & " " & v
End Function

' The argument at A (the address of a Variant, or of a reference) for a parameter of type Ty.
Private Function LateValue(ByVal P As Long, ByVal Ty As Long, ByVal Flags As Long, ByVal A As String, ByRef Back As String) As String
    Dim t As String, arg As String, w As String, info As String
    arg = "i64 " & PtrToInt(A)
    If (Flags And PM_BYVAL) <> 0 Then
        If Ty = TY_VARIANT Then
            t = NewTempSlot(SK_VARIANT)
            CheckStatus RuntimeCallRaw("LateTake", "i64 " & PtrToInt(t) & ", " & arg, "")
            LateValue = t
        ElseIf Ty = TY_STRING Then
            t = NewTempSlot()
            CheckStatus RuntimeCallRaw("LateString", arg, t)
            LateValue = LoadPtr(t)
            mGiven = mGiven & t & "|"
        ElseIf IsObj(Ty) Then
            t = NewTempSlot(SK_OBJECT)
            If OwnError(Ty) <> 0 Then
                CheckStatus RuntimeCallRaw("LateObjectOr", arg & ", i64 " & ClassInfoInt(Ty - TY_CLASS) & ", i32 " & OwnError(Ty), t)
            Else
                CheckStatus RuntimeCallRaw("LateObject", arg & ", i64 " & ClassInfoInt(Ty - TY_CLASS), t)
            End If
            LateValue = LoadPtr(t)
            mGiven = mGiven & t & "|"
        ElseIf c.IsArrayType(Ty) Or c.IsUdtType(Ty) Or c.IsFixStr(Ty) Then
            RaiseIf "true", 458          ' (a Public variable of such a type)
            LateValue = "null"
        Else
            mTmp = mTmp + 1
            t = "%room." & mTmp
            mAlloca.AppendLine "  " & t & " = alloca [3 x i64], align 16"
            w = RuntimeValue("LateView", arg & ", i64 " & PtrToInt(t), "ptr")
            LateValue = Convert(w, TY_VARIANT, Ty, P)
        End If
        Exit Function
    End If
    If Ty = TY_VARIANT Then LateValue = A: Exit Function
    If c.VariantWord(Ty) < 0 Then
        RaiseIf "true", 458
        LateValue = "null"
        Exit Function
    End If
    If c.IsArrayType(Ty) Then info = ElemInfo(c.ElemType(Ty)) Else info = ElemInfo(Ty)
    t = NewTempSlot(SK_VARIANT)
    LateValue = RuntimeValue("LateRef", arg & ", i32 " & c.VariantWord(Ty) & ", i64 " & info & ", i64 " & PtrToInt(t), "ptr")
    Back = Back & A & "~i32 " & c.VariantWord(Ty) & ", i64 " & info & "~" & t & "|"
End Function

' ================================================================

' The storage on the heap (see HEAP_LOCAL), made in the entry block: when one cannot be made, the ones
' made before it are freed and the procedure returns the error (out of memory, error 7) before it starts. Each failure goes in at its own step of one
' row of frees: rows of their own would be half a million frees for 1100 records.
Private Function HeapStart() As String
    Dim t As TextBuilder, k As Long, ma As String, mf As String
    Set t = New TextBuilder
    NeedDeclare c.NeedRuntime("Runtime", "MemAlloc")
    NeedDeclare c.NeedRuntime("Runtime", "MemFree")
    ma = SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "MemAlloc")))
    mf = SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "MemFree")))
    For k = 0 To mHeapCount - 1
        t.AppendLine "  %heap." & k & " = alloca i64, align 8"
    Next
    If mHeapCount > 1 Then t.AppendLine "  %heapstatus = alloca i32, align 4"
    For k = 0 To mHeapCount - 1
        t.AppendLine "  %heaps." & k & " = call i32 " & ma & "(ptr %tb, i64 " & mHeapSize(k) & ", ptr %heap." & k & ")"
        t.AppendLine "  %heapb." & k & " = icmp ne i32 %heaps." & k & ", 0"
        t.AppendLine "  br i1 %heapb." & k & ", label %heapfail." & k & ", label %heapok." & k
        t.AppendLine "heapfail." & k & ":"
        If k = 0 Then
            t.AppendLine "  ret i32 %heaps.0"
        Else
            t.AppendLine "  store i32 %heaps." & k & ", ptr %heapstatus, align 4"
            t.AppendLine "  br label %heapfree." & k - 1
        End If
        If k < mHeapCount - 1 Then
            t.AppendLine "heapfree." & k & ":"
            t.AppendLine "  %heapf." & k & " = load i64, ptr %heap." & k & ", align 8"
            t.AppendLine "  %heapfs." & k & " = call i32 " & mf & "(ptr %tb, i64 %heapf." & k & ")"
            If k = 0 Then
                t.AppendLine "  %heapr = load i32, ptr %heapstatus, align 4"
                t.AppendLine "  ret i32 %heapr"
            Else
                t.AppendLine "  br label %heapfree." & k - 1
            End If
        End If
        t.AppendLine "heapok." & k & ":"
        t.AppendLine "  %heapi." & k & " = load i64, ptr %heap." & k & ", align 8"
        t.AppendLine "  " & mHeapName(k) & " = inttoptr i64 %heapi." & k & " to ptr"
    Next
    HeapStart = t.ToText()
End Function

' Frees the storage on the heap (after FreeLocals, which frees what it holds).
Private Sub FreeHeap()
    Dim k As Long, v As String
    For k = 0 To mHeapCount - 1
        If mDbg And c.Edits Then
            ' (what it made itself: a changed version works with the variables of the one before)
            v = NewTmp(): Emit v & " = load i64, ptr %heap." & k & ", align 8"
            RuntimeCallNoCheck "MemFree", "i64 " & v
        Else
            RuntimeCallNoCheck "MemFree", "i64 " & PtrToInt(mHeapName(k))
        End If
    Next
End Sub

' Frees every String and object the procedure owns (on both exits), locals in declaration order. A
' freed slot is set to null, so a second free is harmless.
Private Sub FreeLocals()
    Dim i As Long
    ' an array a With or a For Each still locks is unlocked before it goes
    For i = 1 To mTempSlots
        If mSlotKind(i) = SK_LOCK Or mSlotKind(i) = SK_SYNC Then FreeSlot "%ts." & i, mSlotKind(i)
    Next
    For i = 0 To mLCount - 1
        If mLOwned(i) Then FreeSlot mLSlot(i), SlotKindOf(mLType(i))
    Next
    For i = 1 To mTempSlots
        If mSlotKind(i) <> SK_PLAIN And mSlotKind(i) <> SK_LOCK And mSlotKind(i) <> SK_SYNC Then FreeSlot "%ts." & i, mSlotKind(i)
    Next
End Sub

' Frees the String or object in Slot and sets the slot to null.
Private Sub FreeSlot(ByVal Slot As String, ByVal Kind As Long)
    Dim v As String
    If Kind >= SK_UDT Then
        ' storage of a user-defined type: what it holds is freed and the storage zeroed (a Type of plain
        ' values holds nothing to free; whoever fills its storage again writes all of it)
        If c.UdtHolds(Kind - SK_UDT, 3) Then
            RuntimeCallNoCheck "UdtFree", "i64 " & PtrToInt(Slot) & ", i64 " & UdtInfoInt(Kind - SK_UDT)
        End If
        Exit Sub
    End If
    If Kind = SK_VARIANT Then FreeVariant Slot: Exit Sub
    v = NewTmp()
    Emit v & " = load ptr, ptr " & Slot & ", align 8"
    Emit "store ptr null, ptr " & Slot & ", align 8"
    Select Case Kind
    Case SK_OBJECT
        ReleaseValue v
    Case SK_SYNC
        RuntimeCallNoCheck "SyncLeave", "i64 " & PtrToInt(v)
        ReleaseValue v
    Case SK_ARRAY
        RuntimeCallNoCheck "ArrFree", "i64 " & PtrToInt(v)
    Case SK_DECL
        RuntimeCallNoCheck "DeclFree", "i64 " & PtrToInt(v)
    Case SK_GOSUB
        RuntimeCallNoCheck "GoSubFree", "i64 " & PtrToInt(v)
    Case SK_LOCK, SK_UNLOCKED
        ' an array locked for an element passed ByRef: unlock it
        Dim z As String, un As String, done As String, lp As String
        z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
        un = NewLabel(): done = NewLabel()
        EmitTerm "br i1 " & z & ", label %" & done & ", label %" & un
        StartBlock un
        lp = NewTmp(): Emit lp & " = getelementptr inbounds i8, ptr " & v & ", i64 16"
        Emit NewTmp() & " = atomicrmw sub ptr " & lp & ", i64 1 acq_rel, align 8"
        StartBlock done
    Case Else
        RuntimeCallNoCheck "StrFree", "i64 " & PtrToInt(v)
    End Select
End Sub

' Frees the Variant at Slot and makes it Empty; only one that holds a String (8), an object (9), a Type (36) or an array
' (8192 and more) needs a call.
Private Sub FreeVariant(ByVal Slot As String)
    Dim w As String, z As String, held As String, done As String, a As String, b As String
    w = NewTmp(): Emit w & " = load i64, ptr " & Slot & ", align 8"
    Emit "store i64 0, ptr " & Slot & ", align 8"
    held = NewLabel(): done = NewLabel()
    a = NewTmp(): Emit a & " = and i64 " & w & ", 65534"
    b = NewTmp(): Emit b & " = icmp eq i64 " & a & ", 8"
    a = NewTmp(): Emit a & " = and i64 " & w & ", 57376"
    z = NewTmp(): Emit z & " = icmp ne i64 " & a & ", 0"
    a = NewTmp(): Emit a & " = or i1 " & b & ", " & z
    EmitTerm "br i1 " & a & ", label %" & held & ", label %" & done
    StartBlock held
    Emit "store i64 " & w & ", ptr " & Slot & ", align 8"
    RuntimeCallNoCheck "VarFree", "i64 " & PtrToInt(Slot)
    StartBlock done
End Sub

' The kind of temporary or local slot that holds a value of type Ty (a String, an object, an array).
Private Function SlotKindOf(ByVal Ty As Long) As Long
    If c.IsUdtType(Ty) Then
        SlotKindOf = SK_UDT + (Ty - TY_UDT)
    ElseIf Ty = TY_VARIANT Then
        SlotKindOf = SK_VARIANT
    ElseIf c.IsArrayType(Ty) Then
        SlotKindOf = SK_ARRAY
    ElseIf IsObj(Ty) Then
        SlotKindOf = SK_OBJECT
    Else
        SlotKindOf = SK_STRING
    End If
End Function

Private Sub ReleaseValue(ByVal V As String)
    mNeedObjHelpers = True
    Emit "call void @ube.release(ptr %tb, ptr " & V & ")"
End Sub

Private Sub AddRefValue(ByVal V As String)
    mNeedObjHelpers = True
    Emit "call void @ube.addref(ptr " & V & ")"
End Sub

Private Function IsObj(ByVal Ty As Long) As Boolean
    IsObj = (c.IsClassType(Ty) Or Ty = TY_NOTHING)
End Function

' Values of these types belong to someone and are freed: Strings, objects and arrays.
Private Function Owns(ByVal Ty As Long) As Boolean
    Owns = (Ty = TY_STRING Or Ty = TY_VARIANT Or c.IsClassType(Ty) Or c.IsUdtType(Ty) Or Ty < 0)
End Function

Private Function ProcKindOfNode(ByVal Node As Long) As Long
    If (m.Flags(Node) And PF_PROPGET) <> 0 Then
        ProcKindOfNode = PK_GET
    ElseIf (m.Flags(Node) And PF_PROPLET) <> 0 Then
        ProcKindOfNode = PK_LET
    ElseIf (m.Flags(Node) And PF_PROPSET) <> 0 Then
        ProcKindOfNode = PK_SET
    Else
        ProcKindOfNode = PK_PLAIN
    End If
End Function

Private Function PtrToInt(ByVal P As String) As String
    Dim t As String
    t = NewTmp()
    Emit t & " = ptrtoint ptr " & P & " to i64"
    PtrToInt = t
End Function

' The error dispatch of a procedure with On Error.
Private Sub GenDispatch()
    Dim i As Long, st As String, lEnd As String, lMode As String, cur As String, sw As String
    mBody.AppendLine "onerror:"
    mOpen = True
    st = NewTmp()
    Emit st & " = load i32, ptr %status, align 4"
    Emit NewTmp() & " = icmp eq i32 " & st & ", 2"
    lMode = NewLabel()
    EmitTerm "br i1 %t" & mTmp & ", label %fail, label %" & lMode
    StartBlock lMode
    ' an error inside a handler goes to the caller
    Dim ih As String, l2 As String
    ih = NewTmp()
    Emit ih & " = load i32, ptr %inhandler, align 4"
    Emit NewTmp() & " = icmp ne i32 " & ih & ", 0"
    l2 = NewLabel()
    EmitTerm "br i1 %t" & mTmp & ", label %fail, label %" & l2
    StartBlock l2
    If Not mHasLines Then SetErl "0"
    cur = NewTmp()
    Emit cur & " = load i32, ptr %curstmt, align 4"
    Emit "store i32 " & cur & ", ptr %errstmt, align 4"
    Dim md As String
    md = NewTmp()
    Emit md & " = load i32, ptr %errmode, align 4"
    EmitTerm "switch i32 " & md & ", label %fail [ i32 1, label %tohandler i32 2, label %resume.next ]"
    ' ---- to the handler
    mBody.AppendLine "tohandler:"
    mOpen = True
    Emit "store i32 1, ptr %inhandler, align 4"
    Dim h As String
    h = NewTmp()
    Emit h & " = load i32, ptr %handler, align 4"
    sw = "switch i32 " & h & ", label %fail ["
    For i = 1 To mHandlerCount
        If LeavesSync(mHandlerLabels(i)) Then
            sw = sw & " i32 " & i & ", label %hs." & i
        Else
            sw = sw & " i32 " & i & ", label %" & LabelBlock(mHandlerLabels(i))
        End If
    Next
    EmitTerm sw & " ]"
    For i = 1 To mHandlerCount
        If LeavesSync(mHandlerLabels(i)) Then
            StartBlock "hs." & i
            ParkSyncs mHandlerLabels(i)
            EmitBr LabelBlock(mHandlerLabels(i))
        End If
    Next
    ' ---- Resume (the same statement)
    mBody.AppendLine "resume.same:"
    mOpen = True
    RelockSyncs
    h = NewTmp()
    Emit h & " = load i32, ptr %errstmt, align 4"
    sw = "switch i32 " & h & ", label %fail ["
    For i = 1 To mStmtCount
        sw = sw & " i32 " & i & ", label %s." & i
    Next
    EmitTerm sw & " ]"
    ' ---- Resume Next and On Error Resume Next
    mBody.AppendLine "resume.next:"
    mOpen = True
    RelockSyncs
    h = NewTmp()
    Emit h & " = load i32, ptr %errstmt, align 4"
    sw = "switch i32 " & h & ", label %fail ["
    For i = 1 To mStmtCount
        sw = sw & " i32 " & i & ", label %" & NextTargetOf(i)
    Next
    EmitTerm sw & " ]"
End Sub

Private Function NextTargetOf(ByVal k As Long) As String
    If mNextTarget(k) <> "" Then
        NextTargetOf = mNextTarget(k)
    ElseIf k < mStmtCount Then
        NextTargetOf = "s." & (k + 1)
    Else
        NextTargetOf = "exit"
    End If
End Function

Private Function HasHandler(ByVal Node As Long) As Boolean
    Do While Node <> 0
        Select Case m.Kind(Node)
        Case ND_ONERROR, ND_RESUME
            HasHandler = True: Exit Function
        Case ND_IF
            If HasHandler(m.B(Node)) Or HasHandler(m.C(Node)) Then HasHandler = True: Exit Function
        Case ND_FOR, ND_FOREACH
            If HasHandler(m.E(Node)) Then HasHandler = True: Exit Function
        Case ND_DO, ND_WHILE, ND_WITH, ND_SYNCLOCK
            If HasHandler(m.B(Node)) Then HasHandler = True: Exit Function
        Case ND_SELECT
            Dim cs As Long
            cs = m.B(Node)
            Do While cs <> 0
                If HasHandler(m.B(cs)) Then HasHandler = True: Exit Function
                cs = m.NextNode(cs)
            Loop
        End Select
        Node = m.NextNode(Node)
    Loop
End Function

' A label that is a number at the start of a line.
Private Function IsLineNumber(ByVal Label As String) As Boolean
    IsLineNumber = (Left$(Label, 1) >= "0" And Left$(Label, 1) <= "9")
End Function

Private Sub CollectLabels(ByVal Node As Long)
    Do While Node <> 0
        Select Case m.Kind(Node)
        Case ND_LABEL
            If InStr(mUserLabels, "|" & LCase$(m.Text(Node)) & "|") > 0 Then
                Err1 Node, "the label " & m.Text(Node) & " is used twice"
            Else
                mUserLabels = mUserLabels & LCase$(m.Text(Node)) & "|"
                If IsLineNumber(m.Text(Node)) Then mHasLines = True
                mLabelPath = mLabelPath & LCase$(m.Text(Node)) & "=" & mCollectPath & "|"
            End If
        Case ND_WITH, ND_SYNCLOCK
            Dim savePath As String
            savePath = mCollectPath
            mCollectPath = mCollectPath & Node & "."
            CollectLabels m.B(Node)
            mCollectPath = savePath
        Case ND_FOREACH, ND_FOR
            savePath = mCollectPath
            mCollectPath = mCollectPath & Node & "."
            CollectLabels m.E(Node)
            mCollectPath = savePath
        Case ND_GOSUB
            mHasGoSub = True
            mJumps = mJumps & LCase$(m.Text(Node)) & "=" & mCollectPath & "|"
        Case ND_GOTO
            mJumps = mJumps & LCase$(m.Text(Node)) & "=" & mCollectPath & "|"
        Case ND_ONGOTO
            Dim g As Long
            g = m.B(Node)
            Do While g <> 0
                mJumps = mJumps & LCase$(m.Text(g)) & "=" & mCollectPath & "|"
                g = m.NextNode(g)
            Loop
        Case ND_RESUME
            If m.Flags(Node) = RS_LABEL Then mJumps = mJumps & LCase$(m.Text(Node)) & "=" & mCollectPath & "|"
        Case ND_ONERROR
            ' (the error may come from anywhere)
            If m.Flags(Node) = OE_GOTO Then mHasHandlerLabel = True: mJumps = mJumps & LCase$(m.Text(Node)) & "=.|"
        Case ND_IF
            CollectLabels m.B(Node): CollectLabels m.C(Node)
        Case ND_DO, ND_WHILE
            CollectLabels m.B(Node)
        Case ND_SELECT
            Dim cs As Long
            cs = m.B(Node)
            Do While cs <> 0
                CollectLabels m.B(cs)
                cs = m.NextNode(cs)
            Loop
        End Select
        Node = m.NextNode(Node)
    Loop
End Sub

' Which blocks the jumps of the procedure go into from outside, and which they leave.
Private Sub FindEntered()
    Dim jumps() As String, i As Long, k As Long, j As Long, target As String, from As String, nodes() As String
    jumps = Split(mJumps, "|")
    For i = 0 To UBound(jumps)
        k = InStr(jumps(i), "=")
        If k > 0 Then
            from = Mid$(jumps(i), k + 1)
            target = LabelPath(Left$(jumps(i), k - 1))
            If target <> "" And target <> from Then
                nodes = Split(target, ".")
                For j = 0 To UBound(nodes)
                    If nodes(j) <> "" Then If InStr(from, "." & nodes(j) & ".") = 0 And InStr(mEntered, "|" & nodes(j) & "|") = 0 Then mEntered = mEntered & nodes(j) & "|"
                Next
                nodes = Split(from, ".")
                For j = 0 To UBound(nodes)
                    If nodes(j) <> "" Then If InStr(target, "." & nodes(j) & ".") = 0 And InStr(mJumpedOut, "|" & nodes(j) & "|") = 0 Then mJumpedOut = mJumpedOut & nodes(j) & "|"
                Next
            End If
        End If
    Next
End Sub

Private Function IsEntered(ByVal Node As Long) As Boolean
    ' (with the debugger every loop can be: Set Next Statement)
    IsEntered = mDbg Or InStr(mEntered, "|" & Node & "|") > 0
End Function

' A slot that says whether the loop Node, which a jump from outside goes into, was started; "" for any other loop.
Private Function StartedFlag(ByVal Node As Long) As String
    If Not IsEntered(Node) Then Exit Function
    mTmp = mTmp + 1
    StartedFlag = "%started." & mTmp
    mAlloca.AppendLine "  " & StartedFlag & " = alloca i32, align 4"
    mInit.AppendLine "  store i32 0, ptr " & StartedFlag & ", align 4"
End Function

' The Next of a loop that was jumped into without its first line having run: error 92, as VB6.
Private Sub CheckStarted(ByVal Flag As String)
    Dim v As String, z As String
    If Flag = "" Then Exit Sub
    v = NewTmp(): Emit v & " = load i32, ptr " & Flag & ", align 4"
    z = NewTmp(): Emit z & " = icmp eq i32 " & v & ", 0"
    RaiseIf z, 92
End Sub

Private Function AddLocal(ByVal Name As String, ByVal Ty As Long, ByVal Slot As String, ByVal Owned As Boolean, _
    ByVal ConstNode As Long) As Long
    If mLCount > UBound(mLName) Then
        Dim k As Long
        k = mLCount * 2 + 1
        ReDim Preserve mLName(0 To k): ReDim Preserve mLType(0 To k): ReDim Preserve mLSlot(0 To k)
        ReDim Preserve mLOwned(0 To k): ReDim Preserve mLConst(0 To k): ReDim Preserve mLNew(0 To k)
        ReDim Preserve mLShared(0 To k): ReDim Preserve mLRef(0 To k)
        ReDim Preserve mLDecl(0 To k)
    End If
    mLName(mLCount) = LCase$(Name)
    mLType(mLCount) = Ty
    mLSlot(mLCount) = Slot
    mLOwned(mLCount) = Owned
    mLConst(mLCount) = ConstNode
    mLNew(mLCount) = False
    mLShared(mLCount) = False
    mLRef(mLCount) = False
    mLDecl(mLCount) = 0
    AddLocal = mLCount
    mLCount = mLCount + 1
End Function

Private Function FindLocal(ByVal Name As String) As Long
    Dim i As Long
    Name = LCase$(Name)
    For i = mLCount - 1 To 0 Step -1
        If mLName(i) = Name Then FindLocal = i: Exit Function
    Next
    FindLocal = -1
End Function

' ================================================================ statements

Private Sub GenBlock(ByVal Node As Long)
    Do While Node <> 0
        GenStatement Node
        Node = m.NextNode(Node)
    Loop
End Sub

' ---------------------------------------------------------------- With
' With x ... End With (compiler/DESIGN.md "With"). x is worked out once. An object is held in a slot of
' the procedure, a Type variable's address is kept (an element's array stays locked), a Type that is a
' value is moved into storage of the With's own. All of it is let go at End With, or when the procedure
' ends after a jump out of the block, as VB6; the With line first lets go what an earlier run of it
' still holds.
Private Sub GenWith(ByVal Node As Long)
    Dim w As Long, v As String, ty As Long, ts As String, mark As Long, i As Long, k As Long
    Dim after As String, savePath As String
    If mWithCount > UBound(mWithNode) Then
        k = mWithCount * 2
        ReDim Preserve mWithNode(0 To k): ReDim Preserve mWithTy(0 To k): ReDim Preserve mWithObj(0 To k)
        ReDim Preserve mWithPtr(0 To k): ReDim Preserve mWithStore(0 To k): ReDim Preserve mWithLocks(0 To k)
    End If
    w = mWithCount
    mWithCount = mWithCount + 1
    mWithNode(w) = Node
    mWithTy(w) = TY_NONE
    mWithObj(w) = "": mWithPtr(w) = "": mWithStore(w) = "": mWithLocks(w) = "|"
    BeginStatement
    EmitBr "wfree." & Node
    StartBlock "wset." & Node
    mark = mTempCount
    If TypeOfNode(m.A(Node)) = TY_VARIANT Then
        ' a Variant: its object or Type is held by the With (error 424 when it has neither)
        v = LateBase(m.A(Node), True)
        If mProcFailed Then Exit Sub
        CheckStatus RuntimeCallRaw("VarNeedMembers", "i64 " & PtrToInt(v), "")
        mWithPtr(w) = NewPlainSlot()
        Emit "store ptr " & v & ", ptr " & mWithPtr(w) & ", align 8"
        k = mark
        For i = mark To mTempCount - 1
            If mTempKind(i) = SK_LOCK Then
                mWithLocks(w) = mWithLocks(w) & mTemps(i) & "|"
            ElseIf mTempKind(i) = SK_VARIANT Then
                mWithLocks(w) = mWithLocks(w) & "v" & mTemps(i) & "|"
            Else
                mTemps(k) = mTemps(i): mTempKind(k) = mTempKind(i): k = k + 1
            End If
        Next
        mTempCount = k
        ty = TY_VARIANT
    ElseIf PlaceType(m.A(Node), ty) And c.IsUdtType(ty) Then
        ' a Type variable, member or element: its address; an element's array stays locked
        v = PlaceAddr(m.A(Node), ty, True)
        If mProcFailed Then Exit Sub
        mWithPtr(w) = NewPlainSlot()
        Emit "store ptr " & v & ", ptr " & mWithPtr(w) & ", align 8"
        k = mark
        For i = mark To mTempCount - 1
            If mTempKind(i) = SK_LOCK Then
                mWithLocks(w) = mWithLocks(w) & mTemps(i) & "|"
            Else
                mTemps(k) = mTemps(i): mTempKind(k) = mTempKind(i): k = k + 1
            End If
        Next
        mTempCount = k
    Else
        v = Eval(m.A(Node), ty, ts)
        If mProcFailed Then Exit Sub
        If c.IsUdtType(ty) Then
            ' a Type that is a value (a Function's result): moved (or copied) into the With's own storage
            mWithStore(w) = NewProcSlot(SK_UDT + (ty - TY_UDT))
            If ts <> "" Then
                UdtInto "UdtMove", mWithStore(w), v, ty
            Else
                UdtInto "UdtAssign", mWithStore(w), v, ty
            End If
            mWithPtr(w) = NewPlainSlot()
            Emit "store ptr " & mWithStore(w) & ", ptr " & mWithPtr(w) & ", align 8"
        ElseIf c.IsClassType(ty) Or ty = TY_VARIANT Then
            If ty = TY_VARIANT Then
                ' the object a Variant holds (error 424 when it holds none)
                v = HeldObject(v, ty, ts, ObjectType(), m.A(Node), ts)
                ty = ObjectType()
            End If
            mWithObj(w) = NewProcSlot(SK_OBJECT)
            If ts <> "" Then
                Emit "store ptr " & v & ", ptr " & mWithObj(w) & ", align 8"
                Emit "store ptr null, ptr " & ts & ", align 8"      ' moved: the temporary no longer owns it
            Else
                AddRefValue v
                Emit "store ptr " & v & ", ptr " & mWithObj(w) & ", align 8"
            End If
        Else
            Err1 m.A(Node), "With needs an object or a user-defined type, not " & AType(ty)
            Exit Sub
        End If
    End If
    mWithTy(w) = ty
    If mDbg And c.Edits Then
        DebugKeep mStmt, mWithPtr(w), "with.p." & DebugType(ty)
        DebugKeep mStmt, mWithObj(w), "with.o." & DebugType(ty)
        DebugKeep mStmt, mWithStore(w), "with.s." & DebugType(ty)
        DebugKeepAll mStmt, mWithLocks(w), "with.l"
    End If
    FreeTemps
    EndStatement
    savePath = mWithPath
    mWithPath = mWithPath & Node & "."
    k = DebugInto(1)
    If mWithObj(w) <> "" Then DebugWith mWithObj(w), ty, False Else DebugWith mWithPtr(w), ty, True
    GenBlock m.B(Node)
    If mDbg Then DebugStop m.Text3(Node): mDbgBlock = k
    mWithPath = savePath
    If mProcFailed Then Exit Sub
    ' End With
    StartBlock NewLabel()
    LetGoWith w
    after = NewLabel()
    EmitBr after
    StartBlock "wfree." & Node
    LetGoWith w
    EmitBr "wset." & Node
    StartBlock after
End Sub

' What With number W holds is let go (each slot is cleared, so a second time does nothing).
Private Sub LetGoWith(ByVal W As Long)
    Dim parts() As String, i As Long
    parts = Split(mWithLocks(W), "|")
    For i = 0 To UBound(parts)
        If Left$(parts(i), 1) = "v" Then
            FreeSlot Mid$(parts(i), 2), SK_VARIANT
        ElseIf parts(i) <> "" Then
            FreeSlot parts(i), SK_LOCK
        End If
    Next
    If mWithPtr(W) <> "" Then Emit "store ptr null, ptr " & mWithPtr(W) & ", align 8"
    If mWithObj(W) <> "" Then FreeSlot mWithObj(W), SK_OBJECT
    If mWithStore(W) <> "" Then FreeSlot mWithStore(W), SK_UDT + (mWithTy(W) - TY_UDT)
End Sub

' The With block that the leading dot Node (an ND_WITHREF) names: its number, or -1 (not made yet).
Private Function WithOf(ByVal Node As Long) As Long
    Dim i As Long
    For i = mWithCount - 1 To 0 Step -1
        If mWithNode(i) = m.C(Node) Then WithOf = i: Exit Function
    Next
    WithOf = -1
End Function

Private Function WithType(ByVal Node As Long) As Long
    Dim w As Long
    w = WithOf(Node)
    If w >= 0 Then WithType = mWithTy(w)
End Function

' What the leading dot means: the With's object (borrowed) or its Type's address. A With that is not
' set (its line failed and On Error went on) gives error 91, as VB6.
Private Function WithValue(ByVal Node As Long, ByRef Ty As Long) As String
    Dim w As String, v As String, wi As Long
    wi = WithOf(Node)
    If wi < 0 Then Err1 Node, "the With of this .Name is not set here": Ty = TY_LONG: WithValue = "0": Exit Function
    Ty = mWithTy(wi)
    v = NewTmp()
    If mWithObj(wi) <> "" Then
        Emit v & " = load ptr, ptr " & mWithObj(wi) & ", align 8"
    Else
        Emit v & " = load ptr, ptr " & mWithPtr(wi) & ", align 8"
        Emit NewTmp() & " = icmp eq ptr " & v & ", null"
        RaiseIf "%t" & mTmp, 91
    End If
    WithValue = v
End Function

' A jump to label Name enters a block from outside that cannot run then: a SyncLock (its lock is not held), or a With, For or For
' Each that nothing can have left while it ran, neither a jump nor an error that a handler takes. Others go on where they were;
' one that is not running gives VB6's errors: 92 at the Next, 91 at the .Name of a With.
Private Function IntoWith(ByVal Name As String) As Boolean
    Dim nodes() As String, j As Long
    nodes = Split(LabelPath(Name), ".")
    For j = 0 To UBound(nodes)
        If nodes(j) <> "" Then
            If InStr(mWithPath, "." & nodes(j) & ".") = 0 Then
                If m.Kind(CLng(nodes(j))) = ND_SYNCLOCK Then IntoWith = True: Exit Function
                If Not mHasHandlerLabel And InStr(mJumpedOut, "|" & nodes(j) & "|") = 0 Then IntoWith = True: Exit Function
            End If
        End If
    Next
End Function

' The With and For Each blocks around the label Name, as mWithPath ("" for no such label).
Private Function LabelPath(ByVal Name As String) As String
    Dim p As Long
    p = InStr(mLabelPath, "|" & LCase$(Name) & "=")
    If p = 0 Then Exit Function
    p = p + Len(Name) + 2
    LabelPath = Mid$(mLabelPath, p, InStr(p, mLabelPath, "|") - p)
End Function

' ---------------------------------------------------------------- For Each
' For Each x In group ... Next (compiler/DESIGN.md "For Each"). group is worked out once: an array variable or a
' Variant that holds an array is read in place and stays locked (ReDim, Erase and assignment give error 10), an array
' that is a value is kept by the loop. Every way out of the loop lets it go; the For Each line first lets go what an
' earlier run of it still holds.
Private Sub GenForEach(ByVal Node As Long)
    Dim e As Long, k As Long, i As Long, mark As Long, group As Long, v As String, ty As Long, ts As String
    Dim aty As Long, w As Long, vi As Long, dm As Long, dn As Long, slot As String, d As String, z As String, p As String
    Dim ety As Long, dSlot As String, ix As String, vtSlot As String, vt As String, cty As Long, cslot As String
    Dim lBody As String, lExit As String, lEnd As String, lNext As String, keep As String, hold As String, r As String
    Dim savePath As String, lockIt As Boolean, addr As String, leftSlot As String, es As String, info As String, b As String
    Dim place As String, lObj As String, lArr As String, o As String, enumSlot As String
    e = NewEach(Node)
    group = Whole(m.B(Node))
    lBody = NewLabel(): lExit = NewLabel()
    BeginStatement
    mNextTarget(mStmt) = lExit
    EmitBr "efree." & Node
    StartBlock "eset." & Node
    mTmp = mTmp + 1
    ix = "%each." & mTmp
    leftSlot = "%each.left." & mTmp
    es = "%each.size." & mTmp
    mAlloca.AppendLine "  " & ix & " = alloca ptr, align 8"
    mAlloca.AppendLine "  " & leftSlot & " = alloca i64, align 8"
    mAlloca.AppendLine "  " & es & " = alloca i64, align 8"
    dSlot = NewPlainSlot()
    If Not LoopVariable(m.A(Node), cslot, cty) Then Exit Sub
    If MayRef(m.A(Node)) Then
        ' a control that refers to a typed variable: error 13
        If Not LValueOf(m.A(Node), cslot, cty) Then Exit Sub
        cslot = RuntimeValue("VarTarget", "i64 " & PtrToInt(cslot), "ptr")
    End If
    mark = mTempCount
    If FindArrayVar(group, aty, w, vi, dm, dn) Then
        If Not ArrayVarRef(group, slot, aty, w, dm, dn, True) Then Exit Sub
        If w = 4 Then keep = slot            ' the descriptor made for it stays as long as the loop
        d = ArrDesc(slot, aty, w, dm, dn)
        If mProcFailed Then Exit Sub
        z = NewTmp(): Emit z & " = icmp eq ptr " & d & ", null"
        RaiseIf z, 92
        lockIt = True
    ElseIf PlaceType(group, ty) And ty = TY_VARIANT Then
        addr = PlaceAddr(group, ty, True)
        aty = TY_NONE
        If mProcFailed Then Exit Sub
        If MayRef(group) Then addr = ViewOf(addr)
        lockIt = True
    Else
        v = Eval(group, ty, ts)
        aty = TY_NONE
        If mProcFailed Then Exit Sub
        If c.IsArrayType(ty) Then
            aty = ty
            hold = NewProcSlot(SK_ARRAY)
            If ts = "" Then
                CheckStatus RuntimeCallRaw("ArrCopy", "i64 " & PtrToInt(v), hold)
            Else
                Emit "store ptr " & v & ", ptr " & hold & ", align 8"
                Emit "store ptr null, ptr " & ts & ", align 8"
            End If
            mEachHeld(e) = SK_ARRAY & ":" & hold & "|"
            d = NewTmp(): Emit d & " = load ptr, ptr " & hold & ", align 8"
            z = NewTmp(): Emit z & " = icmp eq ptr " & d & ", null"
            RaiseIf z, 92
        ElseIf ty = TY_VARIANT Then
            v = HoldVariant(v, ty, ts, group)
            hold = NewProcSlot(SK_VARIANT)
            mEachHeld(e) = SK_VARIANT & ":" & hold & "|"
            CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(hold) & ", i64 " & PtrToInt(v), "")
            addr = hold
        ElseIf IsObj(ty) Then
            GenEachItem Node, e, v, ty, ts, cslot, cty, lBody, lExit
            Exit Sub
        Else
            Err1 group, "For Each needs an array (" & AType(ty) & " is given)"
        End If
    End If
    If mProcFailed Then Exit Sub
    If addr <> "" Then
        ' a Variant: it may hold an object with items, or an array
        o = RuntimeValue("VarEachObject", "i64 " & PtrToInt(addr), "ptr")
        z = NewTmp(): Emit z & " = icmp eq ptr " & o & ", null"
        If c.IsClassType(cty) Then
            ' an object variable goes over the items of an object only
            RaiseIf z, 13
            GenEachItem Node, e, o, ObjectType(), "", cslot, cty, lBody, lExit
            Exit Sub
        End If
        lObj = NewLabel(): lArr = NewLabel(): b = NewLabel()
        place = NewPlainSlot()
        enumSlot = NewProcSlot(SK_OBJECT)
        mEachHeld(e) = mEachHeld(e) & SK_OBJECT & ":" & enumSlot & "|"
        Emit "store ptr null, ptr " & place & ", align 8"
        EmitTerm "br i1 " & z & ", label %" & b & ", label %" & lObj
        StartBlock b
        d = RuntimeValue("VarEachArray", "i64 " & PtrToInt(addr), "ptr")
    End If
    If lockIt Then
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 16"
        Emit NewTmp() & " = atomicrmw add ptr " & p & ", i64 1 acq_rel, align 8"
        hold = NewProcSlot(SK_LOCK)
        Emit "store ptr " & d & ", ptr " & hold & ", align 8"
        mEachHeld(e) = mEachHeld(e) & SK_LOCK & ":" & hold & "|"
    End If
    ' the locks of the arrays the group is an element's part of belong to the loop, not to the statement
    k = mark
    For i = mark To mTempCount - 1
        If mTempKind(i) = SK_LOCK Or mTempKind(i) = SK_VARIANT Or mTemps(i) = keep Then
            mEachHeld(e) = mEachHeld(e) & mTempKind(i) & ":" & mTemps(i) & "|"
        Else
            mTemps(k) = mTemps(i): mTempKind(k) = mTempKind(i): k = k + 1
        End If
    Next
    mTempCount = k
    Emit "store ptr " & d & ", ptr " & dSlot & ", align 8"
    ' the array is locked, so where its elements are and how many is worked out once
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 48"
    v = NewTmp(): Emit v & " = load ptr, ptr " & p & ", align 8"
    Emit "store ptr " & v & ", ptr " & ix & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 24"
    v = NewTmp(): Emit v & " = load i64, ptr " & p & ", align 8"
    Emit "store i64 " & v & ", ptr " & es & ", align 8"
    v = RuntimeValue("ArrTotal", "i64 " & PtrToInt(d), "i64")
    Emit "store i64 " & v & ", ptr " & leftSlot & ", align 8"
    If aty = TY_NONE Then
        vtSlot = "%each.vt." & mTmp
        mAlloca.AppendLine "  " & vtSlot & " = alloca i32, align 4"
        v = NewTmp(): Emit v & " = load i16, ptr " & addr & ", align 8"
        p = NewTmp(): Emit p & " = zext i16 " & v & " to i32"
        v = NewTmp(): Emit v & " = sub i32 " & p & ", 8192"
        Emit "store i32 " & v & ", ptr " & vtSlot & ", align 4"
    Else
        ety = c.ElemType(aty)
    End If
    If lObj <> "" Then
        EmitBr lArr
        StartBlock lObj
        StartItems o, enumSlot, place
        StartBlock lArr
    End If
    If mEachFlag(e) <> "" Then Emit "store i32 1, ptr " & mEachFlag(e) & ", align 4"
    If mDbg And c.Edits Then
        DebugKeep mStmt, ix, "each.at." & DebugType(aty) & "." & DebugType(cty)
        DebugKeep mStmt, leftSlot, "each.left"
        DebugKeep mStmt, es, "each.size"
        DebugKeep mStmt, dSlot, "each.array"
        DebugKeep mStmt, vtSlot, "each.word"
        DebugKeep mStmt, place, "each.place"
        DebugKeepAll mStmt, mEachHeld(e), "each"
        DebugKeep mStmt, mEachFlag(e), "started"
    End If
    FreeTemps
    EndStatement
    ' the next element: the first time, and at the Next line
    BeginStatement
    mNextTarget(mStmt) = lExit
    CheckStarted mEachFlag(e)
    lNext = "s." & mStmt
    If Not LValueOf(m.A(Node), cslot, cty) Then Exit Sub
    If MayRef(m.A(Node)) Then cslot = RuntimeValue("VarTarget", "i64 " & PtrToInt(cslot), "ptr")
    If lObj <> "" Then
        o = NewTmp(): Emit o & " = load ptr, ptr " & place & ", align 8"
        z = NewTmp(): Emit z & " = icmp eq ptr " & o & ", null"
        lObj = NewLabel(): lArr = NewLabel()
        EmitTerm "br i1 " & z & ", label %" & lArr & ", label %" & lObj
        StartBlock lObj
        v = RuntimeValue("EachItem", "i64 " & PtrToInt(o) & ", i64 " & PtrToInt(cslot), "i32")
        z = NewTmp(): Emit z & " = icmp eq i32 " & v & ", 0"
        EmitTerm "br i1 " & z & ", label %" & lExit & ", label %" & lBody
        StartBlock lArr
    End If
    v = NewTmp(): Emit v & " = load i64, ptr " & leftSlot & ", align 8"
    lEnd = NewLabel(): b = NewLabel()
    z = NewTmp(): Emit z & " = icmp eq i64 " & v & ", 0"
    EmitTerm "br i1 " & z & ", label %" & lEnd & ", label %" & b
    StartBlock b
    p = NewTmp(): Emit p & " = sub i64 " & v & ", 1"
    Emit "store i64 " & p & ", ptr " & leftSlot & ", align 8"
    r = NewTmp(): Emit r & " = load ptr, ptr " & ix & ", align 8"
    If aty = TY_NONE Then
        v = NewTmp(): Emit v & " = load i64, ptr " & es & ", align 8"
    Else
        v = CStr(ElemSize(ety))
    End If
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & r & ", i64 " & v
    Emit "store ptr " & p & ", ptr " & ix & ", align 8"
    If cty = TY_VARIANT And Not c.IsFixStr(ety) Then
        info = "0"
        If aty = TY_NONE Then
            d = NewTmp(): Emit d & " = load ptr, ptr " & dSlot & ", align 8"
            p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 40"
            info = NewTmp(): Emit info & " = load i64, ptr " & p & ", align 8"
            vt = NewTmp(): Emit vt & " = load i32, ptr " & vtSlot & ", align 4"
        ElseIf ety = TY_VARIANT Then
            vt = "12"
        Else
            vt = CStr(c.VariantWord(ety))
            info = ElemInfo(ety)
        End If
        CheckStatus RuntimeCallRaw("VarEachLet", "i64 " & PtrToInt(cslot) & ", i64 " & PtrToInt(r) & ", i32 " & vt & ", i64 " & info, "")
        EmitBr lBody
        ' after the last element the variable is Empty
        StartBlock lEnd
        v = NewVariant(0, "0")
        CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(cslot) & ", i64 " & PtrToInt(v), "")
        EmitBr lExit
    Else
        If aty = TY_NONE Then
            Err1 Node, "the variable of this For Each must be a Variant (the array in a Variant can be of any type)"
        ElseIf cty <> ety And Not (c.IsFixStr(ety) And (cty = TY_STRING Or cty = TY_VARIANT)) Then
            If c.IsFixStr(ety) Then ety = TY_STRING
            Err1 Node, "the variable of this For Each must be " & AType(ety) & ", as the elements, or a Variant"
        End If
        If mProcFailed Then Exit Sub
        StoreEach r, ety, cslot, cty, Node
        FreeTemps
        EmitBr lBody
        ' after the last element the variable is what a new one is: 0, "", Nothing
        StartBlock lEnd
        StoreEach "", ety, cslot, cty, Node
        FreeTemps
        EmitBr lExit
    End If
    EndStatement
    GenEachBody Node, e, lBody, lNext, lExit
End Sub

' The object V (held by the statement) is asked for its enumerator, which goes into the slot Hold, and the place in it
' into the slot Place.
Private Sub StartItems(ByVal V As String, ByVal Hold As String, ByVal Place As String)
    Dim t As String
    NoteLate "#"
    AddRefValue V
    t = NewTempSlot(SK_OBJECT)
    Emit "store ptr " & V & ", ptr " & t & ", align 8"
    CheckStatus RuntimeCallRaw("EachOver", "i64 " & PtrToInt(V), Hold)
    Emit "store ptr " & RuntimeValue("EachPlace", "ptr " & Hold, "ptr") & ", ptr " & Place & ", align 8"
End Sub

Private Function NewEach(ByVal Node As Long) As Long
    Dim k As Long
    If mEachCount > UBound(mEachNode) Then
        k = mEachCount * 2
        ReDim Preserve mEachNode(0 To k): ReDim Preserve mEachHeld(0 To k): ReDim Preserve mEachSync(0 To k)
        ReDim Preserve mEachFirst(0 To k): ReDim Preserve mEachLast(0 To k): ReDim Preserve mEachFlag(0 To k)
    End If
    NewEach = mEachCount
    mEachCount = mEachCount + 1
    mEachNode(NewEach) = Node
    mEachHeld(NewEach) = ""
    mEachSync(NewEach) = ""
    mEachFlag(NewEach) = ""
    If m.Kind(Node) = ND_FOREACH Then mEachFlag(NewEach) = StartedFlag(Node)
End Function

' Asm ... End Asm (compiler/DESIGN.md "Asm"): one LLVM inline asm, whose operands are the addresses of the variables.
Private Sub GenAsm(ByVal Node As Long)
    Dim ln As Long, nm As Long, t As String, k As Long, slot As String, ty As Long, v As String, vty As Long, i As Long, lines As String
    Dim ops() As String, opTy() As Long, opReg() As Boolean, n As Long, all As String, regs As String, clob As String, r As String, args As String, cons As String
    Dim names() As String, opName() As String, cnt As Long, x As Long, reached As Long, need As Long, room As Long, base As String
    mHasAsm = True
    ReDim ops(0 To 7): ReDim opTy(0 To 7): ReDim opReg(0 To 7): ReDim opName(0 To 7)
    regs = "|" & m.Text(Node)
    reached = -1
    ln = m.A(Node)
    Do While ln <> 0
        t = m.Text(ln)
        lines = lines & " " & t
        cnt = 0
        nm = m.A(ln)
        Do While nm <> 0
            cnt = cnt + 1
            nm = m.NextNode(nm)
        Loop
        ReDim names(0 To cnt)
        nm = m.A(ln)
        For i = 0 To cnt - 1
            If AsmConst(nm, v) Then
                names(i) = v
                If mProcFailed Then Exit Sub
            Else
                For x = 0 To n - 1
                    If opName(x) = LCase$(m.Text(nm)) Then Exit For
                Next
                If x = n Then
                    If Not LValueOf(nm, slot, ty) Then
                        If Not mProcFailed Then Err1 nm, m.Text(nm) & " cannot be used in an Asm block"
                        Exit Sub
                    End If
                    If n > UBound(ops) Then ReDim Preserve ops(0 To n * 2): ReDim Preserve opTy(0 To n * 2): ReDim Preserve opReg(0 To n * 2): ReDim Preserve opName(0 To n * 2)
                    opName(n) = LCase$(m.Text(nm))
                    ops(n) = slot: opTy(n) = ty
                    opReg(n) = (Left$(slot, 1) <> "@" And Left$(slot, 2) <> "%""")       ' (a local is in the frame)
                    If Left$(slot, 2) = "@""" Then opReg(n) = Not AsmSymbol(slot)     ' (a name that the assembler would not read)
                    n = n + 1
                End If
                names(i) = ChrW$(1) & x & ChrW$(2)
            End If
            nm = m.NextNode(nm)
        Next
        For i = cnt - 1 To 0 Step -1
            k = InStr(t, ChrW$(1) & i & ChrW$(2))
            t = Left$(t, k - 1) & Replace(Replace(names(i), ChrW$(1), ChrW$(3)), ChrW$(2), ChrW$(4)) & Mid$(t, k + Len(ChrW$(1) & i & ChrW$(2)))
        Next
        t = AsmOperands(t, ops, opTy, opReg, ln)
        If mProcFailed Then Exit Sub
        ' an error in the line is then reported with its place in the source
        If m.NodeLine(ln) <> reached Then all = all & vbLf & "# " & m.NodeLine(ln) & " """ & m.FileName & """" & vbLf Else all = all & vbLf
        all = all & t
        reached = m.NodeLine(ln) + 1
        ln = m.NextNode(ln)
    Loop
    ' the registers that the block may change: what a call may, those after Uses, and every one that it names; SaveAll: also those
    ' that instructions change without naming them
    clob = "rax|rcx|rdx|r8|r9|r10|r11|xmm0|xmm1|xmm2|xmm3|xmm4|xmm5|"
    If c.TargetLinux Then clob = clob & "rsi|rdi|xmm6|xmm7|xmm8|xmm9|xmm10|xmm11|xmm12|xmm13|xmm14|xmm15|"
    If m.Flags(Node) = 1 Then regs = regs & "rbx|rsi|rdi|r12|r13|r14|r15|xmm6|xmm7|xmm8|xmm9|xmm10|xmm11|xmm12|xmm13|xmm14|xmm15|"
    AsmRegisters lines, regs
    regs = Mid$(regs, 2)
    Do While regs <> ""
        r = Left$(regs, InStr(regs, "|") - 1)
        regs = Mid$(regs, InStr(regs, "|") + 1)
        If r <> "rsp" And r <> "rbp" And Not (r Like "xmm*" And Val(Mid$(r, 4)) > 15) And InStr("|" & clob, "|" & r & "|") = 0 Then clob = clob & r & "|"
    Loop
    ' a variable whose address is only known while the program runs needs a register that the block leaves alone
    For i = 0 To n - 1
        If opReg(i) Then need = need + 1
    Next
    room = 7
    For i = 1 To 7
        If InStr("|" & clob, "|" & Choose(i, "rbx", "rsi", "rdi", "r12", "r13", "r14", "r15") & "|") > 0 Then room = room - 1
    Next
    ' none left (SaveAll: the code that the block calls may change every one): the addresses wait in the frame, and one register that the block
    ' does not name gets the address anew at each instruction that needs it
    If need > 0 And (need > room Or m.Flags(Node) = 1) Then
        names = Split("r15 r14 r13 r12 rbx rdi rsi r11 r10 r9 r8")
        r = "|"
        If m.Flags(Node) <> 1 Then r = r & m.Text(Node)
        AsmRegisters lines, r
        For i = 0 To UBound(names)
            If InStr(r, "|" & names(i) & "|") = 0 Then base = names(i): Exit For
        Next
        If base = "" Then
            Err1 Node, "this Asm block uses every register: a variable whose address is only known when the program runs (a ByRef parameter, a PerThread variable, a class's own, a module variable with an index) needs one of rbx, rsi, rdi and r8 to r15"
            Exit Sub
        End If
        all = AsmThroughFrame(all, opReg, n, base)
        If InStr("|" & clob, "|" & base & "|") = 0 Then clob = clob & base & "|"
        For i = 0 To n - 1
            If opReg(i) Then
                slot = NewPlainSlot()
                Emit "store ptr " & ops(i) & ", ptr " & slot & ", align 8"
                ops(i) = slot: opTy(i) = TY_LONGLONG: opReg(i) = False
            End If
        Next
    End If
    For i = 0 To n - 1
        If opReg(i) And Left$(ops(i), 1) = "@" Then
            r = NewTmp(): Emit r & " = call ptr asm """", ""=r,0""(ptr " & ops(i) & ")"
            ops(i) = r
        End If
        cons = cons & "*m,"
        If i > 0 Then args = args & ", "
        args = args & "ptr elementtype(" & IIfS(IsInline(opTy(i)), "i8", IrType(opTy(i))) & ") " & ops(i)
    Next
    cons = cons & "~{" & Replace(Left$(clob, Len(clob) - 1), "|", "},~{") & "},~{memory},~{dirflag},~{fpsr},~{flags}"
    all = Replace(Replace(Replace(all, "\", "\5C"), vbLf, "\0A"), """", "\22")
    Emit "call void asm sideeffect alignstack inteldialect """ & AsmBytes(all) & """, """ & cons & """(" & args & ")"
End Sub

' The lines of an Asm block with [Base] for each variable of OpReg, after an instruction that takes its address from the frame into Base. (It
' changes no flags. It stands on the same line, behind the label, so that the assembler's messages keep their lines.)
Private Function AsmThroughFrame(ByVal Lines As String, ByRef OpReg() As Boolean, ByVal Count As Long, ByVal Base As String) As String
    Dim l() As String, k As Long, i As Long, p As Long, mark As String
    l = Split(Lines, vbLf)
    For k = 0 To UBound(l)
        If Left$(l(k), 2) <> "# " Then
            For i = 0 To Count - 1
                mark = "${" & i & "}"
                If OpReg(i) Then
                    If InStr(l(k), mark) > 0 Then
                        p = 0
                        If Left$(l(k), 6) = ".Lube_" Then p = InStr(l(k), "}:") + 1
                        l(k) = Left$(l(k), p) & " mov " & Base & ", qword ptr " & mark & "; " & Replace(Mid$(l(k), p + 1), mark, "[" & Base & "]")
                        Exit For
                    End If
                End If
            Next
        End If
    Next
    AsmThroughFrame = Join(l, vbLf)
End Function

' The characters that LLVM's text needs as UTF-8 bytes (a file's name).
Private Function AsmBytes(ByVal Text As String) As String
    Dim k As Long, a As Long, start As Long
    start = 1
    For k = 1 To Len(Text)
        a = AscW(Mid$(Text, k, 1)) And &HFFFF&
        If a > 127 Then
            AsmBytes = AsmBytes & Mid$(Text, start, k - start) & "?"
            start = k + 1
        End If
    Next
    AsmBytes = AsmBytes & Mid$(Text, start)
End Function

' Name in an instruction is a constant: Value is its number.
Private Function AsmConst(ByVal Node As Long, ByRef Value As String) As Boolean
    Dim ty As Long
    If Not ConstValue(m, Node, Value, ty, 0) Then Exit Function
    AsmConst = True
    If Not IsInt(ty) Then Err1 Node, m.Text(Node) & " is no whole number: an Asm block takes only constants that are"
End Function

' The variables of one line, ChrW(3) number ChrW(4), as LLVM's operands: with the size of the variable, unless the line gives one,
' and with whatever else is in the brackets around it after it: [Name + rax] is dword ptr $0[rax].
Private Function AsmOperands(ByVal T As String, ByRef Ops() As String, ByRef OpTy() As Long, ByRef OpReg() As Boolean, ByVal Node As Long) As String
    Dim a As Long, b As Long, q As Long, e As Long, i As Long, inner As String, mark As String, sized As Boolean, before As String, pre As String, idx As String
    sized = InStr(T, " ptr ") > 0 Or Left$(T, 4) = "lea " Or InStr(T, " lea ") > 0
    Do
        a = InStr(T, ChrW$(3))
        If a = 0 Then Exit Do
        b = InStr(a, T, ChrW$(4))
        i = CLng(Mid$(T, a + 1, b - a - 1))
        mark = Mid$(T, a, b - a + 1)
        idx = ""
        ' inside brackets?
        q = InStrRev(T, "[", a)
        If q > 0 Then If InStr(Mid$(T, q, a - q), "]") > 0 Then q = 0
        If q > 0 Then
            e = InStr(b, T, "]")
            If e = 0 Then Err1 Node, "a [ has no closing ]": Exit Function
            inner = Mid$(T, q + 1, e - q - 1)
            before = RTrim$(Left$(inner, a - q - 1))
            inner = LTrim$(Mid$(inner, b - q + 1))
            If InStr(inner, ChrW$(3)) > 0 Then Err1 Node, "only one variable can be in an address": Exit Function
            If Right$(before, 1) = "+" Then before = RTrim$(Left$(before, Len(before) - 1)) Else If before <> "" Then Err1 Node, "a variable's place can only be added to in an address": Exit Function
            If Left$(inner, 1) = "+" And before = "" Then inner = LTrim$(Mid$(inner, 2))
            If inner <> "" And InStr("+-", Left$(inner, 1)) = 0 And before <> "" Then Err1 Node, "a variable's place can only be added to in an address": Exit Function
            If InStr("*/", Left$(inner & " ", 1)) > 0 Then Err1 Node, "a variable's place can only be added to in an address": Exit Function
            idx = before & inner
            If idx <> "" Then idx = "[" & idx & "]"
            a = q
            b = e
        End If
        If idx <> "" Or Left$(LTrim$(Mid$(T, b + 1)), 1) = "[" Then
            If Left$(Ops(i), 1) = "@" Then OpReg(i) = True
        End If
        pre = ""
        If Not sized Then
            Select Case OpTy(i)
            Case TY_BYTE: pre = "byte ptr "
            Case TY_BOOLEAN, TY_INTEGER: pre = "word ptr "
            Case TY_LONG, TY_SINGLE: pre = "dword ptr "
            Case Else: If IrType(OpTy(i)) <> "i128" And Not IsInline(OpTy(i)) Then pre = "qword ptr "
            End Select
        End If
        T = Left$(T, a - 1) & pre & "${" & i & "}" & idx & Mid$(T, b + 1)
    Loop
    AsmOperands = T
End Function

' Adds the registers that Text names to List ("|rbx|...").
Private Sub AsmRegisters(ByVal Text As String, ByRef List As String)
    Dim k As Long, j As Long, c As String, r As String
    Text = LCase$(Text) & " "
    For k = 1 To Len(Text)
        c = Mid$(Text, k, 1)
        If (c >= "a" And c <= "z") Or (c >= "0" And c <= "9") Or c = "_" Then
            If j = 0 Then j = k
        ElseIf j > 0 Then
            r = AsmRegister(Mid$(Text, j, k - j))
            If Mid$(Text, j, k - j) = "cpuid" Then r = "rbx"          ' (it changes ebx without naming it)
            If r <> "" Then If InStr(List, "|" & r & "|") = 0 Then List = List & r & "|"
            j = 0
        End If
    Next
End Sub

' SyncLock object ... End SyncLock (compiler/DESIGN.md "SyncLock"). The object is held, locked, in a slot of its own, which
' every way out of the block empties as it does those of a For Each. While a handler outside the block runs for an error
' inside it, the object is in the second slot, not locked; Resume and Resume Next lock it again.
Private Sub GenSyncLock(ByVal Node As Long)
    Dim e As Long, v As String, ty As Long, ts As String, held As String, parked As String, z As String, savePath As String, after As String, outer As Long
    e = NewEach(Node)
    after = NewLabel()
    BeginStatement
    mNextTarget(mStmt) = after          ' an object that gives an error: the block does not run without its lock
    held = NewProcSlot(SK_SYNC)
    parked = NewProcSlot(SK_OBJECT)
    mEachHeld(e) = SK_SYNC & ":" & held & "|" & SK_OBJECT & ":" & parked & "|"
    mEachSync(e) = held & "|" & parked
    LetGoEach e
    v = Eval(m.A(Node), ty, ts)
    If mProcFailed Then Exit Sub
    If ty = TY_VARIANT Then
        CheckStatus RuntimeCallRaw("SyncTarget", "i64 " & PtrToInt(v), parked)
        v = NewTmp(): Emit v & " = load ptr, ptr " & parked & ", align 8"
    ElseIf c.IsClassType(ty) Then
        If ts <> "" Then
            Emit "store ptr null, ptr " & ts & ", align 8"
        Else
            AddRefValue v
        End If
        Emit "store ptr " & v & ", ptr " & parked & ", align 8"
        z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
        RaiseIf z, 91
    Else
        Err1 m.A(Node), "SyncLock needs an object, not " & AType(ty)
        Exit Sub
    End If
    CheckStatus RuntimeCallRaw("SyncEnter", "i64 " & PtrToInt(v), "")
    Emit "store ptr " & v & ", ptr " & held & ", align 8"
    Emit "store ptr null, ptr " & parked & ", align 8"
    DebugKeep mStmt, held, "sync.held"
    DebugKeep mStmt, parked, "sync.parked"
    FreeTemps
    EndStatement
    mEachFirst(e) = mStmtCount + 1
    savePath = mWithPath
    mWithPath = mWithPath & Node & "."
    outer = DebugInto(2)
    GenBlock m.B(Node)
    mWithPath = savePath
    If mProcFailed Then Exit Sub
    ' End SyncLock
    DebugAt m.Text3(Node)
    BeginStatement
    LetGoEach e
    EndStatement
    mDbgBlock = outer
    mEachLast(e) = mStmtCount
    StartBlock after
End Sub

' A handler at Label is outside a SyncLock block of the procedure.
Private Function LeavesSync(ByVal Label As String) As Boolean
    Dim i As Long
    For i = 0 To mEachCount - 1
        If mEachSync(i) <> "" And InStr(LabelPath(Label), "." & mEachNode(i) & ".") = 0 Then LeavesSync = True: Exit Function
    Next
End Function

' On the way to the handler at Label: every SyncLock block that the error leaves gives its lock back. (With GoSub a block may still
' be running further up: only the one with the statement of the error is left.)
Private Sub ParkSyncs(ByVal Label As String)
    Dim i As Long, a As String, z As String, yes As String, no As String, held As String, parked As String, l2 As String
    For i = mEachCount - 1 To 0 Step -1
        If mEachSync(i) <> "" And InStr(LabelPath(Label), "." & mEachNode(i) & ".") = 0 Then
            held = Left$(mEachSync(i), InStr(mEachSync(i), "|") - 1)
            parked = Mid$(mEachSync(i), InStr(mEachSync(i), "|") + 1)
            yes = NewLabel(): no = NewLabel()
            If mHasGoSub Then
                l2 = NewLabel()
                a = NewTmp(): Emit a & " = load i32, ptr %errstmt, align 4"
                z = NewTmp(): Emit z & " = sub i32 " & a & ", " & mEachFirst(i)
                a = NewTmp(): Emit a & " = icmp ugt i32 " & z & ", " & (mEachLast(i) - mEachFirst(i))
                EmitTerm "br i1 " & a & ", label %" & no & ", label %" & l2
                StartBlock l2
            End If
            a = NewTmp(): Emit a & " = load ptr, ptr " & held & ", align 8"
            z = NewTmp(): Emit z & " = icmp eq ptr " & a & ", null"
            EmitTerm "br i1 " & z & ", label %" & no & ", label %" & yes
            StartBlock yes
            RuntimeCallNoCheck "SyncLeave", "i64 " & PtrToInt(a)
            Emit "store ptr " & a & ", ptr " & parked & ", align 8"
            Emit "store ptr null, ptr " & held & ", align 8"
            StartBlock no
        End If
    Next
End Sub

' Resume and Resume Next go back into the blocks that ParkSyncs left.
Private Sub RelockSyncs()
    Dim i As Long, a As String, z As String, yes As String, no As String, held As String, parked As String
    For i = 0 To mEachCount - 1
        If mEachSync(i) <> "" Then
            held = Left$(mEachSync(i), InStr(mEachSync(i), "|") - 1)
            parked = Mid$(mEachSync(i), InStr(mEachSync(i), "|") + 1)
            yes = NewLabel(): no = NewLabel()
            a = NewTmp(): Emit a & " = load ptr, ptr " & parked & ", align 8"
            z = NewTmp(): Emit z & " = icmp eq ptr " & a & ", null"
            EmitTerm "br i1 " & z & ", label %" & no & ", label %" & yes
            StartBlock yes
            RuntimeCallNoCheck "SyncEnter", "i64 " & PtrToInt(a)
            Emit "store ptr " & a & ", ptr " & held & ", align 8"
            Emit "store ptr null, ptr " & parked & ", align 8"
            StartBlock no
        End If
    Next
End Sub

' The statements of the For Each loop, its end, and letting go what an earlier run of it still holds.
Private Sub GenEachBody(ByVal Node As Long, ByVal E As Long, ByVal lBody As String, ByVal lNext As String, ByVal lExit As String)
    Dim savePath As String, r As String
    StartBlock lBody
    PushExit mExitFor, mExitForCount, lExit & "|" & mWithPath & Node & "."
    savePath = mWithPath
    mWithPath = mWithPath & Node & "."
    GenBlock m.E(Node)
    mWithPath = savePath
    mExitForCount = mExitForCount - 1
    If mProcFailed Then Exit Sub
    ' the Next line: where Resume Next goes after an error in the last statement
    DebugAt m.Text3(Node)
    BeginStatement
    mNextTarget(mStmt) = lExit
    EmitBr lNext
    EndStatement
    StartBlock lExit
    LetGoEach E
    r = NewLabel()
    EmitBr r
    StartBlock "efree." & Node
    LetGoEach E
    EmitBr "eset." & Node
    StartBlock r
End Sub

' For Each over a Collection (Collections.bas) or another object with an enumerator: V is the object, of type Ty (in the temporary Ts, or borrowed); the loop
' variable is at CSlot, of type CTy. The loop holds an enumerator, which holds the Collection.
Private Sub GenEachItem(ByVal Node As Long, ByVal E As Long, ByVal V As String, ByVal Ty As Long, ByVal Ts As String, _
    ByVal CSlot As String, ByVal CTy As Long, ByVal lBody As String, ByVal lExit As String)
    Dim isColl As Boolean, hold As String, lNext As String, lEnd As String, b As String, z As String, n As String, item As String
    Dim o As String, h As String, old As String, place As String
    If c.IsClassType(Ty) Then
        If c.Module(Ty - TY_CLASS).IsLibrary Then isColl = (c.Module(Ty - TY_CLASS).ModuleName = "Collection")
    End If
    If MayBeFar(Ty) Then isColl = False
    If Ty = TY_NOTHING Then Err1 m.B(Node), "Nothing has no items": Exit Sub
    If Ty <> ObjectType() Then
        If c.ClassEnum(DefaultOwner(Ty - TY_CLASS)) = "" And Not c.ClassImplemented(Ty - TY_CLASS) Then
            Err1 m.B(Node), "For Each over " & AType(Ty) & " needs a member that gives its enumerator (Attribute VB_UserMemId = -4)"
            Exit Sub
        End If
    End If
    If CTy <> TY_VARIANT And Not c.IsClassType(CTy) Then
        Err1 Node, "the variable of a For Each over a Collection or another object must be a Variant or an object variable (as VB6)"
        Exit Sub
    End If
    If Ts = "" Then
        AddRefValue V
        Ts = NewTempSlot(SK_OBJECT)
        Emit "store ptr " & V & ", ptr " & Ts & ", align 8"
    End If
    hold = NewProcSlot(SK_OBJECT)
    mEachHeld(E) = mEachHeld(E) & SK_OBJECT & ":" & hold & "|"
    place = NewPlainSlot()
    If isColl Then
        CheckStatus RuntimeCallRaw("EachStart", "ptr " & Ts, hold)
        Emit "store ptr " & RuntimeValue("EachPlace", "ptr " & hold, "ptr") & ", ptr " & place & ", align 8"
    Else
        StartItems V, hold, place
    End If
    If mEachFlag(E) <> "" Then Emit "store i32 1, ptr " & mEachFlag(E) & ", align 4"
    If mDbg And c.Edits Then
        DebugKeep mStmt, place, "item.place." & DebugType(CTy)
        DebugKeepAll mStmt, mEachHeld(E), "item"
        DebugKeep mStmt, mEachFlag(E), "started"
    End If
    FreeTemps
    EndStatement
    ' the next item: the first time, and at the Next line
    BeginStatement
    mNextTarget(mStmt) = lExit
    CheckStarted mEachFlag(E)
    lNext = "s." & mStmt
    If Not LValueOf(m.A(Node), CSlot, CTy) Then Exit Sub
    If MayRef(m.A(Node)) Then CSlot = RuntimeValue("VarTarget", "i64 " & PtrToInt(CSlot), "ptr")
    lEnd = NewLabel(): b = NewLabel()
    o = NewTmp(): Emit o & " = load i64, ptr " & place & ", align 8"
    If CTy = TY_VARIANT Then
        n = RuntimeValue("EachItem", "i64 " & o & ", i64 " & PtrToInt(CSlot), "i32")
    Else
        item = NewVariant(0, "0")
        n = RuntimeValue("EachNext", "i64 " & o & ", i64 " & PtrToInt(item), "i32")
    End If
    z = NewTmp(): Emit z & " = icmp eq i32 " & n & ", 0"
    EmitTerm "br i1 " & z & ", label %" & lEnd & ", label %" & b
    StartBlock b
    If CTy <> TY_VARIANT Then
        o = HeldObject(item, TY_VARIANT, "", CTy, Node, h)
        Emit "store ptr null, ptr " & h & ", align 8"
        old = NewTmp(): Emit old & " = load ptr, ptr " & CSlot & ", align 8"
        Emit "store ptr " & o & ", ptr " & CSlot & ", align 8"
        ReleaseValue old
    End If
    FreeTemps
    EmitBr lBody
    ' after the last item the variable is Empty or Nothing
    StartBlock lEnd
    If CTy <> TY_VARIANT Then StoreEach "", CTy, CSlot, CTy, Node
    FreeTemps
    EmitBr lExit
    EndStatement
    GenEachBody Node, E, lBody, lNext, lExit
End Sub

' The For Each variable at Slot (type Ty) becomes the element at Addr (type ETy), or with no Addr what a new variable is.
Private Sub StoreEach(ByVal Addr As String, ByVal ETy As Long, ByVal Slot As String, ByVal Ty As Long, ByVal Node As Long)
    Dim v As String, ts As String, old As String
    If c.IsUdtType(Ty) Then
        If Addr = "" Then
            v = NewTempSlot(SK_UDT + (Ty - TY_UDT))
            UdtInto "UdtMove", Slot, v, Ty
        Else
            UdtInto "UdtAssign", Slot, Addr, Ty
        End If
        Exit Sub
    End If
    If c.IsFixStr(ETy) Then
        If Addr <> "" Then v = FixedValue(Addr, ETy, ts)
        ETy = TY_STRING
    ElseIf Addr <> "" Then
        v = NewTmp(): Emit v & " = load " & IrType(ETy) & ", ptr " & Addr & ", align " & AlignOf(ETy)
    End If
    If Ty = TY_VARIANT Then
        If Addr = "" Then v = NewVariant(0, "0") Else v = HoldVariant(v, ETy, ts, Node)
        CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(Slot) & ", i64 " & PtrToInt(v), "")
    ElseIf Ty = TY_STRING Then
        If Addr = "" Then v = StringConst("")
        StoreString v, TY_STRING, ts, Slot, Node
    ElseIf IsObj(Ty) Then
        If Addr = "" Then v = "null" Else AddRefValue v
        old = NewTmp(): Emit old & " = load ptr, ptr " & Slot & ", align 8"
        Emit "store ptr " & v & ", ptr " & Slot & ", align 8"
        ReleaseValue old
    Else
        If Addr = "" Then v = ZeroOf(Ty)
        Emit "store " & IrType(Ty) & " " & v & ", ptr " & Slot & ", align " & AlignOf(Ty)
    End If
End Sub

' What For Each number E holds is let go (each slot is cleared, so a second time does nothing).
Private Sub LetGoEach(ByVal E As Long)
    Dim parts() As String, i As Long
    If mEachFlag(E) <> "" Then Emit "store i32 0, ptr " & mEachFlag(E) & ", align 4"
    parts = Split(mEachHeld(E), "|")
    For i = 0 To UBound(parts)
        If parts(i) <> "" Then FreeSlot Mid$(parts(i), InStr(parts(i), ":") + 1), CLng(Left$(parts(i), InStr(parts(i), ":") - 1))
    Next
End Sub

' Going from here to a place inside the blocks Path leaves a For Each.
Private Function LeavesPath(ByVal Path As String) As Boolean
    Dim i As Long
    For i = 0 To mEachCount - 1
        If InStr(mWithPath, "." & mEachNode(i) & ".") > 0 And InStr(Path, "." & mEachNode(i) & ".") = 0 Then LeavesPath = True: Exit Function
    Next
End Function

Private Sub LeavePath(ByVal Path As String)
    Dim i As Long
    For i = mEachCount - 1 To 0 Step -1
        If InStr(mWithPath, "." & mEachNode(i) & ".") > 0 And InStr(Path, "." & mEachNode(i) & ".") = 0 Then LetGoEach i
    Next
End Sub

' The same for a GoTo to the label Name. A For Each that another jump comes back into keeps what it holds, until it is run again
' or the procedure ends.
Private Function LeavesEach(ByVal Name As String) As Boolean
    LeavesEach = LeavesPath(LabelPath(Name))
End Function

Private Sub LeaveEach(ByVal Name As String)
    Dim i As Long, path As String
    path = LabelPath(Name)
    For i = mEachCount - 1 To 0 Step -1
        If InStr(mWithPath, "." & mEachNode(i) & ".") > 0 And InStr(path, "." & mEachNode(i) & ".") = 0 Then
            If mEachSync(i) <> "" Or Not IsEntered(mEachNode(i)) Then LetGoEach i
        End If
    Next
End Sub

' Resume label: every For Each the label is not in has been left (by the error), and lets go what it holds (LeaveEach). Not in a
' procedure with GoSub: there one may still be running, further up.
Private Sub GenResumeLabels()
    Dim parts() As String, i As Long, k As Long, path As String
    parts = Split(mResumeLabels, "|")
    For i = 0 To UBound(parts)
        If parts(i) <> "" Then
            path = LabelPath(parts(i))
            StartBlock "r" & LabelBlock(parts(i))
            If Not mHasGoSub Then
                For k = 0 To mEachCount - 1
                    If InStr(path, "." & mEachNode(k) & ".") = 0 Then If mEachSync(k) <> "" Or Not IsEntered(mEachNode(k)) Then LetGoEach k
                Next
            Else
                For k = 0 To mEachCount - 1
                    ' (a SyncLock block that ParkSyncs left)
                    If mEachSync(k) <> "" And InStr(path, "." & mEachNode(k) & ".") = 0 Then FreeSlot Mid$(mEachSync(k), InStr(mEachSync(k), "|") + 1), SK_OBJECT
                Next
            End If
            EmitBr LabelBlock(parts(i))
        End If
    Next
End Sub

' GoSub label: the number of this GoSub goes on the call's list of return points, then on at the label.
' Return comes back to the block gr.<number>, the end of this statement.
Private Sub GenGoSub(ByVal Node As Long)
    Dim s As String
    If InStr(mUserLabels, "|" & LCase$(m.Text(Node)) & "|") = 0 Then
        Err1 Node, "the label " & m.Text(Node) & " is not in this procedure": Exit Sub
    End If
    If IntoWith(m.Text(Node)) Then
        Err1 Node, "this GoSub jumps into a With, SyncLock, For or For Each block from outside it, where it is not set; jump to its first line instead"
        Exit Sub
    End If
    NeedGoSubList
    mGoSubCount = mGoSubCount + 1
    If mDbg And c.Edits Then mDbgNames = mDbgNames & "  ;site " & mGoSubCount & "|" & mStmt & vbLf
    s = RuntimeCallRaw("GoSubPush", "ptr " & mGoSubList & ", i32 " & mGoSubCount, "")
    CheckStatus s
    EmitBr LabelBlock(m.Text(Node))
    StartBlock "gr." & mGoSubCount
End Sub

' On expression GoTo|GoSub labels: the value as an Integer (as VB6: error 6 when it does not fit),
' error 5 below 0 or above 255, then the label of that number; 0 or a number past the last label goes
' on with the next statement. On ... GoSub is one GoSub (its Return comes back after the statement)
' whichever label it takes.
Private Sub GenOnGoTo(ByVal Node As Long)
    Dim v As String, vty As Long, ts As String, iv As String, c1 As String, c2 As String, bad As String
    Dim g As Long, k As Long, sw As String, cont As String, site As Long, s As String, isSub As Boolean
    isSub = (m.Flags(Node) And 1) <> 0
    g = m.B(Node)
    Do While g <> 0
        If InStr(mUserLabels, "|" & LCase$(m.Text(g)) & "|") = 0 Then
            Err1 g, "the label " & m.Text(g) & " is not in this procedure": Exit Sub
        End If
        If IntoWith(m.Text(g)) Then
            If isSub Then s = "GoSub" Else s = "GoTo"
            Err1 g, "this On ... " & s & " jumps into a With, SyncLock, For or For Each block from outside it, where it is not set; jump to its first line instead"
            Exit Sub
        End If
        g = m.NextNode(g)
    Loop
    v = Eval(m.A(Node), vty, ts)
    If mProcFailed Then Exit Sub
    iv = Convert(v, vty, TY_INTEGER, m.A(Node))
    If mProcFailed Then Exit Sub
    c1 = NewTmp(): Emit c1 & " = icmp slt i16 " & iv & ", 0"
    c2 = NewTmp(): Emit c2 & " = icmp sgt i16 " & iv & ", 255"
    bad = NewTmp(): Emit bad & " = or i1 " & c1 & ", " & c2
    RaiseIf bad, 5
    FreeTemps
    If isSub Then
        NeedGoSubList
        mGoSubCount = mGoSubCount + 1
        site = mGoSubCount
        If mDbg And c.Edits Then mDbgNames = mDbgNames & "  ;site " & site & "|" & mStmt & vbLf
        cont = "gr." & site
    Else
        cont = NewLabel()
    End If
    sw = "switch i16 " & iv & ", label %" & cont & " ["
    k = 0
    g = m.B(Node)
    Do While g <> 0
        k = k + 1
        If isSub Then
            sw = sw & " i16 " & k & ", label %og." & site & "." & k
        ElseIf LeavesEach(m.Text(g)) Then
            sw = sw & " i16 " & k & ", label %" & cont & "." & k
        Else
            sw = sw & " i16 " & k & ", label %" & LabelBlock(m.Text(g))
        End If
        g = m.NextNode(g)
    Loop
    EmitTerm sw & " ]"
    If isSub Then
        k = 0
        g = m.B(Node)
        Do While g <> 0
            k = k + 1
            StartBlock "og." & site & "." & k
            s = RuntimeCallRaw("GoSubPush", "ptr " & mGoSubList & ", i32 " & site, "")
            CheckStatus s
            EmitBr LabelBlock(m.Text(g))
            g = m.NextNode(g)
        Loop
    Else
        ' a GoTo out of a For Each lets its array go first
        k = 0
        g = m.B(Node)
        Do While g <> 0
            k = k + 1
            If LeavesEach(m.Text(g)) Then
                StartBlock cont & "." & k
                LeaveEach m.Text(g)
                EmitBr LabelBlock(m.Text(g))
            End If
            g = m.NextNode(g)
        Loop
    End If
    StartBlock cont
End Sub

' Return: back to the newest GoSub (error 3 when there is none), through the procedure's dispatch.
Private Sub GenReturn(ByVal Node As Long)
    Dim s As String
    NeedGoSubList
    s = RuntimeCallRaw("GoSubPop", "ptr " & mGoSubList, mGoSubSite)
    CheckStatus s
    EmitBr "gosub.return"
End Sub

' The slots of the GoSub return points and of the number Return goes back to, made once per procedure.
Private Sub NeedGoSubList()
    If mGoSubList <> "" Then Exit Sub
    mTempSlots = mTempSlots + 1
    mGoSubList = "%ts." & mTempSlots
    mAlloca.AppendLine "  " & mGoSubList & " = alloca ptr, align 8"
    mInit.AppendLine "  store ptr null, ptr " & mGoSubList & ", align 8"
    If mTempSlots > UBound(mSlotKind) Then ReDim Preserve mSlotKind(0 To mTempSlots * 2)
    mSlotKind(mTempSlots) = SK_GOSUB
    mGoSubSite = "%gosub.site"
    mAlloca.AppendLine "  " & mGoSubSite & " = alloca i32, align 4"
    mInit.AppendLine "  store i32 0, ptr " & mGoSubSite & ", align 4"
End Sub

' Every Return of the procedure ends here: on at the GoSub whose number it took from the list.
Private Sub GenReturnDispatch()
    Dim i As Long, v As String, sw As String
    mBody.AppendLine "gosub.return:"
    mOpen = True
    v = NewTmp()
    Emit v & " = load i32, ptr " & mGoSubSite & ", align 4"
    sw = "switch i32 " & v & ", label %gosub.none ["
    For i = 1 To mGoSubCount
        sw = sw & " i32 " & i & ", label %gr." & i
    Next
    EmitTerm sw & " ]"
    ' a Return with no GoSub in the procedure: GoSubPop has raised error 3 already
    mBody.AppendLine "gosub.none:"
    mOpen = True
    EmitTerm "unreachable"
End Sub

' A slot of the procedure for a pointer that is not freed (null at first).
Private Function NewPlainSlot() As String
    mTempSlots = mTempSlots + 1
    NewPlainSlot = "%ts." & mTempSlots
    mAlloca.AppendLine "  " & NewPlainSlot & " = alloca ptr, align 8"
    mInit.AppendLine "  store ptr null, ptr " & NewPlainSlot & ", align 8"
    If mTempSlots > UBound(mSlotKind) Then ReDim Preserve mSlotKind(0 To mTempSlots * 2)
    mSlotKind(mTempSlots) = SK_PLAIN
End Function

' A slot of the procedure of kind Kind that no statement frees: it is freed when the procedure ends.
Private Function NewProcSlot(ByVal Kind As Long) As String
    NewProcSlot = NewTempSlot(Kind)
    mTempCount = mTempCount - 1
End Function

' Starts statement number k: its own block (Resume comes back here), and its number for the dispatch.
Private Sub BeginStatement()
    mStmtCount = mStmtCount + 1
    mStmt = mStmtCount
    If mStmt > UBound(mNextTarget) Then ReDim Preserve mNextTarget(0 To mStmt * 2)
    mNextTarget(mStmt) = ""
    StartBlock "s." & mStmt
    If mHasHandler Then Emit "store i32 " & mStmt & ", ptr %curstmt, align 4"
    mStmtErr = "se." & mStmt
    mStmtLine = mLine
    mTempCount = 0
    ReDim mTemps(0 To 7): ReDim mTempKind(0 To 7)
    mChosenCount = 0
    If mDbg Then DebugLook
End Sub

' Frees the statement's temporaries on its normal path (call before the statement's last jump).
' Locked arrays are unlocked first: freeing an object may run a Class_Terminate that changes them.
Private Sub FreeTemps()
    Dim i As Long
    For i = 0 To mTempCount - 1
        If mTempKind(i) = SK_LOCK Then FreeSlot mTemps(i), SK_LOCK
    Next
    For i = 0 To mTempCount - 1
        If mTempKind(i) <> SK_LOCK And mTempKind(i) <> SK_UNLOCKED Then FreeSlot mTemps(i), mTempKind(i)
    Next
End Sub

' After a call: the arrays whose elements it was given are free again, as in VB6, not only at the end of the statement: what the call gives may be an
' argument of another one that changes such an array. Mark: the number of temporaries before its arguments.
Private Sub ReleaseLocks(ByVal Mark As Long)
    Dim i As Long
    For i = Mark To mTempCount - 1
        If mTempKind(i) = SK_LOCK Then FreeSlot mTemps(i), SK_LOCK: mTempKind(i) = SK_UNLOCKED
    Next
End Sub

' Writes the statement's error block: free its temporaries, then on to the dispatch.
Private Sub EndStatement()
    Dim saveOpen As Boolean, i As Long, v As String
    saveOpen = mOpen
    Dim cont As String
    If mOpen Then
        cont = NewLabel()
        EmitBr cont
    End If
    mBody.AppendLine mStmtErr & ":"
    mOpen = True
    If AnyObjTemp() Then
        ' End: no Class_Terminate may run
        Dim st As String, isEnd As String, go As String
        st = NewTmp(): Emit st & " = load i32, ptr %status, align 4"
        isEnd = NewTmp(): Emit isEnd & " = icmp eq i32 " & st & ", 2"
        go = NewLabel()
        EmitTerm "br i1 " & isEnd & ", label %endnow, label %" & go
        StartBlock go
    End If
    For i = 0 To mTempCount - 1
        If mTempKind(i) = SK_UNLOCKED Then FreeSlot mTemps(i), SK_LOCK
    Next
    FreeTemps
    If mHasHandler And mHasLines Then SetErl mStmtLine
    If mDbg Then
        EmitBr "dbg.fault"
    ElseIf mHasHandler Then
        EmitBr "onerror"
    Else
        EmitBr "fail"
    End If
    If saveOpen Then
        mBody.AppendLine cont & ":"
        mOpen = True
    End If
End Sub

' Erl of the error that is on its way: the thread block's TB_ERL (Runtime.bas).
Private Sub SetErl(ByVal LineNumber As String)
    Dim p As String
    p = NewTmp()
    Emit p & " = getelementptr i8, ptr %tb, i64 44"
    Emit "store i32 " & LineNumber & ", ptr " & p & ", align 4"
End Sub

Private Function AnyObjTemp() As Boolean
    Dim i As Long
    For i = 0 To mTempCount - 1
        If mTempKind(i) <> SK_STRING Then AnyObjTemp = True: Exit Function
    Next
End Function

' A new temporary slot of the current statement, of kind SK_*: a pointer to a String, an object or an
' array (null at first), or the zeroed storage of a user-defined type (SK_UDT + its index).
Private Function NewTempSlot(Optional ByVal Kind As Long = SK_STRING) As String
    mTempSlots = mTempSlots + 1
    NewTempSlot = "%ts." & mTempSlots
    If Kind >= SK_UDT Then
        AllocUdt "%ts." & mTempSlots, TY_UDT + (Kind - SK_UDT)
    ElseIf Kind = SK_VARIANT Then
        AllocUdt "%ts." & mTempSlots, TY_VARIANT
    Else
        mAlloca.AppendLine "  %ts." & mTempSlots & " = alloca ptr, align 8"
        mInit.AppendLine "  store ptr null, ptr %ts." & mTempSlots & ", align 8"
    End If
    If mTempSlots > UBound(mSlotKind) Then ReDim Preserve mSlotKind(0 To mTempSlots * 2)
    mSlotKind(mTempSlots) = Kind
    If mTempCount > UBound(mTemps) Then
        ReDim Preserve mTemps(0 To mTempCount * 2): ReDim Preserve mTempKind(0 To mTempCount * 2)
    End If
    mTemps(mTempCount) = NewTempSlot
    mTempKind(mTempCount) = Kind
    mTempCount = mTempCount + 1
End Function

' After a call: a status other than 0 goes to the statement's error block.
Private Sub CheckStatus(ByVal Status As String)
    Dim ok As String, bad As String
    If c.Bare Then Exit Sub                 ' (an error does not come back: BareFail)
    ok = NewLabel(): bad = NewLabel()
    Emit NewTmp() & " = icmp ne i32 " & Status & ", 0"
    EmitTerm "br i1 %t" & mTmp & ", label %" & bad & ", label %" & ok
    StartBlock bad
    Emit "store i32 " & Status & ", ptr %status, align 4"
    EmitBr mStmtErr
    StartBlock ok
End Sub

' Raises run-time error Number when Cond (an i1) is true.
Private Sub RaiseIf(ByVal Cond As String, ByVal Number As Long)
    Dim ok As String, bad As String, s As String
    ok = NewLabel(): bad = NewLabel()
    EmitTerm "br i1 " & Cond & ", label %" & bad & ", label %" & ok
    StartBlock bad
    If c.Bare Then BareFail CStr(Number): StartBlock ok: Exit Sub
    s = RuntimeCallRaw("RaiseNumber", "i32 " & Number, "")
    Emit "store i32 " & s & ", ptr %status, align 4"
    EmitBr mStmtErr
    StartBlock ok
End Sub

Private Sub GenStatement(ByVal Node As Long)
    mAtNode = Node
    AddDefaults Node
    If mDbg Then
        DebugPlace Node
        mDbgStop = (m.Kind(Node) <> ND_DIM And m.Kind(Node) <> ND_LABEL)
    End If
    Select Case m.Kind(Node)
    Case ND_DIM
        GenDim Node
    Case ND_LABEL
        StartBlock LabelBlock(m.Text(Node))
        If IsLineNumber(m.Text(Node)) Then mLine = m.Text(Node)
        If mDbg And c.Edits Then mDbgNames = mDbgNames & "  ;label " & DebugOwnLine(m.NodeLine(Node)) & vbLf
    Case ND_ASSIGN
        BeginStatement
        GenAssign Node
        FreeTemps
        EndStatement
    Case ND_CALL
        BeginStatement
        GenCallStatement Node
        FreeTemps
        EndStatement
    Case ND_PRINT
        BeginStatement
        GenPrint Node
        FreeTemps
        EndStatement
    Case ND_ASSERT
        BeginStatement
        GenAssert Node
        EndStatement
    Case ND_INPUT
        BeginStatement
        GenInput Node
        FreeTemps
        EndStatement
    Case ND_GETPUT
        BeginStatement
        GenGetPut Node
        FreeTemps
        EndStatement
    Case ND_LSET
        BeginStatement
        GenLSet Node
        FreeTemps
        EndStatement
    Case ND_SET
        BeginStatement
        GenSet Node
        FreeTemps
        EndStatement
    Case ND_RAISE
        BeginStatement
        GenRaise Node
        FreeTemps
        EndStatement
    Case ND_CALLNEW
        BeginStatement
        Dim cnTy As Long, cnTs As String, cnV As String
        cnV = GenCallNew(Node, cnTy, cnTs)       ' the Thread object is not kept
        FreeTemps
        EndStatement
    Case ND_REDIM
        BeginStatement
        GenRedim Node
        FreeTemps
        EndStatement
    Case ND_ERASE
        BeginStatement
        GenErase Node
        FreeTemps
        EndStatement
    Case ND_IF
        GenIf Node
    Case ND_FOR, ND_FOREACH, ND_DO, ND_WHILE
        Dim wasDo As Boolean
        wasDo = mLoopDo
        mLoopDo = (m.Kind(Node) = ND_DO Or m.Kind(Node) = ND_WHILE)
        Select Case m.Kind(Node)
        Case ND_FOR: GenFor Node
        Case ND_FOREACH: GenForEach Node
        Case ND_DO: GenDo Node
        Case Else: GenWhile Node
        End Select
        mLoopDo = wasDo
    Case ND_SELECT
        GenSelect Node
    Case ND_EXIT
        BeginStatement
        GenExit Node
        EndStatement
    Case ND_GOTO
        BeginStatement
        If InStr(mUserLabels, "|" & LCase$(m.Text(Node)) & "|") = 0 Then
            Err1 Node, "the label " & m.Text(Node) & " is not in this procedure"
        ElseIf IntoWith(m.Text(Node)) Then
            Err1 Node, "this GoTo jumps into a With, SyncLock, For or For Each block from outside it, where it is not set; jump to its first line instead"
        Else
            LeaveEach m.Text(Node)
            EmitBr LabelBlock(m.Text(Node))
        End If
        EndStatement
    Case ND_GOSUB
        BeginStatement
        GenGoSub Node
        EndStatement
    Case ND_RETURN
        BeginStatement
        GenReturn Node
        EndStatement
    Case ND_ONGOTO
        BeginStatement
        GenOnGoTo Node
        EndStatement
    Case ND_WITH
        GenWith Node
    Case ND_SYNCLOCK
        GenSyncLock Node
    Case ND_ASM
        BeginStatement
        GenAsm Node
        EndStatement
    Case ND_ONERROR
        BeginStatement
        GenOnError Node
        EndStatement
    Case ND_RESUME
        BeginStatement
        GenResume Node
        EndStatement
    Case ND_ERROR
        BeginStatement
        Dim ty As Long, v As String, ts As String
        v = Eval(m.A(Node), ty, ts)
        v = Convert(v, ty, TY_LONG, m.A(Node))
        If c.Bare Then BareFail v Else CheckStatus RuntimeCallRaw("ErrorStatement", "i32 " & v, "")
        FreeTemps
        EndStatement
    Case ND_END
        If c.IsComponent And Not c.OutOfProcess And Not m.IsLibrary And m.Flags(Node) = 0 Then Err1 Node, "End cannot be used in an ActiveX DLL: it would end the program that uses it (as VB6)": Exit Sub
        BeginStatement
        If c.Bare Then BareLeave "ube.bare.end", "": EndStatement: Exit Sub
        If m.Flags(Node) = 1 Then
            Dim goOn As String
            If mDbg Then goOn = DebugHalt(0)
            RuntimeCallNoCheck "StopMessage", ""     ' Stop: the message first
        End If
        Emit "store i32 2, ptr %status, align 4"
        EmitBr mStmtErr
        If goOn <> "" Then StartBlock goOn
        EndStatement
    Case Else
        Err1 Node, "this statement is not supported yet"
    End Select
End Sub

' ---- default members with arguments (compiler/DESIGN.md "Default members")
' c(1) and c!name, where c gives an object, mean c.Item(1) and c.Item("name") with the name of its class's default member.
' The member is written into the tree right before a statement is made: then the types of all its names are known.

' The expressions of the statement Node itself; those of the statements in it come when they are made.
Private Sub AddDefaults(ByVal Node As Long)
    If m.Kind(Node) = ND_CALL And Not m.IsLibrary Then LoadOfElement Node
    Select Case m.Kind(Node)
    Case ND_ASSIGN, ND_SET, ND_LSET, ND_CALL, ND_CALLNEW, ND_PRINT, ND_INPUT, ND_REDIM, ND_ASSERT
        DefaultsIn m.A(Node)
        DefaultsInList m.B(Node)
    Case ND_GETPUT, ND_FOR
        DefaultsIn m.A(Node)
        DefaultsIn m.B(Node)
        DefaultsIn m.C(Node)
        If m.Kind(Node) = ND_FOR Then DefaultsIn m.D(Node)
    Case ND_FOREACH
        DefaultsIn m.A(Node)
        DefaultsIn m.B(Node)
    Case ND_IF, ND_WHILE, ND_WITH, ND_SYNCLOCK, ND_SELECT, ND_ERROR, ND_ONGOTO
        DefaultsIn m.A(Node)
    Case ND_DO
        If (m.Flags(Node) And DO_TEST_AT_END) = 0 Then DefaultsIn m.A(Node)
    Case ND_ERASE
        DefaultsInList m.A(Node)
    Case ND_RAISE
        DefaultsInList m.B(Node)
    End Select
End Sub

Private Sub DefaultsInList(ByVal Node As Long)
    Do While Node <> 0
        DefaultsIn Node
        Node = m.NextNode(Node)
    Loop
End Sub

Private Sub DefaultsIn(ByVal Node As Long)
    Do While Node <> 0
        Select Case m.Kind(Node)
        Case ND_BINARY
            DefaultsIn m.B(Node)            ' (a & b & c ... goes down on the left: no recursion there)
        Case ND_INDEX
            DefaultsInList m.B(Node)
            DefaultsIn m.A(Node)
            If m.B(Node) <> 0 Then WriteDefault Node
            Exit Sub
        Case ND_CALLNEW
            DefaultsInList m.B(Node)
        Case ND_ITEMS
            DefaultsInList m.B(Node)
            Exit Sub
        Case ND_BOUND
            DefaultsIn m.B(Node)
        Case ND_MEMBER, ND_UNARY, ND_TYPEOF, ND_ARG, ND_NAMEDARG, ND_BYVAL
        Case Else
            Exit Sub
        End Select
        Node = m.A(Node)
    Loop
End Sub

' Node (ND_INDEX with arguments): while what they follow gives an object, its default member is put between them.
Private Sub WriteDefault(ByVal Node As Long)
    Dim ty As Long, x As Long, nm As String, depth As Long
    Do While GivesObject(m.A(Node), ty)
        nm = c.ClassDefault(DefaultOwner(ty - TY_CLASS))
        If ty = ObjectType() Then depth = 1: LateDefault Node: Exit Do
        If nm = "" Then
            Err1 Node, AType(ty) & " has no default member, which " & IIfS(m.Flags(Node) = 1, "!", "(...)") & " after an object needs"
            Exit Sub
        End If
        depth = depth + 1
        If depth > 10 Then Exit Sub             ' a default member that gives an object of its own class
        If IsControlArray(ty) Then
            ' an element is known by its own class (FormFile.ReadElement)
            If OwnArray(m.A(Node)) Then x = m.A(Node): m.Text(x) = m.Text(x) & "@": Exit Sub
        End If
        x = m.NewNode(ND_MEMBER, m.NodeLine(Node))
        m.A(x) = m.A(Node)
        m.Text(x) = nm
        m.A(Node) = x
    Loop
    If m.Flags(Node) = 1 And depth = 0 Then
        If TypeOfNode(m.A(Node)) = TY_VARIANT Then
            LateDefault Node
        Else
            Err1 Node, "the ! needs an object before it"
        End If
    End If
End Sub

Private Function IsControlArray(ByVal Ty As Long) As Boolean
    If Not c.IsClassType(Ty) Then Exit Function
    With c.Module(Ty - TY_CLASS)
        IsControlArray = .IsLibrary And (.ModuleName = "ControlArray" Or .ModuleName = "GtkControlArray")
    End With
End Function

' Node is Form.Name, the control array Name of a form of the program.
Private Function OwnArray(ByVal Node As Long) As Boolean
    Dim k As Long, j As Long
    If m.Kind(Node) <> ND_MEMBER Then Exit Function
    If ModuleOfRef(m.A(Node)) >= 0 Then Exit Function
    k = TypeOfNode(m.A(Node))
    If Not c.IsClassType(k) Then Exit Function
    j = c.FindFieldIn(k - TY_CLASS, m.Text(Node))
    If j >= 0 Then OwnArray = (c.Module(k - TY_CLASS).Flags(c.FieldNode(k - TY_CLASS, j)) And DF_CONTROL) <> 0
End Function

' Load Name(i) makes a new element of a control array: there is no Name(i) yet, so the array itself is asked.
Private Sub LoadOfElement(ByVal Node As Long)
    Dim pi As Long, amb As Boolean, x As Long, y As Long, ty As Long, late As Boolean, t As Long, q As Long
    If m.Kind(m.A(Node)) <> ND_NAME Or m.B(Node) = 0 Then Exit Sub
    If LCase$(m.Text(m.A(Node))) <> "load" And LCase$(m.Text(m.A(Node))) <> STD_MARK & "load" Then Exit Sub
    If m.NextNode(m.B(Node)) <> 0 Then Exit Sub
    x = m.A(m.B(Node))
    If m.Kind(x) <> ND_INDEX Then Exit Sub
    If m.B(x) = 0 Or m.Flags(x) = 1 Then Exit Sub
    If m.NextNode(m.B(x)) <> 0 Then Exit Sub
    pi = c.FindProc(m.Text(m.A(Node)), mIdx, amb)
    If pi < 0 Then Exit Sub
    If c.Module(c.ProcModule(pi)).ModuleName <> "VBGlobal" Or Not c.Module(c.ProcModule(pi)).IsLibrary Then Exit Sub
    y = m.A(x)
    DefaultsIn y
    If GivesObject(y, ty) Then
        If IsControlArray(ty) Then
            q = m.NewNode(ND_MEMBER, m.NodeLine(Node))
            m.A(q) = y
            m.Text(q) = "@Load"
            m.A(Node) = q
            m.B(Node) = m.B(x)
            Exit Sub
        End If
        late = (ty = ObjectType())
    Else
        late = IsVariantIndex(x)
        If m.Kind(y) = ND_MEMBER And Not late Then
            If ModuleOfRef(m.A(y)) >= 0 Then Exit Sub
            t = TypeOfNode(m.A(y))
            If c.IsClassType(t) And t <> ObjectType() Then
                If Not IsOpen(t - TY_CLASS) Then Exit Sub
                If MemberSlot(t - TY_CLASS, m.Text(y), PK_GET) >= 0 Or MemberSlot(t - TY_CLASS, m.Text(y), PK_PLAIN) >= 0 Then Exit Sub
            ElseIf t <> TY_VARIANT And t <> ObjectType() Then
                Exit Sub
            End If
            ' Load f.Name(i), f As Form or As Object
            m.A(Node) = LibProcNode("FormData", "LoadMember", Node)
            m.A(m.B(Node)) = m.A(y)
            q = m.NewNode(ND_ARG, m.NodeLine(Node))
            m.A(q) = m.NewNode(ND_STR, m.NodeLine(Node))
            m.Text(m.A(q)) = m.Text(y)
            m.NextNode(m.B(Node)) = q
            m.NextNode(q) = m.B(x)
            Exit Sub
        End If
    End If
    If Not late Then Exit Sub
    m.A(Node) = LibProcNode("FormData", "LoadElement", Node)
    m.A(m.B(Node)) = y
    m.NextNode(m.B(Node)) = m.B(x)
End Sub

Private Function LibProcNode(ByVal ModuleName As String, ByVal Name As String, ByVal At As Long) As Long
    LibProcNode = m.NewNode(ND_LIBPROC, m.NodeLine(At))
    m.Text(LibProcNode) = ModuleName
    m.Text2(LibProcNode) = Name
End Function

' The same where the class is known only when the program runs: a member without a name (GenLate).
Private Sub LateDefault(ByVal Node As Long)
    Dim x As Long
    x = m.NewNode(ND_MEMBER, m.NodeLine(Node))
    m.A(x) = m.A(Node)
    m.A(Node) = x
End Sub

' The type of As Object.
Private Function ObjectType() As Long
    ObjectType = TY_CLASS + c.ObjectClass
End Function

' Callee, without arguments, gives an object of a class (Ty): a variable, a With, an element, or a call that takes none.
Private Function GivesObject(ByVal Callee As Long, ByRef Ty As Long) As Boolean
    Dim i As Long
    Select Case m.Kind(Callee)
    Case ND_WITHREF, ND_INDEX
        Ty = TypeOfNode(Callee)
    Case ND_NAME, ND_MEMBER
        If IsUdtMember(Callee) Then
            Ty = TypeOfNode(Callee)
        ElseIf IsPlainVariable(Callee) Then
            Ty = TypeOfNode(Callee)
            If m.Kind(Callee) = ND_NAME Then
                i = FindLocal(m.Text(Callee))
                If i >= 0 Then
                    ' the Function's own name with arguments is a call of itself
                    If mLSlot(i) = "%""fn.result""" Then Exit Function
                End If
            End If
        ElseIf m.IsClass And m.Kind(Callee) = ND_NAME And LCase$(m.Text(Callee)) = "me" Then
            Ty = TypeOfNode(Callee)
        ElseIf Not NoArgsResult(Callee, Ty) Then
            Exit Function
        End If
    Case Else
        Exit Function
    End Select
    GivesObject = c.IsClassType(Ty)
End Function

Private Sub GenDim(ByVal Node As Long)
    Dim slot As String, i As Long
    If FindLocal(m.Text(Node)) >= 0 Then
        Err1 Node, "the name " & m.Text(Node) & " is declared twice"
        Exit Sub
    End If
    If m.Text2(Node) = "const" Then
        AddLocal m.Text(Node), m.TypeId(Node), "", False, Node
        If Not ConstValue(m, Node, slot, i, 0) Then Err1 Node, "the value of the constant " & m.Text(Node) & " cannot be worked out"
        Exit Sub
    End If
    If (m.Flags(Node) And DF_STATIC) <> 0 Then GenStaticDim Node: Exit Sub
    slot = LocalSlot(m.Text(Node))
    i = AddLocal(m.Text(Node), m.TypeId(Node), slot, Owns(m.TypeId(Node)), 0)
    If c.IsArrayType(m.TypeId(Node)) Then
        mLDecl(i) = Node
        If m.B(Node) <> 0 Then CheckFixedBounds Node
    End If
    If c.Bare Then
        BareType Node, m.TypeId(Node), False
        If mProcFailed Then Exit Sub
        If IsBareArray(m, Node) Then
            mLOwned(i) = False
            AllocBytes slot, BareBytes(m, Node, True), BareAlign(m.TypeId(Node))
            Exit Sub
        End If
    End If
    If (m.Flags(Node) And DF_NEW) <> 0 Then
        ' a variable, or an array whose elements are made at their first use
        If Not IsObj(m.TypeId(Node)) And Not IsObj(c.ElemType(m.TypeId(Node))) Then
            Err1 Node, "As New needs a class": Exit Sub
        End If
        mLNew(i) = True
    End If
    If IsInline(m.TypeId(Node)) Then
        AllocUdt slot, m.TypeId(Node)       ' the variable is its storage
    Else
        mAlloca.AppendLine "  " & slot & " = alloca " & IrType(m.TypeId(Node)) & ", align " & VarAlign(m.TypeId(Node))
        mInit.AppendLine "  store " & IrType(m.TypeId(Node)) & " " & ZeroOf(m.TypeId(Node)) & ", ptr " & slot & ", align 8"
    End If
End Sub

' A Static local: its storage is the hidden module variable (a standard module) or the hidden field of
' the object (a class) that Compilation made for it; it is neither made nor freed by the procedure.
Private Sub GenStaticDim(ByVal Node As Long)
    Dim slot As String, i As Long, k As Long
    If m.IsClass Then
        k = c.FindFieldIn(mIdx, c.StaticName(mProc, m.Text(Node)))
        If k < 0 Then Err1 Node, "the Static local " & m.Text(Node) & " has no storage": Exit Sub
        slot = Replace(LocalSlot(m.Text(Node)), "%""v.", "%""st.")
        If c.PartSymbol(mIdx, k) <> "" Then
            mInit.AppendLine "  " & slot & " = " & PartPlace(mIdx, k)
        Else
            mInit.AppendLine "  " & slot & " = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(mIdx, k)
        End If
    Else
        k = c.FindStaticVar(mIdx, mProc, m.Text(Node))
        If k < 0 Then Err1 Node, "the Static local " & m.Text(Node) & " has no storage": Exit Sub
        If (m.Flags(c.VarNode(k)) And DF_PERTHREAD) <> 0 Then
            ' (at the start of the procedure: the line may stand in a branch, and the debugger's frame has its address too)
            slot = Replace(LocalSlot(m.Text(Node)), "%""v.", "%""st.")
            mInit.AppendLine "  " & slot & " = getelementptr inbounds i8, ptr %tb, i64 " & (TB_OWN + c.VarThreadAt(k))
        Else
            slot = ModuleVarRef(k)
        End If
    End If
    If c.Bare Then BareType Node, m.TypeId(Node), False: If mProcFailed Then Exit Sub
    i = AddLocal(m.Text(Node), m.TypeId(Node), slot, False, 0)
    mLShared(i) = True
    If c.IsArrayType(m.TypeId(Node)) Then
        mLDecl(i) = Node
        If m.B(Node) <> 0 Then CheckFixedBounds Node
    End If
    If (m.Flags(Node) And DF_NEW) <> 0 Then
        If Not IsObj(m.TypeId(Node)) And Not IsObj(c.ElemType(m.TypeId(Node))) Then
            Err1 Node, "As New needs a class": Exit Sub
        End If
        mLNew(i) = True
    End If
End Sub

Private Sub GenExit(ByVal Node As Long)
    Select Case m.Flags(Node)
    Case EX_SUB, EX_FUNCTION, EX_PROPERTY
        EmitBr "exit"
    Case EX_FOR
        If mExitForCount = 0 Then Err1 Node, "Exit For outside a For loop": Exit Sub
        LeavePath Mid$(mExitFor(mExitForCount - 1), InStr(mExitFor(mExitForCount - 1), "|") + 1)
        EmitBr Left$(mExitFor(mExitForCount - 1), InStr(mExitFor(mExitForCount - 1), "|") - 1)
    Case EX_DO
        If mExitDoCount = 0 Then Err1 Node, "Exit Do outside a Do loop": Exit Sub
        ' the For Each loops inside that Do are left too
        LeavePath Mid$(mExitDo(mExitDoCount - 1), InStr(mExitDo(mExitDoCount - 1), "|") + 1)
        EmitBr Left$(mExitDo(mExitDoCount - 1), InStr(mExitDo(mExitDoCount - 1), "|") - 1)
    End Select
End Sub

Private Sub GenOnError(ByVal Node As Long)
    ' std-lib's own error handling leaves the program's Err as it is
    If Not m.IsLibrary Then RuntimeCallNoCheck "ErrClear", ""
    Select Case m.Flags(Node)
    Case OE_GOTO
        If InStr(mUserLabels, "|" & LCase$(m.Text(Node)) & "|") = 0 Then
            Err1 Node, "the label " & m.Text(Node) & " is not in this procedure"
            Exit Sub
        End If
        Dim i As Long, id As Long
        For i = 1 To mHandlerCount
            If LCase$(mHandlerLabels(i)) = LCase$(m.Text(Node)) Then id = i
        Next
        If id = 0 Then
            mHandlerCount = mHandlerCount + 1
            If mHandlerCount > UBound(mHandlerLabels) Then ReDim Preserve mHandlerLabels(0 To mHandlerCount * 2)
            mHandlerLabels(mHandlerCount) = m.Text(Node)
            id = mHandlerCount
        End If
        Emit "store i32 1, ptr %errmode, align 4"
        Emit "store i32 " & id & ", ptr %handler, align 4"
    Case OE_GOTO0
        Emit "store i32 0, ptr %errmode, align 4"
    Case OE_GOTOMINUS1
        Emit "store i32 0, ptr %inhandler, align 4"
    Case OE_RESUMENEXT
        Emit "store i32 2, ptr %errmode, align 4"
    End Select
End Sub

Private Sub GenResume(ByVal Node As Long)
    ' Resume outside a handler: error 20
    Dim ih As String
    ih = NewTmp()
    Emit ih & " = load i32, ptr %inhandler, align 4"
    Emit NewTmp() & " = icmp eq i32 " & ih & ", 0"
    RaiseIf "%t" & mTmp, 20
    RuntimeCallNoCheck "ErrClear", ""
    Emit "store i32 0, ptr %inhandler, align 4"
    Select Case m.Flags(Node)
    Case RS_SAME
        EmitBr "resume.same"
    Case RS_NEXT
        EmitBr "resume.next"
    Case RS_LABEL
        If InStr(mUserLabels, "|" & LCase$(m.Text(Node)) & "|") = 0 Then
            Err1 Node, "the label " & m.Text(Node) & " is not in this procedure"
        ElseIf IntoWith(m.Text(Node)) Then
            Err1 Node, "this Resume jumps into a SyncLock block from outside it, where its lock is not held"
        Else
            If InStr(mResumeLabels, "|" & LCase$(m.Text(Node)) & "|") = 0 Then mResumeLabels = mResumeLabels & LCase$(m.Text(Node)) & "|"
            EmitBr "r" & LabelBlock(m.Text(Node))
        End If
    End Select
End Sub

' A test: evaluates Node to an i1, freeing the statement's temporaries.
Private Function GenCondition(ByVal Node As Long) As String
    Dim ty As Long, v As String, ts As String, t As String
    mAtNode = Node
    mTests = "|"
    MarkTests Node
    mInTest = mLoopDo
    v = Eval(Node, ty, ts)
    mInTest = False
    If c.IsClassType(ty) Or ty = TY_NOTHING Then v = DefaultValue(v, ty, Node, ty, ts)
    If mProcFailed Then GenCondition = "false": Exit Function
    If ty = TY_VARIANT Then
        ' Null counts as False
        v = RuntimeValue("VarToBoolean", "i64 " & PtrToInt(v) & ", i32 0, i32 1", "i16"): ty = TY_BOOLEAN
    ElseIf ty = TY_STRING Then
        v = Convert(v, ty, TY_BOOLEAN, Node): ty = TY_BOOLEAN
        If mProcFailed Then GenCondition = "false": Exit Function
    End If
    If ty < 0 Or c.IsUdtType(ty) Then Err1 Node, AType(ty) & " cannot be used as a test": GenCondition = "false": Exit Function
    t = NewTmp()
    If IsFloat(ty) Then
        Emit t & " = fcmp une " & IrType(ty) & " " & v & ", 0.0"
    Else
        Emit t & " = icmp ne " & IrType(ty) & " " & v & ", 0"
    End If
    FreeTemps
    GenCondition = t
End Function

Private Function IsForeignTest(ByVal Node As Long) As Boolean
    If m.Kind(Node) = ND_INDEX Then IsForeignTest = (LCase$(m.Text(m.A(Node))) = "objforeign")
End Function

Private Sub GenIf(ByVal Node As Long)
    Dim cond As String, lThen As String, lElse As String, lEnd As String, hasElse As Boolean, k As Long, lastLine As String
    If m.IsLibrary And m.Kind(m.A(Node)) = ND_INDEX Then
        k = m.A(Node)
        If m.Text(m.A(k)) = "@Handled" Then
            ' ("Class", "Event"): known already: the other part is not made, and what only it uses is not in the program
            k = m.B(k)
            If c.EventHandled(m.Text(m.A(k)), m.Text(m.A(m.NextNode(k)))) Then GenBlock m.B(Node) Else GenBlock m.C(Node)
            Exit Sub
        End If
    End If
    If m.IsLibrary Or m.ComKind <> 0 Then
        ' (as well: what only programs with windows and threads need)
        If m.Kind(m.A(Node)) = ND_NAME Then If LCase$(m.Text(m.A(Node))) = "projectcarried" Then GenBlock IIf(c.Carries, m.B(Node), m.C(Node)): Exit Sub
        If m.Kind(m.A(Node)) = ND_NAME Then If LCase$(m.Text(m.A(Node))) = "projecthomes" Then GenBlock IIf(c.ManyHomes, m.B(Node), m.C(Node)): Exit Sub
        If m.Kind(m.A(Node)) = ND_NAME Then If LCase$(m.Text(m.A(Node))) = "projectlanes" Then GenBlock IIf(c.OwnPerThread, m.B(Node), m.C(Node)): Exit Sub
    End If
    If m.IsLibrary And c.ComLevel = 0 Then
        ' (no object is of another program: neither is what would only be done with one)
        k = m.A(Node)
        If IsForeignTest(k) Then GenBlock m.C(Node): Exit Sub
        If m.Kind(k) = ND_UNARY Then If LCase$(m.Text(k)) = "not" And IsForeignTest(m.A(k)) Then GenBlock m.B(Node): Exit Sub
    End If
    lThen = NewLabel(): lElse = NewLabel(): lEnd = NewLabel()
    hasElse = (m.C(Node) <> 0)
    If mDbg Then lastLine = m.Text3(Node)
    BeginStatement
    cond = GenCondition(m.A(Node))
    ' a failing test counts as False (owner, 2026-12-26)
    If hasElse Then mNextTarget(mStmt) = lElse Else mNextTarget(mStmt) = lEnd
    If hasElse Then
        EmitTerm "br i1 " & cond & ", label %" & lThen & ", label %" & lElse
    Else
        EmitTerm "br i1 " & cond & ", label %" & lThen & ", label %" & lEnd
    End If
    EndStatement
    StartBlock lThen
    GenBlock m.B(Node)
    If hasElse Then
        ' the Else line: a statement of its own that jumps to the end
        If mDbg Then mDbgOut = m.Text2(Node)
        BeginStatement
        EmitBr lEnd
        EndStatement
        StartBlock lElse
        GenBlock m.C(Node)      ' an ElseIf is an If here
    End If
    ' the End If line
    BeginStatement
    EmitBr lEnd
    EndStatement
    StartBlock lEnd
    If lastLine <> "" Then mDbgJoin = True: DebugStop lastLine
End Sub

Private Sub GenFor(ByVal Node As Long)
    Dim vTy As Long, vSlot As String, ty As Long, ts As String, v As String
    Dim fromV As String, toV As String, stepV As String, lBody As String, lExit As String, lTest As String
    Dim toSlot As String, stepSlot As String, tst As String, wt As Long, it As String, flag As String, savePath As String
    lBody = NewLabel(): lExit = NewLabel()
    BeginStatement
    mNextTarget(mStmt) = lExit
    If Not LoopVariable(m.A(Node), vSlot, vTy) Then Exit Sub
    If vTy = TY_VARIANT Then GenVariantFor Node, vSlot, lBody, lExit: Exit Sub
    If Not IsNum(vTy) Or vTy = TY_BOOLEAN Then Err1 Node, "a For variable must be a number variable or a Variant": Exit Sub
    ' the type the loop counts in: a whole number in 64 bits, a Single, Double or Currency as itself
    wt = SlotType(vTy)
    it = IrType(wt)
    mTmp = mTmp + 1
    toSlot = "%for.to." & mTmp
    stepSlot = "%for.step." & mTmp
    mAlloca.AppendLine "  " & toSlot & " = alloca " & it & ", align 8"
    mAlloca.AppendLine "  " & stepSlot & " = alloca " & it & ", align 8"
    ' start, end and step, worked out left to right (owner)
    fromV = Eval(m.B(Node), ty, ts): fromV = Convert(fromV, ty, wt, m.B(Node))
    toV = Eval(m.C(Node), ty, ts): toV = Convert(toV, ty, wt, m.C(Node))
    If m.D(Node) <> 0 Then
        stepV = Eval(m.D(Node), ty, ts): stepV = Convert(stepV, ty, wt, m.D(Node))
    ElseIf IsFloat(wt) Then
        stepV = "1.0"
    ElseIf wt = TY_CURRENCY Then
        stepV = "10000"
    ElseIf wt = TY_DECIMAL Then
        stepV = NumOperand("1|0", wt)
    Else
        stepV = "1"
    End If
    Emit "store " & it & " " & toV & ", ptr " & toSlot & ", align 8"
    Emit "store " & it & " " & stepV & ", ptr " & stepSlot & ", align 8"
    If vSlot = "" Then
        If Not LValueOf(m.A(Node), vSlot, vTy) Then Exit Sub
    End If
    StoreConverted fromV, wt, vSlot, vTy, m.B(Node)
    flag = StartedFlag(Node)
    If flag <> "" Then Emit "store i32 1, ptr " & flag & ", align 4"
    DebugKeep mStmt, toSlot, "for.to." & wt
    DebugKeep mStmt, stepSlot, "for.step"
    DebugKeep mStmt, flag, "started"
    FreeTemps
    tst = ForTest(vSlot, vTy, toSlot, stepSlot)
    EmitTerm "br i1 " & tst & ", label %" & lBody & ", label %" & lExit
    EndStatement
    StartBlock lBody
    PushExit mExitFor, mExitForCount, lExit & "|" & mWithPath
    savePath = mWithPath
    mWithPath = mWithPath & Node & "."
    GenBlock m.E(Node)
    mWithPath = savePath
    mExitForCount = mExitForCount - 1
    ' the Next line: add the step, test again
    DebugAt m.Text3(Node)
    BeginStatement
    mNextTarget(mStmt) = lExit
    CheckStarted flag
    ' (worked out again, also a variable of the class: an error handler can lead here past the line of the For)
    If Not LValueOf(m.A(Node), vSlot, vTy) Then Exit Sub
    ForAddStep vSlot, vTy, stepSlot, lExit, Node
    tst = ForTest(vSlot, vTy, toSlot, stepSlot)
    EmitTerm "br i1 " & tst & ", label %" & lBody & ", label %" & lExit
    EndStatement
    StartBlock lExit
End Sub

' The variable of a For: its type, and the Slot of a plain variable. An element or a member is storage that is worked out
' again at every use (as VB6): Slot is "".
Private Function LoopVariable(ByVal Node As Long, ByRef Slot As String, ByRef Ty As Long) As Boolean
    Slot = ""
    If m.Kind(Node) = ND_NAME Then LoopVariable = LValueOf(Node, Slot, Ty): Exit Function
    If IsVariantIndex(Node) Then Err1 Node, "the variable of a loop cannot be an element of a Variant (as VB6)": Exit Function
    If PlaceType(Node, Ty) Then LoopVariable = True: Exit Function
    If LValueOf(Node, Slot, Ty) Then NotPlace Node
End Function

' For with a Variant counter (VariantOps.VarForStart and VarForNext): it counts in the type of start, end and step, and
' the last value and the step are kept as Variants (numbers: nothing to free).
Private Sub GenVariantFor(ByVal Node As Long, ByVal Slot As String, ByVal lBody As String, ByVal lExit As String)
    Dim limit As String, inc As String, f As String, t As String, s As String, ty As Long, ts As String, v As String, r As String, tst As String, isRef As Boolean
    Dim flag As String, savePath As String
    isRef = MayRef(m.A(Node))
    mTmp = mTmp + 1
    limit = "%for.to." & mTmp
    inc = "%for.step." & mTmp
    AllocUdt limit, TY_VARIANT
    AllocUdt inc, TY_VARIANT
    v = Eval(m.B(Node), ty, ts)
    If Not mProcFailed Then f = LetVariant(v, ty, ts, m.B(Node))
    If Not mProcFailed Then v = Eval(m.C(Node), ty, ts)
    If Not mProcFailed Then t = LetVariant(v, ty, ts, m.C(Node))
    If m.D(Node) = 0 Then
        s = NewVariant(2, "1")
    Else
        If Not mProcFailed Then v = Eval(m.D(Node), ty, ts)
        If Not mProcFailed Then s = LetVariant(v, ty, ts, m.D(Node))
    End If
    If mProcFailed Then Exit Sub
    If Slot = "" Then
        If Not LValueOf(m.A(Node), Slot, ty) Then Exit Sub
    End If
    r = RuntimeValue(IIfS(isRef, "VarRefForStart", "VarForStart"), "i64 " & PtrToInt(Slot) & ", i64 " & PtrToInt(f) & ", i64 " & PtrToInt(t) & ", i64 " & PtrToInt(s) & _
        ", i64 " & PtrToInt(limit) & ", i64 " & PtrToInt(inc), "i16")
    flag = StartedFlag(Node)
    If flag <> "" Then Emit "store i32 1, ptr " & flag & ", align 4"
    DebugKeep mStmt, limit, "for.to.variant"
    DebugKeep mStmt, inc, "for.step"
    DebugKeep mStmt, flag, "started"
    FreeTemps
    tst = NewTmp(): Emit tst & " = icmp ne i16 " & r & ", 0"
    EmitTerm "br i1 " & tst & ", label %" & lBody & ", label %" & lExit
    EndStatement
    StartBlock lBody
    PushExit mExitFor, mExitForCount, lExit & "|" & mWithPath
    savePath = mWithPath
    mWithPath = mWithPath & Node & "."
    GenBlock m.E(Node)
    mWithPath = savePath
    mExitForCount = mExitForCount - 1
    DebugAt m.Text3(Node)
    BeginStatement
    mNextTarget(mStmt) = lExit
    CheckStarted flag
    ' (worked out again, also a variable of the class: an error handler can lead here past the line of the For)
    If Not LValueOf(m.A(Node), Slot, ty) Then Exit Sub
    r = RuntimeValue(IIfS(isRef, "VarRefForNext", "VarForNext"), "i64 " & PtrToInt(Slot) & ", i64 " & PtrToInt(limit) & ", i64 " & PtrToInt(inc), "i16")
    tst = NewTmp(): Emit tst & " = icmp ne i16 " & r & ", 0"
    EmitTerm "br i1 " & tst & ", label %" & lBody & ", label %" & lExit
    EndStatement
    StartBlock lExit
End Sub

' The Next line: adds the step to the counter. When the counter's type cannot hold the sum the loop ends
' and the counter keeps its value (vb6-lang/01-language.md "For, To, Step, Next": For b = 0 To 255 works).
Private Sub ForAddStep(ByVal vSlot As String, ByVal vTy As Long, ByVal stepSlot As String, ByVal lExit As String, ByVal Node As Long)
    Dim cur As String, st As String, sum As String, bad As String, lGo As String, pr As String
    Dim lo As String, hi As String, c1 As String, c2 As String, c3 As String
    cur = NewTmp()
    Emit cur & " = load " & IrType(vTy) & ", ptr " & vSlot & ", align " & AlignOf(vTy)
    st = NewTmp()
    lGo = NewLabel()
    If vTy = TY_DECIMAL Then
        Emit st & " = load i128, ptr " & stepSlot & ", align 8"
        sum = RuntimeValue("DecForNext", "i64 " & PtrToInt(vSlot) & ", i128 " & st, "i16")
        bad = NewTmp(): Emit bad & " = icmp eq i16 " & sum & ", 0"
        EmitTerm "br i1 " & bad & ", label %" & lExit & ", label %" & lGo
        StartBlock lGo
        Exit Sub
    End If
    If vTy = TY_LONG128 Then
        Emit st & " = load i128, ptr " & stepSlot & ", align 8"
        sum = Overflowing("add", "i128", cur, st, bad)
        EmitTerm "br i1 " & bad & ", label %" & lExit & ", label %" & lGo
        StartBlock lGo
        Emit "store i128 " & sum & ", ptr " & vSlot & ", align 8"
        Exit Sub
    End If
    If IsFloat(vTy) Then
        Emit st & " = load " & IrType(vTy) & ", ptr " & stepSlot & ", align 8"
        sum = NewTmp(): Emit sum & " = fadd " & IrType(vTy) & " " & cur & ", " & st
        If vTy = TY_DATE Then bad = InDateRange(sum) Else bad = FiniteTest(sum, vTy)
        EmitTerm "br i1 " & bad & ", label %" & lGo & ", label %" & lExit
        StartBlock lGo
        Emit "store " & IrType(vTy) & " " & sum & ", ptr " & vSlot & ", align " & AlignOf(vTy)
        Exit Sub
    End If
    If vTy <> TY_CURRENCY Then cur = Convert(cur, vTy, TY_LONGLONG, Node)
    Emit st & " = load i64, ptr " & stepSlot & ", align 8"
    NeedOverflow "add"
    pr = NewTmp(): Emit pr & " = call { i64, i1 } @llvm.sadd.with.overflow.i64(i64 " & cur & ", i64 " & st & ")"
    bad = NewTmp(): Emit bad & " = extractvalue { i64, i1 } " & pr & ", 1"
    sum = NewTmp(): Emit sum & " = extractvalue { i64, i1 } " & pr & ", 0"
    If IrType(vTy) <> "i64" Then
        Select Case vTy
        Case TY_BYTE: lo = "0": hi = "255"
        Case TY_INTEGER: lo = "-32768": hi = "32767"
        Case TY_LONG: lo = "-2147483648": hi = "2147483647"
        End Select
        c1 = NewTmp(): Emit c1 & " = icmp slt i64 " & sum & ", " & lo
        c2 = NewTmp(): Emit c2 & " = icmp sgt i64 " & sum & ", " & hi
        c3 = NewTmp(): Emit c3 & " = or i1 " & c1 & ", " & c2
        c1 = NewTmp(): Emit c1 & " = or i1 " & bad & ", " & c3
        bad = c1
    End If
    EmitTerm "br i1 " & bad & ", label %" & lExit & ", label %" & lGo
    StartBlock lGo
    If IrType(vTy) <> "i64" Then
        c1 = NewTmp(): Emit c1 & " = trunc i64 " & sum & " to " & IrType(vTy)
        sum = c1
    End If
    Emit "store " & IrType(vTy) & " " & sum & ", ptr " & vSlot & ", align " & AlignOf(vTy)
End Sub

' i1: the loop goes on (step >= 0: v <= end; step < 0: v >= end).
Private Function ForTest(ByVal vSlot As String, ByVal vTy As Long, ByVal toSlot As String, ByVal stepSlot As String) As String
    Dim cur As String, c64 As String, tv As String, sv As String, up As String, a As String, b As String, r As String
    cur = NewTmp()
    Emit cur & " = load " & IrType(vTy) & ", ptr " & vSlot & ", align " & AlignOf(vTy)
    If vTy = TY_DECIMAL Then
        tv = NewTmp(): Emit tv & " = load i128, ptr " & toSlot & ", align 8"
        sv = NewTmp(): Emit sv & " = load i128, ptr " & stepSlot & ", align 8"
        a = RuntimeValue("DecForGoes", "i128 " & cur & ", i128 " & tv & ", i128 " & sv, "i16")
        r = NewTmp(): Emit r & " = icmp ne i16 " & a & ", 0"
        ForTest = r
        Exit Function
    End If
    If IsFloat(vTy) Then
        Dim it As String
        it = IrType(vTy)
        tv = NewTmp(): Emit tv & " = load " & it & ", ptr " & toSlot & ", align 8"
        sv = NewTmp(): Emit sv & " = load " & it & ", ptr " & stepSlot & ", align 8"
        up = NewTmp(): Emit up & " = fcmp oge " & it & " " & sv & ", 0.0"
        a = NewTmp(): Emit a & " = fcmp ole " & it & " " & cur & ", " & tv
        b = NewTmp(): Emit b & " = fcmp oge " & it & " " & cur & ", " & tv
        r = NewTmp(): Emit r & " = select i1 " & up & ", i1 " & a & ", i1 " & b
        ForTest = r
        Exit Function
    End If
    Dim wt As String
    wt = "i64"
    If vTy = TY_LONG128 Then wt = "i128"
    If vTy = TY_CURRENCY Or vTy = TY_LONG128 Then c64 = cur Else c64 = Convert(cur, vTy, TY_LONGLONG, mProc)
    tv = NewTmp(): Emit tv & " = load " & wt & ", ptr " & toSlot & ", align 8"
    sv = NewTmp(): Emit sv & " = load " & wt & ", ptr " & stepSlot & ", align 8"
    up = NewTmp(): Emit up & " = icmp sge " & wt & " " & sv & ", 0"
    a = NewTmp(): Emit a & " = icmp sle " & wt & " " & c64 & ", " & tv
    b = NewTmp(): Emit b & " = icmp sge " & wt & " " & c64 & ", " & tv
    r = NewTmp(): Emit r & " = select i1 " & up & ", i1 " & a & ", i1 " & b
    ForTest = r
End Function

Private Sub PushExit(ByRef Stack() As String, ByRef Count As Long, ByVal Label As String)
    If Count > UBound(Stack) Then ReDim Preserve Stack(0 To Count * 2)
    Stack(Count) = Label
    Count = Count + 1
End Sub

Private Sub GenDo(ByVal Node As Long)
    Dim lTop As String, lBody As String, lExit As String, cond As String, isWhile As Boolean
    lBody = NewLabel(): lExit = NewLabel()
    isWhile = (m.Flags(Node) And DO_WHILE) <> 0
    Dim topStmt As String
    If m.A(Node) <> 0 And (m.Flags(Node) And DO_TEST_AT_END) = 0 Then
        BeginStatement
        topStmt = "s." & mStmt
        mNextTarget(mStmt) = lExit
        cond = GenCondition(m.A(Node))
        If isWhile Then
            EmitTerm "br i1 " & cond & ", label %" & lBody & ", label %" & lExit
        Else
            EmitTerm "br i1 " & cond & ", label %" & lExit & ", label %" & lBody
        End If
        EndStatement
    ElseIf mDbg Then
        DebugStop m.NodePlace(Node)
    End If
    StartBlock lBody
    PushExit mExitDo, mExitDoCount, lExit & "|" & mWithPath
    GenBlock m.B(Node)
    mExitDoCount = mExitDoCount - 1
    ' the Loop line
    DebugAt m.Text3(Node)
    BeginStatement
    If m.A(Node) <> 0 And (m.Flags(Node) And DO_TEST_AT_END) <> 0 Then
        mNextTarget(mStmt) = lExit
        DefaultsIn m.A(Node)            ' (its names may be declared in the loop)
        cond = GenCondition(m.A(Node))
        If isWhile Then
            EmitTerm "br i1 " & cond & ", label %" & lBody & ", label %" & lExit
        Else
            EmitTerm "br i1 " & cond & ", label %" & lExit & ", label %" & lBody
        End If
    ElseIf topStmt <> "" Then
        EmitBr topStmt
    Else
        EmitBr lBody
    End If
    EndStatement
    StartBlock lExit
End Sub

Private Sub GenWhile(ByVal Node As Long)
    Dim lBody As String, lExit As String, cond As String, topStmt As String
    lBody = NewLabel(): lExit = NewLabel()
    BeginStatement
    topStmt = "s." & mStmt
    mNextTarget(mStmt) = lExit
    cond = GenCondition(m.A(Node))
    EmitTerm "br i1 " & cond & ", label %" & lBody & ", label %" & lExit
    EndStatement
    StartBlock lBody
    GenBlock m.B(Node)
    DebugAt m.Text3(Node)
    BeginStatement
    EmitBr topStmt
    EndStatement
    StartBlock lExit
End Sub

' Select Case: the test value is worked out once and kept in a hidden slot. Each Case item is a
' statement of its own, worked out in order only until one matches. Under On Error Resume Next a
' failing test value goes to Case Else (or past End Select), and a failing item counts as not
' matching (owner, 2026-12-26).
Private Sub GenSelect(ByVal Node As Long)
    Dim ty As Long, v As String, ts As String, slot As String, isStr As Boolean
    Dim lEnd As String, lElse As String, lNext As String, lBody As String, hit As String
    Dim cs As Long, it As Long, hasElse As Boolean
    lEnd = NewLabel()
    cs = m.B(Node)
    Do While cs <> 0
        If m.Flags(cs) = 1 Then hasElse = True
        cs = m.NextNode(cs)
    Loop
    If hasElse Then lElse = NewLabel() Else lElse = lEnd
    ' the Select Case line
    BeginStatement
    mNextTarget(mStmt) = lElse
    v = Eval(m.A(Node), ty, ts)
    If (c.IsClassType(ty) Or ty = TY_NOTHING) And Not mProcFailed Then v = DefaultValue(v, ty, m.A(Node), ty, ts)
    If mProcFailed Then Exit Sub
    mTmp = mTmp + 1
    slot = "%sel." & mTmp
    If ty = TY_STRING Then
        isStr = True
        mAlloca.AppendLine "  " & slot & " = alloca ptr, align 8"
        mInit.AppendLine "  store ptr null, ptr " & slot & ", align 8"
        ' owned like a local, so every way out of the procedure frees it
        AddLocal "select." & mTmp, TY_STRING, slot, True, 0
        v = OwnedString(v, ty, ts, m.A(Node))
        If mProcFailed Then Exit Sub
        FreeSlot slot, SK_STRING      ' a value left there by a GoTo out of this Select
        Emit "store ptr " & v & ", ptr " & slot & ", align 8"
    ElseIf IsInt(ty) Then
        mAlloca.AppendLine "  " & slot & " = alloca i64, align 8"
        v = Convert(v, ty, TY_LONGLONG, m.A(Node))
        Emit "store i64 " & v & ", ptr " & slot & ", align 8"
    ElseIf IsNum(ty) Then
        mAlloca.AppendLine "  " & slot & " = alloca " & IrType(ty) & ", align 8"
        Emit "store " & IrType(ty) & " " & v & ", ptr " & slot & ", align 8"
    ElseIf ty = TY_VARIANT Then
        AllocUdt slot, TY_VARIANT
        ' owned like a local, as a String
        AddLocal "select." & mTmp, TY_VARIANT, slot, True, 0
        v = LetVariant(v, ty, ts, m.A(Node))
        CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
    Else
        Err1 m.A(Node), "Select Case on " & AType(ty) & " is not supported yet"
        Exit Sub
    End If
    FreeTemps
    cs = m.B(Node)
    If cs = 0 Then
        lNext = lEnd
    ElseIf m.Flags(cs) = 1 Then
        lNext = lElse
    Else
        lNext = NewLabel()
    End If
    EmitBr lNext
    EndStatement
    Do While cs <> 0
        If m.Flags(cs) = 1 Then
            StartBlock lElse
            If mDbg Then DebugStop m.NodePlace(cs)
            GenBlock m.B(cs)
        Else
            lBody = NewLabel()
            it = m.A(cs)
            Do While it <> 0
                StartBlock lNext
                ' where a non-matching item goes: the next item, the next Case, Case Else or the end
                If m.NextNode(it) <> 0 Then
                    lNext = NewLabel()
                ElseIf m.NextNode(cs) = 0 Then
                    lNext = lEnd
                ElseIf m.Flags(m.NextNode(cs)) = 1 Then
                    lNext = lElse
                Else
                    lNext = NewLabel()
                End If
                If it = m.A(cs) Then DebugAt m.NodePlace(cs)
                BeginStatement
                mNextTarget(mStmt) = lNext
                DefaultsIn m.A(it)
                DefaultsIn m.B(it)
                hit = CaseItemMatch(it, slot, ty)
                If mProcFailed Then Exit Sub
                FreeTemps
                EmitTerm "br i1 " & hit & ", label %" & lBody & ", label %" & lNext
                EndStatement
                it = m.NextNode(it)
            Loop
            StartBlock lBody
            GenBlock m.B(cs)
        End If
        ' the next Case line, or End Select: a statement of its own that jumps to the end
        If mDbg And m.NextNode(cs) <> 0 Then mDbgOut = m.NodeLine(m.NextNode(cs)) & ":" & Val(m.Text3(Node))
        BeginStatement
        EmitBr lEnd
        EndStatement
        cs = m.NextNode(cs)
    Loop
    StartBlock lEnd
    If mDbg Then mDbgJoin = True: DebugStop m.Text3(Node)
    If isStr Then FreeSlot slot, SK_STRING
    If ty = TY_VARIANT Then FreeSlot slot, SK_VARIANT
End Sub

' The library's procedure for text: Text in a module with Option Compare Text, else Plain.
Private Function ForText(ByVal Plain As String, ByVal Text As String) As String
    If m.CompareText Then ForText = Text Else ForText = Plain
End Function

' i1: whether one Case item matches the test value in Slot.
Private Function CaseItemMatch(ByVal It As Long, ByVal Slot As String, ByVal TestTy As Long) As String
    Dim lo As String, hi As String, r As String
    Select Case m.Flags(It)
    Case CI_VALUE
        CaseItemMatch = CaseCompare(m.A(It), "=", Slot, TestTy)
    Case CI_IS
        CaseItemMatch = CaseCompare(m.A(It), m.Text(It), Slot, TestTy)
    Case CI_RANGE
        lo = CaseCompare(m.A(It), ">=", Slot, TestTy)
        If mProcFailed Then CaseItemMatch = "false": Exit Function
        hi = CaseCompare(m.B(It), "<=", Slot, TestTy)
        If mProcFailed Then CaseItemMatch = "false": Exit Function
        r = NewTmp(): Emit r & " = and i1 " & lo & ", " & hi
        CaseItemMatch = r
    End Select
End Function

' The type in which Select Case and For keep a number of type Ty: a whole number as a LongLong.
Private Function SlotType(ByVal Ty As Long) As Long
    If IsInt(Ty) Then SlotType = TY_LONGLONG Else SlotType = Ty
End Function

' i1: (test value of type TestTy in Slot, kept as its SlotType) Op (the value of Node).
' A Case compares exactly as the operator does in an expression (owner, 2026-12-27); VB6 converts the Case
' value to the test value's type first, so that its Case 1.5 matches an Integer 2 (m94).
Private Function CaseCompare(ByVal Node As Long, ByVal Op As String, ByVal Slot As String, ByVal TestTy As Long) As String
    Dim ty As Long, v As String, ts As String, tv As String, r As String, tn As Long, sty As Long
    v = Eval(Node, ty, ts)
    If (c.IsClassType(ty) Or ty = TY_NOTHING) And Not mProcFailed Then v = DefaultValue(v, ty, Node, ty, ts)
    If mProcFailed Then CaseCompare = "false": Exit Function
    sty = SlotType(TestTy)
    If TestTy = TY_VARIANT Then
        tv = Slot
    Else
        tv = NewTmp(): Emit tv & " = load " & IrType(sty) & ", ptr " & Slot & ", align 8"
    End If
    If TestTy = TY_VARIANT Or ty = TY_VARIANT Then
        If TestTy = TY_BOOLEAN Then
            r = NewTmp(): Emit r & " = trunc i64 " & tv & " to i16"
            tv = r: sty = TY_BOOLEAN
        End If
        v = VariantTest(Op, tv, sty, "", v, ty, ts, Node)
        r = NewTmp(): Emit r & " = icmp ne i16 " & v & ", 0"
        CaseCompare = r
        Exit Function
    End If
    If (TestTy = TY_STRING) <> (ty = TY_STRING) Then
        ' a String with a number: compared as numbers, as in an expression
        tn = c.TextOperand(Op, TestTy, ty)
        If tn <> TY_NONE Then
            If ty = TY_STRING Then
                v = Convert(v, ty, tn, Node): ty = tn
            Else
                tv = Convert(tv, TY_STRING, tn, Node): sty = tn: TestTy = tn
            End If
            If mProcFailed Then CaseCompare = "false": Exit Function
        End If
    End If
    If TestTy = TY_STRING Then
        If ty <> TY_STRING Then
            Err1 Node, "comparing a String with " & AType(ty) & " is not supported yet"
            CaseCompare = "false": Exit Function
        End If
        Dim cslot As String, cv As String
        mTmp = mTmp + 1
        cslot = "%cmp." & mTmp
        mAlloca.AppendLine "  " & cslot & " = alloca i32, align 4"
        CheckStatus RuntimeCallRaw(ForText("StrCompare", "TextCompare"), "i64 " & PtrToInt(tv) & ", i64 " & PtrToInt(v), cslot)
        cv = NewTmp(): Emit cv & " = load i32, ptr " & cslot & ", align 4"
        r = NewTmp(): Emit r & " = icmp " & CmpPred(Op) & " i32 " & cv & ", 0"
    ElseIf IsNum(ty) Then
        r = NumCompare(Op, tv, sty, v, ty, c.CompareType(TestTy, ty), Node, Node)
    Else
        Err1 Node, "comparing a number with " & AType(ty) & " is not supported yet"
        CaseCompare = "false": Exit Function
    End If
    CaseCompare = r
End Function

' ================================================================ assignment

' Node is a name with a type character, or an element or call of one.
Private Function HasSuffix(ByVal Node As Long) As Boolean
    If m.Kind(Node) = ND_INDEX Then Node = m.A(Node)
    If m.Kind(Node) = ND_NAME Or m.Kind(Node) = ND_MEMBER Then HasSuffix = m.TypeId(Node) <> TY_NONE And m.TypeId(Node) <> TY_UNRESOLVED
End Function

' The address and type of a variable that can be stored to.
Private Function LValueOf(ByVal Node As Long, ByRef Slot As String, ByRef Ty As Long) As Boolean
    Dim i As Long, amb As Boolean, mi As Long, w As Long, dm As Long, dn As Long, dv As String, prob As String
    If HasSuffix(Node) Then CheckSuffix Node, TypeOfNode(Node)
    If mProcFailed Then Exit Function
    ' an array variable: its slot (a fixed-size array is made first, so that whoever gets the slot finds
    ' it); an element: its address
    If ArrayVarRef(Node, Slot, Ty, w, dm, dn) Then
        If IsFixedDecl(dm, dn) Then dv = ArrDesc(Slot, Ty, w, dm, dn)
        LValueOf = Not mProcFailed
        Exit Function
    End If
    If m.Kind(Node) = ND_INDEX Then
        If IsElementRef(Node, True) Then
            If Not PlaceType(Node, Ty) Then NotPlace Node: Exit Function
            Slot = ElemAddr(Node, Ty, False)
            LValueOf = Not mProcFailed
            Exit Function
        End If
    End If
    Select Case m.Kind(Node)
    Case ND_NAME
        i = FindLocal(m.Text(Node))
        If i >= 0 Then
            If mLConst(i) <> 0 Then Err1 Node, "a constant cannot be changed": Exit Function
            Slot = mLSlot(i): Ty = mLType(i): LValueOf = True
            Exit Function
        End If
        If m.IsClass Then
            If LCase$(m.Text(Node)) = "me" Then Err1 Node, "Me cannot be assigned to": Exit Function
            i = OwnField(m.Text(Node))
            If i >= 0 Then Slot = FieldAddr(i): Ty = FieldType(i): LValueOf = True: Exit Function
        End If
        i = c.FindVar(m.Text(Node), mIdx, amb)
        If amb Then Err1 Node, "the name " & m.Text(Node) & " is in more than one module; give the module name": Exit Function
        If i >= 0 Then
            If c.VarIsConst(i) Then Err1 Node, "a constant cannot be changed": Exit Function
            Slot = ModuleVarRef(i): Ty = c.Module(c.VarModule(i)).TypeId(c.VarNode(i)): LValueOf = True
            Exit Function
        End If
        If c.FindProc(m.Text(Node), mIdx, amb) >= 0 Then
            Err1 Node, m.Text(Node) & " is a procedure and cannot be assigned to"
        ElseIf c.HasProc(m.Text(Node), mIdx) Then
            Err1 Node, "the property " & m.Text(Node) & " of this module has no procedure for this (Property Let, with Set: Property Set)"
        Else
            Err1 Node, "unknown name " & m.Text(Node)
        End If
    Case ND_MEMBER
        If EnumConst(Node, prob) >= 0 Then Err1 Node, "a constant cannot be changed": Exit Function
        If prob <> "" Then Err1 Node, prob: Exit Function
        If IsUdtMember(Node) Then
            If Not PlaceType(Node, Ty) Then NotPlace Node: Exit Function
            Slot = MemberAddr(Node, Ty, False)
            LValueOf = Not mProcFailed
            Exit Function
        End If
        mi = ModuleOfRef(m.A(Node))
        If mi >= 0 Then
            i = c.FindVarQualified(mi, m.Text(Node), mIdx)
            If i >= 0 Then
                If c.VarIsConst(i) Then Err1 Node, "a constant cannot be changed": Exit Function
                Slot = ModuleVarRef(i): Ty = c.Module(mi).TypeId(c.VarNode(i)): LValueOf = True
                Exit Function
            End If
            Err1 Node, m.Text(m.A(Node)) & " has no variable " & m.Text(Node)
            Exit Function
        End If
        Err1 Node, "a member of an object cannot be used here"
    Case Else
        Err1 Node, "this cannot be assigned to"
    End Select
End Function

Private Function ModuleVarRef(ByVal VarIndex As Long) As String
    Dim sym As String, vm As SourceModule
    If c.Bare Then If c.Module(c.VarModule(VarIndex)).IsLibrary And Not m.IsLibrary Then BareRefuse c.Module(c.VarModule(VarIndex)).Text(c.VarNode(VarIndex))
    If Not mSeenModule(c.VarModule(VarIndex)) Then
        mSeenModule(c.VarModule(VarIndex)) = True
        Want WANT_MODULE, c.VarModule(VarIndex)
    End If
    Set vm = c.Module(c.VarModule(VarIndex))
    If (vm.Flags(c.VarNode(VarIndex)) And DF_PERTHREAD) <> 0 Then
        ModuleVarRef = NewTmp(): Emit ModuleVarRef & " = getelementptr inbounds i8, ptr %tb, i64 " & (TB_OWN + c.VarThreadAt(VarIndex))
        Exit Function
    End If
    sym = c.VarSymbol(VarIndex)
    If c.VarModule(VarIndex) <> mIdx Then
        If InStr(mDeclared, "|" & LCase$(sym) & "|") = 0 Then
            Set vm = c.Module(c.VarModule(VarIndex))
            If IsBareArray(vm, c.VarNode(VarIndex)) Then
                mOut.AppendLine SymRef(sym) & " = external global " & Replace(BareStorage(vm, c.VarNode(VarIndex), False), " zeroinitializer", "")
            Else
            mOut.AppendLine SymRef(sym) & " = external global " & StorageType(vm.TypeId(c.VarNode(VarIndex))) & ", align " & _
                IIfL(IsInline(vm.TypeId(c.VarNode(VarIndex))), AlignOf(vm.TypeId(c.VarNode(VarIndex))), 8)
            End If
            mDeclared = mDeclared & LCase$(sym) & "|"
        End If
    End If
    ModuleVarRef = SymRef(sym)
End Function

Private Sub GenAssign(ByVal Node As Long)
    Dim target As Long, slot As String, ty As Long, v As String, vty As Long, ts As String
    Dim pi As Long, rty As Long, rts As String, prob As String
    target = Whole(m.A(Node))
    If HasSuffix(target) Then CheckSuffix target, TypeOfNode(target)
    If mProcFailed Then Exit Sub
    ' Enum.Member = value
    If EnumConst(target, prob) >= 0 Then Err1 target, "a constant cannot be changed": Exit Sub
    If prob <> "" Then Err1 target, prob: Exit Sub
    ' object.Property(args) = value, Property(args) = value inside its class
    If m.Kind(target) = ND_INDEX Then
        If ChangesCopy(target) Then Exit Sub
        If IsMidStatement(target) Then GenMidStatement Node: Exit Sub
        If IsVariantIndex(target) Then GenVariantStore target, m.B(Node), False: Exit Sub
        If m.Kind(m.A(target)) = ND_MEMBER Then
            If ModuleOfRef(m.A(m.A(target))) < 0 And Not IsUdtMember(m.A(target)) Then
                ' the member only gives an object: the value is for the object's default member
                If GivesOnlyObject(m.A(target)) Then GenDefaultLet target, m.B(Node): Exit Sub
                v = GenMemberCall(m.A(target), m.B(target), m.B(Node), PK_LET, False, rty, rts)
                Exit Sub
            End If
        End If
        pi = OwnProperty(m.A(target), PK_LET)
        If pi >= 0 Then
            v = GenCall(pi, m.B(target), Node, rty, rts, False, "", "", m.B(Node))
            Exit Sub
        End If
        If IsElementRef(target, True) Then GenPlaceAssign Node: Exit Sub
        If m.Kind(m.A(target)) = ND_NAME Then
            Select Case Unmarked(LCase$(m.Text(m.A(target))))
            Case "mid", "midb": GenMidStatement Node: Exit Sub
            End Select
        End If
        If Not GenMemStore(target, m.B(Node)) Then Err1 Node, "this cannot be assigned to (it is not an array, nor a property with arguments)"
        Exit Sub
    End If
    ' a = b for whole arrays
    Dim aty As Long, aw As Long, ai As Long, adm As Long, adn As Long
    If FindArrayVar(target, aty, aw, ai, adm, adn) Then GenArrayAssign Node: Exit Sub
    ' object.Property = value, Property = value inside its class
    If m.Kind(target) = ND_MEMBER Then
        If IsUdtMember(target) Then GenPlaceAssign Node: Exit Sub
        If ModuleOfRef(m.A(target)) < 0 Then
            If GivesOnlyObject(target) Then GenDefaultLet target, m.B(Node): Exit Sub
            v = GenMemberCall(target, 0, m.B(Node), PK_LET, False, rty, rts)
            Exit Sub
        End If
    End If
    pi = OwnProperty(target, PK_LET)
    If pi >= 0 Then
        v = GenCall(pi, 0, Node, rty, rts, False, "", "", m.B(Node))
        Exit Sub
    End If
    ' object = value (an object variable, or a Function that gives one, as Err): its default member
    ty = TypeOfNode(target)
    If c.IsClassType(ty) Then
        GenDefaultLet target, m.B(Node)
        Exit Sub
    End If
    If c.IsUdtType(ty) Then GenUdtAssign target, m.B(Node), ty: Exit Sub
    If m.Flags(Node) = 1 And Not (ty = TY_STRING Or ty = TY_VARIANT Or c.IsFixStr(ty) Or ty = TY_NONE) Then
        Err1 target, "Line Input needs a String or a Variant (" & AType(ty) & " is given)"
        Exit Sub
    End If
    ' the value first, then the target (as VB6 for plain variables)
    v = Eval(m.B(Node), vty, ts)
    If ty = TY_VARIANT And Not mProcFailed Then
        If vty <> TY_VARIANT Or MayRef(target) Then v = LetVariant(v, vty, ts, m.B(Node))
        If mProcFailed Then Exit Sub
        If Not LValueOf(target, slot, ty) Then Exit Sub
        If MayRef(target) Then
            CheckStatus RuntimeCallRaw("VarRefMove", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        ElseIf vty <> TY_VARIANT Then
            CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        ElseIf ts <> "" Then
            CheckStatus RuntimeCallRaw("VarLetMove", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        Else
            CheckStatus RuntimeCallRaw("VarLet", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        End If
        Exit Sub
    End If
    If Not LValueOf(target, slot, ty) Then Exit Sub
    If IsObj(ty) Then
        Err1 Node, "an object is given with Set (default members are not supported yet)"
    ElseIf ty = TY_STRING Then
        StoreString v, vty, ts, slot, m.B(Node)
    ElseIf c.IsFixStr(ty) Then
        StoreFixed v, vty, ts, slot, ty, m.B(Node), 0
    Else
        StoreConverted v, vty, slot, ty, m.B(Node)
    End If
End Sub

' ---- Variants (compiler/DESIGN.md "Variants")

' A Variant temporary of the statement that holds the value V as it is: an object stays an object. A Variant
' temporary is given back itself, a borrowed one copied. An array or a user-defined type is copied (a temporary's is
' taken over).
Private Function HoldVariant(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal Node As Long) As String
    Dim t As String, p As String, w As Long, o As String
    TimerSingle V, VTy, Node
    If VTy = TY_VARIANT And TempSlot <> "" Then HoldVariant = TempSlot: Exit Function
    If VTy <> TY_VARIANT Then
        w = c.VariantWord(VTy)
        If w < 0 Then Err1 Node, AType(VTy) & " cannot be put into a Variant": Exit Function
        If c.IsUdtType(VTy) Then
            t = NewTempSlot(SK_VARIANT)
            CheckStatus RuntimeCallRaw("VarFromType", "i64 " & PtrToInt(t) & ", i64 " & PtrToInt(V) & ", i64 " & _
                UdtInfoInt(VTy - TY_UDT) & ", i32 " & IIfL(TempSlot <> "", 1, 0), "")
            HoldVariant = t
            Exit Function
        End If
        If c.IsArrayType(VTy) Then
            If TempSlot = "" Then
                TempSlot = NewTempSlot(SK_ARRAY)
                CheckStatus RuntimeCallRaw("ArrCopy", "i64 " & PtrToInt(V), TempSlot)
                V = NewTmp(): Emit V & " = load ptr, ptr " & TempSlot & ", align 8"
            End If
            Emit "store ptr null, ptr " & TempSlot & ", align 8"
            HoldVariant = ArrayVariant(VTy, V)
            Exit Function
        End If
        If VTy = TY_STRING Then
            o = OwnedString(V, VTy, TempSlot, Node)
        ElseIf IsObj(VTy) Then
            If MayStand(VTy) Then V = HeldObject(V, VTy, TempSlot, ObjectType(), Node, TempSlot)
            o = V
            If TempSlot <> "" Then
                Emit "store ptr null, ptr " & TempSlot & ", align 8"
            ElseIf VTy <> TY_NOTHING Then
                AddRefValue V
            End If
        Else
            o = V
        End If
        If mProcFailed Then Exit Function
    End If
    t = NewTempSlot(SK_VARIANT)
    HoldVariant = t
    If VTy = TY_VARIANT Then
        CheckStatus RuntimeCallRaw("VarCopy", "i64 " & PtrToInt(t) & ", i64 " & PtrToInt(V), "")
        Exit Function
    End If
    If VTy = TY_DECIMAL Then
        p = NewTmp(): Emit p & " = or i128 " & o & ", " & w
        Emit "store i128 " & p & ", ptr " & t & ", align 8"
        Exit Function
    End If
    Emit "store i64 " & w & ", ptr " & t & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & t & ", i64 8"
    If IrType(VTy) <> "i64" And IrType(VTy) <> "ptr" And IrType(VTy) <> "double" Then Emit "store i64 0, ptr " & p & ", align 8"
    Emit "store " & IrType(VTy) & " " & o & ", ptr " & p & ", align 8"
End Function

' A Variant with the array V (a descriptor) of type Ty.
Private Function ArrayVariant(ByVal Ty As Long, ByVal V As String) As String
    Dim p As String
    ArrayVariant = NewVariant(c.VariantWord(Ty), PtrToInt(V))
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & ArrayVariant & ", i64 16"
    Emit "store i64 " & ElemInfo(c.ElemType(Ty)) & ", ptr " & p & ", align 8"
End Function

' The same for an assignment without Set: an object gives the value of its default member.
Private Function LetVariant(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal Node As Long) As String
    Dim t As String
    If IsObj(VTy) Then
        V = DefaultValue(V, VTy, Node, VTy, TempSlot)
        If mProcFailed Then Exit Function
    End If
    If VTy = TY_VARIANT Then
        t = NewTempSlot(SK_VARIANT)
        CheckStatus RuntimeCallRaw("VarLet", "i64 " & PtrToInt(t) & ", i64 " & PtrToInt(V), "")
        LetVariant = t
    Else
        LetVariant = HoldVariant(V, VTy, TempSlot, Node)
    End If
End Function

' A Variant with the type word Word and the value Value (Null, Empty, a missing argument).
Private Function NewVariant(ByVal Word As Long, ByVal Value As String) As String
    Dim p As String
    NewVariant = NewTempSlot(SK_VARIANT)
    Emit "store i64 " & Word & ", ptr " & NewVariant & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & NewVariant & ", i64 8"
    Emit "store i64 " & Value & ", ptr " & p & ", align 8"
End Function

' The value of the Variant at V as a number or Boolean of type ToTy (error 13, 6 or 94 when it has none). In the
' conversion functions (mExplicit) an Error value gives its number.
Private Function FromVariant(ByVal V As String, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim a As String, r As String, bits As Long
    If SmallNumber(ToTy) Then
        bits = ChosenAt(V)
        If bits >= 0 Then FromVariant = Convert(mChosenValue(bits), mChosenType(bits), ToTy, Node): Exit Function
    End If
    a = "i64 " & PtrToInt(V)
    Select Case ToTy
    Case TY_BOOLEAN
        FromVariant = RuntimeValue("VarToBoolean", a & ", i32 " & mExplicit & ", i32 0", "i16")
    Case TY_DOUBLE
        FromVariant = RuntimeValue("VarToDouble", a & ", i16 0, i32 " & mExplicit, "double")
    Case TY_DATE
        FromVariant = RuntimeValue("VarToDate", a & ", i32 " & mExplicit, "double")
    Case TY_SINGLE
        r = RuntimeValue("VarToDouble", a & ", i16 -1, i32 " & mExplicit, "double")
        FromVariant = ConvertFloat(r, TY_DOUBLE, TY_SINGLE)
    Case TY_CURRENCY
        FromVariant = RuntimeValue("VarToCurrency", a & ", i32 " & mExplicit, "i64")
    Case TY_DECIMAL
        FromVariant = RuntimeValue("VarToDecimal", a & ", i32 " & mExplicit, "i128")
    Case TY_LONG128
        FromVariant = RuntimeValue("VarToLong128", a & ", i32 " & mExplicit, "i128")
    Case TY_BYTE, TY_INTEGER, TY_LONG, TY_LONGLONG
        bits = 8 * c.StoreSize(ToTy)
        r = RuntimeValue("VarToWhole", a & ", i32 " & bits & ", i32 " & mExplicit, "i64")
        FromVariant = Convert(r, TY_LONGLONG, ToTy, Node)
    Case Else
        Err1 Node, "a Variant cannot be used as " & AType(ToTy) & " here"
        FromVariant = "0"
    End Select
End Function

' Stores a value into a String variable: the new value is owned (a temporary is moved, anything else
' copied), then the old value is freed.
Private Sub StoreString(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal Slot As String, ByVal Node As Long)
    Dim owned As String, old As String
    owned = OwnedString(V, VTy, TempSlot, Node)
    If owned = "" Then Exit Sub
    old = NewTmp()
    Emit old & " = load ptr, ptr " & Slot & ", align 8"
    Emit "store ptr " & owned & ", ptr " & Slot & ", align 8"
    RuntimeCallNoCheck "StrFree", "i64 " & PtrToInt(old)
End Sub

' A String value the receiver may keep: a temporary leaves its slot; a borrowed value is copied.
Private Function OwnedString(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal Node As Long) As String
    If VTy <> TY_STRING Then
        V = ToStringValue(V, VTy, TempSlot, Node)
        If V = "" Then Exit Function
        VTy = TY_STRING
    End If
    If TempSlot <> "" Then
        Emit "store ptr null, ptr " & TempSlot & ", align 8"
        OwnedString = V
    Else
        Dim r As String, t As String
        t = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(V), t)
        r = NewTmp()
        Emit r & " = load ptr, ptr " & t & ", align 8"
        Emit "store ptr null, ptr " & t & ", align 8"
        OwnedString = r
    End If
End Function

' Converts a number or Boolean to a String temporary (implicit CStr).
Private Function ToStringValue(ByVal V As String, ByVal VTy As Long, ByRef TempSlot As String, ByVal Node As Long) As String
    Dim t As String, r As String
    TimerSingle V, VTy, Node
    If VTy = c.ArrayOf(TY_BYTE) Then
        t = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrFromBytes", "i64 " & PtrToInt(V), t)
        r = NewTmp(): Emit r & " = load ptr, ptr " & t & ", align 8"
        TempSlot = t
        ToStringValue = r
        Exit Function
    End If
    If VTy < 0 Or c.IsUdtType(VTy) Then Err1 Node, AType(VTy) & " cannot be used as a String": Exit Function
    If c.IsClassType(VTy) Or VTy = TY_NOTHING Then
        ' an object where a String is needed: its default member
        V = DefaultValue(V, VTy, Node, VTy, TempSlot)
        If mProcFailed Then Exit Function
    End If
    If VTy = TY_STRING Then ToStringValue = V: Exit Function
    t = NewTempSlot()
    If VTy = TY_VARIANT Then
        CheckStatus RuntimeCallRaw("VarToStr", "i64 " & PtrToInt(V) & ", i32 " & mExplicit, t)
        r = NewTmp(): Emit r & " = load ptr, ptr " & t & ", align 8"
        TempSlot = t
        ToStringValue = r
        Exit Function
    End If
    If VTy = TY_BOOLEAN Then
        CheckStatus RuntimeCallRaw("StrFromBoolean", "i16 " & V, t)
    ElseIf IsInt(VTy) Then
        CheckStatus RuntimeCallRaw("StrFromLongLong", "i64 " & Convert(V, VTy, TY_LONGLONG, Node), t)
    ElseIf VTy = TY_CURRENCY Then
        CheckStatus RuntimeCallRaw("StrFromCurrency", "i64 " & V, t)
    ElseIf VTy = TY_DECIMAL Then
        CheckStatus RuntimeCallRaw("DecToStr", "i128 " & V, t)
    ElseIf VTy = TY_LONG128 Then
        CheckStatus RuntimeCallRaw("L128ToStr", "i128 " & V, t)
    ElseIf VTy = TY_DATE Then
        CheckStatus RuntimeCallRaw("StrFromDate", "double " & V, t)
    ElseIf IsFloat(VTy) Then
        r = V
        If VTy = TY_SINGLE Then r = Convert(V, VTy, TY_DOUBLE, Node)
        V = NewTmp(): Emit V & " = bitcast double " & r & " to i64"
        If VTy = TY_SINGLE Then r = "7" Else r = "15"
        CheckStatus RuntimeCallRaw("StrFromDouble", "i64 " & V & ", i32 " & r, t)
    Else
        Err1 Node, "this value cannot be turned into a String yet"
        Exit Function
    End If
    r = NewTmp()
    Emit r & " = load ptr, ptr " & t & ", align 8"
    TempSlot = t
    ToStringValue = r
End Function

Private Sub StoreConverted(ByVal V As String, ByVal VTy As Long, ByVal Slot As String, ByVal Ty As Long, ByVal Node As Long)
    Dim cv As String
    cv = Convert(V, VTy, Ty, Node)
    If cv = "" Then Exit Sub
    Emit "store " & IrType(Ty) & " " & cv & ", ptr " & Slot & ", align " & AlignOf(Ty)
End Sub

' Converts a value between the number types (and Boolean), with error 6 when it does not fit.
Private Function Convert(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim t As String, w As String
    If FromTy = ToTy Then Convert = V: Exit Function
    If FromTy = TY_VARIANT Then Convert = FromVariant(V, ToTy, Node): Exit Function
    If m.Kind(Node) = ND_ADDRESSOF Then
        Select Case ToTy
        Case TY_BOOLEAN, TY_BYTE, TY_INTEGER, TY_LONG
            Err1 Node, "AddressOf gives a LongPtr, too big for " & TypeName2(ToTy) & " (64-bit: use LongPtr)"
            Convert = "0"
            Exit Function
        End Select
    End If
    If FromTy < 0 Or ToTy < 0 Or c.IsUdtType(FromTy) Or c.IsUdtType(ToTy) Then
        Err1 Node, AType(FromTy) & " cannot be used as " & AType(ToTy)
        Convert = "0"
        Exit Function
    End If
    If (c.IsClassType(FromTy) Or FromTy = TY_NOTHING) And Not c.IsClassType(ToTy) Then
        ' an object where a value is needed: its default member
        Dim dty As Long, dts As String
        V = DefaultValue(V, FromTy, Node, dty, dts)
        If mProcFailed Then Convert = "0": Exit Function
        Convert = Convert(V, dty, ToTy, Node)
        Exit Function
    End If
    If FromTy = TY_STRING And IsNum(ToTy) Then
        Convert = TextToNumber(V, ToTy, Node)
        Exit Function
    End If
    If FromTy = TY_DATE And IsNum(ToTy) Then
        Convert = Convert(V, TY_DOUBLE, ToTy, Node)
        Exit Function
    End If
    If ToTy = TY_DATE And IsNum(FromTy) Then
        V = Convert(V, FromTy, TY_DOUBLE, Node)
        w = InDateRange(V)
        t = NewTmp(): Emit t & " = xor i1 " & w & ", true"
        RaiseIf t, 6
        Convert = V
        Exit Function
    End If
    If IsNum(FromTy) And IsNum(ToTy) And (FromTy = TY_LONG128 Or ToTy = TY_LONG128) Then
        Convert = ConvertLong128(V, FromTy, ToTy, Node)
        Exit Function
    End If
    If IsNum(FromTy) And IsNum(ToTy) And (FromTy = TY_DECIMAL Or ToTy = TY_DECIMAL) Then
        Convert = ConvertDecimal(V, FromTy, ToTy, Node)
        Exit Function
    End If
    If IsNum(FromTy) And IsNum(ToTy) And (FromTy = TY_CURRENCY Or ToTy = TY_CURRENCY) Then
        Convert = ConvertCurrency(V, FromTy, ToTy, Node)
        Exit Function
    End If
    If IsNum(FromTy) And IsNum(ToTy) And (IsFloat(FromTy) Or IsFloat(ToTy)) Then
        Convert = ConvertFloat(V, FromTy, ToTy)
        Exit Function
    End If
    If Not IsNum(FromTy) Or Not IsNum(ToTy) Then
        Err1 Node, AType(FromTy) & " cannot be used as " & AType(ToTy) & " yet"
        Convert = "0"
        Exit Function
    End If
    ' to Boolean: anything not 0 is True (-1)
    If ToTy = TY_BOOLEAN Then
        Dim nz As String
        nz = NewTmp(): Emit nz & " = icmp ne " & IrType(FromTy) & " " & V & ", 0"
        t = NewTmp(): Emit t & " = select i1 " & nz & ", i16 -1, i16 0"
        Convert = t
        Exit Function
    End If
    ' widen to i64 first
    If FromTy = TY_BYTE Then
        w = NewTmp(): Emit w & " = zext i8 " & V & " to i64"
    ElseIf FromTy = TY_LONGLONG Then
        w = V
    Else
        w = NewTmp(): Emit w & " = sext " & IrType(FromTy) & " " & V & " to i64"
    End If
    If ToTy = TY_LONGLONG Then Convert = w: Exit Function
    ' True into a Byte is 255, as VB6
    If FromTy = TY_BOOLEAN And ToTy = TY_BYTE Then
        t = NewTmp(): Emit t & " = trunc i64 " & w & " to i8"
        Convert = t
        Exit Function
    End If
    Dim lo As String, hi As String, c1 As String, c2 As String, bad As String
    Select Case ToTy
    Case TY_BYTE: lo = "0": hi = "255"
    Case TY_INTEGER: lo = "-32768": hi = "32767"
    Case TY_LONG: lo = "-2147483648": hi = "2147483647"
    End Select
    c1 = NewTmp(): Emit c1 & " = icmp slt i64 " & w & ", " & lo
    c2 = NewTmp(): Emit c2 & " = icmp sgt i64 " & w & ", " & hi
    bad = NewTmp(): Emit bad & " = or i1 " & c1 & ", " & c2
    RaiseIf bad, 6
    t = NewTmp(): Emit t & " = trunc i64 " & w & " to " & IrType(ToTy)
    Convert = t
End Function

' i1: the Double V is a Date, 0001-01-01 to 9999-12-31 (not for no number).
Private Function InDateRange(ByVal V As String) As String
    Dim a As String, b As String
    a = NewTmp(): Emit a & " = fcmp ogt double " & V & ", -693594.0"
    b = NewTmp(): Emit b & " = fcmp olt double " & V & ", 2958466.0"
    InDateRange = NewTmp(): Emit InDateRange & " = and i1 " & a & ", " & b
End Function

' Text to a number or Boolean (11-numbers.md "Text -> number"): Runtime.StrToInteger reads a whole number
' for 16 bits (Byte and Integer), 32 or 64; a Byte is then range-checked as any Integer. StrToDouble gives a
' Double's bits, for a Single those of the nearest Single.
Private Function TextToNumber(ByVal V As String, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim bits As Long, rs As String, r As String
    If ToTy = TY_BOOLEAN Then
        mTmp = mTmp + 1
        rs = "%res." & mTmp
        mAlloca.AppendLine "  " & rs & " = alloca i16, align 2"
        CheckStatus RuntimeCallRaw("StrToBoolean", "i64 " & PtrToInt(V), rs)
        r = NewTmp(): Emit r & " = load i16, ptr " & rs & ", align 2"
        TextToNumber = r
        Exit Function
    ElseIf ToTy = TY_CURRENCY Then
        TextToNumber = RuntimeValue("StrToCurrency", "i64 " & PtrToInt(V), "i64")
        Exit Function
    ElseIf ToTy = TY_DECIMAL Then
        TextToNumber = RuntimeValue("DecFromText", "i64 " & PtrToInt(V), "i128")
        Exit Function
    ElseIf ToTy = TY_LONG128 Then
        TextToNumber = RuntimeValue("L128FromText", "i64 " & PtrToInt(V), "i128")
        Exit Function
    ElseIf ToTy = TY_DATE Then
        TextToNumber = RuntimeValue("StrToDate", "i64 " & PtrToInt(V), "double")
        Exit Function
    ElseIf IsFloat(ToTy) Then
        mTmp = mTmp + 1
        rs = "%res." & mTmp
        mAlloca.AppendLine "  " & rs & " = alloca i64, align 8"
        If ToTy = TY_SINGLE Then r = "-1" Else r = "0"
        CheckStatus RuntimeCallRaw("StrToDouble", "i64 " & PtrToInt(V) & ", i16 " & r, rs)
        r = NewTmp(): Emit r & " = load double, ptr " & rs & ", align 8"
        If ToTy = TY_SINGLE Then
            rs = NewTmp(): Emit rs & " = fptrunc double " & r & " to float"
            r = rs
        End If
        TextToNumber = r
        Exit Function
    End If
    Select Case ToTy
    Case TY_BYTE, TY_INTEGER: bits = 16
    Case TY_LONG: bits = 32
    Case Else: bits = 64
    End Select
    mTmp = mTmp + 1
    rs = "%res." & mTmp
    mAlloca.AppendLine "  " & rs & " = alloca i64, align 8"
    CheckStatus RuntimeCallRaw("StrToInteger", "i64 " & PtrToInt(V) & ", i32 " & bits, rs)
    r = NewTmp(): Emit r & " = load i64, ptr " & rs & ", align 8"
    TextToNumber = Convert(r, TY_LONGLONG, ToTy, Node)
End Function

' ================================================================ calls

Private Sub GenCallStatement(ByVal Node As Long)
    Dim callee As Long, pi As Long, ty As Long, ts As String, nm As String, av As String
    callee = m.A(Node)
    If m.Kind(callee) = ND_NAME Then
        nm = LCase$(m.Text(callee))
        If c.Bare Then
            If m.IsLibrary And nm = "raisenumber" Then
                av = Eval(m.A(m.B(Node)), ty, ts)
                BareFail Convert(av, ty, TY_LONG, Node)
                Exit Sub
            ElseIf nm = "memcopy" Or nm = "memzero" Then
                If LowName(nm) Then
                    If nm = "memcopy" Then GenMemCopy Node Else GenMemZero Node
                    Exit Sub
                End If
            End If
        End If
        If m.IsLibrary Then
            If nm = "raisepending" Then
                Emit "store i32 1, ptr %status, align 4"
                EmitBr mStmtErr
                Exit Sub
            ElseIf nm = "memcopy" Then
                GenMemCopy Node
                Exit Sub
            ElseIf nm = "memzero" Then
                GenMemZero Node
                Exit Sub
            ElseIf nm = "objrelease" Or nm = "objaddref" Then
                GenObjRef Node, nm = "objrelease"
                Exit Sub
            ElseIf nm = "objdefault" Then
                GenObjDefault Node, 3
                Exit Sub
            ElseIf nm = "objinvoke" Then
                GenObjDefault Node, 4
                Exit Sub
            End If
        End If
        ' an atomic function as a statement: its result is not used
        nm = MadeHere(nm)
        If nm = "atomicadd" Or nm = "atomicexchange" Or nm = "atomiccompareexchange" Then
            av = EvalAtomic(Node, nm, ty)
            Exit Sub
        End If
    End If
    If m.Kind(callee) = ND_MEMBER Then
        If ModuleOfRef(m.A(callee)) < 0 Then
            GenMemberCall callee, m.B(Node), 0, PK_PLAIN, False, ty, ts
            Exit Sub
        End If
    End If
    pi = ResolveProc(callee)
    If pi < 0 Then Exit Sub
    Dim unused As String
    If StringsForm(pi, Node, ty, ts, unused) Then Exit Sub      ' Call InStr(a, b): the result is not used
    If m.B(Node) = 0 And c.Module(c.ProcModule(pi)).IsLibrary Then
        ' Randomize without a number: the time of day
        If Not HasCopy(pi) And c.Module(c.ProcModule(pi)).ModuleName = "Math" And c.Module(c.ProcModule(pi)).Text(c.ProcNode(pi)) = "Randomize" Then
            pi = c.NeedRuntime("Runtime", "RndSeedTimer")
        End If
    End If
    GenCall pi, m.B(Node), Node, ty, ts, False
End Sub

' The procedure a call names (Name or Module.Name), or -1 after an error.
Private Function ResolveProc(ByVal Callee As Long) As Long
    Dim amb As Boolean, mi As Long, i As Long
    ResolveProc = -1
    If m.Kind(Callee) = ND_LIBPROC Then
        ResolveProc = c.FindRuntime(m.Text(Callee), m.Text2(Callee))
    ElseIf m.Kind(Callee) = ND_NAME Then
        i = c.FindProc(m.Text(Callee), mIdx, amb)
        If amb Then Err1 Callee, "the name " & m.Text(Callee) & " is in more than one module; give the module name": Exit Function
        If i < 0 And m.Text(Callee) = "@Print" Then Err1 Callee, "Print needs an object to print on (Form1.Print ...) or a file (Print #number, ...)": Exit Function
        If i < 0 Then If c.HasProc(m.Text(Callee), mIdx) Then Err1 Callee, "the property " & m.Text(Callee) & " of this module has no Property Get": Exit Function
        If i < 0 Then
            ' (without its end the word is taken as the name of a procedure: Parser.EndsLater)
            Select Case LCase$(m.Text(Callee))
            Case "synclock", "asm": Err1 Callee, m.Text(Callee) & " without End " & m.Text(Callee)
            Case Else: Err1 Callee, "unknown procedure " & m.Text(Callee)
            End Select
            Exit Function
        End If
        ResolveProc = i
    ElseIf m.Kind(Callee) = ND_MEMBER Then
        mi = ModuleOfRef(m.A(Callee))
        If mi < 0 Then Err1 Callee, "a member of an object cannot be used here yet": Exit Function
        If Left$(m.Text(m.A(Callee)), 1) = STD_MARK Then
            ' the compiler's own text of a form also uses std-lib's inner modules
            i = c.FindRuntime(Mid$(m.Text(m.A(Callee)), 2), m.Text(Callee))
        Else
            i = c.FindProcQualified(mi, m.Text(Callee), mIdx)
        End If
        If i < 0 Then Err1 Callee, m.Text(m.A(Callee)) & " has no procedure " & m.Text(Callee): Exit Function
        ResolveProc = i
    Else
        Err1 Callee, "this call is not supported yet"
    End If
End Function

' The code that is being made counts as the project's own: what its author wrote, and the copies of procedures of the library.
Private Function FromProgram() As Boolean
    If mProc = 0 Then Exit Function
    If m.IsLibrary Then FromProgram = (m.IsCopied(mProc) And Not mVersion) Or mAsked Else FromProgram = Not Privileged()
End Function

' What a call of Pi reaches from here (Compilation.CopyFor). CalleeRef: its address from a table of an object; there it may be another class's, which stays.
Private Function ToCopy(ByVal Pi As Long, ByRef CalleeRef As String) As Long
    Dim t As String, u As String
    ToCopy = Pi
    If Not mVersion Then If Not FromProgram() Then Exit Function
    ToCopy = c.CopyFor(Pi, mVersion)
    If ToCopy = Pi Or CalleeRef = "" Then Exit Function
    NeedDeclare Pi: NeedDeclare ToCopy
    t = NewTmp(): Emit t & " = icmp eq ptr " & CalleeRef & ", " & SymRef(c.ProcSymbol(Pi))
    u = NewTmp(): Emit u & " = select i1 " & t & ", ptr " & SymRef(c.ProcSymbol(ToCopy)) & ", ptr " & CalleeRef
    CalleeRef = u
End Function

' The project's own code calls Pi, and has a changed copy of it.
Private Function HasCopy(ByVal Pi As Long) As Boolean
    If c.HasCopies Then If c.IsChanged(Pi) Then HasCopy = FromProgram()
End Function

' The procedure that a call of Pi with these arguments goes to: SearchTwin, and the project's copies.
Private Function CalledFor(ByVal Pi As Long, ByVal Args As Long, ByRef CalleeRef As String) As Long
    If c.HasCopies Then
        If HasCopy(Pi) Then CalledFor = ToCopy(Pi, CalleeRef): Exit Function
        ' (the project's CallByName finds its copies)
        If c.CopiedNames <> "|" Then If c.Module(c.ProcModule(Pi)).IsLibrary Then If c.Module(c.ProcModule(Pi)).Text(c.ProcNode(Pi)) = "CallByName" Then If FromProgram() Then Pi = c.NeedRuntime("Late", "CallCopyByName")
    End If
    CalledFor = SearchTwin(Pi, Args)
    If c.HasCopies Then CalledFor = ToCopy(CalledFor, CalleeRef)
End Function

' Calls procedure Pi with the argument chain Args. WantValue: the call is in an expression and must
' give a value. Returns the value (for a Function) with its type, and the temporary slot of a String or
' object result. A member of a class gets its object as MeVal (a procedure of this class called by its
' name gets Me), and is called through CalleeRef when given (a vtable slot). ValueNode is the value of
' a Property Let or Set: it goes to the last parameter.
Private Function GenCall(ByVal Pi As Long, ByVal Args As Long, ByVal Node As Long, ByRef ResTy As Long, _
    ByRef ResTemp As String, ByVal WantValue As Boolean, Optional ByVal CalleeRef As String = "", _
    Optional ByVal MeVal As String = "", Optional ByVal ValueNode As Long = 0) As String
    Dim pm As SourceModule, pn As Long, p As Long, a As Long, isFn As Boolean
    Dim argList As String, vals() As String, tys() As Long, temps() As String, n As Long, i As Long
    Dim isDecl As Boolean, ex() As Long, seq() As Long, pnode() As Long, k As Long, extra As Long, aw As Long, ai As Long, adm As Long, adn As Long
    Pi = CalledFor(Pi, Args, CalleeRef)
    Set pm = c.Module(c.ProcModule(Pi))
    pn = c.ProcNode(Pi)
    isFn = (pm.Flags(pn) And PF_FUNCTION) <> 0
    isDecl = c.ProcIsDeclare(Pi)
    If WantValue And Not isFn Then Err1 Node, pm.Text(pn) & " is a Sub and gives no value": Exit Function
    If pm.IsClass And MeVal = "" Then
        If c.ProcModule(Pi) <> mIdx Then Err1 Node, pm.Text(pn) & " is a member of a class and needs an object": Exit Function
        MeVal = "%me"
    End If
    If c.Bare Then If Not BareHas(Pi) Then BareRefuse IIfS(Left$(pm.Text(pn), 5) = "Files", "a statement for files", pm.Text(pn)): Exit Function
    If CalleeRef = "" Then
        NeedDeclare Pi
        CalleeRef = SymRef(c.ProcSymbol(Pi))
    End If
    If pm.IsLibrary And Not m.IsLibrary Then
        If (pm.ModuleName = "Visual" Or pm.ModuleName = "GtkVisual") And Args <> 0 Then
            If m.Text3(m.A(Args)) <> "draw" Then
                Select Case pm.Text(pn)
                Case "Line", "Scale": Err1 Node, pm.Text(pn) & " needs its places as (x1, y1)-(x2, y2)": Exit Function
                Case "Circle", "PSet": Err1 Node, pm.Text(pn) & " needs its place as (x, y)": Exit Function
                End Select
            End If
        End If
    End If
    ' the argument of each parameter (by position or by name)
    If ValueNode <> 0 Then extra = 1
    If Not MatchArgs(pm, pn, Args, extra, Node, ex, seq, pnode, n) Then Exit Function
    If pm.IsLibrary Then If pm.Text(pn) = "CallByName" Or pm.Text(pn) = "CallCopyByName" Then NoteByName ex(2)
    If pm.IsLibrary Then If pm.ModuleName = "ControlList" And pm.Text(pn) = "Add" Then NoteProgID ex(1)
    If isDecl Then GenCall = GenDeclCall(Pi, pm, pn, CalleeRef, ex, seq, pnode, n, Node, ResTy, ResTemp): Exit Function
    For i = 1 To n
        ex(i) = WithoutByVal(pm, pnode(i), ex(i))
    Next
    If mProcFailed Then Exit Function
    ReDim vals(0 To n): ReDim tys(0 To n): ReDim temps(0 To n)
    Dim fixSaved As String, lockMark As Long
    lockMark = mTempCount
    fixSaved = mFixBack: mFixBack = ""
    ' 1: work out every argument in the order written (left to right, names too), then the defaults and
    ' the value of a Property Let or Set, keeping temporaries in their slots
    For k = 1 To n
        i = seq(k)
        p = pnode(i)
        If (pm.Flags(p) And PM_PARAMARRAY) <> 0 And IsRest(ex(i)) Then
            If FindArrayVar(m.A(ex(i)), tys(i), aw, ai, adm, adn) Then If Not ArrayVarRef(m.A(ex(i)), vals(i), tys(i), aw, adm, adn, True) Then Exit Function
        ElseIf (pm.Flags(p) And PM_PARAMARRAY) <> 0 Then
            vals(i) = ParamValues(ex(i), Node)
        ElseIf ValueNode <> 0 And i = n Then
            mByCopy = True
            vals(i) = ArgValue(pm, p, ValueNode, tys(i), temps(i))
        ElseIf ex(i) <> 0 Then
            If m.Kind(ex(i)) = ND_MISSING Then
                If pm.Text3(p) <> "optional" Then Err1 ex(i), "the argument " & ArgName(pm, p) & " of " & ProcName(pm, pn) & " is not Optional and cannot be left out": Exit Function
                vals(i) = DefaultArg(pm, p, tys(i), temps(i))
            Else
                If pm.IsLibrary Then mBorrow = Not ChangedLater(ex, seq, k, n)
                vals(i) = ArgValue(pm, p, ex(i), tys(i), temps(i))
            End If
        Else
            If pm.Text3(p) <> "optional" Then Err1 Node, "the argument " & ArgName(pm, p) & " of " & ProcName(pm, pn) & " is missing": Exit Function
            vals(i) = DefaultArg(pm, p, tys(i), temps(i))
        End If
        If mProcFailed Then Exit Function
    Next
    ' 2: hand over ByVal Strings and objects (the callee owns them now), and build the argument list
    p = pm.A(pn)
    i = 0
    argList = "ptr %tb"
    If MeVal <> "" Then argList = argList & ", ptr " & MeVal
    Do While p <> 0
        i = i + 1
        argList = argList & ", "
        If (pm.Flags(p) And PM_BYVAL) <> 0 Then
            If Owns(pm.TypeId(p)) Then
                If temps(i) <> "" Then Emit "store ptr null, ptr " & temps(i) & ", align 8"
                argList = argList & "ptr " & vals(i)
            Else
                argList = argList & IrType(pm.TypeId(p)) & " " & vals(i)
            End If
        Else
            argList = argList & "ptr " & vals(i)
        End If
        p = pm.NextNode(p)
    Loop
    ' 3: the call
    Dim r As String
    Dim resSlot As String, s As String
    If isFn Then
        ResTy = pm.TypeId(pn)
        If Owns(ResTy) Then
            resSlot = NewTempSlot(SlotKindOf(ResTy))
        Else
            mTmp = mTmp + 1
            resSlot = "%res." & mTmp
            mAlloca.AppendLine "  " & resSlot & " = alloca " & IrType(ResTy) & ", align 8"
            Emit "store " & IrType(ResTy) & " " & ZeroOf(ResTy) & ", ptr " & resSlot & ", align 8"
        End If
        argList = argList & ", ptr " & resSlot
    End If
    s = NewTmp()
    Emit s & " = call i32 " & CalleeRef & "(" & argList & ")"
    CheckStatus s
    FixBack
    ReleaseLocks lockMark
    mFixBack = fixSaved
    If isFn Then
        If c.IsUdtType(ResTy) Or ResTy = TY_VARIANT Then
            ' the value is its temporary's storage
            ResTemp = resSlot
            GenCall = resSlot
            Exit Function
        End If
        r = NewTmp()
        Emit r & " = load " & IrType(ResTy) & ", ptr " & resSlot & ", align 8"
        If Owns(ResTy) Then ResTemp = resSlot
        GenCall = r
    End If
End Function

' Args is an array that ComTypes or ComServer gives a ParamArray as it is.
Private Function IsRest(ByVal Args As Long) As Boolean
    If Args = 0 Or Not m.IsLibrary Then Exit Function
    If m.Kind(m.A(Args)) = ND_NAME Then IsRest = (Left$(m.Text(m.A(Args)), 5) = "@rest")
End Function

' Working out an argument after the K-th in Seq might change the value of the K-th.
Private Function ChangedLater(Ex() As Long, Seq() As Long, ByVal K As Long, ByVal N As Long) As Boolean
    Dim j As Long
    For j = K + 1 To N
        If Ex(Seq(j)) <> 0 Then
            If MayChange(Ex(Seq(K)), Ex(Seq(j))) Then ChangedLater = True: Exit Function
        End If
    Next
End Function

' After a call: every String * n given ByRef gets the String the callee left (the LSet rule, as VB6), and an object variable
' given to a parameter of another class the object left there.
Private Sub FixBack()
    Dim e() As String, f() As String, k As Long, v As String
    If mFixBack = "" Then Exit Sub
    e = Split(mFixBack, "|")
    For k = 0 To UBound(e) - 1
        f = Split(e(k), ",")
        If CLng(f(1)) < 0 Then
            CheckStatus RuntimeCallRaw("ObjBack", "i64 " & PtrToInt(f(0)) & ", i64 " & ClassInfoInt(-CLng(f(1)) - 1) & ", i64 " & PtrToInt(f(2)), "")
            GoTo NextOne
        End If
        v = NewTmp(): Emit v & " = load ptr, ptr " & f(2) & ", align 8"
        CheckStatus RuntimeCallRaw("StrFixSet", "i64 " & PtrToInt(f(0)) & ", i64 " & f(1) & ", i64 " & PtrToInt(v) & ", i32 0", "")
NextOne:
    Next
End Sub

' An object variable of one class is given ByRef to a parameter of another. Every pair will do, as in VB6: whether the object fits is seen when it runs
' (error 13), in the call and again when the variable gets back what the procedure has left.
Private Function ObjectPair(ByVal A As Long, ByVal B As Long) As Boolean
    If A = B Or Not c.IsClassType(A) Or Not c.IsClassType(B) Then Exit Function
    ObjectPair = True
End Function

' The object variable at Addr (of type Ty) for a ByRef parameter of type ToTy: a slot with its object as one of that
' class; FixBack brings back what the callee leaves in it.
Private Function CastSlot(ByVal Addr As String, ByVal Ty As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim v As String, hold As String
    v = LoadPtr(Addr)
    v = HeldObject(v, Ty, "", ToTy, Node, hold)
    Emit "store ptr " & v & ", ptr " & hold & ", align 8"
    mFixBack = mFixBack & Addr & "," & (-(Ty - TY_CLASS) - 1) & "," & hold & "|"
    CastSlot = hold
End Function

' Matches the arguments Args of a call of procedure Pn (of module Pm) to its parameters, by position and
' by name (Name:=value). Count: the number of parameters; PNode(i): parameter i; Expr(i): its argument
' (0: not given; a left-out one is its ND_MISSING); Seq: every parameter in the order its argument is
' worked out, the arguments as written (left to right, owner 2026-12-10), then the ones not given.
' Extra 1: the last parameter takes the value of a Property Let or Set: it cannot be named, and it
' comes last. False after an error.
Private Function GivesArg(ByVal Args As Long) As Boolean
    Do While Args <> 0
        If m.Kind(m.A(Args)) <> ND_MISSING Then GivesArg = True: Exit Function
        Args = m.NextNode(Args)
    Loop
End Function

Private Function MatchArgs(ByVal Pm As SourceModule, ByVal Pn As Long, ByVal Args As Long, ByVal Extra As Long, _
    ByVal Node As Long, ByRef Expr() As Long, ByRef Seq() As Long, ByRef PNode() As Long, ByRef Count As Long) As Boolean
    Dim p As Long, a As Long, i As Long, j As Long, k As Long, n As Long, pos As Long, nm As String, x As Long, pa As Long
    p = Pm.A(Pn)
    Do While p <> 0: n = n + 1: p = Pm.NextNode(p): Loop
    Count = n
    ReDim Expr(0 To n): ReDim Seq(0 To n): ReDim PNode(0 To n)
    p = Pm.A(Pn)
    Do While p <> 0
        i = i + 1: PNode(i) = p
        If (Pm.Flags(p) And PM_PARAMARRAY) <> 0 Then pa = i
        p = Pm.NextNode(p)
    Loop
    If Extra > n Then Err1 Node, "too many arguments for " & ProcName(Pm, Pn): Exit Function
    If (Pm.Flags(Pn) And PF_NONAMED) <> 0 And HasNamedArg(Args) Then
        Err1 Node, Pm.Text(Pn) & " takes no named arguments (as VB6)": Exit Function
    End If
    If (Pm.Flags(Pn) And PF_ARGNEEDED) <> 0 And Not GivesArg(Args) Then
        nm = ""
        For i = 1 To n - Extra
            nm = nm & IIfS(i > 1, ", ", "") & ArgName(Pm, PNode(i))
        Next
        Err1 Node, Pm.Text(Pn) & " needs at least one of its arguments (" & nm & ")": Exit Function
    End If
    If pa > 0 And HasNamedArg(Args) Then Err1 Node, Pm.Text(Pn) & " has a ParamArray, so its arguments cannot be named (as VB6)": Exit Function
    a = Args
    Do While a <> 0
        x = m.A(a)
        If m.Kind(x) = ND_NAMEDARG Then
            nm = LCase$(m.Text(x))
            i = 0
            For j = 1 To n - Extra
                If LCase$(ArgName(Pm, PNode(j))) = nm Then i = j: Exit For
            Next
            If i = 0 Then Err1 x, Pm.Text(Pn) & " has no argument named " & m.Text(x): Exit Function
            If Expr(i) <> 0 Then Err1 x, "the argument " & ArgName(Pm, PNode(i)) & " of " & Pm.Text(Pn) & " is given twice": Exit Function
            Expr(i) = m.A(x)
        Else
            pos = pos + 1
            If pos = pa Then
                ' the ParamArray takes the arguments from here on: its Expr is their ND_ARG chain
                Expr(pa) = a
                k = k + 1: Seq(k) = pa
                Exit Do
            End If
            If pos > n - Extra Then Err1 Node, "too many arguments for " & ProcName(Pm, Pn): Exit Function
            i = pos
            Expr(i) = x
        End If
        k = k + 1
        Seq(k) = i
        a = m.NextNode(a)
    Loop
    For i = 1 To n - Extra
        If Expr(i) = 0 Then k = k + 1: Seq(k) = i
    Next
    If Extra = 1 Then Seq(n) = n
    MatchArgs = True
End Function

' The name a call gives parameter P (of module Pm): its own, or the one std-lib's UBE_ArgNames gives it.
Private Function ArgName(ByVal Pm As SourceModule, ByVal P As Long) As String
    If Pm.B(P) <> 0 Then ArgName = Pm.Text(Pm.B(P)) Else ArgName = Pm.Text(P)
End Function

' The name of procedure Pn of Pm for a message: the program wrote Replace where the library has ReplaceBinary (SearchTwin) or JoinAny.
Private Function ProcName(ByVal Pm As SourceModule, ByVal Pn As Long) As String
    ProcName = Pm.Text(Pn)
    If Not Pm.IsLibrary Then Exit Function
    Select Case ProcName
    Case "InStrBinary", "InStrRevBinary", "ReplaceBinary", "SplitBinary", "FilterBinary", "StrCompBinary": ProcName = Left$(ProcName, Len(ProcName) - 6)
    Case "StrConvUser": ProcName = "StrConv"
    Case "JoinAny", "FilterAny": ProcName = Left$(ProcName, Len(ProcName) - 3)
    End Select
End Function

' The named arguments of a built-in form with the parameters Names (lower case, separated by spaces):
' Expr(i) the argument of parameter i (0: not given). Without names the arguments go by position.
' False after an error.
Private Function BuiltinArgs(ByVal Args As Long, ByVal Names As String, ByVal Title As String, ByVal Node As Long, _
    ByRef Expr() As Long) As Boolean
    Dim nm() As String, n As Long, a As Long, i As Long, j As Long, pos As Long, x As Long
    nm = Split(Names, " ")
    n = UBound(nm) + 1
    ReDim Expr(0 To n)
    a = Args
    Do While a <> 0
        x = m.A(a)
        If m.Kind(x) = ND_NAMEDARG Then
            i = 0
            For j = 1 To n
                If nm(j - 1) = LCase$(m.Text(x)) Then i = j: Exit For
            Next
            If i = 0 Then Err1 x, Title & " has no argument named " & m.Text(x): Exit Function
            If Expr(i) <> 0 Then Err1 x, "the argument " & m.Text(x) & " of " & Title & " is given twice": Exit Function
            Expr(i) = m.A(x)
        Else
            pos = pos + 1
            If pos > n Then Err1 Node, "too many arguments for " & Title: Exit Function
            Expr(pos) = x
        End If
        a = m.NextNode(a)
    Loop
    BuiltinArgs = True
End Function

' The argument list Args has a named argument.
Private Function HasNamedArg(ByVal Args As Long) As Boolean
    Do While Args <> 0
        If m.Kind(m.A(Args)) = ND_NAMEDARG Then HasNamedArg = True: Exit Function
        Args = m.NextNode(Args)
    Loop
End Function

' One argument for parameter P: a value for ByVal (a String is made owned), an address for ByRef.
Private Function ArgValue(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long, ByRef Ty As Long, _
    ByRef TempSlot As String) As String
    Dim pty As Long, v As String, vty As Long, ts As String, slot As String, sty As Long
    Dim aty As Long, aw As Long, ai As Long, adm As Long, adn As Long, copy As Boolean, borrow As Boolean
    copy = mByCopy: mByCopy = False
    borrow = mBorrow: mBorrow = False
    pty = pm.TypeId(P)
    Expr = Whole(Expr)
    If c.IsArrayType(pty) Then
        ' a whole array (always ByRef): a variable is passed itself (the callee may ReDim it), an array an
        ' expression gives in its temporary
        If IsParams(Expr) Then Err1 Expr, "a ParamArray cannot be given to an array parameter (as VB6)": Exit Function
        If Not copy And FindArrayVar(Expr, aty, aw, ai, adm, adn) Then
            ' a member of an element: the arrays of its chain stay locked while the callee runs
            If Not ArrayVarRef(Expr, slot, sty, aw, adm, adn, True) Then Exit Function
            If aw <= 2 And IsFixedDecl(adm, adn) Then v = ArrDesc(slot, sty, aw, adm, adn)
            If mProcFailed Then Exit Function
            ArgValue = slot
        Else
            v = Eval(Expr, sty, ts)
            If mProcFailed Then Exit Function
            If Not c.IsArrayType(sty) Then Err1 Expr, "the argument " & ArgName(pm, P) & " must be an array (" & AType(sty) & " is given)": Exit Function
            If ts = "" Then
                ts = NewTempSlot(SK_ARRAY)
                CheckStatus RuntimeCallRaw("ArrCopy", "i64 " & PtrToInt(v), ts)
            End If
            ArgValue = ts
        End If
        If sty <> pty And pm.Text2(P) <> "any" Then
            Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
            Exit Function
        End If
        Ty = sty
        Exit Function
    End If
    If pty = TY_VARIANT Then
        ArgValue = VariantArg(pm, P, Expr, copy)
        Ty = TY_VARIANT
        Exit Function
    End If
    If pty = TY_STRING And pm.IsLibrary And (pm.Flags(P) And PM_BYVAL) = 0 Then
        ' std-lib takes text ByRef only to save a copy, and never changes it (but for Target of the Mid statement): any
        ' value will do, as for ByVal; the String a Variant holds is lent
        If TypeOfNode(Expr) <> TY_STRING And pm.Text(P) <> "Target" Then
            v = Eval(Expr, vty, ts)
            If mProcFailed Then Exit Function
            slot = NewTempSlot()
            If vty = TY_VARIANT And (borrow Or ts <> "") Then
                ArgValue = RuntimeValue("VarTextSlot", "i64 " & PtrToInt(v) & ", i64 " & PtrToInt(slot), "ptr")
            Else
                v = OwnedString(v, vty, ts, Expr)
                If mProcFailed Then Exit Function
                Emit "store ptr " & v & ", ptr " & slot & ", align 8"
                ArgValue = slot
            End If
            Ty = pty
            Exit Function
        End If
    End If
    If (pm.Flags(P) And PM_BYVAL) = 0 And Not c.IsUdtType(pty) And Not copy Then
        ' a String * n ByRef: the callee gets a String with its value, written back after the call
        If PlaceType(Expr, sty) Then
            If c.IsFixStr(sty) Then
                If pty <> TY_STRING Then
                    Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
                    Exit Function
                End If
                v = PlaceAddr(Expr, sty, True)
                If mProcFailed Then Exit Function
                ArgValue = FixedAsString(v, sty)
                Ty = TY_STRING
                Exit Function
            End If
        End If
    End If
    If (pm.Flags(P) And PM_BYVAL) = 0 And m.Kind(Expr) = ND_INDEX And Not copy Then
        If IsVariantIndex(Expr) And PlaceType(Expr, sty) Then
            Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
            Exit Function
        End If
        ' an element of an array variable ByRef: its own address; the array is locked until the
        ' statement ends, so that the callee cannot ReDim it away (error 10)
        If IsElementRef(Expr, True) Then
            If FindArrayVar(m.A(Expr), aty, aw, ai, adm, adn) Then sty = c.ElemType(aty)
            If sty = pty Or ObjectPair(sty, pty) Then
                ArgValue = ElemAddr(Expr, sty, True)
                If mProcFailed Then Exit Function
                If sty <> pty Then
                    If ElemsAsNew(m.A(Expr)) Then EnsureNewShared ArgValue, sty
                    ArgValue = CastSlot(ArgValue, sty, pty, Expr)
                End If
                Ty = pty
                Exit Function
            End If
            Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
            Exit Function
        End If
    End If
    If c.IsUdtType(pty) Then
        ' a user-defined type (always ByRef): storage is passed itself (locked like an element), a value
        ' a call gives in its temporary, anything else borrowed as a copy
        If PlaceType(Expr, sty) And Not copy Then
            If sty <> pty Then Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected": Exit Function
            ArgValue = PlaceAddr(Expr, sty, True)
        Else
            v = Eval(Expr, vty, ts)
            If mProcFailed Then Exit Function
            If vty = TY_VARIANT Then v = TypeInVariant(v, pty): vty = pty: ts = ""
            If vty <> pty Then Err1 Expr, "ByRef argument type mismatch: " & TypeName2(vty) & " given, " & TypeName2(pty) & " expected": Exit Function
            If ts = "" Then v = UdtTempCopy(v, pty)
            ArgValue = v
        End If
        Ty = pty
        Exit Function
    End If
    If (pm.Flags(P) And PM_BYVAL) <> 0 Then
        v = Eval(Expr, vty, ts)
        If mProcFailed Then Exit Function
        If vty = TY_VARIANT And pm.IsLibrary And pm.ModuleName = "Conversion" And pm.Text(P) = "Expression" Then mExplicit = 1
        If vty = TY_VARIANT And pm.IsLibrary And pm.Text3(P) = "optional" Then
            If (pm.ModuleName = "Strings" And pm.Text(P) = "Length") Or (pm.ModuleName = "Math" And pm.Text(P) = "Number") Then
                ' the Length of Mid and the Number of Rnd: a missing argument handed on counts as left out (as VB6)
                slot = DefaultArg(pm, P, sty, ts)
                slot = HoldVariant(slot, sty, ts, Expr)
                If mProcFailed Then Exit Function
                v = RuntimeValue("VarGiven", "i64 " & PtrToInt(v) & ", i64 " & PtrToInt(slot), "ptr")
            End If
        End If
        If pty = TY_STRING Then
            ' the callee owns its ByVal String: make sure the value is a temporary we may hand over
            If vty <> TY_STRING Then
                v = ToStringValue(v, vty, ts, Expr)
            ElseIf ts = "" Then
                Dim t As String
                t = NewTempSlot()
                CheckStatus RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(v), t)
                v = NewTmp()
                Emit v & " = load ptr, ptr " & t & ", align 8"
                ts = t
            End If
            TempSlot = ts
            ArgValue = v
        ElseIf IsObj(pty) Then
            ' the callee owns its ByVal object: an owned pointer of the parameter's class
            ArgValue = HeldObject(v, vty, ts, pty, Expr, TempSlot)
        Else
            ArgValue = Convert(v, vty, pty, Expr)
        End If
        mExplicit = 0
        Ty = pty
        Exit Function
    End If
    ' ByRef: a variable of the same type is passed itself; anything else as a copy
    If copy Then
        ' the value of a Property Let or Set
    ElseIf IsUdtMember(Expr) Then
        If PlaceType(Expr, sty) Then
            If sty = pty Or ObjectPair(sty, pty) Then
                ArgValue = PlaceAddr(Expr, sty, True)
                If mProcFailed Then Exit Function
                If sty <> pty Then ArgValue = CastSlot(ArgValue, sty, pty, Expr)
                Ty = pty
                Exit Function
            End If
            Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
            Exit Function
        End If
    ElseIf m.Kind(Expr) = ND_NAME Or m.Kind(Expr) = ND_MEMBER Then
        ' a WithEvents variable is given as a copy: a Set of the parameter does not change it (as VB6)
        If IsPlainVariable(Expr) And WithEventsField(Expr) < 0 Then
            If LValueOf(Expr, slot, sty) Then
                If sty = pty Then
                    If VarAsNew(Expr) Then v = Eval(Expr, sty, ts)      ' made before it is given
                    ArgValue = slot
                    Ty = sty
                    Exit Function
                ElseIf ObjectPair(sty, pty) Then
                    If VarAsNew(Expr) Then v = Eval(Expr, sty, ts)
                    ArgValue = CastSlot(slot, sty, pty, Expr)
                    Ty = pty
                    Exit Function
                End If
                Err1 Expr, "ByRef argument type mismatch: " & TypeName2(sty) & " given, " & TypeName2(pty) & " expected"
                Exit Function
            End If
            Exit Function
        End If
    End If
    v = Eval(Expr, vty, ts)
    If mProcFailed Then Exit Function
    If pty = TY_STRING Then
        Dim os As String, sl As String
        os = OwnedString(v, vty, ts, Expr)
        sl = NewTempSlot()
        Emit "store ptr " & os & ", ptr " & sl & ", align 8"
        ArgValue = sl
    ElseIf IsObj(pty) Then
        ' a copy in a temporary of the statement, released after the call (whatever the callee left in it)
        Dim ov As String
        ov = HeldObject(v, vty, ts, pty, Expr, sl)
        If mProcFailed Then Exit Function
        ' the callee reads the slot as a pointer of the parameter's class: store the cast pointer
        ' (the reference the slot holds is the object's, whichever of its pointers is stored)
        If sl = "" Then sl = NewTempSlot(SK_OBJECT)
        Emit "store ptr " & ov & ", ptr " & sl & ", align 8"
        ArgValue = sl
    Else
        mTmp = mTmp + 1
        sl = "%arg." & mTmp
        mAlloca.AppendLine "  " & sl & " = alloca " & IrType(pty) & ", align " & VarAlign(pty)
        StoreConverted v, vty, sl, pty, Expr
        ArgValue = sl
    End If
    Ty = pty
End Function

' ---- ByRef Variants (compiler/DESIGN.md "ByRef Variants")

' Node may be a reference to a variable of the caller: a ByRef Variant parameter, or an element of a ParamArray.
Private Function MayRef(ByVal Node As Long) As Boolean
    Dim i As Long
    If m.Kind(Node) = ND_INDEX Then
        If m.B(Node) <> 0 Then MayRef = IsParams(m.A(Node))
    ElseIf m.Kind(Node) = ND_NAME Then
        i = FindLocal(m.Text(Node))
        If i >= 0 Then MayRef = (mLRef(i) And mLType(i) = TY_VARIANT)
    End If
End Function

' Node is a ParamArray (the whole array).
Private Function IsParams(ByVal Node As Long) As Boolean
    Dim i As Long
    Node = Whole(Node)
    If m.Kind(Node) <> ND_NAME Then Exit Function
    i = FindLocal(m.Text(Node))
    If i >= 0 Then IsParams = (mLRef(i) And mLType(i) <> TY_VARIANT)
End Function

' IsMissing(P) of a ParamArray P: whether it has no elements.
Private Function NoneGiven(ByVal Pi As Long, ByVal Args As Long, ByRef Result As String) As Boolean
    Dim v As String, ty As Long, ts As String, z As String
    If Args = 0 Then Exit Function
    If Not c.Module(c.ProcModule(Pi)).IsLibrary Then Exit Function
    If LCase$(c.Module(c.ProcModule(Pi)).Text(c.ProcNode(Pi))) <> "ismissing" Or Not IsParams(m.A(Args)) Then Exit Function
    v = EvalArray(m.A(Args), ty, ts)
    v = RuntimeValue("ArrTotal", "i64 " & PtrToInt(v), "i64")
    z = NewTmp(): Emit z & " = icmp eq i64 " & v & ", 0"
    Result = NewTmp(): Emit Result & " = sext i1 " & z & " to i16"
    NoneGiven = True
End Function

' The Variant at Addr, which may be a reference, as one to read: itself, or one that shows what it refers to (borrowed).
Private Function ViewOf(ByVal Addr As String) As String
    Dim view As String, r As String, w As String, a As String, z As String, look As String, done As String, v As String
    mTmp = mTmp + 1
    view = "%view." & mTmp
    r = "%viewp." & mTmp
    mAlloca.AppendLine "  " & view & " = alloca [3 x i64], align 16"
    mAlloca.AppendLine "  " & r & " = alloca ptr, align 8"
    Emit "store ptr " & Addr & ", ptr " & r & ", align 8"
    w = NewTmp(): Emit w & " = load i16, ptr " & Addr & ", align 8"
    a = NewTmp(): Emit a & " = and i16 " & w & ", 16384"
    z = NewTmp(): Emit z & " = icmp eq i16 " & a & ", 0"
    look = NewLabel(): done = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & done & ", label %" & look
    StartBlock look
    v = RuntimeValue("VarView", "i64 " & PtrToInt(Addr) & ", i64 " & PtrToInt(view), "ptr")
    Emit "store ptr " & v & ", ptr " & r & ", align 8"
    EmitBr done
    StartBlock done
    ViewOf = NewTmp(): Emit ViewOf & " = load ptr, ptr " & r & ", align 8"
End Function

' A new reference to the variable at Addr (type word Word, type info Info).
Private Function RefTo(ByVal Word As Long, ByVal Addr As String, ByVal Info As String) As String
    mTmp = mTmp + 1
    RefTo = "%ref." & mTmp
    mAlloca.AppendLine "  " & RefTo & " = alloca [3 x i64], align 16"
    StoreRef RefTo, Word, Addr, Info
End Function

Private Sub StoreRef(ByVal Dst As String, ByVal Word As Long, ByVal Addr As String, ByVal Info As String)
    Dim p As String
    Emit "store i64 " & (16384 + Word) & ", ptr " & Dst & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & Dst & ", i64 8"
    Emit "store ptr " & Addr & ", ptr " & p & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & Dst & ", i64 16"
    Emit "store i64 " & Info & ", ptr " & p & ", align 8"
End Sub

' The variable, element or member Expr was declared As New.
Private Function VarAsNew(ByVal Expr As Long) As Boolean
    Dim i As Long, amb As Boolean, mi As Long
    If m.Kind(Expr) = ND_NAME Then
        i = FindLocal(m.Text(Expr))
        If i >= 0 Then VarAsNew = mLNew(i): Exit Function
        i = OwnField(m.Text(Expr))
        If i >= 0 Then VarAsNew = (m.Flags(c.FieldNode(mIdx, i)) And DF_NEW) <> 0: Exit Function
        i = c.FindVar(m.Text(Expr), mIdx, amb)
    ElseIf m.Kind(Expr) = ND_MEMBER Then
        mi = ModuleOfRef(m.A(Expr))
        If mi < 0 Then Exit Function
        i = c.FindVarQualified(mi, m.Text(Expr), mIdx)
    Else
        Exit Function
    End If
    If i >= 0 Then VarAsNew = (c.Module(c.VarModule(i)).Flags(c.VarNode(i)) And DF_NEW) <> 0
End Function

' The variable, element or member Expr for a ByRef Variant: its address when it is a Variant (Kind 2; 3 when that may be a
' reference itself), else a new reference to it (Kind 1). Kind 0: it is no storage, and its value is given. The arrays it
' is an element of stay locked until the statement ends.
Private Function RefArg(ByVal Expr As Long, ByRef Kind As Long) As String
    Dim ty As Long, addr As String, aty As Long, w As Long, i As Long, dm As Long, dn As Long, v As String, ts As String, n As Long, b As String
    Kind = 0
    If FindArrayVar(Expr, aty, w, i, dm, dn) Then
        If IsParams(Expr) Then Exit Function
        If c.VariantWord(aty) < 0 Then Err1 Expr, AType(aty) & " cannot be put into a Variant": Exit Function
        If Not ArrayVarRef(Expr, addr, aty, w, dm, dn, True) Then Exit Function
        If w <= 2 And IsFixedDecl(dm, dn) Then v = ArrDesc(addr, aty, w, dm, dn)
        If mProcFailed Then Exit Function
        Kind = 1
        RefArg = RefTo(c.VariantWord(aty), addr, ElemInfo(c.ElemType(aty)))
        Exit Function
    End If
    If IsVariantIndex(Expr) Then
        If Not PlaceType(Expr, ty) Then Exit Function
        addr = VariantHolder(Expr, True, n, b)
        If mProcFailed Then Exit Function
        RefArg = VariantItem(addr, n, b, True, "VarElemRef")
        Kind = 3
        Exit Function
    ElseIf m.Kind(Expr) = ND_INDEX Then
        If Not IsElementRef(Expr, True) Then Exit Function
        If Not PlaceType(Expr, ty) Then Exit Function
        addr = ElemAddr(Expr, ty, True)
        If mProcFailed Then Exit Function
        If IsObj(ty) And ElemsAsNew(m.A(Expr)) Then EnsureNewShared addr, ty
    ElseIf IsUdtMember(Expr) Then
        If Not PlaceType(Expr, ty) Then Exit Function
        addr = PlaceAddr(Expr, ty, True)
    ElseIf m.Kind(Expr) = ND_NAME Or m.Kind(Expr) = ND_MEMBER Then
        If Not IsPlainVariable(Expr) Then Exit Function
        If WithEventsField(Expr) >= 0 Then Exit Function
        If VarAsNew(Expr) Then v = Eval(Expr, ty, ts)       ' made before it is referred to
        If Not LValueOf(Expr, addr, ty) Then Exit Function
    Else
        Exit Function
    End If
    If mProcFailed Then Exit Function
    If ty = TY_VARIANT Then
        RefArg = addr
        If MayRef(Expr) Then Kind = 3 Else Kind = 2
        Exit Function
    End If
    Kind = 1
    If c.IsFixStr(ty) Then
        ' the callee gets a String with its value, written back after the call
        ts = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrFromFixed", "i64 " & PtrToInt(addr) & ", i64 " & c.FixLen(ty), ts)
        mFixBack = mFixBack & addr & "," & c.FixLen(ty) & "," & ts & "|"
        RefArg = RefTo(8, ts, "0")
        Exit Function
    End If
    If c.VariantWord(ty) < 0 Then Err1 Expr, AType(ty) & " cannot be put into a Variant": Exit Function
    RefArg = RefTo(c.VariantWord(ty), addr, ElemInfo(ty))
End Function

' The array of a ParamArray (its slot, a temporary) with the arguments from the ND_ARG Args on: references to variables,
' the values of everything else, and the Error value of a missing argument for one left out. Copies: no references (CallNew).
Private Function ParamValues(ByVal Args As Long, ByVal Node As Long, Optional ByVal Copies As Boolean) As String
    Dim n As Long, a As Long, b As String, p As String, d As String, data As String, k As Long, kind As Long, x As Long
    Dim v As String, vty As Long, ts As String, q As String
    n = ChainCount(m, Args)
    mTmp = mTmp + 1
    b = "%bounds." & mTmp
    mAlloca.AppendLine "  " & b & " = alloca [2 x i64], align 8"
    Emit "store i64 0, ptr " & b & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & b & ", i64 8"
    Emit "store i64 " & (n - 1) & ", ptr " & p & ", align 8"
    ParamValues = NewTempSlot(SK_ARRAY)
    CheckStatus RuntimeCallRaw("ArrNew", "i64 1, i64 24, i64 5, i64 0, i64 0, i64 " & PtrToInt(b), ParamValues)
    d = NewTmp(): Emit d & " = load ptr, ptr " & ParamValues & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 48"
    data = NewTmp(): Emit data & " = load ptr, ptr " & p & ", align 8"
    a = Args
    Do While a <> 0
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & data & ", i64 " & (24 * k)
        x = Whole(m.A(a))
        If m.Kind(x) = ND_MISSING Then
            Emit "store i64 10, ptr " & p & ", align 8"
            q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & p & ", i64 8"
            Emit "store i64 2147614724, ptr " & q & ", align 8"
        Else
            kind = 0
            If Not Copies Then v = RefArg(x, kind)
            If mProcFailed Then Exit Function
            If kind = 0 Then
                v = Eval(x, vty, ts)
                If mProcFailed Then Exit Function
                v = HoldVariant(v, vty, ts, x)
                If mProcFailed Then Exit Function
                EmitUdtMove p, v, TY_VARIANT
            ElseIf kind = 2 Then
                StoreRef p, 12, v, "0"
            Else
                CheckStatus RuntimeCallRaw("VarRefOf", "i64 " & PtrToInt(p) & ", i64 " & PtrToInt(v), "")
            End If
        End If
        k = k + 1
        a = m.NextNode(a)
    Loop
End Function

' The argument Expr of a Variant parameter: a variable ByRef itself or a reference to it; else a temporary with the value,
' an object staying an object (ByVal: what it holds belongs to the callee). The value of a Set must be an object.
Private Function VariantArg(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long, ByVal Copy As Boolean) As String
    Dim v As String, vty As Long, ts As String, p2 As String, kind As Long
    If (pm.Flags(P) And PM_BYVAL) = 0 Then
        If IsParams(Expr) And Not pm.IsLibrary Then Err1 Expr, "a ParamArray cannot be given to a ByRef Variant parameter (as VB6; ByVal takes a copy)": Exit Function
        If Not Copy Then
            VariantArg = RefArg(Expr, kind)
            If mProcFailed Or kind <> 0 Then Exit Function
        End If
    End If
    v = Eval(Expr, vty, ts)
    If mProcFailed Then Exit Function
    If Expr = mSetValue Then CheckSetValue v, vty, Expr: If mProcFailed Then Exit Function
    If pm.IsLibrary And pm.ModuleName = "Information" Then
        ' VarType, IsArray and their kin look at an array or a Type without a copy of it
        If c.IsArrayType(vty) Or c.IsUdtType(vty) Then
            If c.VariantWord(vty) < 0 Then Err1 Expr, AType(vty) & " cannot be put into a Variant": Exit Function
            VariantArg = NewVariant(c.VariantWord(vty), "0")
            p2 = NewTmp(): Emit p2 & " = getelementptr inbounds i8, ptr " & VariantArg & ", i64 16"
            If c.IsArrayType(vty) Then vty = c.ElemType(vty)
            Emit "store i64 " & ElemInfo(vty) & ", ptr " & p2 & ", align 8"
            Exit Function
        ElseIf vty = TY_VARIANT And ts = "" Then
            VariantArg = NewTempSlot(SK_VARIANT)
            CheckStatus RuntimeCallRaw("VarLook", "i64 " & PtrToInt(VariantArg) & ", i64 " & PtrToInt(v), "")
            Exit Function
        End If
    End If
    VariantArg = HoldVariant(v, vty, ts, Expr)
End Function

' The value of a Set into a Variant must be an object (a Variant without one: error 424).
Private Sub CheckSetValue(ByVal V As String, ByVal VTy As Long, ByVal Node As Long)
    Dim o As String
    ' (a caller outside may give anything to a member of an interface that the program implements: ComTypes.WriteThunk)
    If m.ComKind <> 0 And VTy = TY_VARIANT Then Exit Sub
    If VTy = TY_VARIANT Then
        o = RuntimeValue("VarNeedObject", "i64 " & PtrToInt(V), "ptr")
    ElseIf Not IsObj(VTy) Then
        Err1 Node, "Set needs an object (" & AType(VTy) & " is given)"
    End If
End Sub

' The Mid statement, Mid(Target, Start[, Length]) = Replacement (10-strings.md): Replacement is written
' over Target in place by Runtime.StrMidAssign; MidB counts bytes (StrMidBAssign). Target is a String variable, element or member.
Private Sub GenMidStatement(ByVal Node As Long)
    Dim target As Long, a As Long, cnt As Long, x As Long, ok As Boolean, rty As Long, rts As String, v As String, fn As String
    target = m.A(Node)
    fn = IIf(Unmarked(LCase$(m.Text(m.A(target)))) = "midb", "MidBAssign", "MidAssign")
    If HasNamedArg(m.B(target)) Then Err1 Node, "the Mid statement takes no named arguments (as VB6)": Exit Sub
    a = m.B(target)
    Do While a <> 0
        If m.Kind(m.A(a)) = ND_MISSING Then cnt = 9
        cnt = cnt + 1
        a = m.NextNode(a)
    Loop
    If cnt < 2 Or cnt > 3 Then Err1 Node, "the Mid statement is Mid(variable, start[, length]) = text": Exit Sub
    x = m.A(m.B(target))
    Select Case m.Kind(x)
    Case ND_NAME, ND_MEMBER
        ok = IsPlainVariable(x) Or IsUdtMember(x)
    Case ND_INDEX
        If ChangesCopy(x) Then Exit Sub
        ok = IsElementRef(x, True) Or IsVariantIndex(x)
    End Select
    If ok And TypeOfNode(x) = TY_VARIANT Then
        v = GenCall(c.NeedRuntime("VariantFns", "Var" & fn), m.B(target), Node, rty, rts, False, "", "", m.B(Node))
        Exit Sub
    End If
    If ok Then ok = (TypeOfNode(x) = TY_STRING Or c.IsFixStr(TypeOfNode(x)))
    If Not ok Then Err1 Node, "the Mid statement needs a String or Variant variable": Exit Sub
    v = GenCall(c.NeedRuntime("Runtime", "Str" & fn), m.B(target), Node, rty, rts, False, "", "", m.B(Node))
End Sub

' Mid(...) = is the statement also where a variable is named Mid, as in VB6. (VB6 has no elements of an array Mid at all; here they are meant where
' the statement cannot be: with one index, or a first one that is no text variable.)
Private Function IsMidStatement(ByVal Target As Long) As Boolean
    Dim a As Long, x As Long, ty As Long
    If m.Kind(m.A(Target)) <> ND_NAME Then Exit Function
    Select Case Unmarked(LCase$(m.Text(m.A(Target))))
    Case "mid", "midb"
    Case Else: Exit Function
    End Select
    a = m.B(Target)
    If a = 0 Then Exit Function
    If m.NextNode(a) = 0 Then Exit Function
    x = m.A(a)
    If m.Kind(x) <> ND_NAME And m.Kind(x) <> ND_MEMBER And m.Kind(x) <> ND_INDEX Then Exit Function
    If OwnProperty(m.A(Target), PK_LET) >= 0 Then Exit Function
    ty = TypeOfNode(x)
    IsMidStatement = (ty = TY_STRING Or ty = TY_VARIANT Or c.IsFixStr(ty))
End Function

Private Function IsPlainVariable(ByVal Expr As Long) As Boolean
    Dim i As Long, amb As Boolean, mi As Long
    If m.Kind(Expr) = ND_NAME Then
        i = FindLocal(m.Text(Expr))
        If i >= 0 Then IsPlainVariable = (mLConst(i) = 0): Exit Function
        If OwnField(m.Text(Expr)) >= 0 Then IsPlainVariable = True: Exit Function
        i = c.FindVar(m.Text(Expr), mIdx, amb)
        If i >= 0 Then IsPlainVariable = Not c.VarIsConst(i)
    ElseIf m.Kind(Expr) = ND_MEMBER Then
        mi = ModuleOfRef(m.A(Expr))
        If mi >= 0 Then
            i = c.FindVarQualified(mi, m.Text(Expr), mIdx)
            If i >= 0 Then IsPlainVariable = Not c.VarIsConst(i)
        End If
    End If
End Function

' The value of a missing Optional argument.
Private Function DefaultArg(ByVal pm As SourceModule, ByVal P As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim pty As Long, cv As String, cty As Long, v As String, sl As String
    pty = pm.TypeId(P)
    Ty = pty
    If IsObj(pty) Then
        ' an Optional object can only default to Nothing
        If pm.A(P) <> 0 Then
            If pm.Kind(pm.A(P)) <> ND_NOTHING Then Err1 mProc, "the default value of " & pm.Text(P) & " must be Nothing": Exit Function
        End If
        If (pm.Flags(P) And PM_BYVAL) <> 0 Then DefaultArg = "null" Else DefaultArg = NewTempSlot(SK_OBJECT)
        Exit Function
    End If
    If pty = TY_VARIANT And pm.A(P) = 0 Then
        DefaultArg = NewVariant(10, "2147614724")      ' missing: the Error value &H80020004
        Exit Function
    End If
    If pm.A(P) <> 0 Then
        If Not ConstValue(pm, pm.A(P), cv, cty, 0, False) Then
            Err1 mProc, "the default value of " & pm.Text(P) & " is not a constant"
            Exit Function
        End If
    Else
        If pty = TY_STRING Then cty = TY_STRING: cv = "" Else cty = pty: cv = "0"
        If IsFloat(pty) Then cv = "0000000000000000"
        If pm.IsLibrary And m.CompareText Then
            ' a left-out Compare argument is what the module says
            If LCase$(pm.Text(P)) = "compare" Then cv = "1"
        End If
        If pty = TY_DECIMAL Then cv = "0|0"
    End If
    If pty = TY_VARIANT Then
        If cty = TY_STRING Then v = StringConst(cv) Else v = NumOperand(cv, cty)
        DefaultArg = HoldVariant(v, cty, "", mProc)
        Exit Function
    End If
    If pty = TY_STRING Then
        If cty <> TY_STRING Then Err1 mProc, "the default value of " & pm.Text(P) & " is not a String": Exit Function
        v = StringConst(cv)
        sl = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(v), sl)
        If (pm.Flags(P) And PM_BYVAL) <> 0 Then
            v = NewTmp()
            Emit v & " = load ptr, ptr " & sl & ", align 8"
            TempSlot = sl
            DefaultArg = v
        Else
            DefaultArg = sl
        End If
    Else
        If cty <> pty Then
            If Not c.ConstConvert(cv, cty, pty) Then Err1 mProc, "the default value of " & pm.Text(P) & " does not fit its type": Exit Function
        End If
        v = NumOperand(cv, pty)
        If (pm.Flags(P) And PM_BYVAL) <> 0 Then
            DefaultArg = v
        Else
            mTmp = mTmp + 1
            sl = "%arg." & mTmp
            mAlloca.AppendLine "  " & sl & " = alloca " & IrType(pty) & ", align " & VarAlign(pty)
            Emit "store " & IrType(pty) & " " & v & ", ptr " & sl & ", align 8"
            DefaultArg = sl
        End If
    End If
End Function

' CallNew Target(arguments): every argument becomes a copy the new thread owns, an object is shared (owner,
' 2026-12-26). The arguments are worked out first, each into a Variant that owns it (OwnedBox); then they move
' into the block std-lib's ThreadArgs makes, and ThreadStart gets the block with the address of an entry function
' written for this call (WriteThunk). The value is the new thread's Thread object (owned by a temporary).
Private Function GenCallNew(ByVal Node As Long, ByRef ResTy As Long, ByRef ResTemp As String) As String
    Dim pi As Long, pm As SourceModule, pn As Long, n As Long, i As Long, k As Long, tk As Long, callee As Long
    Dim p As String, cls As Long, slot As Long, fn As String, mv As String, kind As Long, isMember As Boolean, isDecl As Boolean
    Dim box() As String, tys() As Long, ex() As Long, seq() As Long, pnode() As Long, x As Long, word As Long, info As String
    ResTy = TY_LONG: GenCallNew = "0"
    tk = c.FindModule("Thread", -1)
    If tk < 0 Then c.Lacks "the class Thread"
    callee = m.A(Node)
    If m.Kind(callee) = ND_MEMBER Then isMember = (ModuleOfRef(m.A(callee)) < 0)
    If isMember Then
        p = EvalReceiver(m.A(callee), m.B(Node), 0, cls)
        If mProcFailed Then Exit Function
        If cls < 0 Then GenCallNew = GenCallNewLate(p, cls = -2, m.Text(callee), m.B(Node), ResTemp): ResTy = TY_CLASS + tk: Exit Function
        kind = PK_PLAIN
        pi = MemberTarget(callee, p, cls, kind, False, slot, fn, mv)
        If mProcFailed Then Exit Function
    Else
        pi = ResolveProc(callee)
    End If
    If pi < 0 Then Exit Function
    If c.HasCopies Then pi = ToCopy(pi, fn)
    Set pm = c.Module(c.ProcModule(pi))
    pn = c.ProcNode(pi)
    isDecl = c.ProcIsDeclare(pi)
    If pm.IsClass And Not isMember Then
        If c.ProcModule(pi) <> mIdx Then Err1 Node, pm.Text(pn) & " is a member of a class and needs an object": Exit Function
        mv = "%me"
    End If
    ' what the result is in a Variant
    info = "0"
    If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then
        If pm.TypeId(pn) <> TY_VARIANT Then word = c.VariantWord(pm.TypeId(pn))
        If word < 0 Then Err1 Node, AType(pm.TypeId(pn)) & " cannot be put into a Variant": Exit Function
        If c.IsArrayType(pm.TypeId(pn)) Then
            info = ElemInfo(c.ElemType(pm.TypeId(pn)))
        ElseIf c.IsUdtType(pm.TypeId(pn)) Then
            info = ElemInfo(pm.TypeId(pn))
        End If
    End If
    If Not MatchArgs(pm, pn, m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    Dim byv() As Boolean, own As Long, va As Boolean
    own = n
    If isDecl Then
        va = SpreadArgs(pm, ex, seq, pnode, byv, own, n)
    Else
        For i = 1 To n
            ex(i) = WithoutByVal(pm, pnode(i), ex(i))
        Next
        If mProcFailed Then Exit Function
    End If
    ReDim box(0 To n): ReDim tys(0 To n)
    If mv <> "" Then
        ' the object lives until the thread has ended
        AddRefValue mv
        box(0) = NewVariant(9, PtrToInt(mv))
    End If
    ' the arguments in the order written, then the ones not given
    For k = 1 To n
        i = seq(k)
        x = ex(i)
        If pnode(i) = 0 Then
            If m.Kind(x) = ND_MISSING Then Err1 Node, "an argument for the ParamArray of a Declare cannot be left out": Exit Function
            box(i) = DeclBox(pm, 0, x, byv(i), tys(i))
        ElseIf (pm.Flags(pnode(i)) And PM_PARAMARRAY) <> 0 Then
            tys(i) = pm.TypeId(pnode(i))
            p = ParamValues(x, Node, True)
            If mProcFailed Then Exit Function
            box(i) = HoldVariant(LoadPtr(p), tys(i), p, Node)
        Else
            If x <> 0 Then
                If m.Kind(x) = ND_MISSING Then
                    If pm.Text3(pnode(i)) <> "optional" Then Err1 x, "the argument " & ArgName(pm, pnode(i)) & " of " & ProcName(pm, pn) & " is not Optional and cannot be left out": Exit Function
                    x = 0
                End If
            ElseIf pm.Text3(pnode(i)) <> "optional" Then
                Err1 Node, "the argument " & ArgName(pm, pnode(i)) & " of " & ProcName(pm, pn) & " is missing": Exit Function
            End If
            If isDecl Then box(i) = DeclBox(pm, pnode(i), x, byv(i), tys(i)) Else box(i) = OwnedBox(pm, pnode(i), x, tys(i))
        End If
        If mProcFailed Then Exit Function
    Next
    ' the target: a method through its vtable and a Declare through its address, both found on this thread
    NeedDeclare pi
    If isDecl Then
        fn = RuntimeValue("DeclAddress", "ptr " & DeclSlotName(pi) & ", i64 " & PtrToInt(StringConst(pm.Text2(pn))) & _
            ", i64 " & PtrToInt(StringConst(pm.Text3(pn))), "i64")
    ElseIf fn <> "" Then
        fn = PtrToInt(fn)
    End If
    Dim blk As String, bp As String, thunk As String
    blk = RuntimeValue("ThreadArgs", "i64 " & (n + 1), "i64")
    bp = NewTmp(): Emit bp & " = inttoptr i64 " & blk & " to ptr"
    If fn <> "" Then
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & bp & ", i64 16"
        Emit "store i64 " & fn & ", ptr " & p & ", align 8"
    End If
    For i = 0 To n
        If box(i) <> "" Then
            p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & bp & ", i64 " & (TA_ARGS + 24 * i)
            EmitUdtMove p, box(i), TY_VARIANT
            If i > 0 Then NoteInterface p, tys(i)
        End If
    Next
    mThunks = mThunks + 1
    thunk = m.SymbolName & ".callnew." & mThunks
    If isDecl Then
        WriteDeclThunk thunk, pm, pn, pnode, byv, tys, own, n, va
    Else
        WriteThunk thunk, pi, pm, pn, pnode, tys, n, fn <> "", mv <> ""
    End If
    If mProcFailed Then Exit Function
    ' (when the thread cannot start, ThreadStart frees the block)
    ResTemp = NewTempSlot(SK_OBJECT)
    CheckStatus RuntimeCallRaw("ThreadStart", "i64 " & PtrToInt(SymRef(thunk)) & ", i64 " & blk & ", i64 " & word & ", i64 " & info, ResTemp)
    ResTy = TY_CLASS + tk
    GenCallNew = LoadPtr(ResTemp)
End Function

Private Function LoadPtr(ByVal Slot As String) As String
    LoadPtr = NewTmp()
    Emit LoadPtr & " = load ptr, ptr " & Slot & ", align 8"
End Function

' The argument at P of a new thread is an object of type Ty. Of a class of a type library that is noted for SysCross.GiveArgs: 1 at +2, its info at +16.
Private Sub NoteInterface(ByVal P As String, ByVal Ty As Long)
    Dim q As String
    If c.ComLevel <> 2 Or c.TargetLinux Or Not c.IsClassType(Ty) Then Exit Sub
    If Ty = ObjectType() Then Exit Sub
    If Not Travels(Ty) Then Exit Sub
    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & P & ", i64 2"
    Emit "store i16 1, ptr " & q & ", align 2"
    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & P & ", i64 16"
    Emit "store i64 " & ClassInfoInt(Ty - TY_CLASS) & ", ptr " & q & ", align 8"
End Sub

' CallNew Obj.Name(Args) where only the running program knows the class of Obj (the address of a Variant when InVariant): std-lib's
' LateStart copies the arguments, and the new thread finds the member (LateRun).
Private Function GenCallNewLate(ByVal Obj As String, ByVal InVariant As Boolean, ByVal Name As String, ByVal Args As Long, ByRef ResTemp As String) As String
    Dim list As String, n As Long, names As String, nn As Long, fixSaved As String, t As TextBuilder, sym As String, lockMark As Long
    lockMark = mTempCount
    fixSaved = mFixBack: mFixBack = ""
    NoteLate LCase$(Name)
    list = LateArgs(Args, n, names, nn)
    If mProcFailed Then Exit Function
    sym = "@" & Mid$(SymRef(m.SymbolName & ".callnew.late"), 2)
    If InStr(mDeclared, "|callnew.late|") = 0 Then
        mDeclared = mDeclared & "callnew.late|"
        NeedDeclare c.NeedRuntime("Runtime", "ThreadEnter")
        NeedDeclare c.NeedRuntime("Runtime", "ThreadExit")
        NeedDeclare c.NeedRuntime("Late", "LateRun")
        Set t = New TextBuilder
        t.AppendLine "define internal " & IIfS(c.TargetLinux, "ptr ", "i32 ") & sym & "(ptr %blk) #0 {"
        t.AppendLine "  %tbslot = alloca i64, align 8"
        t.AppendLine "  %bi = ptrtoint ptr %blk to i64"
        t.AppendLine "  %s0 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadEnter"))) & "(ptr null, i64 %bi, ptr %tbslot)"
        t.AppendLine "  %tbi = load i64, ptr %tbslot, align 8"
        t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
        t.AppendLine "  %s1 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Late", "LateRun"))) & "(ptr %tb, i64 %bi)"
        t.AppendLine "  %s2 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadExit"))) & "(ptr %tb, i32 %s1, i64 %bi)"
        t.AppendLine "  ret " & IIfS(c.TargetLinux, "ptr null", "i32 0")
        t.AppendLine "}"
        mFuncs.Append t.ToText()
    End If
    If InVariant Then Obj = RuntimeValue("VarObject", "i64 " & PtrToInt(Obj), "i64") Else Obj = PtrToInt(Obj)
    ResTemp = NewTempSlot(SK_OBJECT)
    CheckStatus RuntimeCallRaw("LateStart", "i64 " & PtrToInt(sym) & ", i64 " & Obj & ", i64 " & PtrToInt(LateSite(Name)) & ", i64 " & PtrToInt(list) & _
        ", i32 " & n & ", i64 " & names & ", i32 " & nn, ResTemp)
    GenCallNewLate = LoadPtr(ResTemp)
    FixBack
    ReleaseLocks lockMark
    mFixBack = fixSaved
End Function

' A Variant temporary that owns a copy of the argument Expr (0: not given) of parameter P, as a value of the parameter's
' type. Ty is that type.
Private Function OwnedBox(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long, ByRef Ty As Long) As String
    Dim v As String, vty As Long, ts As String, h As String
    Ty = pm.TypeId(P)
    If Expr = 0 Then
        v = DefaultArg(pm, P, vty, ts)
        If mProcFailed Then Exit Function
        If Ty = TY_VARIANT Then OwnedBox = v: Exit Function
        If (pm.Flags(P) And PM_BYVAL) = 0 Then
            ' the default of a ByRef parameter is an address
            h = v
            v = NewTmp(): Emit v & " = load " & IrType(Ty) & ", ptr " & h & ", align 8"
            If Owns(Ty) Then ts = h
        End If
        Expr = mProc
    Else
        Expr = Whole(Expr)
        v = Eval(Expr, vty, ts)
        If mProcFailed Then Exit Function
    End If
    If c.IsUdtType(Ty) And vty = TY_VARIANT Then v = TypeInVariant(v, Ty): vty = Ty: ts = ""
    If c.IsUdtType(Ty) Or c.IsArrayType(Ty) Then
        If vty <> Ty Then Err1 Expr, "the argument " & ArgName(pm, P) & " must be " & AType(Ty) & " (" & AType(vty) & " is given)": Exit Function
    ElseIf Ty = TY_STRING Then
        v = OwnedString(v, vty, ts, Expr)
        If mProcFailed Then Exit Function
        OwnedBox = NewVariant(8, PtrToInt(v))
        Exit Function
    ElseIf IsObj(Ty) Then
        v = HeldObject(v, vty, ts, Ty, Expr, h)
        vty = Ty: ts = h
    ElseIf Ty <> TY_VARIANT Then
        v = Convert(v, vty, Ty, Expr)
        vty = Ty: ts = ""
    End If
    If mProcFailed Then Exit Function
    OwnedBox = HoldVariant(v, vty, ts, Expr)
End Function

' The function a new thread starts in: it calls the target with the arguments in the block (compiler/DESIGN.md "Threads")
' and the place for the result in the thread record. Everything else is std-lib's, in ThreadEnter and ThreadExit.
Private Sub WriteThunk(ByVal Sym As String, ByVal Pi As Long, ByVal pm As SourceModule, ByVal pn As Long, ByRef PNode() As Long, _
    ByRef Tys() As Long, ByVal N As Long, ByVal ByAddress As Boolean, ByVal WithMe As Boolean)
    Dim t As TextBuilder, i As Long, args As String, a As String, rty As Long, callee As String
    Set t = New TextBuilder
    NeedDeclare c.NeedRuntime("Runtime", "ThreadEnter")
    NeedDeclare c.NeedRuntime("Runtime", "ThreadExit")
    t.AppendLine "define internal " & IIfS(c.TargetLinux, "ptr ", "i32 ") & SymRef(Sym) & "(ptr %blk) #0 {"
    t.AppendLine "  %tbslot = alloca i64, align 8"
    t.AppendLine "  %bi = ptrtoint ptr %blk to i64"
    t.AppendLine "  %s0 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadEnter"))) & "(ptr null, i64 %bi, ptr %tbslot)"
    t.AppendLine "  %tbi = load i64, ptr %tbslot, align 8"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    args = "ptr %tb"
    If WithMe Then
        t.AppendLine "  %mep = getelementptr inbounds i8, ptr %blk, i64 " & (TA_ARGS + 8)
        t.AppendLine "  %me = load ptr, ptr %mep, align 8"
        args = args & ", ptr %me"
    End If
    For i = 1 To N
        t.AppendLine "  %b" & i & " = getelementptr inbounds i8, ptr %blk, i64 " & (TA_ARGS + 24 * i)
        a = "%f" & i
        If Tys(i) = TY_VARIANT Then
            a = "%b" & i
        ElseIf Tys(i) = TY_DECIMAL Then
            ' a Decimal is its Variant without the type word
            a = "%b" & i
            t.AppendLine "  store i16 0, ptr " & a & ", align 8"
        Else
            t.AppendLine "  " & a & " = getelementptr inbounds i8, ptr %b" & i & ", i64 8"
        End If
        If c.IsUdtType(Tys(i)) Then
            t.AppendLine "  %a" & i & " = load ptr, ptr " & a & ", align 8"
            a = "%a" & i
        End If
        args = args & ", "
        If (pm.Flags(PNode(i)) And PM_BYVAL) <> 0 And Tys(i) <> TY_VARIANT Then
            t.AppendLine "  %a" & i & " = load " & IrType(Tys(i)) & ", ptr " & a & ", align 8"
            ' the target owns its ByVal Strings and objects
            If Owns(Tys(i)) Then t.AppendLine "  store ptr null, ptr " & a & ", align 8"
            args = args & IrType(Tys(i)) & " %a" & i
        Else
            args = args & "ptr " & a
        End If
    Next
    If ByAddress Then
        t.AppendLine "  %fnp = getelementptr inbounds i8, ptr %blk, i64 16"
        t.AppendLine "  %fn = load ptr, ptr %fnp, align 8"
        callee = "%fn"
    Else
        NeedDeclare Pi
        callee = SymRef(c.ProcSymbol(Pi))
    End If
    If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then
        rty = pm.TypeId(pn)
        t.AppendLine "  %rec = load ptr, ptr %blk, align 8"
        If rty = TY_VARIANT Or rty = TY_DECIMAL Then i = TR_RESULT Else i = TR_RESULT + 8
        t.AppendLine "  %resp = getelementptr inbounds i8, ptr %rec, i64 " & i
        If c.IsUdtType(rty) Then
            t.AppendLine "  %res = load ptr, ptr %resp, align 8"
        Else
            t.AppendLine "  %res = getelementptr inbounds i8, ptr %resp, i64 0"
        End If
        t.AppendLine "  %s1 = call i32 " & callee & "(" & args & ", ptr %res)"
        If rty = TY_DECIMAL Then t.AppendLine "  store i16 14, ptr %res, align 8"
    Else
        t.AppendLine "  %s1 = call i32 " & callee & "(" & args & ")"
    End If
    t.AppendLine "  %s2 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadExit"))) & "(ptr %tb, i32 %s1, i64 %bi)"
    t.AppendLine "  ret " & IIfS(c.TargetLinux, "ptr null", "i32 0")
    t.AppendLine "}"
    mFuncs.Append t.ToText()
End Sub

' ================================================================ calls of Declares
' compiler/DESIGN.md "Declares in programs". Every argument is worked out first (GetDeclArg), in the order written; right before the
' call those that the other side sees in another form are converted (HandOver, std-lib's Declares), and after it they go back.

' Calls the Declare Pi (at CalleeRef; a program's one is found at the first call). Ex, Seq, PNode and N as MatchArgs gives them.
Private Function GenDeclCall(ByVal Pi As Long, ByVal pm As SourceModule, ByVal pn As Long, ByVal CalleeRef As String, ByRef Ex() As Long, _
    ByRef Seq() As Long, ByRef PNode() As Long, ByVal N As Long, ByVal Node As Long, ByRef ResTy As Long, ByRef ResTemp As String) As String
    Dim ars() As DeclArg, byv() As Boolean, k As Long, i As Long, total As Long, va As Boolean, isFn As Boolean
    Dim fixSaved As String, frame As String, args As String, types As String, nInt As Long, nFloat As Long, r As String, it As String
    Dim here As Boolean, outer As Boolean, lockMark As Long
    isFn = (pm.Flags(pn) And PF_FUNCTION) <> 0
    lockMark = mTempCount
    fixSaved = mFixBack: mFixBack = ""
    va = SpreadArgs(pm, Ex, Seq, PNode, byv, N, total)
    outer = mHere: here = IsVbRuntime(pm.Text2(pn)): mHere = here
    ReDim ars(0 To total)
    For k = 1 To total
        i = Seq(k)
        If Ex(i) = 0 Then
            If pm.Text3(PNode(i)) <> "optional" Then Err1 Node, "the argument " & ArgName(pm, PNode(i)) & " of " & ProcName(pm, pn) & " is missing": Exit Function
            DefaultDeclArg pm, PNode(i), ars(i)
        ElseIf m.Kind(Ex(i)) = ND_MISSING Then
            If PNode(i) = 0 Then Err1 Node, "an argument for the ParamArray of a Declare cannot be left out": Exit Function
            If pm.Text3(PNode(i)) <> "optional" Then Err1 Ex(i), "the argument " & ArgName(pm, PNode(i)) & " of " & ProcName(pm, pn) & " is not Optional and cannot be left out": Exit Function
            DefaultDeclArg pm, PNode(i), ars(i)
        Else
            GetDeclArg pm, PNode(i), Ex(i), byv(i), ChangedLater(Ex, Seq, k, total), ars(i)
        End If
        If mProcFailed Then Exit Function
    Next
    mHere = outer           ' (this call may be in an argument of another one)
    If here Then
        GenDeclCall = GenVbRuntime(pm, pn, ars, total, Node, ResTy)
        If GenDeclCall <> "" Or mProcFailed Then
            FixBack
            ReleaseLocks lockMark
            mFixBack = fixSaved
            Exit Function
        End If
    End If
    If IsGtkDeclare(Pi) Then
        CalleeRef = RuntimeValue("GtkAddress", "ptr " & DeclSlotName(Pi) & ", i64 " & PtrToInt(StringConst(pm.Text2(pn))) & _
            ", i64 " & PtrToInt(StringConst(pm.Text3(pn))), "ptr")
    ElseIf IsLoadedDeclare(Pi) Then
        ' the library is loaded and the entry found at the first call
        CalleeRef = RuntimeValue("DeclAddress", "ptr " & DeclSlotName(Pi) & ", i64 " & PtrToInt(StringConst(pm.Text2(pn))) & _
            ", i64 " & PtrToInt(StringConst(pm.Text3(pn))), "ptr")
    End If
    If isFn Then
        ResTy = pm.TypeId(pn)
        If ResTy = TY_VARIANT Then
            ResTemp = NewTempSlot(SK_VARIANT)
            args = "ptr sret([24 x i8]) align 8 " & ResTemp
            types = "ptr"
            nInt = 1
        End If
    End If
    mWide = (pm.Flags(pn) And PF_UNICODE) <> 0
    For i = 1 To total
        If ars(i).Kind <> DA_PLAIN And frame = "" Then frame = NewTempSlot(SK_DECL)
        If va And i = N Then it = types             ' (the parameters before the ...)
        HandOver ars(i), frame, args, types, nInt, nFloat
        If mProcFailed Then Exit Function
    Next
    mWide = False
    If va Then
        If total < N Then it = types
        If it <> "" Then it = it & ", "
        it = " (" & it & "...)"
    End If
    If IsGtkDeclare(Pi) And Right$(pm.Text2(pn), 1) <> "*" Then
        r = EmitGtkCall(Pi, pm, pn, ars, total, ResTy, isFn, Node)
    Else
        r = EmitDeclCall(ResTy, isFn, it, CalleeRef, args)
    End If
    If IsLoadedDeclare(Pi) Then If Not IsGtkDeclare(Pi) Then RuntimeCallNoCheck "DeclDone", ""
    If isFn Then
        GenDeclCall = r
        If ResTy = TY_VARIANT Then
            GenDeclCall = ResTemp
        ElseIf ResTy = TY_STRING Then
            ResTemp = NewTempSlot()
            CheckStatus RuntimeCallRaw("DeclResult", "i64 " & PtrToInt(r) & ", i32 " & IIfL((pm.Flags(pn) And PF_UNICODE) <> 0, 1, 0), ResTemp)
            GenDeclCall = LoadPtr(ResTemp)
        ElseIf IsObj(ResTy) Then
            ' the reference is the caller's
            ResTemp = NewTempSlot(SK_OBJECT)
            Emit "store ptr " & r & ", ptr " & ResTemp & ", align 8"
        End If
    End If
    If frame <> "" Then CheckStatus RuntimeCallRaw("DeclBack", "ptr " & frame, "")
    FixBack
    ReleaseLocks lockMark
    mFixBack = fixSaved
End Function

' Lib is VB6's own runtime library, whose procedures for memory many programs declare. No program needs that file here: the compiler
' makes them itself, on every system (vb6-lang/30-runtime-helpers.md "Memory access").
Private Function IsVbRuntime(ByVal Lib As String) As Boolean
    Lib = LCase$(Lib)
    IsVbRuntime = (Lib = "msvbvm60" Or Lib = "msvbvm60.dll")
End Function

' The call of procedure Pn of VB6's runtime library with the arguments Ars: its value (a Sub: "0"), or "" when there is no such
' procedure here (error 453 when the call runs). Texts, Types and arrays are given as they are.
Private Function GenVbRuntime(ByVal pm As SourceModule, ByVal pn As Long, ByRef Ars() As DeclArg, ByVal Total As Long, ByVal Node As Long, ByRef ResTy As Long) As String
    Dim nm As String, bits As Long, need As Long, what As Long, v As String, w As String, it As String
    nm = LCase$(pm.Text3(pn))
    need = 2
    Select Case nm
    Case "getmem1", "putmem1": bits = 8
    Case "getmem2", "putmem2": bits = 16
    Case "getmem4", "putmem4": bits = 32
    Case "getmem8", "putmem8": bits = 64
    Case "getmemstr": what = 1
    Case "getmemobj": what = 2
    Case "getmemvar": what = 3
    Case "putmemstr": what = 4
    Case "putmemobj": what = 5
    Case "putmemvar": what = 6
    Case "setmemobj": what = 7
    Case "setmemvar": what = 8
    Case "varptr": need = 1
    Case Else: Exit Function
    End Select
    ' (a Double, Currency or Date is often given to PutMem8 as two Longs)
    If nm = "putmem8" And Total = 3 Then need = 3
    If Total <> need Then Err1 Node, pm.Text(pn) & " needs " & need & IIfS(need = 1, " argument", " arguments"): Exit Function
    GenVbRuntime = "0"
    If nm = "varptr" Then
        v = ArgBits(Ars(1), 64)
    ElseIf what <> 0 Then
        CheckStatus RuntimeCallRaw("DeclMemory", "i32 " & what & ", i64 " & ArgBits(Ars(1), 64) & ", i64 " & ArgBits(Ars(2), 64), "")
    Else
        it = "i" & bits
        If Left$(nm, 1) = "g" Then
            w = ArgPlace(Ars(1))
            v = NewTmp(): Emit v & " = load " & it & ", ptr " & w & ", align 1"
            w = ArgPlace(Ars(2))
        Else
            w = ArgPlace(Ars(1))
            If need = 3 Then
                v = NewTmp(): Emit v & " = zext i32 " & ArgBits(Ars(2), 32) & " to i64"
                it = NewTmp(): Emit it & " = shl i64 " & ArgBits(Ars(3), 64) & ", 32"
                nm = NewTmp(): Emit nm & " = or i64 " & v & ", " & it
                v = nm: it = "i64"
            Else
                v = ArgBits(Ars(2), bits)
            End If
        End If
        Emit "store " & it & " " & v & ", ptr " & w & ", align 1"
        v = ""
    End If
    If (pm.Flags(pn) And PF_FUNCTION) = 0 Then Exit Function
    ' the others give an HRESULT: 0
    ResTy = pm.TypeId(pn)
    it = IrType(ResTy)
    If ResTy = TY_VARIANT Or ResTy = TY_STRING Or IsObj(ResTy) Or it = "ptr" Then Err1 Node, pm.Text(pn) & " gives a number: declare it As LongPtr": Exit Function
    If v = "" Then v = "0"
    If Left$(it, 1) <> "i" Then
        GenVbRuntime = NewTmp(): Emit GenVbRuntime & " = sitofp i64 " & v & " to " & it
    ElseIf it = "i64" Then
        GenVbRuntime = v
    Else
        GenVbRuntime = NewTmp(): Emit GenVbRuntime & " = " & IIfS(it = "i128", "sext", "trunc") & " i64 " & v & " to " & it
    End If
End Function

' The argument A as a whole number of Bits bits: a floating-point one's own bits, a pointer's address, a smaller one widened.
Private Function ArgBits(ByRef A As DeclArg, ByVal Bits As Long) As String
    Dim it As String, v As String, n As Long, t As String, k As Long
    If A.Kind <> DA_PLAIN Then
        it = "ptr": v = A.Value
    Else
        k = InStr(A.Value, " ")
        it = Left$(A.Value, k - 1): v = Mid$(A.Value, k + 1)
    End If
    Select Case it
    Case "ptr": v = PtrToInt(v): n = 64
    Case "float": t = NewTmp(): Emit t & " = bitcast float " & v & " to i32": v = t: n = 32
    Case "double": t = NewTmp(): Emit t & " = bitcast double " & v & " to i64": v = t: n = 64
    Case Else: n = CLng(Mid$(it, 2))
    End Select
    ArgBits = v
    If n = Bits Then Exit Function
    ArgBits = NewTmp()
    Emit ArgBits & " = " & IIfS(n > Bits, "trunc", IIfS(n = 8, "zext", "sext")) & " i" & n & " " & v & " to i" & Bits
End Function

Private Function ArgPlace(ByRef A As DeclArg) As String
    Dim v As String
    If A.Kind <> DA_PLAIN Then ArgPlace = A.Value: Exit Function
    If Left$(A.Value, 4) = "ptr " Then ArgPlace = Mid$(A.Value, 5): Exit Function
    v = ArgBits(A, 64)
    ArgPlace = NewTmp()
    Emit ArgPlace & " = inttoptr i64 " & v & " to ptr"
End Function

' The call itself: the value it gives. VarTypes: the types of a C varargs function's own parameters, " (ptr, ...)".
Private Function EmitDeclCall(ByVal ResTy As Long, ByVal IsFn As Boolean, ByVal VarTypes As String, ByVal Callee As String, ByVal Args As String) As String
    If IsFn And ResTy <> TY_VARIANT Then
        EmitDeclCall = NewTmp()
        Emit EmitDeclCall & " = call " & IrType(ResTy) & VarTypes & " " & Callee & "(" & Args & ")"
    Else
        Emit "call void" & VarTypes & " " & Callee & "(" & Args & ")"
    End If
End Function

' A call of GTK from any thread: the arguments are put in a block, 8 bytes each, behind a place for the result; GTK's own thread makes the call from it
' (GtkWord), which std-lib's GtkCross arranges. Lib "~gtk" waits for it, "~gtk>" does not. (Lib "~gtk*" is called where the program is.)
Private Function EmitGtkCall(ByVal Pi As Long, ByVal pm As SourceModule, ByVal pn As Long, ByRef Ars() As DeclArg, ByVal Total As Long, ByVal ResTy As Long, _
    ByVal IsFn As Boolean, ByVal Node As Long) As String
    Dim i As Long, k As Long, b As String, v As String, it As String, sends As Boolean
    sends = (Right$(pm.Text2(pn), 1) = ">")
    If sends And IsFn Then Err1 Node, ProcName(pm, pn) & " gives a result: it has to be waited for": Exit Function
    mTmp = mTmp + 1
    b = "%gtk." & mTmp
    mAlloca.AppendLine "  " & b & " = alloca [" & Total + 1 & " x i64], align 8"
    For i = 1 To Total
        If Ars(i).Kind <> DA_PLAIN Then Err1 Node, ProcName(pm, pn) & " takes numbers and addresses only": Exit Function
        v = Ars(i).Value
        k = InStr(v, " ")
        If Left$(v, k - 1) = "i32" Or Left$(v, k - 1) = "i16" Or Left$(v, k - 1) = "i8" Then v = "i64 " & ArgBits(Ars(i), 64)
        it = NewTmp(): Emit it & " = getelementptr inbounds i64, ptr " & b & ", i64 " & i
        Emit "store " & v & ", ptr " & it & ", align 8"
    Next
    RuntimeCallNoCheck "GtkCross", "i64 " & PtrToInt(GtkWord(Pi, pm, pn)) & ", i64 " & PtrToInt(b) & ", i32 " & Total & ", i32 " & IIfL(sends, 1, 0)
    If IsFn Then
        EmitGtkCall = NewTmp()
        Emit EmitGtkCall & " = load " & IrType(ResTy) & ", ptr " & b & ", align 8"
    End If
End Function

' The procedure that calls the Declare Pi with the arguments of a block and puts the result in front of them. One is kept for the whole program.
Private Function GtkWord(ByVal Pi As Long, ByVal pm As SourceModule, ByVal pn As Long) As String
    Dim slot As String, p As Long, i As Long, it As String, args As String, t As TextBuilder
    slot = DeclSlotName(Pi)
    GtkWord = SymRef("gtk." & Replace(Mid$(slot, 2), """", ""))
    If InStr(mDeclared, "|" & GtkWord & "|") > 0 Then Exit Function
    mDeclared = mDeclared & GtkWord & "|"
    Set t = New TextBuilder
    t.AppendLine "$" & Mid$(GtkWord, 2) & " = comdat any"
    t.AppendLine "define linkonce_odr hidden i32 " & GtkWord & "(ptr %b) #0 comdat {"
    t.AppendLine "  %f = load ptr, ptr " & slot & ", align 8"
    p = pm.A(pn)
    Do While p <> 0
        i = i + 1
        it = DeclareParamType(pm, p)
        t.AppendLine "  %p" & i & " = getelementptr inbounds i64, ptr %b, i64 " & i
        t.AppendLine "  %a" & i & " = load " & it & ", ptr %p" & i & ", align 8"
        args = args & IIfS(i = 1, "", ", ") & it & " %a" & i
        p = pm.NextNode(p)
    Loop
    If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then
        it = IrType(pm.TypeId(pn))
        t.AppendLine "  %r = call " & it & " %f(" & args & ")"
        t.AppendLine "  store " & it & " %r, ptr %b, align 8"
    Else
        t.AppendLine "  call void %f(" & args & ")"
    End If
    t.AppendLine "  ret i32 0"
    t.AppendLine "}"
    mFuncs.Append t.ToText()
End Function

' The arguments of a ParamArray (parameter N) each get a place of their own from N on, with parameter node 0, and ByVal before an
' argument is taken off (Byv). Total: how many there are then. True when there is a ParamArray.
Private Function SpreadArgs(ByVal pm As SourceModule, ByRef Ex() As Long, ByRef Seq() As Long, ByRef PNode() As Long, ByRef Byv() As Boolean, _
    ByVal N As Long, ByRef Total As Long) As Boolean
    Dim a As Long, i As Long
    Total = N
    If N > 0 Then SpreadArgs = (pm.Flags(PNode(N)) And PM_PARAMARRAY) <> 0
    If SpreadArgs Then
        a = Ex(N)
        Total = N - 1 + ChainCount(m, a)
        ReDim Preserve Ex(0 To Total): ReDim Preserve Seq(0 To Total): ReDim Preserve PNode(0 To Total)
        For i = N To Total
            Ex(i) = m.A(a): Seq(i) = i: PNode(i) = 0
            a = m.NextNode(a)
        Next
    End If
    ReDim Byv(0 To Total)
    For i = 1 To Total
        If Ex(i) <> 0 Then
            If m.Kind(Ex(i)) = ND_BYVAL Then Byv(i) = True: Ex(i) = m.A(Ex(i))
        End If
    Next
End Function

' ByVal before the argument Expr of an ordinary procedure's parameter P: allowed (and nothing new) when that is ByVal itself.
Private Function WithoutByVal(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long) As Long
    WithoutByVal = Expr
    If Expr = 0 Then Exit Function
    If m.Kind(Expr) <> ND_BYVAL Then Exit Function
    If (pm.Flags(P) And PM_BYVAL) = 0 Then Err1 Expr, "ByRef argument type mismatch: " & ArgName(pm, P) & " takes a variable; ByVal before an argument passes a value to a Declare only"
    WithoutByVal = m.A(Expr)
End Function

' Works out the argument Expr of parameter P (0: one of a ParamArray). AtCall: ByVal was written before it. Later: working out a later
' argument might change it.
Private Sub GetDeclArg(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long, ByVal AtCall As Boolean, ByVal Later As Boolean, ByRef A As DeclArg)
    Dim byv As Boolean, anyT As Boolean, pty As Long, v As String, vty As Long, ts As String, kind As Long
    A.Units = -1
    Expr = Whole(Expr)
    If P = 0 Then
        byv = True: anyT = True
    Else
        byv = (pm.Flags(P) And PM_BYVAL) <> 0
        anyT = (pm.Text2(P) = "any")
        If AtCall And Not byv Then byv = True: anyT = True
        If anyT And Not byv Then If c.IsArrayType(pm.TypeId(P)) Then anyT = False
        If Not anyT Then pty = pm.TypeId(P)
    End If
    If Not anyT And pty <> TY_STRING And byv Then
        ' a number, an object (its pointer; the temporary keeps it) or a Variant (the address of a copy)
        v = ArgValue(pm, P, Expr, vty, ts)
        A.Value = IrType(pty) & " " & v
    ElseIf byv Then
        GetByValArg Expr, pty = TY_STRING, P = 0, Later, A
    ElseIf Not anyT Then
        If c.IsArrayType(pty) And c.TargetLinux And Not mHere Then Err1 Expr, "a whole array can be given to a Declare on Windows only (give its first element, ByRef)": Exit Sub
        v = ArgValue(pm, P, Expr, vty, ts)
        If Not mProcFailed Then SetPlace A, v, vty, Expr
    Else
        ' As Any: the address of whatever is given
        If c.IsArrayType(TypeOfNode(Expr)) Then WholeArrayError Expr: Exit Sub
        If PlaceType(Expr, vty) Then
            If vty = TY_VARIANT Then
                v = RefArg(Expr, kind)
                If mProcFailed Then Exit Sub
                If kind <> 0 Then A.Value = "ptr " & v: Exit Sub
            ElseIf WithEventsField(Expr) < 0 Then
                v = PlaceAddr(Expr, vty, True)
                If mProcFailed Then Exit Sub
                If c.IsFixStr(vty) Then v = FixedAsString(v, vty): vty = TY_STRING
                SetPlace A, v, vty, Expr
                Exit Sub
            End If
        End If
        v = Eval(Expr, vty, ts)
        If mProcFailed Then Exit Sub
        If vty = TY_VARIANT Then
            v = HoldVariant(v, vty, ts, Expr)
        ElseIf c.IsUdtType(vty) Then
            If ts = "" Then v = UdtTempCopy(v, vty)
        ElseIf c.IsArrayType(vty) Then
            WholeArrayError Expr: Exit Sub
        ElseIf vty = TY_STRING Then
            v = OwnedString(v, vty, ts, Expr)
            ts = NewTempSlot()
            Emit "store ptr " & v & ", ptr " & ts & ", align 8"
            v = ts
        ElseIf IsObj(vty) Then
            v = HeldObject(v, vty, ts, vty, Expr, ts)
            If mProcFailed Then Exit Sub
            If ts = "" Then ts = NewTempSlot(SK_OBJECT)
            Emit "store ptr " & v & ", ptr " & ts & ", align 8"
            v = ts
        Else
            mTmp = mTmp + 1
            ts = "%arg." & mTmp
            mAlloca.AppendLine "  " & ts & " = alloca " & IrType(vty) & ", align 16"
            Emit "store " & IrType(vty) & " " & v & ", ptr " & ts & ", align 8"
            v = ts
        End If
        If Not mProcFailed Then SetPlace A, v, vty, Expr
    End If
End Sub

Private Sub WholeArrayError(ByVal Expr As Long)
    Err1 Expr, "type mismatch: a whole array cannot be given here (as VB6; give its first element)"
End Sub

' The argument Expr passed as its value: to ByVal As String (AsText), to ByVal As Any or with ByVal at the call, or as one of the
' ParamArray of a C varargs function (Extra).
Private Sub GetByValArg(ByVal Expr As Long, ByVal AsText As Boolean, ByVal Extra As Boolean, ByVal Later As Boolean, ByRef A As DeclArg)
    Dim v As String, vty As Long, ts As String, addr As String
    If PlaceType(Expr, vty) Then
        If vty = TY_STRING Or c.IsFixStr(vty) Then
            ' the callee may write into the text: it goes back into the variable
            addr = PlaceAddr(Expr, vty, True)
            If mProcFailed Then Exit Sub
            A.Kind = DA_TEXT
            A.Back = addr
            If c.IsFixStr(vty) Then
                A.Fixed = c.FixLen(vty)
                If Later Then
                    A.Value = LoadPtr(StringOfFixed(addr, vty))
                Else
                    A.Value = addr
                    A.Units = A.Fixed
                End If
            Else
                A.Value = LoadPtr(addr)
                If Later Then A.Value = TextCopy(A.Value)
            End If
            Exit Sub
        End If
    End If
    If c.IsArrayType(TypeOfNode(Expr)) And Not AsText Then WholeArrayError Expr: Exit Sub
    v = Eval(Expr, vty, ts)
    If mProcFailed Then Exit Sub
    If AsText And vty <> TY_STRING Then v = ToStringValue(v, vty, ts, Expr): vty = TY_STRING: If mProcFailed Then Exit Sub
    If vty = TY_STRING Then
        If Later And ts = "" Then v = TextCopy(v)
        A.Kind = DA_TEXT
        A.Value = v
    ElseIf c.IsUdtType(vty) Then
        If Later And ts = "" Then v = UdtTempCopy(v, vty)
        A.Kind = DA_BYVALUE
        A.Value = v
        A.Ty = vty
        If c.TargetLinux And c.UdtHolds(vty - TY_UDT, 6) Then LinuxArrayError Expr
    ElseIf IsObj(vty) Then
        A.Value = "ptr " & HeldObject(v, vty, ts, vty, Expr, addr)
    Else
        PassedNumber v, vty, Extra, Expr
        A.Value = IrType(vty) & " " & v
    End If
End Sub

' The number V as it is passed when no parameter says its type: a Single, Double, Date or Currency as itself (a varargs function gets
' them all as a Double), a Decimal as a Double, everything else as a LongLong.
Private Sub PassedNumber(ByRef V As String, ByRef VTy As Long, ByVal Extra As Boolean, ByVal Expr As Long)
    Dim ty As Long
    If c.IsArrayType(VTy) Then WholeArrayError Expr: Exit Sub
    If Extra And VTy = TY_VARIANT Then Err1 Expr, "a Variant cannot be given to the ParamArray of a Declare: say what to pass with CLng, CDbl or CStr": Exit Sub
    ty = TY_LONGLONG
    If c.HasFraction(VTy) Then ty = VTy
    If VTy = TY_DECIMAL Or (Extra And ty <> TY_LONGLONG) Then ty = TY_DOUBLE
    If VTy = TY_DATE Then ty = TY_DATE
    If ty <> VTy Then V = Convert(V, VTy, ty, Expr)
    VTy = ty
End Sub

Private Function TextCopy(ByVal V As String) As String
    Dim t As String
    t = NewTempSlot()
    CheckStatus RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(V), t)
    TextCopy = LoadPtr(t)
End Function

' A temporary String with the value of the String * n at Addr: its slot.
Private Function StringOfFixed(ByVal Addr As String, ByVal Ty As Long) As String
    StringOfFixed = NewTempSlot()
    CheckStatus RuntimeCallRaw("StrFromFixed", "i64 " & PtrToInt(Addr) & ", i64 " & c.FixLen(Ty), StringOfFixed)
End Function

' The same for a ByRef parameter: what the callee leaves in it is written back after the call (FixBack).
Private Function FixedAsString(ByVal Addr As String, ByVal Ty As Long) As String
    FixedAsString = StringOfFixed(Addr, Ty)
    mFixBack = mFixBack & Addr & "," & c.FixLen(Ty) & "," & FixedAsString & "|"
End Function

' The callee gets the address V of a value of type Ty, in the other side's form when that is another one.
Private Sub SetPlace(ByRef A As DeclArg, ByVal V As String, ByVal Ty As Long, ByVal Expr As Long)
    If c.TargetLinux And c.IsUdtType(Ty) And Not mHere Then
        If c.UdtHolds(Ty - TY_UDT, 6) Then LinuxArrayError Expr: Exit Sub
    End If
    If NeedsNarrow(Ty) And Not mHere Then
        A.Kind = DA_PLACE
        A.Value = V
        A.Ty = Ty
    Else
        A.Value = "ptr " & V
    End If
End Sub

Private Sub LinuxArrayError(ByVal Expr As Long)
    Err1 Expr, "a Type that holds a dynamic array can be given to a Declare on Windows only"
End Sub

' The argument for an Optional parameter P that is not given.
Private Sub DefaultDeclArg(ByVal pm As SourceModule, ByVal P As Long, ByRef A As DeclArg)
    Dim v As String, ty As Long, ts As String
    A.Units = -1
    If pm.Text2(P) = "any" Then Err1 mProc, "an Optional parameter As Any has no default: give an argument for " & pm.Text(P): Exit Sub
    v = DefaultArg(pm, P, ty, ts)
    If mProcFailed Then Exit Sub
    If (pm.Flags(P) And PM_BYVAL) = 0 Then
        SetPlace A, v, ty, mProc
    ElseIf ty = TY_STRING Then
        A.Kind = DA_TEXT
        A.Value = v
    Else
        A.Value = IrType(ty) & " " & v
    End If
End Sub

' Adds argument A to the call: its operand to Args, its LLVM type to Types. NInt and NFloat count the registers used (Linux).
Private Sub HandOver(ByRef A As DeclArg, ByVal Frame As String, ByRef Args As String, ByRef Types As String, ByRef NInt As Long, ByRef NFloat As Long)
    Dim v As String, b As String
    Select Case A.Kind
    Case DA_PLAIN
        AddArg Args, Types, Left$(A.Value, InStr(A.Value, " ") - 1), A.Value
        If Left$(A.Value, 2) = "do" Or Left$(A.Value, 2) = "fl" Then NFloat = NFloat + 1 Else NInt = NInt + 1
        Exit Sub
    Case DA_TEXT
        If A.Back = "" Then b = "0" Else b = PtrToInt(A.Back)
        v = RuntimeValue("DeclText", "ptr " & Frame & ", i64 " & PtrToInt(A.Value) & ", i64 " & A.Units & ", i64 " & b & ", i64 " & A.Fixed & ", i32 " & IIfL(mWide, 1, 0), "ptr")
    Case DA_PLACE
        v = RuntimeValue("DeclPlace", "ptr " & Frame & ", i64 " & PtrToInt(A.Value) & ", i64 " & PtrToInt(NarrowDesc(A.Ty)) & ", i32 1", "ptr")
    Case DA_BYVALUE
        v = A.Value
        If NeedsNarrow(A.Ty) Then v = RuntimeValue("DeclPlace", "ptr " & Frame & ", i64 " & PtrToInt(v) & ", i64 " & PtrToInt(NarrowDesc(A.Ty)) & ", i32 0", "ptr")
        HandOverType v, A.Ty, Args, Types, NInt, NFloat
        Exit Sub
    End Select
    AddArg Args, Types, "ptr", "ptr " & v
    NInt = NInt + 1
End Sub

Private Sub AddArg(ByRef Args As String, ByRef Types As String, ByVal It As String, ByVal Operand As String)
    If Args <> "" Then Args = Args & ", ": Types = Types & ", "
    Args = Args & Operand
    Types = Types & It
End Sub

' The Type at Addr (in the other side's form) passed by value, as C passes a struct. Windows: 1, 2, 4 and 8 bytes as a whole number,
' else the address of a copy. Linux (System V): more than 16 bytes in memory; else every 8 bytes in a register, a floating-point one
' when they hold nothing but Singles and Doubles; in memory too when there are not registers enough for all of it.
Private Sub HandOverType(ByVal Addr As String, ByVal Ty As Long, ByRef Args As String, ByRef Types As String, ByRef NInt As Long, ByRef NFloat As Long)
    Dim size As Long, t As String, p As String, v As String, it As String, cls(0 To 1) As Long, k As Long, ni As Long, nf As Long
    size = NarrowSize(Ty)
    If c.TargetLinux Then
        If size <= 16 Then
            EightbyteClass Ty, 0, cls
            For k = 0 To (size - 1) \ 8
                If cls(k) = 1 Then nf = nf + 1 Else ni = ni + 1
            Next
        End If
        If size > 16 Or NInt + ni > 6 Or NFloat + nf > 8 Then
            AddArg Args, Types, "ptr", "ptr byval([" & size & " x i8]) align 8 " & Addr
            Exit Sub
        End If
    End If
    mTmp = mTmp + 1
    t = "%arg." & mTmp
    mAlloca.AppendLine "  " & t & " = alloca [" & IIfL(size < 16, 16, size) & " x i8], align 16"
    NeedIntrinsic "memcpy"
    Emit "call void @llvm.memcpy.p0.p0.i64(ptr " & t & ", ptr " & Addr & ", i64 " & size & ", i1 false)"
    If c.TargetLinux Then
        For k = 0 To (size - 1) \ 8
            If cls(k) <> 1 Then
                it = "i64"
            ElseIf size - k * 8 = 4 Then
                it = "float"
            Else
                it = "double"
            End If
            p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & t & ", i64 " & (k * 8)
            v = NewTmp(): Emit v & " = load " & it & ", ptr " & p & ", align 8"
            AddArg Args, Types, it, it & " " & v
        Next
        NInt = NInt + ni
        NFloat = NFloat + nf
    ElseIf size = 1 Or size = 2 Or size = 4 Or size = 8 Then
        it = "i" & (size * 8)
        v = NewTmp(): Emit v & " = load " & it & ", ptr " & t & ", align 8"
        AddArg Args, Types, it, it & " " & v
    Else
        AddArg Args, Types, "ptr", "ptr " & t
    End If
End Sub

' What the 8-byte pieces of a value of type Ty at Offset hold: Cls 1 only Singles and Doubles, 2 something else (0 nothing yet).
Private Sub EightbyteClass(ByVal Ty As Long, ByVal Offset As Long, ByRef Cls() As Long)
    Dim u As Long, k As Long, j As Long, mty As Long, cnt As Long, at As Long, mm As SourceModule, k2 As Long
    If c.IsUdtType(Ty) Then
        u = Ty - TY_UDT
        Set mm = c.Module(c.UdtModule(u))
        For k = 0 To c.UdtMemberCount(u) - 1
            MemberCount mm, c.UdtMemberNode(u, k), mty, cnt
            at = NarrowNext(at, mty)
            For j = 0 To cnt - 1
                EightbyteClass mty, Offset + at, Cls
                at = at + NarrowSize(mty)
            Next
        Next
    ElseIf Ty = TY_SINGLE Or Ty = TY_DOUBLE Or Ty = TY_DATE Then
        If Cls(Offset \ 8) = 0 Then Cls(Offset \ 8) = 1
    Else
        For k = Offset \ 8 To (Offset + NarrowSize(Ty) - 1) \ 8
            Cls(k) = 2
        Next
    End If
End Sub

' ---- how a value looks on the other side: a String is a pointer to its bytes, a String * n is n bytes, a dynamic array a SAFEARRAY

Private Function NeedsNarrow(ByVal Ty As Long) As Boolean
    If c.IsUdtType(Ty) Then
        NeedsNarrow = c.UdtHolds(Ty - TY_UDT, 1) Or c.UdtHolds(Ty - TY_UDT, 4) Or c.UdtHolds(Ty - TY_UDT, 6)
        If mWide Then NeedsNarrow = c.UdtHolds(Ty - TY_UDT, 1) Or c.UdtHolds(Ty - TY_UDT, 6)     ' (a String * n is the same there)
    Else
        NeedsNarrow = (Ty = TY_STRING Or c.IsArrayType(Ty) Or (c.IsFixStr(Ty) And Not mWide))
    End If
End Function

Private Function NarrowSize(ByVal Ty As Long) As Long
    Dim u As Long, k As Long, at As Long, cnt As Long, mty As Long, mm As SourceModule
    NarrowSize = c.StoreSize(Ty)
    If mWide Then Exit Function
    If c.IsFixStr(Ty) Then NarrowSize = c.FixLen(Ty)
    If Not c.IsUdtType(Ty) Then Exit Function
    u = Ty - TY_UDT
    If Not c.UdtHolds(u, 4) Then Exit Function
    Set mm = c.Module(c.UdtModule(u))
    For k = 0 To c.UdtMemberCount(u) - 1
        MemberCount mm, c.UdtMemberNode(u, k), mty, cnt
        at = NarrowNext(at, mty) + cnt * NarrowSize(mty)
    Next
    NarrowSize = NarrowNext(at, Ty)
End Function

Private Function NarrowAlign(ByVal Ty As Long) As Long
    Dim u As Long, k As Long, cnt As Long, mty As Long, mm As SourceModule, al As Long
    NarrowAlign = c.StoreAlign(Ty)
    If mWide Then Exit Function
    If c.IsFixStr(Ty) Then NarrowAlign = 1
    If Not c.IsUdtType(Ty) Then Exit Function
    u = Ty - TY_UDT
    If Not c.UdtHolds(u, 4) Then Exit Function
    NarrowAlign = 1
    Set mm = c.Module(c.UdtModule(u))
    For k = 0 To c.UdtMemberCount(u) - 1
        MemberCount mm, c.UdtMemberNode(u, k), mty, cnt
        al = NarrowAlign(mty)
        If al > NarrowAlign Then NarrowAlign = al
    Next
End Function

' The first place from At on where a value of type Ty can be.
Private Function NarrowNext(ByVal At As Long, ByVal Ty As Long) As Long
    Dim al As Long
    al = NarrowAlign(Ty)
    NarrowNext = ((At + al - 1) \ al) * al
End Function

' A member (declared by Mn of module Mm) as Count values of type Ty one after the other: a fixed array's elements.
Private Sub MemberCount(ByVal mm As SourceModule, ByVal Mn As Long, ByRef Ty As Long, ByRef Count As Long)
    Dim lo() As String, cn() As String, k As Long
    Ty = mm.TypeId(Mn)
    Count = 1
    If Not c.IsArrayType(Ty) Then Exit Sub
    If mm.B(Mn) = 0 Then Exit Sub
    Ty = c.ElemType(Ty)
    For k = 0 To FixedDims(mm, Mn, lo, cn) - 1
        Count = Count * CLng(cn(k))
    Next
End Sub

' The constant that tells std-lib's Declares how a value of type Ty looks on both sides (written once in a module). Its layout is at
' the head of that module.
Private Function NarrowDesc(ByVal Ty As Long) As String
    Dim sym As String, kind As Long, extra As Long, parts As String, n As Long, u As Long, k As Long, mm As SourceModule
    Dim mty As Long, cnt As Long, at As Long, here As Long, ety As Long, info As String
    Dim rawHere As Long, rawThere As Long, rawBytes As Long
    If c.IsArrayType(Ty) Then
        sym = IIfS(mWide, "wide.a", "narrow.a") & CStr(-Ty): kind = 5
    ElseIf Ty = TY_STRING Then
        sym = IIfS(mWide, "wide.s", "narrow.s"): kind = IIfL(mWide, 6, 2)
    ElseIf c.IsFixStr(Ty) And Not mWide Then
        extra = c.FixLen(Ty)
        sym = "narrow.f" & extra: kind = 3
    ElseIf NeedsNarrow(Ty) Then
        u = Ty - TY_UDT
        sym = IIfS(mWide, "wide.t.", "narrow.t.") & c.Module(c.UdtModule(u)).SymbolName & "." & c.UdtName(u): kind = 4
    Else
        sym = "narrow.r" & c.StoreSize(Ty): kind = 1
    End If
    NarrowDesc = SymRef(sym)
    If InStr(mDeclared, "|" & LCase$(sym) & "|") > 0 Then Exit Function
    mDeclared = mDeclared & LCase$(sym) & "|"
    If kind = 5 Then
        ety = c.ElemType(Ty)
        extra = c.VariantWord(ety)
        If extra < 0 Then extra = 36
        info = "null"
        If c.IsUdtType(ety) Then
            info = UdtInfoSym(ety - TY_UDT)
        ElseIf c.IsClassType(ety) Then
            NeedClassInfo ety - TY_CLASS
            info = SymRef(c.Module(ety - TY_CLASS).SymbolName & ".$ci")
        End If
        AddPart parts, n, ElemKind(ety), 0, 0, NarrowDesc(ety), info
    ElseIf kind = 4 Then
        Set mm = c.Module(c.UdtModule(u))
        For k = 0 To c.UdtMemberCount(u) - 1
            MemberCount mm, c.UdtMemberNode(u, k), mty, cnt
            at = NarrowNext(at, mty)
            here = c.UdtMemberOffset(u, k)
            If NeedsNarrow(mty) Then
                If rawBytes > 0 Then AddPart parts, n, rawHere, rawThere, rawBytes, "null", "null"
                rawBytes = 0
                AddPart parts, n, here, at, cnt, NarrowDesc(mty), "null"
            Else
                ' plain members that lie alike on both sides are copied in one piece
                If rawBytes > 0 And here - rawHere <> at - rawThere Then
                    AddPart parts, n, rawHere, rawThere, rawBytes, "null", "null"
                    rawBytes = 0
                End If
                If rawBytes = 0 Then rawHere = here: rawThere = at
                rawBytes = here - rawHere + cnt * c.StoreSize(mty)
            End If
            at = at + cnt * NarrowSize(mty)
        Next
        If rawBytes > 0 Then AddPart parts, n, rawHere, rawThere, rawBytes, "null", "null"
    End If
    If n = 0 Then parts = "zeroinitializer" Else parts = "[" & parts & "]"
    mConsts.AppendLine SymRef(sym) & " = private unnamed_addr constant { i64, i64, i64, i64, i64, [" & n & " x { i64, i64, i64, ptr, ptr }] } { i64 " & _
        kind & ", i64 " & c.StoreSize(Ty) & ", i64 " & NarrowSize(Ty) & ", i64 " & extra & ", i64 " & n & ", [" & n & " x { i64, i64, i64, ptr, ptr }] " & parts & " }, align 8"
End Function

Private Sub AddPart(ByRef Parts As String, ByRef N As Long, ByVal Here As Long, ByVal There As Long, ByVal Count As Long, ByVal Desc As String, ByVal Info As String)
    If N > 0 Then Parts = Parts & ", "
    Parts = Parts & "{ i64, i64, i64, ptr, ptr } { i64 " & Here & ", i64 " & There & ", i64 " & Count & ", ptr " & Desc & ", ptr " & Info & " }"
    N = N + 1
End Sub

' ---- CallNew with a Declare

' A Variant temporary that owns a copy of the argument Expr of parameter P (0: one of a ParamArray) of a Declare. Ty: the type it is
' passed as. AtCall: ByVal was written before it.
Private Function DeclBox(ByVal pm As SourceModule, ByVal P As Long, ByVal Expr As Long, ByVal AtCall As Boolean, ByRef Ty As Long) As String
    Dim v As String, ts As String, h As String, byv As Boolean, anyT As Boolean
    byv = True: anyT = True
    If P <> 0 Then
        byv = AtCall Or (pm.Flags(P) And PM_BYVAL) <> 0
        anyT = pm.Text2(P) = "any" Or (AtCall And (pm.Flags(P) And PM_BYVAL) = 0)
        If anyT And Expr = 0 Then Err1 mProc, "an Optional parameter As Any has no default: give an argument for " & pm.Text(P): Exit Function
    End If
    If Not anyT Then
        DeclBox = OwnedBox(pm, P, Expr, Ty)
    Else
        Expr = Whole(Expr)
        v = Eval(Expr, Ty, ts)
        If mProcFailed Then Exit Function
        If c.IsArrayType(Ty) Then WholeArrayError Expr: Exit Function
        If IsObj(Ty) Then
            v = HeldObject(v, Ty, ts, Ty, Expr, h)
            ts = h
        ElseIf byv And Ty <> TY_STRING And Not c.IsUdtType(Ty) Then
            PassedNumber v, Ty, P = 0, Expr
            ts = ""
        End If
        If mProcFailed Then Exit Function
        DeclBox = HoldVariant(v, Ty, ts, Expr)
    End If
    If c.TargetLinux Then
        If c.IsArrayType(Ty) Then Err1 Expr, "a whole array can be given to a Declare on Windows only (give its first element, ByRef)": Exit Function
        If c.IsUdtType(Ty) Then If c.UdtHolds(Ty - TY_UDT, 6) Then LinuxArrayError Expr
    End If
End Function

' The function a new thread starts in for a Declare, whose address is in the block: as WriteThunk, with the arguments in the form the
' other side has. What the callee changes in them is seen by nobody, so nothing goes back.
Private Sub WriteDeclThunk(ByVal Sym As String, ByVal pm As SourceModule, ByVal pn As Long, ByRef PNode() As Long, ByRef Byv() As Boolean, _
    ByRef Tys() As Long, ByVal N As Long, ByVal Total As Long, ByVal VarArgs As Boolean)
    Dim body As TextBuilder, allocas As TextBuilder, inits As TextBuilder, wasOpen As Boolean, errLabel As String, t As TextBuilder
    Dim i As Long, a As DeclArg, none As DeclArg, args As String, types As String, it As String, nInt As Long, nFloat As Long
    Dim box As String, p As String, isFn As Boolean, rty As Long, res As String, r As String, byVal1 As Boolean
    Set body = mBody: Set allocas = mAlloca: Set inits = mInit: wasOpen = mOpen: errLabel = mStmtErr
    Set mBody = New TextBuilder: Set mAlloca = New TextBuilder: Set mInit = New TextBuilder
    mOpen = True: mStmtErr = "failed"
    mWide = (pm.Flags(pn) And PF_UNICODE) <> 0
    isFn = (pm.Flags(pn) And PF_FUNCTION) <> 0
    If isFn Then
        rty = pm.TypeId(pn)
        p = LoadPtr("%blk")
        If rty = TY_VARIANT Then i = TR_RESULT Else i = TR_RESULT + 8
        res = NewTmp(): Emit res & " = getelementptr inbounds i8, ptr " & p & ", i64 " & i
        If rty = TY_VARIANT Then AddArg args, types, "ptr", "ptr sret([24 x i8]) align 8 " & res: nInt = 1
    End If
    For i = 1 To Total
        a = none
        a.Units = -1
        a.Ty = Tys(i)
        byVal1 = Byv(i) Or PNode(i) = 0
        If Not byVal1 Then byVal1 = (pm.Flags(PNode(i)) And PM_BYVAL) <> 0
        box = NewTmp(): Emit box & " = getelementptr inbounds i8, ptr %blk, i64 " & (TA_ARGS + 24 * i)
        If Tys(i) = TY_VARIANT Then
            a.Value = "ptr " & box
        Else
            If Tys(i) = TY_DECIMAL Then
                Emit "store i16 0, ptr " & box & ", align 8"
                p = box
            Else
                p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & box & ", i64 8"
            End If
            If c.IsUdtType(Tys(i)) Then p = LoadPtr(p)
            If Not byVal1 Then
                If NeedsNarrow(Tys(i)) Then a.Kind = DA_PLACE: a.Value = p Else a.Value = "ptr " & p
            ElseIf Tys(i) = TY_STRING Then
                a.Kind = DA_TEXT
                a.Value = LoadPtr(p)
            ElseIf c.IsUdtType(Tys(i)) Then
                a.Kind = DA_BYVALUE
                a.Value = p
            Else
                r = NewTmp(): Emit r & " = load " & IrType(Tys(i)) & ", ptr " & p & ", align 8"
                a.Value = IrType(Tys(i)) & " " & r
            End If
        End If
        If VarArgs And i = N Then it = types
        HandOver a, "%frame", args, types, nInt, nFloat
    Next
    If VarArgs Then
        If Total < N Then it = types
        If it <> "" Then it = it & ", "
        it = " (" & it & "...)"
    End If
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr %blk, i64 16"
    r = EmitDeclCall(rty, isFn, it, LoadPtr(p), args)
    If isFn Then
        If rty = TY_STRING Then
            CheckStatus RuntimeCallRaw("DeclResult", "i64 " & PtrToInt(r) & ", i32 " & IIfL(mWide, 1, 0), res)
        ElseIf rty <> TY_VARIANT Then
            Emit "store " & IrType(rty) & " " & r & ", ptr " & res & ", align 8"
        End If
    End If
    mWide = False
    StartBlock "failed"
    RuntimeCallNoCheck "DeclFree", "i64 " & PtrToInt(LoadPtr("%frame"))
    r = NewTmp(): Emit r & " = load i32, ptr %status, align 4"
    Emit NewTmp() & " = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadExit"))) & "(ptr %tb, i32 " & r & ", i64 %bi)"
    NeedDeclare c.NeedRuntime("Runtime", "ThreadEnter")
    NeedDeclare c.NeedRuntime("Runtime", "ThreadExit")
    Set t = New TextBuilder
    t.AppendLine "define internal " & IIfS(c.TargetLinux, "ptr ", "i32 ") & SymRef(Sym) & "(ptr %blk) #0 {"
    t.Append mAlloca.ToText()
    t.AppendLine "  %tbslot = alloca i64, align 8"
    t.AppendLine "  %status = alloca i32, align 4"
    t.AppendLine "  store i32 0, ptr %status, align 4"
    t.AppendLine "  %frame = alloca ptr, align 8"
    t.AppendLine "  store ptr null, ptr %frame, align 8"
    t.AppendLine "  %bi = ptrtoint ptr %blk to i64"
    t.AppendLine "  %s0 = call i32 " & SymRef(c.ProcSymbol(c.NeedRuntime("Runtime", "ThreadEnter"))) & "(ptr null, i64 %bi, ptr %tbslot)"
    t.AppendLine "  %tbi = load i64, ptr %tbslot, align 8"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    t.Append mBody.ToText()
    t.AppendLine "  ret " & IIfS(c.TargetLinux, "ptr null", "i32 0")
    t.AppendLine "}"
    mFuncs.Append t.ToText()
    Set mBody = body: Set mAlloca = allocas: Set mInit = inits: mOpen = wasOpen: mStmtErr = errLabel
End Sub

' ================================================================ objects
' compiler/DESIGN.md "Objects". A value of a class type points at a vtable pointer inside the object.
' Like Strings, an object value from an expression is either borrowed (a variable's) or owned by a
' temporary of the statement; whoever keeps it takes a count of its own (a temporary is moved, a
' borrowed value gets an AddRef).

' Field k of this class (Me's own variables), or -1.
Private Function OwnField(ByVal Name As String) As Long
    OwnField = -1
    If m.IsClass Then OwnField = c.FindFieldIn(mIdx, Name)
End Function

Private Function FieldAddr(ByVal k As Long) As String
    Dim p As String
    p = "%f" & Mid$(NewTmp(), 2)          ' (%ft...: SharedAccess knows a field by it)
    If c.PartSymbol(mIdx, k) <> "" Then
        Emit p & " = " & PartPlace(mIdx, k)
    Else
        Emit p & " = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(mIdx, k)
    End If
    FieldAddr = p
End Function

Private Function FieldType(ByVal k As Long) As Long
    FieldType = m.TypeId(c.FieldNode(mIdx, k))
End Function

' Node names a standard module (Module.Member): its index, else -1. A local, a field or Me of that
' name hides the module.
Private Function ModuleOfRef(ByVal Node As Long) As Long
    Dim mi As Long
    ModuleOfRef = -1
    If m.Kind(Node) <> ND_NAME Then Exit Function
    If FindLocal(m.Text(Node)) >= 0 Or OwnField(m.Text(Node)) >= 0 Then Exit Function
    If m.IsClass And LCase$(m.Text(Node)) = "me" Then Exit Function
    mi = c.FindModule(m.Text(Node), mIdx)
    If mi < 0 Then Exit Function
    If c.Module(mi).IsClass Then Exit Function
    If c.NameHidesModule(m.Text(Node), mIdx) Then Exit Function
    ModuleOfRef = mi
End Function

' Node is Enum.Member or Module.Enum.Member: the member's constant (a module variable), else -1.
' Problem: the error when Node names an Enum but no member of it.
Private Function EnumConst(ByVal Node As Long, ByRef Problem As String) As Long
    EnumConst = c.EnumMemberRef(m, Node, Me, Problem)
End Function

' Name is a local of the procedure being written, a field of this class or Me: it hides any Enum.
Friend Function HidesName(ByVal Cm As SourceModule, ByVal Name As String) As Boolean
    If Not (Cm Is m) Then Exit Function
    If FindLocal(Name) >= 0 Or OwnField(Name) >= 0 Then HidesName = True: Exit Function
    If m.IsClass And LCase$(Name) = "me" Then HidesName = True
End Function

' A local's value; a Dim As New variable is made first when it is Nothing.
Private Function LoadLocal(ByVal i As Long) As String
    Dim v As String
    If IsInline(mLType(i)) Then
        LoadLocal = mLSlot(i)                                          ' its storage's address
        If mLRef(i) Then LoadLocal = ViewOf(LoadLocal)
        Exit Function
    End If
    If mLNew(i) And Not c.IsArrayType(mLType(i)) Then
        If mLShared(i) Then EnsureNewShared mLSlot(i), mLType(i) Else EnsureNew mLSlot(i), mLType(i)
    End If
    v = NewTmp()
    Emit v & " = load " & IrType(mLType(i)) & ", ptr " & mLSlot(i) & ", align " & AlignOf(mLType(i))
    LoadLocal = v
End Function

Private Sub EnsureNew(ByVal Slot As String, ByVal Ty As Long)
    Dim cur As String, z As String, mk As String, ok As String, s As String
    cur = NewTmp(): Emit cur & " = load ptr, ptr " & Slot & ", align 8"
    z = NewTmp(): Emit z & " = icmp eq ptr " & cur & ", null"
    mk = NewLabel(): ok = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & mk & ", label %" & ok
    StartBlock mk
    s = NewTmp()
    Emit s & " = call i32 " & NewSymbol(Ty - TY_CLASS) & "(ptr %tb, ptr " & Slot & ")"
    CheckStatus s
    StartBlock ok
End Sub

' The same for a variable other threads may see (a module variable, a field): the new object is put in
' with a compare-exchange, so two threads that make one at once end up with the same object (the other
' new one is released with the statement's temporaries).
Private Sub EnsureNewShared(ByVal Slot As String, ByVal Ty As Long)
    Dim cur As String, z As String, mk As String, ok As String, s As String, t As String, nv As String
    Dim pair As String, won As String, moved As String
    cur = NewTmp(): Emit cur & " = load atomic ptr, ptr " & Slot & " acquire, align 8"
    z = NewTmp(): Emit z & " = icmp eq ptr " & cur & ", null"
    mk = NewLabel(): ok = NewLabel(): moved = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & mk & ", label %" & ok
    StartBlock mk
    t = NewTempSlot(SK_OBJECT)
    s = NewTmp()
    Emit s & " = call i32 " & NewSymbol(Ty - TY_CLASS) & "(ptr %tb, ptr " & t & ")"
    CheckStatus s
    If MayBeOthers(Ty) Then UntieObject t, Ty
    nv = NewTmp(): Emit nv & " = load ptr, ptr " & t & ", align 8"
    pair = NewTmp(): Emit pair & " = cmpxchg ptr " & Slot & ", ptr null, ptr " & nv & " acq_rel acquire, align 8"
    won = NewTmp(): Emit won & " = extractvalue { ptr, i1 } " & pair & ", 1"
    EmitTerm "br i1 " & won & ", label %" & moved & ", label %" & ok
    StartBlock moved
    Emit "store ptr null, ptr " & t & ", align 8"
    StartBlock ok
End Sub

' The $new of class K (declared here when it is another module's). Of one with Persistable = 1 that is $fresh, which also raises InitProperties; not for
' what a component gives others, who ask for that themselves (IPersistStreamInit).
Private Function NewSymbol(ByVal K As Long, Optional ByVal Raw As Boolean = False) As String
    Dim sym As String
    WantClass K
    sym = c.Module(K).SymbolName & ".$new"
    If c.Module(K).Persists And Not Raw Then
        If m Is Nothing Then
            sym = c.Module(K).SymbolName & ".$fresh"
        ElseIf Not m.ComRoot Then
            sym = c.Module(K).SymbolName & ".$fresh"
        End If
    End If
    If K <> mIdx And InStr(mDeclared, "|" & sym & "|") = 0 Then
        mDeclared = mDeclared & sym & "|"
        mOut.AppendLine "declare i32 " & SymRef(sym) & "(ptr, ptr)"
    End If
    NewSymbol = SymRef(sym)
End Function

' The class info of Ty when it is a class of a type library, else 0 (Runtime.ObjFree).
Public Function ForeignInfo(ByVal Ty As Long) As String
    ForeignInfo = "0"
    If Not c.IsComClass(Ty - TY_CLASS) Then Exit Function
    NeedClassInfo Ty - TY_CLASS
    ForeignInfo = "ptrtoint (ptr " & SymRef(c.Module(Ty - TY_CLASS).SymbolName & ".$ci") & " to i64)"
End Function

' The class info of class K as an i64 operand.
Private Function ClassInfoInt(ByVal K As Long) As String
    NeedClassInfo K
    ClassInfoInt = PtrToInt(SymRef(c.Module(K).SymbolName & ".$ci"))
End Function

' New Class: a new object, owned by a temporary of the statement.
Private Function EvalNew(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim t As String, s As String, v As String
    Ty = m.TypeId(Node)
    If Not c.IsClassType(Ty) Then Err1 Node, "New needs a class": Ty = TY_LONG: EvalNew = "0": Exit Function
    t = NewTempSlot(SK_OBJECT)
    s = NewTmp()
    Emit s & " = call i32 " & NewSymbol(Ty - TY_CLASS) & "(ptr %tb, ptr " & t & ")"
    CheckStatus s
    v = NewTmp()
    Emit v & " = load ptr, ptr " & t & ", align 8"
    TempSlot = t
    EvalNew = v
End Function

' Ty is std-lib's Collection, in a program that may get one of another program (std-lib's CollStand).
Private Function MayBeFar(ByVal Ty As Long) As Boolean
    If c.ComLevel < 2 Or (m.IsLibrary And Left$(m.ModuleName, 1) <> COM_MARK) Or Not c.IsClassType(Ty) Then Exit Function
    If c.Module(Ty - TY_CLASS).IsLibrary Then MayBeFar = (c.Module(Ty - TY_CLASS).ModuleName = "Collection")
End Function

' An object variable of the class Ty may hold one that stands for an object of another program (Runtime.ObjReal).
Private Function MayStand(ByVal Ty As Long) As Boolean
    If c.IsClassType(Ty) Then MayStand = c.FaceOf(Ty - TY_CLASS) >= 0 Or MayBeFar(Ty)
End Function

' An object value of class ToTy that a temporary of the statement owns (Hold; "" for Nothing). A
' borrowed value gets an AddRef, a temporary's value is taken over; a value of another class is cast
' (error 13 when the object does not have that interface).
Private Function HeldObject(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal ToTy As Long, _
    ByVal Node As Long, ByRef Hold As String) As String
    Dim r As String, cs As String, z As String, nz As String, bad As String
    Hold = ""
    If VTy = TY_NOTHING Then HeldObject = "null": Exit Function
    If VTy = TY_VARIANT Then
        Hold = NewTempSlot(SK_OBJECT)
        CheckStatus RuntimeCallRaw(IIfS(MayBeFar(ToTy), "CollFrom", "VarToObject"), "i64 " & PtrToInt(V) & ", i64 " & ClassInfoInt(ToTy - TY_CLASS), Hold)
        r = NewTmp(): Emit r & " = load ptr, ptr " & Hold & ", align 8"
        HeldObject = r
        Exit Function
    End If
    If Not c.IsClassType(VTy) Then
        Err1 Node, AType(VTy) & " is not an object (" & AType(ToTy) & " is needed)"
        HeldObject = "null"
        Exit Function
    End If
    If TempSlot <> "" Then
        Hold = TempSlot
    Else
        AddRefValue V
        Hold = NewTempSlot(SK_OBJECT)
        Emit "store ptr " & V & ", ptr " & Hold & ", align 8"
    End If
    If VTy = ToTy Then HeldObject = V: Exit Function
    If c.IsComClass(ToTy - TY_CLASS) Or MayStand(ToTy) Then
        If c.IsComClass(ToTy - TY_CLASS) Then If c.SameInterface(VTy - TY_CLASS, ToTy - TY_CLASS) Then HeldObject = V: Exit Function
        ' the object is asked for its interface, which may be an object of its own
        Hold = NewTempSlot(SK_OBJECT)
        CheckStatus RuntimeCallRaw(IIfS(MayBeFar(ToTy), "CollAsk", "ObjAsk"), "i64 " & PtrToInt(V) & ", i64 " & ClassInfoInt(ToTy - TY_CLASS), Hold)
        HeldObject = LoadPtr(Hold)
        Exit Function
    End If
    If ToTy = ObjectType() Then
        If MayStand(VTy) Then
            ' (it may stand for one of another program)
            Hold = NewTempSlot(SK_OBJECT)
            CheckStatus RuntimeCallRaw("ObjPlain", "i64 " & PtrToInt(V), Hold)
            HeldObject = LoadPtr(Hold)
            Exit Function
        End If
        ' where the object starts
        If Not c.ClassImplemented(VTy - TY_CLASS) Then HeldObject = V: Exit Function
        mNeedObjHelpers = True
        HeldObject = NewTmp(): Emit HeldObject & " = call ptr @ube.ident(ptr " & V & ")"
        Exit Function
    End If
    ' another class: the interface ToTy of the same object (Nothing stays Nothing)
    mTmp = mTmp + 1
    cs = "%cast." & mTmp
    mAlloca.AppendLine "  " & cs & " = alloca i64, align 8"
    Dim doCast As String, done As String, cv As String
    z = NewTmp(): Emit z & " = icmp eq ptr " & V & ", null"
    doCast = NewLabel(): done = NewLabel()
    Emit "store i64 0, ptr " & cs & ", align 8"
    EmitTerm "br i1 " & z & ", label %" & done & ", label %" & doCast
    StartBlock doCast
    CheckStatus RuntimeCallRaw("ObjCast", "i64 " & PtrToInt(V) & ", i64 " & ClassInfoInt(ToTy - TY_CLASS), cs)
    cv = NewTmp(): Emit cv & " = load i64, ptr " & cs & ", align 8"
    bad = NewTmp(): Emit bad & " = icmp eq i64 " & cv & ", 0"
    RaiseIf bad, 13
    StartBlock done
    cv = NewTmp(): Emit cv & " = load i64, ptr " & cs & ", align 8"
    r = NewTmp(): Emit r & " = inttoptr i64 " & cv & " to ptr"
    HeldObject = r
    ' (of what a form sees of a UserControl, or COM of an object, it is another object: that one is held; and so is the font or
    ' picture made for one of another program, Runtime.ObjLooks)
    If c.Module(ToTy - TY_CLASS).IsLibrary Then
        If c.Module(ToTy - TY_CLASS).ModuleName <> "StdFont" And c.Module(ToTy - TY_CLASS).ModuleName <> "StdPicture" Then Exit Function
    ElseIf Not (c.HasControls Or c.HasFaces) Then
        Exit Function
    End If
    AddRefValue r
    Hold = NewTempSlot(SK_OBJECT)
    Emit "store ptr " & r & ", ptr " & Hold & ", align 8"
    If c.Carries And c.HasControls Then CheckStatus RuntimeCallRaw("InsideDone", "", "")
End Function

' ---- UserControls of the program (compiler/DESIGN.md "UserControls")

' The class that has the member Name of an object of class K: of what a form sees of a UserControl that itself, or else the UserControl.
' (Default, Cancel, Align and ShowPropertyPages belong to controls that say so only: a UserControl's own member of that name is before them.)
Private Function MemberOwner(ByVal K As Long, ByVal Name As String) As Long
    Dim kind As Long
    MemberOwner = K
    If c.InnerOf(K) < 0 Then Exit Function
    Select Case LCase$(Name)
    Case "default", "cancel", "align", "showpropertypages"
        For kind = PK_PLAIN To PK_SET
            If MemberSlot(c.InnerOf(K), Name, kind) >= 0 Then MemberOwner = c.InnerOf(K): Exit Function
        Next
    End Select
    For kind = PK_PLAIN To PK_SET
        If MemberSlot(K, Name, kind) >= 0 Then Exit Function
    Next
    MemberOwner = c.InnerOf(K)
End Function

Private Function DefaultOwner(ByVal K As Long) As Long
    DefaultOwner = K
    If c.InnerOf(K) >= 0 Then DefaultOwner = c.InnerOf(K)
End Function

' The UserControl inside the object P (not Nothing) of class K, held for the statement; its form is loaded when it is not.
Private Function InnerObject(ByVal P As String, ByVal K As Long) As String
    Dim fp As String, v As String, z As String, s As String, mk As String, ok As String, t As String, b As Long, pi As Long
    b = c.ClassBase(K)
    fp = NewTmp(): Emit fp & " = getelementptr inbounds i8, ptr " & P & ", i64 " & c.InnerPlace(K)
    If c.Carries Then
        ' (the home may close the form in between)
        t = NewTempSlot(SK_OBJECT)
        CheckStatus RuntimeCallRaw("ObjInsideCounted", "i64 " & PtrToInt(fp) & ", i64 " & PtrToInt(P), t)
        InnerObject = LoadPtr(t)
        Exit Function
    End If
    v = NewTmp(): Emit v & " = load ptr, ptr " & fp & ", align 8"
    z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
    mk = NewLabel(): ok = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & mk & ", label %" & ok
    StartBlock mk
    pi = c.SlotProc(b, c.FindSlot(b, "Ready", PK_PLAIN))
    s = NewTmp(): Emit s & " = call i32 " & ProcRef(pi) & "(ptr %tb, ptr " & P & ")"
    CheckStatus s
    EmitTerm "br label %" & ok
    StartBlock ok
    v = NewTmp(): Emit v & " = load ptr, ptr " & fp & ", align 8"
    z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
    RaiseIf z, 91
    AddRefValue v
    t = NewTempSlot(SK_OBJECT)
    Emit "store ptr " & v & ", ptr " & t & ", align 8"
    InnerObject = v
End Function

' The object a member is used on, never Nothing (error 91), and its class K; -1: known only when the program runs (an
' Object); -2: the value is the address of a Variant, which has an object or a Type (GenLate). A borrowed value that the
' call might release (a module variable, a field, a ByRef parameter, a local also given as an argument)
' is held by a temporary for the call.
Private Function EvalReceiver(ByVal Node As Long, ByVal Args As Long, ByVal ValueNode As Long, ByRef K As Long) As String
    Dim v As String, ty As Long, ts As String, i As Long, keep As Boolean, z As String, t As String
    If TypeOfNode(Node) = TY_VARIANT Then
        keep = MayCall(Args)
        If Not keep Then keep = MayCall(ValueNode)
        K = -2
        EvalReceiver = LateBase(Node, keep)
        Exit Function
    End If
    v = Eval(Node, ty, ts)
    If mProcFailed Then Exit Function
    If ty = TY_NOTHING Then
        Err1 Node, "Nothing has no members"
        Exit Function
    End If
    If ty = TY_VARIANT Then
        K = -2
        EvalReceiver = HoldVariant(v, ty, ts, Node)
        Exit Function
    ElseIf Not c.IsClassType(ty) Then
        Err1 Node, AType(ty) & " is not an object"
        Exit Function
    Else
        K = ty - TY_CLASS
        If ty = ObjectType() Then K = -1
    End If
    z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
    RaiseIf z, 91
    If ts = "" Then
        keep = True
        If m.Kind(Node) = ND_NAME Then
            i = FindLocal(m.Text(Node))
            If i >= 0 Then
                If mLOwned(i) And Not NameUsedIn(Args, ValueNode, m.Text(Node)) Then keep = False
            ElseIf m.IsClass And LCase$(m.Text(Node)) = "me" Then
                keep = False   ' Me lives while its procedure runs
            End If
        End If
        If keep Then
            AddRefValue v
            t = NewTempSlot(SK_OBJECT)
            Emit "store ptr " & v & ", ptr " & t & ", align 8"
        End If
    End If
    EvalReceiver = v
End Function

' ---- members of a Variant (compiler/DESIGN.md "Types in Variants")

' The Variant that the expression Node is or gives, of which a member is used: its address. It may be a reference, or lie in a
' Type that another Variant holds, so that the member is changed where it is. Keep: something that can call code is worked out
' before the member is used, so what the Variant has is held until the statement ends.
Private Function LateBase(ByVal Node As Long, ByVal Keep As Boolean) As String
    Dim v As String, ty As Long, ts As String, n As Long, b As String, t As String
    If m.Kind(Node) = ND_WITHREF Then LateBase = WithValue(Node, ty): Exit Function
    If LateMember(Node) <> 0 Then LateBase = LateInner(Node, Keep, t): Exit Function
    If Not PlaceType(Node, ty) Then
        ' what a call gives
        v = Eval(Node, ty, ts)
        If mProcFailed Then Exit Function
        LateBase = HoldVariant(v, ty, ts, Node)
        Exit Function
    End If
    If IsVariantIndex(Node) Then
        v = VariantHolder(Node, Keep, n, b)
        If mProcFailed Then Exit Function
        v = VariantItem(v, n, b, Keep, "VarElemRef")
    Else
        v = PlaceAddr(Node, ty, Keep)
    End If
    If mProcFailed Then Exit Function
    If Keep Then v = RuntimeValue("VarHold", "i64 " & PtrToInt(NewTempSlot(SK_VARIANT)) & ", i64 " & PtrToInt(v), "ptr")
    LateBase = v
End Function

' Nothing can change the Variant Node during a call of a member of what it holds: a With's own, or a variable of the procedure
' that is not given to the call.
Private Function SafeVariant(ByVal Node As Long, ByVal Args As Long, ByVal ValueNode As Long) As Boolean
    Dim i As Long
    If m.Kind(Node) = ND_WITHREF Then SafeVariant = True: Exit Function
    If m.Kind(Node) <> ND_NAME Then Exit Function
    i = FindLocal(m.Text(Node))
    If i < 0 Then Exit Function
    If mLOwned(i) Then SafeVariant = Not NameUsedIn(Args, ValueNode, m.Text(Node))
End Function

' Node is x.Name or x.Name(arguments) where x is a Variant: the ND_MEMBER, else 0.
Private Function LateMember(ByVal Node As Long) As Long
    Dim prob As String
    If m.Kind(Node) = ND_INDEX Then
        If IsVariantIndex(Node) Then Exit Function
        Node = m.A(Node)
    End If
    If m.Kind(Node) <> ND_MEMBER Then Exit Function
    If EnumConst(Node, prob) >= 0 Or prob <> "" Then Exit Function
    If ModuleOfRef(m.A(Node)) >= 0 Then Exit Function
    If TypeOfNode(m.A(Node)) = TY_VARIANT Then LateMember = Node
End Function

' The Variant that the LateMember Node is (see LateBase). Hold: what an object gives is there, and only a copy.
Private Function LateInner(ByVal Node As Long, ByVal Keep As Boolean, ByRef Hold As String) As String
    Dim x As Long, args As Long, first As Boolean, base As String, list As String, n As Long, names As String, nn As Long, view As String
    Dim fixSaved As String
    x = LateMember(Node)
    If m.Kind(Node) = ND_INDEX Then args = m.B(Node)
    first = Keep
    If Not first Then first = MayCall(args)
    fixSaved = mFixBack: mFixBack = ""
    base = LateBase(m.A(x), first)
    If mProcFailed Then Exit Function
    NoteLate IIfS(m.Text(x) = "", ".", LCase$(m.Text(x)))
    list = LateArgs(args, n, names, nn)
    If mProcFailed Then Exit Function
    mTmp = mTmp + 1
    view = "%view." & mTmp
    mAlloca.AppendLine "  " & view & " = alloca [3 x i64], align 16"
    Hold = NewTempSlot(SK_VARIANT)
    LateInner = RuntimeValue("LateVarRef", "i64 " & PtrToInt(base) & ", i64 " & PtrToInt(LateSite(m.Text(x))) & ", i64 " & PtrToInt(list) & _
        ", i32 " & n & ", i64 " & names & ", i32 " & nn & ", i32 " & IIfL(Keep, 1, 0) & ", i64 " & PtrToInt(view) & ", i64 " & PtrToInt(Hold) & _
        ", i64 " & IIfS(Keep, PtrToInt(NewTempSlot(SK_VARIANT)), "0"), "ptr")
    FixBack
    mFixBack = fixSaved
End Function

' The record of a place that uses the member Name at run time (std-lib's Late).
Private Function LateSite(ByVal Name As String, Optional ByVal Mark As String) As String
    mStrCount = mStrCount + 1
    LateSite = "@late.site." & mStrCount
    mConsts.AppendLine LateSite & " = internal global { ptr, i64, ptr, ptr } { ptr " & StringConst(LCase$(Name) & Mark) & ", i64 " & LateHash(LCase$(Name) & Mark) & _
        ", ptr null, ptr " & StringConst(Name) & " }, align 8"
End Function

' The name Name is used anywhere in the arguments or the value (deep: f(g(x)) can change x ByRef).
Private Function NameUsedIn(ByVal Args As Long, ByVal ValueNode As Long, ByVal Name As String) As Boolean
    Name = LCase$(Name)
    NameUsedIn = NameIn(Args, Name) Or NameIn(ValueNode, Name)
End Function

' ---- borrowed values held while more is worked out
' A String or object read from a variable is borrowed: no count is held on it. When Later (an
' expression worked out while the value is still needed) might change that variable, the value is
' copied (String) or held (object) first, so that Later cannot free it under us.
Private Sub Stabilize(ByRef V As String, ByVal Ty As Long, ByRef TempSlot As String, ByVal Node As Long, _
    ByVal Later As Long)
    Dim t As String
    If TempSlot <> "" Or Later = 0 Or mProcFailed Then Exit Sub
    If Ty <> TY_STRING And Ty <> TY_VARIANT And Not c.IsClassType(Ty) And Not c.IsUdtType(Ty) Then Exit Sub
    If Not MayChange(Node, Later) Then Exit Sub
    If Ty = TY_VARIANT Then
        V = HoldVariant(V, Ty, "", Node)
        TempSlot = V
        Exit Sub
    End If
    If c.IsUdtType(Ty) Then
        V = UdtTempCopy(V, Ty)
        TempSlot = V
        Exit Sub
    End If
    If Ty = TY_STRING Then
        t = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(V), t)
        V = NewTmp(): Emit V & " = load ptr, ptr " & t & ", align 8"
    Else
        AddRefValue V
        t = NewTempSlot(SK_OBJECT)
        Emit "store ptr " & V & ", ptr " & t & ", align 8"
    End If
    TempSlot = t
End Sub

' Working out Later might change the value read by Node.
Private Function MayChange(ByVal Node As Long, ByVal Later As Long) As Boolean
    Dim i As Long, amb As Boolean, nm As String
    Select Case m.Kind(Node)
    Case ND_STR, ND_NUM, ND_BOOL, ND_NOTHING, ND_ADDRESSOF
        MayChange = False
    Case ND_NAME
        nm = LCase$(m.Text(Node))
        i = FindLocal(nm)
        If i >= 0 Then
            If mLConst(i) <> 0 Then
                MayChange = False
            ElseIf mLOwned(i) Then
                ' only this procedure sees it: only a ByRef argument can change it
                MayChange = NameIn(Later, nm)
            Else
                MayChange = MayCall(Later)     ' a ByRef parameter: the caller's variable
            End If
        ElseIf m.IsClass And nm = "me" Then
            MayChange = False
        Else
            i = -1
            If OwnField(nm) < 0 Then i = c.FindVar(nm, mIdx, amb)
            If i >= 0 Then
                If c.VarIsConst(i) Then Exit Function
            End If
            MayChange = MayCall(Later)
        End If
    Case Else
        MayChange = MayCall(Later)
    End Select
End Function

' Working out Node might run code of the program (a procedure, a property, a default member, a
' Class_Initialize), which could change any variable it can reach.
Private Function MayCall(ByVal Node As Long) As Boolean
    Dim i As Long, amb As Boolean, nm As String, prob As String
    Do While Node <> 0
        Select Case m.Kind(Node)
        Case ND_STR, ND_NUM, ND_BOOL, ND_NOTHING, ND_MISSING, ND_ADDRESSOF
        Case ND_NAME
            nm = m.Text(Node)
            i = FindLocal(nm)
            If i >= 0 Then
                If mLConst(i) = 0 Then
                    If IsObj(mLType(i)) Then MayCall = True: Exit Function
                End If
            ElseIf m.IsClass And LCase$(nm) = "me" Then
                MayCall = True: Exit Function    ' its default member may be read
            ElseIf OwnField(nm) >= 0 Then
                If IsObj(FieldType(OwnField(nm))) Then MayCall = True: Exit Function
            Else
                i = c.FindVar(nm, mIdx, amb)
                If i < 0 Then MayCall = True: Exit Function       ' a procedure
                If Not c.VarIsConst(i) Then
                    If IsObj(c.Module(c.VarModule(i)).TypeId(c.VarNode(i))) Then MayCall = True: Exit Function
                End If
            End If
        Case ND_UNARY, ND_ARG
            If MayCall(m.A(Node)) Then MayCall = True: Exit Function
        Case ND_BINARY
            If MayCall(m.A(Node)) Or MayCall(m.B(Node)) Then MayCall = True: Exit Function
        Case ND_MEMBER
            ' a member of a UDT runs what working out the UDT runs, a member of an Enum nothing;
            ' anything else may be a call
            If EnumConst(Node, prob) < 0 Then
                If Not IsUdtMember(Node) Then MayCall = True: Exit Function
                If MayCall(m.A(Node)) Then MayCall = True: Exit Function
            End If
        Case ND_INDEX
            ' an element runs what its indices and array run (an As New element may run Class_Initialize)
            ' (of an object in a Variant they run its default member: code of the program only when a class of it has such a one)
            If Not IsElementRef(Node, True) Then
                If c.DefaultsTakeArgs Then MayCall = True: Exit Function
                If Not (IsVariantIndex(Node) And PlaceType(Node, i)) Then MayCall = True: Exit Function
            End If
            If ElemsAsNew(m.A(Node)) Then MayCall = True: Exit Function
            If MayCall(m.A(Node)) Or MayCall(m.B(Node)) Then MayCall = True: Exit Function
        Case Else
            ' a call, a member, New, TypeOf of a call ...
            MayCall = True: Exit Function
        End Select
        If m.Kind(Node) = ND_ARG Then Node = m.NextNode(Node) Else Node = 0
    Loop
End Function

' The plain name Name (lower case) is used anywhere in the expression (or argument list) Node.
Private Function NameIn(ByVal Node As Long, ByVal Name As String) As Boolean
    Do While Node <> 0
        Select Case m.Kind(Node)
        Case ND_NAME
            If LCase$(m.Text(Node)) = Name Then NameIn = True: Exit Function
        Case ND_MEMBER, ND_UNARY, ND_TYPEOF, ND_ARG, ND_NAMEDARG, ND_BYVAL
            If NameIn(m.A(Node), Name) Then NameIn = True: Exit Function
        Case ND_ITEMS
            If NameIn(m.B(Node), Name) Then NameIn = True: Exit Function
        Case ND_INDEX, ND_BINARY
            If NameIn(m.A(Node), Name) Or NameIn(m.B(Node), Name) Then NameIn = True: Exit Function
        End Select
        If m.Kind(Node) = ND_ARG Then Node = m.NextNode(Node) Else Node = 0
    Loop
End Function

Private Function KindWord(ByVal Kind As Long) As String
    Select Case Kind
    Case PK_GET: KindWord = "Property Get"
    Case PK_LET: KindWord = "Property Let"
    Case PK_SET: KindWord = "Property Set"
    Case Else: KindWord = "Sub or Function"
    End Select
End Function

' object.Name(Args): a call through the object's vtable (or a Friend member, called directly after a
' check of the class: error 97). Kind is what the use needs: PK_PLAIN for a statement or a value (a
' value may also be a Property Get), PK_LET or PK_SET with ValueNode for an assignment.
Private Function GenMemberCall(ByVal Member As Long, ByVal Args As Long, ByVal ValueNode As Long, _
    ByVal Kind As Long, ByVal WantValue As Boolean, ByRef ResTy As Long, ByRef ResTemp As String) As String
    Dim K As Long, p As String, j As Long, pi As Long, fn As String, mv As String
    p = EvalReceiver(m.A(Member), Args, ValueNode, K)
    If mProcFailed Then Exit Function
    If K < 0 Then
        Select Case Kind
        Case PK_LET: j = 4
        Case PK_SET: j = 8
        Case Else: j = IIfL(WantValue, 3, 1)
        End Select
        If K = -2 Then If SafeVariant(m.A(Member), Args, ValueNode) Then j = j Or 32
        GenMemberCall = GenLate(p, m.Text(Member), Args, ValueNode, j, ResTy, ResTemp, K = -2)
        Exit Function
    End If
    If MemberOwner(K, m.Text(Member)) <> K Then p = InnerObject(p, K): K = c.InnerOf(K)
    If IsOpen(K) Or IsForAll(K, m.Text(Member)) Then
        If MemberSlot(K, m.Text(Member), Kind) < 0 And (Kind <> PK_PLAIN Or MemberSlot(K, m.Text(Member), PK_GET) < 0) Then
            ' As Form, As Control: the object may have more members than the class; they are found when the program runs (as VB6)
            Select Case Kind
            Case PK_LET: j = 4
            Case PK_SET: j = 8
            Case Else: j = IIfL(WantValue, 3, 1)
            End Select
            GenMemberCall = GenLate(p, m.Text(Member), Args, ValueNode, j, ResTy, ResTemp)
            Exit Function
        End If
    End If
    pi = MemberTarget(Member, p, K, Kind, WantValue, j, fn, mv)
    If mProcFailed Then Exit Function
    If pi >= 0 Then
        GenMemberCall = GenCall(pi, Args, Member, ResTy, ResTemp, WantValue, fn, mv, ValueNode)
    Else
        GenMemberCall = GenFieldSlot(K, j, fn, mv, Args, ValueNode, Member, ResTy, ResTemp)
    End If
End Function

' The code being made may use what std-lib keeps for itself: std-lib, and what was made from a form's header.
Private Function Privileged() As Boolean
    Privileged = m.IsLibrary
    If m.FirstMade > 0 Then If mProc >= m.FirstMade Then Privileged = True
End Function

' The slot of member Name of kind Kind in class K that the code being made sees, or -1.
Private Function MemberSlot(ByVal K As Long, ByVal Name As String, ByVal Kind As Long) As Long
    MemberSlot = c.FindSlotFor(K, Name, Kind, Privileged())
    If MemberSlot < 0 Then Exit Function
    If c.SlotFriend(K, MemberSlot) Then If Not Privileged() Then MemberSlot = -1: Exit Function
    If Not c.SlotSeen(K, MemberSlot, mIdx) Then MemberSlot = -1
End Function

' Class K is one of std-lib whose objects may have members of their own for a program, as in VB6 (its type library lets these be extended).
Private Function IsOpen(ByVal K As Long) As Boolean
    If m.IsLibrary Or Not c.Module(K).IsLibrary Then Exit Function
    If c.Module(K).ComUnknown Then IsOpen = True: Exit Function
    Select Case c.Module(K).ModuleName
    Case "Form", "MDIForm", "Control", "VBControlExtender", "AmbientProperties", "Collection", "ErrObject", "StdFont", "StdPicture", "GtkForm", "GtkControl": IsOpen = Not Privileged()
    End Select
End Function

' Name is a hidden method that VB6's library gives every control, also those that have none: the call is error 438 when it runs.
Private Function IsForAll(ByVal K As Long, ByVal Name As String) As Boolean
    Select Case LCase$(Name)
    Case "additem", "removeitem", "clear": If c.Module(K).IsLibrary Then If Not Privileged() Then IsForAll = c.Extends(K, "Control") Or c.Extends(K, "GtkControl")
    End Select
End Function

' The procedure that Member of the object P (of class K, not Nothing) names; -1 for a Public variable (slot j) and after an
' error. Fn is its address from the vtable ("" for a class nothing implements, and for a Friend member, whose object is checked here: error 97), Mv the start of
' the object. Kind becomes PK_GET when a value is wanted and Member is a property.
Private Function MemberTarget(ByVal Member As Long, ByVal P As String, ByVal K As Long, ByRef Kind As Long, ByVal WantValue As Boolean, _
    ByRef j As Long, ByRef Fn As String, ByRef Mv As String) As Long
    Dim pi As Long, nm As String, vt As String
    MemberTarget = -1
    nm = m.Text(Member)
    j = c.FindSlotFor(K, nm, Kind, Privileged())
    If j >= 0 Then If c.SlotFriend(K, j) And Not Privileged() Then j = -1
    If j >= 0 Then If Not c.SlotSeen(K, j, mIdx) Then j = -1              ' (a Function of std-lib's class must not hide a control's own Property)
    If j < 0 And Kind = PK_PLAIN And WantValue Then
        j = c.FindSlotFor(K, nm, PK_GET, Privileged())
        If j >= 0 Then Kind = PK_GET
    End If
    If j >= 0 Then If c.SlotFriend(K, j) And Not Privileged() Then j = -1
    If j >= 0 Then If Not c.SlotSeen(K, j, mIdx) Then j = -1
    If j < 0 Then
        ' a Friend member
        pi = c.FindProcKind(nm, K, Kind)
        If pi < 0 And Kind = PK_PLAIN And WantValue Then
            pi = c.FindProcKind(nm, K, PK_GET)
        End If
        If pi >= 0 Then
            If (c.Module(K).Flags(c.ProcNode(pi)) And PF_FRIEND) = 0 Then pi = -1
        End If
        If pi >= 0 Then
            ' Friend is for the project the class is in: std-lib's are not the program's
            If c.Module(K).IsLibrary And Not Privileged() Then pi = -1
        End If
        If pi < 0 Then
            If Kind <> PK_PLAIN Then j = c.FindFieldIn(K, nm) Else j = -1
            If j >= 0 Then If (c.Module(K).Flags(c.FieldNode(K, j)) And DF_CONTROL) = 0 Then j = -1
            If j >= 0 Then
                Err1 Member, nm & " is a control of " & c.Module(K).ModuleName & ": it cannot be assigned to"
            ElseIf IsControlArray(TY_CLASS + K) Then
                Err1 Member, "a control array has no member " & nm & " (its elements have: Name(index)." & nm & ")"
            ElseIf Kind = PK_PLAIN Then
                Err1 Member, Replace(c.Module(K).ModuleName & " has no member " & nm, "@", "")
            ElseIf Kind = PK_LET And IsReadOnly(K, nm) Then
                Err1 Member, "Can't assign to read-only property " & Replace(c.Module(K).ModuleName, "@", "") & "." & nm
            Else
                Err1 Member, Replace(c.Module(K).ModuleName, "@", "") & " has no " & KindWord(Kind) & " " & nm
            End If
            Exit Function
        End If
        Dim ci As String, cip As String, other As String
        vt = NewTmp(): Emit vt & " = load ptr, ptr " & p & ", align 8"
        cip = NewTmp(): Emit cip & " = getelementptr inbounds i8, ptr " & vt & ", i64 -16"
        ci = NewTmp(): Emit ci & " = load ptr, ptr " & cip & ", align 8"
        NeedClassInfo K
        other = NewTmp(): Emit other & " = icmp ne ptr " & ci & ", " & SymRef(c.Module(K).SymbolName & ".$ci")
        RaiseIf other, 97
        Mv = ObjStart(P, vt)
        MemberTarget = pi
        Exit Function
    End If
    FindMember K, j, P, Fn, Mv
    If c.SlotProc(K, j) >= 0 Then MemberTarget = c.SlotProc(K, j)
End Function

' Programs see a Property Get Name of class K and no way to store into it.
Private Function IsReadOnly(ByVal K As Long, ByVal Name As String) As Boolean
    IsReadOnly = MemberSlot(K, Name, PK_GET) >= 0 And MemberSlot(K, Name, PK_SET) < 0
End Function

' Where slot j of the object P (of class K) is called: Fn its address from the vtable and Mv the start of the object. Fn is ""
' when nothing implements K: the object can only be of K itself, and its procedure is called directly.
Private Sub FindMember(ByVal K As Long, ByVal j As Long, ByVal P As String, ByRef Fn As String, ByRef Mv As String)
    Dim vt As String, fp As String
    If c.SlotProc(K, j) >= 0 And (Not c.ClassImplemented(K) Or c.IsComClass(K) Or c.SlotAdded(K, j)) Then Fn = "": Mv = P: Exit Sub
    If c.SlotAdded(K, j) Then
        ' (a Public variable that a patch brought: PatchMaker finds its Get, Let or Set, there is no declaration)
        Fn = SymRef(c.Module(K).SymbolName & Choose(c.SlotKind(K, j), ".get.", ".let.", ".set.") & c.FieldText(K, c.SlotField(K, j)))
        Mv = P
        Exit Sub
    End If
    If Not mSeenSlot(c.SlotIndex(K, j)) Then
        mSeenSlot(c.SlotIndex(K, j)) = True
        Want WANT_SLOT, c.SlotIndex(K, j)
    End If
    vt = NewTmp(): Emit vt & " = load ptr, ptr " & P & ", align 8"
    fp = NewTmp(): Emit fp & " = getelementptr inbounds i8, ptr " & vt & ", i64 " & (8 * (VT_FIRST + j))
    Fn = NewTmp(): Emit Fn & " = load ptr, ptr " & fp & ", align 8"
    Mv = ObjStart(P, vt)
End Sub

' The start of the object P points into (vt is P's vtable): P minus the vtable's [-1].
Private Function ObjStart(ByVal P As String, ByVal Vt As String) As String
    Dim offp As String, off As String, neg As String, r As String
    offp = NewTmp(): Emit offp & " = getelementptr inbounds i8, ptr " & Vt & ", i64 -8"
    off = NewTmp(): Emit off & " = load i64, ptr " & offp & ", align 8"
    neg = NewTmp(): Emit neg & " = sub i64 0, " & off
    r = NewTmp(): Emit r & " = getelementptr inbounds i8, ptr " & P & ", i64 " & neg
    ObjStart = r
End Function

' The Get, Let or Set of a Public variable of class K (slot j), through the vtable: Get gives a copy
' (owned by a temporary for a String or object), Let and Set hand over a value the variable keeps.
Private Function GenFieldSlot(ByVal K As Long, ByVal j As Long, ByVal Fn As String, ByVal MeVal As String, _
    ByVal Args As Long, ByVal ValueNode As Long, ByVal Node As Long, ByRef ResTy As Long, ByRef ResTemp As String) As String
    Dim fty As Long, s As String, rs As String, r As String, v As String, vty As Long, ts As String, hold As String
    fty = c.Module(K).TypeId(c.FieldNode(K, c.SlotField(K, j)))
    If Args <> 0 Then Err1 Node, Replace(c.Module(K).ModuleName, "@", "") & "." & c.SlotName(K, j) & " takes no arguments": Exit Function
    If c.SlotKind(K, j) = PK_GET Then
        If Owns(fty) Then
            rs = NewTempSlot(SlotKindOf(fty))
        Else
            mTmp = mTmp + 1
            rs = "%res." & mTmp
            mAlloca.AppendLine "  " & rs & " = alloca " & IrType(fty) & ", align 8"
        End If
        s = NewTmp(): Emit s & " = call i32 " & Fn & "(ptr %tb, ptr " & MeVal & ", ptr " & rs & ")"
        CheckStatus s
        ResTy = fty
        If fty = TY_VARIANT Then ResTemp = rs: GenFieldSlot = rs: Exit Function
        r = NewTmp(): Emit r & " = load " & IrType(fty) & ", ptr " & rs & ", align 8"
        If Owns(fty) Then ResTemp = rs
        GenFieldSlot = r
        Exit Function
    End If
    v = Eval(ValueNode, vty, ts)
    If mProcFailed Then Exit Function
    If fty = TY_VARIANT Then
        If c.SlotKind(K, j) = PK_SET Then
            CheckSetValue v, vty, ValueNode
            If mProcFailed Then Exit Function
            v = HoldVariant(v, vty, ts, ValueNode)
        Else
            v = LetVariant(v, vty, ts, ValueNode)
        End If
    ElseIf c.SlotKind(K, j) = PK_SET Then
        v = HeldObject(v, vty, ts, fty, ValueNode, hold)
        If hold <> "" Then Emit "store ptr null, ptr " & hold & ", align 8"
    ElseIf fty = TY_STRING Then
        v = OwnedString(v, vty, ts, ValueNode)
    Else
        v = Convert(v, vty, fty, ValueNode)
    End If
    If mProcFailed Then Exit Function
    s = NewTmp(): Emit s & " = call i32 " & Fn & "(ptr %tb, ptr " & MeVal & ", " & IrType(fty) & " " & v & ")"
    CheckStatus s
End Function

' An object used where a plain value is needed: the value of its default member (VB_UserMemId = 0).
' The object is held for the call. Error 91 for Nothing.
Private Function DefaultValue(ByVal V As String, ByVal Ty As Long, ByVal Node As Long, ByRef ResTy As Long, _
    ByRef ResTemp As String) As String
    Dim K As Long, nm As String, j As Long, z As String, t As String, fn As String, mv As String
    ResTy = TY_LONG
    ResTemp = ""
    DefaultValue = "0"
    If Ty = TY_NOTHING Then Err1 Node, "Nothing cannot be used as a value": Exit Function
    K = Ty - TY_CLASS
    If c.InnerOf(K) >= 0 Then
        z = NewTmp(): Emit z & " = icmp eq ptr " & V & ", null"
        RaiseIf z, 91
        V = InnerObject(V, K): K = c.InnerOf(K)
    End If
    If Ty = ObjectType() Then
        t = HoldVariant(V, Ty, "", Node)
        If c.CopiedName("") Then If FromProgram() Then DefaultValue = GenLate(V, "", 0, 0, 3, ResTy, ResTemp): Exit Function
        ResTemp = NewTempSlot(SK_VARIANT)
        ResTy = TY_VARIANT
        DefaultValue = ResTemp
        CheckStatus RuntimeCallRaw("VarDefault", "i64 " & PtrToInt(t) & ", i64 " & PtrToInt(ResTemp), "")
        Exit Function
    End If
    nm = c.ClassDefault(K)
    If nm = "" Then Err1 Node, TypeName2(Ty) & " has no default member, so it cannot be used as a value": Exit Function
    j = c.FindSlot(K, nm, PK_GET)
    If j < 0 Then j = c.FindSlot(K, nm, PK_PLAIN)
    If j < 0 Then Err1 Node, "the default member " & nm & " of " & TypeName2(Ty) & " gives no value": Exit Function
    z = NewTmp(): Emit z & " = icmp eq ptr " & V & ", null"
    RaiseIf z, 91
    AddRefValue V
    t = NewTempSlot(SK_OBJECT)
    Emit "store ptr " & V & ", ptr " & t & ", align 8"
    FindMember K, j, V, fn, mv
    If c.SlotProc(K, j) >= 0 Then
        DefaultValue = GenCall(c.SlotProc(K, j), 0, Node, ResTy, ResTemp, True, fn, mv, 0)
    Else
        DefaultValue = GenFieldSlot(K, j, fn, mv, 0, 0, Node, ResTy, ResTemp)
    End If
End Function

' Member (object.Name) is a Function or Property that gives an object and has no Property Let.
Private Function GivesOnlyObject(ByVal Member As Long) As Boolean
    Dim ty As Long
    ty = TypeOfNode(m.A(Member))
    If Not c.IsClassType(ty) Then Exit Function
    ty = TY_CLASS + MemberOwner(ty - TY_CLASS, m.Text(Member))
    If MemberSlot(ty - TY_CLASS, m.Text(Member), PK_LET) >= 0 Then Exit Function
    If c.FindProcKind(m.Text(Member), ty - TY_CLASS, PK_LET) >= 0 Then Exit Function
    GivesOnlyObject = c.IsClassType(MemberResultType(ty - TY_CLASS, m.Text(Member)))
End Function

' object = value (no Set): the default member's Property Let, as VB6.
Private Sub GenDefaultLet(ByVal Target As Long, ByVal ValueNode As Long)
    Dim K As Long, nm As String, j As Long, p As String, fn As String, mv As String
    Dim rty As Long, rts As String, v As String
    p = EvalReceiver(Target, 0, ValueNode, K)
    If mProcFailed Then Exit Sub
    If K < 0 Then
        ' (the project's copy of a default member is found as other late members are)
        If c.CopiedName("") Then If FromProgram() Then v = GenLate(p, "", 0, ValueNode, 4, rty, rts, K = -2): Exit Sub
        v = Eval(ValueNode, rty, rts)
        If mProcFailed Then Exit Sub
        v = LetVariant(v, rty, rts, ValueNode)
        If mProcFailed Then Exit Sub
        CheckStatus RuntimeCallRaw("VarDefaultLet", "i64 " & PtrToInt(p) & ", i64 " & PtrToInt(v), "")
        Exit Sub
    End If
    If c.InnerOf(K) >= 0 Then p = InnerObject(p, K): K = c.InnerOf(K)
    nm = c.ClassDefault(K)
    If nm = "" Then Err1 Target, "an object is given with Set (" & c.Module(K).ModuleName & " has no default member)": Exit Sub
    j = c.FindSlot(K, nm, PK_LET)
    If j < 0 Then Err1 Target, "the default member " & nm & " of " & c.Module(K).ModuleName & " cannot be assigned to": Exit Sub
    FindMember K, j, p, fn, mv
    If c.SlotProc(K, j) >= 0 Then
        v = GenCall(c.SlotProc(K, j), 0, Target, rty, rts, False, fn, mv, ValueNode)
    Else
        v = GenFieldSlot(K, j, fn, mv, 0, ValueNode, Target, rty, rts)
    End If
End Sub

' The type of Node, which is Me: in a UserControl its own class, or for the name UserControl that of std-lib's.
Private Function TypeOfMe(ByVal Node As Long) As Long
    TypeOfMe = TY_CLASS + mIdx
    If m.Flags(Node) = 1 Then TypeOfMe = TY_CLASS + c.ClassBase(mIdx)
End Function

' The type an expression has, for a plain name or a call by name (without making code); TY_NONE when
' it cannot be told that simply.
Private Function StaticType(ByVal Node As Long) As Long
    Dim i As Long, amb As Boolean
    StaticType = TY_NONE
    If m.Kind(Node) <> ND_NAME Then Exit Function
    i = FindLocal(m.Text(Node))
    If i >= 0 Then StaticType = mLType(i): Exit Function
    If m.IsClass Then
        If LCase$(m.Text(Node)) = "me" Then StaticType = TypeOfMe(Node): Exit Function
        i = OwnField(m.Text(Node))
        If i >= 0 Then StaticType = FieldType(i): Exit Function
    End If
    i = c.FindVar(m.Text(Node), mIdx, amb)
    If i >= 0 Then StaticType = c.Module(c.VarModule(i)).TypeId(c.VarNode(i)): Exit Function
    i = NamedProc(c.FindProc(m.Text(Node), mIdx, amb), Node)
    If i >= 0 Then
        If (c.Module(c.ProcModule(i)).Flags(c.ProcNode(i)) And PF_FUNCTION) <> 0 Then
            StaticType = c.Module(c.ProcModule(i)).TypeId(c.ProcNode(i))
        End If
    End If
End Function

' Set target = value.
Private Sub GenSet(ByVal Node As Long)
    Dim target As Long, slot As String, ty As Long, v As String, vty As Long, ts As String, hold As String
    Dim old As String, o As String, pi As Long, rty As Long, rts As String
    target = m.A(Node)
    mSetValue = m.B(Node)
    If m.Kind(target) = ND_MEMBER And ModuleOfRef(m.A(target)) < 0 And Not IsUdtMember(target) Then
        v = GenMemberCall(target, 0, m.B(Node), PK_SET, False, rty, rts)
        Exit Sub
    End If
    pi = OwnProperty(target, PK_SET)
    If pi >= 0 Then
        v = GenCall(pi, 0, Node, rty, rts, False, "", "", m.B(Node))
        Exit Sub
    End If
    If m.Kind(target) = ND_INDEX Then
        If ChangesCopy(target) Then Exit Sub
        If IsVariantIndex(target) Then GenVariantStore target, m.B(Node), True: Exit Sub
        ' Set object.Property(arguments) = value, and the same inside its class
        If m.Kind(m.A(target)) = ND_MEMBER Then
            If ModuleOfRef(m.A(m.A(target))) < 0 And Not IsUdtMember(m.A(target)) Then
                v = GenMemberCall(m.A(target), m.B(target), m.B(Node), PK_SET, False, rty, rts)
                Exit Sub
            End If
        End If
        pi = OwnProperty(m.A(target), PK_SET)
        If pi >= 0 Then
            v = GenCall(pi, m.B(target), Node, rty, rts, False, "", "", m.B(Node))
            Exit Sub
        End If
        If Not IsElementRef(target, True) Then Err1 Node, "Set needs an object variable or an element of an array": Exit Sub
    End If
    If m.Kind(target) = ND_NAME Then
        If FindLocal(m.Text(target)) < 0 And OwnField(m.Text(target)) < 0 Then
            Dim amb As Boolean
            pi = c.FindVar(m.Text(target), mIdx, amb)
            If pi >= 0 Then
                ' (the Printer can be another one of the Printers)
                If c.VarIsSelf(pi) And c.Module(c.VarModule(pi)).NotCreatable And c.Module(c.VarModule(pi)).IsLibrary And _
                    LCase$(m.Text(target)) <> "printer" Then Err1 target, m.Text(target) & " is always there and cannot be Set": Exit Sub
            End If
        End If
    End If
    If WithEventsField(target) >= 0 Then GenWithEventsSet Node, WithEventsField(target): Exit Sub
    v = Eval(m.B(Node), vty, ts)
    If mProcFailed Then Exit Sub
    ' Set a(i) = value, Set u.x = value: the value first, then the element or member
    If m.Kind(target) = ND_INDEX Or IsUdtMember(target) Then Stabilize v, vty, ts, m.B(Node), target
    If Not LValueOf(target, slot, ty) Then Exit Sub
    If ty = TY_VARIANT Then
        If vty <> TY_VARIANT And Not IsObj(vty) Then Err1 Node, "Set needs an object (" & AType(vty) & " is given)": Exit Sub
        If MayRef(target) Then
            v = HoldVariant(v, vty, ts, m.B(Node))
            UntieVariant v, vty
            CheckStatus RuntimeCallRaw("VarRefSet", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        ElseIf vty = TY_VARIANT Then
            If MayBeOthers(vty) And OthersReach(target) Then v = HoldVariant(v, vty, "", m.B(Node)): UntieVariant v, vty
            CheckStatus RuntimeCallRaw("VarSet", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        Else
            v = HoldVariant(v, vty, ts, m.B(Node))
            If OthersReach(target) Then UntieVariant v, vty
            CheckStatus RuntimeCallRaw("VarMove", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v), "")
        End If
        Exit Sub
    End If
    If Not c.IsClassType(ty) Then Err1 Node, "Set needs an object variable": Exit Sub
    o = HeldObject(v, vty, ts, ty, m.B(Node), hold)
    If mProcFailed Then Exit Sub
    If hold <> "" Then If MayBeOthers(ty) And MayBeOthers(vty) Then If OthersReach(target) Then UntieObject hold, IIfL(vty <> TY_VARIANT And Not c.IsComClass(ty - TY_CLASS), vty, ty): o = LoadPtr(hold)
    old = NewTmp()
    Emit old & " = load ptr, ptr " & slot & ", align 8"
    Emit "store ptr " & o & ", ptr " & slot & ", align 8"
    If hold <> "" Then Emit "store ptr null, ptr " & hold & ", align 8"
    ReleaseValue old
End Sub

' Other threads can get at what is stored in Target: everything but a variable of the procedure itself (a ByRef parameter may be any variable).
Private Function OthersReach(ByVal Target As Long) As Boolean
    Dim i As Long
    OthersReach = True
    If m.Kind(Target) <> ND_NAME Then Exit Function
    i = FindLocal(m.Text(Target))
    If i < 0 Then Exit Function
    If mLShared(i) Then Exit Function
    OthersReach = (Left$(mLSlot(i), 2) = "%p" And IsNumeric(Mid$(mLSlot(i), 3)) And Not mLOwned(i))
End Function

' A variable of the type Ty can hold an object of another program, in a program whose threads have forms of their own (SysCross.KeepFree).
Private Function MayBeOthers(ByVal Ty As Long) As Boolean
    MayBeOthers = c.OthersCome(Ty) And Not m.IsLibrary
End Function

' What Slot holds, counted, and what the Variant at V does, is stored where other threads can get at it (Runtime.ObjFree, VarFreed).
Private Sub UntieObject(ByVal Slot As String, ByVal Ty As Long)
    CheckStatus RuntimeCallRaw("ObjFree", "i64 " & PtrToInt(Slot) & ", i64 " & ForeignInfo(Ty), "")
End Sub

Private Sub UntieVariant(ByVal V As String, ByVal VTy As Long)
    If MayBeOthers(VTy) Then CheckStatus RuntimeCallRaw("VarFreed", "i64 " & PtrToInt(V), "")
End Sub

' Node names a WithEvents variable of this class: its number among the class's fields, else -1.
Private Function WithEventsField(ByVal Node As Long) As Long
    Dim k As Long
    WithEventsField = -1
    If m.Kind(Node) <> ND_NAME Then Exit Function
    If FindLocal(m.Text(Node)) >= 0 Then Exit Function
    k = OwnField(m.Text(Node))
    If k < 0 Then Exit Function
    If (m.Flags(c.FieldNode(mIdx, k)) And DF_WITHEVENTS) <> 0 Then WithEventsField = k
End Function

' Set W = value, W a WithEvents variable: through its Set, which connects and disconnects
' (ClassGen.WriteWithEventsSet); the value is handed over to it.
Private Sub GenWithEventsSet(ByVal Node As Long, ByVal k As Long)
    Dim v As String, vty As Long, ts As String, o As String, hold As String, s As String
    v = Eval(m.B(Node), vty, ts)
    If mProcFailed Then Exit Sub
    o = HeldObject(v, vty, ts, FieldType(k), m.B(Node), hold)
    If mProcFailed Then Exit Sub
    If hold <> "" Then Emit "store ptr null, ptr " & hold & ", align 8"
    s = NewTmp()
    Emit s & " = call i32 " & SymRef(m.SymbolName & ".set." & m.Text(c.FieldNode(mIdx, k))) & "(ptr %tb, ptr %me, ptr " & o & ")"
    CheckStatus s
End Sub

' RaiseEvent Name(arguments) (compiler/DESIGN.md "Events"): the arguments are worked out once, as for a
' call; then every connected handler of the event is called in turn, with its object as Me. A ByVal
' String or object is copied for each handler (each owns its own). An error in a handler ends the
' program (Runtime.EventEnd).
Private Sub GenRaise(ByVal Node As Long)
    Dim ei As Long, en As Long, n As Long, k As Long, i As Long, p As Long, tag As Long
    Dim ex() As Long, seq() As Long, pnode() As Long, vals() As String, tys() As Long, temps() As String
    Dim fixSaved As String, lslot As String, islot As String, oslot As String, fslot As String
    Dim lst As String, z As String, lp As String, cl As String, dn As String
    Dim f As String, o As String, op As String, fp As String, argList As String, s As String, bad As String
    Dim cs As String, sc As String, cok As String, cbad As String, cv As String, efail As String, cp As String, em As SourceModule, outer As Long, lockMark As Long
    Dim away As Boolean, parts() As String, notes As String, used As String
    ei = c.FindEvent(mIdx, m.Text(Node))
    If c.Carries And Not m.IsLibrary Then away = (c.HomeAt(mIdx) <> 0)
    If ei >= 0 Then If c.IsControlClass(mIdx) Then If Not c.EventIsOwn(mIdx, ei) Then ei = -1
    If ei < 0 Then Err1 Node, m.ModuleName & " has no event named " & m.Text(Node): Exit Sub
    en = c.EventNode(mIdx, ei)
    Set em = c.Module(c.EventModule(mIdx, ei))
    If Not MatchArgs(em, en, m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Sub
    ReDim vals(0 To n): ReDim tys(0 To n): ReDim temps(0 To n)
    lockMark = mTempCount
    fixSaved = mFixBack: mFixBack = ""
    For k = 1 To n
        i = seq(k)
        p = pnode(i)
        If ex(i) = 0 Then Err1 Node, "the argument " & em.Text(p) & " of the event " & em.Text(en) & " is missing": Exit Sub
        If m.Kind(ex(i)) = ND_MISSING Then Err1 ex(i), "the argument " & em.Text(p) & " of the event " & em.Text(en) & " cannot be left out": Exit Sub
        vals(i) = ArgValue(em, p, ex(i), tys(i), temps(i))
        If mProcFailed Then Exit Sub
    Next
    mTmp = mTmp + 1
    tag = mTmp
    islot = "%evi." & tag: oslot = "%evo." & tag: fslot = "%evf." & tag
    mAlloca.AppendLine "  " & islot & " = alloca i64, align 8"
    mAlloca.AppendLine "  " & oslot & " = alloca i64, align 8"
    mAlloca.AppendLine "  " & fslot & " = alloca i64, align 8"
    Emit "store i64 0, ptr " & islot & ", align 8"
    ' (too little stack for a handler is an error of this statement, which can be handled; in the handler it could not)
    If Not m.IsLibrary Then CheckStatus RuntimeCallRaw("StackRoom", "i64 8192", "")
    ' the list of connections (0: none was ever made; another thread may be making it)
    lslot = NewTmp(): Emit lslot & " = getelementptr inbounds i8, ptr %me, i64 " & c.EventListOffset(mIdx)
    lst = NewTmp(): Emit lst & " = load atomic i64, ptr " & lslot & " acquire, align 8"
    lp = NewLabel(): cl = NewLabel(): dn = NewLabel()
    If c.IsControlClass(mIdx) Then
        EmitTerm "br label %" & lp
    Else
        z = NewTmp(): Emit z & " = icmp eq i64 " & lst & ", 0"
        EmitTerm "br i1 " & z & ", label %" & dn & ", label %" & lp
    End If
    ' the next handler
    StartBlock lp
    If c.IsControlClass(mIdx) Then
        ' first those of the form it stands on, then those of variables of this class
        outer = c.OuterOf(mIdx)
        k = c.FindFieldIn(c.ClassBase(mIdx), "mOuter")
        z = NewTmp(): Emit z & " = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(c.ClassBase(mIdx), k)
        s = NewTmp(): Emit s & " = load i64, ptr " & z & ", align 8"
        s = RuntimeCallRaw("EvNextOuter", "i64 " & lst & ", i64 " & s & ", i64 " & c.EventListOffset(outer) & ", ptr " & islot & ", i32 " & ei & ", i32 " & _
            (ei + c.InnerEventShift(outer)) & ", ptr " & oslot, fslot)
    Else
        s = RuntimeCallRaw("EvNext", "i64 " & lst & ", ptr " & islot & ", i32 " & ei & ", ptr " & oslot, fslot)
    End If
    f = NewTmp(): Emit f & " = load i64, ptr " & fslot & ", align 8"
    z = NewTmp(): Emit z & " = icmp eq i64 " & f & ", 0"
    EmitTerm "br i1 " & z & ", label %" & dn & ", label %" & cl
    StartBlock cl
    o = NewTmp(): Emit o & " = load i64, ptr " & oslot & ", align 8"
    op = NewTmp(): Emit op & " = inttoptr i64 " & o & " to ptr"
    fp = NewTmp(): Emit fp & " = inttoptr i64 " & f & " to ptr"
    argList = "ptr %tb, ptr " & op
    p = em.A(en)
    ReDim parts(0 To n + 2)
    parts(1) = "ptr %me"
    parts(2) = "ptr " & op
    notes = mObjects: mObjects = ""
    i = 0
    Do While p <> 0
        i = i + 1
        k = Len(argList)
        If away Then NoteObject i + 2, em.TypeId(p), IIfL((em.Flags(p) And PM_BYVAL) <> 0, 0, 2)
        If (em.Flags(p) And PM_BYVAL) <> 0 Then
            If em.TypeId(p) = TY_STRING Then
                ' this handler's own copy
                mTmp = mTmp + 1
                cs = "%evc." & mTmp
                mAlloca.AppendLine "  " & cs & " = alloca i64, align 8"
                sc = RuntimeCallRaw("StrCopy", "i64 " & PtrToInt(vals(i)), cs)
                cok = NewLabel(): cbad = NewLabel()
                bad = NewTmp(): Emit bad & " = icmp ne i32 " & sc & ", 0"
                EmitTerm "br i1 " & bad & ", label %" & cbad & ", label %" & cok
                StartBlock cbad
                ReleaseValue op
                Emit "store i32 " & sc & ", ptr %status, align 4"
                EmitBr mStmtErr
                StartBlock cok
                cv = NewTmp(): Emit cv & " = load i64, ptr " & cs & ", align 8"
                cp = NewTmp(): Emit cp & " = inttoptr i64 " & cv & " to ptr"
                argList = argList & ", ptr " & cp
            ElseIf em.TypeId(p) = TY_VARIANT Then
                ' this handler's own copy, which the handler empties
                cs = NewTempSlot(SK_VARIANT)
                sc = RuntimeCallRaw("VarCopy", "i64 " & PtrToInt(cs) & ", i64 " & PtrToInt(vals(i)), "")
                cok = NewLabel(): cbad = NewLabel()
                bad = NewTmp(): Emit bad & " = icmp ne i32 " & sc & ", 0"
                EmitTerm "br i1 " & bad & ", label %" & cbad & ", label %" & cok
                StartBlock cbad
                ReleaseValue op
                Emit "store i32 " & sc & ", ptr %status, align 4"
                EmitBr mStmtErr
                StartBlock cok
                argList = argList & ", ptr " & cs
            ElseIf IsObj(em.TypeId(p)) Then
                AddRefValue vals(i)
                argList = argList & ", ptr " & vals(i)
            Else
                argList = argList & ", " & IrType(em.TypeId(p)) & " " & vals(i)
            End If
        Else
            argList = argList & ", ptr " & vals(i)
        End If
        parts(i + 2) = Mid$(argList, k + 3)
        p = em.NextNode(p)
    Loop
    ' (the library starts code of the program only here: Carry.EventComes says what that means where several threads have forms)
    If c.Carries And m.IsLibrary Then used = EventComes(c.HomeAt(mIdx) <> 0)
    If away Then
        s = CallAtHome(fp, argList, parts, i + 2)
    Else
        s = NewTmp()
        Emit s & " = call i32 " & fp & "(" & argList & ")"
    End If
    If used <> "" Then EventGone used
    mObjects = notes
    ReleaseValue op
    bad = NewTmp(): Emit bad & " = icmp ne i32 " & s & ", 0"
    efail = NewLabel()
    EmitTerm "br i1 " & bad & ", label %" & efail & ", label %" & lp
    StartBlock efail
    RuntimeCallNoCheck "EventEnd", "i32 " & s
    EmitTerm "unreachable"
    StartBlock dn
    If c.IsControlClass(mIdx) Then If c.EventHandled("VBControlExtender", "ObjectEvent") Then GenObjectEvent em, en, vals
    FixBack
    ReleaseLocks lockMark
    mFixBack = fixSaved
End Sub

' The event En of Em, a UserControl's own, was raised with the arguments Vals: now ObjectEvent of what its form sees of it
' (Components.TellObjectEvent), with references to the arguments.
' The handler Fp of an event of this form or UserControl is called, on the thread of the form (compiler/DESIGN.md "Forms and threads"): this one waits. Parts: what raises
' it, and the N - 1 arguments, the handler's object first, each with its type. Gives the status.
Private Function CallAtHome(ByVal Fp As String, ByVal Args As String, Parts() As String, ByVal N As Long) As String
    Dim t As TextBuilder, i As Long, ty As String, tys As String, all As String, frame As String, res As String, shape As String, carrier As String
    Dim a As String, slot As String, own As String, v As String, go As String, here As String, done As String
    mTmp = mTmp + 1
    mRaises = mRaises + 1
    carrier = m.SymbolName & ".$raise." & mRaises
    frame = "%evr." & mTmp: res = "%evs." & mTmp
    ReDim Preserve Parts(0 To N)
    Parts(0) = "ptr %tb"
    For i = 1 To N
        tys = tys & Left$(Parts(i), InStr(Parts(i), " ") - 1) & ", "
    Next
    ' (the handler comes last: the places of the arguments are those of a member's)
    tys = "{ " & tys & "ptr }"
    Set t = New TextBuilder
    t.AppendLine "define internal i32 " & SymRef(carrier) & "(i64 %tbi, i64 %fi) #0 {"
    t.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    t.AppendLine "  %f = inttoptr i64 %fi to ptr"
    mAlloca.AppendLine "  " & frame & " = alloca " & tys & ", align 16"
    mAlloca.AppendLine "  " & res & " = alloca i32, align 4"
    a = NewTmp(): Emit a & " = getelementptr inbounds i8, ptr %me, i64 " & c.HomeAt(mIdx)
    slot = PtrToInt(a)
    v = NewTmp(): Emit v & " = load atomic i64, ptr " & a & " monotonic, align 8"
    a = NewTmp(): Emit a & " = getelementptr inbounds i8, ptr %tb, i64 " & (TB_OWN + c.VarThreadAt(c.FindVarQualified(c.FindModule("Carry", -1), "HomeNumber", c.FindModule("Carry", -1))))
    own = NewTmp(): Emit own & " = load i64, ptr " & a & ", align 8"
    a = NewTmp(): Emit a & " = icmp eq i64 " & v & ", " & own
    go = NewLabel(): here = NewLabel(): done = NewLabel()
    EmitTerm "br i1 " & a & ", label %" & here & ", label %" & go
    StartBlock go
    For i = 1 To N + 1
        If i <= N Then ty = Left$(Parts(i), InStr(Parts(i), " ") - 1) Else ty = "ptr"
        a = NewTmp(): Emit a & " = getelementptr inbounds " & tys & ", ptr " & frame & ", i32 0, i32 " & (i - 1)
        If i <= N Then Emit "store " & Parts(i) & ", ptr " & a Else Emit "store ptr " & Fp & ", ptr " & a
        t.AppendLine "  %a" & i & " = getelementptr inbounds " & tys & ", ptr %f, i32 0, i32 " & (i - 1)
        t.AppendLine "  %v" & i & " = load " & ty & ", ptr %a" & i
        If i > 1 And i <= N Then all = all & ", " & ty & " %v" & i
    Next
    t.AppendLine "  %r = call i32 %v" & (N + 1) & "(ptr %tb" & all & ")"
    t.AppendLine "  ret i32 %r"
    t.AppendLine "}"
    mOut.Append t.ToText()
    shape = CrossShape(Parts)
    If shape = "" Then
        shape = "0"
    Else
        mOut.AppendLine SymRef(carrier & ".shape") & " = internal constant " & shape
        shape = "ptrtoint (ptr " & SymRef(carrier & ".shape") & " to i64)"
    End If
    ' (no door: the event of a form that is not loaded needs no thread of its own)
    a = PtrToInt(frame)
    v = NewTmp(): Emit v & " = call i32 " & ProcRef(c.NeedRuntime("Carry", "CarryHome")) & "(ptr %tb, i64 ptrtoint (ptr " & SymRef(carrier) & " to i64), i64 " & a & _
        ", i64 0, i64 " & shape & ", i64 " & slot & ", ptr " & res & ")"
    v = NewTmp(): Emit v & " = load i32, ptr " & res & ", align 4"
    a = NewTmp(): Emit a & " = icmp eq i32 " & v & ", -1"
    EmitTerm "br i1 " & a & ", label %" & here & ", label %" & done
    StartBlock here
    slot = EventComes(True)
    v = NewTmp(): Emit v & " = call i32 " & Fp & "(" & Args & ")"
    EventGone slot
    Emit "store i32 " & v & ", ptr " & res & ", align 4"
    EmitTerm "br label %" & done
    StartBlock done
    CallAtHome = NewTmp()
    Emit CallAtHome & " = load i32, ptr " & res & ", align 4"
End Function

' An event begins: gives where Carry keeps what it must know of it (EVENT_BYTES). OnForm: what raises it stands on a form, or is one.
Private Function EventComes(ByVal OnForm As Boolean) As String
    Dim obj As String
    mTmp = mTmp + 1
    EventComes = "%evu." & mTmp
    mAlloca.AppendLine "  " & EventComes & " = alloca [" & EVENT_BYTES & " x i8], align 8"
    obj = "0"
    If OnForm Then obj = PtrToInt("%me")
    obj = NeedEvent("EventComes") & "(ptr %tb, i64 " & PtrToInt(EventComes) & ", i64 " & obj & ")"
    mTmp = mTmp + 1
    Emit "%evx." & mTmp & " = call i32 " & obj
End Function

Private Sub EventGone(ByVal Used As String)
    Dim s As String
    s = NeedEvent("EventGone") & "(ptr %tb, i64 " & PtrToInt(Used) & ")"
    mTmp = mTmp + 1
    Emit "%evx." & mTmp & " = call i32 " & s
End Sub

Private Function NeedEvent(ByVal Name As String) As String
    NeedEvent = ProcRef(c.NeedRuntime("Carry", Name))
End Function

Private Sub GenObjectEvent(ByVal em As SourceModule, ByVal En As Long, Vals() As String)
    Dim n As Long, p As Long, i As Long, list As String, names As String, r As String, x As String, ty As Long, z As String, s As String
    p = em.A(En)
    Do While p <> 0
        n = n + 1
        p = em.NextNode(p)
    Loop
    mTmp = mTmp + 1
    list = "%late." & mTmp
    mAlloca.AppendLine "  " & list & " = alloca [" & (n + 1) & " x ptr], align 8"
    p = em.A(En)
    Do While p <> 0
        ty = em.TypeId(p)
        If i > 0 Then names = names & "|"
        names = names & em.Text(p)
        i = i + 1
        If ty = TY_VARIANT Then
            mTmp = mTmp + 1
            r = "%ref." & mTmp
            mAlloca.AppendLine "  " & r & " = alloca [3 x i64], align 16"
            CheckStatus RuntimeCallRaw("VarRefOf", "i64 " & PtrToInt(r) & ", i64 " & PtrToInt(Vals(i)), "")
        ElseIf c.VariantWord(ty) < 0 Then
            r = RefTo(0, "null", "0")
        Else
            x = Vals(i)
            If (em.Flags(p) And PM_BYVAL) <> 0 Then
                mTmp = mTmp + 1
                x = "%evv." & mTmp
                mAlloca.AppendLine "  " & x & " = alloca " & IrType(ty) & ", align 8"
                Emit "store " & IrType(ty) & " " & Vals(i) & ", ptr " & x & ", align 8"
            End If
            If c.IsArrayType(ty) Then r = RefTo(c.VariantWord(ty), x, ElemInfo(c.ElemType(ty))) Else r = RefTo(c.VariantWord(ty), x, ElemInfo(ty))
        End If
        z = NewTmp(): Emit z & " = getelementptr inbounds i8, ptr " & list & ", i64 " & (8 * (i - 1))
        Emit "store ptr " & r & ", ptr " & z & ", align 8"
        p = em.NextNode(p)
    Loop
    z = NewTmp(): Emit z & " = getelementptr inbounds i8, ptr %me, i64 " & c.FieldOffset(c.ClassBase(mIdx), c.FindFieldIn(c.ClassBase(mIdx), "mOuter"))
    s = NewTmp(): Emit s & " = load i64, ptr " & z & ", align 8"
    CheckStatus RuntimeCallRaw("TellObjectEvent", "i64 " & s & ", i64 " & PtrToInt(StringConst(em.Text(En))) & ", i64 " & PtrToInt(StringConst(names)) & _
        ", i64 " & PtrToInt(list), "")
End Sub

' The Property Let or Set (Kind) that assigning to Node calls, else -1: under a plain name, one of this
' class or module, else a standard module's, when no variable has that name; under Module.Name, that
' standard module's.
Private Function OwnProperty(ByVal Node As Long, ByVal Kind As Long) As Long
    Dim amb As Boolean, mi As Long, i As Long
    OwnProperty = -1
    If m.Kind(Node) = ND_MEMBER Then
        ' Module.Name = value: a Property Let or Set of that standard module
        mi = ModuleOfRef(m.A(Node))
        If mi < 0 Then Exit Function
        i = c.FindProcKind(m.Text(Node), mi, Kind)
        If i < 0 Then Exit Function
        If c.ProcPublic(i) Or mi = mIdx Then OwnProperty = NamedProc(i, Node)
        Exit Function
    End If
    If m.Kind(Node) <> ND_NAME Then Exit Function
    If FindLocal(m.Text(Node)) >= 0 Or OwnField(m.Text(Node)) >= 0 Then Exit Function
    If c.FindVar(m.Text(Node), mIdx, amb) >= 0 Then Exit Function
    ' the class's or module's own Property, else a standard module's
    OwnProperty = NamedProc(c.FindPropertyKind(m.Text(Node), mIdx, Kind, amb), Node)
    If amb Then Err1 Node, "the name " & m.Text(Node) & " is in more than one module; give the module name": OwnProperty = -1
End Function

' The procedure that Node, the name of Pi, means: Date$ and Time$ of std-lib are other ones than Date and Time.
Private Function NamedProc(ByVal Pi As Long, ByVal Node As Long) As Long
    NamedProc = Pi
    If Pi < 0 Then Exit Function
    If m.TypeId(Node) <> TY_STRING Or Not c.Module(c.ProcModule(Pi)).IsLibrary Then Exit Function
    If c.Module(c.ProcModule(Pi)).ModuleName <> "DateTime" Then Exit Function
    Select Case LCase$(c.PlainName(m.Text(Node)))
    Case "date", "time": NamedProc = c.FindProcKind(c.PlainName(m.Text(Node)) & "Text", c.FindModule("Clock", -1), c.ProcKind(Pi))
    End Select
End Function

' Timer of std-lib. Its value in an expression is a Double with whole milliseconds, which becomes a Single, its type, in a
' Variant and as text (HoldVariant, ToStringValue).
Private Function IsTimer(ByVal Pi As Long) As Boolean
    If Pi < 0 Then Exit Function
    If Not c.Module(c.ProcModule(Pi)).IsLibrary Then Exit Function
    IsTimer = Not HasCopy(Pi) And c.Module(c.ProcModule(Pi)).ModuleName = "DateTime" And c.Module(c.ProcModule(Pi)).Text(c.ProcNode(Pi)) = "Timer"
End Function

' The value V of Node, a Single when Node is Timer.
Private Sub TimerSingle(ByRef V As String, ByRef VTy As Long, ByVal Node As Long)
    Node = Whole(Node)
    Do While m.Kind(Node) = ND_UNARY
        If m.Text(Node) <> "paren" Then Exit Do
        Node = m.A(Node)
    Loop
    If VTy <> TY_DOUBLE Or (m.Kind(Node) <> ND_NAME And m.Kind(Node) <> ND_MEMBER) Then Exit Sub
    If LCase$(c.PlainName(m.Text(Node))) <> "timer" Then Exit Sub
    If Not IsTimer(LibraryProc(Node)) Then Exit Sub
    V = Convert(V, TY_DOUBLE, TY_SINGLE, Node)
    VTy = TY_SINGLE
End Sub

' AddressOf Procedure (compiler/DESIGN.md "AddressOf"): a LongPtr, the address of a thunk with the
' system's C calling convention that calls the procedure. The procedure is a Sub, Function or Property
' Get of a standard module (as VB6), and takes and gives only what a caller outside UBE can give.
Private Function EvalAddressOf(ByVal Node As Long, ByRef Ty As Long) As String
    Dim pi As Long, amb As Boolean, mi As Long, pm As SourceModule, pn As Long, p As Long, sym As String
    Ty = TY_LONGLONG
    EvalAddressOf = "0"
    If m.Text2(Node) <> "" Then
        mi = c.FindModule(m.Text2(Node), mIdx)
        If mi < 0 Then Err1 Node, "unknown module " & m.Text2(Node): Exit Function
        If c.Module(mi).IsClass Then Err1 Node, "AddressOf needs a procedure of a standard module (as VB6)": Exit Function
        pi = c.FindProcQualified(mi, m.Text(Node), mIdx)
        If pi < 0 Then Err1 Node, m.Text2(Node) & " has no procedure " & m.Text(Node): Exit Function
    Else
        pi = c.FindProc(m.Text(Node), mIdx, amb)
        If amb Then Err1 Node, "the name " & m.Text(Node) & " is in more than one module; give the module name": Exit Function
        If pi < 0 Then Err1 Node, "unknown procedure " & m.Text(Node): Exit Function
    End If
    Set pm = c.Module(c.ProcModule(pi))
    pn = c.ProcNode(pi)
    If pm.IsClass Then Err1 Node, "AddressOf needs a procedure of a standard module (as VB6)": Exit Function
    If c.ProcIsDeclare(pi) Then Err1 Node, "AddressOf cannot give the address of a Declare (as VB6)": Exit Function
    If c.ProcKind(pi) <> PK_PLAIN And c.ProcKind(pi) <> PK_GET Then Err1 Node, "AddressOf needs a Sub, Function or Property Get": Exit Function
    If pm.IsLibrary And Not m.IsLibrary Then Err1 Node, "AddressOf needs a procedure of the program": Exit Function
    ' what a caller outside UBE can give and take
    If (pm.Flags(pn) And PF_FUNCTION) <> 0 Then
        If Not IsCallbackNumber(pm.TypeId(pn)) Then
            Err1 Node, "a procedure given with AddressOf can give only a number or a Boolean (" & pm.Text(pn) & " gives " & AType(pm.TypeId(pn)) & ")"
            Exit Function
        End If
    End If
    p = pm.A(pn)
    Do While p <> 0
        If Not CallbackParamOk(pm, p) Then
            Err1 Node, "a procedure given with AddressOf takes numbers and Booleans, ByVal or ByRef, and Types without Strings, objects or dynamic arrays (" & _
                pm.Text(p) & " of " & pm.Text(pn) & " is " & AType(pm.TypeId(p)) & ")"
            Exit Function
        End If
        p = pm.NextNode(p)
    Loop
    If c.HasCopies Then pi = ToCopy(pi, "")
    sym = c.ProcSymbol(pi) & ".$cb"
    NeedThunk pi, sym
    EvalAddressOf = NewTmp()
    Emit EvalAddressOf & " = ptrtoint ptr " & SymRef(sym) & " to i64"
End Function

Private Sub NeedThunk(ByVal Pi As Long, ByVal Sym As String)
    If InStr(mCallbacks, "|" & Sym & "|") <> 0 Then Exit Sub
    mCallbacks = mCallbacks & Sym & "|"
    WriteCallbackThunk Pi, Sym
End Sub

Private Function IsCallbackNumber(ByVal Ty As Long) As Boolean
    Select Case Ty
    Case TY_BOOLEAN, TY_BYTE, TY_INTEGER, TY_LONG, TY_LONGLONG, TY_SINGLE, TY_DOUBLE, TY_CURRENCY, TY_DATE
        IsCallbackNumber = True
    End Select
End Function

' A parameter a caller outside UBE can fill: a number or a Boolean ByVal, or ByRef a number or a Type that holds
' nothing UBE must free (its address).
Private Function CallbackParamOk(ByVal pm As SourceModule, ByVal P As Long) As Boolean
    Dim ty As Long
    ty = pm.TypeId(P)
    If IsCallbackNumber(ty) Then CallbackParamOk = True: Exit Function
    If (pm.Flags(P) And PM_BYVAL) = 0 And c.IsUdtType(ty) Then CallbackParamOk = Not c.UdtHolds(ty - TY_UDT, 3)
End Function

' The thunk of AddressOf: called with the system's C calling convention, it finds the thread's block
' (made when the thread is not one of UBE's: Runtime.CallbackBlock), calls the procedure, and gives its
' result; an unhandled error or End in it ends the program as in an event procedure. A Public
' procedure's thunk may be written into several modules: one copy is kept (linkonce_odr), so every
' AddressOf of it gives the same address.
Private Sub WriteCallbackThunk(ByVal Pi As Long, ByVal Sym As String)
    Dim pm As SourceModule, pn As Long, p As Long, k As Long, params As String, args As String, rty As String
    Dim isFn As Boolean, link As String, cd As String, pty As String, cty As String, ext As String
    Set pm = c.Module(c.ProcModule(Pi))
    pn = c.ProcNode(Pi)
    NeedDeclare Pi
    isFn = (pm.Flags(pn) And PF_FUNCTION) <> 0
    If isFn Then rty = IrType(pm.TypeId(pn)) Else rty = "void"
    ' a result under 32 bits is given widened to 32 (a C caller may read the whole register): Boolean and
    ' Integer with their sign, Byte without
    cty = rty
    If rty = "i16" Then cty = "i32": ext = "sext"
    If rty = "i8" Then cty = "i32": ext = "zext"
    p = pm.A(pn)
    Do While p <> 0
        If (pm.Flags(p) And PM_BYVAL) <> 0 Then pty = IrType(pm.TypeId(p)) Else pty = "ptr"
        If params <> "" Then params = params & ", "
        params = params & pty & " %a" & k
        args = args & ", " & pty & " %a" & k
        k = k + 1
        p = pm.NextNode(p)
    Loop
    If c.ProcPublic(Pi) Then
        If Not c.Bare Then mFuncs.AppendLine "$" & Mid$(SymRef(Sym), 2) & " = comdat any"
        link = "linkonce_odr hidden "
        cd = " comdat"
    Else
        link = "internal "
    End If
    If c.Bare Then cd = ""
    mFuncs.AppendLine "define " & link & cty & " " & SymRef(Sym) & "(" & params & ") #0" & cd & " {"
    mFuncs.AppendLine "entry:"
    mFuncs.AppendLine "  %tbs = alloca i64, align 8"
    mFuncs.AppendLine "  store i64 0, ptr %tbs, align 8"
    If isFn Then
        mFuncs.AppendLine "  %res = alloca " & rty & ", align 8"
        mFuncs.AppendLine "  store " & rty & " " & ZeroOf(pm.TypeId(pn)) & ", ptr %res, align 8"
    End If
    If Not c.Bare Then mFuncs.AppendLine "  %s0 = call i32 " & RuntimeSymbol("CallbackBlock") & "(ptr null, ptr %tbs)"
    mFuncs.AppendLine "  %tbi = load i64, ptr %tbs, align 8"
    mFuncs.AppendLine "  %tb = inttoptr i64 %tbi to ptr"
    If isFn Then args = args & ", ptr %res"
    mFuncs.AppendLine "  %s = call i32 " & SymRef(c.ProcSymbol(Pi)) & "(ptr %tb" & args & ")"
    If c.Bare Then
        mFuncs.AppendLine "  br label %ok"
    Else
    mFuncs.AppendLine "  %bad = icmp ne i32 %s, 0"
    mFuncs.AppendLine "  br i1 %bad, label %fail, label %ok"
    mFuncs.AppendLine "fail:"
    mFuncs.AppendLine "  %se = call i32 " & RuntimeSymbol("EventEnd") & "(ptr %tb, i32 %s)"
    mFuncs.AppendLine "  unreachable"
    End If
    mFuncs.AppendLine "ok:"
    If isFn Then
        mFuncs.AppendLine "  %v = load " & rty & ", ptr %res, align 8"
        If ext <> "" Then
            mFuncs.AppendLine "  %w = " & ext & " " & rty & " %v to " & cty
            mFuncs.AppendLine "  ret " & cty & " %w"
        Else
            mFuncs.AppendLine "  ret " & rty & " %v"
        End If
    Else
        mFuncs.AppendLine "  ret void"
    End If
    mFuncs.AppendLine "}"
End Sub

' TypeOf x Is Class: the object has that interface (error 91 for Nothing; False for a Variant that holds no object).
Private Function EvalTypeOf(ByVal Node As Long, ByRef Ty As Long) As String
    Dim v As String, vty As Long, ts As String, z As String, cs As String, cv As String, nz As String, r As String
    Ty = TY_BOOLEAN
    EvalTypeOf = "0"
    v = Eval(m.A(Node), vty, ts)
    If mProcFailed Then Exit Function
    If Not (c.IsClassType(vty) Or vty = TY_NOTHING Or vty = TY_VARIANT) Then Err1 Node, "TypeOf needs an object": Exit Function
    If c.IsUdtType(m.TypeId(Node)) And vty = TY_VARIANT Then
        EvalTypeOf = RuntimeValue("VarIsType", "i64 " & PtrToInt(v) & ", i64 " & UdtInfoInt(m.TypeId(Node) - TY_UDT), "i16")
        Exit Function
    End If
    If Not c.IsClassType(m.TypeId(Node)) Then Err1 Node, "TypeOf ... Is needs a class (or a Type, for a Variant)": Exit Function
    If vty = TY_VARIANT Then
        EvalTypeOf = RuntimeValue(IIfS(MayBeFar(m.TypeId(Node)), "CollVarIs", "VarIsClass"), "i64 " & PtrToInt(v) & ", i64 " & ClassInfoInt(m.TypeId(Node) - TY_CLASS), "i16")
        Exit Function
    End If
    z = NewTmp(): Emit z & " = icmp eq ptr " & v & ", null"
    RaiseIf z, 91
    mTmp = mTmp + 1
    cs = "%cast." & mTmp
    mAlloca.AppendLine "  " & cs & " = alloca i64, align 8"
    Emit "store i64 0, ptr " & cs & ", align 8"
    CheckStatus RuntimeCallRaw(IIfS(MayBeFar(m.TypeId(Node)), "CollIs", "ObjCast"), "i64 " & PtrToInt(v) & ", i64 " & ClassInfoInt(m.TypeId(Node) - TY_CLASS), cs)
    cv = NewTmp(): Emit cv & " = load i64, ptr " & cs & ", align 8"
    nz = NewTmp(): Emit nz & " = icmp ne i64 " & cv & ", 0"
    r = NewTmp(): Emit r & " = select i1 " & nz & ", i16 -1, i16 0"
    EvalTypeOf = r
End Function

' a Is b: the same object (or both Nothing).
Private Function EvalIs(ByVal A As String, ByVal TA As Long, ByVal B As String, ByVal TB As Long, ByVal Node As Long) As String
    Dim ia As String, ib As String, eq As String, r As String
    If TA = TY_VARIANT Then A = RuntimeValue("VarNeedObject", "i64 " & PtrToInt(A), "ptr"): TA = TY_NOTHING
    If TB = TY_VARIANT Then B = RuntimeValue("VarNeedObject", "i64 " & PtrToInt(B), "ptr"): TB = TY_NOTHING
    If Not (c.IsClassType(TA) Or TA = TY_NOTHING) Or Not (c.IsClassType(TB) Or TB = TY_NOTHING) Then
        Err1 Node, "Is compares objects"
        EvalIs = "0"
        Exit Function
    End If
    If c.ComLevel > 0 Then EvalIs = RuntimeValue("ObjSame", "i64 " & PtrToInt(A) & ", i64 " & PtrToInt(B), "i16"): Exit Function
    mNeedObjHelpers = True
    ia = NewTmp(): Emit ia & " = call ptr @ube.ident(ptr " & A & ")"
    ib = NewTmp(): Emit ib & " = call ptr @ube.ident(ptr " & B & ")"
    eq = NewTmp(): Emit eq & " = icmp eq ptr " & ia & ", " & ib
    r = NewTmp(): Emit r & " = select i1 " & eq & ", i16 -1, i16 0"
    EvalIs = r
End Function

' ---- std-lib's Runtime module

' Calls Runtime.Name(tb, Args[, ResultSlot]) and returns the status operand (not checked).
Private Function RuntimeCallRaw(ByVal Name As String, ByVal Args As String, ByVal ResultSlot As String) As String
    Dim pi As Long, s As String, a As String
    pi = c.FindRuntime("Runtime", Name)
    If pi < 0 Then pi = c.FindRuntime("MathCore", Name)
    If pi < 0 Then pi = c.FindRuntime("Variants", Name)
    If pi < 0 Then pi = c.FindRuntime("VariantOps", Name)
    If pi < 0 Then pi = c.FindRuntime("Decimals", Name)
    If pi < 0 Then pi = c.FindRuntime("Dates", Name)
    If pi < 0 Then pi = c.FindRuntime("Clock", Name)
    If pi < 0 Then pi = c.FindRuntime("VariantArrays", Name)
    If pi < 0 Then pi = c.FindRuntime("VariantRefs", Name)
    If pi < 0 Then pi = c.FindRuntime("VariantFns", Name)
    If pi < 0 Then pi = c.FindRuntime("Searches", Name)
    If pi < 0 Then pi = c.FindRuntime("TextOrder", Name)
    If pi < 0 Then pi = c.FindRuntime("Collections", Name)
    If pi < 0 Then pi = c.FindRuntime("CollStand", Name)
    If pi < 0 Then pi = c.FindRuntime("Files", Name)
    If pi < 0 Then pi = c.FindRuntime("Declares", Name)
    If pi < 0 Then pi = c.FindRuntime("FileRecords", Name)
    If pi < 0 Then pi = c.FindRuntime("ObjectLocks", Name)
    If pi < 0 Then pi = c.FindRuntime("Long128s", Name)
    If pi < 0 Then pi = c.FindRuntime("Late", Name)
    If pi < 0 Then pi = c.FindRuntime("Records", Name)
    If pi < 0 Then pi = c.FindRuntime("Components", Name)
    If pi < 0 Then pi = c.FindRuntime("DebugTalk", Name)
    If pi < 0 Then pi = c.FindRuntime("GtkCalls", Name)
    If pi < 0 Then pi = c.FindRuntime("GtkThread", Name)
    If pi < 0 Then c.Lacks "Runtime." & Name
    If c.HasCopies Then pi = ToCopy(pi, "")
    NeedDeclare pi
    a = "ptr %tb"
    If Args <> "" Then a = a & ", " & Args
    If ResultSlot <> "" Then a = a & ", ptr " & ResultSlot
    s = NewTmp()
    Emit s & " = call i32 " & SymRef(c.ProcSymbol(pi)) & "(" & a & ")"
    RuntimeCallRaw = s
End Function

' The result (LLVM type It) of Runtime.Name, which raises its errors.
Private Function RuntimeValue(ByVal Name As String, ByVal Args As String, ByVal It As String) As String
    Dim rs As String, r As String
    mTmp = mTmp + 1
    rs = "%res." & mTmp
    mAlloca.AppendLine "  " & rs & " = alloca " & It & ", align 8"
    CheckStatus RuntimeCallRaw(Name, Args, rs)
    r = NewTmp(): Emit r & " = load " & It & ", ptr " & rs & ", align 8"
    RuntimeValue = r
End Function

Private Sub RuntimeCallNoCheck(ByVal Name As String, ByVal Args As String)
    Dim s As String
    s = RuntimeCallRaw(Name, Args, "")
End Sub

' ---- low-level forms of std-lib

Private Function MemType(ByVal Name As String) As Long
    Select Case LCase$(Name)
    Case "membyte": MemType = TY_BYTE
    Case "meminteger": MemType = TY_INTEGER
    Case "memlong": MemType = TY_LONG
    Case "memlonglong": MemType = TY_LONGLONG
    Case "memlong128": MemType = TY_LONG128
    Case Else: MemType = TY_NONE
    End Select
End Function

' MemLong(Address) = Value and the like, in std-lib. False when Target is not such a form.
Private Function GenMemStore(ByVal Target As Long, ByVal ValueNode As Long) As Boolean
    Dim mt As Long, av As String, aty As Long, ts As String, v As String, vty As Long, p As String
    If m.Kind(m.A(Target)) <> ND_NAME Then Exit Function
    mt = MemType(m.Text(m.A(Target)))
    If mt = TY_NONE Then Exit Function
    If Not LowName(m.Text(m.A(Target))) Then Exit Function
    GenMemStore = True
    If m.B(Target) = 0 Then Err1 Target, "an address is needed": Exit Function
    av = Eval(m.A(m.B(Target)), aty, ts)
    av = Convert(av, aty, TY_LONGLONG, Target)
    v = Eval(ValueNode, vty, ts)
    v = Convert(v, vty, mt, ValueNode)
    p = NewTmp()
    Emit p & " = inttoptr i64 " & av & " to ptr"
    Emit "store " & Volatile() & IrType(mt) & " " & v & ", ptr " & p & ", align 1"
End Function

Private Sub GenMemCopy(ByVal Node As Long)
    Dim a As Long, v(1 To 3) As String, ty As Long, ts As String, i As Long, pd As String, ps As String
    a = m.B(Node)
    For i = 1 To 3
        If a = 0 Then Err1 Node, "MemCopy needs a destination, a source and a length": Exit Sub
        v(i) = Eval(m.A(a), ty, ts)
        v(i) = Convert(v(i), ty, TY_LONGLONG, Node)
        a = m.NextNode(a)
    Next
    pd = NewTmp(): Emit pd & " = inttoptr i64 " & v(1) & " to ptr"
    ps = NewTmp(): Emit ps & " = inttoptr i64 " & v(2) & " to ptr"
    NeedIntrinsic "memmove"
    Emit "call void @llvm.memmove.p0.p0.i64(ptr " & pd & ", ptr " & ps & ", i64 " & v(3) & ", i1 " & IIfS(Volatile() = "", "false)", "true)")
End Sub

' MemZero Address, Bytes (std-lib): fills memory with zeros.
Private Sub GenMemZero(ByVal Node As Long)
    Dim a As Long, v(1 To 2) As String, ty As Long, ts As String, i As Long, pd As String
    a = m.B(Node)
    For i = 1 To 2
        If a = 0 Then Err1 Node, "MemZero needs an address and a length": Exit Sub
        v(i) = Eval(m.A(a), ty, ts)
        v(i) = Convert(v(i), ty, TY_LONGLONG, Node)
        a = m.NextNode(a)
    Next
    If mProcFailed Then Exit Sub
    pd = NewTmp(): Emit pd & " = inttoptr i64 " & v(1) & " to ptr"
    NeedIntrinsic "memset"
    Emit "call void @llvm.memset.p0.i64(ptr " & pd & ", i8 0, i64 " & v(2) & ", i1 " & IIfS(Volatile() = "", "false)", "true)")
End Sub

' ObjRelease Address / ObjAddRef Address (std-lib): the count of the object at an address (0: nothing).
Private Sub GenObjRef(ByVal Node As Long, ByVal Release As Boolean)
    Dim v As String, ty As Long, ts As String, p As String
    If m.B(Node) = 0 Then Err1 Node, "an object address is needed": Exit Sub
    v = Eval(m.A(m.B(Node)), ty, ts)
    If mProcFailed Then Exit Sub
    v = Convert(v, ty, TY_LONGLONG, Node)
    If mProcFailed Then Exit Sub
    p = NewTmp(): Emit p & " = inttoptr i64 " & v & " to ptr"
    If Release Then ReleaseValue p Else AddRefValue p
End Sub

' ObjDefault Fn, Obj, Out (std-lib): calls Fn, the class info's procedure for the default value, for the object
' that starts at Obj; it fills the Variant at Out. ObjInvoke Fn, Obj, Args, Out: the same with an adapter of late binding.
Private Sub GenObjDefault(ByVal Node As Long, ByVal Count As Long)
    Dim a As Long, v(1 To 4) As String, p(1 To 4) As String, ty As Long, ts As String, i As Long, s As String
    a = m.B(Node)
    For i = 1 To Count
        If a = 0 Then Err1 Node, "ObjDefault and ObjInvoke need " & Count & " arguments": Exit Sub
        v(i) = Eval(m.A(a), ty, ts)
        v(i) = Convert(v(i), ty, TY_LONGLONG, Node)
        If mProcFailed Then Exit Sub
        p(i) = NewTmp(): Emit p(i) & " = inttoptr i64 " & v(i) & " to ptr"
        a = m.NextNode(a)
    Next
    s = NewTmp(): Emit s & " = call i32 " & p(1) & "(ptr %tb, ptr " & p(2) & ", ptr " & p(3) & IIfS(Count = 4, ", ptr " & p(4), "") & ")"
    CheckStatus s
End Sub

' ================================================================ arrays
' compiler/DESIGN.md "Arrays". An array variable is an 8-byte slot with the address of a descriptor
' (std-lib Runtime, "arrays"), null when it has none. A fixed-size array (Dim a(5)) is made at its first
' use. An element read is borrowed, like a variable's value.

' The alignment of a value of type Ty in memory (an element, or what a ByRef parameter points at). A Long128 stands at a multiple
' of 16 as in C, but in a Variant it does not: 8 is what every place has.
Private Function AlignOf(ByVal Ty As Long) As Long
    AlignOf = c.StoreAlign(Ty)
    If AlignOf > 8 Then AlignOf = 8
End Function

' The alignment of a variable of type Ty that is no Type, String * n or Variant.
Private Function VarAlign(ByVal Ty As Long) As Long
    If Ty = TY_LONG128 Then VarAlign = 16 Else VarAlign = 8
End Function

Private Function ElemSize(ByVal Ty As Long) As Long
    ElemSize = c.StoreSize(Ty)
End Function

' What the runtime frees in an element: 0 nothing, 1 a String, 2 an object, 3 a user-defined type with
' something to free (its type info at descriptor +40), 5 a Variant.
Private Function ElemKind(ByVal Ty As Long) As Long
    If Ty = TY_STRING Then
        ElemKind = 1
    ElseIf IsObj(Ty) Then
        ElemKind = 2
    ElseIf c.IsUdtType(Ty) Then
        If c.UdtHolds(Ty - TY_UDT, 3) Then ElemKind = 3
    ElseIf Ty = TY_VARIANT Then
        ElemKind = 5
    End If
End Function

' The type info (an i64 operand) the runtime needs for elements of type Ty: a Type's, a class's, else 0.
Private Function ElemInfo(ByVal Ty As Long) As String
    If c.IsUdtType(Ty) Then
        ElemInfo = UdtInfoInt(Ty - TY_UDT)
    ElseIf c.IsClassType(Ty) Then
        ElemInfo = ClassInfoInt(Ty - TY_CLASS)
    Else
        ElemInfo = "0"
    End If
End Function

' ---------------------------------------------------------------- user-defined types: storage and type info
' compiler/DESIGN.md "User-defined types". A UDT value is an address: of a variable's storage (borrowed)
' or of a temporary of the statement (kind SK_UDT + its index), which is freed and zeroed with the statement.

' Zeroed storage in the frame for a value of user-defined type Ty: Name is its %name.
Private Sub AllocUdt(ByVal Name As String, ByVal Ty As Long)
    If c.Bare Then AllocBytes Name, c.StoreSize(Ty), c.StoreAlign(Ty): Exit Sub          ' (there is no heap)
    If c.StoreSize(Ty) > HEAP_LOCAL Or (c.StoreSize(Ty) > SMALL_LOCAL And c.StoreSize(Ty) + mFrameBytes > HEAP_LOCAL) Then
        ' on the heap, made zeroed when the procedure starts (HeapStart)
        If mHeapCount > UBound(mHeapName) Then
            ReDim Preserve mHeapName(0 To 2 * mHeapCount): ReDim Preserve mHeapSize(0 To 2 * mHeapCount)
        End If
        mHeapName(mHeapCount) = Name
        mHeapSize(mHeapCount) = c.StoreSize(Ty)
        mHeapCount = mHeapCount + 1
        Exit Sub
    End If
    mFrameBytes = mFrameBytes + c.StoreSize(Ty)
    mAlloca.AppendLine "  " & Name & " = alloca [" & c.StoreSize(Ty) & " x i8], align " & c.StoreAlign(Ty)
    NeedIntrinsic "memset"
    mInit.AppendLine "  call void @llvm.memset.p0.i64(ptr align " & c.StoreAlign(Ty) & " " & Name & ", i8 0, i64 " & _
        c.StoreSize(Ty) & ", i1 false)"
End Sub

' The same for Size bytes, always in the frame.
Private Sub AllocBytes(ByVal Name As String, ByVal Size As Long, ByVal Align As Long)
    mFrameBytes = mFrameBytes + Size
    mAlloca.AppendLine "  " & Name & " = alloca [" & Size & " x i8], align " & Align
    NeedIntrinsic "memset"
    mInit.AppendLine "  call void @llvm.memset.p0.i64(ptr align " & Align & " " & Name & ", i8 0, i64 " & Size & ", i1 false)"
End Sub

' Runtime.UdtMove or UdtAssign: the Type of type Ty at Src goes to Dst.
Private Sub UdtInto(ByVal Name As String, ByVal Dst As String, ByVal Src As String, ByVal Ty As Long)
    If c.Bare Then
        NeedIntrinsic "memmove"
        Emit "call void @llvm.memmove.p0.p0.i64(ptr " & Dst & ", ptr " & Src & ", i64 " & c.StoreSize(Ty) & ", i1 false)"
        Exit Sub
    End If
    CheckStatus RuntimeCallRaw(Name, "i64 " & PtrToInt(Dst) & ", i64 " & PtrToInt(Src) & ", i64 " & UdtInfoInt(Ty - TY_UDT), "")
End Sub

' Declares llvm.memset, llvm.memcpy or llvm.memmove (once).
Private Sub NeedIntrinsic(ByVal Name As String)
    If InStr(mDeclared, "|llvm." & Name & "|") > 0 Then Exit Sub
    mDeclared = mDeclared & "llvm." & Name & "|"
    If Name = "memset" Then
        mOut.AppendLine "declare void @llvm.memset.p0.i64(ptr, i8, i64, i1)"
    ElseIf Name = "frameaddress" Then
        mOut.AppendLine "declare ptr @llvm.frameaddress.p0(i32 immarg)"
    Else
        mOut.AppendLine "declare void @llvm." & Name & ".p0.p0.i64(ptr, ptr, i64, i1)"
    End If
End Sub

' Moves the UDT of type Ty at Src to Dst (whose old contents must be free): the bytes are copied and the
' source zeroed, so the source owns nothing any more.
Private Sub EmitUdtMove(ByVal Dst As String, ByVal Src As String, ByVal Ty As Long)
    NeedIntrinsic "memcpy": NeedIntrinsic "memset"
    Emit "call void @llvm.memcpy.p0.p0.i64(ptr " & Dst & ", ptr " & Src & ", i64 " & c.StoreSize(Ty) & ", i1 false)"
    Emit "call void @llvm.memset.p0.i64(ptr " & Src & ", i8 0, i64 " & c.StoreSize(Ty) & ", i1 false)"
End Sub

' The type info of Type U as an i64 operand.
Private Function UdtInfoInt(ByVal U As Long) As String
    UdtInfoInt = PtrToInt(UdtInfoSym(U))
End Function

Friend Function UdtInfoSymbolOf(ByVal U As Long) As String
    UdtInfoSymbolOf = UdtInfoSym(U)
End Function

' The type info of Type U (written into this module once; every module that needs it writes the same
' constant, and the linker keeps one). Layout, read by std-lib's Runtime: +0 the size, +8 the number of
' entries, +16 the name (a String), +24 the names of the fields (WriteFieldTables; null for std-lib's own), then per member that holds something to free or copy 40 bytes: offset, kind (1 String,
' 2 object, 3 UDT, 4 dynamic array, 5 Variant), count (the elements of a fixed array, else 1), stride, and the type
' info of a nested UDT (else null).
Private Function UdtInfoSym(ByVal U As Long) As String
    Dim sym As String, mm As SourceModule, k As Long, mn As Long, ty As Long, cnt As Long, kind As Long
    Dim stride As Long, nested As String, entries As String, n As Long, lo() As String, cn() As String, d As Long
    sym = "udt." & c.Module(c.UdtModule(U)).SymbolName & "." & c.UdtName(U)
    UdtInfoSym = SymRef(sym)
    If InStr(mDeclared, "|" & LCase$(sym) & "|") > 0 Then Exit Function
    mDeclared = mDeclared & LCase$(sym) & "|"
    Set mm = c.Module(c.UdtModule(U))
    For k = 0 To c.UdtMemberCount(U) - 1
        mn = c.UdtMemberNode(U, k)
        ty = mm.TypeId(mn)
        cnt = 1
        nested = "null"
        If c.IsArrayType(ty) And mm.B(mn) = 0 Then
            kind = 4: stride = 8
        Else
            If c.IsArrayType(ty) Then
                ty = c.ElemType(ty)
                cnt = 1
                For d = 0 To FixedDims(mm, mn, lo, cn) - 1
                    cnt = cnt * CLng(cn(d))
                Next
            End If
            stride = c.StoreSize(ty)
            kind = 0
            If ty = TY_STRING Then
                kind = 1
            ElseIf IsObj(ty) Then
                kind = 2
                ' (its class matters when it goes to another thread: SysCross)
                If c.Carries And ty <> ObjectType() Then If Travels(ty) Then NeedClassInfo ty - TY_CLASS: nested = SymRef(c.Module(ty - TY_CLASS).SymbolName & ".$ci")
            ElseIf ty = TY_VARIANT Then
                kind = 5
            ElseIf c.IsUdtType(ty) Then
                If c.UdtHolds(ty - TY_UDT, 3) Then kind = 3: nested = UdtInfoSym(ty - TY_UDT)
            End If
        End If
        If kind <> 0 Then
            If entries <> "" Then entries = entries & ", "
            entries = entries & "{ i64, i64, i64, i64, ptr } { i64 " & c.UdtMemberOffset(U, k) & ", i64 " & kind & _
                ", i64 " & cnt & ", i64 " & stride & ", ptr " & nested & " }"
            n = n + 1
        End If
    Next
    nested = "null"
    If Not mm.IsLibrary Then
        nested = SymRef("udtn" & Mid$(sym, 4))
        If Not mFieldTables Then mConsts.AppendLine nested & " = external constant { i64, i64 }, align 8"
    End If
    If n = 0 Then entries = "zeroinitializer" Else entries = "[" & entries & "]"
    mConsts.AppendLine "$" & Mid$(SymRef(sym), 2) & " = comdat any"
    mConsts.AppendLine SymRef(sym) & " = linkonce_odr hidden constant { i64, i64, ptr, ptr, [" & n & " x { i64, i64, i64, i64, ptr }] } { i64 " & _
        c.UdtSize(U) & ", i64 " & n & ", ptr " & StringConst(c.UdtName(U)) & ", ptr " & nested & ", [" & n & " x { i64, i64, i64, i64, ptr }] " & entries & " }, comdat, align 8"
End Function

' For each Type of the program the table of the fields that it uses by name in a Variant (Names: "|name|name|", see mLate); the
' layout is at the top of std-lib's Records.
Private Sub WriteFieldTables(ByVal Names As String)
    Dim u As Long, k As Long, n As Long, d As Long, mm As SourceModule, mn As Long, ty As Long, sym As String, nm As String, list As String
    Dim dims As Long, bounds As String, info As String, fixed As Long, lo() As String, cn() As String, t As String
    For u = 0 To c.UdtCount - 1
        Set mm = c.Module(c.UdtModule(u))
        If Not mm.IsLibrary Then
            sym = mm.SymbolName & "." & c.UdtName(u)
            list = "": n = 0
            For k = 0 To c.UdtMemberCount(u) - 1
                mn = c.UdtMemberNode(u, k)
                nm = LCase$(mm.Text(mn))
                If InStr(Names, "|" & nm & "|") > 0 Then
                    ty = mm.TypeId(mn)
                    dims = 0: bounds = "null": info = "null": fixed = 0
                    If c.IsArrayType(ty) Then
                        dims = -1
                        If mm.B(mn) <> 0 Then
                            dims = FixedDims(mm, mn, lo, cn)
                            t = ""
                            For d = 0 To dims - 1
                                If d > 0 Then t = t & ", "
                                t = t & "i64 " & cn(d) & ", i64 " & lo(d)
                            Next
                            mStrCount = mStrCount + 1
                            bounds = "@late.bounds." & mStrCount
                            mConsts.AppendLine bounds & " = private constant [" & (2 * dims) & " x i64] [" & t & "], align 8"
                        End If
                        ty = c.ElemType(ty)
                    End If
                    If c.IsUdtType(ty) Then
                        info = UdtInfoSym(ty - TY_UDT)
                    ElseIf c.IsClassType(ty) Then
                        NeedClassInfo ty - TY_CLASS
                        info = SymRef(c.Module(ty - TY_CLASS).SymbolName & ".$ci")
                    ElseIf c.IsFixStr(ty) Then
                        fixed = c.FixLen(ty)
                    End If
                    If n > 0 Then list = list & ", "
                    list = list & FIELD_ENTRY & " { ptr " & UdtInfoSym(u) & ", ptr " & StringConst(nm) & ", i64 " & c.UdtMemberOffset(u, k) & ", i64 " & _
                        IIfL(fixed > 0, 8, IIfL(ty = TY_VARIANT, 12, c.VariantWord(ty))) & ", i64 " & dims & ", ptr " & info & ", i64 " & fixed & ", i64 " & c.StoreSize(ty) & _
                        ", ptr " & bounds & " }"
                    n = n + 1
                End If
            Next
            If n = 0 Then list = "zeroinitializer" Else list = "[" & list & "]"
            mConsts.AppendLine SymRef("udtn." & sym) & " = constant { i64, i64, [" & n & " x " & FIELD_ENTRY & "] } { i64 " & n & ", i64 " & c.UdtLen(u) & _
                ", [" & n & " x " & FIELD_ENTRY & "] " & list & " }, align 8"
        End If
    Next
End Sub

' ---- the statements for files (compiler/DESIGN.md "Files")

' The number of the file, the A of a statement's node.
Private Function FileNumber(ByVal Node As Long) As String
    Dim v As String, ty As Long, ts As String
    v = Eval(m.A(Node), ty, ts)
    If mProcFailed Then Exit Function
    FileNumber = Convert(v, ty, TY_LONG, m.A(Node))
End Function

' A place in the frame for Count addresses.
Private Function AddressList(ByVal Count As Long) As String
    mTmp = mTmp + 1
    AddressList = "%list." & mTmp
    mAlloca.AppendLine "  " & AddressList & " = alloca [" & Count & " x i64], align 8"
End Function

Private Sub StoreAddress(ByVal List As String, ByVal K As Long, ByVal Addr As String)
    Dim p As String
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & List & ", i64 " & (K * 8)
    Emit "store i64 " & PtrToInt(Addr) & ", ptr " & p & ", align 8"
End Sub

' Working out one of the arguments after the ND_ARG A may change the variable of A.
Private Function LaterChanges(ByVal A As Long) As Boolean
    Dim n As Long
    n = m.NextNode(A)
    Do While n <> 0
        If MayChange(m.A(A), m.A(n)) Then LaterChanges = True: Exit Function
        n = m.NextNode(n)
    Loop
End Function

' The items of a Print or Write, N of them, as a list of addresses of Variants, or of references to variables.
Private Function ItemList(ByVal Node As Long, ByRef N As Long) As String
    Dim a As Long, k As Long, v As String
    N = ChainCount(m, m.B(Node))
    ItemList = "null"
    If N > 0 Then ItemList = AddressList(N)
    a = m.B(Node)
    Do While a <> 0
        v = PrintItem(Whole(m.A(a)), a)
        If mProcFailed Then Exit Function
        StoreAddress ItemList, k, v
        k = k + 1
        a = m.NextNode(a)
    Loop
End Function

' What a Print on an object prints (FormData.PrintOn): the address of three values: the parts, the list of the items, how many.
Private Function EvalItems(ByVal Node As Long) As String
    Dim n As Long, list As String, all As String, p As String
    list = ItemList(Node, n)
    If mProcFailed Then EvalItems = "0": Exit Function
    all = AddressList(3)
    StoreAddress all, 0, StringConst(m.Text(Node))
    StoreAddress all, 1, list
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & all & ", i64 16"
    Emit "store i64 " & n & ", ptr " & p & ", align 8"
    EvalItems = PtrToInt(all)
End Function

' Print # and Write #.
Private Sub GenPrint(ByVal Node As Long)
    Dim num As String, n As Long, list As String
    If m.Flags(Node) <> 2 Then num = FileNumber(Node)
    If mProcFailed Then Exit Sub
    list = ItemList(Node, n)
    If mProcFailed Then Exit Sub
    If m.Flags(Node) = 2 Then
        ' Debug.Print: its values are worked out in every program, and written in a debug build
        If c.DebugBuild Then CheckStatus RuntimeCallRaw("DebugPrint", "i64 " & PtrToInt(StringConst(m.Text(Node))) & ", i64 " & PtrToInt(list) & ", i64 " & n, "")
        Exit Sub
    End If
    CheckStatus RuntimeCallRaw("FilesPrint", "i32 " & num & ", i64 " & PtrToInt(StringConst(m.Text(Node))) & ", i64 " & PtrToInt(list) & _
        ", i64 " & n & ", i32 " & m.Flags(Node), "")
End Sub

' Debug.Assert condition. Only a debug build looks at it; in the others its code stands where nothing goes, so that its
' errors are still found, and LLVM leaves it out.
Private Sub GenAssert(ByVal Node As Long)
    Dim cond As String, yes As String, no As String, v As String, stopNow As String, w As String
    yes = NewLabel(): no = NewLabel()
    If Not c.DebugBuild Then
        EmitTerm "br label %" & yes
        StartBlock no
        cond = GenCondition(m.A(Node))
        EmitBr yes
        StartBlock yes
        Exit Sub
    End If
    stopNow = NewLabel()
    cond = GenCondition(m.A(Node))
    EmitTerm "br i1 " & cond & ", label %" & yes & ", label %" & no
    StartBlock no
    If mDbg Then
        w = DebugHalt(1)
        v = NewLabel(): EmitBr v
        StartBlock w
        EmitBr yes
        StartBlock v
    End If
    w = m.ModuleName & "." & m.Text(mProc) & ", line " & m.NodeLine(Node)
    v = RuntimeValue("DebugAssert", "i64 " & PtrToInt(StringConst(w)), "i32")
    w = NewTmp(): Emit w & " = icmp ne i32 " & v & ", 0"
    EmitTerm "br i1 " & w & ", label %" & yes & ", label %" & stopNow
    StartBlock stopNow
    Emit "store i32 2, ptr %status, align 4"
    EmitBr mStmtErr
    StartBlock yes
End Sub

' One item: the address of a Variant with its value. Text is lent where it can be.
Private Function PrintItem(ByVal Expr As Long, ByVal Arg As Long) As String
    Dim ty As Long, v As String, ts As String, kind As Long, p As String, i As Long, dm As Long, dn As Long, w As Long
    If FindArrayVar(Expr, ty, w, i, dm, dn) Then Err1 Expr, "a whole array cannot be written with Print or Write": Exit Function
    If PlaceType(Expr, ty) Then
        If ty = TY_STRING Or ty = TY_VARIANT Then
            If Not LaterChanges(Arg) Then
                PrintItem = RefArg(Expr, kind)
                If mProcFailed Or kind <> 0 Then Exit Function
            End If
        End If
    End If
    v = Eval(Expr, ty, ts)
    If mProcFailed Then Exit Function
    If c.IsUdtType(ty) Or c.IsArrayType(ty) Then Err1 Expr, AType(ty) & " cannot be written with Print or Write": Exit Function
    TimerSingle v, ty, Expr
    If ty = TY_VARIANT Or IsObj(ty) Or ty = TY_DECIMAL Or (ty = TY_STRING And ts = "" And m.Kind(Expr) <> ND_STR) Then
        PrintItem = HoldVariant(v, ty, ts, Expr)
        Exit Function
    End If
    ' a number, or a text that is a constant or the statement's: a Variant that need not be freed
    mTmp = mTmp + 1
    PrintItem = "%item." & mTmp
    mAlloca.AppendLine "  " & PrintItem & " = alloca [3 x i64], align 16"
    Emit "store i64 " & c.VariantWord(ty) & ", ptr " & PrintItem & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & PrintItem & ", i64 8"
    If IrType(ty) <> "i64" And IrType(ty) <> "ptr" And IrType(ty) <> "double" Then Emit "store i64 0, ptr " & p & ", align 8"
    Emit "store " & IrType(ty) & " " & v & ", ptr " & p & ", align 8"
End Function

' Input #: references to the variables, all worked out before the file is read.
Private Sub GenInput(ByVal Node As Long)
    Dim num As String, a As Long, k As Long, n As Long, list As String, v As String, x As Long, ty As Long
    Dim w As Long, i As Long, dm As Long, dn As Long
    num = FileNumber(Node)
    If mProcFailed Then Exit Sub
    n = ChainCount(m, m.B(Node))
    list = AddressList(n)
    a = m.B(Node)
    Do While a <> 0
        x = Whole(m.A(a))
        If ChangesCopy(x) Then Exit Sub
        If FindArrayVar(x, ty, w, i, dm, dn) Then Err1 x, "Input # cannot read a whole array": Exit Sub
        If Not PlaceType(x, ty) Then
            If Not BadMember(x) Then v = PlaceNeeded(x, "Input #")
            Exit Sub
        End If
        If c.IsUdtType(ty) Or IsObj(ty) Then Err1 x, "Input # cannot read " & AType(ty): Exit Sub
        v = FileRef(x, ty)
        If mProcFailed Then Exit Sub
        StoreAddress list, k, v
        k = k + 1
        a = m.NextNode(a)
    Loop
    CheckStatus RuntimeCallRaw("FilesInput", "i32 " & num & ", i64 " & PtrToInt(list) & ", i64 " & n, "")
End Sub

' The error for the target Node of a statement, which is no variable.
Private Function PlaceNeeded(ByVal Node As Long, ByVal What As String) As String
    Dim slot As String, ty As Long
    If m.Kind(Node) = ND_NAME Then
        If LValueOf(Node, slot, ty) Then PlaceNeeded = slot
        If mProcFailed Then Exit Function
    End If
    Err1 Node, What & " needs a variable, an element of an array or a member of a Type"
End Function

' A reference (VT_BYREF, the address, more) to the variable Node of type Ty, for Files and FileRecords: at +16 a String * n has n.
Private Function FileRef(ByVal Node As Long, ByVal Ty As Long) As String
    Dim v As String, kind As Long
    If Ty = TY_VARIANT Then
        v = RefArg(Node, kind)
        If mProcFailed Then Exit Function
        If kind = 2 Then FileRef = RefTo(12, v, "0"): Exit Function
        mTmp = mTmp + 1
        FileRef = "%ref." & mTmp
        mAlloca.AppendLine "  " & FileRef & " = alloca [3 x i64], align 16"
        CheckStatus RuntimeCallRaw("VarRefOf", "i64 " & PtrToInt(FileRef) & ", i64 " & PtrToInt(v), "")
        Exit Function
    End If
    v = PlaceAddr(Node, Ty, True)
    If mProcFailed Then Exit Function
    FileRef = RefTo(FileWord(Ty), v, FileInfo(Ty))
End Function

' The type word of Ty in a file, 8192 more for an array.
Private Function FileWord(ByVal Ty As Long) As Long
    If c.IsArrayType(Ty) Then
        FileWord = 8192 + FileWord(c.ElemType(Ty))
    ElseIf c.IsFixStr(Ty) Then
        FileWord = 8
    ElseIf Ty = TY_VARIANT Then
        FileWord = 12
    Else
        FileWord = c.VariantWord(Ty)
    End If
End Function

' What FileRecords must know of Ty (of the elements of an array): the length of a String * n, the file layout of a Type.
Private Function FileInfo(ByVal Ty As Long) As String
    If c.IsArrayType(Ty) Then Ty = c.ElemType(Ty)
    If c.IsFixStr(Ty) Then
        FileInfo = CStr(c.FixLen(Ty))
    ElseIf c.IsUdtType(Ty) Then
        FileInfo = "ptrtoint (ptr " & FileLayoutSym(Ty - TY_UDT) & " to i64)"
    Else
        FileInfo = "0"
    End If
End Function

' Get and Put.
Private Sub GenGetPut(ByVal Node As Long)
    Dim num As String, rec As String, ty As Long, ts As String, x As Long, r As String, isPut As Boolean, nm As String
    Dim w As Long, i As Long, dm As Long, dn As Long, slot As String, v As String, ety As Long, given As Long
    isPut = (m.Flags(Node) = 1)
    If isPut Then nm = "Put" Else nm = "Get"
    num = FileNumber(Node)
    If mProcFailed Then Exit Sub
    rec = "0"
    If m.B(Node) <> 0 Then
        given = 1
        rec = Eval(m.B(Node), ty, ts)
        If mProcFailed Then Exit Sub
        rec = Convert(rec, ty, TY_LONGLONG, m.B(Node))
    End If
    x = Whole(m.C(Node))
    If FindArrayVar(x, ty, w, i, dm, dn) Then
        If IsParams(x) Then Err1 x, nm & " cannot take a ParamArray (use its elements)": Exit Sub
        If HoldsObject(c.ElemType(ty)) Then ObjectInFile x, nm: Exit Sub
        If Not ArrayVarRef(x, slot, ty, w, dm, dn, True) Then Exit Sub
        If w <= 2 And IsFixedDecl(dm, dn) Then v = ArrDesc(slot, ty, w, dm, dn)
        If mProcFailed Then Exit Sub
        r = RefTo(FileWord(ty), slot, FileInfo(ty))
    ElseIf PlaceType(x, ty) Then
        If HoldsObject(ty) Then ObjectInFile x, nm: Exit Sub
        If Not isPut Then
            If ChangesCopy(x) Then Exit Sub
        End If
        r = FileRef(x, ty)
    ElseIf BadMember(x) Then
        Exit Sub
    ElseIf Not isPut Then
        r = PlaceNeeded(x, "Get")
        Exit Sub
    Else
        v = Eval(x, ty, ts)
        If mProcFailed Then Exit Sub
        ety = ty
        If c.IsArrayType(ty) Then ety = c.ElemType(ty)
        If HoldsObject(ety) Then ObjectInFile x, nm: Exit Sub
        If c.IsUdtType(ty) Or ty = TY_VARIANT Then
            r = RefTo(FileWord(ty), v, FileInfo(ty))
        Else
            ' a value: from a place of its own
            TimerSingle v, ty, x
            mTmp = mTmp + 1
            slot = "%put." & mTmp
            mAlloca.AppendLine "  " & slot & " = alloca " & IrType(ty) & ", align 16"
            Emit "store " & IrType(ty) & " " & v & ", ptr " & slot & ", align 8"
            r = RefTo(FileWord(ty), slot, FileInfo(ty))
        End If
    End If
    If mProcFailed Then Exit Sub
    CheckStatus RuntimeCallRaw(IIfS(isPut, "FilesPut", "FilesGet"), "i32 " & num & ", i64 " & rec & ", i32 " & given & ", i64 " & PtrToInt(r), "")
End Sub

Private Function HoldsObject(ByVal Ty As Long) As Boolean
    If c.IsUdtType(Ty) Then HoldsObject = c.UdtHolds(Ty - TY_UDT, 5) Else HoldsObject = IsObj(Ty)
End Function

Private Sub ObjectInFile(ByVal Node As Long, ByVal What As String)
    Err1 Node, What & " cannot take an object variable, or a Type that has one"
End Sub

' The file layout of Type U, a constant written as its type info is (UdtInfoSym). Read by std-lib's FileRecords: +0 the size in
' memory, +8 the number of members, +16 the type info, +24 what its elements are in an array (3: they hold something to free,
' else 0), +32 the bytes its members have in a file at least, then per member 40 bytes: offset, type word (8192 more for a dynamic
' array), count (the elements of a fixed array, else 1), stride, and what FileInfo gives.
Private Function FileLayoutSym(ByVal U As Long) As String
    Dim sym As String, mm As SourceModule, k As Long, mn As Long, ty As Long, cnt As Long, entries As String, n As Long
    Dim lo() As String, cn() As String, d As Long, stride As Long, bytes As Long, t As String
    sym = "udtf." & c.Module(c.UdtModule(U)).SymbolName & "." & c.UdtName(U)
    FileLayoutSym = SymRef(sym)
    If InStr(mDeclared, "|" & LCase$(sym) & "|") > 0 Then Exit Function
    mDeclared = mDeclared & LCase$(sym) & "|"
    Set mm = c.Module(c.UdtModule(U))
    n = c.UdtMemberCount(U)
    For k = 0 To n - 1
        mn = c.UdtMemberNode(U, k)
        ty = mm.TypeId(mn)
        cnt = 1
        stride = 8
        If Not (c.IsArrayType(ty) And mm.B(mn) = 0) Then
            If c.IsArrayType(ty) Then
                ty = c.ElemType(ty)
                For d = 0 To FixedDims(mm, mn, lo, cn) - 1
                    cnt = cnt * CLng(cn(d))
                Next
            End If
            stride = c.StoreSize(ty)
        End If
        If entries <> "" Then entries = entries & ", "
        entries = entries & "[5 x i64] [i64 " & c.UdtMemberOffset(U, k) & ", i64 " & FileWord(ty) & ", i64 " & cnt & ", i64 " & stride & _
            ", i64 " & FileInfo(ty) & "]"
    Next
    bytes = FileBytes(U)
    If n = 0 Then entries = "zeroinitializer" Else entries = "[" & entries & "]"
    t = "{ i64, i64, i64, i64, i64, [" & n & " x [5 x i64]] }"
    mConsts.AppendLine "$" & Mid$(SymRef(sym), 2) & " = comdat any"
    mConsts.AppendLine SymRef(sym) & " = linkonce_odr hidden constant " & t & " { i64 " & c.UdtSize(U) & ", i64 " & n & ", i64 ptrtoint (ptr " & _
        UdtInfoSym(U) & " to i64), i64 " & IIfL(c.UdtHolds(U, 3), 3, 0) & ", i64 " & bytes & ", [" & n & " x [5 x i64]] " & entries & " }, comdat, align 8"
End Function

' The bytes that the members of Type U have in a file at least (Strings, Variants and dynamic arrays start with 2).
Private Function FileBytes(ByVal U As Long) As Long
    Dim mm As SourceModule, k As Long, mn As Long, ty As Long, cnt As Long, lo() As String, cn() As String, d As Long, b As Long
    Set mm = c.Module(c.UdtModule(U))
    For k = 0 To c.UdtMemberCount(U) - 1
        mn = c.UdtMemberNode(U, k)
        ty = mm.TypeId(mn)
        cnt = 1
        If c.IsArrayType(ty) And mm.B(mn) = 0 Then
            b = 2
        Else
            If c.IsArrayType(ty) Then
                ty = c.ElemType(ty)
                For d = 0 To FixedDims(mm, mn, lo, cn) - 1
                    cnt = cnt * CLng(cn(d))
                Next
            End If
            If c.IsUdtType(ty) Then
                b = FileBytes(ty - TY_UDT)
            ElseIf c.IsFixStr(ty) Then
                b = c.FixLen(ty)
            ElseIf ty = TY_STRING Or ty = TY_VARIANT Then
                b = 2
            Else
                b = c.StoreSize(ty)
            End If
        End If
        FileBytes = FileBytes + b * cnt
    Next
End Function

' The bounds of the fixed array declared by Node (an ND_DIM with bounds in module Cm, checked already):
' per dimension its lower bound and its number of elements, as decimal text. Returns the dimensions.
Private Function FixedDims(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Lo() As String, ByRef Cnt() As String, _
    Optional ByVal Locals As Boolean = False) As Long
    Dim k As Long, n As Long, hi As String, ty As Long
    n = ChainCount(Cm, Cm.B(Node))
    ReDim Lo(0 To n - 1): ReDim Cnt(0 To n - 1)
    k = Cm.B(Node)
    n = 0
    Do While k <> 0
        Lo(n) = CStr(Cm.OptionBase)
        If Cm.A(k) <> 0 Then
            If Not ConstWholeValue(Cm, Cm.A(k), Lo(n), Locals) Then Lo(n) = "0"
        End If
        If Not ConstWholeValue(Cm, Cm.B(k), hi, Locals) Then hi = Lo(n)
        Cnt(n) = AddSigned(AddSigned(hi, Negate(Lo(n))), "1")
        n = n + 1
        k = Cm.NextNode(k)
    Loop
    FixedDims = n
End Function

Private Function ChainCount(ByVal Cm As SourceModule, ByVal N As Long) As Long
    Dim k As Long
    Do While N <> 0
        k = k + 1
        N = Cm.NextNode(N)
    Loop
    ChainCount = k
End Function

' The declaration DeclNode (module DeclMod) gives the array its bounds: a fixed-size array.
Private Function IsFixedDecl(ByVal DeclMod As Long, ByVal DeclNode As Long) As Boolean
    If DeclNode <> 0 Then IsFixedDecl = (c.Module(DeclMod).B(DeclNode) <> 0)
End Function

' x() is the whole array x, as x itself (but F() inside the Function F is a call of it).
Private Function Whole(ByVal Node As Long) As Long
    Dim ty As Long, w As Long, i As Long, dm As Long, dn As Long
    Whole = Node
    If m.Kind(Node) <> ND_INDEX Then Exit Function
    If m.B(Node) <> 0 Then Exit Function
    If Not FindArrayVar(m.A(Node), ty, w, i, dm, dn) Then Exit Function
    If w = 0 Then
        If mLSlot(i) = "%""fn.result""" Then Exit Function
    End If
    Whole = m.A(Node)
End Function

' Node (a name, Module.Name, or x.Name for a UDT x) is an array variable: its type, Where it is (0 local,
' 1 field of this class, 2 module variable, 3 a dynamic array member of a UDT, 4 a fixed array member,
' inline in the UDT) with its Index there, and its declaration (DeclNode 0 when it has no bounds of its own:
' a parameter, the Function's result, a ReDim's local). No code is made.
Private Function FindArrayVar(ByVal Node As Long, ByRef Ty As Long, ByRef Where As Long, ByRef Index As Long, _
    ByRef DeclMod As Long, ByRef DeclNode As Long) As Boolean
    Dim i As Long, amb As Boolean, mi As Long, u As Long
    If IsUdtMember(Node) Then
        u = TypeOfNode(m.A(Node)) - TY_UDT
        i = c.FindUdtMember(u, m.Text(Node))
        If i < 0 Then Exit Function
        DeclMod = c.UdtModule(u): DeclNode = c.UdtMemberNode(u, i)
        Ty = c.Module(DeclMod).TypeId(DeclNode)
        If Not c.IsArrayType(Ty) Then Exit Function
        If c.Module(DeclMod).B(DeclNode) <> 0 Then Where = 4 Else Where = 3
        Index = i
        FindArrayVar = True
        Exit Function
    End If
    If m.Kind(Node) = ND_NAME Then
        i = FindLocal(m.Text(Node))
        If i >= 0 Then
            If mLConst(i) <> 0 Or Not c.IsArrayType(mLType(i)) Then Exit Function
            Ty = mLType(i): Where = 0: Index = i: DeclMod = mIdx: DeclNode = mLDecl(i)
            FindArrayVar = True
            Exit Function
        End If
        If m.IsClass Then
            If LCase$(m.Text(Node)) = "me" Then Exit Function
            i = OwnField(m.Text(Node))
            If i >= 0 Then
                If Not c.IsArrayType(FieldType(i)) Then Exit Function
                Ty = FieldType(i): Where = 1: Index = i: DeclMod = mIdx: DeclNode = c.FieldNode(mIdx, i)
                FindArrayVar = True
                Exit Function
            End If
        End If
        i = c.FindVar(m.Text(Node), mIdx, amb)
        If i < 0 Or amb Then Exit Function
    ElseIf m.Kind(Node) = ND_MEMBER Then
        mi = ModuleOfRef(m.A(Node))
        If mi < 0 Then Exit Function
        i = c.FindVarQualified(mi, m.Text(Node), mIdx)
        If i < 0 Then Exit Function
    Else
        Exit Function
    End If
    If c.VarIsConst(i) Then Exit Function
    Ty = c.Module(c.VarModule(i)).TypeId(c.VarNode(i))
    If Not c.IsArrayType(Ty) Then Exit Function
    Where = 2: Index = i: DeclMod = c.VarModule(i): DeclNode = c.VarNode(i)
    FindArrayVar = True
End Function

' The same, with the address of the variable's slot. A member of a UDT is worked out here (LockIt: the
' arrays its chain takes elements from stay locked until the statement ends). A fixed array member has
' no slot of its own: Slot is a temporary holding an embedded descriptor of it (ArrayEmbed).
Private Function ArrayVarRef(ByVal Node As Long, ByRef Slot As String, ByRef Ty As Long, ByRef Where As Long, _
    ByRef DeclMod As Long, ByRef DeclNode As Long, Optional ByVal LockIt As Boolean = False) As Boolean
    Dim idx As Long, mty As Long
    Node = Whole(Node)
    If Not FindArrayVar(Node, Ty, Where, idx, DeclMod, DeclNode) Then Exit Function
    Select Case Where
    Case 0: Slot = mLSlot(idx)
    Case 1: Slot = FieldAddr(idx)
    Case 2: Slot = ModuleVarRef(idx)
    Case 3: Slot = MemberAddr(Node, mty, LockIt)
    Case 4: Slot = ArrayEmbed(MemberAddr(Node, mty, LockIt), Ty, DeclMod, DeclNode)
    End Select
    If c.Bare And (Where = 0 Or Where = 2) Then
        If IsFixedDecl(DeclMod, DeclNode) Then Slot = BareDesc(Slot, Ty, DeclMod, DeclNode, Where = 0): Where = 4
    End If
    ArrayVarRef = Not mProcFailed
End Function

' A descriptor for the fixed array member at Data (declared by DeclNode of module DeclMod), in a new
' temporary of the statement: fixed and embedded (the data and the elements belong to the UDT, so
' freeing it frees only the descriptor). Returns the temporary's slot.
Private Function ArrayEmbed(ByVal Data As String, ByVal Ty As Long, ByVal DeclMod As Long, ByVal DeclNode As Long) As String
    Dim t As String, buf As String, dims As Long, dm As SourceModule, ety As Long
    If mProcFailed Then Exit Function
    If c.Bare Then ArrayEmbed = BareDesc(Data, Ty, DeclMod, DeclNode, False): Exit Function
    Set dm = c.Module(DeclMod)
    ety = c.ElemType(Ty)
    buf = BoundsBuffer(dm, dm.B(DeclNode), True, dims, False)
    If mProcFailed Then Exit Function
    t = NewTempSlot(SK_ARRAY)
    CheckStatus RuntimeCallRaw("ArrEmbed", "i64 " & dims & ", i64 " & ElemSize(ety) & ", i64 " & ElemKind(ety) & _
        ", i64 " & ElemInfo(ety) & ", i64 " & PtrToInt(Data) & ", i64 " & buf, t)
    ArrayEmbed = t
End Function

' The descriptor in an array variable's Slot (null when it has none). A fixed-size array is made at its
' first use: a local's by a plain store, one other threads may see (Where 1 or 2) by a compare-exchange
' (the loser's new array is freed with the statement's temporaries).
Private Function ArrDesc(ByVal Slot As String, ByVal Ty As Long, ByVal Where As Long, ByVal DeclMod As Long, _
    ByVal DeclNode As Long) As String
    Dim cur As String, z As String, mk As String, ok As String, t As String, nv As String
    Dim pair As String, won As String, moved As String, dims As Long, buf As String, dm As SourceModule
    ' a member of a UDT: a dynamic one's slot, or the temporary of a fixed one's embedded descriptor
    If Not IsFixedDecl(DeclMod, DeclNode) Or Where >= 3 Then
        cur = NewTmp(): Emit cur & " = load ptr, ptr " & Slot & ", align 8"
        ArrDesc = cur
        Exit Function
    End If
    Set dm = c.Module(DeclMod)
    cur = NewTmp()
    If Where = 0 Then
        Emit cur & " = load ptr, ptr " & Slot & ", align 8"
    Else
        Emit cur & " = load atomic ptr, ptr " & Slot & " acquire, align 8"
    End If
    z = NewTmp(): Emit z & " = icmp eq ptr " & cur & ", null"
    mk = NewLabel(): ok = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & mk & ", label %" & ok
    StartBlock mk
    t = NewTempSlot(SK_ARRAY)
    buf = BoundsBuffer(dm, dm.B(DeclNode), True, dims, Where = 0 And (dm.Flags(DeclNode) And DF_MODULE) = 0)
    If mProcFailed Then Exit Function
    CheckStatus RuntimeCallRaw("ArrNew", "i64 " & dims & ", i64 " & ElemSize(c.ElemType(Ty)) & ", i64 " & _
        ElemKind(c.ElemType(Ty)) & ", i64 " & ElemInfo(c.ElemType(Ty)) & ", i64 1, i64 " & buf, t)
    nv = NewTmp(): Emit nv & " = load ptr, ptr " & t & ", align 8"
    If Where = 0 Then
        Emit "store ptr " & nv & ", ptr " & Slot & ", align 8"
        Emit "store ptr null, ptr " & t & ", align 8"
    Else
        moved = NewLabel()
        pair = NewTmp(): Emit pair & " = cmpxchg ptr " & Slot & ", ptr null, ptr " & nv & " acq_rel acquire, align 8"
        won = NewTmp(): Emit won & " = extractvalue { ptr, i1 } " & pair & ", 1"
        EmitTerm "br i1 " & won & ", label %" & moved & ", label %" & ok
        StartBlock moved
        Emit "store ptr null, ptr " & t & ", align 8"
    End If
    StartBlock ok
    cur = NewTmp()
    If Where = 0 Then
        Emit cur & " = load ptr, ptr " & Slot & ", align 8"
    Else
        Emit cur & " = load atomic ptr, ptr " & Slot & " acquire, align 8"
    End If
    ArrDesc = cur
End Function

' The address (an i64 operand) of Dims (lower, upper) pairs of LongLong for ArrNew and ArrRedim, from the
' ND_BOUND chain B of module Cm (a missing lower bound is Cm's Option Base). Constant: a fixed-size
' array's bounds, known now; else they are worked out here, left to right.
Private Function BoundsBuffer(ByVal Cm As SourceModule, ByVal B As Long, ByVal Constant As Boolean, _
    ByRef Dims As Long, Optional ByVal Locals As Boolean = True) As String
    Dim k As Long, i As Long, buf As String, p As String, lo As String, hi As String
    Dims = ChainCount(Cm, B)
    mTmp = mTmp + 1
    buf = "%bounds." & mTmp
    mAlloca.AppendLine "  " & buf & " = alloca [" & (2 * Dims) & " x i64], align 8"
    k = B
    Do While k <> 0
        If Cm.A(k) <> 0 Then lo = BoundValue(Cm, Cm.A(k), Constant, Locals) Else lo = CStr(Cm.OptionBase)
        If mProcFailed Then Exit Function
        hi = BoundValue(Cm, Cm.B(k), Constant, Locals)
        If mProcFailed Then Exit Function
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & buf & ", i64 " & (16 * i)
        Emit "store i64 " & lo & ", ptr " & p & ", align 8"
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & buf & ", i64 " & (16 * i + 8)
        Emit "store i64 " & hi & ", ptr " & p & ", align 8"
        i = i + 1
        k = Cm.NextNode(k)
    Loop
    BoundsBuffer = PtrToInt(buf)
End Function

Private Function BoundValue(ByVal Cm As SourceModule, ByVal Node As Long, ByVal Constant As Boolean, _
    Optional ByVal Locals As Boolean = True) As String
    Dim v As String, ty As Long, ts As String
    BoundValue = "0"
    If Constant Then
        ' checked where the array is declared (CheckFixedBounds)
        If Not ConstValue(Cm, Node, v, ty, 0, Locals) Then Err1 mProc, "the bounds of a fixed-size array must be constant": Exit Function
        If Not c.ConstToLongLong(v, ty) Then Err1 mProc, "the bounds of a fixed-size array must be whole numbers": Exit Function
        BoundValue = v
        Exit Function
    End If
    v = Eval(Node, ty, ts)
    If mProcFailed Then Exit Function
    BoundValue = Convert(v, ty, TY_LONGLONG, Node)
End Function

' A declaration with bounds (Node, an ND_DIM of this module): every bound is a constant whole number.
' The upper bound may not be below the lower one (VB6: "Range has no values").
Private Sub CheckFixedBounds(ByVal Node As Long)
    Dim k As Long, lo As String, hi As String, ty As Long
    k = m.B(Node)
    Do While k <> 0
        lo = CStr(m.OptionBase)
        If m.A(k) <> 0 Then
            If Not ConstWholeValue(m, m.A(k), lo, True) Then Err1 Node, "the bounds of the fixed-size array " & m.Text(Node) & " must be constant whole numbers": Exit Sub
        End If
        If Not ConstWholeValue(m, m.B(k), hi, True) Then Err1 Node, "the bounds of the fixed-size array " & m.Text(Node) & " must be constant whole numbers": Exit Sub
        If Left$(AddSigned(hi, Negate(lo)), 1) = "-" Then
            Err1 Node, "the fixed-size array " & m.Text(Node) & " has an upper bound below its lower bound (no elements)"
            Exit Sub
        End If
        k = m.NextNode(k)
    Loop
End Sub

' A constant whole number (a fraction is rounded, Compilation.ConstToWhole).
Private Function ConstWholeValue(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Value As String, _
    ByVal Locals As Boolean) As Boolean
    Dim ty As Long
    If ConstValue(Cm, Node, Value, ty, 0, Locals) Then ConstWholeValue = c.ConstToLongLong(Value, ty)
End Function

' Node (ND_INDEX) is an element of an array: of an array variable (not the Function's own name, which
' with arguments is a call of itself), or, when not ForStore, of an array a call gives: F()(1), or F(1) when F takes no
' arguments.
Private Function IsElementRef(ByVal Node As Long, ByVal ForStore As Boolean) As Boolean
    Dim ty As Long, w As Long, i As Long, dm As Long, dn As Long
    If FindArrayVar(m.A(Node), ty, w, i, dm, dn) Then
        If w = 0 Then
            If mLSlot(i) = "%""fn.result""" Then Exit Function
        End If
        IsElementRef = True
        Exit Function
    End If
    If ForStore Then Exit Function
    If m.Kind(m.A(Node)) = ND_INDEX Then IsElementRef = True: Exit Function
    If m.B(Node) <> 0 Then
        If IndexesResult(m.A(Node), ty) Then IsElementRef = c.IsArrayType(ty)
    End If
End Function

' Callee, called without arguments, gives an array or a Variant (type Ty), and takes none: indices after it are its
' result's.
Private Function IndexesResult(ByVal Callee As Long, ByRef Ty As Long) As Boolean
    If NoArgsResult(Callee, Ty) Then IndexesResult = Not c.IsClassType(Ty)
End Function

' The same, or an object. (A Function, a Property Get, or a Public variable of an object.)
Private Function NoArgsResult(ByVal Callee As Long, ByRef Ty As Long) As Boolean
    Dim pi As Long, mi As Long, k As Long, j As Long, amb As Boolean, pm As SourceModule, prob As String
    pi = -1
    If m.Kind(Callee) = ND_NAME Then
        If FindLocal(m.Text(Callee)) >= 0 Or OwnField(m.Text(Callee)) >= 0 Then Exit Function
        If m.IsClass And LCase$(m.Text(Callee)) = "me" Then Exit Function
        If c.FindVar(m.Text(Callee), mIdx, amb) >= 0 Or amb Then Exit Function
        pi = c.FindProc(m.Text(Callee), mIdx, amb)
        If amb Then Exit Function
    ElseIf m.Kind(Callee) = ND_MEMBER Then
        If EnumConst(Callee, prob) >= 0 Or prob <> "" Then Exit Function
        mi = ModuleOfRef(m.A(Callee))
        If mi >= 0 Then
            If c.FindVarQualified(mi, m.Text(Callee), mIdx) >= 0 Then Exit Function
            pi = c.FindProcQualified(mi, m.Text(Callee), mIdx)
        Else
            k = TypeOfNode(m.A(Callee))
            If Not c.IsClassType(k) Then Exit Function
            k = MemberOwner(k - TY_CLASS, m.Text(Callee))
            j = MemberSlot(k, m.Text(Callee), PK_GET)
            If j < 0 Then j = MemberSlot(k, m.Text(Callee), PK_PLAIN)
            If j < 0 Then If IsOpen(k) Then Exit Function
            If j >= 0 Then
                pi = c.SlotProc(k, j)
                If pi < 0 Then
                    Ty = c.Module(k).TypeId(c.FieldNode(k, c.SlotField(k, j)))
                    NoArgsResult = (Ty = TY_VARIANT Or c.IsArrayType(Ty) Or c.IsClassType(Ty))
                    Exit Function
                End If
            Else
                pi = c.FindProcKind(m.Text(Callee), k, PK_GET)
                If pi < 0 Then pi = c.FindProcKind(m.Text(Callee), k, PK_PLAIN)
            End If
        End If
    End If
    If pi < 0 Then Exit Function
    Set pm = c.Module(c.ProcModule(pi))
    If (pm.Flags(c.ProcNode(pi)) And PF_FUNCTION) = 0 Or pm.A(c.ProcNode(pi)) <> 0 Then Exit Function
    Ty = pm.TypeId(c.ProcNode(pi))
    If Ty <> TY_VARIANT And Not c.IsArrayType(Ty) And Not c.IsClassType(Ty) Then Exit Function
    NoArgsResult = Not IsArrayFn(pi)
End Function

' Procedure Pi is std-lib's Array, which GenArrayFn makes.
Private Function IsArrayFn(ByVal Pi As Long) As Boolean
    With c.Module(c.ProcModule(Pi))
        If .IsLibrary And .ModuleName = "Interaction" Then IsArrayFn = (LCase$(.Text(c.ProcNode(Pi))) = "array")
    End With
End Function

' ---- elements of an array in a Variant (compiler/DESIGN.md "Arrays in Variants")

' Node (ND_INDEX) is v(indices) where v is a Variant: a variable, an element, a member, or what a call gives.
Private Function IsVariantIndex(ByVal Node As Long) As Boolean
    Dim callee As Long, ty As Long
    If m.Kind(Node) <> ND_INDEX Then Exit Function
    If m.B(Node) = 0 Then Exit Function
    callee = m.A(Node)
    Select Case m.Kind(callee)
    Case ND_NAME, ND_MEMBER
        If IsUdtMember(callee) Then IsVariantIndex = (TypeOfNode(callee) = TY_VARIANT): Exit Function
        If IsPlainVariable(callee) Then
            If TypeOfNode(callee) <> TY_VARIANT Then Exit Function
            ' the Function's own name with arguments is a call of itself
            If m.Kind(callee) = ND_NAME Then
                If FindLocal(m.Text(callee)) >= 0 Then
                    If mLSlot(FindLocal(m.Text(callee))) = "%""fn.result""" Then Exit Function
                End If
            End If
            IsVariantIndex = True
        ElseIf IndexesResult(callee, ty) Then
            IsVariantIndex = (ty = TY_VARIANT)
        End If
    Case ND_INDEX
        IsVariantIndex = (TypeOfNode(callee) = TY_VARIANT)
    End Select
End Function

' x(indices) = value where x is what a call or an object's property gives would change only a copy of the array (VB6 does
' that without a word): refused. (What a Variant holds is known only when the program runs: GenVariantStore.)
Private Function ChangesCopy(ByVal Target As Long) As Boolean
    Dim ty As Long, n As Long
    n = Target
    Do While m.Kind(n) = ND_INDEX
        If m.B(n) <> 0 Then
            If IndexesResult(m.A(n), ty) Then ChangesCopy = c.IsArrayType(ty)
        End If
        If ChangesCopy Then
            Err1 Target, "this would change only a copy of the array (put it in a variable, change that and assign it back)"
            Exit Function
        End If
        n = m.A(n)
    Loop
End Function

' The Variant that holds the array (or the object) which the last indices of Node (IsVariantIndex) are for: its address, with
' the number of those indices (Count) and where they are (Buf: see IndexBuffer). In v(1)(2) the indices are worked out from left to
' right, then the elements are looked up. LockIt: the arrays stay locked until the statement ends.
Private Function VariantHolder(ByVal Node As Long, ByVal LockIt As Boolean, ByRef Count As Long, ByRef Buf As String) As String
    Dim chain() As Long, n As Long, k As Long, x As Long, base As Long, addr As String, ty As Long, ts As String
    Dim bufs() As String, cnts() As Long, place As Boolean, copied As String, z As String, w As String
    ReDim chain(0 To 7)
    x = Node
    Do
        If n > UBound(chain) Then ReDim Preserve chain(0 To n * 2)
        chain(n) = x: n = n + 1
        x = m.A(x)
    Loop While IsVariantIndex(x)
    base = x
    ReDim bufs(0 To n - 1): ReDim cnts(0 To n - 1)
    place = PlaceType(base, ty)
    If Not place Then
        ' what a call gives comes before the indices
        If LateMember(base) <> 0 Then
            ' (a field of a Type is changed where it is, what an object gives is a copy)
            For k = 0 To n - 1
                If MayCall(m.B(chain(k))) Then LockIt = True
            Next
            addr = LateInner(base, LockIt, ts)
            If mProcFailed Then Exit Function
            copied = NewTmp(): Emit copied & " = icmp eq ptr " & addr & ", " & ts
            addr = ViewOf(addr)
            ty = TY_VARIANT
        Else
            addr = Eval(base, ty, ts)
        End If
        If mProcFailed Then Exit Function
        For k = n - 1 To 0 Step -1
            Stabilize addr, ty, ts, base, m.B(chain(k))
        Next
    End If
    For k = n - 1 To 0 Step -1
        bufs(k) = IndexBuffer(chain(k), cnts(k))
        If mProcFailed Then Exit Function
    Next
    If place Then addr = PlaceAddr(base, ty, LockIt)
    If place And MayRef(base) And Not mProcFailed Then addr = ViewOf(addr)
    If mProcFailed Then Exit Function
    If Not place And copied = "" Then copied = "true"
    For k = n - 1 To 1 Step -1
        addr = VariantItem(addr, cnts(k), bufs(k), LockIt)
        If mProcFailed Then Exit Function
        If (place Or copied <> "true") And Not LockIt Then
            z = NewTmp(): Emit z & " = icmp eq ptr " & addr & ", " & mItemHold
            If copied <> "" Then w = NewTmp(): Emit w & " = or i1 " & copied & ", " & z: z = w
            copied = z
        End If
    Next
    mInCopy = copied
    Count = cnts(0)
    Buf = bufs(0)
    VariantHolder = addr
End Function

' The indices of Node, worked out left to right: "address;kinds" of a buffer of LongLongs, with their type words in the bytes of
' kinds, when all are whole numbers; else the address of a list as for a call by name (LateArgs), as they may be for an
' object. (Two i64 operands, or one.)
Private Function IndexBuffer(ByVal Node As Long, ByRef Count As Long) As String
    Dim a As Long, v As String, vty As Long, ts As String, b As String, p As String, k As Long, kinds As String, names As String, nn As Long
    Count = ChainCount(m, m.B(Node))
    NoteLate "."
    a = m.B(Node)
    If Count > 8 Then vty = TY_VARIANT
    Do While a <> 0 And vty <> TY_VARIANT
        vty = m.Kind(Whole(m.A(a)))
        If vty = ND_NUM And m.TypeId(Whole(m.A(a))) = TY_NONE Then vty = TY_LONG Else vty = TypeOfNode(m.A(a))
        If vty <> TY_BYTE And vty <> TY_INTEGER And vty <> TY_LONG And vty <> TY_LONGLONG Then
            If Not WholeIndex(m.A(a)) Then vty = TY_VARIANT
        End If
        a = m.NextNode(a)
    Loop
    If vty = TY_VARIANT Then
        IndexBuffer = PtrToInt(LateArgs(m.B(Node), Count, names, nn))
        If nn > 0 Then Err1 Node, "an index of a Variant cannot be named (what it holds is known only when the program runs)"
        Exit Function
    End If
    mTmp = mTmp + 1
    b = "%idx." & mTmp
    mAlloca.AppendLine "  " & b & " = alloca [" & Count & " x i64], align 8"
    a = m.B(Node)
    Do While a <> 0
        If m.Kind(m.A(a)) = ND_MISSING Then Err1 Node, "an index cannot be left out": Exit Function
        v = Eval(m.A(a), vty, ts)
        If mProcFailed Then Exit Function
        kinds = Right$("0" & Hex$(c.VariantWord(vty)), 2) & kinds
        v = Convert(v, vty, TY_LONGLONG, m.A(a))
        If mProcFailed Then Exit Function
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & b & ", i64 " & (8 * k)
        Emit "store i64 " & v & ", ptr " & p & ", align 8"
        k = k + 1
        a = m.NextNode(a)
    Loop
    IndexBuffer = PtrToInt(b) & ";u0x" & kinds
End Function

' The expression Node gives a whole number, as far as its parts tell (i + 1, -1, n * 2).
Private Function WholeIndex(ByVal Node As Long) As Boolean
    Dim ty As Long
    Node = Whole(Node)
    Select Case m.Kind(Node)
    Case ND_NUM
        WholeIndex = (m.TypeId(Node) = TY_NONE)
    Case ND_UNARY
        If m.Text(Node) = "-" Then WholeIndex = WholeIndex(m.A(Node))
    Case ND_BINARY
        Select Case m.Text(Node)
        Case "+", "-", "*", "\", "mod"
            WholeIndex = WholeIndex(m.A(Node))
            If WholeIndex Then WholeIndex = WholeIndex(m.B(Node))
        End Select
    Case Else
        ty = TypeOfNode(Node)
        WholeIndex = (ty = TY_BYTE Or ty = TY_INTEGER Or ty = TY_LONG Or ty = TY_LONGLONG)
    End Select
End Function

' The element of the array the Variant at Addr holds: a Variant's address, borrowed (a view of an element that is not a
' Variant itself, a typed array's). Of an object there, what its default member gives (a temporary).
Private Function VariantItem(ByVal Addr As String, ByVal Count As Long, ByVal Buf As String, ByVal LockIt As Boolean, _
    Optional ByVal Fn As String = "VarElem") As String
    Dim p As String, dv As String, t As String, view As String, hold As String, z As String, lk As String, ok As String
    mTmp = mTmp + 1
    view = "%view." & mTmp
    mAlloca.AppendLine "  " & view & " = alloca [3 x i64], align 16"
    hold = NewTempSlot(SK_VARIANT)
    mItemHold = hold
    p = "i64 " & PtrToInt(Addr) & ", i64 " & Count & ", i64 "
    If InStr(Buf, ";") > 0 Then
        VariantItem = RuntimeValue(Fn, p & Left$(Buf, InStr(Buf, ";") - 1) & ", i64 " & PtrToInt(view) & ", i64 " & PtrToInt(hold) & _
            ", i64 " & Mid$(Buf, InStr(Buf, ";") + 1), "ptr")
    Else
        VariantItem = RuntimeValue(Fn & "Any", p & Buf & ", i64 " & PtrToInt(view) & ", i64 " & PtrToInt(hold), "ptr")
    End If
    If LockIt Then
        dv = RuntimeValue("VarLock", "i64 " & PtrToInt(Addr), "ptr")
        z = NewTmp(): Emit z & " = icmp eq ptr " & dv & ", null"
        lk = NewLabel(): ok = NewLabel()
        EmitTerm "br i1 " & z & ", label %" & ok & ", label %" & lk
        StartBlock lk
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & dv & ", i64 16"
        Emit NewTmp() & " = atomicrmw add ptr " & p & ", i64 1 acq_rel, align 8"
        t = NewTempSlot(SK_LOCK)
        Emit "store ptr " & dv & ", ptr " & t & ", align 8"
        StartBlock ok
    End If
End Function

Private Function VariantElem(ByVal Node As Long, ByVal LockIt As Boolean) As String
    Dim addr As String, n As Long, b As String
    addr = VariantHolder(Node, LockIt, n, b)
    If mProcFailed Then VariantElem = "null": Exit Function
    VariantElem = VariantItem(addr, n, b, LockIt)
End Function

' v(indices) = value and Set v(indices) = value: the value first, converted to the type of the elements when it is
' stored. Of an object in v it is the Let or Set of the default member.
Private Sub GenVariantStore(ByVal Target As Long, ByVal ValueNode As Long, ByVal IsSet As Boolean)
    Dim v As String, vty As Long, ts As String, addr As String, n As Long, b As String, ty As Long, lCopy As String, lStore As String
    If Not PlaceType(Target, ty) Then If BadMember(Target) Then Exit Sub
    v = Eval(ValueNode, vty, ts)
    If mProcFailed Then Exit Sub
    If IsSet Then
        If vty <> TY_VARIANT And Not IsObj(vty) Then Err1 ValueNode, "Set needs an object (" & AType(vty) & " is given)": Exit Sub
        v = HoldVariant(v, vty, ts, ValueNode)
        UntieVariant v, vty
    Else
        v = LetVariant(v, vty, ts, ValueNode)
    End If
    If mProcFailed Then Exit Sub
    addr = VariantHolder(Target, False, n, b)
    If mProcFailed Then Exit Sub
    ' in what a call or an object's default member gives a store into an array would be lost (error 451)
    If mInCopy <> "" Then
        lCopy = NewLabel(): lStore = NewLabel()
        EmitTerm "br i1 " & mInCopy & ", label %" & lCopy & ", label %" & lStore
        StartBlock lCopy
        CheckStatus RuntimeCallRaw("VarNotCopy", "i64 " & PtrToInt(addr), "")
        EmitBr lStore
        StartBlock lStore
    End If
    If InStr(b, ";") > 0 Then
        CheckStatus RuntimeCallRaw(IIfS(IsSet, "VarElemSet", "VarElemLet"), "i64 " & PtrToInt(addr) & ", i64 " & n & ", i64 " & _
            Left$(b, InStr(b, ";") - 1) & ", i64 " & PtrToInt(v) & ", i64 " & Mid$(b, InStr(b, ";") + 1), "")
    Else
        CheckStatus RuntimeCallRaw("VarElemPutAny", "i64 " & PtrToInt(addr) & ", i64 " & n & ", i64 " & b & ", i64 " & PtrToInt(v) & _
            ", i32 " & IIfL(IsSet, 8, 4), "")
    End If
End Sub

Private Function IIfS(ByVal Cond As Boolean, ByVal A As String, ByVal B As String) As String
    If Cond Then IIfS = A Else IIfS = B
End Function

' Array(values): a Variant with an array of Variants (from the module's Option Base). Each value goes straight into its
' element; a left-out one is the Error value of a missing argument (as VB6).
Private Function GenArrayFn(ByVal Args As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim n As Long, a As Long, b As String, p As String, t As String, d As String, data As String, k As Long, w As Long
    Dim v As String, vty As Long, ts As String, x As String, q As String, ob As Long
    Ty = TY_VARIANT: TempSlot = "": GenArrayFn = "null"
    If HasNamedArg(Args) Then Err1 Node, "Array takes no named arguments (as VB6)": Exit Function
    n = ChainCount(m, Args)
    mTmp = mTmp + 1
    b = "%bounds." & mTmp
    mAlloca.AppendLine "  " & b & " = alloca [2 x i64], align 8"
    ob = m.OptionBase
    If m.Kind(m.A(Node)) = ND_NAME Then
        If Left$(m.Text(m.A(Node)), 1) = STD_MARK Then ob = 0        ' (VBA.Array always counts from 0)
    End If
    Emit "store i64 " & ob & ", ptr " & b & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & b & ", i64 8"
    Emit "store i64 " & (ob + n - 1) & ", ptr " & p & ", align 8"
    t = NewTempSlot(SK_ARRAY)
    CheckStatus RuntimeCallRaw("ArrNew", "i64 1, i64 24, i64 5, i64 0, i64 0, i64 " & PtrToInt(b), t)
    d = NewTmp(): Emit d & " = load ptr, ptr " & t & ", align 8"
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & d & ", i64 48"
    data = NewTmp(): Emit data & " = load ptr, ptr " & p & ", align 8"
    a = Args
    Do While a <> 0
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & data & ", i64 " & (24 * k)
        If m.Kind(m.A(a)) = ND_MISSING Then
            Emit "store i64 10, ptr " & p & ", align 8"
            q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & p & ", i64 8"
            Emit "store i64 2147614724, ptr " & q & ", align 8"
        Else
            v = Eval(Whole(m.A(a)), vty, ts)
            If mProcFailed Then Exit Function
            w = c.VariantWord(vty)
            If IsNum(vty) And vty <> TY_DECIMAL Then
                Emit "store i64 " & w & ", ptr " & p & ", align 8"
                q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & p & ", i64 8"
                Emit "store " & IrType(vty) & " " & v & ", ptr " & q & ", align 8"
            Else
                v = HoldVariant(v, vty, ts, m.A(a))
                If mProcFailed Then Exit Function
                UntieVariant v, vty
                For w = 0 To 16 Step 8
                    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & v & ", i64 " & w
                    x = NewTmp(): Emit x & " = load i64, ptr " & q & ", align 8"
                    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & p & ", i64 " & w
                    Emit "store i64 " & x & ", ptr " & q & ", align 8"
                Next
                Emit "store i64 0, ptr " & v & ", align 8"
            End If
        End If
        k = k + 1
        a = m.NextNode(a)
    Loop
    Emit "store ptr null, ptr " & t & ", align 8"
    TempSlot = ArrayVariant(c.ArrayOf(TY_VARIANT), d)
    GenArrayFn = TempSlot
End Function

' The address of the element Node (ND_INDEX: the array, its indices) and the element's type. An array
' variable's indices are worked out first, then its array is read; an array an expression gives is
' worked out first. No array, another number of indices or an index outside the bounds is error 9 (a
' wrong number for a fixed-size array is found now). LockIt: the array variable stays locked until the
' statement ends (an element passed ByRef; ReDim, Erase and assignment give error 10 meanwhile). An array
' member of a UDT is found after the indices too; a fixed one is inline, with its bounds known now.
Private Function ElemAddr(ByVal Node As Long, ByRef ElemTy As Long, ByVal LockIt As Boolean) As String
    Dim slot As String, aty As Long, where As Long, dmod As Long, dnode As Long, isVar As Boolean, fixed As Boolean
    Dim dv As String, ts As String, n As Long, a As Long, k As Long, idx() As String, v As String, vty As Long
    Dim vts As String, z As String, bad As String, b As String, p As String, lb As String, t As String
    Dim cnt() As String, off() As String, lin As String, data As String, bo As String, addr As String
    Dim vi As Long, mty As Long, flo() As String, fcn() As String
    isVar = FindArrayVar(m.A(Node), aty, where, vi, dmod, dnode)
    If isVar Then fixed = IsFixedDecl(dmod, dnode)
    If c.Bare Then LockIt = False           ' (nothing can ReDim it)
    If isVar And where <= 2 And Not (c.Bare And fixed) Then isVar = ArrayVarRef(m.A(Node), slot, aty, where, dmod, dnode)
    If Not isVar Then
        dv = Eval(m.A(Node), aty, ts)
        If mProcFailed Then Exit Function
        If Not c.IsArrayType(aty) Then Err1 Node, AType(aty) & " has no elements": Exit Function
    End If
    ElemTy = c.ElemType(aty)
    n = ChainCount(m, m.B(Node))
    If n = 0 Then Err1 Node, "an element needs its indices": Exit Function
    If fixed Then
        If ChainCount(c.Module(dmod), c.Module(dmod).B(dnode)) <> n Then
            Err1 Node, "wrong number of dimensions for " & c.Module(dmod).Text(dnode)
            Exit Function
        End If
    End If
    ReDim idx(0 To n - 1): ReDim cnt(0 To n - 1): ReDim off(0 To n - 1)
    a = m.B(Node)
    For k = 0 To n - 1
        If m.Kind(m.A(a)) = ND_MISSING Then Err1 Node, "an index cannot be left out": Exit Function
        v = Eval(m.A(a), vty, vts)
        If mProcFailed Then Exit Function
        idx(k) = Convert(v, vty, TY_LONGLONG, m.A(a))
        If mProcFailed Then Exit Function
        a = m.NextNode(a)
    Next
    If isVar And (where = 4 Or (c.Bare And fixed)) Then
        ' a fixed array member: its data is at the member's address, its bounds are constants (in a bare program every fixed array)
        Select Case where
        Case 0: data = mLSlot(vi)
        Case 2: data = ModuleVarRef(vi)
        Case Else: data = MemberAddr(m.A(Node), mty, LockIt)
        End Select
        If mProcFailed Then Exit Function
        FixedDims c.Module(dmod), dnode, flo, fcn, where = 0
        For k = 0 To n - 1
            off(k) = NewTmp(): Emit off(k) & " = sub i64 " & idx(k) & ", " & flo(k)
            b = NewTmp(): Emit b & " = icmp uge i64 " & off(k) & ", " & fcn(k)
            If k = 0 Then
                bad = b
            Else
                t = NewTmp(): Emit t & " = or i1 " & bad & ", " & b
                bad = t
            End If
        Next
        RaiseIf bad, 9
        lin = off(n - 1)
        For k = n - 2 To 0 Step -1
            t = NewTmp(): Emit t & " = mul i64 " & lin & ", " & fcn(k)
            lin = NewTmp(): Emit lin & " = add i64 " & t & ", " & off(k)
        Next
        bo = NewTmp(): Emit bo & " = mul i64 " & lin & ", " & ElemSize(ElemTy)
        addr = NewTmp(): Emit addr & " = getelementptr inbounds i8, ptr " & data & ", i64 " & bo
        ElemAddr = addr
        Exit Function
    End If
    If isVar And where = 3 Then
        slot = MemberAddr(m.A(Node), mty, LockIt)
        If mProcFailed Then Exit Function
    End If
    If isVar Then
        dv = ArrDesc(slot, aty, where, dmod, dnode)
        If mProcFailed Then Exit Function
    End If
    If Not fixed Then
        ' an array it does not have yet, or another number of dimensions
        z = NewTmp(): Emit z & " = icmp eq ptr " & dv & ", null"
        RaiseIf z, 9
        t = NewTmp(): Emit t & " = load i64, ptr " & dv & ", align 8"
        b = NewTmp(): Emit b & " = icmp ne i64 " & t & ", " & n
        RaiseIf b, 9
    End If
    For k = 0 To n - 1
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & dv & ", i64 " & (56 + 16 * k)
        cnt(k) = NewTmp(): Emit cnt(k) & " = load i64, ptr " & p & ", align 8"
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & dv & ", i64 " & (64 + 16 * k)
        lb = NewTmp(): Emit lb & " = load i64, ptr " & p & ", align 8"
        off(k) = NewTmp(): Emit off(k) & " = sub i64 " & idx(k) & ", " & lb
        ' below the lower bound wraps round to a large unsigned number
        b = NewTmp(): Emit b & " = icmp uge i64 " & off(k) & ", " & cnt(k)
        If k = 0 Then
            bad = b
        Else
            t = NewTmp(): Emit t & " = or i1 " & bad & ", " & b
            bad = t
        End If
    Next
    RaiseIf bad, 9
    ' column-major: the first index changes fastest
    lin = off(n - 1)
    For k = n - 2 To 0 Step -1
        t = NewTmp(): Emit t & " = mul i64 " & lin & ", " & cnt(k)
        lin = NewTmp(): Emit lin & " = add i64 " & t & ", " & off(k)
    Next
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & dv & ", i64 48"
    data = NewTmp(): Emit data & " = load ptr, ptr " & p & ", align 8"
    bo = NewTmp(): Emit bo & " = mul i64 " & lin & ", " & ElemSize(ElemTy)
    addr = NewTmp(): Emit addr & " = getelementptr inbounds i8, ptr " & data & ", i64 " & bo
    If LockIt And isVar Then
        p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & dv & ", i64 16"
        Emit NewTmp() & " = atomicrmw add ptr " & p & ", i64 1 acq_rel, align 8"
        t = NewTempSlot(SK_LOCK)
        Emit "store ptr " & dv & ", ptr " & t & ", align 8"
    End If
    ElemAddr = addr
End Function

' The array variable Node was declared As New: its elements are made at their first use.
Private Function ElemsAsNew(ByVal Node As Long) As Boolean
    Dim ty As Long, w As Long, i As Long, dm As Long, dn As Long
    If Not FindArrayVar(Node, ty, w, i, dm, dn) Then Exit Function
    If w = 0 Then
        ElemsAsNew = mLNew(i)
    ElseIf dn <> 0 Then
        ElemsAsNew = ((c.Module(dm).Flags(dn) And DF_NEW) <> 0)
    End If
End Function

' The value of the element Node (borrowed, like a variable's). An element of an As New array that is
' Nothing is made first (an array other threads may see: by a compare-exchange). The array is locked
' while the object is made, so that its Class_Initialize cannot ReDim or Erase it away (error 10).
Private Function EvalElement(ByVal Node As Long, ByRef Ty As Long) As String
    Dim addr As String, r As String, ty0 As Long, w As Long, i As Long, dm As Long, dn As Long
    Dim asNew As Boolean, lockSlot As String
    asNew = ElemsAsNew(m.A(Node))
    addr = ElemAddr(Node, Ty, asNew)
    If mProcFailed Then Ty = TY_LONG: EvalElement = "0": Exit Function
    If asNew Then
        lockSlot = mTemps(mTempCount - 1)    ' the SK_LOCK temporary ElemAddr made
        If IsObj(Ty) And FindArrayVar(m.A(Node), ty0, w, i, dm, dn) Then
            If w = 0 And Not mLShared(i) Then EnsureNew addr, Ty Else EnsureNewShared addr, Ty
        End If
        FreeSlot lockSlot, SK_LOCK           ' unlocked again (the slot is cleared, so only once)
    End If
    If MayRef(Node) Then addr = ViewOf(addr)
    If IsInline(Ty) Then EvalElement = addr: Exit Function     ' a UDT or String * n element: its address
    r = NewTmp(): Emit r & " = load " & IrType(Ty) & ", ptr " & addr & ", align " & AlignOf(Ty)
    EvalElement = r
End Function

' An array as a value: a variable's descriptor (borrowed; a fixed-size one is made first) or what an
' expression gives (a Function's result, owned by a temporary).
Private Function EvalArray(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim slot As String, where As Long, dmod As Long, dnode As Long
    TempSlot = ""
    If ArrayVarRef(Node, slot, Ty, where, dmod, dnode) Then
        EvalArray = ArrDesc(slot, Ty, where, dmod, dnode)
        Exit Function
    End If
    EvalArray = Eval(Node, Ty, TempSlot)
    If mProcFailed Then Exit Function
    If Not c.IsArrayType(Ty) Then Err1 Node, "an array is needed here (" & AType(Ty) & " is given)"
End Function

' LBound(array[, dimension]) and UBound: a LongLong (vb6-lang "Sizes and positions are LongLong").
' Error 9 for an array it does not have yet or a dimension it does not have.
Private Function EvalBound(ByVal Node As Long, ByVal Upper As Boolean, ByRef Ty As Long) As String
    Dim a As Long, dv As String, aty As Long, ts As String, dimv As String, dty As Long, dts As String
    Dim rs As String, r As String, isVar As Boolean, w As Long, i As Long, dm As Long, dn As Long, s As String
    Dim arr As Long, dmn As Long
    Ty = TY_LONGLONG
    EvalBound = "0"
    a = m.B(Node)
    If a = 0 Then Err1 Node, "LBound and UBound need an array": Exit Function
    If m.NextNode(a) <> 0 Then
        If m.NextNode(m.NextNode(a)) <> 0 Then Err1 Node, "LBound and UBound take an array and a dimension": Exit Function
    End If
    If Upper Then s = "UBound" Else s = "LBound"
    If HasNamedArg(a) Then Err1 Node, s & " takes no named arguments (as VB6)": Exit Function
    arr = Whole(m.A(a))
    If m.NextNode(a) <> 0 Then dmn = m.A(m.NextNode(a))
    If m.Kind(arr) = ND_MISSING Then Err1 Node, "LBound and UBound need an array": Exit Function
    ' an array variable is read after the dimension (which might change it); a call's array comes first
    isVar = FindArrayVar(arr, aty, w, i, dm, dn)
    If Not isVar Then
        If PlaceType(arr, aty) And aty = TY_VARIANT Then
            isVar = True
        Else
            dv = Eval(arr, aty, ts)
            If mProcFailed Then Exit Function
            If Not c.IsArrayType(aty) And aty <> TY_VARIANT Then Err1 arr, "an array is needed here (" & AType(aty) & " is given)": Exit Function
        End If
    End If
    dimv = "1"
    If dmn <> 0 Then
        dimv = Eval(dmn, dty, dts)
        If mProcFailed Then Exit Function
        dimv = Convert(dimv, dty, TY_LONGLONG, Node)
        If mProcFailed Then Exit Function
    End If
    If isVar Then
        If aty = TY_VARIANT Then dv = PlaceAddr(arr, aty, False) Else dv = EvalArray(arr, aty, ts)
        If mProcFailed Then Exit Function
        If MayRef(arr) Then dv = ViewOf(dv)
    End If
    If aty = TY_VARIANT Then
        EvalBound = RuntimeValue("VarBound", "i64 " & PtrToInt(dv) & ", i64 " & dimv & ", i32 " & IIfL(Upper, 1, 0), "i64")
        Exit Function
    End If
    If c.Bare Then EvalBound = BareBound(dv, dimv, Upper): Exit Function
    mTmp = mTmp + 1
    rs = "%res." & mTmp
    mAlloca.AppendLine "  " & rs & " = alloca i64, align 8"
    CheckStatus RuntimeCallRaw("ArrBound", "i64 " & PtrToInt(dv) & ", i64 " & dimv & ", i32 " & IIfL(Upper, 1, 0), rs)
    r = NewTmp(): Emit r & " = load i64, ptr " & rs & ", align 8"
    EvalBound = r
End Function

' a(indices) = value or x.Name = value (a member of a UDT): the value first, then the element or
' member (as VB6 for variables).
Private Sub GenPlaceAssign(ByVal Node As Long)
    Dim target As Long, ety As Long
    Dim v As String, vty As Long, ts As String, addr As String
    target = m.A(Node)
    If Not PlaceType(target, ety) Then NotPlace target: Exit Sub
    If IsObj(ety) Then
        ' an object element = value: its default member, as for an object variable
        GenDefaultLet target, m.B(Node)
        Exit Sub
    End If
    If c.IsUdtType(ety) Then GenUdtAssign target, m.B(Node), ety: Exit Sub
    If ety = TY_VARIANT Then
        v = Eval(m.B(Node), vty, ts)
        If mProcFailed Then Exit Sub
        v = LetVariant(v, vty, ts, m.B(Node))
        If mProcFailed Then Exit Sub
        addr = PlaceAddr(target, ety, False)
        If mProcFailed Then Exit Sub
        CheckStatus RuntimeCallRaw(IIfS(MayRef(target), "VarRefMove", "VarMove"), "i64 " & PtrToInt(addr) & ", i64 " & PtrToInt(v), "")
        Exit Sub
    End If
    ' the value is made ready (converted, a String owned) before the element's address is taken: a
    ' conversion may run code of the program (a default member) that changes the array
    v = Eval(m.B(Node), vty, ts)
    If mProcFailed Then Exit Sub
    Dim hold As String, old As String
    If ety = TY_STRING Or c.IsFixStr(ety) Then
        v = OwnedString(v, vty, ts, m.B(Node))
        If mProcFailed Then Exit Sub
        hold = NewTempSlot()      ' freed with the statement if the element cannot be reached
        Emit "store ptr " & v & ", ptr " & hold & ", align 8"
    Else
        v = Convert(v, vty, ety, m.B(Node))
        If mProcFailed Then Exit Sub
    End If
    addr = PlaceAddr(target, ety, False)
    If mProcFailed Then Exit Sub
    If c.IsFixStr(ety) Then
        StoreFixed v, TY_STRING, hold, addr, ety, m.B(Node), 0     ' the value stays in hold until the statement ends
    ElseIf ety = TY_STRING Then
        old = NewTmp()
        Emit old & " = load ptr, ptr " & addr & ", align 8"
        Emit "store ptr " & v & ", ptr " & addr & ", align 8"
        Emit "store ptr null, ptr " & hold & ", align 8"
        RuntimeCallNoCheck "StrFree", "i64 " & PtrToInt(old)
    Else
        Emit "store " & IrType(ety) & " " & v & ", ptr " & addr & ", align " & AlignOf(ety)
    End If
End Sub

' a = b for whole arrays: b is copied (a variable's) or moved in (a Function's result).
Private Sub GenArrayAssign(ByVal Node As Long)
    Dim target As Long, slot As String, aty As Long, w As Long, dm As Long, dn As Long, v As String, vty As Long, ts As String
    Dim src As Long, t As String
    target = Whole(m.A(Node))
    src = Whole(m.B(Node))
    If IsUdtMember(target) Then
        If Not PlaceType(target, aty) Then NotPlace target: Exit Sub
    End If
    If Not FindArrayVar(target, aty, w, dm, dm, dn) Then Exit Sub
    If FindArrayVar(src, vty, w, dm, dm, dn) Then v = EvalArray(src, vty, ts) Else v = Eval(src, vty, ts)
    If mProcFailed Then Exit Sub
    If vty = TY_VARIANT Then
        ' the array a Variant holds, which must be of the target's type (Bytes come from text too)
        w = c.VariantWord(aty)
        If w < 0 Then Err1 Node, "a Variant cannot hold " & AType(aty): Exit Sub
        t = NewTempSlot(SK_ARRAY)
        CheckStatus RuntimeCallRaw("VarToArray", "i64 " & PtrToInt(v) & ", i32 " & (w - 8192) & ", i64 " & ElemInfo(c.ElemType(aty)) & _
            ", i32 " & IIfL(ts <> "", 1, 0), t)
        v = NewTmp(): Emit v & " = load ptr, ptr " & t & ", align 8"
        ts = t: vty = aty
    ElseIf vty = TY_STRING And aty = c.ArrayOf(TY_BYTE) Then
        t = NewTempSlot(SK_ARRAY)
        CheckStatus RuntimeCallRaw("BytesFromStr", "i64 " & PtrToInt(v), t)
        v = NewTmp(): Emit v & " = load ptr, ptr " & t & ", align 8"
        ts = t: vty = aty
    ElseIf Not c.IsArrayType(vty) Then
        Err1 src, "an array is needed here (" & AType(vty) & " is given)"
        Exit Sub
    End If
    If ts = "" And MayCall(target) Then
        ' working out the target (a member of an element: its indices) might change the borrowed array
        ts = NewTempSlot(SK_ARRAY)
        CheckStatus RuntimeCallRaw("ArrCopy", "i64 " & PtrToInt(v), ts)
        v = NewTmp(): Emit v & " = load ptr, ptr " & ts & ", align 8"
    End If
    If Not ArrayVarRef(target, slot, aty, w, dm, dn) Then Exit Sub
    If IsFixedDecl(dm, dn) Then Err1 Node, "a fixed-size array cannot be assigned to": Exit Sub
    If vty <> aty Then Err1 Node, "type mismatch: " & AType(vty) & " cannot be assigned to " & AType(aty): Exit Sub
    CheckStatus RuntimeCallRaw("ArrAssign", "i64 " & PtrToInt(slot) & ", i64 " & PtrToInt(v) & ", i32 " & IIfL(ts <> "", 1, 0), "")
    If ts <> "" Then Emit "store ptr null, ptr " & ts & ", align 8"
End Sub

' ReDim [Preserve] a(bounds) [As Type]. A name declared nowhere becomes a local dynamic array (as VB6).
Private Sub GenRedim(ByVal Node As Long)
    Dim target As Long, slot As String, aty As Long, w As Long, dm As Long, dn As Long, ety As Long
    Dim buf As String, dims As Long, amb As Boolean, vi As Long, declared As Boolean
    target = m.A(Node)
    If IsParams(target) Then Err1 Node, "a ParamArray cannot be ReDim'd (as VB6)": Exit Sub
    declared = FindArrayVar(target, aty, w, vi, dm, dn)
    If Not declared Then
        If PlaceType(target, ety) And ety = TY_VARIANT Then GenVariantRedim Node, target: Exit Sub
        If m.Kind(target) <> ND_NAME Then Err1 Node, "ReDim needs an array variable": Exit Sub
        declared = FindLocal(m.Text(target)) >= 0 Or OwnField(m.Text(target)) >= 0 Or c.FindVar(m.Text(target), mIdx, amb) >= 0
        ' (a procedure of the program is hidden by the new array, as VB6)
        If Not declared Then declared = c.FindProc(m.Text(target), mIdx, amb) >= 0 And Not c.CallsOwn(m.Text(target), mIdx)
        If declared Then
            Err1 Node, m.Text(target) & " is not an array"
            Exit Sub
        End If
        If m.TypeId(Node) = TY_NONE Then
            aty = c.ArrayOf(m.DefaultType(m.Text(target)))
        Else
            aty = c.ArrayOf(m.TypeId(Node))
        End If
        slot = LocalSlot(m.Text(target))
        Dim li As Long
        li = AddLocal(m.Text(target), aty, slot, True, 0)
        mLNew(li) = ((m.Flags(Node) And 2) <> 0)
        mAlloca.AppendLine "  " & slot & " = alloca ptr, align 8"
        mInit.AppendLine "  store ptr null, ptr " & slot & ", align 8"
        dm = mIdx: dn = 0: w = 0
    ElseIf (m.Flags(Node) And 2) <> 0 Then
        If Not ElemsAsNew(target) Then Err1 Node, "As New belongs in the declaration of " & m.Text(target): Exit Sub
    End If
    If IsFixedDecl(dm, dn) Then Err1 Node, "the fixed-size array " & m.Text(target) & " cannot be ReDim'd": Exit Sub
    ety = c.ElemType(aty)
    If m.TypeId(Node) <> TY_NONE And m.TypeId(Node) <> ety Then
        Err1 Node, "ReDim cannot change the type of " & m.Text(target) & " (" & AType(aty) & ")"
        Exit Sub
    End If
    buf = BoundsBuffer(m, m.B(Node), False, dims)
    If mProcFailed Then Exit Sub
    ' the array's place is worked out after the bounds (they may call, and a member's element can move)
    If declared Then
        If Not ArrayVarRef(target, slot, aty, w, dm, dn, True) Then Exit Sub
    End If
    CheckStatus RuntimeCallRaw("ArrRedim", "i64 " & PtrToInt(slot) & ", i32 " & IIfL((m.Flags(Node) And 1) <> 0, 1, 0) & _
        ", i64 " & dims & ", i64 " & ElemSize(ety) & ", i64 " & ElemKind(ety) & ", i64 " & ElemInfo(ety) & ", i64 " & buf, "")
End Sub

' ReDim [Preserve] v(bounds) [As type] of a Variant: a new array in it (without As of Variants, or of the type the array
' in it has).
Private Sub GenVariantRedim(ByVal Node As Long, ByVal Target As Long)
    Dim buf As String, dims As Long, addr As String, ty As Long, w As Long, info As String
    ty = m.TypeId(Node)
    If (m.Flags(Node) And 2) <> 0 Then Err1 Node, "an array in a Variant cannot be As New": Exit Sub
    info = "0"
    If ty <> TY_NONE Then
        If ty = TY_VARIANT Then w = 12 Else w = c.VariantWord(ty)
        If w < 0 Then Err1 Node, "a Variant cannot hold " & AType(c.ArrayOf(ty)): Exit Sub
        info = ElemInfo(ty)
    End If
    buf = BoundsBuffer(m, m.B(Node), False, dims)
    If mProcFailed Then Exit Sub
    addr = PlaceAddr(Target, ty, True)
    If mProcFailed Then Exit Sub
    CheckStatus RuntimeCallRaw("VarRedim", "i64 " & PtrToInt(addr) & ", i32 " & IIfL((m.Flags(Node) And 1) <> 0, 1, 0) & ", i32 " & w & _
        ", i64 " & info & ", i64 " & dims & ", i64 " & buf, "")
End Sub

' Erase a, b ...: a fixed-size array is cleared, a dynamic one freed. (A fixed-size array not made yet
' is already as clear as it can be.)
Private Sub GenErase(ByVal Node As Long)
    Dim a As Long, slot As String, aty As Long, w As Long, dm As Long, dn As Long
    a = m.A(Node)
    Do While a <> 0
        If IsParams(m.A(a)) Then Err1 m.A(a), "a ParamArray cannot be erased (as VB6; its elements can)": Exit Sub
        If PlaceType(m.A(a), aty) And aty = TY_VARIANT Then
            slot = PlaceAddr(m.A(a), aty, True)
            If mProcFailed Then Exit Sub
            CheckStatus RuntimeCallRaw("VarErase", "i64 " & PtrToInt(slot), "")
            GoTo NextOne
        End If
        ' a member of an element: its arrays stay locked while the elements go (a Class_Terminate that
        ' ReDims them gets error 10, not a pointer into freed memory; found by review, 2026-12-26)
        If Not ArrayVarRef(m.A(a), slot, aty, w, dm, dn, True) Then Err1 m.A(a), "Erase needs an array variable": Exit Sub
        If c.Bare Then BareErase slot Else CheckStatus RuntimeCallRaw("ArrErase", "i64 " & PtrToInt(slot), "")
NextOne:
        a = m.NextNode(a)
    Loop
End Sub

' ================================================================ user-defined types: members
' compiler/DESIGN.md "User-defined types". u.x, a(i).x and F().x are address arithmetic on the UDT's
' storage; a member's value is read and written there like a variable's.

' The type of the expression Node, told without making code (TY_NONE when it cannot be told so): a
' variable, a constant, a Function called by name, Module.Name, a member of a UDT or of an object, an
' element, a call.
Private Function TypeOfNode(ByVal Node As Long) As Long
    Dim mi As Long, i As Long, ty As Long, u As Long, k As Long, prob As String
    Node = Whole(Node)
    Select Case m.Kind(Node)
    Case ND_ADDRESSOF, ND_ITEMS
        TypeOfNode = TY_LONGLONG
    Case ND_NAME
        TypeOfNode = StaticType(Node)
    Case ND_WITHREF
        TypeOfNode = WithType(Node)
    Case ND_MEMBER
        i = EnumConst(Node, prob)
        If i >= 0 Then TypeOfNode = TY_LONG: Exit Function
        If prob <> "" Then Exit Function
        mi = ModuleOfRef(m.A(Node))
        If mi >= 0 Then
            i = c.FindVarQualified(mi, m.Text(Node), mIdx)
            If i >= 0 Then TypeOfNode = c.Module(mi).TypeId(c.VarNode(i)): Exit Function
            i = NamedProc(c.FindProcQualified(mi, m.Text(Node), mIdx), Node)
            If i >= 0 Then TypeOfNode = ProcResultType(i)
            Exit Function
        End If
        ty = TypeOfNode(m.A(Node))
        If c.IsUdtType(ty) Then
            u = ty - TY_UDT
            k = c.FindUdtMember(u, m.Text(Node))
            If k >= 0 Then TypeOfNode = c.Module(c.UdtModule(u)).TypeId(c.UdtMemberNode(u, k))
        ElseIf c.IsClassType(ty) Then
            TypeOfNode = MemberResultType(ty - TY_CLASS, m.Text(Node))
        ElseIf ty = TY_VARIANT Then
            TypeOfNode = TY_VARIANT
        End If
    Case ND_INDEX
        If IsVariantIndex(Node) Then
            TypeOfNode = TY_VARIANT
        ElseIf IsElementRef(Node, True) Then
            TypeOfNode = c.ElemType(TypeOfNode(m.A(Node)))
        ElseIf m.B(Node) <> 0 And IndexesResult(m.A(Node), ty) Then
            If c.IsArrayType(ty) Then TypeOfNode = c.ElemType(ty)
        ElseIf m.Kind(m.A(Node)) = ND_INDEX Then
            ' F()(1): an element of the array a call gives
            ty = TypeOfNode(m.A(Node))
            If c.IsArrayType(ty) Then TypeOfNode = c.ElemType(ty)
        Else
            ' a call with arguments: the type of the callee is its result's
            TypeOfNode = TypeOfNode(m.A(Node))
        End If
    End Select
End Function

' The type a procedure gives (TY_NONE for a Sub).
Private Function ProcResultType(ByVal Pi As Long) As Long
    Dim pm As SourceModule
    Set pm = c.Module(c.ProcModule(Pi))
    If (pm.Flags(c.ProcNode(Pi)) And PF_FUNCTION) <> 0 Then ProcResultType = pm.TypeId(c.ProcNode(Pi))
End Function

' The type member Name of class K gives when read (TY_NONE when it gives none).
Private Function MemberResultType(ByVal K As Long, ByVal Name As String) As Long
    Dim j As Long, pi As Long
    If K = c.ObjectClass Then MemberResultType = TY_VARIANT: Exit Function
    K = MemberOwner(K, Name)
    j = MemberSlot(K, Name, PK_GET)
    If j < 0 Then j = MemberSlot(K, Name, PK_PLAIN)
    If j < 0 Then If IsOpen(K) Then MemberResultType = TY_VARIANT: Exit Function
    If j >= 0 Then
        If c.SlotProc(K, j) >= 0 Then
            MemberResultType = ProcResultType(c.SlotProc(K, j))
        Else
            MemberResultType = c.Module(K).TypeId(c.FieldNode(K, c.SlotField(K, j)))
        End If
        Exit Function
    End If
    pi = c.FindProcKind(Name, K, PK_GET)
    If pi < 0 Then pi = c.FindProcKind(Name, K, PK_PLAIN)
    If pi >= 0 Then MemberResultType = ProcResultType(pi)
End Function

' Node is x.Name where x is a user-defined type (a variable, a member, an element, a call's result).
Private Function IsUdtMember(ByVal Node As Long) As Boolean
    If m.Kind(Node) <> ND_MEMBER Then Exit Function
    If ModuleOfRef(m.A(Node)) >= 0 Then Exit Function
    IsUdtMember = c.IsUdtType(TypeOfNode(m.A(Node)))
End Function

' Node is storage (no code is made): a variable that is not a constant, a member of a UDT that is such
' storage, or an element of an array that is. A call's result is not. Ty: its type.
Private Function PlaceType(ByVal Node As Long, ByRef Ty As Long) As Boolean
    Dim t As Long
    Select Case m.Kind(Node)
    Case ND_WITHREF
        ' a With on a Type is its storage (the variable's, or the With's own copy of a value)
        Ty = WithType(Node)
        PlaceType = c.IsUdtType(Ty)
    Case ND_NAME
        If IsPlainVariable(Node) Then Ty = StaticType(Node): PlaceType = True
    Case ND_MEMBER
        If IsUdtMember(Node) Then
            If PlaceType(m.A(Node), t) Then
                Ty = TypeOfNode(Node)
                PlaceType = (Ty <> TY_NONE)
            End If
        ElseIf IsPlainVariable(Node) Then
            Ty = TypeOfNode(Node): PlaceType = True
        End If
    Case ND_INDEX
        If IsVariantIndex(Node) Then
            ' (its address shows the element: GenVariantStore stores into one)
            If PlaceType(m.A(Node), t) Then Ty = TY_VARIANT: PlaceType = True
        ElseIf IsElementRef(Node, True) Then
            If PlaceType(m.A(Node), t) Then Ty = c.ElemType(t): PlaceType = True
        End If
    End Select
End Function

' Node is not storage (PlaceType): the error for it. A member its Type does not have is named first.
Private Sub NotPlace(ByVal Node As Long)
    If Not BadMember(Node) Then Err1 Node, "this cannot be assigned to (it is part of a value a call gives)"
End Sub

' The first member in the chain Node (x.a(i).b ...) that its Type does not have is reported; False when
' there is none.
Private Function BadMember(ByVal Node As Long) As Boolean
    Dim u As Long
    Select Case m.Kind(Node)
    Case ND_MEMBER
        If BadMember(m.A(Node)) Then BadMember = True: Exit Function
        If IsUdtMember(Node) Then
            u = TypeOfNode(m.A(Node)) - TY_UDT
            If c.FindUdtMember(u, m.Text(Node)) < 0 Then
                Err1 Node, "the Type " & c.UdtName(u) & " has no member " & m.Text(Node)
                BadMember = True
            End If
        End If
    Case ND_INDEX
        BadMember = BadMember(m.A(Node))
    End Select
End Function

' The address of the storage Node denotes (PlaceType) and its type. LockIt: every array an element of
' the chain is taken from stays locked until the statement ends (an address handed to a callee).
Private Function PlaceAddr(ByVal Node As Long, ByRef Ty As Long, ByVal LockIt As Boolean) As String
    Dim slot As String
    If m.Kind(Node) = ND_WITHREF Then PlaceAddr = WithValue(Node, Ty): Exit Function
    If IsVariantIndex(Node) Then PlaceAddr = VariantElem(Node, LockIt): Ty = TY_VARIANT: Exit Function
    If m.Kind(Node) = ND_INDEX Then PlaceAddr = ElemAddr(Node, Ty, LockIt): Exit Function
    If IsUdtMember(Node) Then PlaceAddr = MemberAddr(Node, Ty, LockIt): Exit Function
    If LValueOf(Node, slot, Ty) Then PlaceAddr = slot
End Function

' The address of the member Node (x.Name, IsUdtMember) and its type. x is worked out first: its storage
' when it is a place, else (a call) its temporary.
Private Function MemberAddr(ByVal Node As Long, ByRef Ty As Long, ByVal LockIt As Boolean) As String
    Dim u As Long, k As Long, base As String, bty As Long, ts As String, p As String
    u = TypeOfNode(m.A(Node)) - TY_UDT
    k = c.FindUdtMember(u, m.Text(Node))
    If k < 0 Then Err1 Node, "the Type " & c.UdtName(u) & " has no member " & m.Text(Node): Ty = TY_LONG: Exit Function
    If PlaceType(m.A(Node), bty) Then
        base = PlaceAddr(m.A(Node), bty, LockIt)
    Else
        base = Eval(m.A(Node), bty, ts)
    End If
    If mProcFailed Then Ty = TY_LONG: Exit Function
    Ty = c.Module(c.UdtModule(u)).TypeId(c.UdtMemberNode(u, k))
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & base & ", i64 " & c.UdtMemberOffset(u, k)
    MemberAddr = p
End Function

' The value of the member Node: a UDT's address (borrowed), else what is stored there (a String or an
' object borrowed, like a variable's). A whole array member is read by EvalArray.
Private Function EvalMember(ByVal Node As Long, ByRef Ty As Long) As String
    Dim addr As String, r As String
    addr = MemberAddr(Node, Ty, False)
    If mProcFailed Then Ty = TY_LONG: EvalMember = "0": Exit Function
    If IsInline(Ty) Then EvalMember = addr: Exit Function
    r = NewTmp(): Emit r & " = load " & IrType(Ty) & ", ptr " & addr & ", align " & AlignOf(Ty)
    EvalMember = r
End Function

' Target = value for a user-defined type Ty: the value (a UDT of the same Type) first, then the target's
' storage; a temporary is moved in, anything else copied deeply (a copy that fails changes nothing).
Private Sub GenUdtAssign(ByVal Target As Long, ByVal ValueNode As Long, ByVal Ty As Long)
    Dim v As String, vty As Long, ts As String, dest As String, t2 As Long
    v = Eval(ValueNode, vty, ts)
    If mProcFailed Then Exit Sub
    If vty = TY_VARIANT Then
        ' the Type a Variant holds, which must be this one
        If ts = "" And MayCall(Target) Then ts = HoldVariant(v, vty, "", ValueNode): v = ts
        v = TypeInVariant(v, Ty): vty = Ty
    End If
    If vty <> Ty Then Err1 ValueNode, "type mismatch: " & AType(vty) & " cannot be assigned to " & AType(Ty): Exit Sub
    If Not PlaceType(Target, t2) Then Err1 Target, "this cannot be assigned to (it is not a variable)": Exit Sub
    ' a borrowed value that working out the target could change is copied first
    Stabilize v, vty, ts, ValueNode, Target
    If mProcFailed Then Exit Sub
    dest = PlaceAddr(Target, t2, False)
    If mProcFailed Then Exit Sub
    If ts <> "" Then
        UdtInto "UdtMove", dest, v, Ty
    Else
        UdtInto "UdtAssign", dest, v, Ty
    End If
End Sub

' The address of the user-defined type Ty that the Variant at V holds (error 13 for anything else).
Private Function TypeInVariant(ByVal V As String, ByVal Ty As Long) As String
    TypeInVariant = RuntimeValue("VarTypeAt", "i64 " & PtrToInt(V) & ", i64 " & UdtInfoInt(Ty - TY_UDT), "ptr")
End Function

' LSet target = value and RSet target = value. On a String (10-strings.md) the target keeps its length:
' the value is written at its start (LSet) or end (RSet), cut to fit, the rest filled with spaces. LSet
' between Types (01-language.md) copies the bytes the smaller of the two has; a Type that holds a String,
' an object or a dynamic array is refused, as a byte copy of it would give one buffer two owners.
Private Sub GenLSet(ByVal Node As Long)
    Dim target As Long, tty As Long, v As String, vty As Long, ts As String, dest As String, isR As Boolean
    Dim n As Long, word As String
    target = m.A(Node)
    isR = (m.Flags(Node) And 1) <> 0
    If isR Then word = "RSet" Else word = "LSet"
    If Not PlaceType(target, tty) Then Err1 target, word & " needs a variable": Exit Sub
    If c.IsFixStr(tty) Then
        v = Eval(m.B(Node), vty, ts)
        If mProcFailed Then Exit Sub
        v = ToStringValue(v, vty, ts, m.B(Node))
        Stabilize v, TY_STRING, ts, m.B(Node), target
        If mProcFailed Then Exit Sub
        dest = PlaceAddr(target, tty, True)
        If mProcFailed Then Exit Sub
        StoreFixed v, TY_STRING, ts, dest, tty, m.B(Node), IIfL(isR, 1, 0)
    ElseIf tty = TY_STRING Or tty = TY_VARIANT Then
        If ChangesCopy(target) Then Exit Sub
        v = Eval(m.B(Node), vty, ts)
        If mProcFailed Then Exit Sub
        v = ToStringValue(v, vty, ts, m.B(Node))
        Stabilize v, TY_STRING, ts, m.B(Node), target
        If mProcFailed Then Exit Sub
        If tty = TY_VARIANT Then dest = RefArg(target, vty) Else dest = PlaceAddr(target, tty, True)
        If mProcFailed Then Exit Sub
        CheckStatus RuntimeCallRaw(IIfS(tty = TY_VARIANT, "VarPadSet", "StrPadSet"), "i64 " & PtrToInt(dest) & ", i64 " & PtrToInt(v) & ", i32 " & IIfL(isR, 1, 0), "")
    ElseIf c.IsUdtType(tty) Then
        If isR Then Err1 Node, "RSet works on Strings only": Exit Sub
        v = Eval(m.B(Node), vty, ts)
        If mProcFailed Then Exit Sub
        If Not c.IsUdtType(vty) Then Err1 m.B(Node), "LSet copies a user-defined type only from another one (" & AType(vty) & " is given)": Exit Sub
        If c.UdtHolds(tty - TY_UDT, 3) Or c.UdtHolds(vty - TY_UDT, 3) Then
            Err1 Node, "LSet cannot copy a Type that holds a String, an object or a dynamic array"
            Exit Sub
        End If
        dest = PlaceAddr(target, tty, False)
        If mProcFailed Then Exit Sub
        n = c.UdtSize(tty - TY_UDT)
        If c.UdtSize(vty - TY_UDT) < n Then n = c.UdtSize(vty - TY_UDT)
        NeedIntrinsic "memmove"
        Emit "call void @llvm.memmove.p0.p0.i64(ptr " & dest & ", ptr " & v & ", i64 " & n & ", i1 false)"
    Else
        Err1 target, word & " needs a String or user-defined type variable (" & AType(tty) & " is given)"
    End If
End Sub

' A copy of the UDT value V (type Ty) in a new temporary of the statement.
Private Function UdtTempCopy(ByVal V As String, ByVal Ty As Long) As String
    Dim t As String
    t = NewTempSlot(SK_UDT + (Ty - TY_UDT))
    UdtInto "UdtAssign", t, V, Ty
    UdtTempCopy = t
End Function

' ================================================================ expressions

' The type character of the name Node (or of the name before its parentheses) is the one of its type Ty.
Private Sub CheckSuffix(ByVal Node As Long, ByVal Ty As Long)
    Dim t As Long
    If mProcFailed Or Ty = TY_NONE Then Exit Sub
    If m.Kind(Node) = ND_INDEX Then Node = m.A(Node)
    If m.Kind(Node) <> ND_NAME And m.Kind(Node) <> ND_MEMBER Then Exit Sub
    t = m.TypeId(Node)
    If t = TY_NONE Or t = TY_UNRESOLVED Then Exit Sub
    If c.IsArrayType(Ty) Then Ty = c.ElemType(Ty)
    If c.IsFixStr(Ty) Then Ty = TY_STRING
    If t <> Ty Then Err1 Node, m.Text(Node) & " is of type " & TypeName2(Ty) & ", but its type character here means " & TypeName2(t)
End Sub

' Works out an expression. Returns its operand and type; TempSlot is set when the value is a String
' temporary of the statement (held in that slot until the statement ends or the value is moved).
Private Function Eval(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    TempSlot = ""
    Node = Whole(Node)
    ' after the procedure's first error nothing more is made (its code is dropped): a plain 0, so that no
    ' fallback can loop (an array variable's slot is refused then, and EvalArray falls back to Eval)
    If mProcFailed Then Ty = TY_LONG: Eval = "0": Exit Function
    Select Case m.Kind(Node)
    Case ND_NUM
        If m.TypeId(Node) <> TY_NONE Then
            Ty = m.TypeId(Node)
            Eval = NumOperand(m.Text(Node), Ty)
            If Ty = TY_CURRENCY Then
                ' (x - 922337203685477.5808@: only after a sign the Parser lets it through)
                If Not FitsSigned(m.Text(Node), 64) Then Err1 Node, "the number is too large for a Currency"
            End If
        Else
            Eval = NumLiteral(m.Text(Node), m.Text2(Node), Ty, Node)
        End If
    Case ND_STR
        Ty = TY_STRING
        Eval = StringConst(m.Text(Node))
    Case ND_BOOL
        Ty = TY_BOOLEAN
        If m.Flags(Node) = 1 Then Eval = "-1" Else Eval = "0"
    Case ND_NAME, ND_MEMBER
        Eval = EvalName(Node, Ty, TempSlot)
        If m.TypeId(Node) <> TY_NONE Then CheckSuffix Node, Ty
    Case ND_INDEX
        Eval = EvalIndex(Node, Ty, TempSlot)
        If m.TypeId(m.A(Node)) <> TY_NONE Then CheckSuffix Node, Ty
    Case ND_UNARY
        Eval = EvalUnary(Node, Ty, TempSlot)
    Case ND_BINARY
        Eval = EvalBinary(Node, Ty, TempSlot)
    Case ND_NEW
        Eval = EvalNew(Node, Ty, TempSlot)
    Case ND_CALLNEW
        Eval = GenCallNew(Node, Ty, TempSlot)
    Case ND_NOTHING
        Ty = TY_NOTHING
        Eval = "null"
    Case ND_TYPEOF
        Eval = EvalTypeOf(Node, Ty)
    Case ND_ADDRESSOF
        Eval = EvalAddressOf(Node, Ty)
    Case ND_ITEMS
        Ty = TY_LONGLONG
        Eval = EvalItems(Node)
    Case ND_WITHREF
        Eval = WithValue(Node, Ty)
    Case ND_MISSING
        Err1 Node, "an argument cannot be left out here"
        Ty = TY_LONG
        Eval = "0"
    Case ND_BYVAL
        Err1 Node, "ByVal before an argument is for procedures declared with Declare"
        Ty = TY_LONG
        Eval = "0"
    Case ND_NAMEDARG
        Err1 Node, "a named argument (" & m.Text(Node) & ":=) cannot be used here"
        Ty = TY_LONG
        Eval = "0"
    Case Else
        Err1 Node, "this expression is not supported yet"
        Ty = TY_LONG
        Eval = "0"
    End Select
    ' a fixed-length String's value is an ordinary String (a temporary)
    If c.IsFixStr(Ty) And Not mProcFailed Then Eval = FixedValue(Eval, Ty, TempSlot)
End Function

' The String a String * n (its characters at Addr, type Ty) holds, as a temporary; Ty becomes String.
Private Function FixedValue(ByVal Addr As String, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim t As String, r As String
    t = NewTempSlot()
    CheckStatus RuntimeCallRaw("StrFromFixed", "i64 " & PtrToInt(Addr) & ", i64 " & c.FixLen(Ty), t)
    r = NewTmp(): Emit r & " = load ptr, ptr " & t & ", align 8"
    TempSlot = t
    Ty = TY_STRING
    FixedValue = r
End Function

' Writes the value V into the String * n at Addr (type Ty): its start (AtRight 0, as an assignment and
' LSet) or its end (RSet), cut to fit, the rest filled with spaces.
Private Sub StoreFixed(ByVal V As String, ByVal VTy As Long, ByVal TempSlot As String, ByVal Addr As String, _
    ByVal Ty As Long, ByVal Node As Long, ByVal AtRight As Long)
    V = ToStringValue(V, VTy, TempSlot, Node)
    If mProcFailed Then Exit Sub
    CheckStatus RuntimeCallRaw("StrFixSet", "i64 " & PtrToInt(Addr) & ", i64 " & c.FixLen(Ty) & ", i64 " & PtrToInt(V) & _
        ", i32 " & AtRight, "")
End Sub

Private Function NumLiteral(ByVal Digits As String, ByVal Suffix As String, ByRef Ty As Long, ByVal Node As Long) As String
    Select Case Suffix
    Case "%": Ty = TY_INTEGER
    Case "&": Ty = TY_LONG
    Case "^": Ty = TY_LONGLONG
    Case Else
        If FitsSigned(Digits, 16) Then
            Ty = TY_INTEGER
        ElseIf FitsSigned(Digits, 32) Then
            Ty = TY_LONG
        ElseIf FitsSigned(Digits, 64) Then
            Ty = TY_LONGLONG
        Else
            ' 2^63 without a minus (Parser.ReadFloat makes the larger ones)
            Dim fb As String
            If SfFromWhole(Digits, False, fb) <> 0 Then Err1 Node, "the number " & Digits & " is too large"
            Ty = TY_DOUBLE
            NumLiteral = NumOperand(fb, Ty)
            Exit Function
        End If
    End Select
    Dim bits As Long
    Select Case Ty
    Case TY_INTEGER: bits = 16
    Case TY_LONG: bits = 32
    Case Else: bits = 64
    End Select
    If Not FitsSigned(Digits, bits) Then Err1 Node, "the number " & Digits & " is too large for its type"
    NumLiteral = Digits
End Function

Private Function EvalName(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim i As Long, amb As Boolean, slot As String, v As String, mi As Long, prob As String
    Dim aw As Long, ai As Long, adm As Long, adn As Long
    If m.Kind(Node) = ND_NAME Then
        If LCase$(m.Text(Node)) = "null" Or LCase$(m.Text(Node)) = "empty" Then
            Ty = TY_VARIANT
            TempSlot = NewVariant(IIfL(LCase$(m.Text(Node)) = "null", 1, 0), "0")
            EvalName = TempSlot
            Exit Function
        End If
    End If
    ' a whole array (borrowed)
    If FindArrayVar(Node, Ty, aw, ai, adm, adn) Then EvalName = EvalArray(Node, Ty, TempSlot): Exit Function
    If m.Kind(Node) = ND_NAME Then
        i = FindLocal(m.Text(Node))
        If i >= 0 Then
            If mLConst(i) <> 0 Then
                EvalName = ConstOperand(m, mLConst(i), Ty)
                Exit Function
            End If
            Ty = mLType(i)
            EvalName = LoadLocal(i)
            Exit Function
        End If
        If m.IsClass Then
            If LCase$(m.Text(Node)) = "me" Then
                Ty = TypeOfMe(Node)
                EvalName = "%me"
                Exit Function
            End If
            i = OwnField(m.Text(Node))
            If i >= 0 Then
                Ty = FieldType(i)
                slot = FieldAddr(i)
                If IsInline(Ty) Then EvalName = slot: Exit Function       ' its storage's address
                If (m.Flags(c.FieldNode(mIdx, i)) And DF_NEW) <> 0 Then EnsureNewShared slot, Ty
                v = NewTmp()
                Emit v & " = load " & IrType(Ty) & ", ptr " & slot & ", align 8"
                EvalName = v
                Exit Function
            End If
        End If
        If m.IsLibrary Then
            Select Case LCase$(m.Text(Node))
            Case "threadblock"
                Ty = TY_LONGLONG
                EvalName = PtrToInt("%tb")
                Exit Function
            Case Else
                If Left$(LCase$(m.Text(Node)), 7) = "project" Then
                    v = ProjectValue(LCase$(m.Text(Node)), Ty)
                    If v <> "" Then EvalName = v: Exit Function
                End If
            End Select
        End If
        If m.FirstMade > 0 And LCase$(m.Text(Node)) = "@mdiform" Then
            ' (a child without an MDI form gets error 366 when it is loaded)
            i = c.MdiForm
            If i >= 0 Then EvalName = ModuleVarValue(i, Ty) Else Ty = TY_NOTHING: EvalName = "null"
            Exit Function
        End If
        i = c.FindVar(m.Text(Node), mIdx, amb)
        If amb Then Err1 Node, "the name " & m.Text(Node) & " is in more than one module; give the module name": Exit Function
        If i >= 0 Then
            EvalName = ModuleVarValue(i, Ty)
            Exit Function
        End If
        i = c.FindProc(m.Text(Node), mIdx, amb)
        If amb Then Err1 Node, "the name " & m.Text(Node) & " is in more than one module; give the module name": Exit Function
        If i >= 0 Then
            If IsArrayFn(i) Then Err1 Node, "Array needs parentheses (as VB6)": Ty = TY_LONG: EvalName = "0": Exit Function
            If IsTimer(i) Then Ty = TY_DOUBLE: EvalName = RuntimeValue("TimerValue", "", "double"): Exit Function
            EvalName = GenCall(NamedProc(i, Node), 0, Node, Ty, TempSlot, True)
            Exit Function
        End If
        If LCase$(c.PlainName(m.Text(Node))) = "vbnullstring" Then
            Ty = TY_STRING
            EvalName = "null"
            Exit Function
        End If
        Dim preset As String
        If PredefinedConst(m.Text(Node), preset, Ty) Then
            If Ty = TY_STRING Then EvalName = StringConst(preset) Else EvalName = preset
            Exit Function
        End If
        If c.FindEnum(m.Text(Node), mIdx, amb) >= 0 Then
            Err1 Node, m.Text(Node) & " is an Enum, not a value (one of its members is: " & m.Text(Node) & ".Member)"
            Ty = TY_LONG: EvalName = "0"
            Exit Function
        End If
        If c.HasProc(m.Text(Node), mIdx) Then Err1 Node, "the property " & m.Text(Node) & " of this module has no Property Get" Else Err1 Node, "unknown name " & m.Text(Node)
        Ty = TY_LONG
        EvalName = "0"
        Exit Function
    End If
    ' Enum.Member, Module.Enum.Member
    i = EnumConst(Node, prob)
    If i >= 0 Then EvalName = ModuleVarValue(i, Ty): Exit Function
    If prob <> "" Then Err1 Node, prob: Ty = TY_LONG: EvalName = "0": Exit Function
    ' Module.Name
    mi = ModuleOfRef(m.A(Node))
    If mi >= 0 Then
        i = c.FindVarQualified(mi, m.Text(Node), mIdx)
        If i >= 0 Then EvalName = ModuleVarValue(i, Ty): Exit Function
        i = c.FindProcQualified(mi, m.Text(Node), mIdx)
        If i >= 0 Then
            If IsTimer(i) Then Ty = TY_DOUBLE: EvalName = RuntimeValue("TimerValue", "", "double"): Exit Function
            EvalName = GenCall(NamedProc(i, Node), 0, Node, Ty, TempSlot, True)
            Exit Function
        End If
        Err1 Node, m.Text(m.A(Node)) & " has no " & m.Text(Node)
        Ty = TY_LONG: EvalName = "0"
        Exit Function
    End If
    ' x.Name of a user-defined type
    If IsUdtMember(Node) Then EvalName = EvalMember(Node, Ty): Exit Function
    If BadMember(Node) Then Ty = TY_LONG: EvalName = "0": Exit Function
    ' object.Name
    EvalName = GenMemberCall(Node, 0, 0, PK_PLAIN, True, Ty, TempSlot)
    If mProcFailed Then Ty = TY_LONG: EvalName = "0"
End Function

' What std-lib asks about the program's project file, by name: a constant, or "" for another name.
Private Function ProjectValue(ByVal Name As String, ByRef Ty As Long) As String
    Dim s As String
    Ty = TY_LONG
    Select Case Name
    Case "projectmajor": ProjectValue = CStr(c.Project.Major): Exit Function
    Case "projectminor": ProjectValue = CStr(c.Project.Minor): Exit Function
    Case "projectrevision": ProjectValue = CStr(c.Project.Revision): Exit Function
    Case "projectunattended": ProjectValue = IIfS(c.Project.Unattended, "1", "0"): Exit Function
    Case "projectlive": ProjectValue = IIfS(c.IsLive, "1", "0"): Exit Function
    Case "projectstyled": ProjectValue = IIfS(c.Project.VisualStyles, "1", "0"): Exit Function
    Case "projectcomponent": ProjectValue = IIfS(c.IsComponent, "1", "0"): Exit Function
    Case "projectconsole": ProjectValue = IIfS(c.ConsoleProgram, "1", "0"): Exit Function
    Case "projectthreadbytes": ProjectValue = CStr(c.ThreadBytes): Exit Function
    Case "projectownthreadbytes": ProjectValue = CStr(c.OwnThreadBytes): Exit Function
    Case "projectclasses"
        ' the classes CreateObject finds by name (GenerateEntry)
        If InStr(mDeclared, "|ube.classes|") = 0 Then
            mOut.AppendLine "@ube.classes = external constant i8"
            mDeclared = mDeclared & "ube.classes|"
        End If
        Ty = TY_LONGLONG
        ProjectValue = "ptrtoint (ptr @ube.classes to i64)"
        Exit Function
    Case "projectresources"
        ' the resources of a Linux program (Driver, ResourceList.TreeText)
        If InStr(mDeclared, "|ube.resources|") = 0 Then
            mOut.AppendLine "@ube.resources = external constant i8"
            mDeclared = mDeclared & "ube.resources|"
        End If
        Ty = TY_LONGLONG
        ProjectValue = "ptrtoint (ptr @ube.resources to i64)"
        Exit Function
    Case "projectthreadend"
        ' what the PerThread variables of this thread hold is freed (GenerateEntry)
        If InStr(mDeclared, "|ube.threadvars|") = 0 Then
            mOut.AppendLine "declare void @ube.threadvars(ptr)"
            mDeclared = mDeclared & "ube.threadvars|"
        End If
        Emit "call void @ube.threadvars(ptr %tb)"
        ProjectValue = "0"
        Exit Function
    Case "projectnametext": s = c.ProjectName
    Case "projectcopiednames": s = c.CopiedNames
    Case "projecttitletext": s = c.Project.Title
    Case "projecthelptext": s = c.Project.HelpFile
    Case "projectcommentstext": s = c.Project.Comments
    Case "projectcompanytext": s = c.Project.CompanyName
    Case "projectdescriptiontext": s = c.Project.FileDescription
    Case "projectcopyrighttext": s = c.Project.LegalCopyright
    Case "projecttrademarkstext": s = c.Project.LegalTrademarks
    Case "projectproducttext": s = IIfS(c.Project.ProductName <> "", c.Project.ProductName, c.Project.Title)
    Case Else: Exit Function
    End Select
    Ty = TY_STRING
    ProjectValue = StringConst(s)
End Function

Private Function ModuleVarValue(ByVal VarIndex As Long, ByRef Ty As Long) As String
    Dim vm As SourceModule, v As String
    Set vm = c.Module(c.VarModule(VarIndex))
    If c.VarIsConst(VarIndex) Then
        ModuleVarValue = ConstOperand(vm, c.VarNode(VarIndex), Ty)
        Exit Function
    End If
    Ty = vm.TypeId(c.VarNode(VarIndex))
    If IsInline(Ty) Then ModuleVarValue = ModuleVarRef(VarIndex): Exit Function   ' its storage's address
    ' (a document looks whether its name means itself, and makes no new one for that: FormFile.WriteDocument)
    If (vm.Flags(c.VarNode(VarIndex)) And DF_NEW) <> 0 And m.Text(mProc) <> "@drop" Then EnsureNewShared ModuleVarRef(VarIndex), Ty
    v = NewTmp()
    Emit v & " = load " & IrType(Ty) & ", ptr " & ModuleVarRef(VarIndex) & ", align 8"
    ModuleVarValue = v
End Function

' The operand of a constant (Node is its ND_DIM in module Cm).
Private Function ConstOperand(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Ty As Long) As String
    Dim v As String, vty As Long
    If Not ConstValue(Cm, Node, v, vty, 0) Then
        ' named at the Const's own line, once however many procedures use it (Diagnostics.Add)
        If Not mProcFailed Then d.Add Cm.FileName, Cm.NodeLine(Node), "the value of the constant " & Cm.Text(Node) & " cannot be worked out"
        mProcFailed = True
        Ty = TY_LONG
        ConstOperand = "0"
        Exit Function
    End If
    Ty = vty
    If vty = TY_STRING Then
        ConstOperand = StringConst(v)
    Else
        ConstOperand = NumOperand(v, vty)
    End If
End Function

' Works out a constant expression at compile time (Compilation.ConstValue); a name may be a local
' constant of the procedure being written.
' Locals False: Node belongs to a declaration outside the procedure (a module's array, a Type, a
' parameter's default), where the procedure's local constants do not count.
Private Function ConstValue(ByVal Cm As SourceModule, ByVal Node As Long, ByRef Value As String, _
    ByRef Ty As Long, ByVal Depth As Long, Optional ByVal Locals As Boolean = True) As Boolean
    If Locals Then
        ConstValue = c.ConstValue(Cm, Node, Value, Ty, Depth, Me)
    Else
        ConstValue = c.ConstValue(Cm, Node, Value, Ty, Depth)
    End If
End Function

' For Compilation.ConstValue: Name is a local of the procedure being written in module Cm; Node: its
' ND_DIM when it is a constant, else 0.
Friend Function LocalConst(ByVal Cm As SourceModule, ByVal Name As String, ByRef Node As Long) As Boolean
    Dim i As Long
    If Not (Cm Is m) Then Exit Function
    i = FindLocal(Name)
    If i < 0 Then Exit Function
    Node = mLConst(i)
    LocalConst = True
End Function

Private Function PredefinedConst(ByVal Name As String, ByRef Value As String, ByRef Ty As Long) As Boolean
    PredefinedConst = c.PredefinedConst(Name, Value, Ty)
End Function

' Name, called here, when it is a function that the compiler makes itself; "" when the program has a nearer one. (VBA.UBound is always this one.)
Private Function MadeHere(ByVal Name As String) As String
    Dim nm As String
    nm = Name
    If Left$(nm, 1) = STD_MARK Then nm = Mid$(nm, 2)
    MadeHere = Name
    Select Case nm
    Case "lbound", "ubound", "varptr", "strptr", "objptr", "atomicadd", "atomicexchange", "atomiccompareexchange"
        MadeHere = nm
        If nm = Name Then If c.CallsOwn(nm, mIdx) Then MadeHere = ""
    End Select
End Function

' name(arguments): a Function call, or a built-in form.
Private Function EvalIndex(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim callee As Long, nm As String, pi As Long, mt As Long
    callee = m.A(Node)
    If c.Bare Then If BareText(Node, Ty, EvalIndex) Then Exit Function
    If IsVariantIndex(Node) Then EvalIndex = VariantElem(Node, False): Ty = TY_VARIANT: Exit Function
    If IsElementRef(Node, False) Then EvalIndex = EvalElement(Node, Ty): Exit Function
    If m.Kind(callee) = ND_NAME Then
        nm = LCase$(m.Text(callee))
        If FindLocal(nm) >= 0 Then
            ' the function's own name with arguments is a call of itself; any other local is no array
            If mLSlot(FindLocal(nm)) <> "%""fn.result""" Then
                Err1 Node, m.Text(callee) & " is not an array": Ty = TY_LONG: EvalIndex = "0": Exit Function
            End If
        End If
        nm = MadeHere(nm)
        Select Case nm
        Case "atomicadd", "atomicexchange", "atomiccompareexchange"
            If HasNamedArg(m.B(Node)) Then Err1 Node, m.Text(callee) & " takes no named arguments": Ty = TY_LONG: EvalIndex = "0": Exit Function
        End Select
        Select Case nm
        Case "lbound", "ubound"
            EvalIndex = EvalBound(Node, nm = "ubound", Ty)
            Exit Function
        Case "varptr"
            EvalIndex = EvalVarPtr(Node, Ty)
            Exit Function
        Case "strptr"
            Dim sv As String, sty As Long, sts As String, sx() As Long
            If m.B(Node) = 0 Then Err1 Node, "StrPtr needs a String": Exit Function
            If Not BuiltinArgs(m.B(Node), "ptr", "StrPtr", Node, sx) Then Ty = TY_LONG: EvalIndex = "0": Exit Function
            sv = Eval(sx(1), sty, sts)
            ' (of another value: the text made of it, which lasts until the statement ends)
            If sty <> TY_STRING Then sv = ToStringValue(sv, sty, sts, Node)
            If mProcFailed Then Ty = TY_LONG: EvalIndex = "0": Exit Function
            Ty = TY_LONGLONG
            EvalIndex = PtrToInt(sv)
            Exit Function
        Case "objptr"
            If m.B(Node) = 0 Then Err1 Node, "ObjPtr needs an object": Exit Function
            If Not BuiltinArgs(m.B(Node), "ptr", "ObjPtr", Node, sx) Then Ty = TY_LONG: EvalIndex = "0": Exit Function
            sv = Eval(sx(1), sty, sts)
            If sty = TY_VARIANT Then
                sv = RuntimeValue("VarNeedObject", "i64 " & PtrToInt(sv), "ptr")
            ElseIf Not IsObj(sty) Then
                Err1 Node, "ObjPtr needs an object"
                Exit Function
            End If
            Ty = TY_LONGLONG
            EvalIndex = PtrToInt(sv)
            Exit Function
        Case "atomicadd", "atomicexchange", "atomiccompareexchange"
            EvalIndex = EvalAtomic(Node, nm, Ty)
            Exit Function
        Case "@table"
            ' the handlers of a control array's events (ClassGen.WriteHandlerTables), and where its elements keep their connections
            If m.FirstMade > 0 Then Ty = TY_LONGLONG: EvalIndex = PtrToInt(SymRef(m.SymbolName & ".$ev." & m.Text(m.A(m.B(Node))))): Exit Function
        Case "@offset"
            If m.FirstMade > 0 Then Ty = TY_LONGLONG: EvalIndex = CStr(c.EventListOffset(c.ElementClass(mIdx, m.Text(m.A(m.B(Node)))))): Exit Function
        Case "@data"
            If Not m.FormData Is Nothing Then Ty = TY_LONGLONG: EvalIndex = PtrToInt(FrxConst(Val(m.Text(m.A(m.B(Node)))))): Exit Function
        Case "objforeign"
            If m.IsLibrary Then EvalIndex = EvalForeign(Node, Ty): Exit Function
        Case "@others"
            ' std-lib: this procedure gets objects of other programs
            If m.IsLibrary Then NeedCom: Ty = TY_BOOLEAN: EvalIndex = "0": Exit Function
        Case "comcall"
            If m.IsLibrary Then EvalIndex = EvalComCall(Node, Ty): Exit Function
        End Select
        If LowName(nm) Then
            mt = MemType(nm)
            If mt <> TY_NONE Then
                Dim av As String, aty As Long, ats As String, p As String, r As String
                If m.B(Node) = 0 Then Err1 Node, "an address is needed": Exit Function
                av = Eval(m.A(m.B(Node)), aty, ats)
                av = Convert(av, aty, TY_LONGLONG, Node)
                p = NewTmp(): Emit p & " = inttoptr i64 " & av & " to ptr"
                r = NewTmp(): Emit r & " = load " & Volatile() & IrType(mt) & ", ptr " & p & ", align 1"
                Ty = mt
                EvalIndex = r
                Exit Function
            End If
        End If
        If m.IsLibrary Then
            Select Case nm
            Case "mulhigh", "mullow", "shiftleft", "shiftright", "bitlength"
                EvalIndex = EvalBits(Node, nm, Ty)
                Exit Function
            End Select
        End If
    End If
    If m.Kind(callee) = ND_MEMBER Then
        If ModuleOfRef(m.A(callee)) < 0 Then
            EvalIndex = GenMemberCall(callee, m.B(Node), 0, PK_PLAIN, True, Ty, TempSlot)
            If mProcFailed Then Ty = TY_LONG: EvalIndex = "0"
            Exit Function
        End If
    End If
    pi = ResolveProc(callee)
    If pi < 0 Then Ty = TY_LONG: EvalIndex = "0": Exit Function
    If StringsForm(pi, Node, Ty, TempSlot, EvalIndex) Then Exit Function
    If NoneGiven(pi, m.B(Node), EvalIndex) Then Ty = TY_BOOLEAN: Exit Function
    EvalIndex = GenCall(pi, m.B(Node), Node, Ty, TempSlot, True)
End Function

' The forms of std-lib's Strings functions that the compiler works out itself (10-strings.md): Len and
' LenB (of a String, or the size of any other value's type), InStr with two arguments (from the first
' character) and String with a String or a character code. True when Node was one of them.
Private Function StringsForm(ByVal Pi As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByRef Result As String) As Boolean
    Dim pm As SourceModule, nm As String, a As Long, cnt As Long
    Set pm = c.Module(c.ProcModule(Pi))
    If Not pm.IsLibrary Then Exit Function
    nm = LCase$(pm.Text(c.ProcNode(Pi)))
    If IsArrayFn(Pi) Then Result = GenArrayFn(m.B(Node), Node, Ty, TempSlot): StringsForm = True: Exit Function
    If c.HasCopies Then If HasCopy(Pi) Then OneBefore Node, nm
    If VariantForm(Pi, nm, LCase$(pm.ModuleName), Node, Ty, TempSlot, Result) Then StringsForm = True: Exit Function
    If c.HasCopies Then If HasCopy(Pi) Then Exit Function
    If nm = "iif" Then StringsForm = GenIIf(Node, Ty, TempSlot, Result): Exit Function
    If LCase$(pm.ModuleName) = "conversion" Then
        If nm = "str" Then StringsForm = GenStr(Pi, Node, Ty, TempSlot, Result)
        If nm = "hex" Or nm = "oct" Then StringsForm = GenHex(nm, Pi, Node, Ty, TempSlot, Result)
        If nm = "int" Or nm = "fix" Then StringsForm = GenNumberFn(nm, Pi, Node, Ty, TempSlot, Result)
        Exit Function
    End If
    If LCase$(pm.ModuleName) = "math" Then
        Select Case nm
        Case "abs", "sgn", "round", "sqr": StringsForm = GenNumberFn(nm, Pi, Node, Ty, TempSlot, Result)
        End Select
        Exit Function
    End If
    If LCase$(pm.ModuleName) <> "strings" Then Exit Function
    If HasNamedArg(m.B(Node)) Then StringsForm = StringsFormNamed(Pi, nm, Node, Ty, TempSlot, Result): Exit Function
    a = m.B(Node)
    Do While a <> 0
        If m.Kind(m.A(a)) = ND_MISSING Then Exit Function
        cnt = cnt + 1
        a = m.NextNode(a)
    Loop
    a = m.B(Node)
    Select Case nm
    Case "len", "lenb"
        If cnt <> 1 Then Exit Function
        Result = GenLen(m.A(a), nm = "lenb", Ty)
    Case "instr"
        If cnt <> 2 Then Exit Function
        Result = GenCall(InStr2Proc(), a, Node, Ty, TempSlot, True)
    Case "instrb"
        If cnt <> 2 Then Exit Function
        Result = GenCall(c.NeedRuntime("Runtime", "StrInStrB2"), a, Node, Ty, TempSlot, True)
    Case "string"
        If cnt <> 2 Then Exit Function
        Result = GenRepeat(m.A(a), m.A(m.NextNode(a)), Ty, TempSlot, Node)
    Case Else
        Exit Function
    End Select
    If mProcFailed Then Ty = TY_LONG: Result = "0"
    StringsForm = True
End Function

' InStr(a, b), where the project has a copy of InStr, as InStr(1, a, b): the copy has all the parameters.
Private Sub OneBefore(ByVal Node As Long, ByVal Name As String)
    Dim a As Long, x As Long
    If Name <> "instr" And Name <> "instrb" Then Exit Sub
    If ChainCount(m, m.B(Node)) <> 2 Or HasNamedArg(m.B(Node)) Then Exit Sub
    x = m.NewNode(ND_NUM, m.NodeLine(Node))
    m.Text(x) = "1"
    a = m.NewNode(m.Kind(m.B(Node)), m.NodeLine(Node))
    m.A(a) = x
    m.NextNode(a) = m.B(Node)
    m.B(Node) = a
End Sub

' InStr with two arguments.
Private Function InStr2Proc() As Long
    If m.CompareText Then InStr2Proc = c.NeedRuntime("Searches", "InStrText2") Else InStr2Proc = c.NeedRuntime("Runtime", "StrInStr2")
End Function

' The function that a call of std-lib's Pi with these arguments goes to: for one of Strings with a Compare argument that is left
' out in a module with Option Compare Binary, or that is 0, the one in Searches without text comparison; for StrConv without a
' LocaleID TextForms.StrConvUser.
Private Function SearchTwin(ByVal Pi As Long, ByVal Args As Long) As Long
    Dim pm As SourceModule, p As Long, n As Long, a As Long, x As Long, cv As String, cty As Long, last As String
    SearchTwin = Pi
    Set pm = c.Module(c.ProcModule(Pi))
    If Not pm.IsLibrary Then Exit Function
    If pm.ModuleName <> "Strings" Then Exit Function
    p = pm.A(c.ProcNode(Pi))
    Do While p <> 0
        n = n + 1
        If pm.NextNode(p) = 0 Then Exit Do
        p = pm.NextNode(p)
    Loop
    If p = 0 Then Exit Function
    last = LCase$(pm.Text(p))
    If last <> "compare" And last <> "localeid" Then Exit Function
    ' the argument for it
    a = Args
    Do While a <> 0
        n = n - 1
        If m.Kind(m.A(a)) = ND_NAMEDARG Then
            If LCase$(m.Text(m.A(a))) = last Then x = m.A(m.A(a))
        ElseIf n = 0 Then
            x = m.A(a)
        End If
        a = m.NextNode(a)
    Loop
    If x <> 0 Then
        If m.Kind(x) = ND_MISSING Then x = 0
    End If
    If last = "localeid" Then
        If x = 0 Then SearchTwin = c.NeedRuntime("TextForms", "StrConvUser")
        Exit Function
    End If
    If x = 0 Then
        If m.CompareText Then Exit Function
    Else
        If Not ConstValue(m, x, cv, cty, 0, False) Then Exit Function
        If cv <> "0" Then Exit Function
    End If
    SearchTwin = c.FindRuntime("Searches", pm.Text(c.ProcNode(Pi)) & "Binary")
End Function

' IIf between two numbers, without a call (DESIGN.md "IIf"): the result is a Variant as ever, but where a number or Boolean is
' wanted, FromVariant takes the chosen number itself (mChosen: the last such Variant; mChosenValue, mChosenType). False: a call does it.
Private Function GenIIf(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String, ByRef Result As String) As Boolean
    Dim x(1 To 3) As Long, v(1 To 3) As String, t(1 To 3) As Long, w(2 To 3) As String, a As Long, i As Long, pass As Long, ts As String
    Dim yes As String, p As String, q As String
    a = m.B(Node)
    For i = 1 To 3
        If a = 0 Then Exit Function
        x(i) = Whole(m.A(a))
        If Not NumberNode(x(i)) Then Exit Function
        a = m.NextNode(a)
    Next
    If a <> 0 Then Exit Function
    ' (an element or member is looked at only when all three have been worked out: a later one could still change it)
    If Not StillNode(x(3)) Or Not StillNode(x(2)) Then
        For i = 1 To 2
            If m.Kind(x(i)) = ND_INDEX Then If IsElementRef(x(i), True) Then Exit Function
            If m.Kind(x(i)) = ND_MEMBER Then If IsUdtMember(x(i)) Then Exit Function
        Next
    End If
    GenIIf = True
    ' and so is a variable
    For pass = 1 To 2
        For i = 1 To 3
            If IsPlainVariable(x(i)) = (pass = 2) Then v(i) = Eval(x(i), t(i), ts)
            If mProcFailed Then Exit Function
        Next
    Next
    p = Convert(v(1), t(1), TY_BOOLEAN, x(1))
    yes = NewTmp(): Emit yes & " = icmp ne i16 " & p & ", 0"
    ' the Variant, as HoldVariant makes it; it needs no freeing
    mTempSlots = mTempSlots + 1
    Result = "%ts." & mTempSlots
    If mTempSlots > UBound(mSlotKind) Then ReDim Preserve mSlotKind(0 To mTempSlots * 2)
    mSlotKind(mTempSlots) = SK_PLAIN
    AllocUdt Result, TY_VARIANT
    TempSlot = ""
    Ty = TY_VARIANT
    p = NewTmp(): Emit p & " = select i1 " & yes & ", i64 " & c.VariantWord(t(2)) & ", i64 " & c.VariantWord(t(3))
    Emit "store i64 " & p & ", ptr " & Result & ", align 8"
    For i = 2 To 3
        w(i) = v(i)
        If t(i) = TY_DOUBLE Or t(i) = TY_SINGLE Then
            w(i) = NewTmp(): Emit w(i) & " = bitcast " & IrType(t(i)) & " " & v(i) & " to " & IIfL2(t(i) = TY_DOUBLE, "i64", "i32")
        End If
        If t(i) <> TY_DOUBLE And t(i) <> TY_LONGLONG Then
            q = w(i): w(i) = NewTmp()
            Emit w(i) & " = zext " & IIfL2(t(i) = TY_SINGLE, "i32", IrType(t(i))) & " " & q & " to i64"
        End If
    Next
    p = NewTmp(): Emit p & " = select i1 " & yes & ", i64 " & w(2) & ", i64 " & w(3)
    q = NewTmp(): Emit q & " = getelementptr inbounds i8, ptr " & Result & ", i64 8"
    Emit "store i64 " & p & ", ptr " & q & ", align 8"
    ' the number itself
    i = mChosenCount
    If i = 0 Then
        ReDim mChosen(0 To 3): ReDim mChosenValue(0 To 3): ReDim mChosenType(0 To 3): ReDim mChosenOf(0 To 7)
    ElseIf i > UBound(mChosen) Then
        ReDim Preserve mChosen(0 To 2 * i): ReDim Preserve mChosenValue(0 To 2 * i): ReDim Preserve mChosenType(0 To 2 * i)
        ReDim Preserve mChosenOf(0 To 4 * i + 1)
    End If
    mChosenOf(2 * i) = t(2): mChosenOf(2 * i + 1) = t(3)
    If t(2) <> t(3) Then
        If Not (IsInt(t(2)) And IsInt(t(3))) Then Exit Function
        v(2) = Convert(v(2), t(2), TY_LONGLONG, Node): v(3) = Convert(v(3), t(3), TY_LONGLONG, Node)
        t(2) = TY_LONGLONG
    End If
    mChosen(i) = Result
    mChosenType(i) = t(2)
    mChosenValue(i) = NewTmp()
    mChosenCount = i + 1
    Emit mChosenValue(i) & " = select i1 " & yes & ", " & IrType(t(2)) & " " & v(2) & ", " & IrType(t(2)) & " " & v(3)
End Function

' Which of GenIIf's Variants V is, -1: none.
Private Function ChosenAt(ByVal V As String) As Long
    For ChosenAt = mChosenCount - 1 To 0 Step -1
        If mChosen(ChosenAt) = V Then Exit Function
    Next
End Function

' An operand of Op that is one of GenIIf's Variants becomes the number itself where that gives the same value of the same type:
' in And, Or, Xor, Eqv, Imp and comparisons of whole numbers, and in sums with a Double (others may grow, as Variants do).
Private Sub TakeChosen(ByVal Op As String, ByRef A As String, ByRef TA As Long, ByRef B As String, ByRef TB As Long)
    Dim i As Long, j As Long, t As Long, u As Long
    i = -1: j = -1
    If TA = TY_VARIANT Then i = ChosenAt(A): If i < 0 Then Exit Sub
    If TB = TY_VARIANT Then j = ChosenAt(B): If j < 0 Then Exit Sub
    If i >= 0 Then t = mChosenType(i) Else t = TA
    If j >= 0 Then u = mChosenType(j) Else u = TB
    Select Case Op
    Case "and", "or", "xor", "eqv", "imp"
        If Not IsInt(t) Or Not IsInt(u) Then Exit Sub
        If i >= 0 Then If mChosenOf(2 * i) <> mChosenOf(2 * i + 1) Then If Not WidestIs(u, i, j) Then Exit Sub
        If j >= 0 Then If mChosenOf(2 * j) <> mChosenOf(2 * j + 1) Then If Not WidestIs(t, j, i) Then Exit Sub
    Case "=", "<>", "<", ">", "<=", ">="
        If Not IsInt(t) Or Not IsInt(u) Then Exit Sub
    Case "+", "-", "*"
        If Not SmallNumber(t) Or Not SmallNumber(u) Then Exit Sub
        If t <> TY_DOUBLE And u <> TY_DOUBLE Then Exit Sub
    Case Else
        Exit Sub
    End Select
    If i >= 0 Then A = mChosenValue(i): TA = t
    If j >= 0 Then B = mChosenValue(j): TB = u
    ' (a choice between two types is a LongLong here: it takes the type of the other)
    Select Case Op
    Case "and", "or", "xor", "eqv", "imp"
        If i >= 0 Then If mChosenOf(2 * i) <> mChosenOf(2 * i + 1) Then A = Convert(A, TA, TB, 0): TA = TB: Exit Sub
        If j >= 0 Then If mChosenOf(2 * j) <> mChosenOf(2 * j + 1) Then B = Convert(B, TB, TA, 0): TB = TA
    End Select
End Sub

' The other operand (of type Ty, itself such a Variant when Other is not -1) is a Long or LongLong no narrower than the choices of the
' Variant I: it decides the type.
Private Function WidestIs(ByVal Ty As Long, ByVal I As Long, ByVal Other As Long) As Boolean
    If Other >= 0 Then If mChosenOf(2 * Other) <> mChosenOf(2 * Other + 1) Then Exit Function
    If Ty = TY_LONGLONG Then WidestIs = True
    If Ty = TY_LONG Then WidestIs = mChosenOf(2 * I) <> TY_LONGLONG And mChosenOf(2 * I + 1) <> TY_LONGLONG
End Function

Private Function IIfL2(ByVal Which As Boolean, ByVal A As String, ByVal B As String) As String
    If Which Then IIfL2 = A Else IIfL2 = B
End Function

' Boolean, a whole number of up to 64 bits, Single or Double.
Private Function SmallNumber(ByVal Ty As Long) As Boolean
    Select Case Ty
    Case TY_BOOLEAN, TY_BYTE, TY_INTEGER, TY_LONG, TY_LONGLONG, TY_SINGLE, TY_DOUBLE: SmallNumber = True
    End Select
End Function

' The expression Node surely gives a SmallNumber; told without making code.
Private Function NumberNode(ByVal Node As Long) As Boolean
    Node = Whole(Node)
    Select Case m.Kind(Node)
    Case ND_BOOL
        NumberNode = True
    Case ND_NUM
        NumberNode = (m.TypeId(Node) = TY_NONE And (Len(m.Text(Node)) < 19 Or m.Text2(Node) <> "")) Or SmallNumber(m.TypeId(Node))
    Case ND_NAME, ND_MEMBER
        NumberNode = SmallNumber(TypeOfNode(Node))
    Case ND_INDEX
        If Not SmallNumber(TypeOfNode(Node)) Then Exit Function
        If GivesVariant(Node) Then Exit Function
        NumberNode = True
        If m.Kind(m.A(Node)) = ND_NAME And m.B(Node) <> 0 Then
            Select Case LCase$(m.Text(m.A(Node)))
            Case "int", "fix", "abs", "sgn", "round", "sqr"
                If Not c.CallsOwn(m.Text(m.A(Node)), mIdx) Then NumberNode = NumberNode(m.A(m.B(Node)))
            End Select
        End If
    Case ND_UNARY
        NumberNode = NumberNode(m.A(Node))
    Case ND_BINARY
        Select Case m.Text(Node)
        Case "is", "&", "like"
        Case Else
            NumberNode = NumberNode(m.A(Node))
            If NumberNode Then NumberNode = NumberNode(m.B(Node))
        End Select
    End Select
End Function

' Working out the expression Node runs no code of the program.
Private Function StillNode(ByVal Node As Long) As Boolean
    Select Case m.Kind(Node)
    Case ND_NUM, ND_BOOL: StillNode = True
    Case ND_NAME, ND_MEMBER: StillNode = IsPlainVariable(Node)
    Case ND_UNARY: StillNode = StillNode(m.A(Node))
    Case ND_BINARY: StillNode = StillNode(m.A(Node)): If StillNode Then StillNode = StillNode(m.B(Node))
    End Select
End Function

' ---- library functions with Variants (compiler/DESIGN.md "Library functions with Variants")

' Which arguments of std-lib's Module.Nm, given Count of them, make its result a Variant when one of them is a Variant
' (bit 0 the first). Null then gives Null.
Private Function VariantParams(ByVal Module As String, ByVal Nm As String, ByVal Count As Long) As Long
    Select Case Module
    Case "strings"
        Select Case Nm
        Case "left", "right", "mid", "ltrim", "rtrim", "trim", "ucase", "lcase", "len", "lenb", "leftb", "rightb", "midb", "strconv": VariantParams = 1
        Case "string": VariantParams = 2
        Case "strcomp": VariantParams = 3
        Case "instr", "instrb"
            If Count = 2 Then VariantParams = 3 Else VariantParams = 6
        End Select
    Case "conversion"
        Select Case Nm
        Case "str", "hex", "oct", "int", "fix": VariantParams = 1
        End Select
    Case "math"
        If Nm = "abs" Or Nm = "round" Then VariantParams = 1
    End Select
End Function

' One of the arguments Args that Which names (a named argument: any) gives a Variant.
Private Function AnyVariant(ByVal Args As Long, ByVal Which As Long) As Boolean
    Dim x As Long
    Do While Args <> 0
        x = m.A(Args)
        If m.Kind(x) = ND_NAMEDARG Then
            AnyVariant = GivesVariant(m.A(x))
        ElseIf (Which And 1) <> 0 Then
            AnyVariant = GivesVariant(x)
        End If
        If AnyVariant Then Exit Function
        Which = Which \ 2
        Args = m.NextNode(Args)
    Loop
End Function

' The value of the expression Node is a Variant, or an object whose default value is one; told without making code.
Private Function GivesVariant(ByVal Node As Long) As Boolean
    Dim ty As Long, nm As String, depth As Long, callee As Long, pi As Long, pm As SourceModule
    Node = Whole(Node)
    Select Case m.Kind(Node)
    Case ND_UNARY
        GivesVariant = GivesVariant(m.A(Node))
    Case ND_BINARY
        If m.Text(Node) = "is" Then Exit Function
        GivesVariant = GivesVariant(m.A(Node))
        If Not GivesVariant Then GivesVariant = GivesVariant(m.B(Node))
    Case ND_NAME, ND_MEMBER, ND_INDEX, ND_WITHREF
        If m.Kind(Node) = ND_NAME Then
            If LCase$(m.Text(Node)) = "null" Or LCase$(m.Text(Node)) = "empty" Then GivesVariant = True: Exit Function
        End If
        ty = TypeOfNode(Node)
        Do While c.IsClassType(ty) And depth < 10
            If ty = ObjectType() Then GivesVariant = True: Exit Function
            nm = c.ClassDefault(DefaultOwner(ty - TY_CLASS))
            If nm = "" Then Exit Function
            ty = MemberResultType(ty - TY_CLASS, nm)
            depth = depth + 1
        Loop
        If ty = TY_VARIANT Then GivesVariant = True: Exit Function
        If m.Kind(Node) <> ND_INDEX Then Exit Function
        If m.B(Node) = 0 Then Exit Function
        callee = m.A(Node)
        If m.TypeId(callee) = TY_STRING Then Exit Function          ' Left$ ...
        pi = LibraryProc(callee)
        If pi < 0 Then Exit Function
        Set pm = c.Module(c.ProcModule(pi))
        ty = VariantParams(LCase$(pm.ModuleName), LCase$(pm.Text(c.ProcNode(pi))), ChainCount(m, m.B(Node)))
        If ty <> 0 Then GivesVariant = AnyVariant(m.B(Node), ty)
    End Select
End Function

' The procedure of std-lib that Callee (Name or Module.Name) names, else -1.
Private Function LibraryProc(ByVal Callee As Long) As Long
    Dim amb As Boolean, mi As Long, i As Long
    LibraryProc = -1
    i = -1
    If m.Kind(Callee) = ND_NAME Then
        If FindLocal(m.Text(Callee)) >= 0 Or OwnField(m.Text(Callee)) >= 0 Then Exit Function
        If c.FindVar(m.Text(Callee), mIdx, amb) >= 0 Then Exit Function
        i = c.FindProc(m.Text(Callee), mIdx, amb)
    ElseIf m.Kind(Callee) = ND_MEMBER Then
        mi = ModuleOfRef(m.A(Callee))
        If mi >= 0 Then i = c.FindProcQualified(mi, m.Text(Callee), mIdx)
    End If
    If i < 0 Then Exit Function
    If c.Module(c.ProcModule(i)).IsLibrary Then LibraryProc = i
End Function

' A call (Node) of std-lib's Module.Nm that a Variant argument makes another one: the functions of text, whose result is
' then a Variant; Join of anything but a String array; Randomize. True when Node was one of them.
Private Function VariantForm(ByVal Pi As Long, ByVal Nm As String, ByVal Module As String, ByVal Node As Long, ByRef Ty As Long, _
    ByRef TempSlot As String, ByRef Result As String) As Boolean
    Dim x As Long, a As Long, v As String, vty As Long, ts As String, cnt As Long
    If m.B(Node) = 0 Then Exit Function
    If Module = "math" And Nm = "randomize" Then
        If HasCopy(Pi) Then Exit Function
        x = m.A(m.B(Node))
        If m.Kind(x) = ND_NAMEDARG Then x = m.A(x)
        If Not GivesVariant(x) Or m.NextNode(m.B(Node)) <> 0 Then Exit Function
        VariantForm = True
        v = Eval(x, vty, ts)
        If IsObj(vty) And Not mProcFailed Then v = DefaultValue(v, vty, x, vty, ts)
        If mProcFailed Then Exit Function
        CheckStatus RuntimeCallRaw("RndSeedVariant", "i64 " & PtrToInt(PlainVariant(v)), "")
        Exit Function
    End If
    If Module <> "strings" Then Exit Function
    If Nm = "join" Or Nm = "filter" Then
        a = m.B(Node)
        x = m.A(a)
        Do While a <> 0
            If m.Kind(m.A(a)) = ND_NAMEDARG Then
                If LCase$(m.Text(m.A(a))) = "sourcearray" Then x = m.A(m.A(a))
            End If
            a = m.NextNode(a)
        Loop
        If TypeOfNode(x) = c.ArrayOf(TY_STRING) Then Exit Function
        VariantForm = True
        Result = GenCall(c.NeedRuntime("VariantFns", IIf(Nm = "join", "JoinAny", "FilterAny")), m.B(Node), Node, Ty, TempSlot, True)
        Exit Function
    End If
    If Nm = "string" Or m.TypeId(m.A(Node)) = TY_STRING Then Exit Function
    cnt = ChainCount(m, m.B(Node))
    a = VariantParams(Module, Nm, cnt)
    If a = 0 Then Exit Function
    If Not AnyVariant(m.B(Node), a) Then Exit Function
    VariantForm = True
    If cnt = 2 Then
        If Nm = "instr" Then Pi = InStr2Proc()
        If Nm = "instrb" Then Pi = c.NeedRuntime("Runtime", "StrInStrB2")
    End If
    If (Nm = "len" Or Nm = "lenb") And cnt = 1 And m.Kind(m.A(m.B(Node))) <> ND_NAMEDARG Then
        ' (of a Type in it: its size)
        x = m.A(m.B(Node))
        If TypeOfNode(x) = TY_VARIANT Then
            v = Eval(x, vty, ts)
            If mProcFailed Then Ty = TY_LONG: Result = "0": Exit Function
            TempSlot = NewTempSlot(SK_VARIANT)
            CheckStatus RuntimeCallRaw("VarLenOf", "i64 " & PtrToInt(TempSlot) & ", i64 " & PtrToInt(v) & ", i32 " & IIfL(Nm = "lenb", 1, 0), "")
            Ty = TY_VARIANT: Result = TempSlot
            Exit Function
        End If
    End If
    Result = TextForm(Pi, Node, Ty, TempSlot)
    If mProcFailed Then Ty = TY_LONG: Result = "0"
End Function

' A call of the function Pi of text with a Variant for some of its Strings: Null when one of them is Null, else a Variant
' with the function's result. A String in a Variant is given itself, any other value as its text.
Private Function TextForm(ByVal Pi As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim pm As SourceModule, pn As Long, ex() As Long, seq() As Long, pnode() As Long, n As Long, k As Long, i As Long, j As Long
    Dim vals() As String, aty As Long, ats As String, v As String, vty As Long, ts As String, s As String, done As String
    Dim nulls() As String, nullCount As Long, args As String, p As Long
    Pi = CalledFor(Pi, m.B(Node), "")
    Set pm = c.Module(c.ProcModule(Pi))
    pn = c.ProcNode(Pi)
    If Not MatchArgs(pm, pn, m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    ReDim vals(0 To n): ReDim nulls(0 To n)
    For k = 1 To n
        i = seq(k): p = pnode(i)
        If ex(i) <> 0 Then
            If m.Kind(ex(i)) = ND_MISSING Then ex(i) = 0
        End If
        If ex(i) = 0 Then
            If pm.Text3(p) <> "optional" Then Err1 Node, "the argument " & ArgName(pm, p) & " of " & ProcName(pm, pn) & " is missing": Exit Function
            vals(i) = DefaultArg(pm, p, aty, ats)
        ElseIf pm.TypeId(p) = TY_STRING And GivesVariant(ex(i)) Then
            v = Eval(ex(i), vty, ts)
            If IsObj(vty) And Not mProcFailed Then v = DefaultValue(v, vty, ex(i), vty, ts)
            If mProcFailed Then Exit Function
            If vty <> TY_VARIANT Then v = VariantOperand(v, vty, ts, ex(i)): ts = v
            If mProcFailed Then Exit Function
            For j = k + 1 To n
                Stabilize v, TY_VARIANT, ts, ex(i), ex(seq(j))
            Next
            v = RuntimeValue("VarText", "i64 " & PtrToInt(v) & ", i64 " & PtrToInt(NewTempSlot(SK_VARIANT)), "ptr")
            nullCount = nullCount + 1
            nulls(nullCount) = v
            vals(i) = NewTmp(): Emit vals(i) & " = getelementptr inbounds i8, ptr " & v & ", i64 8"
        Else
            mBorrow = Not ChangedLater(ex, seq, k, n)
            vals(i) = ArgValue(pm, p, ex(i), aty, ats)
        End If
        If mProcFailed Then Exit Function
    Next
    For k = 1 To nullCount
        NullStart nulls(k), TempSlot, done
    Next
    For i = 1 To n
        If (pm.Flags(pnode(i)) And PM_BYVAL) <> 0 Then
            args = args & IrType(pm.TypeId(pnode(i))) & " " & vals(i) & ", "
        Else
            args = args & "ptr " & vals(i) & ", "
        End If
    Next
    NeedDeclare Pi
    v = NewTmp(): Emit v & " = getelementptr inbounds i8, ptr " & TempSlot & ", i64 8"
    s = NewTmp(): Emit s & " = call i32 " & SymRef(c.ProcSymbol(Pi)) & "(ptr %tb, " & args & "ptr " & v & ")"
    CheckStatus s
    NullEnd TempSlot, c.VariantWord(pm.TypeId(pn)), done
    Ty = TY_VARIANT
    TextForm = TempSlot
End Function

' Starts what is done only when the Variant at V is not Null. At the first of them Out becomes a Variant with Null, and Done
' the label where everything goes on; NullEnd ends it, when the value has been put into Out.
Private Sub NullStart(ByVal V As String, ByRef Out As String, ByRef Done As String)
    Dim w As String, z As String, go As String
    If Done = "" Then Done = NewLabel(): Out = NewVariant(1, "0")
    w = NewTmp(): Emit w & " = load i16, ptr " & V & ", align 8"
    z = NewTmp(): Emit z & " = icmp eq i16 " & w & ", 1"
    go = NewLabel()
    EmitTerm "br i1 " & z & ", label %" & Done & ", label %" & go
    StartBlock go
End Sub

Private Sub NullEnd(ByVal Out As String, ByVal Word As Long, ByVal Done As String)
    Emit "store i64 " & Word & ", ptr " & Out & ", align 8"
    EmitBr Done
    StartBlock Done
End Sub

' The Variant V without an object: the default value of the one it holds.
Private Function PlainVariant(ByVal V As String) As String
    PlainVariant = RuntimeValue("VarPlain", "i64 " & PtrToInt(V) & ", i64 " & PtrToInt(NewTempSlot(SK_VARIANT)), "ptr")
End Function

' The function Nm of the Variant V, with its other argument Other (the places of Round, the Number of String). Str, Hex, Oct
' and String called with $ give a String (error 94 for Null), Sgn an Integer, everything else a Variant (Null for Null).
Private Function VariantFn(ByVal Nm As String, ByVal V As String, ByVal Other As String, ByVal Node As Long, ByRef Ty As Long, _
    ByRef TempSlot As String) As String
    Dim a As String, fn As String, z As String, done As String, p As String
    V = PlainVariant(V)
    a = "i64 " & PtrToInt(V)
    Select Case Nm
    Case "sgn"
        Ty = TY_INTEGER: TempSlot = ""
        VariantFn = RuntimeValue("VarSign", a, "i16")
        Exit Function
    Case "abs": fn = "VarAbs"
    Case "int": fn = "VarWholePart": a = a & ", i16 -1"
    Case "fix": fn = "VarWholePart": a = a & ", i16 0"
    Case "round"
        fn = "VarRoundTo"
        If Other = "" Then Other = "0"
        a = a & ", i32 " & Other
    End Select
    If fn <> "" Then
        TempSlot = NewTempSlot(SK_VARIANT)
        CheckStatus RuntimeCallRaw(fn, "i64 " & PtrToInt(TempSlot) & ", " & a, "")
        Ty = TY_VARIANT
        VariantFn = TempSlot
        Exit Function
    End If
    Select Case Nm
    Case "str": fn = "VarStrText"
    Case "hex": fn = "VarBitsText": a = a & ", i32 4"
    Case "oct": fn = "VarBitsText": a = a & ", i32 3"
    Case Else: fn = "VarRepeat": a = "i64 " & Other & ", " & a
    End Select
    If m.TypeId(m.A(Node)) = TY_STRING Then
        p = NewTmp(): Emit p & " = load i16, ptr " & V & ", align 8"
        z = NewTmp(): Emit z & " = icmp eq i16 " & p & ", 1"
        RaiseIf z, 94
        TempSlot = NewTempSlot()
        CheckStatus RuntimeCallRaw(fn, a, TempSlot)
        VariantFn = NewTmp(): Emit VariantFn & " = load ptr, ptr " & TempSlot & ", align 8"
        Ty = TY_STRING
        Exit Function
    End If
    NullStart V, TempSlot, done
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & TempSlot & ", i64 8"
    CheckStatus RuntimeCallRaw(fn, a, p)
    NullEnd TempSlot, 8, done
    Ty = TY_VARIANT
    VariantFn = TempSlot
End Function

' StringsForm with named arguments: String by its parameters' names (as VB6, Number and Character);
' Len, LenB and InStr take none (as VB6). Everything else is the std-lib procedure itself.
Private Function StringsFormNamed(ByVal Pi As Long, ByVal Nm As String, ByVal Node As Long, ByRef Ty As Long, _
    ByRef TempSlot As String, ByRef Result As String) As Boolean
    Dim ex() As Long, seq() As Long, pnode() As Long, n As Long, i As Long
    If Nm <> "len" And Nm <> "lenb" And Nm <> "string" And Nm <> "instr" Then Exit Function
    StringsFormNamed = True
    Ty = TY_LONG: Result = "0"
    ' Len, LenB and InStr take no named arguments: MatchArgs says so
    If Not MatchArgs(c.Module(c.ProcModule(Pi)), c.ProcNode(Pi), m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    If Nm <> "string" Then StringsFormNamed = False: Exit Function
    For i = 1 To n
        ' a left-out argument: the procedure reports it
        If ex(i) = 0 Then StringsFormNamed = False: Exit Function
        If m.Kind(ex(i)) = ND_MISSING Then StringsFormNamed = False: Exit Function
    Next
    ' worked out in the order written
    If seq(1) = 2 Then
        Result = GenRepeatSwapped(ex(1), ex(2), Ty, TempSlot, Node)
    Else
        Result = GenRepeat(ex(1), ex(2), Ty, TempSlot, Node)
    End If
    If mProcFailed Then Ty = TY_LONG: Result = "0"
End Function

' Abs, Sgn, Int, Fix, Round and Sqr of a number of any type (11-numbers.md): all but Sgn (an Integer) and Sqr
' (a Double) keep its type, with a Boolean as an Integer and a String as a Double.
Private Function GenNumberFn(ByVal Nm As String, ByVal Pi As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByRef Result As String) As Boolean
    Dim ex() As Long, seq() As Long, pnode() As Long, n As Long, v As String, vty As Long, ts As String
    Dim places As String, pty As Long, first As Boolean, it As String, a As String, b As String, r As String
    GenNumberFn = True
    Ty = TY_DOUBLE: Result = "0.0": TempSlot = ""
    If Not MatchArgs(c.Module(c.ProcModule(Pi)), c.ProcNode(Pi), m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    If ex(1) = 0 Then GenNumberFn = False: Exit Function      ' left out: the procedure reports it
    If m.Kind(ex(1)) = ND_MISSING Then GenNumberFn = False: Exit Function
    If n > 1 Then
        If ex(2) <> 0 Then
            If m.Kind(ex(2)) = ND_MISSING Then ex(2) = 0
        End If
        ' Round(NumDigitsAfterDecimal:=n, Number:=x): worked out as written
        If ex(2) <> 0 Then first = (seq(1) = 2)
    End If
    If first Then places = Convert(Eval(ex(2), pty, ts), pty, TY_LONG, ex(2))
    If mProcFailed Then Exit Function
    ts = ""
    v = Eval(ex(1), vty, ts)
    If (c.IsClassType(vty) Or vty = TY_NOTHING) And Not mProcFailed Then v = DefaultValue(v, vty, ex(1), vty, ts)
    If mProcFailed Then Exit Function
    If vty = TY_STRING Or Nm = "sqr" Then v = Convert(v, vty, TY_DOUBLE, ex(1)): vty = TY_DOUBLE
    If mProcFailed Then Exit Function
    If vty = TY_VARIANT Then
        If n > 1 And Not first Then
            If ex(2) <> 0 Then
                Stabilize v, vty, ts, ex(1), ex(2)
                places = Convert(Eval(ex(2), pty, ts), pty, TY_LONG, ex(2))
            End If
        End If
        If Not mProcFailed Then Result = VariantFn(Nm, v, places, Node, Ty, TempSlot)
        Exit Function
    End If
    If vty = TY_BOOLEAN Then vty = TY_INTEGER       ' the same bits
    If Not IsNum(vty) Then Err1 ex(1), Nm & " needs a number (" & AType(vty) & " is given)": Exit Function
    If n > 1 And Not first Then
        If ex(2) <> 0 Then places = Convert(Eval(ex(2), pty, ts), pty, TY_LONG, ex(2))
        If mProcFailed Then Exit Function
    End If
    Ty = vty
    it = IrType(vty)
    Select Case Nm
    Case "sqr"
        ' (also true for no number)
        a = NewTmp(): Emit a & " = fcmp ult double " & v & ", 0.0"
        RaiseIf a, 5
        Result = FloatIntrinsic("sqrt", v, "", TY_DOUBLE)
    Case "sgn"
        Ty = TY_INTEGER
        If vty = TY_DECIMAL Then
            a = DecimalNotZero(v)
            r = NewTmp(): Emit r & " = and i128 " & v & ", 2147483648"
            b = NewTmp(): Emit b & " = icmp ne i128 " & r & ", 0"
            r = NewTmp(): Emit r & " = select i1 " & b & ", i16 -1, i16 1"
            Result = NewTmp(): Emit Result & " = select i1 " & a & ", i16 " & r & ", i16 0"
            Exit Function
        End If
        If IsFloat(vty) Then
            a = NewTmp(): Emit a & " = fcmp uno " & it & " " & v & ", 0.0"
            RaiseIf a, 6
            a = NewTmp(): Emit a & " = fcmp ogt " & it & " " & v & ", 0.0"
            b = NewTmp(): Emit b & " = fcmp olt " & it & " " & v & ", 0.0"
        Else
            If vty = TY_BYTE Then r = "ugt" Else r = "sgt"
            a = NewTmp(): Emit a & " = icmp " & r & " " & it & " " & v & ", 0"
            If vty = TY_BYTE Then r = "ult" Else r = "slt"
            b = NewTmp(): Emit b & " = icmp " & r & " " & it & " " & v & ", 0"
        End If
        r = NewTmp(): Emit r & " = select i1 " & b & ", i16 -1, i16 0"
        Result = NewTmp(): Emit Result & " = select i1 " & a & ", i16 1, i16 " & r
    Case "abs"
        If IsFloat(vty) Then
            Result = FloatIntrinsic("fabs", v, "", vty)
        ElseIf vty = TY_DECIMAL Then
            Result = NewTmp(): Emit Result & " = and i128 " & v & ", -2147483649"
        ElseIf vty = TY_BYTE Then
            Result = v
        Else
            ' the smallest number has no counterpart in its type
            Select Case vty
            Case TY_INTEGER: r = "-32768"
            Case TY_LONG: r = "-2147483648"
            Case TY_LONG128: r = "-170141183460469231731687303715884105728"
            Case Else: r = "-9223372036854775808"
            End Select
            a = NewTmp(): Emit a & " = icmp eq " & it & " " & v & ", " & r
            RaiseIf a, 6
            a = NewTmp(): Emit a & " = icmp slt " & it & " " & v & ", 0"
            b = NewTmp(): Emit b & " = sub " & it & " 0, " & v
            Result = NewTmp(): Emit Result & " = select i1 " & a & ", " & it & " " & b & ", " & it & " " & v
        End If
    Case "int", "fix"
        If IsFloat(vty) Then
            Result = FloatWhole(v, vty, Nm = "int")
        ElseIf vty = TY_DECIMAL Then
            If Nm = "int" Then r = "-1" Else r = "0"
            Result = RuntimeValue("DecWhole", "i128 " & v & ", i16 " & r, "i128")
        ElseIf vty = TY_CURRENCY Then
            a = NewTmp(): Emit a & " = srem i64 " & v & ", 10000"
            r = NewTmp(): Emit r & " = sub i64 " & v & ", " & a
            If Nm = "int" Then
                b = NewTmp(): Emit b & " = icmp slt i64 " & a & ", 0"
                a = NewTmp(): Emit a & " = select i1 " & b & ", i64 10000, i64 0"
                r = ArithChecked("sub", r, a)
            End If
            Result = r
        Else
            Result = v
        End If
    Case "round"
        If vty = TY_DECIMAL Then
            If places = "" Then places = "0"
            Result = RuntimeValue("DecRound", "i128 " & v & ", i32 " & places, "i128")
        ElseIf places = "" Then
            If IsFloat(vty) Then
                Result = FloatHalfEven(v, vty)
            ElseIf vty = TY_CURRENCY Then
                Result = RuntimeValue("CurRound", "i64 " & v & ", i32 0", "i64")
            Else
                Result = v
            End If
        ElseIf vty = TY_CURRENCY Then
            Result = RuntimeValue("CurRound", "i64 " & v & ", i32 " & places, "i64")
        ElseIf IsFloat(vty) Then
            If vty = TY_SINGLE Then r = "-1" Else r = "0"
            Result = RuntimeValue("RoundFloat", "double " & Convert(v, vty, TY_DOUBLE, ex(1)) & ", i32 " & places & ", i16 " & r, "double")
            If vty = TY_SINGLE Then
                r = Result
                Result = NewTmp(): Emit Result & " = fptrunc double " & r & " to float"
            End If
        Else
            a = NewTmp(): Emit a & " = icmp slt i32 " & places & ", 0"
            RaiseIf a, 5
            Result = v
        End If
    End Select
    ' (Int and Round can leave the Dates at their ends)
    If Ty = TY_DATE Then Result = Convert(Result, TY_DOUBLE, TY_DATE, Node)
End Function

' V (a Single or Double) without its fraction: toward zero, or (Down) the whole number at or below it. A
' number of 2^52 (2^23) or more has none. No library call: LLVM's floor and trunc are one without SSE4.1.
Private Function FloatWhole(ByVal V As String, ByVal Ty As Long, ByVal Down As Boolean) As String
    Dim it As String, a As String, small As String, t As String, u As String, g As String, r As String
    it = IrType(Ty)
    a = FloatIntrinsic("fabs", V, "", Ty)
    small = NewTmp(): Emit small & " = fcmp olt " & it & " " & a & ", " & FloatNoFraction(Ty)
    t = NewTmp(): Emit t & " = fptosi " & it & " " & V & " to i64"
    r = NewTmp(): Emit r & " = sitofp i64 " & t & " to " & it
    u = FloatIntrinsic("copysign", r, V, Ty)
    If Down Then
        g = NewTmp(): Emit g & " = fcmp ogt " & it & " " & u & ", " & V
        t = NewTmp(): Emit t & " = fsub " & it & " " & u & ", 1.0"
        r = NewTmp(): Emit r & " = select i1 " & g & ", " & it & " " & t & ", " & it & " " & u
        u = r
    End If
    r = NewTmp(): Emit r & " = select i1 " & small & ", " & it & " " & u & ", " & it & " " & V
    FloatWhole = r
End Function

' V (a Single or Double) rounded to a whole number, half to even, without a library call: adding 2^52 (2^23)
' leaves no room for a fraction (a number of that size or more has none).
Private Function FloatHalfEven(ByVal V As String, ByVal Ty As Long) As String
    Dim it As String, a As String, s As String, r As String, small As String, lim As String
    it = IrType(Ty)
    lim = FloatNoFraction(Ty)
    a = FloatIntrinsic("fabs", V, "", Ty)
    s = NewTmp(): Emit s & " = fadd " & it & " " & a & ", " & lim
    r = NewTmp(): Emit r & " = fsub " & it & " " & s & ", " & lim
    s = FloatIntrinsic("copysign", r, V, Ty)
    small = NewTmp(): Emit small & " = fcmp olt " & it & " " & a & ", " & lim
    r = NewTmp(): Emit r & " = select i1 " & small & ", " & it & " " & s & ", " & it & " " & V
    FloatHalfEven = r
End Function

' 2^52 for a Double, 2^23 for a Single: from here on every number is whole.
Private Function FloatNoFraction(ByVal Ty As Long) As String
    If Ty = TY_SINGLE Then FloatNoFraction = "0x4160000000000000" Else FloatNoFraction = "0x4330000000000000"
End Function

' Str(Number): the number's text with a space where "-" would stand and no "0" before the "."; a Boolean's
' text as it is; a String is a Double first.
Private Function GenStr(ByVal Pi As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByRef Result As String) As Boolean
    Dim ex() As Long, seq() As Long, pnode() As Long, n As Long, v As String, vty As Long, ts As String, t As String
    GenStr = True
    Ty = TY_STRING: Result = "null"
    If Not MatchArgs(c.Module(c.ProcModule(Pi)), c.ProcNode(Pi), m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    If ex(1) = 0 Then GenStr = False: Exit Function      ' left out: the procedure reports it
    If m.Kind(ex(1)) = ND_MISSING Then GenStr = False: Exit Function
    v = Eval(ex(1), vty, ts)
    If (c.IsClassType(vty) Or vty = TY_NOTHING) And Not mProcFailed Then v = DefaultValue(v, vty, ex(1), vty, ts)
    If mProcFailed Then Exit Function
    If vty = TY_VARIANT Then Result = VariantFn("str", v, "", Node, Ty, TempSlot): Exit Function
    If vty = TY_STRING Then v = Convert(v, vty, TY_DOUBLE, ex(1)): vty = TY_DOUBLE
    v = ToStringValue(v, vty, ts, ex(1))
    If mProcFailed Then Exit Function
    TempSlot = ts
    Result = v
    If vty = TY_BOOLEAN Or vty = TY_DATE Then Exit Function
    t = NewTempSlot()
    CheckStatus RuntimeCallRaw("StrSpaced", "i64 " & PtrToInt(v), t)
    v = NewTmp(): Emit v & " = load ptr, ptr " & t & ", align 8"
    TempSlot = t
    Result = v
End Function

' Hex and Oct (11-numbers.md): the digits of an Integer, Boolean, Long, LongLong or Byte are those of its own
' bits. A fraction or a text becomes a whole number first, of 32 bits when it fits a Long, else of 64.
Private Function GenHex(ByVal Nm As String, ByVal Pi As Long, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByRef Result As String) As Boolean
    Dim ex() As Long, seq() As Long, pnode() As Long, n As Long, v As String, vty As Long, ts As String, bits As Long, db As Long
    GenHex = True
    Ty = TY_STRING: Result = "null"
    If Not MatchArgs(c.Module(c.ProcModule(Pi)), c.ProcNode(Pi), m.B(Node), 0, Node, ex, seq, pnode, n) Then Exit Function
    If ex(1) = 0 Then GenHex = False: Exit Function      ' left out: the procedure reports it
    If m.Kind(ex(1)) = ND_MISSING Then GenHex = False: Exit Function
    v = Eval(ex(1), vty, ts)
    If (c.IsClassType(vty) Or vty = TY_NOTHING) And Not mProcFailed Then v = DefaultValue(v, vty, ex(1), vty, ts)
    If mProcFailed Then Exit Function
    If vty = TY_VARIANT Then Result = VariantFn(Nm, v, "", Node, Ty, TempSlot): Exit Function
    Select Case vty
    Case TY_BYTE: bits = 8
    Case TY_INTEGER, TY_BOOLEAN: bits = 16
    Case TY_LONG: bits = 32
    Case TY_LONGLONG: bits = 64
    End Select
    If vty = TY_BOOLEAN Then vty = TY_INTEGER       ' the same bits
    db = 4
    If Nm = "oct" Then db = 3
    If vty = TY_LONG128 Then
        TempSlot = NewTempSlot()
        CheckStatus RuntimeCallRaw("L128ToBits", "i128 " & v & ", i32 " & db, TempSlot)
        Result = NewTmp(): Emit Result & " = load ptr, ptr " & TempSlot & ", align 8"
        Exit Function
    End If
    v = Convert(v, vty, TY_LONGLONG, ex(1))
    If mProcFailed Then Exit Function
    TempSlot = NewTempSlot()
    CheckStatus RuntimeCallRaw("StrFromBits", "i64 " & v & ", i32 " & bits & ", i32 " & db, TempSlot)
    Result = NewTmp(): Emit Result & " = load ptr, ptr " & TempSlot & ", align 8"
End Function

' Len(X) or LenB(X): of a String its length; of a number the size of its type; of a user-defined type
' its packed size (Len) or its size in memory (LenB), worked out without evaluating it.
Private Function GenLen(ByVal X As Long, ByVal Bytes As Boolean, ByRef Ty As Long) As String
    Dim xty As Long, v As String, ts As String, rs As String, r As String, h As String
    Ty = TY_LONGLONG
    GenLen = "0"
    xty = TypeOfNode(X)
    If Not c.IsUdtType(xty) And Not c.IsArrayType(xty) And Not c.IsClassType(xty) Then
        v = Eval(X, xty, ts)
        If mProcFailed Then Exit Function
    End If
    If xty = TY_STRING Then
        mTmp = mTmp + 1
        rs = "%res." & mTmp
        mAlloca.AppendLine "  " & rs & " = alloca i64, align 8"
        CheckStatus RuntimeCallRaw("StrLenB", "i64 " & PtrToInt(v), rs)
        r = NewTmp(): Emit r & " = load i64, ptr " & rs & ", align 8"
        If Bytes Then GenLen = r: Exit Function
        h = NewTmp(): Emit h & " = lshr i64 " & r & ", 1"
        GenLen = h
    ElseIf c.IsUdtType(xty) Then
        If Bytes Then GenLen = CStr(c.UdtSize(xty - TY_UDT)) Else GenLen = CStr(c.UdtLen(xty - TY_UDT))
    ElseIf IsNum(xty) Then
        GenLen = CStr(c.StoreSize(xty))
    Else
        Err1 X, "Len and LenB need a String, a number or a user-defined type (" & AType(xty) & " is given)"
    End If
End Function

' String(Number, Character): Character a String (its first character) or a character code (as Chr).
Private Function GenRepeat(ByVal NumberNode As Long, ByVal CharNode As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByVal Node As Long) As String
    Dim n As String, nty As Long, nts As String, v As String, vty As Long, vts As String
    Ty = TY_STRING
    n = Eval(NumberNode, nty, nts)
    If mProcFailed Then Exit Function
    n = Convert(n, nty, TY_LONGLONG, NumberNode)
    If mProcFailed Then Exit Function
    v = Eval(CharNode, vty, vts)
    If mProcFailed Then Exit Function
    GenRepeat = RepeatOf(n, v, vty, CharNode, Ty, TempSlot, Node)
End Function

' String(Character:=c, Number:=n): the character is worked out first, as written.
Private Function GenRepeatSwapped(ByVal NumberNode As Long, ByVal CharNode As Long, ByRef Ty As Long, ByRef TempSlot As String, _
    ByVal Node As Long) As String
    Dim n As String, nty As Long, nts As String, v As String, vty As Long, vts As String
    Ty = TY_STRING
    v = Eval(CharNode, vty, vts)
    If mProcFailed Then Exit Function
    Stabilize v, vty, vts, CharNode, NumberNode
    n = Eval(NumberNode, nty, nts)
    If mProcFailed Then Exit Function
    n = Convert(n, nty, TY_LONGLONG, NumberNode)
    If mProcFailed Then Exit Function
    GenRepeatSwapped = RepeatOf(n, v, vty, CharNode, Ty, TempSlot, Node)
End Function

' N (an i64) copies of the first character of the String V, or of the character with the code V.
Private Function RepeatOf(ByVal N As String, ByVal V As String, ByVal VTy As Long, ByVal CharNode As Long, _
    ByRef Ty As Long, ByRef TempSlot As String, ByVal Node As Long) As String
    Dim sl As String, r As String
    If IsObj(VTy) Then V = DefaultValue(V, VTy, CharNode, VTy, sl)
    If mProcFailed Then Exit Function
    If VTy = TY_VARIANT Then RepeatOf = VariantFn("string", V, N, Node, Ty, TempSlot): Exit Function
    sl = NewTempSlot()
    If VTy = TY_STRING Then
        CheckStatus RuntimeCallRaw("StrRepeatFirst", "i64 " & N & ", i64 " & PtrToInt(V), sl)
    Else
        V = Convert(V, VTy, TY_LONGLONG, CharNode)
        If mProcFailed Then Exit Function
        CheckStatus RuntimeCallRaw("StrRepeatCode", "i64 " & N & ", i64 " & V, sl)
    End If
    r = NewTmp(): Emit r & " = load ptr, ptr " & sl & ", align 8"
    TempSlot = sl
    RepeatOf = r
End Function

Private Function EvalVarPtr(ByVal Node As Long, ByRef Ty As Long) As String
    Dim slot As String, sty As Long
    Ty = TY_LONGLONG
    Dim vx() As Long
    If m.B(Node) = 0 Then Err1 Node, "VarPtr needs a variable": EvalVarPtr = "0": Exit Function
    If Not BuiltinArgs(m.B(Node), "ptr", "VarPtr", Node, vx) Then EvalVarPtr = "0": Exit Function
    If c.Bare Then
        If BareArrayAt(vx(1), slot) Then EvalVarPtr = PtrToInt(slot): Exit Function
    End If
    If Not LValueOf(vx(1), slot, sty) Then EvalVarPtr = "0": Exit Function
    EvalVarPtr = PtrToInt(slot)
End Function

' std-lib: ObjForeign(P): the object at P (not 0) is one of another program (its vtable has another Release than UBE's).
Private Function EvalForeign(ByVal Node As Long, ByRef Ty As Long) As String
    Dim v As String, t As Long, ts As String, p As String, q As String
    Ty = TY_BOOLEAN
    EvalForeign = "0"
    If c.ComLevel = 0 Then Exit Function
    v = Eval(m.A(m.B(Node)), t, ts)
    If mProcFailed Then Exit Function
    p = NewTmp(): Emit p & " = inttoptr i64 " & v & " to ptr"
    q = LoadPtr(p)
    p = NewTmp(): Emit p & " = getelementptr inbounds i8, ptr " & q & ", i64 16"
    q = LoadPtr(p)
    p = NewTmp(): Emit p & " = icmp ne ptr " & q & ", " & ComSymbol("ComRelease")
    EvalForeign = NewTmp(): Emit EvalForeign & " = select i1 " & p & ", i16 -1, i16 0"
End Function

' std-lib: ComCall(P, Slot, arguments): calls slot number Slot of the vtable of the COM object at P; with Slot -1 the function at P.
' The arguments are LongLongs, or Singles, Doubles and Dates, which go as such; the value is a Long.
Private Function EvalComCall(ByVal Node As Long, ByRef Ty As Long) As String
    Dim a As Long, v As String, t As Long, ts As String, k As Long, obj As String, fn As String, args As String
    Ty = TY_LONG
    EvalComCall = "0"
    a = m.B(Node)
    Do While a <> 0
        v = Eval(m.A(a), t, ts)
        If mProcFailed Then Exit Function
        If k = 1 And v = "-1" Then fn = obj
        If k = 1 And v = "0" And m.ModuleName <> "SysCom" Then NeedCom        ' (an object is asked for an interface: it may be the program's own)
        If k < 2 Or Not (t = TY_SINGLE Or t = TY_DOUBLE Or t = TY_DATE) Then v = Convert(v, t, TY_LONGLONG, Node): t = TY_LONGLONG
        If mProcFailed Then Exit Function
        If k = 0 Then
            obj = NewTmp(): Emit obj & " = inttoptr i64 " & v & " to ptr"
        ElseIf k = 1 Then
            If fn = "" Then
                args = "ptr " & obj
                fn = NewTmp(): Emit fn & " = getelementptr inbounds ptr, ptr " & LoadPtr(obj) & ", i64 " & v
                fn = LoadPtr(fn)
            End If
        Else
            If args <> "" Then args = args & ", "
            args = args & IrType(t) & " " & v
        End If
        k = k + 1
        a = m.NextNode(a)
    Loop
    EvalComCall = NewTmp(): Emit EvalComCall & " = call i32 " & fn & "(" & args & ")"
End Function

' What is made needs COM (compiler/DESIGN.md "COM", what a program pays).
Private Sub NeedCom()
    If c.ComLevel < 2 Then Want WANT_COM, mIdx
End Sub

' AtomicAdd(Target, Value), AtomicExchange(Target, Value), AtomicCompareExchange(Target, New, Comparand)
Private Function EvalAtomic(ByVal Node As Long, ByVal Name As String, ByRef Ty As Long) As String
    Dim a As Long, slot As String, sty As Long, v1 As String, v2 As String, t As Long, ts As String, r As String
    a = m.B(Node)
    If a = 0 Then Err1 Node, "a variable is needed": Exit Function
    ' the target is ByRef: an array element is locked while the values are worked out
    Dim isElem As Boolean, memName As String
    If (m.IsLibrary Or c.Bare) And m.Kind(m.A(a)) = ND_INDEX Then
        If m.Kind(m.A(m.A(a))) = ND_NAME Then memName = LCase$(m.Text(m.A(m.A(a))))
        If memName <> "memlong" And memName <> "memlonglong" Then memName = ""
    End If
    If memName = "" Then
        If m.Kind(m.A(a)) = ND_INDEX Then isElem = IsElementRef(m.A(a), True)
        If IsUdtMember(m.A(a)) Then isElem = True
    End If
    If m.IsLibrary = False And memName <> "" Then If Not LowName(memName) Then memName = ""
    If memName <> "" Then
        ' std-lib: MemLong(address) or MemLongLong(address), a place in raw memory
        Dim mav As String, maty As Long, mats As String
        If m.B(m.A(a)) = 0 Then Err1 Node, "an address is needed": Exit Function
        mav = Eval(m.A(m.B(m.A(a))), maty, mats)
        mav = Convert(mav, maty, TY_LONGLONG, Node)
        If mProcFailed Then Exit Function
        slot = NewTmp(): Emit slot & " = inttoptr i64 " & mav & " to ptr"
        If memName = "memlong" Then sty = TY_LONG Else sty = TY_LONGLONG
    ElseIf isElem Then
        If Not PlaceType(m.A(a), sty) Then Err1 Node, "the target must be a Long or LongLong variable": Exit Function
        slot = PlaceAddr(m.A(a), sty, True)
        If mProcFailed Then Exit Function
    ElseIf Not LValueOf(m.A(a), slot, sty) Then
        Exit Function
    End If
    If sty <> TY_LONG And sty <> TY_LONGLONG Then Err1 Node, "the target must be a Long or LongLong variable": Exit Function
    a = m.NextNode(a)
    If a = 0 Then Err1 Node, "a value is needed": Exit Function
    v1 = Eval(m.A(a), t, ts): v1 = ConvertWrap(v1, t, sty, Node)
    Ty = sty
    Select Case Name
    Case "atomicadd"
        If v1 = "0" And m.IsLibrary Then
            ' std-lib reads its tables' addresses this way: a plain load on x86, no locked add
            r = NewTmp(): Emit r & " = load atomic " & IrType(sty) & ", ptr " & slot & " seq_cst, align " & BytesOf4or8(sty)
            EvalAtomic = r
            Exit Function
        End If
        r = NewTmp(): Emit r & " = atomicrmw add ptr " & slot & ", " & IrType(sty) & " " & v1 & " seq_cst"
        Dim s As String
        s = NewTmp(): Emit s & " = add " & IrType(sty) & " " & r & ", " & v1
        EvalAtomic = s
    Case "atomicexchange"
        r = NewTmp(): Emit r & " = atomicrmw xchg ptr " & slot & ", " & IrType(sty) & " " & v1 & " seq_cst"
        EvalAtomic = r
    Case "atomiccompareexchange"
        a = m.NextNode(a)
        If a = 0 Then Err1 Node, "a comparand is needed": Exit Function
        v2 = Eval(m.A(a), t, ts): v2 = ConvertWrap(v2, t, sty, Node)
        Dim pr As String
        pr = NewTmp(): Emit pr & " = cmpxchg ptr " & slot & ", " & IrType(sty) & " " & v2 & ", " & IrType(sty) & " " & v1 & " seq_cst seq_cst"
        r = NewTmp(): Emit r & " = extractvalue { " & IrType(sty) & ", i1 } " & pr & ", 0"
        EvalAtomic = r
    End Select
End Function

' The bytes of a Long or LongLong.
Private Function BytesOf4or8(ByVal Ty As Long) As Long
    If Ty = TY_LONG Then BytesOf4or8 = 4 Else BytesOf4or8 = 8
End Function

' std-lib's operations on the bits of numbers from 0 up to 2^63 - 1, a few instructions each:
' MulHigh(A, B) = A * B \ 2^62 (A and B up to 2^62), MulLow(A, B) = the lower 62 bits of A * B, ShiftLeft(V, S) =
' the lower 62 bits of V * 2^S, ShiftRight(V, S) = V \ 2^S (S from 0 to 63), BitLength(V) = the number of bits.
Private Function EvalBits(ByVal Node As Long, ByVal Name As String, ByRef Ty As Long) As String
    Dim a As Long, v(1) As String, i As Long, need As Long, t As Long, ts As String, r As String, x As String, y As String
    a = m.B(Node)
    Do While a <> 0 And i < 2
        v(i) = Eval(m.A(a), t, ts)
        If i = 0 Then Ty = c.WholeBeside(t)
        v(i) = Convert(v(i), t, Ty, Node)
        If mProcFailed Then Exit Function
        i = i + 1
        a = m.NextNode(a)
    Loop
    need = 2
    If Name = "bitlength" Then need = 1
    If a <> 0 Or i <> need Then Err1 Node, "wrong number of arguments for " & Name: Exit Function
    If Ty = TY_LONG128 Then
        ' all 128 bits (Long128s)
        Select Case Name
        Case "shiftleft": r = NewTmp(): Emit r & " = shl i128 " & v(0) & ", " & v(1)
        Case "shiftright": r = NewTmp(): Emit r & " = lshr i128 " & v(0) & ", " & v(1)
        Case Else: Err1 Node, Name & " does not take a Long128"
        End Select
        EvalBits = r
        Exit Function
    End If
    Select Case Name
    Case "mulhigh"
        x = NewTmp(): Emit x & " = zext i64 " & v(0) & " to i128"
        y = NewTmp(): Emit y & " = zext i64 " & v(1) & " to i128"
        r = NewTmp(): Emit r & " = mul nuw i128 " & x & ", " & y
        x = NewTmp(): Emit x & " = lshr i128 " & r & ", 62"
        r = NewTmp(): Emit r & " = trunc i128 " & x & " to i64"
    Case "mullow"
        x = NewTmp(): Emit x & " = mul i64 " & v(0) & ", " & v(1)
        r = NewTmp(): Emit r & " = and i64 " & x & ", 4611686018427387903"
    Case "shiftleft"
        x = NewTmp(): Emit x & " = shl i64 " & v(0) & ", " & v(1)
        r = NewTmp(): Emit r & " = and i64 " & x & ", 4611686018427387903"
    Case "shiftright"
        r = NewTmp(): Emit r & " = lshr i64 " & v(0) & ", " & v(1)
    Case "bitlength"
        If InStr(mDeclared, "|llvm.ctlz.i64|") = 0 Then
            mDeclared = mDeclared & "llvm.ctlz.i64|"
            mOut.AppendLine "declare i64 @llvm.ctlz.i64(i64, i1)"
        End If
        x = NewTmp(): Emit x & " = call i64 @llvm.ctlz.i64(i64 " & v(0) & ", i1 false)"
        r = NewTmp(): Emit r & " = sub i64 64, " & x
    End Select
    EvalBits = r
End Function

' For the atomic functions: overflow wraps around, never an error (03-threads.md).
Private Function ConvertWrap(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim w As String, t As String
    If FromTy = ToTy Then ConvertWrap = V: Exit Function
    w = Convert(V, FromTy, TY_LONGLONG, Node)
    If ToTy = TY_LONGLONG Then ConvertWrap = w: Exit Function
    t = NewTmp(): Emit t & " = trunc i64 " & w & " to " & IrType(ToTy)
    ConvertWrap = t
End Function

Private Function EvalUnary(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim v As String, vty As Long, w As String, r As String
    Select Case m.Text(Node)
    Case "paren"
        EvalUnary = Eval(m.A(Node), Ty, TempSlot)
    Case "-"
        If m.Kind(m.A(Node)) = ND_NUM And m.TypeId(m.A(Node)) <> TY_NONE And m.TypeId(m.A(Node)) <> TY_DATE Then
            Ty = m.TypeId(m.A(Node))
            If Ty = TY_CURRENCY Then
                EvalUnary = Negate(m.Text(m.A(Node)))
            Else
                EvalUnary = NumOperand(SfNegate(m.Text(m.A(Node))), Ty)
            End If
            Exit Function
        ElseIf m.Kind(m.A(Node)) = ND_NUM And m.TypeId(m.A(Node)) = TY_NONE Then
            ' -literal is one number (so the smallest values can be written)
            Dim negDigits As String
            negDigits = Negate(m.Text(m.A(Node)))
            EvalUnary = NumLiteral(negDigits, m.Text2(m.A(Node)), Ty, Node)
            Exit Function
        End If
        v = Eval(m.A(Node), vty, TempSlot)
        If c.IsClassType(vty) Or vty = TY_NOTHING Then v = DefaultValue(v, vty, Node, vty, TempSlot)
        If vty = TY_VARIANT Then EvalUnary = VariantUnary("VarNeg", v, Ty, TempSlot): Exit Function
        If vty = TY_STRING Then v = Convert(v, vty, TY_DOUBLE, m.A(Node)): vty = TY_DOUBLE: TempSlot = ""
        If IsFloat(vty) Then
            r = NewTmp(): Emit r & " = fneg " & IrType(vty) & " " & v
            Ty = vty
            EvalUnary = r
            If Ty = TY_DATE Then EvalUnary = Convert(r, TY_DOUBLE, TY_DATE, Node)
            Exit Function
        End If
        If vty = TY_CURRENCY Then EvalUnary = ArithChecked("sub", "0", v): Ty = vty: Exit Function
        If vty = TY_DECIMAL Then
            ' (0 with a sign is 0 everywhere)
            r = NewTmp(): Emit r & " = xor i128 " & v & ", 2147483648"
            Ty = vty
            EvalUnary = r
            Exit Function
        End If
        If vty = TY_LONG128 Then EvalUnary = Long128Arith("-", "0", v): Ty = vty: Exit Function
        If Not IsInt(vty) Then Err1 Node, "minus needs a number": Ty = TY_LONG: EvalUnary = "0": Exit Function
        w = Convert(v, vty, TY_LONGLONG, Node)
        EvalUnary = ArithChecked("sub", "0", w)
        Ty = TY_LONGLONG
    Case "not"
        v = Eval(m.A(Node), vty, TempSlot)
        If c.IsClassType(vty) Or vty = TY_NOTHING Then v = DefaultValue(v, vty, Node, vty, TempSlot)
        If vty = TY_VARIANT Then EvalUnary = VariantUnary("VarNot", v, Ty, TempSlot): Exit Function
        If c.HasFraction(vty) Or vty = TY_STRING Then v = Convert(v, vty, TY_LONGLONG, m.A(Node)): vty = TY_LONGLONG: TempSlot = ""
        If Not IsInt(vty) And vty <> TY_LONG128 Then Err1 Node, "Not needs a number or Boolean": Ty = TY_LONG: EvalUnary = "0": Exit Function
        r = NewTmp()
        Emit r & " = xor " & IrType(vty) & " " & v & ", -1"
        Ty = vty
        EvalUnary = r
    End Select
End Function

' ---- operators with a Variant operand (std-lib's VariantOps; compiler/DESIGN.md "Variants")

' The number of a comparison for VariantOps: 1 =, 2 <>, 3 <, 4 >, 5 <=, 6 >=; 0 for another operator.
Private Function CompareNumber(ByVal Op As String) As Long
    Select Case Op
    Case "=": CompareNumber = 1
    Case "<>": CompareNumber = 2
    Case "<": CompareNumber = 3
    Case ">": CompareNumber = 4
    Case "<=": CompareNumber = 5
    Case ">=": CompareNumber = 6
    End Select
End Function

' The address of an operand as a Variant: a Variant's own, else a temporary's with the value.
Private Function VariantOperand(ByVal V As String, ByVal Ty As Long, ByVal TempSlot As String, ByVal Node As Long) As String
    If Ty < 0 Or c.IsUdtType(Ty) Then Err1 Node, AType(Ty) & " cannot be used in a calculation": Exit Function
    If Ty = TY_VARIANT Then VariantOperand = V Else VariantOperand = HoldVariant(V, Ty, TempSlot, Node)
End Function

' A Op B where one of them is a Variant: a Variant. A comparison that GenCondition marked (MarkTests) gives a Boolean,
' False for Null.
Private Function VariantBinary(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal SA As String, ByVal B As String, _
    ByVal TB As Long, ByVal SB As String, ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim args As String, k As Long, fn As String
    k = CompareNumber(Op)
    If k > 0 And InStr(mTests, "|" & Node & "|") > 0 Then
        VariantBinary = VariantTest(Op, A, TA, SA, B, TB, SB, Node)
        Ty = TY_BOOLEAN
        Exit Function
    End If
    A = VariantOperand(A, TA, SA, m.A(Node))
    B = VariantOperand(B, TB, SB, m.B(Node))
    If mProcFailed Then Exit Function
    args = ", i64 " & PtrToInt(A) & ", i64 " & PtrToInt(B)
    If k > 0 Then
        fn = ForText("VarCompare", "VarCompareText")
        args = args & ", i32 " & k & ", i32 " & TypedMark(TA, TB)
    Else
        Select Case Op
        Case "+": fn = "VarAdd"
        Case "-": fn = "VarSub"
        Case "*": fn = "VarMul"
        Case "/": fn = "VarDiv"
        Case "\": fn = "VarIdiv"
        Case "mod": fn = "VarMod"
        Case "^": fn = "VarPow"
        Case "&": fn = "VarCat"
        Case "like": fn = ForText("VarLike", "VarLikeText")
        Case Else
            fn = "VarLogic"
            Select Case Op
            Case "and": k = 10
            Case "or": k = 11
            Case "xor": k = 12
            Case "eqv": k = 13
            Case "imp": k = 14
            Case Else: Err1 Node, "the operator " & Op & " is not supported yet": Exit Function
            End Select
            args = args & ", i32 " & k
        End Select
    End If
    TempSlot = NewTempSlot(SK_VARIANT)
    CheckStatus RuntimeCallRaw(fn, "i64 " & PtrToInt(TempSlot) & args, "")
    Ty = TY_VARIANT
    VariantBinary = TempSlot
End Function

' Which operand of a comparison is no Variant: 1 the left, 2 the right.
Private Function TypedMark(ByVal TA As Long, ByVal TB As Long) As Long
    If TA <> TY_VARIANT Then TypedMark = 1
    If TB <> TY_VARIANT Then TypedMark = TypedMark + 2
End Function

' A Boolean (i16): whether A Op B holds, a comparison where one of them is a Variant; False for Null.
Private Function VariantTest(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal SA As String, ByVal B As String, _
    ByVal TB As Long, ByVal SB As String, ByVal Node As Long) As String
    A = VariantOperand(A, TA, SA, Node)
    B = VariantOperand(B, TB, SB, Node)
    If mProcFailed Then VariantTest = "0": Exit Function
    VariantTest = RuntimeValue(ForText("VarTest", "VarTestText"), "i64 " & PtrToInt(A) & ", i64 " & PtrToInt(B) & ", i32 " & CompareNumber(Op) & _
        ", i32 " & TypedMark(TA, TB), "i16")
End Function

' Marks the comparisons that decide the condition Node: the test itself and those joined by And and Or. In a condition
' Null counts as False, and so it does as an operand of And and Or: they need no Variant for their result.
Private Sub MarkTests(ByVal Node As Long)
    If m.Kind(Node) = ND_UNARY Then
        If m.Text(Node) = "paren" Then MarkTests m.A(Node)
    ElseIf m.Kind(Node) = ND_BINARY Then
        If m.Text(Node) = "and" Or m.Text(Node) = "or" Then
            MarkTests m.A(Node)
            MarkTests m.B(Node)
        ElseIf CompareNumber(m.Text(Node)) > 0 Then
            mTests = mTests & Node & "|"
        End If
    End If
End Sub

' VarNeg or VarNot (Name) of the Variant at V.
Private Function VariantUnary(ByVal Name As String, ByVal V As String, ByRef Ty As Long, ByRef TempSlot As String) As String
    TempSlot = NewTempSlot(SK_VARIANT)
    CheckStatus RuntimeCallRaw(Name, "i64 " & PtrToInt(TempSlot) & ", i64 " & PtrToInt(V), "")
    Ty = TY_VARIANT
    VariantUnary = TempSlot
End Function

Private Sub NeedOverflow(ByVal Op As String, Optional ByVal It As String = "i64")
    If InStr(mDeclared, "|llvm.s" & Op & "." & It & "|") > 0 Then Exit Sub
    mOut.AppendLine "declare { " & It & ", i1 } @llvm.s" & Op & ".with.overflow." & It & "(" & It & ", " & It & ")"
    mDeclared = mDeclared & "llvm.s" & Op & "." & It & "|"
End Sub

' A Op B (add, sub, mul; i128: not mul, which would need a library) of the LLVM type It. Bad: an i1, whether it does not fit.
Private Function Overflowing(ByVal Op As String, ByVal It As String, ByVal A As String, ByVal B As String, ByRef Bad As String) As String
    Dim pr As String
    NeedOverflow Op, It
    pr = NewTmp(): Emit pr & " = call { " & It & ", i1 } @llvm.s" & Op & ".with.overflow." & It & "(" & It & " " & A & ", " & It & " " & B & ")"
    Bad = NewTmp(): Emit Bad & " = extractvalue { " & It & ", i1 } " & pr & ", 1"
    Overflowing = NewTmp(): Emit Overflowing & " = extractvalue { " & It & ", i1 } " & pr & ", 0"
End Function

' a op b in 64 bits with error 6 on overflow. Op: add, sub, mul. (Not in std-lib's MathCore and Decimals: their numbers have
' room by design, and the tests would take a third of the time.)
Private Function ArithChecked(ByVal Op As String, ByVal A As String, ByVal B As String) As String
    Dim pr As String, ov As String, r As String
    If m.IsLibrary Then
        If m.ModuleName = "MathCore" Or m.ModuleName = "Decimals" Then
            r = NewTmp(): Emit r & " = " & Op & " i64 " & A & ", " & B
            ArithChecked = r
            Exit Function
        End If
    End If
    NeedOverflow Op
    pr = NewTmp(): Emit pr & " = call { i64, i1 } @llvm.s" & Op & ".with.overflow.i64(i64 " & A & ", i64 " & B & ")"
    ov = NewTmp(): Emit ov & " = extractvalue { i64, i1 } " & pr & ", 1"
    RaiseIf ov, 6
    r = NewTmp(): Emit r & " = extractvalue { i64, i1 } " & pr & ", 0"
    ArithChecked = r
End Function

Private Function EvalBinary(ByVal Node As Long, ByRef Ty As Long, ByRef TempSlot As String) As String
    Dim op As String, a As String, b As String, ta As Long, tb As Long, sa As String, sb As String
    Dim wa As String, wb As String, r As String
    op = m.Text(Node)
    If c.Bare Then If BareText(Node, Ty, EvalBinary) Then Exit Function
    ' an object as an operand (except of Is) is its default member's value, read before the next operand
    a = Eval(m.A(Node), ta, sa)
    If op <> "is" And (c.IsClassType(ta) Or ta = TY_NOTHING) And Not mProcFailed Then a = DefaultValue(a, ta, m.A(Node), ta, sa)
    If mProcFailed Then Ty = TY_LONG: EvalBinary = "0": Exit Function
    ' a borrowed String or object that the right operand might free: copy or hold it first
    Stabilize a, ta, sa, m.A(Node), m.B(Node)
    If mProcFailed Then Ty = TY_LONG: EvalBinary = "0": Exit Function
    b = Eval(m.B(Node), tb, sb)
    If op <> "is" And (c.IsClassType(tb) Or tb = TY_NOTHING) And Not mProcFailed Then b = DefaultValue(b, tb, m.B(Node), tb, sb)
    If mProcFailed Then Ty = TY_LONG: EvalBinary = "0": Exit Function
    If ta < 0 Or tb < 0 Then
        Err1 Node, "a whole array cannot be used with the operator " & op & " (an element can: a(i))"
        Ty = TY_LONG: EvalBinary = "0": Exit Function
    End If
    If c.IsUdtType(ta) Or c.IsUdtType(tb) Then
        Err1 Node, "a user-defined type cannot be used with the operator " & op & " (a member of it can: x.Name)"
        Ty = TY_LONG: EvalBinary = "0": Exit Function
    End If
    If (ta = TY_VARIANT Or tb = TY_VARIANT) And mChosenCount > 0 Then TakeChosen op, a, ta, b, tb
    If (ta = TY_VARIANT Or tb = TY_VARIANT) And op <> "is" Then
        EvalBinary = VariantBinary(op, a, ta, sa, b, tb, sb, Node, Ty, TempSlot)
        If mProcFailed Then Ty = TY_LONG: EvalBinary = "0"
        Exit Function
    End If
    If ta = TY_STRING Or tb = TY_STRING Then
        ' a String where a number is wanted
        Dim tn As Long
        tn = c.TextOperand(op, ta, tb)
        If tn <> TY_NONE Then
            If ta = TY_STRING Then a = Convert(a, ta, tn, m.A(Node)): ta = tn
            If tb = TY_STRING Then b = Convert(b, tb, tn, m.B(Node)): tb = tn
            If mProcFailed Then Ty = TY_LONG: EvalBinary = "0": Exit Function
        End If
    End If
    Select Case op
    Case "is"
        Ty = TY_BOOLEAN
        EvalBinary = EvalIs(a, ta, b, tb, Node)
        Exit Function
    Case "&"
        a = ToStringValue(a, ta, sa, m.A(Node))
        b = ToStringValue(b, tb, sb, m.B(Node))
        If mProcFailed Then Exit Function
        Dim t As String
        t = NewTempSlot()
        CheckStatus RuntimeCallRaw("StrConcat", "i64 " & PtrToInt(a) & ", i64 " & PtrToInt(b), t)
        r = NewTmp()
        Emit r & " = load ptr, ptr " & t & ", align 8"
        TempSlot = t
        Ty = TY_STRING
        EvalBinary = r
        Exit Function
    Case "like"
        ' text Like pattern (binary compare; a number is its text)
        a = ToStringValue(a, ta, sa, m.A(Node))
        b = ToStringValue(b, tb, sb, m.B(Node))
        If mProcFailed Then Exit Function
        Dim ls As String
        mTmp = mTmp + 1
        ls = "%like." & mTmp
        mAlloca.AppendLine "  " & ls & " = alloca i16, align 2"
        CheckStatus RuntimeCallRaw(ForText("StrLike", "TextLike"), "i64 " & PtrToInt(a) & ", i64 " & PtrToInt(b), ls)
        r = NewTmp(): Emit r & " = load i16, ptr " & ls & ", align 2"
        Ty = TY_BOOLEAN
        EvalBinary = r
        Exit Function
    Case "=", "<>", "<", ">", "<=", ">="
        Dim pred As String, cmp As String
        pred = CmpPred(op)
        If ta = TY_STRING And tb = TY_STRING Then
            Dim cs As String, cv As String
            mTmp = mTmp + 1
            cs = "%cmp." & mTmp
            mAlloca.AppendLine "  " & cs & " = alloca i32, align 4"
            CheckStatus RuntimeCallRaw(ForText("StrCompare", "TextCompare"), "i64 " & PtrToInt(a) & ", i64 " & PtrToInt(b), cs)
            cv = NewTmp(): Emit cv & " = load i32, ptr " & cs & ", align 4"
            cmp = NewTmp(): Emit cmp & " = icmp " & pred & " i32 " & cv & ", 0"
        ElseIf IsNum(ta) And IsNum(tb) Then
            cmp = NumCompare(op, a, ta, b, tb, c.CompareType(ta, tb), m.A(Node), m.B(Node))
        Else
            Err1 Node, "comparing " & AType(ta) & " with " & AType(tb) & " is not supported yet"
            Ty = TY_BOOLEAN: EvalBinary = "0": Exit Function
        End If
        r = NewTmp(): Emit r & " = select i1 " & cmp & ", i16 -1, i16 0"
        Ty = TY_BOOLEAN
        EvalBinary = r
        Exit Function
    End Select
    If IsNum(ta) And IsNum(tb) Then
        If op = "/" Or ((op = "+" Or op = "-" Or op = "*") And (c.HasFraction(ta) Or c.HasFraction(tb))) Then
            Ty = c.FractionResult(op, ta, tb)
            If Ty = TY_DECIMAL Then
                a = Convert(a, ta, Ty, m.A(Node))
                b = Convert(b, tb, Ty, m.B(Node))
                If mProcFailed Then Exit Function
                Select Case op
                Case "+": r = "DecAdd"
                Case "-": r = "DecSub"
                Case "*": r = "DecMul"
                Case Else: r = "DecDiv"
                End Select
                EvalBinary = RuntimeValue(r, "i128 " & a & ", i128 " & b, "i128")
            ElseIf Ty = TY_CURRENCY Then
                EvalBinary = CurrencyArith(op, a, ta, b, tb, Node)
            ElseIf Ty = TY_DATE Then
                a = Convert(a, ta, TY_DOUBLE, m.A(Node))
                b = Convert(b, tb, TY_DOUBLE, m.B(Node))
                If mProcFailed Then Exit Function
                EvalBinary = Convert(FloatArith(op, a, TY_DOUBLE, b, TY_DOUBLE, TY_DOUBLE, Node), TY_DOUBLE, TY_DATE, Node)
            Else
                EvalBinary = FloatArith(op, a, ta, b, tb, Ty, Node)
            End If
            Exit Function
        End If
        If op = "^" Then
            ' (2 ^ n, 256 ^ n ... with a whole n are exact, and need none of the power's mathematics)
            r = ""
            If Not c.HasFraction(ta) And Not c.HasFraction(tb) And tb <> TY_LONG128 Then
                Select Case a
                Case "2": r = "1"
                Case "4": r = "2"
                Case "8": r = "3"
                Case "16": r = "4"
                Case "64": r = "6"
                Case "256": r = "8"
                End Select
            End If
            If r <> "" Then
                b = Convert(b, tb, TY_LONGLONG, m.B(Node))
                If mProcFailed Then Exit Function
                EvalBinary = RuntimeValue("TwoTo", "i64 " & b & ", i64 " & r, "double")
                Ty = TY_DOUBLE
                Exit Function
            End If
            ' (one operand after the other: both conversions can fail)
            a = Convert(a, ta, TY_DOUBLE, m.A(Node))
            If b = "2" And Not c.HasFraction(tb) Then
                If mProcFailed Then Exit Function
                Ty = TY_DOUBLE
                EvalBinary = FloatArith("*", a, TY_DOUBLE, a, TY_DOUBLE, TY_DOUBLE, Node)
                Exit Function
            End If
            b = Convert(b, tb, TY_DOUBLE, m.B(Node))
            If mProcFailed Then Exit Function
            EvalBinary = RuntimeValue("Power", "double " & a & ", double " & b, "double")
            Ty = TY_DOUBLE
            Exit Function
        Else
            ' \, Mod and the logical operators: a fraction is rounded half to even to a LongLong (beside a Long128 to one)
            If c.HasFraction(ta) Then a = Convert(a, ta, c.WholeBeside(tb), m.A(Node)): ta = c.WholeBeside(tb)
            If c.HasFraction(tb) Then b = Convert(b, tb, c.WholeBeside(ta), m.B(Node)): tb = c.WholeBeside(ta)
        End If
        If ta = TY_LONG128 Or tb = TY_LONG128 Then
            Ty = TY_LONG128
            a = Convert(a, ta, Ty, m.A(Node))
            b = Convert(b, tb, Ty, m.B(Node))
            If mProcFailed Then Exit Function
            EvalBinary = Long128Arith(op, a, b)
            Exit Function
        End If
    End If
    If Not (IsInt(ta) And IsInt(tb)) Then
        If op = "+" And ta = TY_STRING And tb = TY_STRING Then
            Dim t2 As String
            t2 = NewTempSlot()
            CheckStatus RuntimeCallRaw("StrConcat", "i64 " & PtrToInt(a) & ", i64 " & PtrToInt(b), t2)
            r = NewTmp()
            Emit r & " = load ptr, ptr " & t2 & ", align 8"
            TempSlot = t2
            Ty = TY_STRING
            EvalBinary = r
            Exit Function
        End If
        Err1 Node, "the operator " & op & " with " & AType(ta) & " and " & AType(tb) & " is not supported yet"
        Ty = TY_LONG: EvalBinary = "0": Exit Function
    End If
    wa = Convert(a, ta, TY_LONGLONG, m.A(Node))
    wb = Convert(b, tb, TY_LONGLONG, m.B(Node))
    Select Case op
    Case "+"
        EvalBinary = ArithChecked("add", wa, wb): Ty = TY_LONGLONG
    Case "-"
        EvalBinary = ArithChecked("sub", wa, wb): Ty = TY_LONGLONG
    Case "*"
        EvalBinary = ArithChecked("mul", wa, wb): Ty = TY_LONGLONG
    Case "\", "mod"
        Dim z As String, mn As String, m1 As String, both As String
        z = NewTmp(): Emit z & " = icmp eq i64 " & wb & ", 0"
        RaiseIf z, 11
        ' result type: Long when both fit a Long, else LongLong (01-language.md)
        If ta = TY_LONGLONG Or tb = TY_LONGLONG Then Ty = TY_LONGLONG Else Ty = TY_LONG
        If op = "\" Then
            mn = NewTmp(): Emit mn & " = icmp eq i64 " & wa & ", -9223372036854775808"
            m1 = NewTmp(): Emit m1 & " = icmp eq i64 " & wb & ", -1"
            both = NewTmp(): Emit both & " = and i1 " & mn & ", " & m1
            RaiseIf both, 6
            r = NewTmp(): Emit r & " = sdiv i64 " & wa & ", " & wb
        Else
            ' x Mod -1 is 0; srem of the smallest value by -1 would trap
            Dim safeB As String
            m1 = NewTmp(): Emit m1 & " = icmp eq i64 " & wb & ", -1"
            safeB = NewTmp(): Emit safeB & " = select i1 " & m1 & ", i64 1, i64 " & wb
            r = NewTmp(): Emit r & " = srem i64 " & wa & ", " & safeB
        End If
        If Ty = TY_LONG Then
            EvalBinary = Convert(r, TY_LONGLONG, TY_LONG, Node)
        Else
            EvalBinary = r
        End If
    Case "and", "or", "xor", "eqv", "imp"
        Dim rt As Long
        If ta = TY_BOOLEAN And tb = TY_BOOLEAN Then
            rt = TY_BOOLEAN
        Else
            rt = c.WiderInt(ta, tb)
        End If
        Select Case op
        Case "and": r = NewTmp(): Emit r & " = and i64 " & wa & ", " & wb
        Case "or": r = NewTmp(): Emit r & " = or i64 " & wa & ", " & wb
        Case "xor": r = NewTmp(): Emit r & " = xor i64 " & wa & ", " & wb
        Case "eqv"
            Dim x As String
            x = NewTmp(): Emit x & " = xor i64 " & wa & ", " & wb
            r = NewTmp(): Emit r & " = xor i64 " & x & ", -1"
        Case "imp"
            Dim na As String
            na = NewTmp(): Emit na & " = xor i64 " & wa & ", -1"
            r = NewTmp(): Emit r & " = or i64 " & na & ", " & wb
        End Select
        Ty = rt
        If rt = TY_LONGLONG Then
            EvalBinary = r
        Else
            Dim tr As String
            tr = NewTmp(): Emit tr & " = trunc i64 " & r & " to " & IrType(rt)
            EvalBinary = tr
        End If
    Case Else
        Err1 Node, "the operator " & op & " is not supported yet"
        Ty = TY_LONG: EvalBinary = "0"
    End Select
End Function

' A op B of two Long128s (every operator that gives one). In std-lib's Long128s + - * are not tested for overflow.
Private Function Long128Arith(ByVal Op As String, ByVal A As String, ByVal B As String) As String
    Dim r As String, bad As String, ins As String, args As String
    args = "i128 " & A & ", i128 " & B
    If m.IsLibrary And m.ModuleName = "Long128s" Then
        Select Case Op
        Case "+": ins = "add"
        Case "-": ins = "sub"
        Case "*": ins = "mul"
        End Select
    End If
    Select Case Op
    Case "+": If ins = "" Then r = Overflowing("add", "i128", A, B, bad)
    Case "-": If ins = "" Then r = Overflowing("sub", "i128", A, B, bad)
    Case "*": If ins = "" Then r = RuntimeValue("L128Mul", args, "i128")
    Case "\": r = RuntimeValue("L128Div", args, "i128")
    Case "mod": r = RuntimeValue("L128Mod", args, "i128")
    Case "and", "or", "xor": ins = Op
    Case "eqv"
        r = NewTmp(): Emit r & " = xor i128 " & A & ", -1"
        A = r
        ins = "xor"
    Case Else
        r = NewTmp(): Emit r & " = xor i128 " & A & ", -1"
        A = r
        ins = "or"
    End Select
    If bad <> "" Then RaiseIf bad, 6
    If ins <> "" Then r = NewTmp(): Emit r & " = " & ins & " i128 " & A & ", " & B
    Long128Arith = r
End Function

' Convert when one of the types is Long128 (std-lib's Long128s).
Private Function ConvertLong128(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim r As String, w As String, bad As String
    If ToTy = TY_LONG128 Then
        If IsFloat(FromTy) Then
            r = RuntimeValue("L128FromDouble", "double " & Convert(V, FromTy, TY_DOUBLE, Node), "i128")
        ElseIf FromTy = TY_DECIMAL Then
            r = RuntimeValue("L128FromDecimal", "i128 " & V, "i128")
        Else
            w = Convert(V, FromTy, TY_LONGLONG, Node)
            r = NewTmp(): Emit r & " = sext i64 " & w & " to i128"
        End If
    ElseIf ToTy = TY_BOOLEAN Then
        w = NewTmp(): Emit w & " = icmp ne i128 " & V & ", 0"
        r = NewTmp(): Emit r & " = select i1 " & w & ", i16 -1, i16 0"
    ElseIf ToTy = TY_DECIMAL Then
        r = RuntimeValue("L128ToDecimal", "i128 " & V, "i128")
    ElseIf ToTy = TY_DOUBLE Then
        r = RuntimeValue("L128ToDouble", "i128 " & V & ", i16 0", "double")
    ElseIf ToTy = TY_SINGLE Then
        r = ConvertFloat(RuntimeValue("L128ToDouble", "i128 " & V & ", i16 -1", "double"), TY_DOUBLE, TY_SINGLE)
    Else
        ' a LongLong first
        w = NewTmp(): Emit w & " = trunc i128 " & V & " to i64"
        r = NewTmp(): Emit r & " = sext i64 " & w & " to i128"
        bad = NewTmp(): Emit bad & " = icmp ne i128 " & r & ", " & V
        RaiseIf bad, 6
        r = Convert(w, TY_LONGLONG, ToTy, Node)
    End If
    ConvertLong128 = r
End Function

' A op B (+ - *) as a Currency (error 6 when it is too large): sums are exact, a product is the exact one
' rounded half to even.
Private Function CurrencyArith(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal B As String, _
    ByVal TB As Long, ByVal Node As Long) As String
    If Op = "*" And TA = TY_CURRENCY And TB = TY_CURRENCY Then
        CurrencyArith = RuntimeValue("CurMul", "i64 " & A & ", i64 " & B, "i64")
        Exit Function
    End If
    If Op = "*" Then
        ' a whole number of times the units
        If TA <> TY_CURRENCY Then A = Convert(A, TA, TY_LONGLONG, m.A(Node))
        If TB <> TY_CURRENCY Then B = Convert(B, TB, TY_LONGLONG, m.B(Node))
        CurrencyArith = ArithChecked("mul", A, B)
        Exit Function
    End If
    A = Convert(A, TA, TY_CURRENCY, m.A(Node))
    B = Convert(B, TB, TY_CURRENCY, m.B(Node))
    If Op = "+" Then CurrencyArith = ArithChecked("add", A, B) Else CurrencyArith = ArithChecked("sub", A, B)
End Function

' i1: the Decimal V is not 0.
Private Function DecimalNotZero(ByVal V As String) As String
    Dim a As String
    a = NewTmp(): Emit a & " = lshr i128 " & V & ", 32"
    DecimalNotZero = NewTmp(): Emit DecimalNotZero & " = icmp ne i128 " & a & ", 0"
End Function

' Convert when one of the types is Decimal (std-lib's Decimals; vb6-lang/11-numbers.md).
Private Function ConvertDecimal(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim a As String, r As String, neg As String, w As String
    If ToTy = TY_DECIMAL Then
        If IsFloat(FromTy) Then
            If FromTy = TY_SINGLE Then r = "-1" Else r = "0"
            ConvertDecimal = RuntimeValue("DecFromDouble", "double " & Convert(V, FromTy, TY_DOUBLE, Node) & ", i16 " & r, "i128")
            Exit Function
        End If
        ' a whole number, or a Currency's with 4 decimals: the number without its sign in the upper 64 bits
        If FromTy <> TY_CURRENCY Then V = Convert(V, FromTy, TY_LONGLONG, Node)
        neg = NewTmp(): Emit neg & " = icmp slt i64 " & V & ", 0"
        a = NewTmp(): Emit a & " = sub i64 0, " & V
        r = NewTmp(): Emit r & " = select i1 " & neg & ", i64 " & a & ", i64 " & V
        a = NewTmp(): Emit a & " = zext i64 " & r & " to i128"
        w = NewTmp(): Emit w & " = shl i128 " & a & ", 64"
        a = NewTmp()
        If FromTy = TY_CURRENCY Then
            Emit a & " = select i1 " & neg & ", i128 2147745792, i128 262144"
        Else
            Emit a & " = select i1 " & neg & ", i128 2147483648, i128 0"
        End If
        r = NewTmp(): Emit r & " = or i128 " & w & ", " & a
        ConvertDecimal = r
    ElseIf ToTy = TY_BOOLEAN Then
        r = NewTmp(): Emit r & " = select i1 " & DecimalNotZero(V) & ", i16 -1, i16 0"
        ConvertDecimal = r
    ElseIf ToTy = TY_DOUBLE Then
        ConvertDecimal = RuntimeValue("DecToDouble", "i128 " & V & ", i16 0", "double")
    ElseIf ToTy = TY_SINGLE Then
        ConvertDecimal = ConvertFloat(RuntimeValue("DecToDouble", "i128 " & V & ", i16 -1", "double"), TY_DOUBLE, TY_SINGLE)
    ElseIf ToTy = TY_CURRENCY Then
        ConvertDecimal = RuntimeValue("DecToUnits", "i128 " & V & ", i32 4", "i64")
    Else
        ConvertDecimal = Convert(RuntimeValue("DecToUnits", "i128 " & V & ", i32 0", "i64"), TY_LONGLONG, ToTy, Node)
    End If
End Function

' Convert when one of the types is Currency (vb6-lang/11-numbers.md).
Private Function ConvertCurrency(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long, ByVal Node As Long) As String
    Dim a As String, r As String
    If ToTy = TY_CURRENCY Then
        If IsFloat(FromTy) Then
            V = Convert(V, FromTy, TY_DOUBLE, Node)
            ConvertCurrency = RuntimeValue("CurFromDouble", "double " & V, "i64")
        Else
            ConvertCurrency = ArithChecked("mul", Convert(V, FromTy, TY_LONGLONG, Node), "10000")
        End If
    ElseIf ToTy = TY_BOOLEAN Then
        a = NewTmp(): Emit a & " = icmp ne i64 " & V & ", 0"
        r = NewTmp(): Emit r & " = select i1 " & a & ", i16 -1, i16 0"
        ConvertCurrency = r
    ElseIf ToTy = TY_DOUBLE Then
        ConvertCurrency = RuntimeValue("CurToDouble", "i64 " & V, "double")
    ElseIf ToTy = TY_SINGLE Then
        ConvertCurrency = RuntimeValue("CurToSingle", "i64 " & V, "float")
    Else
        ConvertCurrency = Convert(RuntimeValue("CurToWhole", "i64 " & V, "i64"), TY_LONGLONG, ToTy, Node)
    End If
End Function

' i1: A Op B, two numbers of any type, CmpTy Compilation.CompareType of them.
Private Function NumCompare(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal B As String, _
    ByVal TB As Long, ByVal CmpTy As Long, ByVal NodeA As Long, ByVal NodeB As Long) As String
    Dim r As String, it As String
    If IsInt(TA) And IsInt(TB) Then
        A = Convert(A, TA, TY_LONGLONG, NodeA)
        B = Convert(B, TB, TY_LONGLONG, NodeB)
        it = "i64"
    ElseIf (IsInt(TA) Or TA = TY_LONG128) And (IsInt(TB) Or TB = TY_LONG128) Then
        A = Convert(A, TA, TY_LONG128, NodeA)
        B = Convert(B, TB, TY_LONG128, NodeB)
        it = "i128"
    ElseIf CmpTy = TY_DECIMAL And TA = TY_LONG128 Then
        ' (it may be beyond the Decimals)
        A = RuntimeValue("L128CompareDec", "i128 " & A & ", i128 " & B, "i32")
        B = "0"
        it = "i32"
    ElseIf CmpTy = TY_DECIMAL And TB = TY_LONG128 Then
        B = RuntimeValue("L128CompareDec", "i128 " & B & ", i128 " & A, "i32")
        A = "0"
        it = "i32"
    ElseIf CmpTy = TY_DECIMAL Then
        A = Convert(A, TA, CmpTy, NodeA)
        B = Convert(B, TB, CmpTy, NodeB)
        A = RuntimeValue("DecCompare", "i128 " & A & ", i128 " & B, "i32")
        B = "0"
        it = "i32"
    ElseIf CmpTy <> TY_CURRENCY Then
        NumCompare = FloatCompare(Op, A, TA, B, TB, CmpTy, NodeA, NodeB)
        Exit Function
    ElseIf IsFloat(TA) Then
        B = CompareWithFloat(B, Convert(A, TA, TY_DOUBLE, NodeA))
        A = "0"
        it = "i32"
    ElseIf IsFloat(TB) Then
        A = CompareWithFloat(A, Convert(B, TB, TY_DOUBLE, NodeB))
        B = "0"
        it = "i32"
    ElseIf TA = TB Then
        it = "i64"
    Else
        ' a whole number with a Currency: compared exactly, in units of 1/10000 with room for every LongLong
        A = CompareUnits(A, TA, NodeA)
        B = CompareUnits(B, TB, NodeB)
        it = "i128"
    End If
    r = NewTmp(): Emit r & " = icmp " & CmpPred(Op) & " " & it & " " & A & ", " & B
    NumCompare = r
End Function

' An i32 -1, 0 or 1: the Currency Cur compared with the Double D.
Private Function CompareWithFloat(ByVal Cur As String, ByVal D As String) As String
    CompareWithFloat = RuntimeValue("CurCompare", "i64 " & Cur & ", double " & D, "i32")
End Function

' A Currency's or a whole number's units of 1/10000 as an i128.
Private Function CompareUnits(ByVal V As String, ByVal Ty As Long, ByVal Node As Long) As String
    Dim r As String, a As String
    If Ty = TY_LONG128 Then
        ' (beyond 2^64 it is beyond every Currency)
        a = NewTmp(): Emit a & " = icmp sgt i128 " & V & ", 18446744073709551616"
        r = NewTmp(): Emit r & " = select i1 " & a & ", i128 18446744073709551616, i128 " & V
        V = r
        a = NewTmp(): Emit a & " = icmp slt i128 " & V & ", -18446744073709551616"
        r = NewTmp(): Emit r & " = select i1 " & a & ", i128 -18446744073709551616, i128 " & V
        CompareUnits = NewTmp(): Emit CompareUnits & " = mul i128 " & r & ", 10000"
        Exit Function
    End If
    If Ty <> TY_CURRENCY Then V = Convert(V, Ty, TY_LONGLONG, Node)
    r = NewTmp(): Emit r & " = sext i64 " & V & " to i128"
    If Ty <> TY_CURRENCY Then
        V = r
        r = NewTmp(): Emit r & " = mul i128 " & V & ", 10000"
    End If
    CompareUnits = r
End Function

' A op B (+ - * /) as the Single or Double Ty (Compilation.FractionResult), rounded once: error 11 for a number
' divided by zero, error 6 when numbers give an infinity or no number (too large, 0 / 0). An infinity that
' came from outside (a Declare) goes on as one.
Private Function FloatArith(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal B As String, _
    ByVal TB As Long, ByVal Ty As Long, ByVal Node As Long) As String
    Dim it As String, r As String, z As String, nz As String, fa As String, fb As String, inf As String
    Dim x As String, y As String, ins As String
    If TA = TY_CURRENCY Or TB = TY_CURRENCY Then
        ' from the exact value of the Currency, rounded once
        If TA <> TY_CURRENCY Then A = "double " & Convert(A, TA, TY_DOUBLE, m.A(Node)) Else A = "i64 " & A
        If TB <> TY_CURRENCY Then B = "double " & Convert(B, TB, TY_DOUBLE, m.B(Node)) Else B = "i64 " & B
        If Op = "*" Then
            If TA <> TY_CURRENCY Then r = A: A = B: B = r
            r = "CurMulDouble"
        ElseIf TA = TB Then
            r = "CurDiv"
        ElseIf TA = TY_CURRENCY Then
            r = "CurOverDouble"
        Else
            r = "DoubleOverCur"
        End If
        FloatArith = RuntimeValue(r, A & ", " & B, "double")
        Exit Function
    End If
    it = IrType(Ty)
    A = Convert(A, TA, Ty, m.A(Node))
    B = Convert(B, TB, Ty, m.B(Node))
    fa = FiniteTest(A, Ty)
    If Op = "/" Then
        z = NewTmp(): Emit z & " = fcmp oeq " & it & " " & B & ", 0.0"
        nz = NewTmp(): Emit nz & " = fcmp one " & it & " " & A & ", 0.0"
        x = NewTmp(): Emit x & " = and i1 " & z & ", " & nz
        y = NewTmp(): Emit y & " = and i1 " & x & ", " & fa
        RaiseIf y, 11
    End If
    Select Case Op
    Case "+": ins = "fadd"
    Case "-": ins = "fsub"
    Case "*": ins = "fmul"
    Case "/": ins = "fdiv"
    End Select
    r = NewTmp(): Emit r & " = " & ins & " " & it & " " & A & ", " & B
    fb = FiniteTest(B, Ty)
    inf = NewTmp(): Emit inf & " = xor i1 " & FiniteTest(r, Ty) & ", true"
    x = NewTmp(): Emit x & " = and i1 " & fa & ", " & fb
    y = NewTmp(): Emit y & " = and i1 " & x & ", " & inf
    RaiseIf y, 6
    FloatArith = r
End Function

' i1: V is a number (no infinity and no NaN).
Private Function FiniteTest(ByVal V As String, ByVal Ty As Long) As String
    Dim a As String, r As String
    a = FloatIntrinsic("fabs", V, "", Ty)
    r = NewTmp(): Emit r & " = fcmp one " & IrType(Ty) & " " & a & ", 0x7FF0000000000000"
    FiniteTest = r
End Function

' A call of LLVM's fabs or sqrt (one operand) or copysign (two), which every processor has as an instruction.
Private Function FloatIntrinsic(ByVal Name As String, ByVal A As String, ByVal B As String, ByVal Ty As Long) As String
    Dim fn As String, it As String, r As String
    it = IrType(Ty)
    If Ty = TY_SINGLE Then fn = "llvm." & Name & ".f32" Else fn = "llvm." & Name & ".f64"
    If InStr(mDeclared, "|" & fn & "|") = 0 Then
        mDeclared = mDeclared & fn & "|"
        If B = "" Then
            mOut.AppendLine "declare " & it & " @" & fn & "(" & it & ")"
        Else
            mOut.AppendLine "declare " & it & " @" & fn & "(" & it & ", " & it & ")"
        End If
    End If
    r = NewTmp()
    If B = "" Then
        Emit r & " = call " & it & " @" & fn & "(" & it & " " & A & ")"
    Else
        Emit r & " = call " & it & " @" & fn & "(" & it & " " & A & ", " & it & " " & B & ")"
    End If
    FloatIntrinsic = r
End Function

' i1: A Op B, two numbers compared as Singles or Doubles (CmpTy). A Double compared as a Single is
' rounded without an error: beyond the Singles it is an infinity, in its place in the order.
Private Function FloatCompare(ByVal Op As String, ByVal A As String, ByVal TA As Long, ByVal B As String, _
    ByVal TB As Long, ByVal CmpTy As Long, ByVal NodeA As Long, ByVal NodeB As Long) As String
    Dim r As String, pred As String
    A = CompareOperand(A, TA, CmpTy, NodeA)
    B = CompareOperand(B, TB, CmpTy, NodeB)
    Select Case Op
    Case "=": pred = "oeq"
    Case "<>": pred = "une"
    Case "<": pred = "olt"
    Case ">": pred = "ogt"
    Case "<=": pred = "ole"
    Case ">=": pred = "oge"
    End Select
    r = NewTmp(): Emit r & " = fcmp " & pred & " " & IrType(CmpTy) & " " & A & ", " & B
    FloatCompare = r
End Function

Private Function CompareOperand(ByVal V As String, ByVal Ty As Long, ByVal CmpTy As Long, ByVal Node As Long) As String
    Dim r As String
    If Ty = TY_DOUBLE And CmpTy = TY_SINGLE Then
        r = NewTmp(): Emit r & " = fptrunc double " & V & " to float"
        CompareOperand = r
    Else
        CompareOperand = Convert(V, Ty, CmpTy, Node)
    End If
End Function

' Convert when one of the types is Single or Double (vb6-lang/11-numbers.md): to a whole number half to
' even, then the range check; to a Single rounded; error 6 when it does not fit.
Private Function ConvertFloat(ByVal V As String, ByVal FromTy As Long, ByVal ToTy As Long) As String
    Dim t As String, r As String, a As String, s As String, lo As String, hi As String
    Dim c1 As String, c2 As String, ok As String, bad As String, pred As String
    If ToTy = TY_BOOLEAN Then
        a = NewTmp(): Emit a & " = fcmp une " & IrType(FromTy) & " " & V & ", 0.0"
        t = NewTmp(): Emit t & " = select i1 " & a & ", i16 -1, i16 0"
    ElseIf FromTy = TY_SINGLE And ToTy = TY_DOUBLE Then
        t = NewTmp(): Emit t & " = fpext float " & V & " to double"
    ElseIf FromTy = TY_DOUBLE And ToTy = TY_SINGLE Then
        t = NewTmp(): Emit t & " = fptrunc double " & V & " to float"
        a = NewTmp(): Emit a & " = xor i1 " & FiniteTest(t, TY_SINGLE) & ", true"
        bad = NewTmp(): Emit bad & " = and i1 " & a & ", " & FiniteTest(V, TY_DOUBLE)
        RaiseIf bad, 6
    ElseIf IsFloat(ToTy) Then
        If FromTy = TY_BYTE Then s = "uitofp" Else s = "sitofp"
        t = NewTmp(): Emit t & " = " & s & " " & IrType(FromTy) & " " & V & " to " & IrType(ToTy)
    Else
        If FromTy = TY_SINGLE Then
            r = NewTmp(): Emit r & " = fpext float " & V & " to double"
            V = r
        End If
        r = FloatHalfEven(V, TY_DOUBLE)
        pred = "ole"
        Select Case ToTy
        Case TY_BYTE: lo = "0.0": hi = "255.0"
        Case TY_INTEGER: lo = "-32768.0": hi = "32767.0"
        Case TY_LONG: lo = "-2147483648.0": hi = "2147483647.0"
        Case Else: lo = "0xC3E0000000000000": hi = "0x43E0000000000000": pred = "olt"      ' -2^63, 2^63
        End Select
        ' (a NaN fails both tests)
        c1 = NewTmp(): Emit c1 & " = fcmp oge double " & r & ", " & lo
        c2 = NewTmp(): Emit c2 & " = fcmp " & pred & " double " & r & ", " & hi
        ok = NewTmp(): Emit ok & " = and i1 " & c1 & ", " & c2
        bad = NewTmp(): Emit bad & " = xor i1 " & ok & ", true"
        RaiseIf bad, 6
        If ToTy = TY_BYTE Then s = "fptoui" Else s = "fptosi"
        t = NewTmp(): Emit t & " = " & s & " double " & r & " to " & IrType(ToTy)
    End If
    ConvertFloat = t
End Function

' The icmp predicate of a comparison operator (signed; also right for StrCompare's -1/0/1).
Private Function CmpPred(ByVal Op As String) As String
    Select Case Op
    Case "=": CmpPred = "eq"
    Case "<>": CmpPred = "ne"
    Case "<": CmpPred = "slt"
    Case ">": CmpPred = "sgt"
    Case "<=": CmpPred = "sle"
    Case ">=": CmpPred = "sge"
    End Select
End Function

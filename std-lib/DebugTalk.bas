Attribute VB_Name = "DebugTalk"
' What a debug build does for the debugger (compiler/DESIGN.md "The debugger"): the procedures that run, the stops, and the
' conversation with the debugger (debugger/Debugger.cls). Only programs made with -debug have it; the compiler writes the calls.
'   A frame (in the stack of its procedure): +0 the caller's, +8 the procedure's table, +16 the statement it is at, +20 what the
'   procedure it called left behind (1: the debugger has seen that error, 2: the error of a class, for the line that called it),
'   +24 Me, +32 the address of its error mode (0: it has none), +40 of "a handler runs", +48 1 or 2 for its caller's +20,
'   +56 how deep it is, +64 the addresses of its variables.
'   The program's table: +0 the map, +8 its size, +16 the number of modules, +24 their tables, +32 the constants,
'   +40 what the Immediate window can use of std-lib (CodeGen.WriteDebugGlobals).
Option Explicit

Public Const DF_AT As Long = 16
Public Const DF_ME As Long = 24
Public Const DF_VARS As Long = 64
Private Const DF_LEFT As Long = 20
Private Const DF_MODE As Long = 32
Private Const DF_HANDLER As Long = 40
Private Const DF_TELL As Long = 48
Private Const DF_DEPTH As Long = 56

Public Const DP_MODULE As Long = 8           ' a procedure's table: +0 its name
Public Const DP_VARCOUNT As Long = 32
Public Const DP_VARS As Long = 40
Private Const DP_COUNT As Long = 16
Private Const DP_STATEMENTS As Long = 24     ' for each its line, 1 it can stop there + 2 first of the line + 256 * its block, and its column (0: the first)
Private Const DP_FLAGS As Long = 48          ' 1 an event's procedure, 2 of a class, 4 a Function
Private Const DP_BLOCKS As Long = 56         ' for each the one around it, and 1 a With, 2 a SyncLock
#If EditBuild Then
Private Const DP_PLACE As Long = 64          ' where line 0 would be in the map, or (0: they are together)
Private Const DP_SLOTS As Long = 72          ' where that of each statement is
Private Const DP_BYTES As Long = 80
Private Const DM_PROCS As Long = 120         ' how many tables of procedures, then they
Private Const DM_BYTES As Long = 128
#End If

Public Const DM_FLAGS As Long = 32           ' a module's table: +0 its name, +8 its file; 1 a class, 2 a form
Private Const DM_MAP As Long = 16
Private Const DM_LINES As Long = 96

Private Const MAP_LOOK As Long = 0
Private Const MAP_BREAK As Long = 1
Private Const MAP_ERRORS As Long = 2
Private Const MAP_OVER As Long = 3            ' another part has stopped: a step of this one is over
Private Const MAP_THREAD As Long = 4          ' for the two wishes below, and
Private Const MAP_FRAME As Long = 8           ' the frame a step began in
' What stands in the byte MAP_BREAK: 1 break, and between the parts of a program (it and its DLLs):
Private Const WISH_STEP As Long = 2           ' a step of MAP_THREAD (0: any) ends in a frame older than MAP_FRAME
Private Const WISH_HOLD As Long = 4           ' another part has stopped: every thread but MAP_THREAD waits
Private Const WISH_QUIET As Long = 8          ' the debugger works something out in another process: nothing stops here

Private Const STEP_INTO As Long = 1
Private Const STEP_OVER As Long = 2
Private Const STEP_OUT As Long = 3

Private Type ErrBox
    A(0 To 7) As LongLong
End Type

Private Type Watch
    Id As String
    Kind As Long                             ' 1 break when it is true, 2 when it changes
    Module As String                         ' "*": all
    Proc As String
    Text As String
    Known As Boolean
    Last As String
End Type

Private PerThread Top As LongLong            ' the thread's newest frame
Public PerThread DebugQuiet As Long          ' the debugger works something out: nothing stops

Private State As Long                        ' 0 it has not looked for a debugger yet, 1 there is none, 2 there is one
Private Pipe As LongLong
Private Program As LongLong
Private Card(0 To 4) As LongLong             ' for the other parts: where ListId, ListTop, ListCount and Map are, and DebugRelay
Private Cards() As LongLong                  ' the parts' cards, while a thread is stopped
Private CardCount As Long
Private Map As LongLong
Private TalkLock As LongLong
Private Owner As Long                        ' the thread that has the lock, and how often
Private Held As Long
Private Halted As Long                       ' a thread is stopped
Private SendLock As LongLong
Private StepThread As Long
Private StepMode As Long
Private StepDepth As LongLong
Private SkipFrame As LongLong                ' this statement is run without another look
Private SkipAt As Long
Private Watches() As Watch
Private WatchCount As Long
Private Const MOST_THREADS As Long = 1024
Private ListLock As LongLong
Private ListCount As Long
Private ListId(0 To 1023) As Long            ' the threads that run procedures of the program, and where their Top is
Private ListTop(0 To 1023) As LongLong

' ---------------------------------------------------------------- frames

Public Sub DebugEnter(ByVal F As LongLong)
    Dim p As LongLong
    p = Top
    MemLongLong(F) = p
    If p = 0 Then
        MemLongLong(F + DF_DEPTH) = 1
        SysLockEnter ListLock
        If ListCount < MOST_THREADS Then
            ListId(ListCount) = SysThreadId()
            ListTop(ListCount) = VarPtr(Top)
            ListCount = ListCount + 1
        End If
        Top = F
        SysLockLeave ListLock
    Else
        MemLongLong(F + DF_DEPTH) = MemLongLong(p + DF_DEPTH) + 1
        Top = F
    End If
End Sub

' The procedure ends; Failed: with an error.
Public Sub DebugLeave(ByVal F As LongLong, ByVal Failed As Long)
    Dim p As LongLong, k As Long, id As Long
    If MemLongLong(F + DF_DEPTH) = 0 Then Exit Sub       ' (it did not get as far as DebugEnter)
    p = MemLongLong(F)
    If p <> 0 Then
        Top = p
        If Failed <> 0 Then MemLong(p + DF_LEFT) = MemLongLong(F + DF_TELL) Else MemLong(p + DF_LEFT) = 0
    Else
        id = SysThreadId()
        SysLockEnter ListLock
        Top = 0
        For k = 0 To ListCount - 1
            If ListId(k) = id Then
                ListCount = ListCount - 1
                ListId(k) = ListId(ListCount)
                ListTop(k) = ListTop(ListCount)
                Exit For
            End If
        Next
        SysLockLeave ListLock
    End If
    If StepMode = 0 Or State <> 2 Then Exit Sub
    ' a step out of an event's procedure: the next statement of the thread stops
    If p = 0 Or (MemLongLong(MemLongLong(F + 8) + DP_FLAGS) And 1) <> 0 Then
        If StepThread = SysThreadId() And (StepMode = STEP_INTO Or MemLongLong(F + DF_DEPTH) <= StepDepth) Then StepMode = STEP_INTO
    End If
End Sub

Private Function Statement(ByVal F As LongLong, ByVal At As Long) As LongLong
    Statement = MemLongLong(MemLongLong(F + 8) + DP_STATEMENTS) + 12 * CLngLng(At)
End Function

Private Function DebugColumn(ByVal F As LongLong) As Long
    If F <> 0 Then DebugColumn = MemLong(Statement(F, MemLong(F + DF_AT)) + 8)
End Function

' The number of the With block around the statement that F is at, or around block After; 0: there is none.
Public Function DebugWith(ByVal F As LongLong, ByVal After As Long) As Long
    Dim b As LongLong
    b = MemLongLong(MemLongLong(F + 8) + DP_BLOCKS)
    If After = 0 Then DebugWith = MemLong(Statement(F, MemLong(F + DF_AT)) + 4) \ 256 Else DebugWith = MemLong(b + 8 * After)
    Do While DebugWith <> 0
        If MemLong(b + 8 * DebugWith + 4) = 1 Then Exit Function
        DebugWith = MemLong(b + 8 * DebugWith)
    Loop
End Function

' The record of what std-lib gives the Immediate window under the name Low (lower case): +8 its kind, +16, +24. 0: nothing.
Public Function DebugGlobal(ByVal Low As String) As LongLong
    Dim t As LongLong, k As LongLong
    t = MemLongLong(Program + 40)
    For k = 0 To MemLongLong(t) - 1
        If DebugText(MemLongLong(t + 8 + 32 * k)) = Low Then DebugGlobal = t + 8 + 32 * k: Exit Function
    Next
End Function

Public Function DebugLine(ByVal F As LongLong) As Long
    DebugLine = MemLong(Statement(F, MemLong(F + DF_AT)))
End Function

Public Function DebugText(ByVal P As LongLong) As String
    If P <> 0 Then DebugText = StrTake(StrCopy(P))
End Function

Private Function ModuleName(ByVal F As LongLong) As String
    ModuleName = DebugText(MemLongLong(MemLongLong(MemLongLong(F + 8) + DP_MODULE)))
End Function

Private Function ProcName(ByVal F As LongLong) As String
    ProcName = DebugText(MemLongLong(MemLongLong(F + 8)))
End Function

' The modules of the program: the table of number K, 0 when there are no more.
Public Function DebugModule(ByVal K As LongLong) As LongLong
    If K < MemLongLong(Program + 16) Then DebugModule = MemLongLong(MemLongLong(Program + 24) + 8 * K)
End Function

' The value of one of the language's numeric constants (vbRed). False: there is none of that name (Low, in lower case).
Public Function DebugConstant(ByVal Low As String, Value As Long) As Boolean
    Dim all As String, k As Long
    all = DebugText(MemLongLong(Program + 32))
    k = InStr(all, "|" & Low & "=")
    If k = 0 Then Exit Function
    k = k + Len(Low) + 2
    Value = CLng(Mid$(all, k, InStr(k, all, "|") - k))
    DebugConstant = True
End Function

' ---------------------------------------------------------------- the lock

Private Sub Enter()
    Dim id As Long
    id = SysThreadId()
    If Owner = id Then Held = Held + 1: Exit Sub
    Do While Halted <> 0
        SysDebugWait
    Loop
    SysLockEnter TalkLock
    Owner = id
    Held = 1
End Sub

Private Sub Leave()
    Held = Held - 1
    If Held > 0 Then Exit Sub
    Owner = 0
    SysLockLeave TalkLock
End Sub

' ---------------------------------------------------------------- stops

' Before a statement, when the map says that there may be something: 0 go on, -1 end the program, else the number of the
' statement to go on with.
Public Function DebugStep(ByVal F As LongLong, ByVal P As LongLong) As Long
    Dim why As String, r As LongLong, info As Long, m As LongLong, b As Long, more As String, wish As Long
    If DebugQuiet <> 0 Then Exit Function
    If State = 0 Then Connect P
    If State = 1 Then MemByte(MemLongLong(P)) = 0: Exit Function
    Do While MemByte(Map + MAP_BREAK) = WISH_HOLD
        If MemLong(Map + MAP_THREAD) = SysThreadId() Then Exit Do
        SysDebugWait
    Loop
    If MemByte(Map + MAP_BREAK) = WISH_QUIET Then Exit Function
    Enter
    If State <> 2 Then Leave: Exit Function
    If SkipFrame = F And SkipAt = MemLong(F + DF_AT) Then
        SkipFrame = 0
        Leave
        Exit Function
    End If
    r = Statement(F, MemLong(F + DF_AT))
    info = MemLong(r + 4)
    If (info And 2) <> 0 Then
#If EditBuild Then
        b = MemByte(Map + SlotOf(MemLongLong(F + 8), MemLong(F + DF_AT)))
#Else
        m = MemLongLong(MemLongLong(F + 8) + DP_MODULE)
        b = MemByte(Map + MemLongLong(m + DM_MAP) + MemLong(r))
#End If
    End If
    If MemByte(Map + MAP_OVER) <> 0 Then MemByte(Map + MAP_OVER) = 0: StepMode = 0
    wish = MemByte(Map + MAP_BREAK)
    If wish = 1 Then
        why = "break"
    ElseIf (b And 1) <> 0 Then
        why = "breakpoint"
    ElseIf (b And 2) <> 0 Then
        why = "cursor"
    ElseIf wish = WISH_STEP And (MemLong(Map + MAP_THREAD) = 0 Or MemLong(Map + MAP_THREAD) = SysThreadId()) And F > MemLongLong(Map + MAP_FRAME) Then
        why = "step"
    ElseIf StepMode <> 0 And StepThread = SysThreadId() Then
        If StepMode = STEP_INTO Then
            why = "step"
        ElseIf StepMode = STEP_OVER And MemLongLong(F + DF_DEPTH) <= StepDepth Then
            why = "step"
        ElseIf StepMode = STEP_OUT And MemLongLong(F + DF_DEPTH) < StepDepth Then
            why = "step"
        End If
    End If
    ' (every watch is looked at, so that "changed" means since the last statement)
    If WatchCount > 0 Then more = Watched(F)
    If why = "" And more <> "" Then why = "watch"
    If why <> "" Then DebugStep = Stopped(F, why, 0, more, 0)
    Leave
End Function

' The thread of the forms has nothing to do and would wait: with a debugger it looks here for a wish to break instead (there is no
' statement then; the newest procedure, if there is one, waits in a Show or a DoEvents). False: there is none, wait.
Public Function DebugIdle() As Boolean
    Dim r As Long
    If State <> 2 Then Exit Function
    DebugIdle = True
    If MemByte(Map + MAP_BREAK) = 1 And DebugQuiet = 0 Then
        Enter
        If State = 2 And MemByte(Map + MAP_BREAK) = 1 Then r = Stopped(Top, "break", 0, "", 3)
        Leave
        If r = -1 Then End
    End If
    SysDebugWait
End Function

' An error on its way out of a statement: 0 it goes to the handler or the caller, else as DebugStep.
Public Function DebugFault(ByVal F As LongLong, ByVal P As LongLong, ByVal Status As Long) As Long
    Dim mode As Long, e As ErrBox, n As Long, text As String, was As LongLong
    If Status <> 1 Or State <> 2 Or DebugQuiet <> 0 Then Exit Function
    If MemByte(Map + MAP_BREAK) = WISH_QUIET Then Exit Function
    If MemLong(F + DF_LEFT) = 1 Then MemLongLong(F + DF_TELL) = 1: Exit Function
    mode = MemByte(Map + MAP_ERRORS)
    MemLongLong(F + DF_TELL) = 1
    If mode < 2 Then If IsHandled(F) Then Exit Function
    If mode = 0 Then
        ' of a class: at the line that called into it
        If (MemLongLong(MemLongLong(F + 8) + DP_FLAGS) And 2) <> 0 Then
            If CalledFromOutside(F) Then MemLongLong(F + DF_TELL) = 2: Exit Function
        End If
    End If
    n = ErrNumber()
    text = ErrDescription()
    ErrSave VarPtr(e)
    was = DebugErr
    DebugErr = VarPtr(e)
    Enter
    If State = 2 Then DebugFault = Stopped(F, "error", n, text, 1)
    Leave
    DebugErr = was
    ErrRestore VarPtr(e)
End Function

' A handler of the procedure or of those that called it, up to the event, takes an error of F.
Private Function IsHandled(ByVal F As LongLong) As Boolean
    Do While F <> 0
        If MemLongLong(F + DF_MODE) <> 0 Then
            If MemLong(MemLongLong(F + DF_MODE)) <> 0 And MemLong(MemLongLong(F + DF_HANDLER)) = 0 Then IsHandled = True: Exit Function
        End If
        If (MemLongLong(MemLongLong(F + 8) + DP_FLAGS) And 1) <> 0 Then Exit Function
        F = MemLongLong(F)
    Loop
End Function

Private Function CalledFromOutside(ByVal F As LongLong) As Boolean
    Dim t As LongLong
    Do While F <> 0
        t = MemLongLong(MemLongLong(F + 8) + DP_FLAGS)
        If (t And 2) = 0 Then CalledFromOutside = True: Exit Function
        If (t And 1) <> 0 Then Exit Function
        F = MemLongLong(F)
    Loop
End Function

' Stop (Why 0) and a Debug.Assert that is False (1): 0 there is no debugger, -2 go on after it, else as DebugStep.
Public Function DebugHalt(ByVal F As LongLong, ByVal P As LongLong, ByVal Why As Long) As Long
    If State <> 2 Then Exit Function
    DebugHalt = -2
    If DebugQuiet <> 0 Or MemByte(Map + MAP_BREAK) = WISH_QUIET Then Exit Function
    Enter
    If State = 2 Then DebugHalt = Stopped(F, IIf(Why = 0, "stop", "assert"), 0, "", 2)
    Leave
End Function

' Debug.Print: False when there is no debugger to show it.
Public Function DebugShown(ByVal Text As String) As Boolean
    If State <> 2 Then Exit Function
    DebugShown = Tell("print" & vbTab & DebugField(Text))
End Function

' The thread stops at F, and does what the debugger says until it shall go on. What: 0 before a statement, 1 an error, 2 in a Stop, 3 while it
' waits for an event (F may be 0).
Private Function Stopped(ByVal F As LongLong, ByVal Why As String, ByVal Number As Long, ByVal Text As String, ByVal What As Long) As Long
    Dim cmd As String, w() As String, was As Long, target As Long, n As Long
    MemByte(Map + MAP_BREAK) = 0
    CardCount = 0
    was = Halted
    Halted = 1
    StepMode = 0
    SkipFrame = 0
    If What = 2 Then Stopped = -2
    SysDebugYield
    If Not Tell("stop" & vbTab & Why & vbTab & Position(F) & vbTab & CStr(Owner) & vbTab & CStr(Number) & vbTab & DebugField(Text) & vbTab & CStr(F) & vbTab & CStr(DebugColumn(F))) Then GoTo Gone
    Do
        If Not SysDebugReceive(Pipe, cmd) Then GoTo Gone
        w = Split(cmd & vbTab & vbTab & vbTab, vbTab)
        Select Case w(0)
        Case "go": Exit Do
        Case "into": StepMode = STEP_INTO: Exit Do
        Case "over": StepMode = STEP_OVER: Exit Do
        Case "out": StepMode = STEP_OUT: Exit Do
        Case "pass": What = 0: Exit Do
        Case "end": Stopped = -1: Exit Do
        Case "next"
            If What <> 3 Then n = NextAt(F, CLng(w(1)), Val(w(2))) Else n = 0
            If n > 0 Then
                target = n
                MemLong(F + DF_AT) = n
                Tell "ok" & vbTab & Position(F)
            Else
                Tell "no" & vbTab & IIf(n = 0, "that line is not a statement of the procedure", "that line is in a With or SyncLock block that is not entered, or outside the one that is")
            End If
        Case "parts": SetCards w(1)
        Case "stack": Tell StackText(w(1), w(2) <> "")
        Case "threads": Tell ThreadText()
        Case "locals", "open", "value", "do": AskFrame w(1), cmd
        Case "watch": SetWatches PlainText(w(1)): Tell "ok"
#If EditBuild Then
        Case "base": Tell "ok" & vbTab & CStr(Program)
        Case "patch": Tell Patched(PlainText(w(1)), F)
#End If
        Case Else: Tell "no" & vbTab & "unknown: " & DebugField(w(0))
        End Select
    Loop
    StepThread = Owner
    If What = 3 And StepMode <> 0 Then StepMode = STEP_INTO
    If F <> 0 Then StepDepth = MemLongLong(F + DF_DEPTH)
    If Stopped <> -1 Then
        If target = 0 And What = 1 Then target = MemLong(F + DF_AT)          ' the statement is tried again
        If target <> 0 Then
            Stopped = target
            SkipFrame = F
            SkipAt = target
        End If
    End If
    MemByte(Map + MAP_LOOK) = IIf(StepMode <> 0 Or WatchCount > 0 Or SkipFrame <> 0, 1, 0)
    Tell "run"
    Halted = was
    Exit Function
Gone:
    ' the debugger is gone: the program runs on alone
    State = 1
    StepMode = 0
    WatchCount = 0
    For n = 0 To CardCount - 1
        If Cards(n) <> VarPtr(Card(0)) Then MemByte(MemLongLong(MemLongLong(Cards(n) + 24)) + MAP_BREAK) = 0
    Next
    MemByte(Map + MAP_LOOK) = 1              ' (each DebugStep clears the map it was called for)
    MemLongLong(Program) = Map
    ClearMap
    Halted = was
End Function

Private Sub ClearMap()
    Dim k As LongLong
    For k = 1 To MemLongLong(Program + 8) - 1
        MemByte(Map + k) = 0
    Next
End Sub

' The statement on line Line, at its column Col (0: the first), that Set Next Statement may go to: 0 none, -1 it is in another block.
Private Function NextAt(ByVal F As LongLong, ByVal Line As Long, ByVal Col As Long) As Long
    Dim p As LongLong, r As LongLong, k As Long
    p = MemLongLong(F + 8)
    For k = 1 To MemLongLong(p + DP_COUNT)
        r = Statement(F, k)
        If MemLong(r) = Line And (MemLong(r + 4) And 1) <> 0 And (Col = 0 Or MemLong(r + 8) = Col) Then Exit For
    Next
    If k > MemLongLong(p + DP_COUNT) Then Exit Function
    If Not MayGo(MemLongLong(p + DP_BLOCKS), MemLong(Statement(F, MemLong(F + DF_AT)) + 4) \ 256, MemLong(r + 4) \ 256) Then NextAt = -1: Exit Function
    NextAt = k
End Function

' From block A to block B: B must be around A, and nothing that is left a SyncLock.
Private Function MayGo(ByVal Blocks As LongLong, ByVal A As Long, ByVal B As Long) As Boolean
    Do While A <> B
        If A = 0 Then Exit Function
        If MemLong(Blocks + 8 * A + 4) = 2 Then Exit Function
        A = MemLong(Blocks + 8 * A)
    Loop
    MayGo = True
End Function

#If EditBuild Then
' ---------------------------------------------------------------- changed code (compiler/DESIGN.md "Changing code in break mode")
' File is a library that the compiler made (PatchMaker.bas). Its UbePatch has three lists, each as its length and its address:
' - procedures that are others: +0 where each begins in the program, +8 its new version, +16 the table of the version that is in use, +24 the new
'   table. A procedure of the program begins with two bytes that do nothing, and has 16 free ones before it: there goes a jump, and the two become one
'   to that. Whoever has the procedure's address gets the new version so.
' - tables of procedures whose code stays, but not its lines or names: where it is, and what is written over it.
' - the same for the tables of modules.

Private Function Patched(ByVal File As String, ByVal F As LongLong) As String
    Dim h As LongLong, t As LongLong, e As LongLong, k As LongLong, why As String, first As Integer, jump As LongLong, all As LongLong
    h = SysDebugLoad(File, t)
    If h = 0 Then Patched = "no" & vbTab & "the library with the changes cannot be loaded": Exit Function
    all = MemLongLong(t + 8)
    For k = 0 To MemLongLong(t) - 1
        e = all + 32 * k
        If IsRunning(MemLongLong(e + 16)) Then why = DebugText(MemLongLong(MemLongLong(e + 24))) & " is running": Exit For
        first = MemInteger(MemLongLong(e))
        If first <> &H9066 And first <> &HF0EB Then why = DebugText(MemLongLong(MemLongLong(e + 24))) & " has no room for a jump": Exit For
    Next
    If why <> "" Then SysDebugUnload h: Patched = "no" & vbTab & DebugField(why): Exit Function
    jump = &H25FF^                                      ' jmp to the address in the next eight bytes
    first = &HF0EB                                      ' jmp to 14 bytes before the procedure
    For k = 0 To MemLongLong(t) - 1
        e = all + 32 * k
        If Not SysDebugWrite(MemLongLong(e) - 14, VarPtr(jump), 6) Then Exit For
        If Not SysDebugWrite(MemLongLong(e) - 8, e + 8, 8) Then Exit For
        If Not SysDebugWrite(MemLongLong(e), VarPtr(first), 2) Then Exit For
    Next
    ' (the library stays: a procedure before the one that failed may lead there)
    If k < MemLongLong(t) Then Patched = "no" & vbTab & "the system does not let the program's code be changed": Exit Function
    all = MemLongLong(t + 24)
    For k = 0 To MemLongLong(t + 16) - 1
        MoveTable MemLongLong(all + 16 * k), MemLongLong(all + 16 * k + 8)
    Next
    all = MemLongLong(t + 40)
    For k = 0 To MemLongLong(t + 32) - 1
        If Not SysDebugWrite(MemLongLong(all + 16 * k), MemLongLong(all + 16 * k + 8), DM_BYTES) Then why = "x"
    Next
    ' (where it stands now, and for the debugger the lines of these modules)
    Patched = "ok" & vbTab & CStr(t) & vbTab & CStr(IIf(F = 0, 0, DebugLine(F))) & vbTab & CStr(DebugColumn(F))
    For k = 0 To MemLongLong(t + 32) - 1
        Patched = Patched & vbLf & Places(MemLongLong(all + 16 * k))
    Next
End Function

' Where statement At of the procedure with table T has its byte in the map.
Private Function SlotOf(ByVal T As LongLong, ByVal At As Long) As Long
    If MemLongLong(T + DP_SLOTS) <> 0 Then
        SlotOf = MemLong(MemLongLong(T + DP_SLOTS) + 4 * CLngLng(At))
    Else
        SlotOf = MemLongLong(MemLongLong(T + DP_PLACE)) + MemLong(MemLongLong(T + DP_STATEMENTS) + 12 * CLngLng(At))
    End If
End Function

' The table Changed is written over T. The code is as before, so it looks at the bytes in the map that it always did.
Private Sub MoveTable(ByVal T As LongLong, ByVal Changed As LongLong)
    Dim b(0 To 9) As LongLong, slots As LongLong, k As Long, n As Long
    n = MemLongLong(T + DP_COUNT)
    slots = MemAlloc(4 * CLngLng(n) + 4)
    For k = 0 To n
        MemLong(slots + 4 * CLngLng(k)) = SlotOf(T, k)
    Next
    MemCopy VarPtr(b(0)), Changed, DP_BYTES
    b(9) = slots
    slots = MemLongLong(T + DP_SLOTS)
    If SysDebugWrite(T, VarPtr(b(0)), DP_BYTES) Then If slots <> 0 Then MemFree slots
End Sub

' The lines of module M that one can stop at, each with its place in the map.
Private Function Places(ByVal M As LongLong) As String
    Dim all As LongLong, k As LongLong, j As Long, t As LongLong, r As LongLong, w() As String, n As Long
    all = MemLongLong(M + DM_PROCS)
    ReDim w(0 To 255)
    For k = 1 To MemLongLong(all)
        t = MemLongLong(all + 8 * k)
        For j = 1 To MemLongLong(t + DP_COUNT)
            r = MemLongLong(t + DP_STATEMENTS) + 12 * CLngLng(j)
            If (MemLong(r + 4) And 2) <> 0 Then
                If n > UBound(w) Then ReDim Preserve w(0 To 2 * n)
                w(n) = MemLong(r) & ":" & SlotOf(t, j)
                n = n + 1
            End If
        Next
    Next
    If n = 0 Then w(0) = "" Else ReDim Preserve w(0 To n - 1)
    Places = DebugField(DebugText(MemLongLong(M))) & vbTab & Join(w, " ")
End Function

' A thread runs the procedure with this table.
Private Function IsRunning(ByVal Table As LongLong) As Boolean
    Dim k As Long, f As LongLong
    SysLockEnter ListLock
    IsRunning = (ListCount = MOST_THREADS)
    For k = 0 To ListCount - 1
        f = MemLongLong(ListTop(k))
        Do While f <> 0 And Not IsRunning
            IsRunning = (MemLongLong(f + 8) = Table)
            f = MemLongLong(f)
        Loop
    Next
    SysLockLeave ListLock
End Function
#End If

' ---------------------------------------------------------------- watches

' One on each line: id, kind, module, procedure, expression.
Private Sub SetWatches(ByVal Text As String)
    Dim all() As String, w() As String, k As Long
    WatchCount = 0
    If Text = "" Then Exit Sub
    all = Split(Text, vbLf)
    ReDim Watches(0 To UBound(all))
    For k = 0 To UBound(all)
        w = Split(all(k), vbTab)
        If UBound(w) = 4 Then
            Watches(WatchCount).Id = w(0)
            Watches(WatchCount).Kind = CLng(w(1))
            Watches(WatchCount).Module = LCase$(w(2))
            Watches(WatchCount).Proc = LCase$(w(3))
            Watches(WatchCount).Text = w(4)
            WatchCount = WatchCount + 1
        End If
    Next
End Sub

' The number of a watch that breaks here, or "".
Private Function Watched(ByVal F As LongLong) As String
    Dim k As Long, v As String, ok As Boolean, yes As Boolean
    For k = 0 To WatchCount - 1
        ok = True
        If Watches(k).Module <> "*" Then ok = (Watches(k).Module = LCase$(ModuleName(F)))
        If ok And Watches(k).Proc <> "*" Then ok = (Watches(k).Proc = LCase$(ProcName(F)))
        If ok Then
            v = EvalWatch(F, Watches(k).Text, yes)
            If Watches(k).Kind = 1 Then
                If yes Then Watched = Watches(k).Id
            Else
                If Watches(k).Known And v <> Watches(k).Last Then Watched = Watches(k).Id
                Watches(k).Known = True
                Watches(k).Last = v
            End If
        End If
    Next
End Function

' ---------------------------------------------------------------- what the debugger asks

' The parts of the program, as the debugger tells them at a stop: their cards.
Private Sub SetCards(ByVal Text As String)
    Dim w() As String, k As Long
    w = Split(Text, " ")
    CardCount = 0
    ReDim Cards(0 To UBound(w) + 1)
    For k = 0 To UBound(w)
        Cards(k) = CLngLng(w(k))
        CardCount = CardCount + 1
    Next
End Sub

' The frames of a thread in every part, the newest first: At(0 to Count - 1), and the card of the part each belongs to. (The stack grows
' downwards on every system UBE knows: the newest has the lowest address.)
Private Function AllFrames(ByVal Thread As Long, At() As LongLong, Owned() As LongLong) As Long
    Dim c As Long, k As Long, j As Long, n As Long, f As LongLong, a As LongLong
    ReDim At(0 To 63)
    ReDim Owned(0 To 63)
    If CardCount = 0 Then SetCards CStr(VarPtr(Card(0)))
    SysLockEnter ListLock
    For c = 0 To CardCount - 1
        a = Cards(c)
        f = 0
        For k = 0 To MemLong(MemLongLong(a + 16)) - 1
            If MemLong(MemLongLong(a) + 4 * CLngLng(k)) = Thread Then f = MemLongLong(MemLongLong(MemLongLong(a + 8) + 8 * CLngLng(k))): Exit For
        Next
        Do While f <> 0
            If n > UBound(At) Then ReDim Preserve At(0 To 2 * n): ReDim Preserve Owned(0 To 2 * n)
            j = n
            Do While j > 0
                If At(j - 1) < f Then Exit Do
                At(j) = At(j - 1): Owned(j) = Owned(j - 1)
                j = j - 1
            Loop
            At(j) = f: Owned(j) = a
            n = n + 1
            f = MemLongLong(f)
        Loop
    Next
    SysLockLeave ListLock
    AllFrames = n
End Function

' A command about the frame number K (0 the newest) of the thread that is stopped: the part that has it answers. (A part's strings are
' its own: another could not free them.)
Private Sub AskFrame(ByVal K As String, ByVal Cmd As String)
    Dim at() As LongLong, owned() As LongLong, n As Long, i As Long, done As Long
    n = AllFrames(Owner, at, owned)
    If n = 0 Then Answer 0, Cmd: Exit Sub
    i = Val(K)
    If i >= n Then i = n - 1
    If owned(i) = VarPtr(Card(0)) Then Answer at(i), Cmd Else done = ComCall(MemLongLong(owned(i) + 32), -1, at(i), MemLongLong(VarPtr(Cmd)))
End Sub

Private Sub Answer(ByVal F As LongLong, ByVal Cmd As String)
    Dim w() As String
    w = Split(Cmd & vbTab & vbTab & vbTab, vbTab)
    Select Case w(0)
    Case "locals": Tell EvalLocals(F)
    Case "open": Tell EvalOpen(F, PlainText(w(2)), CLngLng(w(3)))
    Case "value": Tell EvalValue(F, PlainText(w(2)))
    Case "do": Tell EvalDo(F, PlainText(w(2)))
    End Select
End Sub

' The same for another part, on whose behalf this thread is stopped. Cmd: its string. (Called by address, as a C function.)
Public Function DebugRelay(ByVal F As LongLong, ByVal Cmd As LongLong) As Long
    Dim was As Long
    If State <> 2 Then Exit Function
    Enter
    was = Halted
    Halted = 1
    Answer F, DebugText(Cmd)
    Halted = was
    Leave
    DebugRelay = 1
End Function

Private Function Position(ByVal F As LongLong) As String
    If F = 0 Then Position = vbTab & vbTab & "0": Exit Function
    Position = ModuleName(F) & vbTab & ProcName(F) & vbTab & CStr(DebugLine(F))
End Function

' Module, procedure, line, column; Parted: with the part's card as a fifth field.
Private Function StackText(ByVal Thread As String, ByVal Parted As Boolean) As String
    Dim at() As LongLong, owned() As LongLong, n As Long, k As Long, id As Long
    id = Val(Thread)
    If id = 0 Then id = Owner
    n = AllFrames(id, at, owned)
    StackText = "stack"
    For k = 0 To n - 1
        StackText = StackText & vbLf & Position(at(k)) & vbTab & CStr(DebugColumn(at(k)))
        If Parted Then StackText = StackText & vbTab & CStr(owned(k))
    Next
End Function

Private Function ThreadText() As String
    Dim k As Long, f As LongLong
    SysLockEnter ListLock
    ThreadText = "threads"
    For k = 0 To ListCount - 1
        f = MemLongLong(ListTop(k))
        If f <> 0 Then ThreadText = ThreadText & vbLf & CStr(ListId(k)) & vbTab & IIf(ListId(k) = Owner, "1", "0") & vbTab & Position(f)
    Next
    SysLockLeave ListLock
End Function

' ---------------------------------------------------------------- the conversation

' A text as one field of a message, and back.
Public Function DebugField(ByVal Text As String) As String
    Text = Replace(Text, "\", "\\")
    Text = Replace(Text, vbTab, "\t")
    Text = Replace(Text, vbCr, "\r")
    DebugField = Replace(Text, vbLf, "\n")
End Function

Private Function PlainText(ByVal Field As String) As String
    Dim k As LongLong, c As String
    If InStr(Field, "\") = 0 Then PlainText = Field: Exit Function
    k = 1
    Do While k <= Len(Field)
        c = Mid$(Field, k, 1)
        If c = "\" Then
            k = k + 1
            c = Mid$(Field, k, 1)
            If c = "t" Then c = vbTab Else If c = "n" Then c = vbLf Else If c = "r" Then c = vbCr
        End If
        PlainText = PlainText & c
        k = k + 1
    Loop
End Function

Private Function Tell(ByVal Text As String) As Boolean
    SysLockEnter SendLock
    Tell = SysDebugSend(Pipe, Text)
    SysLockLeave SendLock
End Function

' The program's first statement: is there a debugger?
Private Sub Connect(ByVal P As LongLong)
    Dim name As String, text As String, k As LongLong, m As LongLong, n As LongLong, j As LongLong, w() As String, at As LongLong
    Enter
    If State <> 0 Then Leave: Exit Sub
    name = Environ$("UBE_DEBUG")
    If name <> "" Then Pipe = SysDebugOpen(name)
    If Pipe = 0 Then State = 1: Leave: Exit Sub
    Program = P
    Card(0) = VarPtr(ListId(0)): Card(1) = VarPtr(ListTop(0)): Card(2) = VarPtr(ListCount): Card(3) = VarPtr(Map): Card(4) = AddressOf DebugRelay
    text = "hello" & vbTab & CStr(SysDebugProcess()) & vbTab & CStr(MemLongLong(P + 8)) & vbTab & CStr(VarPtr(Card(0))) & vbTab & IIf(InStr(1, Command$, "-Embedding", vbTextCompare) > 0, "server", "")
    For k = 0 To MemLongLong(P + 16) - 1
        m = DebugModule(k)
        text = text & vbLf & DebugField(DebugText(MemLongLong(m))) & vbTab & DebugField(DebugText(MemLongLong(m + 8))) & vbTab & CStr(MemLongLong(m + DM_MAP)) & vbTab & _
            CStr(MemLongLong(m + DM_FLAGS)) & vbTab
        n = MemLongLong(m + DM_LINES)
        For j = 0 To MemLongLong(n) - 1
            text = text & " " & CStr(MemLong(n + 8 + 4 * j))
        Next
    Next
    If Tell(text) Then
        If SysDebugReceive(Pipe, text) Then
            w = Split(text & vbTab & vbTab & vbTab, vbTab)
            If w(0) = "map" Then at = SysDebugMap(w(1), MemLongLong(P + 8))
        End If
    End If
    If at = 0 Then
        State = 1
    Else
        Map = at
        If w(2) = "into" Then
            StepMode = STEP_INTO
            StepThread = SysThreadId()
        End If
        SetWatches PlainText(w(3))
        MemByte(Map + MAP_LOOK) = IIf(StepMode <> 0 Or WatchCount > 0, 1, 0)
        MemLongLong(P) = Map
        State = 2
    End If
    Leave
End Sub

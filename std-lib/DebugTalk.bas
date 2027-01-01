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
#If EditBuild Then
Private Const DF_MORE As Long = 64           ' 0, or its code has changed since it began (the X_ below)
Private Const DF_VARS As Long = 72
#Else
Public Const DF_VARS As Long = 64
#End If
Private Const STACK_ROWS As Long = 1000      ' StackText
Private Const SEEN_SIZE As Long = 65536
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
Private Const DP_NEWER As Long = 80          ' its code has changed: the entry in the list of UbePatch (E_), else 0
Private Const DP_BYTES As Long = 88

Private Const E_OLD As Long = 0              ' a procedure that is another: where the first one begins, the new one, the table of the one in use, the new
Private Const E_OLDTABLE As Long = 16        ' table, what a running one needs (O_; 0: it cannot go on), and why
Private Const E_NEWTABLE As Long = 24
Private Const E_OVER As Long = 32
Private Const E_WHY As Long = 40
Private Const E_BYTES As Long = 48

Private Const O_FORM As Long = 0             ' the form of the new version that goes on in the old one's frame,
Private Const O_MAP As Long = 8              ' and lists: which statement is now which (M_), where each variable is, which handler and which GoSub is which,
Private Const O_VARS As Long = 16
Private Const O_HANDS As Long = 24
Private Const O_SITES As Long = 32
Private Const O_COUNTS As Long = 40          ' how long these four are,
Private Const O_CELLS As Long = 72           ' the numbers of five hidden variables in the new version (C_; -1: it has none), then those in the old one
Private Const C_MODE As Long = 0
Private Const C_HAND As Long = 1
Private Const C_INSIDE As Long = 2
Private Const C_ERROR As Long = 3
Private Const C_GOSUB As Long = 4
Private Const IS_HEADER As Long = &H40000000 ' (it begins a block that is another)
Private Const M_FOLLOW As Long = 4           ' a statement's record: +0 which it is now (negative: it is gone, and what is after it), which one follows it in the
Private Const M_AFTER As Long = 8            ' old code, which one follows it now, and where to go on when the old code comes to it from elsewhere
Private Const M_ARRIVE As Long = 12
Private Const M_BYTES As Long = 16

' What a frame has when its procedure's code changed while it runs. The frame has the new version's table then, but the old code runs until its next
' statement: the numbers of statements that it writes are the old ones.
Private Const X_FORM As Long = 0             ' (the code that CodeGen makes takes these two from here)
Private Const X_VARS As Long = 8             ' the addresses of the variables, as the new version numbers them
Private Const X_STATE As Long = 16
Private Const X_NEXT As Long = 20            ' the statement of the new version to go on with (Set Next Statement); 0: as the map says
Private Const X_LISTS As Long = 24           ' the map, the handlers and the GoSubs, from the code that runs to the newest,
Private Const X_LENGTHS As Long = 48         ' and how long they are
Private Const X_CELLS As Long = 72           ' where the five hidden variables of the code that runs are
Private Const X_LEVEL As Long = 112          ' how many forms have been called in the frame and have not come back
Private Const X_BEFORE As Long = 120         ' an earlier one of these: the code that it had may still be waiting for its variables
Private Const X_BLOCKS As Long = 128         ' the memory of new variables
Private Const X_OVER As Long = 136
Private Const X_ARRIVE As Long = 144         ' as the map, but for a statement that the old code comes to; and for the one that it was in the middle of
Private Const X_FOLLOW As Long = 152         ' what follows it in the old code, and in the newest
Private Const X_AFTER As Long = 156
Private Const X_BYTES As Long = 160
Private Const XS_WAITS As Long = 1           ' the old code has not come to its next statement yet
Private Const XS_RUNS As Long = 2
Private Const XS_LEFT As Long = 3            ' the procedure is over, and the forms go back one by one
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
Private Const WISH_GIVEUP As Long = 16        ' what the debugger has asked for takes too long: the thread leaves it (of another part: MAP_THREAD, the rest waits)
Private Const WISH_ASKED As Long = 32         ' as WISH_HOLD, but MAP_THREAD works out what the debugger asked another part for: it does not stop here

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
Private OwnerBlock As LongLong               ' its block
Private PerFormThread Acting As LongLong         ' the block of the thread that this one works for now (DebugLend), 0: none
Private PerFormThread ActWas As Long             ' not 0: that thread has the lock, and this one uses it in its place; its block, and how often that thread has it
Private PerFormThread ActBlock As LongLong
Private PerFormThread ActHeld As Long
Private Halted As Long                       ' a thread is stopped
Private SendLock As LongLong
Private StepThread As Long
Private StepMode As Long
Private StepDepth As LongLong
Private SkipFrame As LongLong                ' this statement is run without another look
Private SkipAt As Long
Private Watches() As Watch
Private WatchCount As Long
Private WatchSaid As String                  ' what DebugWatched has found
#If EditBuild Then
Private LookOnce As Long                     ' a procedure's code changed while it runs: the next statement asks
Private UndoFrame() As LongLong              ' BringAll: the frames that it changed, and the tables that they had
Private UndoTable() As LongLong
Private UndoCount As Long
#End If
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
        ListIn
        Top = F
    Else
        MemLongLong(F + DF_DEPTH) = MemLongLong(p + DF_DEPTH) + 1
        Top = F
    End If
End Sub

' This thread works for the thread of Block, number Id, which waits (Carry): what it calls is called by that thread's statement. Kept: four
' LongLongs for DebugTakeBack.
Public Sub DebugLend(ByVal Block As LongLong, ByVal Id As Long, ByVal Kept As LongLong)
    Dim t As LongLong
    MemLongLong(Kept) = Top
    MemLongLong(Kept + 8) = DebugQuiet
    MemLongLong(Kept + 16) = Id
    MemLongLong(Kept + 24) = Acting
    Acting = Block
    t = MemLongLong(Block + (VarPtr(Top) - ThreadBlock))
    If t <> 0 Then
        If Top = 0 Then ListIn
        Top = t
    End If
    If DebugIsQuiet(Block) Then DebugQuiet = DebugQuiet + 1
    ' (a step into the statement goes on here; one that this thread does itself, over its DoEvents, does not end in what it does for another)
    If StepMode <> 0 Then
        If StepThread = Id Then
            StepThread = SysThreadId()
        ElseIf StepThread = SysThreadId() And StepMode <> STEP_INTO Then
            StepThread = -StepThread
            MemLongLong(Kept + 16) = 0
        End If
    End If
End Sub

Public Sub DebugTakeBack(ByVal Kept As LongLong)
    If Top <> 0 And MemLongLong(Kept) = 0 Then ListOut
    Top = MemLongLong(Kept)
    DebugQuiet = MemLongLong(Kept + 8)
    Acting = MemLongLong(Kept + 24)
    If MemLongLong(Kept + 16) = 0 Then
        If StepThread = -SysThreadId() Then StepThread = -StepThread
    ElseIf StepThread = SysThreadId() Then
        StepThread = MemLongLong(Kept + 16)
    End If
End Sub

' On that thread the debugger works something out.
Public Function DebugIsQuiet(ByVal Block As LongLong) As Boolean
    DebugIsQuiet = (MemLong(Block + (VarPtr(DebugQuiet) - ThreadBlock)) <> 0)
End Function

' The thread of Block is the one that has stopped, or looks whether it should, or it works for that one.
Public Function DebugAsks(ByVal Block As LongLong) As Boolean
    Dim b As LongLong, k As Long
    b = Block
    For k = 1 To 100
        If b = 0 Then Exit Function
        If b = AtomicAdd(OwnerBlock, 0) Then DebugAsks = True: Exit Function
        b = MemLongLong(b + (VarPtr(Acting) - ThreadBlock))
    Next
End Function

' This thread among those that have procedures, and no longer.
Private Sub ListIn()
    SysLockEnter ListLock
    If ListCount < MOST_THREADS Then
        ListId(ListCount) = SysThreadId()
        ListTop(ListCount) = VarPtr(Top)
        ListCount = ListCount + 1
    End If
    SysLockLeave ListLock
End Sub

Private Sub ListOut()
    Dim k As Long, id As Long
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
End Sub

' The procedure ends; Failed: with an error.
Public Sub DebugLeave(ByVal F As LongLong, ByVal Failed As Long)
    Dim p As LongLong
    If MemLongLong(F + DF_DEPTH) = 0 Then Exit Sub       ' (it did not get as far as DebugEnter)
#If EditBuild Then
    If MemLongLong(F + DF_MORE) <> 0 Then If IsLeft(F) Then Exit Sub
#End If
    p = MemLongLong(F)
#If EditBuild Then
    ' (the one that called it may have to change over in the middle of a line)
    If p <> 0 And State = 2 Then If IsOld(p) Then MemByte(Map + MAP_LOOK) = 1
#End If
    If p <> 0 Then
        Top = p
        If Failed <> 0 Then MemLong(p + DF_LEFT) = MemLongLong(F + DF_TELL) Else MemLong(p + DF_LEFT) = 0
    Else
        ListOut
    End If
    If StepMode = 0 Or State <> 2 Then Exit Sub
    ' a step out of an event's procedure: the next statement of the thread stops
    If p = 0 Or (MemLongLong(MemLongLong(F + 8) + DP_FLAGS) And 1) <> 0 Then
        If StepThread = SysThreadId() And (StepMode = STEP_INTO Or MemLongLong(F + DF_DEPTH) <= StepDepth) Then StepMode = STEP_INTO
    End If
End Sub

#If EditBuild Then
' A class that got variables after objects of it were made (compiler/DESIGN.md "Changing code in break mode"): At is where the object has the first of
' these, 0 none. Each: +0 the next one, +8 Which it is (+0 its size, +8 what gives back what it holds, or 0), +16 it.
' The address of the variable; it is made, all zeros, at its first use.
Public Function DebugPart(ByVal At As LongLong, ByVal Which As LongLong) As LongLong
    Dim p As LongLong, first As LongLong, made As LongLong
    On Error GoTo Full
    Do
        first = AtomicAdd(MemLongLong(At), 0)
        p = first
        Do While p <> 0
            If MemLongLong(p + 8) = Which Then Exit Do
            p = MemLongLong(p)
        Loop
        If p <> 0 Then Exit Do
        ' (another thread may be making it too: then the first one is taken)
        If made = 0 Then
            made = MemAlloc(MemLongLong(Which) + 16)
            MemLongLong(made + 8) = Which
        End If
        MemLongLong(made) = first
        If AtomicCompareExchange(MemLongLong(At), made, first) = first Then DebugPart = made + 16: Exit Function
    Loop
    If made <> 0 Then MemFree made
    DebugPart = p + 16
    Exit Function
Full:
    ' (whoever asks cannot go on without it)
    TerminateEnd 1, 0
End Function

' The object ends.
Public Sub DebugPartsGone(ByVal At As LongLong)
    Dim p As LongLong, n As LongLong, f As LongLong, k As Long
    p = MemLongLong(At)
    MemLongLong(At) = 0
    Do While p <> 0
        n = MemLongLong(p)
        f = MemLongLong(MemLongLong(p + 8) + 8)
        If f <> 0 Then k = ComCall(f, -1, ThreadBlock, p + 16)
        MemFree p
        p = n
    Loop
End Sub
#End If

Private Function Statement(ByVal F As LongLong, ByVal At As Long) As LongLong
    Statement = MemLongLong(MemLongLong(F + 8) + DP_STATEMENTS) + 12 * CLngLng(At)
End Function

#If EditBuild Then
' Where the record is of the statement that F is at.
Private Function AtNow(ByVal F As LongLong) As LongLong
    AtNow = Statement(F, NumberNow(F))
End Function

Private Function NumberNow(ByVal F As LongLong) As Long
    Dim x As LongLong
    x = MemLongLong(F + DF_MORE)
    NumberNow = MemLong(F + DF_AT)
    If x = 0 Then Exit Function
    If MemLong(x + X_STATE) <> XS_WAITS Then Exit Function
    If MemLong(x + X_NEXT) <> 0 Then NumberNow = MemLong(x + X_NEXT) Else NumberNow = PlainNumber(Listed(x, 0, NumberNow))
End Function

' Where the addresses of the variables of F are.
Public Function DebugVars(ByVal F As LongLong) As LongLong
    If MemLongLong(F + DF_MORE) = 0 Then DebugVars = F + DF_VARS Else DebugVars = MemLongLong(MemLongLong(F + DF_MORE) + X_VARS)
End Function
#End If

Private Function DebugColumn(ByVal F As LongLong) As Long
#If EditBuild Then
    If F <> 0 Then DebugColumn = MemLong(AtNow(F) + 8)
#Else
    If F <> 0 Then DebugColumn = MemLong(Statement(F, MemLong(F + DF_AT)) + 8)
#End If
End Function

' The number of the With block around the statement that F is at, or around block After; 0: there is none.
Public Function DebugWith(ByVal F As LongLong, ByVal After As Long) As Long
    Dim b As LongLong
    b = MemLongLong(MemLongLong(F + 8) + DP_BLOCKS)
#If EditBuild Then
    If After = 0 Then DebugWith = MemLong(AtNow(F) + 4) \ 256 Else DebugWith = MemLong(b + 8 * After)
#Else
    If After = 0 Then DebugWith = MemLong(Statement(F, MemLong(F + DF_AT)) + 4) \ 256 Else DebugWith = MemLong(b + 8 * After)
#End If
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
#If EditBuild Then
    If F = 0 Then Exit Function
    DebugLine = MemLong(AtNow(F))
#Else
    DebugLine = MemLong(Statement(F, MemLong(F + DF_AT)))
#End If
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
    If ProjectCarried Then
        ' (a breakpoint in what the Immediate window has called: that thread waits for this one)
        If Acting <> 0 Then
            If DebugAsks(Acting) Then
                ActWas = Owner
                ActBlock = OwnerBlock
                ActHeld = Held
                Owner = id
                OwnerBlock = ThreadBlock
                Held = Held + 1
                Exit Sub
            End If
        End If
    End If
    Do While Halted <> 0
        If ProjectCarried Then CarryForDebugger
        SysDebugWait
    Loop
    If ProjectCarried Then
        ' (who has forms must not wait in the lock: a thread that stops now keeps it, and asks for them)
        If HomeNumber <> 0 Then
            Do Until SysLockTry(TalkLock)
                CarryForDebugger
                SysDebugWait
            Loop
        Else
            SysLockEnter TalkLock
        End If
    Else
        SysLockEnter TalkLock
    End If
    Owner = id
    If ProjectCarried Then OwnerBlock = ThreadBlock
    Held = 1
End Sub

Private Sub Leave()
    Held = Held - 1
    If ProjectCarried Then If ActWas <> 0 And Held = ActHeld Then Owner = ActWas: OwnerBlock = ActBlock: ActWas = 0
    If Held > 0 Then Exit Sub
    Owner = 0
    OwnerBlock = 0
    SysLockLeave TalkLock
End Sub

' ---------------------------------------------------------------- stops

' Before a statement, when the map says that there may be something: 0 go on, -1 end the program, else the number of the
' statement to go on with; -4 see GivesUp.
Public Function DebugStep(ByVal F As LongLong, ByVal P As LongLong) As Long
    Dim why As String, r As LongLong, info As Long, m As LongLong, b As Long, more As String, wish As Long
    If DebugQuiet <> 0 Then
        If GivesUp() Then DebugStep = -4
        Exit Function
    End If
    If State = 0 Then Connect P
    If State = 1 Then MemByte(MemLongLong(P)) = 0: Exit Function
    Do
        wish = MemByte(Map + MAP_BREAK)
        If wish <> WISH_HOLD And wish <> WISH_ASKED And wish <> WISH_GIVEUP Then Exit Do
        If MemLong(Map + MAP_THREAD) = SysThreadId() Then Exit Do
        If ProjectCarried Then CarryForDebugger
        SysDebugWait
    Loop
    If wish = WISH_GIVEUP Then LeaveIt: DebugStep = -4: Exit Function
    If wish = WISH_QUIET Or wish = WISH_ASKED Then Exit Function
    Enter
    If State <> 2 Then Leave: Exit Function
    If SkipFrame = F And SkipAt = MemLong(F + DF_AT) Then
        SkipFrame = 0
        Leave
        Exit Function
    End If
#If EditBuild Then
    ' its code is an old one: the new one goes on from here, and asks again
    If IsOld(F) Then
        BringUp F
        If GoOver(F, True) Then DebugStep = -3: Leave: Exit Function
    End If
    r = AtNow(F)
#Else
    r = Statement(F, MemLong(F + DF_AT))
#End If
    info = MemLong(r + 4)
    If (info And 2) <> 0 Then
#If EditBuild Then
        b = MemByte(Map + SlotOf(MemLongLong(F + 8), NumberNow(F)))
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
    If WatchCount > 0 Then
        m = AddressOf DebugWatched                  ' (End in a Property that is watched: see AskFrame)
        b = ComCall(m, -1, F)
        more = WatchSaid
    End If
    If why = "" And more <> "" Then why = "watch"
#If EditBuild Then
    ' (it was asked only because of a change, IsOld: from now on not at every statement)
    If why = "" And StepMode = 0 And WatchCount = 0 And SkipFrame = 0 And Halted = 0 Then MemByte(Map + MAP_LOOK) = 0
#End If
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
    If Status <> 1 Or State <> 2 Then Exit Function
    If GivesUp() Then DebugFault = -4: Exit Function
    If IsAsked() Then Exit Function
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

' An event's procedure has failed, which ends the program, and no statement has told the debugger: there was no stack left to begin the procedure. The statement that
' raised the event shows the error. It cannot be tried again in the middle of the event, so it stays there until the program is ended or gets the error.
Public Sub DebugUnseen()
    Dim e As ErrBox, n As Long, text As String, was As LongLong, r As Long
    If State <> 2 Or Top = 0 Then Exit Sub
    If MemLong(Top + DF_LEFT) <> 0 Then Exit Sub
    If IsAsked() Then Exit Sub
    n = ErrNumber()
    text = ErrDescription()
    ErrSave VarPtr(e)
    was = DebugErr
    DebugErr = VarPtr(e)
    Enter
    Do
        If State <> 2 Then r = 0 Else r = Stopped(Top, "error", n, text, 5)
    Loop While r > 0
    Leave
    DebugErr = was
    ErrRestore VarPtr(e)
    If r = -1 Then EventEnd 2
End Sub

' What runs on this thread was asked for by the debugger, as a value: nothing stops in it.
Private Function IsAsked() As Boolean
    Dim wish As Long
    IsAsked = True
    If DebugQuiet <> 0 Then Exit Function
    wish = MemByte(Map + MAP_BREAK)
    If wish = WISH_QUIET Then Exit Function
    IsAsked = ((wish = WISH_ASKED Or wish = WISH_GIVEUP) And MemLong(Map + MAP_THREAD) = SysThreadId())
End Function

' ... and it is to be left now: it took too long, or (the value of a watch, before a statement) Break was chosen. Every procedure of the program ends then,
' past its handlers, until what asked gets the error.
Public Function GivesUp() As Boolean
    Dim wish As Long
    If State <> 2 Then Exit Function
    wish = MemByte(Map + MAP_BREAK)
    If wish <> WISH_GIVEUP And wish <> 1 Then Exit Function
    If DebugQuiet <> 0 Then
        GivesUp = True
    ElseIf wish = WISH_GIVEUP Then
        GivesUp = (MemLong(Map + MAP_THREAD) = SysThreadId())
    End If
    If GivesUp Then LeaveIt
End Function

Private Sub LeaveIt()
    ErrClear
    MemLong(ThreadBlock) = 18                 ' Err.Number: User interrupt occurred
End Sub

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
    If IsAsked() Then Exit Function
    Enter
    If State = 2 Then DebugHalt = Stopped(F, IIf(Why = 0, "stop", "assert"), 0, "", 2)
    Leave
End Function

' Debug.Print: False when there is no debugger to show it.
Public Function DebugShown(ByVal Text As String) As Boolean
    If State <> 2 Then Exit Function
    ' (when: every part has its own pipe, and the debugger shows them in this order)
    DebugShown = Tell("print" & vbTab & DebugField(Text) & vbTab & CStr(SysDebugClock()))
End Function

' The thread stops at F, and does what the debugger says until it shall go on. What: 0 before a statement, 1 an error, 2 in a Stop, 3 while it
' waits for an event (F may be 0), 5 see DebugUnseen: 1 when the error is not passed on.
Private Function Stopped(ByVal F As LongLong, ByVal Why As String, ByVal Number As Long, ByVal Text As String, ByVal What As Long) As Long
    Dim cmd As String, w() As String, was As Long, target As Long, n As Long
#If EditBuild Then
    Dim up As LongLong
    up = Top
    Do While up <> 0
        If IsOld(up) Then BringUp up
        up = MemLongLong(up)
    Loop
#End If
    MemByte(Map + MAP_BREAK) = 0
    CardCount = 0
    was = Halted
    Halted = 1
    MemByte(Map + MAP_LOOK) = 1              ' (every other thread comes to Enter at its next statement, and waits there)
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
#If EditBuild Then
        Case "pass": What = 4: Exit Do
#Else
        Case "pass": What = 0: Exit Do
#End If
        Case "end": Stopped = -1: Exit Do
        Case "next"
            If What < 3 Then n = NextAt(F, CLng(w(1)), Val(w(2))) Else n = 0
            If n > 0 Then
                target = n
#If EditBuild Then
                If IsWaiting(F) Then MemLong(MemLongLong(F + DF_MORE) + X_NEXT) = n Else MemLong(F + DF_AT) = n
#Else
                MemLong(F + DF_AT) = n
#End If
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
        Case "patch": Tell Patched(PlainText(w(1)), F, What)
        Case "at": Pass CLngLng(w(1)), Mid$(cmd, 5 + Len(w(1)))
#End If
        Case Else: Tell "no" & vbTab & "unknown: " & DebugField(w(0))
        End Select
    Loop
    StepThread = Owner
    If What = 3 And StepMode <> 0 Then StepMode = STEP_INTO
    If F <> 0 Then StepDepth = MemLongLong(F + DF_DEPTH)
#If EditBuild Then
    ' its code has changed: the new one goes on here. (After an error that is passed on, or a Stop, the old one ends its statement first)
    If Stopped <> -1 And F <> 0 And (What < 2 Or target <> 0) Then
        If IsWaiting(F) Then
            If GoOver(F, False) Then Stopped = -3: SkipFrame = F: SkipAt = MemLong(F + DF_AT)
            target = 0: What = 0
        End If
    End If
#End If
    If What = 5 And Stopped <> -1 Then Stopped = 1: StepMode = 0
    If Stopped <> -1 And What <> 5 Then
        If target = 0 And What = 1 Then target = MemLong(F + DF_AT)          ' the statement is tried again
        If target <> 0 Then
            Stopped = target
            SkipFrame = F
            SkipAt = target
        End If
    End If
#If EditBuild Then
    MemByte(Map + MAP_LOOK) = IIf(StepMode <> 0 Or WatchCount > 0 Or SkipFrame <> 0 Or LookOnce <> 0 Or was <> 0, 1, 0)
    LookOnce = 0
#Else
    MemByte(Map + MAP_LOOK) = IIf(StepMode <> 0 Or WatchCount > 0 Or SkipFrame <> 0 Or was <> 0, 1, 0)
#End If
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
#If EditBuild Then
    If Not MayGo(MemLongLong(p + DP_BLOCKS), MemLong(AtNow(F) + 4) \ 256, MemLong(r + 4) \ 256) Then NextAt = -1: Exit Function
#Else
    If Not MayGo(MemLongLong(p + DP_BLOCKS), MemLong(Statement(F, MemLong(F + DF_AT)) + 4) \ 256, MemLong(r + 4) \ 256) Then NextAt = -1: Exit Function
#End If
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
' File is a library that the compiler made (PatchMaker.bas). Its UbePatch has four lists, each as its length and its address:
' - procedures that are others: +0 where each begins in the program, +8 its new version, +16 the table of the version that is in use, +24 the new
'   table, +32 what a running one needs to go on. A procedure of the program begins with two bytes that do nothing, and has 16 free ones before it: there goes
'   a jump, and the two become one to that. Whoever has the procedure's address gets the new version so.
' - tables of procedures whose code stays, but not its lines or names: where it is, and what is written over it.
' - the same for the tables of modules.
' - single addresses in tables of the program, of handlers for example: where, and what is written there.

Private Function Patched(ByVal File As String, ByVal F As LongLong, ByVal What As Long) As String
    Dim h As LongLong, t As LongLong, e As LongLong, k As LongLong, why As String, first As Integer, jump As LongLong, all As LongLong, isHere As Boolean
    h = SysDebugLoad(File, t)
    If h = 0 Then Patched = "no" & vbTab & "the library with the changes cannot be loaded": Exit Function
    all = MemLongLong(t + 8)
    For k = 0 To MemLongLong(t) - 1
        e = all + E_BYTES * k
        first = MemInteger(MemLongLong(e))
        If first <> &H9066 And first <> &HF0EB Then why = DebugText(MemLongLong(MemLongLong(e + E_NEWTABLE))) & " has no room for a jump": Exit For
        why = Elsewhere(e)
        If why <> "" Then Exit For
    Next
    ' the procedures of this thread that run and are others: they get the new tables, and give them back if one of them cannot go on
    If why = "" Then why = BringAll(t, F, What, isHere)
    If why <> "" Then PutBack: SysDebugUnload h: Patched = "no" & vbTab & DebugField(why): Exit Function
    jump = &H25FF^                                      ' jmp to the address in the next eight bytes
    first = &HF0EB                                      ' jmp to 14 bytes before the procedure
    For k = 0 To MemLongLong(t) - 1
        e = all + E_BYTES * k
        If Not SysDebugWrite(MemLongLong(e) - 14, VarPtr(jump), 6) Then Exit For
        If Not SysDebugWrite(MemLongLong(e) - 8, e + 8, 8) Then Exit For
        If Not SysDebugWrite(MemLongLong(e), VarPtr(first), 2) Then Exit For
        If MemLongLong(e + E_OVER) <> 0 Then
            ' whoever still runs the old one learns it at the next line
            If Not SysDebugWrite(MemLongLong(e + E_OLDTABLE) + DP_NEWER, VarPtr(e), 8) Then Exit For
            AskAtEachLine MemLongLong(e + E_OLDTABLE)
        End If
    Next
    ' (the library stays: a procedure before the one that failed may lead there)
    If k < MemLongLong(t) Then PutBack: Patched = "no" & vbTab & "the system does not let the program's code be changed": Exit Function
    UndoCount = 0
    If isHere Then LookOnce = 1
    all = MemLongLong(t + 24)
    For k = 0 To MemLongLong(t + 16) - 1
        MoveTable MemLongLong(all + 16 * k), MemLongLong(all + 16 * k + 8)
    Next
    all = MemLongLong(t + 40)
    For k = 0 To MemLongLong(t + 32) - 1
        If Not SysDebugWrite(MemLongLong(all + 16 * k), MemLongLong(all + 16 * k + 8), DM_BYTES) Then why = "x"
    Next
    ' (the handlers of events, and what a class has for calls by name, for Class_Initialize and Class_Terminate)
    h = MemLongLong(t + 56)
    For k = 0 To MemLongLong(t + 48) - 1
        If Not SysDebugWrite(MemLongLong(h + 16 * k), h + 16 * k + 8, 8) Then why = "x"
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
    Dim b(0 To 10) As LongLong, slots As LongLong, k As Long, n As Long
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

' Why another thread keeps the procedure of entry E from being changed: it runs it, and it could not go on where that is. Each thread changes its own frames, at
' its next statement (DebugStep); here they are only read.
Private Function Elsewhere(ByVal E As LongLong) As String
    Dim k As Long, f As LongLong, id As Long, t As LongLong, n As Long, o As LongLong, runs As Boolean
    id = SysThreadId()
    SysLockEnter ListLock
    runs = (ListCount = MOST_THREADS)
    For k = 0 To ListCount - 1
        If ListId(k) <> id Then
            f = MemLongLong(ListTop(k))
            Do While f <> 0
                t = MemLongLong(f + 8)
                If t = MemLongLong(E + E_OLDTABLE) Then
                    runs = True
                    o = MemLongLong(E + E_OVER)
                    n = NumberNow(f)
                    If o <> 0 And n > 0 And n < MemLongLong(o + O_COUNTS) Then
                        n = MemLong(MemLongLong(o + O_MAP) + M_BYTES * CLngLng(n))
                        If n = 0 Or (Abs(n) And IS_HEADER) <> 0 Then Elsewhere = InBlock(E)
                    End If
                Else
                    Do While MemLongLong(t + DP_NEWER) <> 0
                        t = MemLongLong(MemLongLong(t + DP_NEWER) + E_NEWTABLE)
                        If t = MemLongLong(E + E_OLDTABLE) Then runs = True
                    Loop
                End If
                f = MemLongLong(f)
            Loop
        End If
    Next
    SysLockLeave ListLock
    If runs And MemLongLong(E + E_OVER) = 0 Then Elsewhere = DebugText(MemLongLong(E + E_WHY))
End Function

Private Function InBlock(ByVal E As LongLong) As String
    InBlock = "the With or SyncLock block that " & DebugText(MemLongLong(MemLongLong(E + E_NEWTABLE))) & " is in has changed or is gone"
End Function

' ---- a running procedure whose code is another now
' It goes on in the new version, with its variables: std-lib's part of PatchMaker.WriteOver. BringUp gives the frame the new version's table, and a list
' of where its variables are, as that numbers them; the old code runs on to its next statement, asks there (DebugStep), and GoOver has it call the new
' version's form (CodeGen's "dbg.over"). That works in the same frame, so there is one line for it in the call stack; when it comes back
' the old one only lets go what the new one did not know.

' F runs a code that is not the newest.
Private Function IsOld(ByVal F As LongLong) As Boolean
    If MemLongLong(MemLongLong(F + 8) + DP_NEWER) <> 0 Then IsOld = True Else IsOld = IsWaiting(F)
End Function

Private Function IsWaiting(ByVal F As LongLong) As Boolean
    Dim x As LongLong
    x = MemLongLong(F + DF_MORE)
    If x <> 0 Then IsWaiting = (MemLong(x + X_STATE) = XS_WAITS)
End Function

Private Function PlainNumber(ByVal N As Long) As Long
    PlainNumber = Abs(N) And Not IS_HEADER
End Function

' Number N in list Which (0 the statements, 1 the handlers, 2 the GoSubs) of X; 0: there is none.
Private Function Listed(ByVal X As LongLong, ByVal Which As Long, ByVal N As Long) As Long
    If N > 0 And N < MemLongLong(X + X_LENGTHS + 8 * Which) Then Listed = MemLong(MemLongLong(X + X_LISTS + 8 * Which) + 4 * CLngLng(N))
End Function

' Every change since F began.
Private Sub BringUp(ByVal F As LongLong)
    Dim e As LongLong
    Do
        e = MemLongLong(MemLongLong(F + 8) + DP_NEWER)
        If e = 0 Then Exit Do
        If MemLongLong(e + E_OVER) = 0 Then Exit Do
        BringOne F, e
    Loop
End Sub

' F gets the table of entry E, and a record of what its code needs to go over.
Private Sub BringOne(ByVal F As LongLong, ByVal E As LongLong)
    Dim x As LongLong, was As LongLong, o As LongLong, vars As LongLong, old As LongLong, r As LongLong, b As LongLong, k As LongLong, n As LongLong, p As LongLong, j As Long, v As Long, waits As Boolean
    o = MemLongLong(E + E_OVER)
    was = MemLongLong(F + DF_MORE)
    waits = IsWaiting(F)
    old = DebugVars(F)
    x = MemAlloc(X_BYTES)
    MemLongLong(x + X_FORM) = MemLongLong(o + O_FORM)
    MemLongLong(x + X_OVER) = o
    MemLongLong(x + X_BEFORE) = was
    n = MemLongLong(o + O_COUNTS + 8)
    vars = MemAlloc(8 * n + 8)
    MemLongLong(x + X_VARS) = vars
    For k = 0 To n - 1
        r = MemLongLong(o + O_VARS) + 24 * k
        If MemLongLong(r) >= 0 Then
            MemLongLong(vars + 8 * k) = MemLongLong(old + 8 * MemLongLong(r))
        ElseIf MemLongLong(r + 8) <> 0 Then
            MemLongLong(vars + 8 * k) = MemLongLong(r + 8)
        ElseIf MemLongLong(r + 16) <> 0 Then
            b = MemAlloc(MemLongLong(r + 16) + 16)
            MemLongLong(b) = MemLongLong(x + X_BLOCKS)
            MemLongLong(x + X_BLOCKS) = b
            MemLongLong(vars + 8 * k) = b + 16
        End If
    Next
    For k = 0 To n - 1
        r = MemLongLong(o + O_VARS) + 24 * k
        If MemLongLong(r) < -1 Then MemLongLong(vars + 8 * k) = MemLongLong(vars + 8 * (-2 - MemLongLong(r)))
    Next
    ' (0 the statements, 1 the handlers, 2 the GoSubs; O_COUNTS has the variables between)
    For j = 0 To 2
        If waits Then n = MemLongLong(was + X_LENGTHS + 8 * j) Else n = MemLongLong(o + O_COUNTS + IIf(j = 0, 0, 8 + 8 * j))
        p = MemAlloc(4 * n + 4)
        MemLongLong(x + X_LISTS + 8 * j) = p
        For k = 1 To n - 1
            If waits Then v = Listed(was, j, k) Else v = k
            MemLong(p + 4 * k) = Through(o, j, v)
        Next
        If j = 0 Then
            MemLongLong(x + X_ARRIVE) = MemAlloc(4 * n + 4)
            For k = 1 To n - 1
                If waits Then v = MemLong(MemLongLong(was + X_ARRIVE) + 4 * k) Else v = k
                MemLong(MemLongLong(x + X_ARRIVE) + 4 * k) = InMap(o, v, M_ARRIVE)
            Next
        End If
        MemLongLong(x + X_LENGTHS + 8 * j) = n
    Next
    For j = 0 To 4
        If waits Then
            MemLongLong(x + X_CELLS + 8 * j) = MemLongLong(was + X_CELLS + 8 * j)
        Else
            k = MemLongLong(o + O_CELLS + 40 + 8 * j)
            If k >= 0 Then MemLongLong(x + X_CELLS + 8 * j) = MemLongLong(old + 8 * k)
        End If
    Next
    j = MemLong(F + DF_AT)
    If waits Then
        MemLong(x + X_FOLLOW) = MemLong(was + X_FOLLOW)
        j = Listed(was, 0, j)
        ' (a statement that an earlier change took out may be back, as after Undo: it has been run, so what stands before the one that follows is no new line to run)
        If j > 0 Then
            MemLong(x + X_AFTER) = InMap(o, PlainNumber(j), M_AFTER)
            If MemLong(x + X_AFTER) = 0 Then MemLong(x + X_AFTER) = InMap(o, MemLong(was + X_AFTER), M_ARRIVE)
        Else
            MemLong(x + X_AFTER) = PlainNumber(InMap(o, MemLong(was + X_AFTER), 0))
        End If
    Else
        MemLong(x + X_FOLLOW) = InMap(o, j, M_FOLLOW)
        MemLong(x + X_AFTER) = InMap(o, j, M_AFTER)
        If MemLong(x + X_AFTER) = 0 Then MemLong(x + X_AFTER) = InMap(o, MemLong(x + X_FOLLOW), M_ARRIVE)
    End If
    If waits Then If MemLong(was + X_NEXT) <> 0 Then MemLong(x + X_NEXT) = PlainNumber(Through(o, 0, MemLong(was + X_NEXT)))
    If was <> 0 Then MemLong(x + X_LEVEL) = MemLong(was + X_LEVEL)
    MemLong(x + X_STATE) = XS_WAITS
    MemLongLong(F + 8) = MemLongLong(E + E_NEWTABLE)
    MemLongLong(F + DF_MORE) = x
End Sub

' What record O says about statement N.
Private Function InMap(ByVal O As LongLong, ByVal N As Long, ByVal What As Long) As Long
    If N > 0 And N < MemLongLong(O + O_COUNTS) Then InMap = MemLong(MemLongLong(O + O_MAP) + M_BYTES * CLngLng(N) + What)
End Function

' What V, a number that an earlier change gave, is after the change with record O. For statements: negative when one of them is not the same any more.
Private Function Through(ByVal O As LongLong, ByVal Which As Long, ByVal V As Long) As Long
    Dim n As Long, r As Long
    n = PlainNumber(V)
    If n = 0 Or n >= MemLongLong(O + O_COUNTS + IIf(Which = 0, 0, 8 + 8 * Which)) Then Exit Function
    If Which = 0 Then r = InMap(O, n, 0) Else r = MemLong(MemLongLong(O + O_HANDS - 8 + 8 * Which) + 4 * CLngLng(n))
    If r = 0 Then Exit Function
    Through = PlainNumber(r) Or ((Abs(V) Or Abs(r)) And IS_HEADER)
    If V < 0 Or r < 0 Then Through = -Through
End Function

' The frames of this thread that run a procedure of the patch at T. Gives why one cannot go on; IsHere: there are some.
Private Function BringAll(ByVal T As LongLong, ByVal F As LongLong, ByVal What As Long, IsHere As Boolean) As String
    Dim up As LongLong, k As LongLong, e As LongLong, n As Long, x As LongLong
    up = Top
    Do While up <> 0
        For k = 0 To MemLongLong(T) - 1
            e = MemLongLong(T + 8) + E_BYTES * k
            If MemLongLong(e + E_OLDTABLE) = MemLongLong(up + 8) Then
                If MemLongLong(e + E_OVER) = 0 Then BringAll = DebugText(MemLongLong(e + E_WHY)): Exit Function
                BringOne up, e
                x = MemLongLong(up + DF_MORE)
                Undo up, e
                IsHere = True
                n = Listed(x, 0, MemLong(up + DF_AT))
                If MemLong(x + X_NEXT) <> 0 Then n = MemLong(x + X_NEXT)
                ' (one that is in the middle of a statement ends it in the old code: that must not lead into a block that is another)
                If n = 0 Or ((up <> F Or What > 1) And (Abs(n) And IS_HEADER) <> 0) Then BringAll = InBlock(e): Exit Function
                If Not Fits(x) Then BringAll = "the error handler or GoSub that " & DebugText(MemLongLong(MemLongLong(e + E_NEWTABLE))) & " is in has changed or is gone": Exit Function
                Exit For
            End If
        Next
        up = MemLongLong(up)
    Loop
End Function

Private Sub Undo(ByVal F As LongLong, ByVal E As LongLong)
    If UndoCount = 0 Then ReDim UndoFrame(0 To 31): ReDim UndoTable(0 To 31)
    If UndoCount > UBound(UndoFrame) Then ReDim Preserve UndoFrame(0 To 2 * UndoCount): ReDim Preserve UndoTable(0 To 2 * UndoCount)
    UndoFrame(UndoCount) = F
    UndoTable(UndoCount) = MemLongLong(E + E_OLDTABLE)
    UndoCount = UndoCount + 1
End Sub

Private Sub PutBack()
    Dim x As LongLong
    Do While UndoCount > 0
        UndoCount = UndoCount - 1
        x = MemLongLong(UndoFrame(UndoCount) + DF_MORE)
        MemLongLong(UndoFrame(UndoCount) + DF_MORE) = MemLongLong(x + X_BEFORE)
        MemLongLong(UndoFrame(UndoCount) + 8) = UndoTable(UndoCount)
        FreeOne x
    Loop
End Sub

' What the old code left of On Error and GoSub has its place in the new one.
Private Function Fits(ByVal X As LongLong) As Boolean
    Dim c As LongLong, o As LongLong, p As LongLong, mode As Long
    o = MemLongLong(X + X_OVER)
    c = MemLongLong(X + X_CELLS)
    If c <> 0 Then
        mode = MemLong(c)
        If mode = 1 Then If Listed(X, 1, MemLong(MemLongLong(X + X_CELLS + 8 * C_HAND))) = 0 Then Exit Function
        If MemLong(MemLongLong(X + X_CELLS + 8 * C_INSIDE)) <> 0 Then
            ' (Resume goes back to the statement of the error: it must be there)
            If Listed(X, 0, MemLong(MemLongLong(X + X_CELLS + 8 * C_ERROR))) <= 0 Then Exit Function
            mode = 1
        End If
        If mode <> 0 And MemLongLong(o + O_CELLS) < 0 Then Exit Function
    End If
    c = MemLongLong(X + X_CELLS + 8 * C_GOSUB)
    If c <> 0 Then
        p = MemLongLong(c)
        If p <> 0 And MemLongLong(o + O_CELLS + 8 * C_GOSUB) < 0 Then Exit Function
        Do While p <> 0
            If Listed(X, 2, MemLong(p + 8)) = 0 Then Exit Function
            p = MemLongLong(p)
        Loop
    End If
    Fits = True
End Function

' The old code of F is at a statement, and goes over to the new one: True. False: not here, it is in a block that is another. Comes: it has ended
' another statement since the change and comes to this one; else it stands before it.
Private Function GoOver(ByVal F As LongLong, ByVal Comes As Boolean) As Boolean
    Dim x As LongLong, o As LongLong, vars As LongLong, n As Long, c(0 To 4) As LongLong, d(0 To 4) As LongLong, j As Long, p As LongLong
    x = MemLongLong(F + DF_MORE)
    If x = 0 Then Exit Function
    j = MemLong(F + DF_AT)
    n = PlainNumber(Listed(x, 0, j))
    If Comes And n <> 0 Then
        n = MemLong(MemLongLong(x + X_ARRIVE) + 4 * CLngLng(j))
        If j = MemLong(x + X_FOLLOW) And MemLong(x + X_AFTER) <> 0 Then n = MemLong(x + X_AFTER)
    End If
    If MemLong(x + X_NEXT) <> 0 Then n = MemLong(x + X_NEXT)
    If n = 0 Then Exit Function
    If Not Fits(x) Then Exit Function
    o = MemLongLong(x + X_OVER)
    vars = MemLongLong(x + X_VARS)
    For j = 0 To 4
        c(j) = MemLongLong(x + X_CELLS + 8 * j)
        If MemLongLong(o + O_CELLS + 8 * j) >= 0 Then d(j) = MemLongLong(vars + 8 * MemLongLong(o + O_CELLS + 8 * j))
    Next
    ' (where both have one of the five it is the same place)
    If c(C_MODE) <> 0 And d(C_MODE) <> 0 Then
        MemLong(d(C_HAND)) = Listed(x, 1, MemLong(c(C_HAND)))
        MemLong(d(C_ERROR)) = PlainNumber(Listed(x, 0, MemLong(c(C_ERROR))))
    End If
    If c(C_GOSUB) <> 0 Then
        p = MemLongLong(c(C_GOSUB))
        Do While p <> 0
            MemLong(p + 8) = Listed(x, 2, MemLong(p + 8))
            p = MemLongLong(p)
        Loop
    End If
    MemLongLong(F + DF_MODE) = d(C_MODE)
    MemLongLong(F + DF_HANDLER) = d(C_INSIDE)
    MemLong(F + DF_AT) = n
    MemLong(x + X_NEXT) = 0
    MemLong(x + X_STATE) = XS_RUNS
    MemLong(x + X_LEVEL) = MemLong(x + X_LEVEL) + 1
    GoOver = True
End Function

' F, whose code changed while it ran, leaves. False: the procedure ends, and has to be taken from the list. True: that was done, by a form in the same frame.
Private Function IsLeft(ByVal F As LongLong) As Boolean
    Dim x As LongLong, n As LongLong
    x = MemLongLong(F + DF_MORE)
    IsLeft = (MemLong(x + X_STATE) = XS_LEFT)
    If IsLeft Then MemLong(x + X_LEVEL) = MemLong(x + X_LEVEL) - 1
    MemLong(x + X_STATE) = XS_LEFT
    If MemLong(x + X_LEVEL) > 0 Then Exit Function
    MemLongLong(F + DF_MORE) = 0
    Do While x <> 0
        n = MemLongLong(x + X_BEFORE)
        FreeOne x
        x = n
    Loop
End Function

Private Sub FreeOne(ByVal X As LongLong)
    Dim j As Long, b As LongLong, n As LongLong
    For j = 0 To 2
        MemFree MemLongLong(X + X_LISTS + 8 * j)
    Next
    MemFree MemLongLong(X + X_VARS)
    MemFree MemLongLong(X + X_ARRIVE)
    b = MemLongLong(X + X_BLOCKS)
    Do While b <> 0
        n = MemLongLong(b)
        MemFree b
        b = n
    Loop
    MemFree X
End Sub

' The old code with table T asks at each of its lines from now on. (These bytes are its own: the new version has others.)
Private Sub AskAtEachLine(ByVal T As LongLong)
    Dim k As Long
    For k = 1 To MemLongLong(T + DP_COUNT)
        If (MemLong(MemLongLong(T + DP_STATEMENTS) + 12 * CLngLng(k) + 4) And 2) <> 0 Then MemByte(Map + SlotOf(T, k)) = MemByte(Map + SlotOf(T, k)) Or 4
    Next
End Sub
#End If

' ---------------------------------------------------------------- watches

Public Function DebugWatched(ByVal F As LongLong) As Long
    WatchSaid = Watched(F)
End Function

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
    Dim c As Long, k As Long, j As Long, n As Long, f As LongLong, a As LongLong, first As Long, last As LongLong, own() As LongLong, m As Long, isMixed As Boolean, isMore As Boolean
    ReDim At(0 To 63)
    ReDim Owned(0 To 63)
    If CardCount = 0 Then SetCards CStr(VarPtr(Card(0)))
    SysLockEnter ListLock
    For c = 0 To CardCount - 1
        a = Cards(c)
        f = 0
        first = 0: last = 0: m = 0
        For k = 0 To MemLong(MemLongLong(a + 16)) - 1
            If MemLong(MemLongLong(a) + 4 * CLngLng(k)) = Thread Then f = MemLongLong(MemLongLong(MemLongLong(a + 8) + 8 * CLngLng(k))): Exit For
        Next
        If f <> 0 Then
            ReDim own(0 To 63)
            Do While f <> 0
                If m > UBound(own) Then ReDim Preserve own(0 To 2 * m)
                own(m) = f
                m = m + 1
                ' (from here on another thread's, for which this one works: DebugLend)
                If f < last Then isMixed = True
                last = f
                f = MemLongLong(f)
            Loop
            If n + m > UBound(At) Then ReDim Preserve At(0 To 2 * (n + m)): ReDim Preserve Owned(0 To 2 * (n + m))
            If isMixed Then
                last = 0
                For k = 0 To m - 1
                    f = own(k)
                    If f < last Then first = n
                    last = f
                    j = n
                    Do While j > first
                        If At(j - 1) < f Then Exit Do
                        At(j) = At(j - 1): Owned(j) = Owned(j - 1)
                        j = j - 1
                    Loop
                    At(j) = f: Owned(j) = a
                    n = n + 1
                Next
            Else
                ' two rows that are in order, into one, from the end: a deep recursion may have 100,000 frames in each
                j = n - 1: k = m - 1
                n = n + m
                Do While k >= 0
                    If j >= 0 Then isMore = (At(j) > own(k)) Else isMore = False
                    If isMore Then
                        At(j + k + 1) = At(j): Owned(j + k + 1) = Owned(j)
                        j = j - 1
                    Else
                        At(j + k + 1) = own(k): Owned(j + k + 1) = a
                        k = k - 1
                    End If
                Loop
            End If
        End If
    Next
    SysLockLeave ListLock
    AllFrames = n
End Function

' A command about the frame number K (0 the newest) of the thread that is stopped: the part that has it answers. (A part's strings are
' its own: another could not free them.)
' It is called by address, as an event is: End in what it runs, or the debugger's End where that has stopped, ends the program there.
' Else the End would come through here to the statement that stopped, which takes its answer from Stopped and would go on.
Private Sub AskFrame(ByVal K As String, ByVal Cmd As String)
    Dim at() As LongLong, owned() As LongLong, n As Long, i As Long, done As Long, f As LongLong, part As LongLong
    n = AllFrames(Owner, at, owned)
    part = VarPtr(Card(0))
    If n > 0 Then
        i = Val(K)
        If i >= n Then i = n - 1
        f = at(i): part = owned(i)
    End If
    done = ComCall(MemLongLong(part + 32), -1, f, MemLongLong(VarPtr(Cmd)))
    ' (a step out of what it ran has ended here)
    StepMode = 0
    SkipFrame = 0
End Sub

Private Sub Answer(ByVal F As LongLong, ByVal Cmd As String)
    Dim w() As String
    w = Split(Cmd & vbTab & vbTab & vbTab, vbTab)
    Select Case w(0)
    Case "locals": Tell EvalLocals(F)
    Case "open": Tell EvalOpen(F, PlainText(w(2)), CLngLng(w(3)), w(4) = "free")
    Case "value": Tell EvalValue(F, PlainText(w(2)), w(3) = "free")
    Case "do": Tell EvalDo(F, PlainText(w(2)))
#If EditBuild Then
    Case "base": Tell "ok" & vbTab & CStr(Program)
    Case "patch"
        ' (all its procedures that run wait for the one that stopped, in another part; those that are others now change over at their next statement)
        Tell Patched(PlainText(w(1)), 0, 3)
        If LookOnce <> 0 Then LookOnce = 0: MemByte(Map + MAP_LOOK) = 1
#End If
    End Select
End Sub

#If EditBuild Then
' "base" and "patch" for the part with this Card, which says the answer to the debugger itself.
Private Sub Pass(ByVal Which As LongLong, ByVal Cmd As String)
    Dim done As Long
    done = ComCall(MemLongLong(Which + 32), -1, 0^, MemLongLong(VarPtr(Cmd)))
    If done = 0 Then Tell "no" & vbTab & "that part of the program has no debugger"
End Sub
#End If

' The same for another part, on whose behalf this thread is stopped. Cmd: its string. (Called by address, as a C function.)
Public Function DebugRelay(ByVal F As LongLong, ByVal Cmd As LongLong) As Long
    Dim was As Long
    If State <> 2 Then Exit Function
    Enter
    was = Halted
    Halted = 1
    Answer F, DebugText(Cmd)
    StepMode = 0
    SkipFrame = 0
    Halted = was
    Leave
    DebugRelay = 1
End Function

Private Function Position(ByVal F As LongLong) As String
    If F = 0 Then Position = vbTab & vbTab & "0": Exit Function
    Position = ModuleName(F) & vbTab & ProcName(F) & vbTab & CStr(DebugLine(F))
End Function

' Module, procedure, line, column; Parted: with the part's card as a fifth field. An endless recursion may have 100,000 and more: then only the newest
' STACK_ROWS, a row without names that has the number of those left out as its column, and for each procedure that is not among the newest ones its newest
' call, with that frame's number (AskFrame) as a last field: what the debugger wants to know of a running procedure is there, however deep it is.
Private Function StackText(ByVal Thread As String, ByVal Parted As Boolean) As String
    Dim at() As LongLong, owned() As LongLong, n As Long, k As Long, id As Long, rows() As String, count As Long, seen() As LongLong, others As Long, isWanted As Boolean
    id = Val(Thread)
    If id = 0 Then id = Owner
    n = AllFrames(id, at, owned)
    ReDim rows(0 To 255)
    rows(0) = "stack": count = 1
    If n > STACK_ROWS + 1 Then ReDim seen(0 To SEEN_SIZE - 1)
    For k = 0 To n - 1
        If n > STACK_ROWS + 1 Then
            If k = STACK_ROWS Then count = count + 1                ' (its row)
            isWanted = IsFirst(seen, others, MemLongLong(at(k) + 8)) Or k < STACK_ROWS
        Else
            isWanted = True
        End If
        If isWanted Then
            If count > UBound(rows) Then ReDim Preserve rows(0 To 2 * count)
            rows(count) = Position(at(k)) & vbTab & CStr(DebugColumn(at(k)))
            If Parted Then rows(count) = rows(count) & vbTab & CStr(owned(k))
            If k >= STACK_ROWS And n > STACK_ROWS + 1 Then rows(count) = rows(count) & vbTab & CStr(k)
            count = count + 1
        End If
    Next
    If n > STACK_ROWS + 1 Then rows(STACK_ROWS + 1) = vbTab & vbTab & "0" & vbTab & CStr(n - (count - 2))
    ReDim Preserve rows(0 To count - 1)
    StackText = Join(rows, vbLf)
End Function

' The procedure with the table P comes for the first time. (Seen: a table in which its place follows from its address.)
Private Function IsFirst(Seen() As LongLong, Count As Long, ByVal P As LongLong) As Boolean
    Dim k As Long
    k = CLng((P \ 8) And (SEEN_SIZE - 1))
    Do Until Seen(k) = 0
        If Seen(k) = P Then Exit Function
        k = (k + 1) And (SEEN_SIZE - 1)
    Loop
    If Count >= SEEN_SIZE \ 2 Then Exit Function
    Seen(k) = P
    Count = Count + 1
    IsFirst = True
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

' The IDE runs the components of a group with the program, each in its own folder: where the one is that programs know as File. "": it is not one of them.
' (UBE_PARTS has a line for each: the name, a tab, the file)
Public Function DebugPartAt(ByVal File As String) As String
    Dim t As String, p As LongLong, q As LongLong
    t = vbLf & Environ$("UBE_PARTS") & vbLf
    p = InStr(1, t, vbLf & File & vbTab, vbTextCompare)
    If p = 0 Then Exit Function
    p = p + Len(File) + 2
    q = InStr(p, t, vbLf)
    DebugPartAt = Mid$(t, p, q - p)
End Function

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

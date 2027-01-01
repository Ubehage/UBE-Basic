VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ScriptRun"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' A script for the debugger: each line is a command, and what it gives is written to the console. $name is a value from the command line,
' and $here the folder it is run in, with a separator at the end.
'   start file [arguments]   startinto file [arguments] (stops at its first line)   launch file (without waiting)
'   go   into   over   out   pass   end   runto Module Line   next Line [Column]       (all but next wait until it stops again)
'   run (as go, without waiting)   wait [milliseconds]   pause (Break)   sleep milliseconds   kill
'   break Module Line   clear Module Line   errors unhandled|class|all
'   stack [thread]   stackrest (from the row of the calls that are left out)   threads   modules   locals   open expression   more N expression   value expression   tip expression (runs no code)   do statement
'   frame N: the procedure of the call stack that locals, open, value and do are for
'   watch expression   whentrue expression   whenchanged expression   in Module Procedure (for the next watches; in * *)   unwatch N   watches
'   change file N text: line N of a source file counts as text (the file stays as it is)
'   insert file N text: a new line before line N   remove file N   (for all three: only the text that the compiler gets)
'   patch compiler arguments: compiles with the changed lines, and the program takes what has changed (it is made with -edit)
'   patchof file compiler arguments: the same for the DLL or control that has this source file
'   patience milliseconds: what do and ? ask for counts as running after that (-1, as at first: they wait)
'   say text   # a remark
Option Explicit

Private WithEvents mDbg As Debugger
Attribute mDbg.VB_VarHelpID = -1
Private mFrame As Long
Private mModule As String
Private mProc As String
Private mLimit As Long
Private mOver As Boolean
Private mPatience As Long
Private mForced As Boolean           ' the program is ended by force: its exit code is another one on each system
Private mFiles(0 To 9) As String      ' the changed sources, and their texts
Private mTexts(0 To 9) As String
Private mLines(0 To 9) As String      ' for each line, with a blank after it, where it was when the program took the last change; 0: it is new

Private Sub Class_Initialize()
    Set mDbg = New Debugger
    mModule = "*": mProc = "*"
    mLimit = 20000
    mPatience = -1
End Sub

Public Sub Play(ByVal CommandLine As String)
    Dim args() As String, k As Long, text As String, lines() As String, one As String, b() As Byte, n As Long
    args = Split(Trim$(CommandLine), " ")
    If UBound(args) < 0 Then WriteOut "DebugScript script-file [name=value ...]": Exit Sub
    n = FreeFile
    Open args(0) For Binary Access Read As #n
    ReDim b(0 To LOF(n) - 1)
    Get #n, , b
    Close #n
    text = StrConv(b, vbUnicode)
    lines = Split(Replace(text, vbCr, ""), vbLf)
    For k = 0 To UBound(lines)
        one = Trim$(lines(k))
        If one <> "" And Left$(one, 1) <> "#" Then
            For n = 1 To UBound(args)
                If InStr(args(n), "=") > 0 Then one = Replace(one, "$" & Left$(args(n), InStr(args(n), "=") - 1), Mid$(args(n), InStr(args(n), "=") + 1))
            Next
            one = Replace(one, "$here", HereFolder())
            WriteOut "> " & Trim$(lines(k))
            Perform one
            If mOver Then Exit For
        End If
    Next
    If mDbg.State <> dbgNotRunning Then
        WriteOut "(the script ends, and the program with it)"
        mDbg.EndProgram
        mDbg.Wait 5000
    End If
End Sub

Private Sub WriteOut(ByVal Text As String)
    Console.WriteLine Text
End Sub

' The rows of a list, two spaces in.
Private Sub WriteRows(ByVal Text As String)
    Dim r() As String, w() As String, k As Long, j As Long, s As String
    r = Split(Text, vbLf)
    For k = 0 To UBound(r)
        If r(k) <> "" Then
            w = Split(r(k), vbTab)
            s = " "
            For j = 0 To UBound(w)
                s = s & IIf(j = 0, " ", " | ") & mDbg.Plain(w(j))
            Next
            WriteOut s
        End If
    Next
End Sub

Private Sub WaitNow()
    If Not mDbg.Wait(mLimit) Then
        WriteOut "  (still running after " & mLimit & " ms)"
        mOver = True
    End If
End Sub

Private Sub Perform(ByVal Text As String)
    Dim w() As String, rest As String, isHeld As Boolean, s As String, stopped As Boolean
    On Error GoTo Failed
    w = Split(Text & "   ", " ")
    rest = Trim$(Mid$(Text, Len(w(0)) + 1))
    Select Case LCase$(w(0))
    Case "start", "startinto"
        If Not mDbg.Start(w(1), Trim$(Mid$(rest, Len(w(1)) + 1)), , LCase$(w(0)) = "startinto") Then WriteOut "  cannot start " & w(1): mOver = True: Exit Sub
        WaitNow
    Case "launch"
        If Not mDbg.Start(w(1), Trim$(Mid$(rest, Len(w(1)) + 1))) Then WriteOut "  cannot start " & w(1): mOver = True
    Case "go": mDbg.Continue: WaitNow
    Case "into": mDbg.StepInto: WaitNow
    Case "over": mDbg.StepOver: WaitNow
    Case "out": mDbg.StepOut: WaitNow
    Case "pass": mDbg.PassError: WaitNow
    Case "end", "kill"
        mForced = (mDbg.State = dbgRunning)
        mDbg.EndProgram
        WaitNow
        mForced = False
    Case "run": mDbg.Continue
    Case "wait"
        If Val(w(1)) = 0 Then
            WaitNow
        ElseIf Not mDbg.Wait(Val(w(1))) Then
            WriteOut "  (running)"
        End If
    Case "pause": mDbg.Break
    Case "sleep": If mDbg.State = dbgBreak Then PortSleep Val(w(1)) Else mDbg.Wait Val(w(1))
    Case "limit": mLimit = Val(w(1))
    Case "patience": mPatience = Val(w(1))
    Case "runto"
        If mDbg.RunTo(w(1), Val(w(2))) Then WaitNow Else WriteOut "  that line is no statement"
    Case "next"
        s = mDbg.SetNext(Val(w(1)), Val(w(2)))
        If s = "" Then WriteOut "  next is " & mDbg.Module & "." & mDbg.Procedure & ", line " & Here() Else WriteOut "  no: " & s
    Case "break"
        If Not mDbg.SetBreakpoint(w(1), Val(w(2))) Then WriteOut "  that line is no statement"
    Case "clear": mDbg.SetBreakpoint w(1), Val(w(2)), False
    Case "clearall": mDbg.ClearBreakpoints
    Case "errors"
        mDbg.ErrorTrapping = IIf(w(1) = "all", dbgAllErrors, IIf(w(1) = "class", dbgInClassModule, dbgUnhandledErrors))
    Case "frame": mFrame = Val(w(1))
    Case "stack": WriteStack mDbg.CallStack(Val(w(1))), True
    Case "stackrest": WriteStack mDbg.CallStack, False
    Case "otherstack": OtherStack
    Case "threads": WriteOut "  " & CountOf(mDbg.Threads) & " threads"
    Case "modules": Modules
    Case "locals": WriteLocals mDbg.Locals(mFrame)
    Case "open": WriteLocals mDbg.Members(rest, mFrame)
    Case "more": WriteLocals mDbg.Members(Trim$(Mid$(rest, Len(w(1)) + 1)), mFrame, Val(w(1)))
    Case "value"
        WriteLocals mDbg.Value(rest, mFrame)
        If mDbg.State = dbgRunning Then WaitNow         ' (the value has ended the program, or is still worked out)
    Case "tip": WriteLocals mDbg.Value(rest, mFrame, True)
    Case "do", "?", "print"
        If LCase$(w(0)) <> "do" Then rest = Text
        s = mDbg.Execute(rest, mFrame, isHeld, mPatience)
        If isHeld Then
            WriteOut IIf(mDbg.State = dbgRunning, "  (it runs on)", "  (held up)")
        Else
            WriteShown s
        End If
    Case "in": mModule = w(1): mProc = w(2)
    Case "watch": WriteOut "  number " & mDbg.AddWatch(rest, dbgWatchValue, mModule, mProc)
    Case "whentrue": WriteOut "  number " & mDbg.AddWatch(rest, dbgBreakWhenTrue, mModule, mProc)
    Case "whenchanged": WriteOut "  number " & mDbg.AddWatch(rest, dbgBreakWhenChanged, mModule, mProc)
    Case "unwatch": mDbg.RemoveWatch Val(w(1))
    Case "watches"
        ' (at first "..." for those that need code)
        s = mDbg.Watches(mFrame)
        Do While mDbg.IsAsking
            If Not mDbg.Poll() Then PortSleep 1
        Loop
        If mDbg.State = dbgBreak Then s = mDbg.Watches(mFrame) Else WriteOut "  (it runs on)"
        WriteRows s
    Case "change": ChangeLine w(1), Val(w(2)), Mid$(Text, Len(w(0)) + Len(w(1)) + Len(w(2)) + 4)
    Case "insert": ChangeLine w(1), Val(w(2)), Mid$(Text, Len(w(0)) + Len(w(1)) + Len(w(2)) + 4), 1
    Case "remove": ChangeLine w(1), Val(w(2)), "", -1
    Case "patch": PatchNow w(1), Trim$(Mid$(rest, Len(w(1)) + 1)), ""
    Case "patchof": PatchNow w(2), Trim$(Mid$(rest, Len(w(1)) + Len(w(2)) + 2)), HereFolder() & w(1)
    Case "say": WriteOut "  " & rest
    Case Else: WriteOut "  unknown command"
    End Select
    Exit Sub
Failed:
    WriteOut "  error " & Err.Number & ": " & Err.Description
End Sub

Private Function HereFolder() As String
    HereFolder = CurDir$ & IIf(Left$(CurDir$, 1) = "/", "/", "\")
End Function

Private Function TextOf(ByVal File As String) As String
    Dim n As Integer, b() As Byte
    If Dir$(File) = "" Then Exit Function
    n = FreeFile
    Open File For Binary Access Read As #n
    If LOF(n) > 0 Then
        ReDim b(0 To LOF(n) - 1)
        Get #n, , b
        TextOf = StrConv(b, vbUnicode)
    End If
    Close #n
End Function

Private Sub ChangeLine(ByVal File As String, ByVal N As Long, ByVal Text As String, Optional ByVal More As Long)
    Dim k As Long, all() As String, was() As String
    For k = 0 To UBound(mFiles) - 1
        If mFiles(k) = File Or mFiles(k) = "" Then Exit For
    Next
    If mFiles(k) = "" Then mFiles(k) = File: mTexts(k) = Replace(TextOf(File), vbCr, "")
    all = Split(mTexts(k), vbLf)
    If N < 1 Or N > UBound(all) + 1 Then WriteOut "  there is no such line": Exit Sub
    If mLines(k) = "" Then NumberLines k
    was = Split(mLines(k), " ")
    If More = 1 Then
        all(N - 1) = Text & vbLf & all(N - 1)
        was(N - 1) = "0 " & was(N - 1)
    ElseIf More = -1 Then
        all(N - 1) = vbNullChar
        was(N - 1) = "x"
    Else
        all(N - 1) = Text
    End If
    mTexts(k) = Replace(Join(all, vbLf), vbNullChar & vbLf, "")
    mLines(k) = Replace(Join(was, " "), "x ", "")
End Sub

Private Sub NumberLines(ByVal K As Long)
    Dim j As Long, w() As String
    w = Split(mTexts(K), vbLf)
    For j = 0 To UBound(w)
        w(j) = CStr(j + 1)
    Next
    mLines(K) = Join(w, " ") & " "
End Sub

' For the compiler's -moved: "from-to>new ...".
Private Function MovedLines(ByVal K As Long) As String
    Dim w() As String, j As Long, first As Long, at As Long
    If mLines(K) = "" Then NumberLines K
    w = Split(mLines(K) & "0", " ")
    Do While j < UBound(w)
        If w(j) = "0" Then
            j = j + 1
        Else
            first = j
            at = CLng(w(j))
            Do
                j = j + 1
                If CLng(w(j)) <> at + j - first Then Exit Do
            Loop
            MovedLines = MovedLines & at & "-" & (at + j - first - 1) & ">" & (first + 1) & " "
        End If
    Loop
End Function

Private Sub PatchNow(ByVal Compiler As String, ByVal Arguments As String, ByVal Source As String)
    Dim here As String, list As String, moved As String, isTaken As Boolean, n As Integer, k As Long, id As Long, p As LongPtr, code As Long, said() As String, s As String
    here = HereFolder()
    For k = 0 To UBound(mFiles)
        If mFiles(k) <> "" Then
            n = FreeFile
            Open here & "changed" & k & ".txt" For Output As #n
            Print #n, mTexts(k);
            Close #n
            list = list & here & mFiles(k) & vbTab & here & "changed" & k & ".txt" & vbLf
            moved = moved & here & mFiles(k) & vbTab & MovedLines(k) & vbLf
        End If
    Next
    n = FreeFile
    Open here & "moved.txt" For Output As #n
    Print #n, moved;
    Close #n
    n = FreeFile
    Open here & "changed.txt" For Output As #n
    Print #n, list;
    Close #n
    If Dir$(here & "patch.log") <> "" Then Kill here & "patch.log"
    p = PortStart(Compiler, Arguments & " -patch " & mDbg.PatchBases(Source) & " -texts """ & here & "changed.txt"" -moved """ & here & "moved.txt"" -log """ & here & "patch.log""", "", "", id, True)
    If p = 0 Then WriteOut "  cannot start " & Compiler: mOver = True: Exit Sub
    Do Until PortEnded(p, code)
        PortSleep 5
    Loop
    PortClose p
    said = Split(Replace(TextOf(here & "patch.log"), vbCr, ""), vbLf)
    If code <> 0 And UBound(said) < 1 Then WriteOut "  the compiler ended with " & code & " and said nothing"
    For k = 0 To UBound(said)
        If said(k) = "patch none" Then
            WriteOut "  nothing has changed"
            isTaken = True
        ElseIf Left$(said(k), 6) = "patch " Then
            s = mDbg.ApplyPatch(Mid$(said(k), 7), Source)
            WriteOut IIf(s = "", "  changed", "  no: " & s)
            If s = "" Then isTaken = True
        ElseIf said(k) <> "" And Left$(said(k), 5) <> "work " Then
            WriteOut "  " & Replace(said(k), here, "")
        End If
    Next
    ' (what is not taken stays a change against what runs)
    If isTaken Then
        For k = 0 To UBound(mFiles)
            mLines(k) = ""
        Next
    End If
End Sub

' The line, and the column when it is not the line's first statement.
Private Function Here() As String
    Here = mDbg.Line
    If mDbg.Column > 0 Then Here = Here & " column " & mDbg.Column
End Function

Private Function CountOf(ByVal Text As String) As Long
    CountOf = UBound(Split(Text & " ", vbLf))
End Function

' The call stack; WithNewest: also the calls before the row of those that are left out.
Private Sub WriteStack(ByVal Text As String, ByVal WithNewest As Boolean)
    Dim r() As String, w() As String, k As Long, isRest As Boolean
    r = Split(Text, vbLf)
    For k = 0 To UBound(r)
        If r(k) <> "" Then
            w = Split(r(k), vbTab)
            If w(1) = "" Then
                isRest = True
                WriteOut "  (" & w(3) & " more calls)"
            ElseIf WithNewest Or isRest Then
                WriteOut "  " & w(0) & " | " & w(1) & " | " & w(2) & IIf(w(3) <> "0", " | " & w(3), "") & IIf(isRest, " | frame " & w(UBound(w)), "")
            End If
        End If
    Next
    If Not WithNewest And Not isRest Then WriteOut "  nothing is left out"
End Sub

' The threads that have not stopped themselves, by the procedure each began with (where they are differs from run to run).
Private Sub OtherStack()
    Dim r() As String, w() As String, s() As String, k As Long
    r = Split(mDbg.Threads, vbLf)
    For k = 0 To UBound(r)
        w = Split(r(k), vbTab)
        If UBound(w) > 1 Then
            If w(1) = "0" Then
                s = Split(mDbg.CallStack(Val(w(0))) & vbLf, vbLf)
                w = Split(s(UBound(s) - 2), vbTab)
                WriteOut "  another thread, begun with " & w(0) & " | " & w(1)
            End If
        End If
    Next
End Sub

Private Sub Modules()
    Dim r() As String, k As Long
    r = Split(mDbg.Modules, vbLf)
    For k = 0 To UBound(r)
        If r(k) <> "" Then WriteOut "  " & Left$(r(k), InStr(r(k), vbTab) - 1)
    Next
End Sub

' name = value : type, with + before what can be opened.
Private Sub WriteLocals(ByVal Text As String)
    Dim r() As String, w() As String, k As Long
    If Left$(Text, 1) = "<" Then WriteOut "  " & Text: Exit Sub
    r = Split(Text, vbLf)
    For k = 0 To UBound(r)
        w = Split(r(k), vbTab)
        If UBound(w) >= 3 Then
            WriteOut IIf(w(3) = "1", "  + ", "    ") & mDbg.Plain(w(0)) & " = " & mDbg.Plain(w(1)) & " : " & mDbg.Plain(w(2))
        End If
    Next
End Sub

Private Sub WriteShown(ByVal Text As String)
    Dim r() As String, k As Long
    r = Split(Text, vbCrLf)
    For k = 0 To UBound(r)
        If k < UBound(r) Or r(k) <> "" Then WriteOut "  = " & r(k)
    Next
End Sub

' ---------------------------------------------------------------- what the debugger tells

Private Sub mDbg_Stopped(ByVal Reason As String)
    Dim s As String
    s = "  [" & Reason & "] " & mDbg.Module & "." & mDbg.Procedure & ", line " & Here()
    If Reason = "error" Then s = s & ": error " & mDbg.ErrorNumber & ", " & mDbg.ErrorText
    If mDbg.ErrorText <> "" And Reason <> "error" Then s = s & " (watch " & mDbg.ErrorText & ")"
    WriteOut s
    mFrame = 0
    s = mDbg.Locals                     ' (what the IDE asks at once, also when a procedure called by Execute stops)
End Sub

Private Sub mDbg_Printed(ByVal Text As String)
    If Right$(Text, 2) = vbCrLf Then Text = Left$(Text, Len(Text) - 2)
    If Right$(Text, 1) = vbLf Then Text = Left$(Text, Len(Text) - 1)
    WriteOut "  Debug.Print: " & Text
End Sub

Private Sub mDbg_ValueCame()
    WriteOut "  (the value is there; it stands at " & mDbg.Module & "." & mDbg.Procedure & ", line " & Here() & ")"
End Sub

Private Sub mDbg_Answered(ByVal Text As String)
    WriteOut "  (the held up statement is finished; it stands at " & mDbg.Module & "." & mDbg.Procedure & ", line " & Here() & ")"
    WriteShown Text
End Sub

Private Sub mDbg_Ended(ByVal ExitCode As Long)
    WriteOut IIf(mForced, "  [ended] by force", "  [ended] exit code " & ExitCode)
End Sub

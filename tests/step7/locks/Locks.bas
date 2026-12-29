Attribute VB_Name = "Locks"
Option Explicit
Option Console
' SyncLock, Mutex, PerThread, App.ProcessorCount
Private Type Pt
    Name As String
    N(1 To 3) As Long
    V As Variant
End Type
Private Total As Long
Private Text As String
Private List As Collection
Private Gate As New Mutex
Private Done As Long
Private PerThread PtLong As Long
Private PerThread PtText As String
Private PerThread PtVar As Variant
Private PerThread PtFix(1 To 4) As Long
Private PerThread PtDyn() As String
Private PerThread PtType As Pt
Private PerThread PtObj As Collection
Public PerThread PtNew As New Collection
Private PerThread PtByte As Byte
Private PerThread PtFixed As String * 5
Private PerThread PtCur As Currency
Private PerThread PtTypes(1 To 2) As Pt
Private Fails As Long

Private Sub Check(ByVal What As String, ByVal Ok As Boolean)
    If Not Ok Then Fails = Fails + 1
    Console.WriteLine IIf(Ok, "ok   ", "FAIL ") & What
End Sub

Private Sub Adder(ByVal N As Long)
    Dim i As Long
    For i = 1 To N
        SyncLock List
            Total = Total + 1
            Text = CStr(CLng(Text) + 1)
        End SyncLock
    Next
End Sub

Private Sub MutexAdder(ByVal N As Long)
    Dim i As Long
    For i = 1 To N
        If i And 1 Then
            Gate.Enter
            Total = Total + 1
            Text = CStr(CLng(Text) + 1)
            Gate.Leave
        Else
            SyncLock Gate
                Total = Total + 1
                Text = CStr(CLng(Text) + 1)
            End SyncLock
        End If
    Next
End Sub

' True when another thread can lock the object now
Private Function TryIt(ByVal M As Mutex) As Boolean
    TryIt = M.TryEnter()
    If TryIt Then M.Leave
End Function

Private Function IsFree(ByVal M As Mutex) As Boolean
    Dim t As Thread
    Set t = CallNew TryIt(M)
    t.Wait
    IsFree = t.Result
End Function

Private Function ByExitFunction(ByVal M As Mutex) As Long
    SyncLock M
        ByExitFunction = 5
        Exit Function
    End SyncLock
End Function

Private Sub ByError(ByVal M As Mutex)
    SyncLock M
        Err.Raise 1000, , "out"
    End SyncLock
End Sub

Private Function Work(ByVal M As Mutex, ByVal Kind As Long) As String
    Dim i As Long, k As Long, v As Variant, r As String
    On Error GoTo Handler
    Select Case Kind
    Case 1
        For i = 1 To 3
            SyncLock M
                If i = 2 Then Exit For
            End SyncLock
        Next
        Work = "for " & i
    Case 2
        Do
            SyncLock M
                i = i + 1
                If i = 2 Then Exit Do
            End SyncLock
        Loop
        Work = "do " & i
    Case 3
        SyncLock M
            GoTo Out
        End SyncLock
Out:
        Work = "goto"
    Case 4
        SyncLock M
            r = r & "a"
            Err.Raise 1001
            r = r & "b" & IsFree(M)
        End SyncLock
        Work = r
    Case 5
        SyncLock M
            SyncLock M
                r = "in"
            End SyncLock
            r = r & IsFree(M)
        End SyncLock
        Work = r
    Case 6
        For Each v In Array(1, 2, 3)
            SyncLock M
                If v = 2 Then Exit For
            End SyncLock
        Next
        Work = "each " & v
    Case 7
        SyncLock M
            r = "x"
            k = 10 \ i
            r = r & "again" & IsFree(M)
        End SyncLock
        Work = r
    Case 8
        SyncLock M
            Err.Raise 1003
        End SyncLock
Rest:
        Work = r & " rest"
    End Select
    Exit Function
Handler:
    r = r & "(" & Err.Number & IsFree(M) & ")"
    i = i + 1
    If Err.Number = 11 Then Resume
    If Err.Number = 1003 Then Resume Rest
    Resume Next
End Function

Private Function NextInside(ByVal M As Mutex) As String
    On Error Resume Next
    SyncLock M
        Err.Raise 5
        NextInside = Err.Number & IsFree(M)
    End SyncLock
    NextInside = NextInside & IsFree(M)
End Function

Private Function HandlerInside(ByVal M As Mutex) As String
    SyncLock M
        On Error GoTo Inside
        Err.Raise 7
        HandlerInside = HandlerInside & "back" & IsFree(M)
        On Error GoTo 0
        GoTo Over
Inside:
        HandlerInside = Err.Number & IsFree(M)
        Resume Next
Over:
    End SyncLock
    HandlerInside = HandlerInside & IsFree(M)
End Function

Private Function WithGoSub(ByVal M As Mutex) As String
    Dim r As String
    On Error GoTo Bad
    SyncLock M
        GoSub Part
        r = r & "," & IsFree(M)
    End SyncLock
    r = r & "," & IsFree(M)
    WithGoSub = r
    Exit Function
Part:
    r = r & "p"
    Err.Raise 9
    r = r & "q"
    Return
Bad:
    r = r & "[" & Err.Number & IsFree(M) & "]"
    Resume Next
End Function

Private Sub Holder(ByVal M As Mutex, ByVal Ms As Long)
    M.Enter
    t0 M, Ms
    M.Leave
End Sub

Private Sub t0(ByVal M As Mutex, ByVal Ms As Long)
    Dim s As Double
    Done = 1
    s = Timer
    Do While Timer - s < Ms / 1000
    Loop
End Sub

Private Sub Mine(ByVal K As Long)
    Dim i As Long, s As String
    If PtLong <> 0 Or PtText <> "" Or Not IsEmpty(PtVar) Or PtFix(4) <> 0 Or PtType.Name <> "" Or Not PtObj Is Nothing Or PtByte <> 0 Then Fails = Fails + 1
    If PtNew.Count <> 0 Or PtCur <> 0 Or PtTypes(2).N(3) <> 0 Then Fails = Fails + 1
    PtLong = K: PtText = "t" & K: PtVar = Array(K, "v" & K): PtFix(4) = K
    ReDim PtDyn(0 To K): PtDyn(K) = "d" & K
    PtType.Name = "n" & K: PtType.N(3) = K: PtType.V = "w" & K
    Set PtObj = New Collection: PtObj.Add K
    PtNew.Add "p" & K
    PtByte = K: PtFixed = "f" & K: PtCur = K + 0.5
    PtTypes(2).Name = "z" & K: PtTypes(2).N(3) = K
    For i = 1 To 20000
        PtLong = PtLong + 1
    Next
    s = PtLong & PtText & PtVar(1) & PtFix(4) & PtDyn(K) & PtType.Name & PtType.N(3) & PtType.V & PtObj(1) & PtNew(1) & PtByte & PtFixed & PtCur & PtTypes(2).Name
    If s <> (20000 + K) & "t" & K & "v" & K & K & "d" & K & "n" & K & K & "w" & K & K & "p" & K & K & "f" & K & "   " & (K + 0.5) & "z" & K Then Fails = Fails + 1: Console.WriteLine s
End Sub

Sub Main()
    Dim t(1 To 8) As Thread, i As Long, m As New Mutex, r As Long, v As Variant, c As Collection, k As Long, s As Double, s2 As String
    Console.Show
    Set List = New Collection
    Text = "0"
    For i = 1 To 8: Set t(i) = CallNew Adder(20000): Next
    For i = 1 To 8: t(i).Wait: Next
    Check "SyncLock 8 x 20000: " & Total & " " & Text, Total = 160000 And Text = "160000"
    Total = 0: Text = "0"
    For i = 1 To 8: Set t(i) = CallNew MutexAdder(20000): Next
    For i = 1 To 8: t(i).Wait: Next
    Check "Mutex and SyncLock on it: " & Total & " " & Text, Total = 160000 And Text = "160000"
    Check "free at first", IsFree(m)
    m.Enter: Check "entered", Not IsFree(m)
    m.Enter: m.Leave: Check "entered twice, left once", Not IsFree(m)
    m.Leave: Check "left", IsFree(m)
    On Error Resume Next
    m.Leave: Check "Leave without Enter: " & Err.Number, Err.Number = 5: Err.Clear
    r = m.TryEnter(-2): Check "TryEnter -2: " & Err.Number, Err.Number = 5: Err.Clear
    ByError m: Check "error out: " & Err.Description, Err.Number = 1000 And IsFree(m): Err.Clear
    SyncLock c
        Check "never here", False
    End SyncLock
    Check "Nothing: " & Err.Number, Err.Number = 91: Err.Clear
    v = 5
    SyncLock v
        Check "never here 2", False
    End SyncLock
    Check "a number in a Variant: " & Err.Number, Err.Number = 13: Err.Clear
    Set v = Nothing
    SyncLock v
        Check "never here 3", False
    End SyncLock
    Check "Nothing in a Variant: " & Err.Number, Err.Number = 91: Err.Clear
    On Error GoTo 0
    Set v = m
    SyncLock v
        Check "Variant with a Mutex", Not IsFree(m)
    End SyncLock
    Check "and after it", IsFree(m)
    SyncLock New Collection
    End SyncLock
    r = ByExitFunction(m): Check "Exit Function " & r, r = 5 And IsFree(m)
    For i = 1 To 8
        s2 = Work(m, i)
        Check i & ": " & s2, IsFree(m) And s2 = Choose(i, "for 2", "do 2", "goto", "a(1001True)bFalse", "inFalse", "each 2", "x(11True)againFalse", "(1003True) rest")
    Next
    s2 = NextInside(m): Check "Resume Next inside: " & s2, s2 = "5FalseTrue"
    s2 = HandlerInside(m): Check "handler inside: " & s2, s2 = "7FalsebackFalseTrue"
    s2 = WithGoSub(m): Check "GoSub: " & s2, s2 = "p[9False]q,False,True"
    Done = 0
    Set t(1) = CallNew Holder(m, 300)
    Do While AtomicAdd(Done, 0) = 0: Loop
    s = Timer
    Check "TryEnter 0", Not m.TryEnter()
    Check "TryEnter 60", Not m.TryEnter(60)
    s = Timer - s: Check "took about 60 ms", s >= 0.045 And s < 0.2
    Check "TryEnter 5000 gets it", m.TryEnter(5000): m.Leave
    t(1).Wait
    PtLong = 77: PtText = "main"
    For k = 1 To 40
        For i = 1 To 8: Set t(i) = CallNew Mine(i): Next
        For i = 1 To 8: t(i).Wait: Next
    Next
    Check "PerThread, main's own: " & PtLong & PtText, PtLong = 77 And PtText = "main" And PtNew.Count = 0
    Check "App.ProcessorCount", App.ProcessorCount > 0
    Console.WriteLine "failed: " & Fails
End Sub

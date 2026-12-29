Attribute VB_Name = "ThreadVars"
Option Explicit
' Thread.Result, and arguments of every kind through CallNew: Variants, objects, Types and arrays that hold them, ParamArray,
' Optional; methods and Declares as targets (vb6-lang/03-threads.md "CallNew", "Thread"). With an argument: that many rounds,
' to watch the memory.
#If Win64 Then
Private Declare Function OsId Lib "kernel32" Alias "GetCurrentProcessId" () As Long
Private Declare Sub OsPause Lib "kernel32" Alias "Sleep" (ByVal Milliseconds As Long)
#Else
Private Declare Function OsId Lib "libc.so.6" Alias "getpid" () As Long
Private Declare Function OsPause Lib "libc.so.6" Alias "usleep" (ByVal Milliseconds As Long) As Long
#End If

Public Type Pair
    Name As String
    Any1 As Variant
    Obj As Worker
End Type
Public Type Big
    N(1 To 30000) As Long
    Last As String
End Type

Public Ended As Long            ' Workers that have ended
Private Passed As Long, Failed As Long
Private Gate As Long
Private Note As String

Sub Main(): Console.Show
    Dim k As Long, n As Long
    If Command <> "" Then
        n = Command
        For k = 1 To n: Rounds: Next
        Console.WriteLine "rounds done, " & Failed & " failed"
        Exit Sub
    End If
    Rounds
    Console.WriteLine Passed & " passed, " & Failed & " failed"
End Sub

Sub Rounds()
    Results
    Arguments
    Objects
    Methods
    Others
End Sub

Sub Check(ByVal What As String, ByVal Got As Variant, ByVal Want As Variant)
    If TypeName(Got) = TypeName(Want) Then
        If Got = Want Then Passed = Passed + 1: Exit Sub
    End If
    Failed = Failed + 1
    Console.WriteLine "FAILED " & What & ": " & TypeName(Got) & " " & Got & ", expected " & TypeName(Want) & " " & Want
End Sub

' Waits for the thread and gives its result.
Function Done(ByVal T As Thread) As Variant
    If Not T.Wait(20000) Then Check "wait", "timed out", "ended"
    If IsObject(T.Result) Then Set Done = T.Result Else Done = T.Result
End Function

' ---------------------------------------------------------------- results

Sub Results()
    Dim t As Thread, v As Variant, p As Pair, b As Big, w As Worker, d As Double
    Check "Byte", Done(CallNew GiveByte(200)), CByte(200)
    Check "Integer", Done(CallNew GiveInteger(-5)), -5
    Check "Long", Done(CallNew GiveLong(100000)), 100000
    Check "LongLong", Done(CallNew GiveLongLong(12345678901^)), 12345678901^
    Check "Single", Done(CallNew GiveSingle(1.5)), 1.5!
    d = 0.1
    Check "Double", Done(CallNew GiveDouble(d)), 0.1
    Check "Currency", Done(CallNew GiveCurrency(12.3456@)), 12.3456@
    Check "Decimal", Done(CallNew GiveDecimal(CDec("79228162514264337593543950335"))), CDec("79228162514264337593543950335")
    Check "Boolean", Done(CallNew GiveBoolean(True)), True
    Check "String", Done(CallNew GiveString("ab")), "abab"
    Check "empty String", Done(CallNew GiveString("")), ""
    Check "Variant", Done(CallNew GiveVariant("x")), "x"
    Check "Variant with a number", Done(CallNew GiveVariant(7)), 7
    Check "Null", IsNull(Done(CallNew GiveVariant(Null))), True
    Check "Variant with an array", Done(CallNew GiveVariant(Array(1, "two", 3)))(1), "two"
    v = Done(CallNew GiveArray(3))
    Check "array", TypeName(v) & UBound(v) & v(3), "String()3item 3"
    Set t = CallNew GivePair("n")
    p = Done(t)
    Check "Type", p.Name & p.Any1 & p.Obj.Tag, "n!n?object"
    p.Name = "changed"
    p = t.Result
    Check "Type again", p.Name, "n!"
    b = Done(CallNew GiveBig(9))
    Check "large Type", b.N(30000) & b.Last, "9end"
    Set w = Done(CallNew GiveWorker("made there"))
    Check "object", w.Tag, "made there"
    Set t = CallNew GiveWorker("one")
    t.Wait
    Check "the same object each time", t.Result Is t.Result, True
    ' no result: a Sub, a thread that runs, an error
    Check "Sub", IsEmpty(Done(CallNew Nothing1)), True
    Gate = 0
    Set t = CallNew WaitForGate(5)
    Check "running", IsEmpty(t.Result), True
    AtomicExchange Gate, 1
    Check "then", Done(t), 5&
    Set t = CallNew FailsWith("text")
    On Error Resume Next
    t.Wait
    Check "its error", Err.Number, 77&
    On Error GoTo 0
    Check "no result after an error", IsEmpty(t.Result), True
End Sub

Function GiveByte(ByVal X As Byte) As Byte
    GiveByte = X
End Function
Function GiveInteger(ByVal X As Integer) As Integer
    GiveInteger = X
End Function
Function GiveLong(X As Long) As Long
    GiveLong = X
    X = 1
End Function
Function GiveLongLong(ByVal X As LongLong) As LongLong
    GiveLongLong = X
End Function
Function GiveSingle(ByVal X As Single) As Single
    GiveSingle = X
End Function
Function GiveDouble(X As Double) As Double
    GiveDouble = X
    X = 5
End Function
Function GiveCurrency(X As Currency) As Currency
    GiveCurrency = X
End Function
Function GiveDecimal(X As Decimal) As Decimal
    GiveDecimal = X
    X = 3
End Function
Function GiveBoolean(ByVal X As Boolean) As Boolean
    GiveBoolean = X
End Function
Function GiveString(ByVal X As String) As String
    GiveString = X & X
End Function
Function GiveVariant(ByVal X As Variant) As Variant
    GiveVariant = X
End Function
Function GiveArray(ByVal N As Long) As String()
    Dim a() As String, k As Long
    ReDim a(1 To N)
    For k = 1 To N: a(k) = "item " & k: Next
    GiveArray = a
End Function
Function GivePair(ByVal S As String) As Pair
    GivePair.Name = S & "!"
    GivePair.Any1 = S & "?"
    Set GivePair.Obj = New Worker
    GivePair.Obj.Tag = "object"
End Function
Function GiveBig(ByVal N As Long) As Big
    GiveBig.N(30000) = N
    GiveBig.Last = "end"
End Function
Function GiveWorker(ByVal Tag As String) As Worker
    Set GiveWorker = New Worker
    GiveWorker.Tag = Tag
End Function
Sub Nothing1()
End Sub
Function WaitForGate(ByVal N As Long) As Long
    WaitForGate = N
    Do While AtomicAdd(Gate, 0) = 0: Loop
End Function
Function FailsWith(ByVal S As String) As String
    FailsWith = S
    Err.Raise 77, , "it failed"
End Function

' ---------------------------------------------------------------- arguments

Sub Arguments()
    Dim v As Variant, s As String, a() As Variant, n As Long, p As Pair, i As Integer, e As Currency, w As Worker
    v = "mine"
    Check "ByRef Variant", Done(CallNew ChangeVariant(v)), "mine changed"
    Check "the caller's stays", v, "mine"
    s = "text"
    Check "String for a ByRef Variant", Done(CallNew ChangeVariant(s)), "text changed"
    Check "the caller's String stays", s, "text"
    v = Array(1, 2, 3)
    Check "array in a ByRef Variant", Done(CallNew ChangeElement(v)), 99
    Check "the caller's array stays", v(1), 2
    v = 12
    Check "Variant for a Long", Done(CallNew GiveLong(v)), 12&
    Check "Variant for a String", Done(CallNew GiveString(v)), "1212"
    i = 3
    Check "Integer for a ByRef Long", Done(CallNew GiveLong(i)), 3&
    e = 1.25
    Check "Currency for a ByRef Double", Done(CallNew GiveDouble(e)), 1.25
    Check "through a ByRef Variant", Handed(s), "text changed"
    ReDim a(0 To 1): a(0) = "zero": Set w = New Worker: w.Tag = "in array": Set a(1) = w
    Check "array of Variants", Done(CallNew ReadVariants(a)), "zero in array"
    w.Tag = "again"
    Check "which holds the object itself", Done(CallNew ReadVariants(a)), "zero again"
    p.Name = "pair": p.Any1 = Array("in", "side"): Set p.Obj = a(1)
    Check "Type with an object and a Variant", Done(CallNew ReadPair(p)), "pair side again"
    Check "the caller's Type stays", p.Name & p.Any1(1), "pairside"
    ' ParamArray and Optional
    n = 5
    Check "ParamArray", Done(CallNew JoinAll("-", 1, "two", n, v)), "-1-two-5-12"
    Check "the ParamArray's variable stays", n, 5&
    Check "no ParamArray", Done(CallNew JoinAll("-")), ""
    Check "left out in a ParamArray", Done(CallNew JoinAll("-", 1, , 2)), "-1-missing-2"
    Check "Optional left out", Done(CallNew Options()), "missing 7 seven Nothing"
    Check "Optional given", Done(CallNew Options(1, 2, "three", a(1))), "1 2 three again"
    Check "by name", Done(CallNew Options(C:="named", A:=4)), "4 7 named Nothing"
End Sub

Function Handed(ByRef V As Variant) As Variant
    Handed = Done(CallNew ChangeVariant(V))
End Function
Function ChangeVariant(V As Variant) As Variant
    V = V & " changed"
    ChangeVariant = V
End Function
Function ChangeElement(V As Variant) As Variant
    V(1) = 99
    ChangeElement = V(1)
End Function
Function ReadVariants(A() As Variant) As String
    Dim w As Worker
    Set w = A(1)
    ReadVariants = A(0) & " " & w.Tag
    Erase A
End Function
Function ReadPair(P As Pair) As String
    ReadPair = P.Name & " " & P.Any1(1) & " " & P.Obj.Tag
    P.Name = "": P.Any1 = 0: Set P.Obj = Nothing
End Function
Function JoinAll(ByVal Sep As String, ParamArray P() As Variant) As String
    Dim x As Variant, k As Long
    For Each x In P
        If IsMissing(x) Then JoinAll = JoinAll & Sep & "missing" Else JoinAll = JoinAll & Sep & x
    Next
    For k = 0 To UBound(P): P(k) = "gone": Next
End Function
Function Options(Optional A As Variant, Optional ByVal B As Long = 7, Optional C As String = "seven", Optional D As Worker) As String
    If IsMissing(A) Then Options = "missing" Else Options = A
    Options = Options & " " & B & " " & C & " "
    If D Is Nothing Then Options = Options & "Nothing" Else Options = Options & D.Tag
End Function

' ---------------------------------------------------------------- objects

Sub Objects()
    Dim w As Worker, t As Thread, s As Speaker, b4 As Long
    Set w = New Worker
    w.Tag = "shared"

    Check "object ByVal", Done(CallNew Rename(w, "renamed")), "shared"
    Check "is the same object", w.Tag, "renamed"
    Check "ByRef: the copy is set", Done(CallNew Replace1(w)), "new"
    Check "the caller's variable stays", w.Tag, "renamed"
    Set s = w
    Check "an interface", Done(CallNew Speak(s)), "renamed speaks"
    Check "a class for an interface", Done(CallNew Speak(w)), "renamed speaks"
    ' the last one ends before Wait returns
    b4 = Ended
    Set t = CallNew Rename(MakeWorker("short"), "x")
    t.Wait
    Check "ended with the thread", Ended - b4, 1^
    b4 = Ended
    Set t = CallNew GiveWorker("kept")
    t.Wait
    Check "the result lives", Ended - b4, 0^
    Set t = Nothing
    Check "until the Thread goes", Ended - b4, 1^
    b4 = Ended
    w.Tag = "last": Set s = Nothing
    Gate = 0
    Set t = CallNew SlowTag(w)
    Set w = Nothing
    Check "alive while the thread runs", Ended - b4, 0^
    AtomicExchange Gate, 1
    Check "and used there", Done(t), "last"
    Check "then ended", Ended - b4, 1^
    Set t = CallNew SlowTag(Nothing)
    Check "Nothing", Done(t), "none"
End Sub

Function MakeWorker(ByVal Tag As String) As Worker
    Set MakeWorker = New Worker
    MakeWorker.Tag = Tag
End Function
Function Rename(ByVal W As Worker, ByVal Tag As String) As String
    Rename = W.Tag
    W.Tag = Tag
End Function
Function Replace1(W As Worker) As String
    Set W = New Worker
    W.Tag = "new"
    Replace1 = W.Tag
End Function
Function Speak(ByVal S As Speaker) As String
    Speak = S.Speak
End Function
Function SlowTag(ByVal W As Worker) As String
    Do While AtomicAdd(Gate, 0) = 0: Loop
    If W Is Nothing Then SlowTag = "none" Else SlowTag = W.Tag
End Function

' ---------------------------------------------------------------- methods and Declares

Sub Methods()
    Dim w As Worker, s As Speaker, list(1 To 2) As Worker, b4 As Long, t As Thread, ts(1 To 8) As Thread, k As Long
    Set w = New Worker
    w.Tag = "m"
    Check "method", Done(CallNew w.Times(3)), "mmm"
    Set t = CallNew w.AddUp(1, 2, 3)
    Check "method with ParamArray", Done(t), 6
    Check "Friend", Done(CallNew w.Hidden(2)), "hidden 2"
    Set s = w
    Check "through an interface", Done(CallNew s.Speak()), "m speaks"
    Set list(2) = w
    Check "of an element", Done(CallNew list(2).Times(2)), "mm"
    Check "of a member of a member", Done(CallNew w.Self.Self.Times(1)), "m"
    With w
        Check "in a With", Done(CallNew .Times(2)), "mm"
    End With
    Check "its own Private method", w.OwnThread, "private m"
    CallNew w.Count(1)
    For k = 1 To 8: Set ts(k) = CallNew w.Count(1000): Next
    For k = 1 To 8: ts(k).Wait: Next
    Do While w.Counted < 8001: Loop
    Check "eight threads in one object", w.Counted, 8001&
    Call list(2).Rename("by Call")
    Check "Call of an element's method", w.Tag, "by Call"
    ' the object lives as long as its method runs
    b4 = Ended
    Set t = CallNew MakeWorker("t").Times(2)
    Check "of a temporary object", Done(t), "tt"
    Check "ended with it", Ended - b4, 1^
    Set w = Nothing: Set s = Nothing
    On Error Resume Next
    Set t = CallNew w.Times(1)
    Check "of Nothing", Err.Number, 91&
    On Error GoTo 0
End Sub

Sub Others()
    Dim t As Thread, v As Variant, w As Worker
    Check "Declare", Done(CallNew OsId()), OsId()
    Set t = CallNew OsPause(1)
    Check "Declare that is left alone", t.Wait(20000), True
    v = 5
    On Error Resume Next
    Set t = CallNew Rename(v, "x")
    Check "no object", Err.Number, 424&
    Err.Clear
    v = "abc"
    Set t = CallNew GiveLong(v)
    Check "no number", Err.Number, 13&
End Sub

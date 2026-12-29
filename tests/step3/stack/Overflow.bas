Attribute VB_Name = "Overflow"
' Endless recursion of every kind, caught at different depths and again and again: error 28.
Option Explicit

Private Type Mixed
    S As String
    V As Variant
    N(0 To 9) As Long
    O As Tracked
End Type
Private Type Big
    B(0 To 49999) As Byte
End Type

Public Live As Long
Public Fired28 As Long
Public Ended As Long
Private Deep As Long
Private mObj As Tracked

Private Sub Plain(ByVal N As Long)
    Deep = N
    Plain N + 1
    If N = 5 Then Console.WriteLine "never"
End Sub

Private Function Strs(ByVal S As String, ByVal N As Long) As String
    Dim t As String
    t = Left$(S, 3) & N
    Strs = Strs(t, 1) & "x"
End Function

Private Function Vars(ByVal V As Variant, Optional W As Variant) As Variant
    Dim a As Variant
    a = Array(1, "two", V)
    Vars = Vars("text" & "s", a(1))
End Function

Private Sub Objs(ByVal O As Tracked)
    Dim p As Tracked, q As New Tracked
    Set p = New Tracked
    q.Name = "q"
    Objs p
End Sub

Private Sub Arrs(A() As String)
    Dim b(0 To 9) As String, c() As Object
    b(3) = "b" & Left$(A(3), 3)
    ReDim c(0 To 3)
    Set c(1) = New Tracked
    Arrs b
End Sub

Private Sub Types(ByRef M As Mixed)
    Dim k As Mixed, l(0 To 2) As Mixed
    k = M
    k.S = Left$(k.S, 5) & "y"
    l(1) = k
    Set l(2).O = New Tracked
    k.V = 7.5
    Types l(1)
End Sub

Private Function BigFrame(ByVal N As Long, ByVal S As String) As Long
    Dim b As Big, d As Big, e As Big
    b.B(N Mod 50000) = 1
    d.B(N Mod 50000) = 2
    e.B(N Mod 50000) = 3
    BigFrame = BigFrame(N + 1, Left$(S, 3) & "z") + b.B(5) + d.B(6) + e.B(7)
End Function

Private Function Huge(ByVal N As Long) As Long
    Dim a(0 To 299999) As Long, f As String * 30000
    a(N) = N
    f = "abc"
    If N < 100 Then Huge = Huge(N + 1) + a(N) Else Huge = Len(f)
End Function

Private Sub Ping(ByVal N As Long, ByVal S As String)
    Pong N + 1, S
End Sub
Private Sub Pong(ByVal N As Long, ByVal S As String)
    Deep = N
    Ping N + 1, S
End Sub

' On Error at every level: the innermost handler that has room for its work gets it
Private Function Handled(ByVal N As Long) As Long
    On Error GoTo Oops
    Handled = Handled(N + 1)
    Exit Function
Oops:
    If Err.Number <> 28 Then Console.WriteLine "wrong error " & Err.Number
    Handled = N
End Function

Private Sub Nexts(ByVal N As Long)
    On Error Resume Next
    If Deep > 0 Then Exit Sub
    Nexts N + 1
    If Err.Number = 28 Then Deep = N: Err.Clear
End Sub

' the error stops half way: the lower half of the stack is used again
Private Function Half(ByVal N As Long) As Long
    Dim t As Tracked
    Set t = New Tracked
    If N = 2000 Then
        On Error Resume Next
        Half 100000
        Half = Err.Number
        Err.Clear
        Half 200000
        Half = Half + Err.Number
        Exit Function
    End If
    Half = Half(N + 1)
End Function

Private Sub Report(ByVal What As String)
    Console.WriteLine What & ": " & Err.Number & " " & Err.Description & ", live " & Live
    Err.Clear
End Sub

Sub Main(): Console.Show
    Dim i As Long, m As Mixed, s(0 To 9) As String, e As Emitter, o As Object, c As Tracked, v As Variant
    On Error Resume Next
    Plain 1: Report "Plain": Console.WriteLine "deep enough: " & (Deep > 50000)
    v = Strs("a", 1): Report "Strings"
    v = Vars("a"): Report "Variants"
    Objs New Tracked: Report "Objects"
    Arrs s: Report "Arrays"
    Set m.O = New Tracked: m.S = "m"
    Types m: Report "Types"
    Set m.O = Nothing: Report "Type's object"
    i = BigFrame(1, "s"): Report "Big frames"
    i = 0: i = Huge(1): Report "Large arrays": Console.WriteLine i
    Ping 1, "p" & i: Report "Two procedures"
    i = Handled(1): Report "Handled": Console.WriteLine "deep: " & (i > 5000)
    Deep = 0: Nexts 1: Report "Resume Next": Console.WriteLine "deep: " & (Deep > 5000)
    Console.WriteLine "Half: " & Half(1): Report "Half"
    Set c = New Tracked
    c.Method 1, "x": Report "Method"
    i = c.Prop: Report "Property Get"
    c.Prop = 5: Report "Property Let"
    Set o = c
    o.LateMethod "x": Report "Late bound"
    v = CallByName(o, "LateMethod", 1, "x"): Report "CallByName"
    v = c.Dflt(1): Report "Default member"
    Set e = New Emitter
    c.Watch e
    e.Fire: Report "Event": Console.WriteLine "caught in the handler: " & (Fired28 > 100)
    c.Watch Nothing
    Set e = Nothing
    Set o = Nothing: Set c = Nothing: Report "All gone"
    ' again and again
    For i = 1 To 30
        Err.Clear
        Objs Nothing
        If Err.Number <> 28 Then Console.WriteLine "round " & i & ": " & Err.Number
    Next
    Report "30 rounds"
    For i = 1 To 20
        Err.Clear
        v = Strs("r", i)
        If Err.Number <> 28 Then Console.WriteLine "round " & i & ": " & Err.Number
    Next
    Report "20 rounds"
    ' a Class_Terminate that needs stack while the error is on its way
    TermNeeds 1: Report "Class_Terminate that calls": Console.WriteLine "ended " & (Ended > 1000)
    ' endless recursion inside Class_Terminate, handled there
    Set mObj = New Tracked: mObj.Name = "dive": Err.Clear
    Set mObj = Nothing: Report "Dive in Class_Terminate"
    Console.WriteLine "Lasterr " & Tracked_Last()
    On Error GoTo 0
    Console.WriteLine "uncaught:"
    Plain 1
End Sub

Private Sub TermNeeds(ByVal N As Long)
    Dim t As New Tracked
    t.Name = "calls"
    TermNeeds N + 1
End Sub

Public Sub Dive(ByVal N As Long)
    Dim s As String
    s = "d" & N
    Dive N + 1
    If N = 1 Then Console.WriteLine s
End Sub

Public Function Work(ByVal N As Long) As Long
    If N > 0 Then Work = Work(N - 1) + 1
End Function

Public LastDive As Long
Private Function Tracked_Last() As Long
    Tracked_Last = LastDive
End Function

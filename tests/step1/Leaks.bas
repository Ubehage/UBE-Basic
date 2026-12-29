Option Console
' Runs every error path many times. Built twice (ROUNDS small and large); the peak memory
' of the two runs must be about the same, otherwise something leaks.
Const ROUNDS As Long = 1000

Function Main() As Long: Console.Show
    Dim i As Long, fails As Long, s As String
    For i = 1 To ROUNDS
        fails = fails + HandlerPath(i)
        fails = fails + ResumeNextPath(i)
        s = PassedUp("text " & i)
        If (i Mod 1000) = 0 Then
            CallNew ThreadPath(i, "thread " & i)
        End If
    Next
    Console.WriteLine "fails=" & fails & " last=" & s
End Function

' Temporaries of the failing statement and the locals of the failing callee.
Function HandlerPath(ByVal N As Long) As Long
    Dim a As String
    On Error GoTo Failed
    a = "start " & N
    a = a & Pieces(N, "piece " & N)
    Exit Function
Failed:
    HandlerPath = 1
End Function

Function ResumeNextPath(ByVal N As Long) As Long
    Dim a As String
    On Error Resume Next
    a = "x" & Pieces(N, "y" & N) & "z"
    Err.Raise 1000 + (N Mod 7), "src " & N, "description " & N
    If Err.Number <> 0 Then ResumeNextPath = 1
End Function

' The error is passed up two levels; Err keeps a custom description each time.
Function PassedUp(ByVal T As String) As String
    On Error GoTo Failed
    PassedUp = Level1(T & "!")
    Exit Function
Failed:
    PassedUp = Err.Description
End Function

Function Level1(ByVal T As String) As String
    Dim local1 As String
    local1 = T & T
    Level1 = local1 & Level2(local1)
End Function

Function Level2(ByVal T As String) As String
    Dim local2 As String
    local2 = T & "?"
    Err.Raise 2000, , "custom " & local2
End Function

Function Pieces(ByVal N As Long, ByVal P As String) As String
    Dim b As String
    b = P & P & P
    Pieces = b
    Error 5
End Function

Sub ThreadPath(ByVal N As Long, ByVal Name As String)
    Dim k As Long, fails As Long
    For k = 1 To 100
        fails = fails + HandlerPath(k)
    Next
    If fails <> 100 Then Console.WriteLine Name & ": wrong"
End Sub

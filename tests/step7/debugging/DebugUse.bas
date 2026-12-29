Attribute VB_Name = "DebugUse"
' Debug.Print and Debug.Assert (vb6-lang/01-language.md). Made with -debug the texts go to the debugger (Watch.bas) or, on Linux, to
' standard error; made without it nothing is written, the arguments of Print are worked out and those of Assert are not.
Option Explicit
Option Console

Private Calls As Long

Private Function Side(ByVal Value As Boolean) As Boolean
    Calls = Calls + 1
    Side = Value
End Function

Private Function Fails() As Long
    Err.Raise 1000, , "on purpose"
End Function

Private Sub Many(ByVal Number As Long)
    Dim i As Long
    For i = 1 To 200
        Debug.Print "thread "; Number; " line"; i
    Next
End Sub

Sub Main()
    Dim v As Variant, t(1 To 3) As Thread, i As Long
    Console.Show
    Debug.Print Side(True); Side(False)
    Console.WriteLine "calls " & Calls
    v = Null
    Debug.Print 1; -2; "a"; "b", "zone"; Tab(30); "tab"; Spc(3); "spc"; v; True; 1.5
    Debug.Print
    Debug.Print "no end";
    Debug.Print , "goes on"
    Debug.Print "two" & vbCrLf & "lines"; Tab(10); "x"
    Debug.Print ChrW$(937) & ChrW$(&HD83D) & ChrW$(&HDE00)
    On Error Resume Next
    Debug.Print Fails()
    Console.WriteLine "error " & Err.Number
    On Error GoTo 0
    Calls = 0
    Debug.Assert Side(True)
    Console.WriteLine "assert calls " & Calls
    If Command$ = "threads" Then
        For i = 1 To 3: Set t(i) = CallNew Many(i): Next
        For i = 1 To 3: t(i).Wait: Next
    End If
    If i = 0 Then Debug.Assert Calls > 5 Else Console.WriteLine "no"
    Console.WriteLine "after the assertion"
End Sub

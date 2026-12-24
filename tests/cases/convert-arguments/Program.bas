Private Passed As Long

Function Twice(ByVal N As Long) As Long
  On Error Resume Next
  Twice = N * 2
End Function

Function Show(ByVal S As String) As String
  On Error Resume Next
  Show = "<" & S & ">"
End Function

Function Flag(ByVal B As Boolean) As Long
  On Error Resume Next
  If B Then Flag = 1
End Function

Function Main() As Long
  On Error Resume Next
  Dim S As String
  Dim L As Long
  S = "21"
  If Twice(S) = 42 Then Passed = Passed + 1
  If Twice("4" & "0") = 80 Then Passed = Passed + 1
  If Show(7) = "<7>" Then Passed = Passed + 1
  If Show(True) = "<True>" Then Passed = Passed + 1
  If Flag("true") = 1 Then Passed = Passed + 1
  L = 3
  Err.Clear
  L = Twice("x")
  If Err.Number = 13 And L = 3 Then Passed = Passed + 1
  Err.Clear
  L = Twice("3000000000")
  If Err.Number = 6 And L = 3 Then Passed = Passed + 1
  Main = Passed
End Function

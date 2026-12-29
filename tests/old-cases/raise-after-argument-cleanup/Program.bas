Private Function FailsV(ByVal V As Variant) As Long
  Err.Raise 13
End Function

Private Function FailsR(S As String) As Long
  Err.Raise 14
End Function

Private Function FailsE(N As Long) As Long
  Err.Raise 15
End Function

Private Function FailsVR(V As Variant) As Long
  Err.Raise 16
End Function

Private Function Rethrows(ByVal V As Variant) As Variant
  Dim B As Boolean
  On Error GoTo Failed
  B = V
  Rethrows = 1
  Exit Function
Failed:
  Err.Raise Err.Number
End Function

Function Main() As Long
  Dim L As Long
  Dim A() As Long
  Dim Good As Long
  On Error Resume Next
  ReDim A(1 To 3)
  L = 3
  L = FailsV("x") + 100
  If (L = 3) And (Err.Number = 13) Then Good = Good + 1
  Err.Clear
  L = 4
  L = FailsR("a" & "b") + 100
  If (L = 4) And (Err.Number = 14) Then Good = Good + 1
  Err.Clear
  L = 5
  L = FailsE(A(2)) + 100
  If (L = 5) And (Err.Number = 15) Then Good = Good + 1
  Err.Clear
  ReDim A(1 To 4)
  If (Err.Number <> 0) Then Exit Function
  L = 6
  L = FailsVR(7) + 100
  If (L = 6) And (Err.Number = 16) Then Good = Good + 1
  Err.Clear
  L = 7
  L = Rethrows("abc") + 100
  If (L = 7) And (Err.Number = 13) Then Good = Good + 1
  Err.Clear
  If (Good = 5) Then Main = 1
End Function

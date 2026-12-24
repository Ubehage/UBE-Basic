Private Sub Change(ByRef Value As Long, B() As Long, A() As Long)
  On Error Resume Next
  B = A
  Value = 9
End Sub

Private Sub Assign(B() As Long, A() As Long)
  On Error Resume Next
  B = A
End Sub

Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim B() As Long
  Dim Fx(1 To 2) As Long
  ReDim A(0 To 5)
  ReDim B(1 To 2)
  Change B(1), B, A
  If (Err.Number <> 10) Or (UBound(B) <> 2) Or (B(1) <> 9) Then Exit Function
  Err.Clear
  Fx(2) = 4
  Assign Fx, A
  If (Err.Number <> 13) Or (Fx(2) <> 4) Then Exit Function
  Main = 1
End Function

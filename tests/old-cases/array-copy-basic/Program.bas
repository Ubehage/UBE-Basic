Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim B() As Long
  Dim Fx(2 To 3, 1 To 2) As Long
  Dim N As Long
  ReDim A(3 To 5)
  A(4) = 44
  B = A
  A(4) = 1
  If (LBound(B) <> 3) Or (UBound(B) <> 5) Or (B(4) <> 44) Or (A(4) <> 1) Then Exit Function
  Erase A
  B = A
  N = UBound(B)
  If (Err.Number <> 9) Then Exit Function
  Err.Clear
  Fx(3, 2) = 32
  B = Fx
  If (LBound(B, 1) <> 2) Or (UBound(B, 2) <> 2) Or (B(3, 2) <> 32) Then Exit Function
  B(3, 2) = 5
  If (Fx(3, 2) <> 32) Then Exit Function
  B = B
  If (B(3, 2) <> 5) Or (UBound(B, 1) <> 3) Then Exit Function
  If (Err.Number = 0) Then Main = 1
End Function

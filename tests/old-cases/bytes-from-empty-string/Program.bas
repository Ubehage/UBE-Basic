Function Main() As Long
  On Error Resume Next
  Dim B() As Byte
  Dim N As Long
  Dim Count As Long
  ReDim B(1 To 3)
  B = ""
  If (LBound(B) <> 0) Or (UBound(B) <> -1) Or (Err.Number <> 0) Then Exit Function
  For N = LBound(B) To UBound(B)
    Count = Count + 1
  Next N
  If (Count <> 0) Then Exit Function
  N = B(0)
  If (Err.Number <> 9) Then Exit Function
  Err.Clear
  ReDim Preserve B(0 To 1)
  B(1) = 7
  If (UBound(B) <> 1) Or (B(1) <> 7) Or (Err.Number <> 0) Then Exit Function
  B = ""
  Erase B
  N = UBound(B)
  If (Err.Number = 9) Then Main = 1
End Function

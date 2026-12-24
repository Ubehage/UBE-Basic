Function Main() As Long
  On Error Resume Next
  Dim Q As LongLong
  Dim N As LongLong
  Q = 2147483648
  N = 7
  N = CLng(Q)
  If (Err.Number <> 6) Or (N <> 7) Then Exit Function
  Err.Clear
  N = CLng(-Q - 1)
  If (Err.Number <> 6) Or (N <> 7) Then Exit Function
  Err.Clear
  N = CLng("2147483648")
  If (Err.Number <> 6) Or (N <> 7) Then Exit Function
  Err.Clear
  N = CLng(-Q)
  If (Err.Number = 0) And (N = -2147483648) Then Main = 1
End Function

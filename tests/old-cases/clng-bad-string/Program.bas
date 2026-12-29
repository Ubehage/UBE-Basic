Function Main() As Long
  On Error Resume Next
  Dim N As Long
  N = 7
  N = CLng("abc")
  If (Err.Number <> 13) Or (N <> 7) Then Exit Function
  Err.Clear
  N = CLng("")
  If (Err.Number <> 13) Or (N <> 7) Then Exit Function
  Err.Clear
  N = CLng("12abc")
  If (Err.Number = 13) And (N = 7) Then Main = 1
End Function

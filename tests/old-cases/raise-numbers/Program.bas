Sub R(ByVal N As LongLong)
  Err.Raise N
End Sub
Function Main() As Long
  On Error Resume Next
  R 0
  If Err.Number <> 5 Then Exit Function
  R 70000
  If Err.Number <> 5 Then Exit Function
  R 65536
  If Err.Number <> 5 Then Exit Function
  R -5
  If Err.Number <> -5 Then Exit Function
  R 65535
  If Err.Number <> 65535 Then Exit Function
  Main = 5
End Function

Function Main() As Long
  Dim A(3) As Long, I As Long
  On Error GoTo Failed
  I = -1
  A(I) = 1
  Exit Function
Failed:
  Main = Err + 100
End Function

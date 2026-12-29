Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = PeekLongLong(-1)
  Main = Err
End Function

Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 7
  X = PeekLong(0)
  Main = Err * 100 + X
End Function

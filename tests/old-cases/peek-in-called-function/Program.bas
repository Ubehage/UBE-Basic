Function Reader() As Long
  On Error Resume Next
  Reader = 3
  Reader = PeekLong(0)
End Function
Function Main() As Long
  On Error Resume Next
  Main = Reader() * 10 + 1
End Function

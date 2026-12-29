Function Main() As Long
  On Error GoTo Failed
  Main = PeekLong(16)
  Main = 1
  Exit Function
Failed:
  Main = Err + 100
End Function

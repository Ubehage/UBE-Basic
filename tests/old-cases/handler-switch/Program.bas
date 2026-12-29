Function Main() As Long
  Dim X As Long
  On Error GoTo First
  On Error GoTo Second
  X = 1 \ X
  Main = Main + 2
  Exit Function
First:
  Main = 1000
  Resume Next
Second:
  Main = 20
  Resume Next
End Function

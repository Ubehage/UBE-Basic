Function Main() As Long
  Dim D As Long
  On Error GoTo Fail
  Main = 100 \ D
  Exit Function
Fail:
  D = 4
  Resume
End Function

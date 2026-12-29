Function Main() As Long
  Dim X As Long
  On Error GoTo Fail
  X = 1 \ X
  Exit Function
Fail:
  If WasError Then Main = 1
End Function

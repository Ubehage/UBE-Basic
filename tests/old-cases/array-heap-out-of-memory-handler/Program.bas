Function Big() As Long
  Dim A(50000000) As Long
  Big = 1
End Function
Function Main() As Long
  Dim X As Long
  On Error GoTo Failed
  X = Big()
  Main = 1
  Exit Function
Failed:
  Main = Err + 100
End Function

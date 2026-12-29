Function Big() As Long
  Dim A(50000000) As Long
  On Error GoTo Failed
  Big = 1
  Exit Function
Failed:
  Big = 2
End Function
Function Main() As Long
  On Error Resume Next
  Dim X As Long
  X = 5
  X = Big()
  Main = Err * 10 + X
End Function

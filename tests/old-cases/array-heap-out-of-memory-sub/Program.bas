Sub Big()
  On Error Resume Next
  Dim A(50000000) As Long
  A(1) = 1
End Sub
Function Main() As Long
  On Error Resume Next
  Dim E As Long
  Big
  E = Err
  Main = E * 10 + 1
End Function

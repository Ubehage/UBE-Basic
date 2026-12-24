Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim N As Long
  N = 5
  N = UBound(A)
  If Err.Number = 9 And N = 5 Then Main = Main + 1
  Err.Clear
  N = LBound(A)
  If Err.Number = 9 And N = 5 Then Main = Main + 1
  Err.Clear
  N = A(0)
  If Err.Number = 9 And N = 5 Then Main = Main + 1
  Err.Clear
  A(0) = 1
  If Err.Number = 9 Then Main = Main + 1
End Function

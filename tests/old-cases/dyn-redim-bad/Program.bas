Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim N As Long
  ReDim A(3)
  ReDim A(5 To 1)
  If Err.Number = 9 Then Main = Main + 1
  Err.Clear
  N = UBound(A)
  If Err.Number = 9 Then Main = Main + 1
  ReDim A(3)
  Err.Clear
  N = -1
  ReDim A(N)
  If Err.Number = 9 Then Main = Main + 1
  ReDim A(3)
  Err.Clear
  ReDim Preserve A(0 To -1)
  If Err.Number = 9 And UBound(A) = 3 Then Main = Main + 1
  Err.Clear
  ReDim A(1 \ 0)
  If Err.Number = 11 And UBound(A) = 3 Then Main = Main + 1
End Function

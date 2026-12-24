Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim N As LongLong
  ReDim A(1 To 4000000000000)
  If Err.Number = 7 Then Main = Main + 1
  Err.Clear
  N = UBound(A)
  If Err.Number = 9 Then Main = Main + 1
  ReDim A(3)
  A(1) = 7
  Err.Clear
  ReDim Preserve A(4000000000000)
  If Err.Number = 7 And A(1) = 7 And UBound(A) = 3 Then Main = Main + 1
  Err.Clear
  ReDim A(1 To 4000000000, 1 To 4000000000, 1 To 4000000000)
  If Err.Number = 7 Then Main = Main + 1
  Err.Clear
  ReDim A(-9223372036854775807 - 1 To 9223372036854775807)
  If Err.Number = 7 Then Main = Main + 1
  Err.Clear
  N = 9223372036854775807
  ReDim A(N + 1)
  If Err.Number = 6 Then Main = Main + 1
  ReDim A(1 To 1000000)
  A(1000000) = 5
  Main = Main + A(1000000)
End Function

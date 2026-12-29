Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim C(1 To 3) As Long
  Dim N As Long
  ReDim A(3)
  Erase A
  N = UBound(A)
  If Err.Number = 9 Then Main = Main + 1
  Err.Clear
  Erase A
  If Err.Number = 0 Then Main = Main + 1
  ReDim Preserve A(3)
  If UBound(A) = 3 Then Main = Main + 1
  C(2) = 5
  Erase C
  If C(2) = 0 And UBound(C) = 3 Then Main = Main + 1
  ReDim A(2)
  Erase A, C
  Err.Clear
  N = UBound(A)
  If Err.Number = 9 Then Main = Main + 1
End Function

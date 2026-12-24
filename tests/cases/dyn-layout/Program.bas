Function Main() As Long
  On Error Resume Next
  Dim A() As Long
  Dim B() As Byte
  ReDim A(0 To 2, 0 To 3, 0 To 4)
  If VarPtr(A(1, 0, 0)) - VarPtr(A(0, 0, 0)) = 4 Then Main = Main + 1
  If VarPtr(A(0, 1, 0)) - VarPtr(A(0, 0, 0)) = 12 Then Main = Main + 1
  If VarPtr(A(0, 0, 1)) - VarPtr(A(0, 0, 0)) = 48 Then Main = Main + 1
  If VarPtr(A(0, 0, 0)) Mod 16 = 0 Then Main = Main + 1
  A(2, 3, 4) = 99
  If A(2, 3, 4) = 99 And UBound(A, 3) = 4 Then Main = Main + 1
  Err.Clear
  A(3, 0, 0) = 1
  If Err.Number = 9 Then Main = Main + 1
  Err.Clear
  A(1, 1) = 1
  If Err.Number = 9 Then Main = Main + 1
  ReDim B(1 To 3)
  If VarPtr(B(2)) - VarPtr(B(1)) = 1 Then Main = Main + 1
End Function

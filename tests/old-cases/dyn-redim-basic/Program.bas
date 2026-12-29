Function Main() As Long
  Dim A() As Long
  Dim I As Long
  ReDim A(3)
  For I = 0 To 3
    A(I) = (I + 1) * 10
  Next I
  If LBound(A) = 0 And UBound(A) = 3 Then Main = A(0) + A(3)
  ReDim A(-5 To -3)
  If LBound(A) = -5 And UBound(A) = -3 And A(-4) = 0 Then Main = Main + 1
End Function

Private Type Box
  Values(1 To 3) As Long128
  Name As String
End Type
Function Main() As Long
  Dim F(1 To 3) As Long128
  Dim D() As Long128
  Dim Boxes(1 To 2) As Box
  Dim A() As Long128
  Dim R As Long

  F(2) = 170141183460469231731687303715884105727
  ReDim D(0 To 4)
  D(4) = -170141183460469231731687303715884105727
  ReDim Preserve D(0 To 9)
  If ((F(2) = 170141183460469231731687303715884105727) And (D(4) = -170141183460469231731687303715884105727) And (F(1) = 0) And (D(9) = 0)) Then R = (R + 1)
  Boxes(2).Values(3) = 170141183460469231731687303715884105727
  Boxes(2).Name = "x"
  Boxes(1) = Boxes(2)
  If (Boxes(1).Values(3) = 170141183460469231731687303715884105727) Then R = (R + 2)
  ReDim A(1 To 5)
  A(5) = 18446744073709551616
  Twice A(5)
  If (A(5) = 36893488147419103232) Then R = (R + 4)
  If (Total(A) = 36893488147419103232) Then R = (R + 8)
  Erase A
  On Error Resume Next
  A(1) = 1
  If (Err.Number = 9) Then R = (R + 16)
  Main = R
End Function
Sub Twice(ByRef X As Long128)
  X = (X * 2)
End Sub
Function Total(Values() As Long128) As Long128
  Dim I As Long
  For I = LBound(Values) To UBound(Values)
    Total = (Total + Values(I))
  Next I
End Function

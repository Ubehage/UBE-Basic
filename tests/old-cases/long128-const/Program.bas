Const BIG = 170141183460469231731687303715884105727
Const HALF As Long128 = BIG \ 2
Const SUM = BIG - BIG + 9223372036854775807

Function Main() As Long
  Dim A As Long128
  Dim R As Long

  A = HALF
  If (A = 85070591730234615865843651857942052863) Then R = (R + 1)
  A = BIG
  If ((A - HALF) - HALF = 1) Then R = (R + 2)
  If (SUM = 9223372036854775807) Then R = (R + 4)
  Main = R
End Function

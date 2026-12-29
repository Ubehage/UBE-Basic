Function Main() As Long
  Dim A As Long128
  Dim V As Variant
  Dim W As Variant
  Dim I As Long
  Dim R As Long
  Dim Vs(1 To 3) As Variant

  A = -170141183460469231731687303715884105727 - 1
  If (Twice(A) = "-170141183460469231731687303715884105728-170141183460469231731687303715884105728") Then R = (R + 1)
  A = (A + 1)
  Bump A
  If (A = -170141183460469231731687303715884105726) Then R = (R + 2)
  Vs(1) = A
  Vs(2) = Vs(1)
  Vs(3) = "text"
  Erase Vs
  If (IsEmpty(Vs(1)) And IsEmpty(Vs(2)) And IsEmpty(Vs(3))) Then R = (R + 4)
  Vs(1) = Make()
  If ((Vs(1) = 18446744073709551616) And (VarType(Vs(1)) = vbLong128)) Then R = (R + 8)
  For I = 1 To 200000
    V = A
    W = V
    V = "abc" & I
    W = W + I
    V = W
    W = Empty
  Next I
  If (V = (A + 200000)) Then R = (R + 16)
  Main = R
End Function

Function Twice(ByVal V As Variant) As String
  Twice = V & V
End Function

Sub Bump(V As Variant)
  V = (V + 1)
End Sub

Function Make() As Variant
  Dim A As Long128

  A = 18446744073709551616
  Make = A
End Function

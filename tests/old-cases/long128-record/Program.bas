Private Type Pair
  Kind As Integer
  Value As Long128
  Tail As Byte
End Type

Function Main() As Long
  Dim P As Pair
  Dim Q As Pair
  Dim Pairs(1 To 3) As Pair
  Dim R As Long

  P.Value = 170141183460469231731687303715884105727
  P.Tail = 7
  Q = P
  If ((Q.Value = P.Value) And (Q.Tail = 7)) Then R = (R + 1)
  If ((LenB(P) = 48) And ((VarPtr(P.Value) - VarPtr(P)) = 16) And ((VarPtr(P.Tail) - VarPtr(P)) = 32)) Then R = (R + 2)
  Pairs(3) = P
  Negate Pairs(3).Value
  If (Pairs(3).Value = -170141183460469231731687303715884105727) Then R = (R + 4)
  If ((VarPtr(Pairs(2)) - VarPtr(Pairs(1))) = 48) Then R = (R + 8)
  Main = R
End Function

Sub Negate(ByRef X As Long128)
  X = -X
End Sub

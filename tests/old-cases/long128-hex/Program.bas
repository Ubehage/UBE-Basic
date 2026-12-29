Private Const Smallest As Long128 = -170141183460469231731687303715884105727 - 1

Function Main() As Long
  Dim A As Long128
  Dim V As Variant
  Dim R As Long

  A = 255
  If ((Hex(A) = "FF") And (Oct$(A) = "377")) Then R = (R + 1)
  If (Hex$(-A) = (String$(30, "F") & "01")) Then R = (R + 2)
  A = 18446744073709551616
  If ((Hex(A) = ("1" & String$(16, "0"))) And (Oct(A) = ("2" & String$(21, "0")))) Then R = (R + 4)
  A = 170141183460469231731687303715884105727
  If (Hex(A) = ("7" & String$(31, "F"))) Then R = (R + 8)
  A = Smallest
  If (Hex(A) = ("8" & String$(31, "0"))) Then R = (R + 16)
  A = -1
  If (Oct(A) = ("3" & String$(42, "7"))) Then R = (R + 32)
  A = -255
  V = A
  If ((Hex(V) = (String$(30, "F") & "01")) And (Hex$(V) = Hex(A))) Then R = (R + 64)
  If (Oct(V) = Oct(A)) Then R = (R + 128)
  Main = R
End Function

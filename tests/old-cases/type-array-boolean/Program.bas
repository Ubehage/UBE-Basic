Type TF
  F(1) As Boolean
End Type
Function Main() As Long
  Dim R As TF
  R.F(1) = 5
  Main = -R.F(1) * 10 + LenB(R)
End Function

Type TN
  V(-3 To -1) As Long
End Type
Function Main() As Long
  Dim R As TN
  R.V(-2) = 1
  Main = Len(R) * 10 + LBound(R.V) + R.V(-2)
End Function

Type TL
  Len As Long
End Type
Function Main() As Long
  Dim X As TL
  X.Len = 38
  Main = X.Len + Len(X.Len)
End Function

Sub Inc(V As Long)
  V = V + 1
End Sub
Function Self() As Long
  Self = 5
  Inc Self
End Function
Function Main() As Long
  Main = Self()
End Function

Sub SetBool(B As Boolean)
  B = 5
End Sub
Function Main() As Long
  Dim Bo As Boolean
  SetBool Bo
  Main = Bo
End Function

Sub Change(V As Long)
  V = V + 1
End Sub
Function Main() As Long
  Err = 13
  Change Err
  Main = Err
End Function

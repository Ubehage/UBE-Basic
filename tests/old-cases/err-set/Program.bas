Function Main() As Long
  Err.Number = 77
  Main = Err
  Err = 5
  Main = Main + Err.Number
End Function

Function Main() As Long
  Err.Number = 77
  If WasError Then Main = 1 Else Main = Err
End Function

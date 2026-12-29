Function Main() As Long
  Err = 13
  If ("e" & Err) = "e13" And ("e" & Err.Number) = "e13" Then Main = 1
End Function

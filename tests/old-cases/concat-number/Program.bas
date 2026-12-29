Function Main() As Long
  Dim Y As Byte
  Dim I As Integer
  Dim L As Long
  Y = 255
  I = -32768
  L = -2147483647
  If ("x" & 5) <> "x5" Then Exit Function
  If ("x" & -5) <> "x-5" Then Exit Function
  If ("x" & 0) <> "x0" Then Exit Function
  If ("x" & Y) <> "x255" Then Exit Function
  If ("x" & I) <> "x-32768" Then Exit Function
  If ("x" & L) <> "x-2147483647" Then Exit Function
  If (&HFF & "") <> "255" Then Exit Function
  If (007 & "") <> "7" Then Exit Function
  Main = 1
End Function

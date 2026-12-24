Function Main() As Long
  Dim N As Long
  If CDbl(DateAdd("d", 0, CDate(1E-305))) = 1E-305 Then N = N + 1
  If CDbl(DateAdd("d", 0, CDate(-1E-305))) = 1E-305 Then N = N + 2
  If CDbl(DateAdd("d", 0, CDate(4.94065645841247E-324))) = 4.94065645841247E-324 Then N = N + 4
  If CDbl(DateAdd("s", 0, CDate(2.2250738585072E-308))) = 2.2250738585072E-308 Then N = N + 8
  If DateAdd("d", 1, CDate(1E-305)) = CDate(1) Then N = N + 16
  Main = N
End Function

Private vbLf As Long
Private Function vbTab() As Long
  vbTab = 9
End Function
Function Main() As Long
  Dim vbNullChar As Long
  vbNullChar = 3
  vbLf = 5
  Main = vbLf * 1000 + vbTab * 100 + vbNullChar * 10 + Len(vbCrLf)
End Function

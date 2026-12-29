Dim G As Long
Sub S(V As Byte)
  On Error Resume Next
  G = 9
End Sub
Function Main() As Long
  On Error Resume Next
  S 300
  Main = G
End Function

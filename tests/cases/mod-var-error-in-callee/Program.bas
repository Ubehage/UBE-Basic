Dim G As Long
Sub S()
  On Error Resume Next
  G = 1
  G = 9223372036854775807 * 2
  G = 3
End Sub
Function Main() As Long
  On Error Resume Next
  S
  Main = G
End Function

Function P(ByVal X As Long) As Long
  P = X + 1
End Function

Function Main() As Long
  Dim S As String
  S = "4"
  Main = P(S & "1")
End Function

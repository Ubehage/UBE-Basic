Function Main() As Long
  Dim S As String
  Do While S <> "xxxxx"
    S = S & "x"
  Loop
  Main = Len(S)
End Function

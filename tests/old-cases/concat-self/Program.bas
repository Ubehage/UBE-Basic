Function Main() As Long
  Dim S As String
  Dim I As Long
  For I = 1 To 10000
    S = S & "x"
  Next I
  Main = Len(S)
End Function

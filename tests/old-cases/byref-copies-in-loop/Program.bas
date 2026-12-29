Dim G As Long
Sub Count(V As Long)
  G = G + 1
End Sub
Function Main() As Long
  Dim I As Long
  For I = 1 To 20000000
    Count I * 1
  Next
  Main = G \ 1000000
End Function

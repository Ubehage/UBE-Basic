Dim Depth As Long
Sub Down()
  Depth = Depth + 1
  If Depth < 100000 Then Down
End Sub
Function Main() As Long
  Down
  Main = Depth \ 1000
End Function

Function Main() As Long
  Console.Show
  Dim K As String
  Dim I As Long
  For I = 1 To 1000
    K = Console.InKey()
    If K <> "" Then Main = 100
  Next I
  Main = Main + 1
End Function

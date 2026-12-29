Function Main() As Long
  Console.Show
  Dim S As String
  Dim K As String
  S = Console.ReadLine()
  K = Console.InKey()
  Console.WriteLine "[" & S & "] [" & K & "]"
  K = Console.InKey()
  If K = "" Then Main = 1
End Function

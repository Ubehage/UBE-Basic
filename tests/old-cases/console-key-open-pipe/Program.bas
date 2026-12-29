Function Main() As Long
  Console.Show
  Dim K As String
  Dim T As String
  Dim I As Long
  T = AscW(Console.ReadKey()) & ","
  For I = 1 To 1000
    K = Console.InKey()
    If K <> "" Then T = T & AscW(K) & ","
  Next I
  Console.WriteLine T & Err.Number
End Function

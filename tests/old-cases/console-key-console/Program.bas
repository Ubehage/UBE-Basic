Function Show(ByVal K As String) As String
  Dim I As Long
  Dim T As String
  For I = 1 To Len(K)
    If I > 1 Then T = T & " "
    T = T & AscW(Mid$(K, I, 1))
  Next I
  Show = T
End Function

Function Main() As Long
  Console.Show
  Dim K As String
  K = Console.ReadKey()
  Console.WriteLine "read " & Show(K)
  Do
    K = Console.InKey()
    If K = "" Then Exit Do
    Console.WriteLine "key " & Show(K)
    Main = Main + 1
  Loop
  Console.WriteLine "none"
End Function

Function Main() As Long
  On Error Resume Next
  Console.Show
  Dim K As String
  Dim T As String
  K = Console.ReadKey()
  T = K
  Do
    K = Console.InKey()
    If K = "" Then Exit Do
    T = T & "," & AscW(K) & "/" & Len(K)
  Loop
  Console.WriteLine T
  K = "kept"
  K = Console.ReadKey()
  Console.WriteLine Err.Number & " " & K
End Function

Type TR
  L As Long
End Type
Dim GR As TR
Function MakeR(Optional V As Long = 3) As TR
  MakeR.L = V
End Function
Function Name1(Optional P As String = "pre") As String
  Name1 = P & "-x"
End Function
Function Twice(Optional ByVal N As Long = 21) As Long
  Twice = N * 2
End Function
Sub Main()
  Console.Show
  Dim S As String
  S = Name1 & "|" & Name1() & "|" & Name1("q")
  Console.WriteLine S
  With GR
    .L = Twice
    Console.WriteLine .L & " " & Twice(Twice) & " " & Twice(Twice())
  End With
End Sub

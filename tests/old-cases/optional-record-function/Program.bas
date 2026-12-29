Type TR
  L As Long
  S As String
End Type
Function MakeR(Optional V As Long = 3, Optional W As String = "w") As TR
  MakeR.L = V
  MakeR.S = W
End Function
Sub Main()
  Console.Show
  Console.WriteLine MakeR().L & " " & MakeR(5).L & " " & MakeR().S & MakeR(, "z").S
End Sub

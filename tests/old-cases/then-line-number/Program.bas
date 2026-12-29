Option Explicit
Sub Main()
  Dim X As Long
  Console.Show
  X = 1
  If X = 1 Then 10 Else 20
10 Console.WriteLine "ten"
  If X = 2 Then 10 Else 20
20 Console.WriteLine "twenty"
  If X = 1 Then GoTo 30
30 Console.WriteLine "thirty"
End Sub

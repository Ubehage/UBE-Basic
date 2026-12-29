Type T
  M As E
End Type
Enum E
  A = 3
End Enum

Sub Main()
  Console.Show
  Dim X As T
  X.M = A
  Console.WriteLine X.M & " " & Len(X)
End Sub

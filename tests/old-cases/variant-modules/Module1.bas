Attribute VB_Name = "Module1"
Option Explicit
Sub Main()
  Console.Show
  Dim V
  V = Twice(21)
  Console.WriteLine TypeName(V) & " " & TypeName(Common)
  Fill V
  Console.WriteLine TypeName(V)
  Common = V
  Console.WriteLine TypeName(Common)
End Sub

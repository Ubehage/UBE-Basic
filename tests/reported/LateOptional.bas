Attribute VB_Name = "LateOptional"
Option Explicit
Sub Main()
  Dim o As Object
  Console.Show
  Set o = New Thing
  Console.WriteLine o.Opt(2)
  Console.WriteLine o.Opt()
End Sub

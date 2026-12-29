Attribute VB_Name = "Module1"
Option Explicit

Public Kept As Class1

Sub Main()
  Console.Show
  Fill
  Console.WriteLine Kept.Name
  Console.WriteLine Module1.Kept.Greet("Main")
  Module1.Kept.Name = "renamed"
  Show
End Sub

Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Sub Main()
  Console.Show
  Dim V As Variant
  Set V = New Class1
  V.Name = "x"
  Console.WriteLine "name " & V.Name
End Sub

Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Sub Main()
  Console.Show
  Dim V As Variant
  On Error Resume Next
  Set V = New Class1
  V.Run
  Console.WriteLine "run err " & Err.Number
End Sub

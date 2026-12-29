Attribute VB_Name = "Module1"
Option Explicit

Public Made As Long

Sub Main()
  Console.Show
  Dim N As New Node
  On Error Resume Next
  N.Depth = 1
  Console.WriteLine "deep err " & Err.Number & " " & (Made > 1000)
  Err.Clear
  Made = 0
  N.Depth = 2
  Console.WriteLine "again err " & Err.Number & " " & (Made > 1000)
End Sub

Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Dim O As Object
  Dim L As Long

  On Error Resume Next
  Set O = New Kid
  L = O.Down(0, O)
  Console.WriteLine "deep err " & Err.Number & " " & L
  Err.Clear
  L = O.Down(0, O)
  Console.WriteLine "again err " & Err.Number
End Sub

Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Dim O As Object
  Dim A(1 To 2) As Long

  On Error Resume Next
  Set O = New Kid
  O.Sum A(1)
  Console.WriteLine "array parameter err " & Err.Number
  Err.Clear
  O.Run
  Console.WriteLine "run err " & Err.Number
  Set O = New Empty
  O.Run
  Console.WriteLine "no members err " & Err.Number & " " & TypeName(O)
End Sub

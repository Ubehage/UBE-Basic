Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  Console.Show
  Dim O As Other
  Dim X As Object
  Set O = New Other
  O.Rename "from other"
  Console.WriteLine "name " & Kid.Name
  Console.WriteLine "twice " & Kid.Twice(21)
  Set X = Kid
  Console.WriteLine "late " & X.Name & " " & X.Twice(4)
  Set X = Nothing
  Shadow
  Console.WriteLine "after " & Kid.Name
  Console.WriteLine "type " & TypeName(Kid)
  Console.WriteLine "end"
End Sub

Sub Shadow()
  Dim Kid As Kid
  Console.WriteLine "local " & (Kid Is Nothing)
  Set Kid = New Kid
  Kid.Name = "local"
End Sub

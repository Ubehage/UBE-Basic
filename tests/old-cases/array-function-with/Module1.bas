Attribute VB_Name = "Module1"
Option Explicit

Private Function Items() As Item()
  Dim T(1 To 2) As Item
  Set T(1) = New Item
  T(1).Name = "first"
  Set T(2) = New Item
  T(2).Name = "second"
  Items = T
End Function

Sub Main()
  Console.Show
  On Error Resume Next
  With Items()(2)
    Console.WriteLine "inside " & CStr(Err.Number)
    Console.WriteLine "name " & .Name & " " & CStr(Err.Number)
    Err.Clear
    .Run
    Console.WriteLine "run " & CStr(Err.Number)
  End With
  Console.WriteLine "done " & CStr(Err.Number)
End Sub

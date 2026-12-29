Attribute VB_Name = "Module1"
Option Explicit

Sub Main()
  On Error Resume Next
  Console.Show
  Dim V As Variant
  Dim W As Variant
  Dim L As Long
  Set V = New Kid
  L = "abc"
  Console.WriteLine "before " & Err.Number
  Console.WriteLine TypeName(V) & " " & Err.Number
  Set W = Nothing
  Console.WriteLine TypeName(W) & " " & Err.Number
  Console.WriteLine TypeName(L) & " " & Err.Number
  Console.WriteLine "after " & Err.Number
End Sub
